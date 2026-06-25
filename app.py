from __future__ import annotations

import hashlib
import tempfile
from pathlib import Path

import streamlit as st

from processor import process


st.set_page_config(
    page_title="分销价格填充工具",
    page_icon="💹",
    layout="centered",
)

st.markdown(
    """
    <style>
    .stApp {
        background:
            radial-gradient(circle at 12% 12%, #e8f5e7 0, transparent 30%),
            radial-gradient(circle at 88% 82%, #e5efe8 0, transparent 32%),
            #f7f5ed;
    }
    .block-container {
        max-width: 820px;
        padding-top: 3.5rem;
        padding-bottom: 4rem;
    }
    .hero {
        background: rgba(255, 253, 248, .94);
        border: 1px solid rgba(23, 107, 67, .16);
        border-radius: 26px;
        padding: 34px 38px 26px;
        box-shadow: 0 22px 60px rgba(40, 55, 46, .10);
        margin-bottom: 22px;
    }
    .eyebrow {
        color: #176b43;
        font-weight: 750;
        font-size: 13px;
        letter-spacing: .08em;
    }
    .hero h1 {
        color: #17211b;
        font-size: clamp(38px, 7vw, 62px);
        line-height: 1.03;
        letter-spacing: -.045em;
        margin: 18px 0 14px;
    }
    .hero p {
        color: #647168;
        font-size: 17px;
        line-height: 1.75;
        margin-bottom: 0;
    }
    div[data-testid="stFileUploader"] {
        background: rgba(255, 253, 248, .92);
        border-radius: 18px;
        padding: 10px 16px 2px;
        border: 1px solid #d9ddd7;
    }
    div[data-testid="stDownloadButton"] button,
    div[data-testid="stButton"] button {
        min-height: 48px;
        border-radius: 14px;
        font-weight: 750;
    }
    .privacy {
        color: #718078;
        text-align: center;
        font-size: 13px;
        margin-top: 20px;
    }
    </style>
    <section class="hero">
      <div class="eyebrow">● 本次处理不保留上传文件</div>
      <h1>分销价格<br>一键填充</h1>
      <p>
        上传包含“每月政策设置分销价”“机型编码”和“价格设置”的 Excel，
        系统会自动匹配机型 ID、合并适用地市，并展开客户层级。
      </p>
    </section>
    """,
    unsafe_allow_html=True,
)


uploaded_file = st.file_uploader(
    "选择 Excel 文件",
    type=["xlsx"],
    help="只支持 .xlsx；系统会生成一个新文件，不修改原文件。",
)

if uploaded_file is not None:
    file_bytes = uploaded_file.getvalue()
    file_key = hashlib.sha256(file_bytes).hexdigest()

    if st.session_state.get("source_key") != file_key:
        st.session_state.pop("result_bytes", None)
        st.session_state.pop("result_name", None)
        st.session_state.pop("row_count", None)
        st.session_state.pop("warnings", None)
        st.session_state["source_key"] = file_key

    st.caption(f"已选择：{uploaded_file.name}　·　{len(file_bytes) / 1024:.1f} KB")

    if st.button("生成价格设置文件", type="primary", use_container_width=True):
        try:
            with st.spinner("正在读取、匹配并生成文件…"):
                with tempfile.TemporaryDirectory() as temp_dir:
                    temp_path = Path(temp_dir)
                    input_path = temp_path / "input.xlsx"
                    output_path = temp_path / "output.xlsx"
                    input_path.write_bytes(file_bytes)
                    row_count, warnings = process(input_path, output_path)
                    result_bytes = output_path.read_bytes()

            source_name = Path(uploaded_file.name).stem
            st.session_state["result_bytes"] = result_bytes
            st.session_state["result_name"] = f"{source_name}_已填充.xlsx"
            st.session_state["row_count"] = row_count
            st.session_state["warnings"] = warnings
        except Exception as exc:
            st.error(f"处理失败：{exc}")

if st.session_state.get("result_bytes"):
    st.success(f"处理完成，共生成 {st.session_state['row_count']} 行价格设置数据。")

    for warning in st.session_state.get("warnings", []):
        st.warning(warning)

    st.download_button(
        "下载填充后的 Excel",
        data=st.session_state["result_bytes"],
        file_name=st.session_state["result_name"],
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )

with st.expander("处理规则"):
    st.markdown(
        """
        - C、D 列读取源表 A、B 列；E 列固定为“特定分销价”。
        - 修正后价格读取 Q 列；生效、失效时间读取 L、M 列。
        - 指定地读取 N 列，同组地市合并并统一使用英文逗号。
        - 机型 ID 按型号从“机型编码”工作表匹配。
        - “全部客户”展开为钻石、战略、核心、普通联盟及普通客户。
        - “是否同步 B2B”和“审批人”沿用“价格设置”中的已有值。
        """
    )

st.markdown(
    '<div class="privacy">上传文件仅用于本次处理，应用不会主动保存业务数据。</div>',
    unsafe_allow_html=True,
)
