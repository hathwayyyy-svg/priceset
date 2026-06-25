# 分销价格填充工具（Streamlit）

## 本地运行

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Streamlit Community Cloud 部署

1. 把本目录中的文件上传到 GitHub 仓库。
2. 登录 Streamlit Community Cloud。
3. 创建应用并选择该仓库。
4. Main file path 填写 `app.py`。
5. 点击 Deploy。

应用需要以下三个文件：

- `app.py`
- `processor.py`
- `requirements.txt`
