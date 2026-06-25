#!/usr/bin/env python3
"""根据“每月政策设置分销价”生成“价格设置”数据。

仅使用 Python 标准库，直接修改 xlsx 内部 XML，尽量完整保留原工作簿格式。
"""

from __future__ import annotations

import argparse
import copy
import os
import posixpath
import re
import shutil
import sys
import tempfile
import zipfile
from collections import OrderedDict
from datetime import date, datetime
from pathlib import Path
from xml.etree import ElementTree as ET


NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL_DOC = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_REL_PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
NS = {"m": NS_MAIN, "r": NS_REL_DOC, "p": NS_REL_PKG}
ET.register_namespace("", NS_MAIN)
ET.register_namespace("r", NS_REL_DOC)

SOURCE_SHEET = "每月政策设置分销价"
TARGET_SHEET = "价格设置"
MODEL_SHEET = "机型编码"
FALLBACK_TIERS = ["钻石联盟客户", "战略联盟客户", "核心联盟客户", "普通联盟客户", "普通客户"]


def col_number(cell_ref: str) -> int:
    letters = re.match(r"[A-Z]+", cell_ref.upper()).group(0)
    value = 0
    for char in letters:
        value = value * 26 + ord(char) - 64
    return value


def col_name(number: int) -> str:
    result = ""
    while number:
        number, remainder = divmod(number - 1, 26)
        result = chr(65 + remainder) + result
    return result


def normalize_text(value) -> str:
    if value is None:
        return ""
    return re.sub(r"\s+", "", str(value)).replace("（", "(").replace("）", ")").lower()


def split_items(value) -> list[str]:
    if value is None:
        return []
    parts = re.split(r"[,，、;；/\n]+", str(value))
    return [part.strip() for part in parts if part.strip()]


def excel_serial(value):
    if isinstance(value, (int, float)):
        return value
    text = str(value).strip()
    if re.fullmatch(r"-?\d+(\.\d+)?", text):
        return float(text) if "." in text else int(text)
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%Y年%m月%d日"):
        try:
            parsed = datetime.strptime(text, fmt).date()
            return (parsed - date(1899, 12, 30)).days
        except ValueError:
            pass
    return value


class XlsxDocument:
    def __init__(self, path: Path):
        self.path = path
        with zipfile.ZipFile(path, "r") as archive:
            self.files = {info.filename: archive.read(info.filename) for info in archive.infolist()}
        self.shared_strings = self._load_shared_strings()
        self.sheet_paths = self._load_sheet_paths()
        self.trees = {}

    def _load_shared_strings(self) -> list[str]:
        data = self.files.get("xl/sharedStrings.xml")
        if not data:
            return []
        root = ET.fromstring(data)
        strings = []
        for item in root.findall("m:si", NS):
            strings.append("".join(node.text or "" for node in item.findall(".//m:t", NS)))
        return strings

    def _load_sheet_paths(self) -> dict[str, str]:
        workbook = ET.fromstring(self.files["xl/workbook.xml"])
        relationships = ET.fromstring(self.files["xl/_rels/workbook.xml.rels"])
        rel_map = {
            rel.attrib["Id"]: rel.attrib["Target"]
            for rel in relationships.findall("p:Relationship", NS)
        }
        paths = {}
        for sheet in workbook.findall("m:sheets/m:sheet", NS):
            rel_id = sheet.attrib[f"{{{NS_REL_DOC}}}id"]
            target = rel_map[rel_id]
            paths[sheet.attrib["name"]] = posixpath.normpath(posixpath.join("xl", target))
        return paths

    def sheet_root(self, name: str):
        if name not in self.sheet_paths:
            raise ValueError(f"缺少工作表：{name}")
        if name not in self.trees:
            self.trees[name] = ET.fromstring(self.files[self.sheet_paths[name]])
        return self.trees[name]

    def rows(self, sheet_name: str) -> list[dict[int, object]]:
        root = self.sheet_root(sheet_name)
        result = []
        for row in root.findall("m:sheetData/m:row", NS):
            values = {}
            for cell in row.findall("m:c", NS):
                values[col_number(cell.attrib["r"])] = self.cell_value(cell)
            result.append(values)
        return result

    def cell_value(self, cell):
        cell_type = cell.attrib.get("t")
        if cell_type == "inlineStr":
            return "".join(node.text or "" for node in cell.findall(".//m:t", NS))
        value_node = cell.find("m:v", NS)
        if value_node is None:
            return None
        raw = value_node.text or ""
        if cell_type == "s":
            return self.shared_strings[int(raw)]
        if cell_type in ("str", "e"):
            return raw
        try:
            number = float(raw)
            return int(number) if number.is_integer() else number
        except ValueError:
            return raw

    def save(self, output_path: Path):
        for sheet_name, root in self.trees.items():
            self.files[self.sheet_paths[sheet_name]] = ET.tostring(
                root, encoding="utf-8", xml_declaration=True
            )
        with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as archive:
            for filename, data in self.files.items():
                archive.writestr(filename, data)


def find_or_create_row(sheet_data, row_number: int):
    rows = sheet_data.findall("m:row", NS)
    for row in rows:
        current = int(row.attrib["r"])
        if current == row_number:
            return row
        if current > row_number:
            new_row = ET.Element(f"{{{NS_MAIN}}}row", {"r": str(row_number)})
            sheet_data.insert(list(sheet_data).index(row), new_row)
            return new_row
    return ET.SubElement(sheet_data, f"{{{NS_MAIN}}}row", {"r": str(row_number)})


def style_templates(root) -> dict[int, list[dict[str, str]]]:
    templates = {}
    for row in root.findall("m:sheetData/m:row", NS):
        row_num = int(row.attrib["r"])
        if row_num < 3:
            continue
        styles = [{} for _ in range(15)]
        for cell in row.findall("m:c", NS):
            column = col_number(cell.attrib["r"])
            if 1 <= column <= 14:
                styles[column] = {
                    key: value for key, value in cell.attrib.items() if key not in ("r", "t")
                }
        templates[row_num] = styles
    return templates


def set_cell(row, row_number: int, column: int, value, style: dict[str, str]):
    ref = f"{col_name(column)}{row_number}"
    existing = None
    for cell in row.findall("m:c", NS):
        if cell.attrib.get("r") == ref:
            existing = cell
            break
    if value is None or value == "":
        if existing is not None:
            row.remove(existing)
        return
    if existing is None:
        existing = ET.Element(f"{{{NS_MAIN}}}c")
        inserted = False
        for index, cell in enumerate(row.findall("m:c", NS)):
            if col_number(cell.attrib["r"]) > column:
                row.insert(index, existing)
                inserted = True
                break
        if not inserted:
            row.append(existing)
    existing.clear()
    existing.attrib.update({"r": ref, **style})
    if isinstance(value, bool):
        existing.attrib["t"] = "b"
        ET.SubElement(existing, f"{{{NS_MAIN}}}v").text = "1" if value else "0"
    elif isinstance(value, (int, float)) and not isinstance(value, bool):
        ET.SubElement(existing, f"{{{NS_MAIN}}}v").text = str(value)
    else:
        existing.attrib["t"] = "inlineStr"
        inline = ET.SubElement(existing, f"{{{NS_MAIN}}}is")
        text = ET.SubElement(inline, f"{{{NS_MAIN}}}t")
        text.text = str(value)


def extract_data(document: XlsxDocument):
    source_rows = document.rows(SOURCE_SHEET)[3:]
    model_rows = document.rows(MODEL_SHEET)[1:]
    target_rows = document.rows(TARGET_SHEET)[2:]

    model_ids = {}
    for row in model_rows:
        model = row.get(4)
        model_id = row.get(2) or row.get(5)
        if model and model_id not in (None, ""):
            model_ids[normalize_text(model)] = model_id

    tiers = []
    default_sync = "是"
    default_approver = ""
    starting_number = 1
    for row in target_rows:
        if row.get(13) not in (None, "") and str(row.get(13)) not in tiers:
            tiers.append(str(row.get(13)))
        if row.get(11) not in (None, ""):
            default_sync = row.get(11)
        if row.get(14) not in (None, ""):
            default_approver = row.get(14)
        if isinstance(row.get(1), (int, float)) and row.get(1) > 0 and starting_number == 1:
            starting_number = int(row.get(1))
    for fallback_tier in FALLBACK_TIERS:
        if fallback_tier not in tiers:
            tiers.append(fallback_tier)

    groups = OrderedDict()
    last_brand = last_model = None
    for row in source_rows:
        brand = row.get(1) or last_brand
        model = row.get(2) or last_model
        if row.get(1):
            last_brand = row.get(1)
        if row.get(2):
            last_model = row.get(2)
        price = row.get(17)
        start = row.get(12)
        end = row.get(13)
        if not model or price in (None, ""):
            continue
        customer = row.get(15) or "全部客户"
        key = (
            str(brand or ""),
            str(model),
            price,
            excel_serial(start),
            excel_serial(end),
            str(customer),
        )
        if key not in groups:
            groups[key] = {"cities": [], "seen": set()}
        for city in split_items(row.get(14)):
            normalized = normalize_text(city)
            if normalized not in groups[key]["seen"]:
                groups[key]["seen"].add(normalized)
                groups[key]["cities"].append(city)

    output_rows = []
    warnings = []
    sequence = starting_number
    for key, group in groups.items():
        brand, model, price, start, end, customer = key
        model_id = model_ids.get(normalize_text(model))
        if model_id is None:
            warnings.append(f"未匹配机型ID：{model}")
        customer_text = normalize_text(customer)
        row_tiers = tiers if customer_text in ("全部客户", "所有客户", "全客户") else split_items(customer)
        if not row_tiers:
            row_tiers = [customer]
        city_text = ",".join(group["cities"])
        for tier in row_tiers:
            output_rows.append(
                [
                    sequence,
                    model_id,
                    brand,
                    model,
                    "特定分销价",
                    None,
                    price,
                    None,
                    start,
                    end,
                    default_sync,
                    city_text,
                    tier,
                    default_approver,
                ]
            )
            sequence += 1
    return output_rows, warnings


def fill_target(document: XlsxDocument, output_rows: list[list[object]]):
    root = document.sheet_root(TARGET_SHEET)
    sheet_data = root.find("m:sheetData", NS)
    templates = style_templates(root)
    template_row_numbers = sorted(templates) or [3]

    for row in sheet_data.findall("m:row", NS):
        if int(row.attrib["r"]) >= 3:
            for cell in list(row.findall("m:c", NS)):
                if 1 <= col_number(cell.attrib["r"]) <= 14:
                    row.remove(cell)

    for offset, values in enumerate(output_rows):
        row_number = 3 + offset
        row = find_or_create_row(sheet_data, row_number)
        source_template_number = template_row_numbers[offset % len(template_row_numbers)]
        styles = templates.get(source_template_number, [{} for _ in range(15)])
        for column, value in enumerate(values, start=1):
            # 示例模板的B列用了黑色遮罩样式；填入机型ID后改用A列样式，确保可见。
            style = styles[1] if column == 2 else styles[column]
            set_cell(row, row_number, column, value, style)

    dimension = root.find("m:dimension", NS)
    if dimension is not None and output_rows:
        dimension.attrib["ref"] = f"A1:N{2 + len(output_rows)}"


def process(input_path: Path, output_path: Path):
    document = XlsxDocument(input_path)
    output_rows, warnings = extract_data(document)
    if not output_rows:
        raise ValueError("源表没有找到可填充的数据（需从第4行开始，且B列机型、Q列价格不为空）。")
    fill_target(document, output_rows)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    document.save(output_path)
    return len(output_rows), warnings


def run_gui():
    import tkinter as tk
    from tkinter import filedialog, messagebox

    root = tk.Tk()
    root.withdraw()
    input_name = filedialog.askopenfilename(
        title="选择需要填充的 Excel 文件",
        filetypes=[("Excel 工作簿", "*.xlsx")],
    )
    if not input_name:
        return
    input_path = Path(input_name)
    default_name = f"{input_path.stem}_已填充.xlsx"
    output_name = filedialog.asksaveasfilename(
        title="保存填充后的文件",
        initialdir=str(input_path.parent),
        initialfile=default_name,
        defaultextension=".xlsx",
        filetypes=[("Excel 工作簿", "*.xlsx")],
    )
    if not output_name:
        return
    try:
        count, warnings = process(input_path, Path(output_name))
        detail = f"\n\n提示：\n" + "\n".join(warnings) if warnings else ""
        messagebox.showinfo("处理完成", f"已生成 {count} 行价格设置数据。{detail}")
    except Exception as exc:
        messagebox.showerror("处理失败", str(exc))
        raise
    finally:
        root.destroy()


def main():
    parser = argparse.ArgumentParser(description="生成价格设置表")
    parser.add_argument("input", nargs="?", help="输入 xlsx 文件")
    parser.add_argument("output", nargs="?", help="输出 xlsx 文件")
    args = parser.parse_args()
    if args.input:
        input_path = Path(args.input).expanduser().resolve()
        output_path = (
            Path(args.output).expanduser().resolve()
            if args.output
            else input_path.with_name(f"{input_path.stem}_已填充.xlsx")
        )
        count, warnings = process(input_path, output_path)
        print(f"完成：{output_path}（{count} 行）")
        for warning in warnings:
            print(f"警告：{warning}", file=sys.stderr)
    else:
        run_gui()


if __name__ == "__main__":
    main()
