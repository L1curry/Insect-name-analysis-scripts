# -*- coding: utf-8 -*-
"""
调查记录表生成脚本（命令行版）

输入 Excel 列：
门  门拉丁  纲  纲拉丁  目  目拉丁  科  科拉丁  属  属拉丁  种  种拉丁
采集人  区系成分  标本  条形码  照片  第一次科考记录  备注

输出：
- Word
- 横版
- 整个文档为一个表格
- 三线表
- 表头跨页重复显示
- 第一列按“纲/目/科/种”展示，其中纲、目、科加粗
- 物种按拉丁名整体排序
- 蜘蛛纲固定放在昆虫纲之后
- 最后附表注

依赖：
pip install pandas openpyxl python-docx
如遇到 “No module named exceptions”，请先卸载错误包：
pip uninstall docx
pip install python-docx
"""

from __future__ import annotations

import argparse
import re
from pathlib import Path

import pandas as pd

try:
    from docx import Document
    from docx.shared import Pt, Cm
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.section import WD_ORIENT
    from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
except Exception as exc:  # pragma: no cover
    raise SystemExit(
        "导入 python-docx 失败。请先执行：pip uninstall docx && pip install python-docx"
    ) from exc


# -----------------------------
# 列名配置
# -----------------------------
REQ_COLUMNS = [
    "门", "门拉丁",
    "纲", "纲拉丁",
    "目", "目拉丁",
    "科", "科拉丁",
    "属", "属拉丁",
    "种", "种拉丁",
    "采集人", "区系成分", "标本", "条形码", "照片", "第一次科考记录", "备注",
]

COL_CLASS_CN = "纲"
COL_CLASS_LATIN = "纲拉丁"
COL_ORDER_CN = "目"
COL_ORDER_LATIN = "目拉丁"
COL_FAMILY_CN = "科"
COL_FAMILY_LATIN = "科拉丁"
COL_GENUS_CN = "属"
COL_GENUS_LATIN = "属拉丁"
COL_SPECIES_CN = "种"
COL_SPECIES_LATIN = "种拉丁"

COL_CHORO = "区系成分"
COL_SPECIMEN = "标本"
COL_BARCODE = "条形码"
COL_PHOTO = "照片"
COL_FIRST_RECORD = "第一次科考记录"
COL_NOTE = "备注"


# -----------------------------
# 基础函数
# -----------------------------
def clean(x) -> str:
    if pd.isna(x):
        return ""
    return str(x).strip()


def contains_sp(text: str) -> bool:
    t = clean(text).lower()
    return bool(re.search(r"\bsp\.?\b|\bspp\.?\b", t))


def normalize_class_value(row) -> str:
    """
    用于区分昆虫和蜘蛛：
    优先看中文“纲”，其次看“纲拉丁”
    """
    class_cn = clean(row.get(COL_CLASS_CN, ""))
    class_la = clean(row.get(COL_CLASS_LATIN, "")).lower()

    blob = f"{class_cn} {class_la}"
    if any(k in blob for k in ["昆虫", "insect"]):
        return "昆虫纲"
    if any(k in blob for k in ["蛛形", "arachn"]):
        return "蛛形纲"

    return class_cn or row.get(COL_CLASS_LATIN, "") or "未定纲"


def set_font(run, latin_font="Times New Roman", east_asia_font="宋体", size=None, bold=False, italic=False):
    run.font.name = latin_font
    run._element.rPr.rFonts.set(qn("w:eastAsia"), east_asia_font)
    run.bold = bold
    run.italic = italic
    if size is not None:
        run.font.size = Pt(size)


def add_run(paragraph, text, *, latin_font="Times New Roman", east_asia_font="宋体",
            size=None, bold=False, italic=False):
    run = paragraph.add_run(text)
    set_font(run, latin_font=latin_font, east_asia_font=east_asia_font, size=size, bold=bold, italic=italic)
    return run


def add_name_run(paragraph, text, *, italic=False, bold=False, size=None):
    return add_run(
        paragraph,
        text,
        latin_font="Times New Roman",
        east_asia_font="宋体",
        size=size,
        bold=bold,
        italic=italic,
    )


def set_cell_border(cell, **kwargs):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()

    tcBorders = tcPr.find(qn("w:tcBorders"))
    if tcBorders is None:
        tcBorders = OxmlElement("w:tcBorders")
        tcPr.append(tcBorders)

    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        edge_data = kwargs.get(edge)
        if not edge_data:
            continue

        tag = f"w:{edge}"
        element = tcBorders.find(qn(tag))
        if element is None:
            element = OxmlElement(tag)
            tcBorders.append(element)

        for key in ("val", "sz", "space", "color"):
            if key in edge_data:
                element.set(qn(f"w:{key}"), str(edge_data[key]))


def clear_cell_borders(cell):
    nil = {"val": "nil"}
    set_cell_border(
        cell,
        top=nil,
        left=nil,
        bottom=nil,
        right=nil,
        insideH=nil,
        insideV=nil,
    )


def repeat_table_header(row):
    trPr = row._tr.get_or_add_trPr()
    tblHeader = OxmlElement("w:tblHeader")
    tblHeader.set(qn("w:val"), "true")
    trPr.append(tblHeader)


def set_three_line_table(table):
    """
    三线表：
    1) 表头上边线
    2) 表头下边线
    3) 表尾下边线
    其余边线全部去掉
    """
    rows = table.rows
    if not rows:
        return

    for row in rows:
        for cell in row.cells:
            clear_cell_borders(cell)

    line = {"val": "single", "sz": 12, "color": "000000"}

    # 表头：上、下边线
    for cell in rows[0].cells:
        set_cell_border(cell, top=line, bottom=line)

    # 表尾：下边线
    for cell in rows[-1].cells:
        set_cell_border(cell, bottom=line)


def set_cell_text(cell, text: str, *, bold=False, italic=False, size=10.5, align=WD_ALIGN_PARAGRAPH.CENTER):
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.line_spacing = 1.0
    add_name_run(p, text, bold=bold, italic=italic, size=size)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


# -----------------------------
# 数据准备
# -----------------------------
def load_and_prepare(input_excel: str) -> pd.DataFrame:
    df = pd.read_excel(input_excel).fillna("")

    missing = [c for c in REQ_COLUMNS if c not in df.columns]
    if missing:
        raise ValueError(f"Excel 缺少这些列：{', '.join(missing)}")

    df["__class_group__"] = df.apply(normalize_class_value, axis=1)

    for c in REQ_COLUMNS:
        df[c] = df[c].map(clean)

    return df


def sort_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    """
    排序规则：
    1) 昆虫纲固定在最前
    2) 蛛形纲固定在昆虫纲之后
    3) 其他类群放最后
    4) 组内按拉丁名整体升序：纲 -> 目 -> 科 -> 属 -> 种
    """
    df = df.copy()

    class_priority = {
        "昆虫纲": 0,
        "蛛形纲": 1,
    }

    df["__class_priority__"] = df["__class_group__"].map(lambda x: class_priority.get(x, 99))

    df = df.sort_values(
        by=[
            "__class_priority__",
            COL_CLASS_LATIN,
            COL_ORDER_LATIN,
            COL_FAMILY_LATIN,
            COL_GENUS_LATIN,
            COL_SPECIES_LATIN,
            COL_CLASS_CN,
            COL_ORDER_CN,
            COL_FAMILY_CN,
            COL_GENUS_CN,
            COL_SPECIES_CN,
        ],
        ascending=True,
        kind="mergesort",
        na_position="last",
    ).reset_index(drop=True)

    df = df.drop(columns=["__class_priority__"])
    return df


# -----------------------------
# Word 设置
# -----------------------------
def setup_document() -> Document:
    doc = Document()

    section = doc.sections[0]
    section.orientation = WD_ORIENT.LANDSCAPE
    section.page_width, section.page_height = section.page_height, section.page_width

    section.top_margin = Cm(1.5)
    section.bottom_margin = Cm(1.5)
    section.left_margin = Cm(1.5)
    section.right_margin = Cm(1.5)

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    normal.font.size = Pt(10.5)

    return doc


def append_paragraph(cell):
    if len(cell.paragraphs) == 1 and not cell.paragraphs[0].text:
        return cell.paragraphs[0]
    return cell.add_paragraph()


def add_taxon_line(cell, text_latin: str, text_cn: str = "", *, bold=False, italic=False):
    p = append_paragraph(cell)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.line_spacing = 1.0

    if text_latin:
        add_name_run(p, text_latin, bold=bold, italic=italic, size=10.5)
        if text_cn:
            add_name_run(p, f" {text_cn}", bold=bold, italic=False, size=10.5)
    elif text_cn:
        add_name_run(p, text_cn, bold=bold, italic=False, size=10.5)


def add_species_line(cell, idx: int, species_la: str, species_cn: str):
    p = append_paragraph(cell)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.line_spacing = 1.0

    add_name_run(p, f"（{idx}）", bold=False, italic=False, size=10.5)

    species_la = clean(species_la)
    species_cn = clean(species_cn)

    if contains_sp(species_la):
        add_name_run(p, f"{species_la}", bold=False, italic=True, size=10.5)
    else:
        if species_la:
            add_name_run(p, f"{species_la}", bold=False, italic=True, size=10.5)

    if species_cn:
        add_name_run(p, f" {species_cn}", bold=False, italic=False, size=10.5)


def build_first_column(cell, row: dict, state: dict, species_idx: int):
    """
    第一列显示逻辑：
    1) 纲：首次出现时显示，且加粗
    2) 目：首次出现时显示，且加粗
    3) 科：首次出现时显示，且加粗
    4) 不显示属行
    5) 种：每行都显示，带编号
    """
    cell.text = ""
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP

    class_la = clean(row.get(COL_CLASS_LATIN, ""))
    class_cn = clean(row.get(COL_CLASS_CN, ""))
    order_la = clean(row.get(COL_ORDER_LATIN, ""))
    order_cn = clean(row.get(COL_ORDER_CN, ""))
    family_la = clean(row.get(COL_FAMILY_LATIN, ""))
    family_cn = clean(row.get(COL_FAMILY_CN, ""))
    species_la = clean(row.get(COL_SPECIES_LATIN, ""))
    species_cn = clean(row.get(COL_SPECIES_CN, ""))

    prev_class = state.get("class")
    prev_order = state.get("order")
    prev_family = state.get("family")

    if class_la != prev_class:
        add_taxon_line(cell, class_la, class_cn, bold=True, italic=False)

    if order_la != prev_order:
        add_taxon_line(cell, order_la, order_cn, bold=True, italic=False)

    if family_la != prev_family:
        add_taxon_line(cell, family_la, family_cn, bold=True, italic=False)

    add_species_line(cell, species_idx, species_la, species_cn)

    state["class"] = class_la
    state["order"] = order_la
    state["family"] = family_la


def build_doc(df: pd.DataFrame, output_docx: str):
    doc = setup_document()
    df = sort_dataframe(df)

    headers = ["分类信息", "区系成分", "标本", "条形码", "照片", "第一次科考记录", "备注"]
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    table.style = "Table Grid"

    repeat_table_header(table.rows[0])

    widths = [Cm(10.5), Cm(2.6), Cm(2.0), Cm(2.2), Cm(1.7), Cm(4.0), Cm(3.0)]

    hdr_cells = table.rows[0].cells
    for i, h in enumerate(headers):
        hdr_cells[i].width = widths[i]
        set_cell_text(hdr_cells[i], h, bold=True, size=10.5, align=WD_ALIGN_PARAGRAPH.CENTER)

    state = {"class": None, "order": None, "family": None}
    species_idx = 1

    for _, row in df.iterrows():
        row = row.to_dict()

        cells = table.add_row().cells
        for i, w in enumerate(widths):
            cells[i].width = w

        build_first_column(cells[0], row, state, species_idx)

        set_cell_text(cells[1], row.get(COL_CHORO, ""), size=10.5)
        set_cell_text(cells[2], row.get(COL_SPECIMEN, ""), size=10.5)
        set_cell_text(cells[3], row.get(COL_BARCODE, ""), size=10.5)
        set_cell_text(cells[4], row.get(COL_PHOTO, ""), size=10.5)
        set_cell_text(cells[5], row.get(COL_FIRST_RECORD, ""), size=10.5)
        set_cell_text(cells[6], row.get(COL_NOTE, ""), size=10.5)

        species_idx += 1

    set_three_line_table(table)

    note_p = doc.add_paragraph()
    note_p.paragraph_format.space_before = Pt(6)
    note_p.paragraph_format.space_after = Pt(0)
    note_p.paragraph_format.line_spacing = 1.0
    add_name_run(note_p, "表注：", bold=True, size=9.5)
    add_name_run(
        note_p,
        "区系分布相关信息采用以下缩写表示：Or表示东洋界（Oriental realm）；Pa表示古北界（Palearctic realm）；"
        "广布种以Cos（Cosmopolitan）表示；未知分布以 Unk（Unknown）表示。",
        size=9.5,
    )

    doc.save(output_docx)


def parse_args():
    p = argparse.ArgumentParser(description="根据 Excel 生成调查记录 Word 表格")
    p.add_argument("-i", "--input", required=True, help="输入 Excel 文件路径")
    p.add_argument("-o", "--output", required=True, help="输出 Word 文件路径（.docx）")
    return p.parse_args()


def main():
    args = parse_args()
    input_excel = Path(args.input)
    output_docx = Path(args.output)

    if not input_excel.exists():
        raise FileNotFoundError(f"输入文件不存在：{input_excel}")

    print("开始读取 Excel ...")
    df = load_and_prepare(str(input_excel))
    print(f"读取完成，共 {len(df)} 条记录")

    print("开始生成 Word ...")
    build_doc(df, str(output_docx))
    print(f"完成：{output_docx}")


if __name__ == "__main__":
    main()
