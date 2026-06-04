# -*- coding: utf-8 -*-
"""
昆虫物种名录生成脚本（命令行版）

需求：
1) 输入为 Excel
2) 按“纲”区分昆虫和蜘蛛
3) 纲=一级标题，目=二级标题，科=三级标题，属=四级标题
4) 仅属名和种名斜体；其余不斜体
5) 中文名称从 Excel 对应列读取，有则补充到拉丁名后面
6) 种的中文名放在命名人后
7) 命名人去掉括号，字体 Times New Roman
8) 不对 sp. 物种名自动添加编号，按 Excel 原始内容输出
9) 自动生成 Word

依赖：
pip install pandas openpyxl python-docx
如遇到 “No module named exceptions”，请先卸载错误包并安装 python-docx：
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
    from docx.shared import Pt
    from docx.enum.text import WD_ALIGN_PARAGRAPH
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
    "采集人", "备注", "命名人",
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
COL_COLLECTOR = "采集人"
COL_NOTE = "备注"
COL_AUTHOR = "命名人"


# -----------------------------
# 基础函数
# -----------------------------
def clean(x) -> str:
    if pd.isna(x):
        return ""
    return str(x).strip()


def has_text(x) -> bool:
    return bool(clean(x))


def contains_sp(text: str) -> bool:
    """
    仅要出现 sp. 就视为占位名。
    同时兼容 sp / sp. / spp. 的常见情况。
    """
    t = clean(text).lower()
    return bool(re.search(r"\bsp\.?\b|\bspp\.?\b", t))


def strip_author_parens(author: str) -> str:
    author = clean(author)
    if not author:
        return ""
    author = author.strip()
    if author.startswith("(") and author.endswith(")"):
        author = author[1:-1].strip()
    return author


def roman(n: int) -> str:
    vals = [
        (1000, "M"), (900, "CM"), (500, "D"), (400, "CD"),
        (100, "C"), (90, "XC"), (50, "L"), (40, "XL"),
        (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I"),
    ]
    out = []
    for v, sym in vals:
        while n >= v:
            out.append(sym)
            n -= v
    return "".join(out)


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
    """
    中文默认宋体，英文默认 Times New Roman。
    这里用同一 run 即可由 Word 自动按字符回退字体；
    但为了更稳，拉丁名单独用 Times New Roman，中文单独用宋体。
    """
    return add_run(paragraph, text, latin_font="Times New Roman", east_asia_font="宋体",
                   size=size, bold=bold, italic=italic)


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

    # 其他类群直接保留原值，避免误丢
    return class_cn or row.get(COL_CLASS_LATIN, "") or "未定纲"


def sorted_unique(seq):
    seen = set()
    out = []
    for x in seq:
        if x not in seen and clean(x):
            seen.add(x)
            out.append(x)
    return out


# -----------------------------
# 数据准备
# -----------------------------
def load_and_prepare(input_excel: str) -> pd.DataFrame:
    df = pd.read_excel(input_excel)
    df = df.fillna("")

    missing = [c for c in REQ_COLUMNS if c not in df.columns]
    if missing:
        raise ValueError(f"Excel 缺少这些列：{', '.join(missing)}")

    # 统一分类标签，方便后续排序与分组
    df["__class_group__"] = df.apply(normalize_class_value, axis=1)

    # 规范化文本列
    for c in [
        COL_CLASS_CN, COL_CLASS_LATIN, COL_ORDER_CN, COL_ORDER_LATIN,
        COL_FAMILY_CN, COL_FAMILY_LATIN, COL_GENUS_CN, COL_GENUS_LATIN,
        COL_SPECIES_CN, COL_SPECIES_LATIN, COL_COLLECTOR, COL_NOTE, COL_AUTHOR
    ]:
        df[c] = df[c].map(clean)

    return df


# -----------------------------
# Word 样式
# -----------------------------
def setup_document() -> Document:
    doc = Document()

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    normal.font.size = Pt(12)

    # 统一设置标题样式，便于中文/英文稳定显示
    for lvl in range(1, 5):
        style = doc.styles[f"Heading {lvl}"]
        style.font.name = "Times New Roman"
        style._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
        style.font.size = Pt(14 if lvl == 1 else 13 if lvl == 2 else 12 if lvl == 3 else 11)
        style.font.bold = True

    return doc


def write_heading_paragraph(doc, level: int, prefix: str, latin: str, chinese: str, italic_latin: bool):
    p = doc.add_paragraph()
    p.style = f"Heading {level}"
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.space_before = Pt(4)

    size = 14 if level == 1 else 13 if level == 2 else 12 if level == 3 else 11

    if prefix:
        add_name_run(p, prefix, bold=True, italic=False, size=size)

    if latin:
        add_name_run(p, latin, bold=True, italic=italic_latin, size=size)
    if chinese:
        add_name_run(p, f" {chinese}", bold=True, italic=False, size=size)

    return p


# -----------------------------
# 条目格式化
# -----------------------------
def write_species_paragraph(doc, idx: int, genus_la: str, species_la: str, species_cn: str, author: str, note: str, collector: str):
    """
    物种条目：
    （1） Abisara burnii (de Nicéville, 1895)  白点褐蚬蝶
    sp. 行：
    （1） Abisara sp.
    """
    p = doc.add_paragraph()
    p.style = "Normal"
    p.paragraph_format.left_indent = Pt(0)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.space_before = Pt(0)

    size = 12

    # 编号
    add_name_run(p, f"（{idx}） ", italic=False, bold=False, size=size)

    species_la = clean(species_la)
    species_cn = clean(species_cn)
    author = strip_author_parens(author)
    note = clean(note)
    collector = clean(collector)

    # sp. 条目：仅属名斜体，sp. 不斜体；不再自动加数字
    if contains_sp(species_la):
        m = re.match(r"^(.+?)\s+(sp\.?|spp\.?)$", species_la, flags=re.I)
        if m:
            g = m.group(1).strip()
            spn = m.group(2).strip()
        else:
            g = genus_la
            spn = species_la.strip()

        add_name_run(p, g, italic=True, bold=False, size=size)
        add_name_run(p, f" {spn}", italic=False, bold=False, size=size)

    else:
        # 正常物种：属名+种加词斜体
        if species_la:
            # species_la 可能已经包含完整双名法，也可能仅种加词
            if " " in species_la:
                latin_text = species_la
            else:
                latin_text = f"{genus_la} {species_la}".strip()
        else:
            latin_text = clean(genus_la)

        add_name_run(p, latin_text, italic=True, bold=False, size=size)

    # 命名人：去括号，Times New Roman
    if author:
        add_name_run(p, f" {author}", italic=False, bold=False, size=size)

    # 种中文名放在命名人后
    if species_cn:
        add_name_run(p, f"  {species_cn}", italic=False, bold=False, size=size)

    # 其它补充信息：备注、采集人
    #extras = []
    #if note:
    #    extras.append(f"备注：{note}")
    #if collector:
    #    extras.append(f"采集人：{collector}")

    #if extras:
    #    add_name_run(p, f"  [{'；'.join(extras)}]", italic=False, bold=False, size=10)

    return p


# -----------------------------
# 输出构建
# -----------------------------
def build_doc(df: pd.DataFrame, output_docx: str):
    doc = setup_document()

    # 标题
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_name_run(title, "昆虫物种名录", bold=True, size=18)

    # 只取昆虫和蜘蛛优先输出，其他类群放后面
    priority_map = {"昆虫纲": 0, "蛛形纲": 1}
    classes = sorted_unique(df["__class_group__"].tolist())
    classes = sorted(classes, key=lambda x: priority_map.get(x, 99))

    for class_name in classes:
        cdf = df[df["__class_group__"] == class_name].copy()
        if cdf.empty:
            continue

        # 纲：一级标题
        class_latin = clean(cdf.iloc[0][COL_CLASS_LATIN])
        class_cn = clean(cdf.iloc[0][COL_CLASS_CN])

        # 纲行：Latin 优先，中文后置。高阶类群不斜体
        p = doc.add_paragraph()
        p.style = "Heading 1"
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after = Pt(4)
        if class_latin:
            add_name_run(p, class_latin, bold=True, italic=False, size=14)
        if class_cn and class_cn != class_latin:
            add_name_run(p, f" {class_cn}", bold=True, italic=False, size=14)

        # 目分组
        order_keys = []
        for (order_la, order_cn), sub in cdf.groupby([COL_ORDER_LATIN, COL_ORDER_CN], sort=False):
            order_keys.append((clean(order_la), clean(order_cn)))
        order_keys = sorted_unique(order_keys)

        for order_idx, (order_la, order_cn) in enumerate(order_keys, start=1):
            odf = cdf[(cdf[COL_ORDER_LATIN] == order_la) & (cdf[COL_ORDER_CN] == order_cn)]
            if odf.empty:
                continue

            # 目：二级标题
            write_heading_paragraph(
                doc,
                level=2,
                prefix=f"（{roman(order_idx)}） ",
                latin=order_la,
                chinese=order_cn,
                italic_latin=False,
            )

            # 科分组
            family_keys = []
            for (family_la, family_cn), sub in odf.groupby([COL_FAMILY_LATIN, COL_FAMILY_CN], sort=False):
                family_keys.append((clean(family_la), clean(family_cn)))
            family_keys = sorted_unique(family_keys)

            for fam_idx, (family_la, family_cn) in enumerate(family_keys, start=1):
                fdf = odf[(odf[COL_FAMILY_LATIN] == family_la) & (odf[COL_FAMILY_CN] == family_cn)]
                if fdf.empty:
                    continue

                # 科：三级标题
                write_heading_paragraph(
                    doc,
                    level=3,
                    prefix=f"{fam_idx}. ",
                    latin=family_la,
                    chinese=family_cn,
                    italic_latin=False,
                )

                # 属分组
                genus_keys = []
                for (genus_la, genus_cn), sub in fdf.groupby([COL_GENUS_LATIN, COL_GENUS_CN], sort=False):
                    genus_keys.append((clean(genus_la), clean(genus_cn)))
                genus_keys = sorted_unique(genus_keys)

                for gen_idx, (genus_la, genus_cn) in enumerate(genus_keys, start=1):
                    gdf = fdf[(fdf[COL_GENUS_LATIN] == genus_la) & (fdf[COL_GENUS_CN] == genus_cn)]
                    if gdf.empty:
                        continue

                    # 属：四级标题，属名斜体
                    write_heading_paragraph(
                        doc,
                        level=4,
                        prefix=f"（{gen_idx}） ",
                        latin=genus_la,
                        chinese=genus_cn,
                        italic_latin=True,
                    )

                    # 种
                    species_rows = gdf.to_dict("records")
                    species_idx = 1

                    for row in species_rows:
                        raw_species_la = clean(row[COL_SPECIES_LATIN])
                        species_cn = clean(row[COL_SPECIES_CN])
                        author = clean(row[COL_AUTHOR])
                        note = clean(row[COL_NOTE])
                        collector = clean(row[COL_COLLECTOR])

                        # 不再给 sp. 自动编号，直接按原始内容输出
                        species_la = raw_species_la

                        write_species_paragraph(
                            doc,
                            idx=species_idx,
                            genus_la=genus_la,
                            species_la=species_la,
                            species_cn=species_cn,
                            author=author,
                            note=note,
                            collector=collector,
                        )

                        species_idx += 1

    doc.save(output_docx)


def parse_args():
    p = argparse.ArgumentParser(
        description="根据 Excel 生成昆虫/蜘蛛物种名录 Word 文件",
    )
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
