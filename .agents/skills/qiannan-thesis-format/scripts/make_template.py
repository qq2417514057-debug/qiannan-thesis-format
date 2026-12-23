#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
贵州黔南经济学院本科毕业论文（设计）合规空壳模板生成脚本。
依据《附件9 贵州黔南经济学院本科毕业论文（设计）撰写规范》生成：
- A4 页面，上 3.5cm / 下 2.5cm / 左 2.5cm / 右 2.5cm，页眉页脚距边界 1.5cm
- 三节分节（第1节封面+两份声明无页码，第2节摘要+目录大写罗马，第3节绪论起阿拉伯1）
- 标准样式（正文、标题1/2/3、TOC 1/2/3），全篇取消网格对齐
- 封面、原创性声明、授权声明、中英文摘要、自动目录 TOC 域、绪论、示例章节、
  示例插图与图名、标准三线表、公式、结论、15 条 GB/T 7714 参考文献、附录、致谢
"""

from __future__ import annotations

import argparse
import io
import struct
import zlib
from pathlib import Path
from typing import Iterable, Sequence

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_ROW_HEIGHT_RULE, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor


HEADER_TEXT = "贵州黔南经济学院本科毕业论文（设计）"
BLACK = RGBColor(0x00, 0x00, 0x00)


# ---------------------------------------------------------------------------
# 底层 OOXML 辅助函数
# ---------------------------------------------------------------------------

def set_run_font(
    run,
    east_asia: str = "宋体",
    latin: str = "Times New Roman",
    size_pt: float = 12.0,
    bold: bool = False,
    italic: bool = False,
    superscript: bool = False,
    color: RGBColor = BLACK,
) -> None:
    """统一设置 run 的中文字体、西文字体、字号、加粗、上标和颜色。"""
    run.font.name = latin
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    run.font.superscript = superscript
    run.font.color.rgb = color

    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), latin)
    rFonts.set(qn("w:hAnsi"), latin)
    rFonts.set(qn("w:cs"), latin)
    rFonts.set(qn("w:eastAsia"), east_asia)


def disable_snap_to_grid(p_or_style) -> None:
    """取消「如果定义了文档网格，则对齐到网格」选项。"""
    elem = p_or_style._element
    pPr = elem.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        elem.insert(0, pPr)
    snap = pPr.find(qn("w:snapToGrid"))
    if snap is None:
        snap = OxmlElement("w:snapToGrid")
        pPr.append(snap)
    snap.set(qn("w:val"), "0")


def set_first_line_chars(p_or_style, chars_hundredths: int, fallback_pt: float) -> None:
    """同时写入 firstLineChars（如 200 表示 2 字符）与精确 pt 缩进。"""
    elem = p_or_style._element
    pPr = elem.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        elem.insert(0, pPr)
    ind = pPr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        pPr.append(ind)
    if chars_hundredths == 0:
        ind.set(qn("w:firstLine"), "0")
        ind.set(qn("w:firstLineChars"), "0")
    else:
        ind.set(qn("w:firstLine"), str(int(round(fallback_pt * 20))))
        ind.set(qn("w:firstLineChars"), str(chars_hundredths))


def set_para_format(
    paragraph,
    align: WD_ALIGN_PARAGRAPH = WD_ALIGN_PARAGRAPH.LEFT,
    line_spacing: float = 1.25,
    space_before_pt: float = 0.0,
    space_after_pt: float = 0.0,
    first_line_chars: int = 0,
    first_line_pt: float = 0.0,
    keep_with_next: bool = False,
) -> None:
    """配置段落对齐、多倍行距、段前段后、首行缩进与取消网格对齐。"""
    pf = paragraph.paragraph_format
    pf.alignment = align
    pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    pf.line_spacing = line_spacing
    pf.space_before = Pt(space_before_pt)
    pf.space_after = Pt(space_after_pt)
    pf.keep_with_next = keep_with_next
    set_first_line_chars(paragraph, first_line_chars, first_line_pt)
    disable_snap_to_grid(paragraph)


def set_paragraph_bottom_border(paragraph, sz: str = "6", color: str = "000000") -> None:
    """为段落添加底边框（用于页眉横线）。"""
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = pPr.find(qn("w:pBdr"))
    if pBdr is None:
        pBdr = OxmlElement("w:pBdr")
        pPr.append(pBdr)
    bottom = pBdr.find(qn("w:bottom"))
    if bottom is None:
        bottom = OxmlElement("w:bottom")
        pBdr.append(bottom)
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), sz)
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), color)


def set_page_number_format(section, fmt: str, start: int = 1) -> None:
    """在节属性 w:sectPr 中规范插入 w:pgNumType。"""
    sectPr = section._sectPr
    existing = sectPr.find(qn("w:pgNumType"))
    if existing is not None:
        sectPr.remove(existing)
    pgNumType = OxmlElement("w:pgNumType")
    pgNumType.set(qn("w:fmt"), fmt)
    pgNumType.set(qn("w:start"), str(start))

    # 遵循 OOXML 顺序：置于 pgMar 之后、cols 之前
    cols = sectPr.find(qn("w:cols"))
    if cols is not None:
        cols.addprevious(pgNumType)
    else:
        sectPr.append(pgNumType)


def configure_page_setup(section) -> None:
    """严格设置 A4 纸型、页边距与页眉页脚距边界。"""
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(3.5)
    section.bottom_margin = Cm(2.5)
    section.left_margin = Cm(2.5)
    section.right_margin = Cm(2.5)
    section.header_distance = Cm(1.5)
    section.footer_distance = Cm(1.5)
    section.gutter = Cm(0.0)


def clear_header_or_footer(hf) -> None:
    """清空页眉或页脚的全部段落。"""
    for p in list(hf.paragraphs):
        p._element.getparent().remove(p._element)
    p = hf.add_paragraph()
    set_para_format(p, align=WD_ALIGN_PARAGRAPH.CENTER, line_spacing=1.0)


def populate_standard_header(header) -> None:
    """写入标准页眉：宋体五号（10.5pt）居中、1.25 倍行距、下边框。"""
    for p in list(header.paragraphs):
        p._element.getparent().remove(p._element)
    p = header.add_paragraph()
    set_para_format(
        p,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        line_spacing=1.25,
        space_before_pt=0.0,
        space_after_pt=0.0,
        first_line_chars=0,
    )
    set_paragraph_bottom_border(p, sz="6", color="000000")
    run = p.add_run(HEADER_TEXT)
    set_run_font(run, east_asia="宋体", latin="Times New Roman", size_pt=10.5)


def populate_page_number_footer(footer, preview_text: str = "1") -> None:
    """写入居中页码 PAGE 域，Times New Roman 小五号（9pt）。"""
    for p in list(footer.paragraphs):
        p._element.getparent().remove(p._element)
    p = footer.add_paragraph()
    set_para_format(
        p,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        line_spacing=1.0,
        space_before_pt=0.0,
        space_after_pt=0.0,
        first_line_chars=0,
    )

    def _add_field_run(tag: str, text: str | None = None, attr: tuple[str, str] | None = None):
        r = p.add_run()
        set_run_font(r, east_asia="Times New Roman", latin="Times New Roman", size_pt=9.0)
        el = OxmlElement(tag)
        if attr is not None:
            el.set(qn(attr[0]), attr[1])
        if text is not None:
            el.text = text
            if tag == "w:instrText":
                el.set(qn("xml:space"), "preserve")
        r._r.append(el)

    _add_field_run("w:fldChar", attr=("w:fldCharType", "begin"))
    _add_field_run("w:instrText", text=" PAGE ")
    _add_field_run("w:fldChar", attr=("w:fldCharType", "separate"))
    preview = p.add_run(preview_text)
    set_run_font(preview, east_asia="Times New Roman", latin="Times New Roman", size_pt=9.0)
    _add_field_run("w:fldChar", attr=("w:fldCharType", "end"))


def enable_update_fields_on_open(doc: Document) -> None:
    """开启 Word 打开文档时自动提示更新目录域。"""
    settings = doc.settings.element
    if settings.find(qn("w:updateFields")) is None:
        el = OxmlElement("w:updateFields")
        el.set(qn("w:val"), "true")
        settings.append(el)


def add_page_break_paragraph(doc: Document) -> None:
    """插入显式分页符段落，用于章与章之间另起一页。"""
    p = doc.add_paragraph()
    set_para_format(p, align=WD_ALIGN_PARAGRAPH.LEFT, line_spacing=1.0)
    run = p.add_run()
    br = OxmlElement("w:br")
    br.set(qn("w:type"), "page")
    run._r.append(br)


def add_toc_field(doc: Document) -> None:
    """插入真正的 Word 自动目录域（TOC 1-3 级）。"""
    p = doc.add_paragraph()
    try:
        p.style = doc.styles["TOC 1"]
    except KeyError:
        pass
    set_para_format(
        p,
        align=WD_ALIGN_PARAGRAPH.LEFT,
        line_spacing=1.25,
        space_before_pt=0.0,
        space_after_pt=0.0,
        first_line_chars=0,
    )

    def _append_xml(tag: str, text: str | None = None, attr: tuple[str, str] | None = None):
        r = p.add_run()
        set_run_font(r, east_asia="宋体", latin="Times New Roman", size_pt=12.0)
        el = OxmlElement(tag)
        if attr is not None:
            el.set(qn(attr[0]), attr[1])
        if text is not None:
            el.text = text
            if tag == "w:instrText":
                el.set(qn("xml:space"), "preserve")
        r._r.append(el)

    _append_xml("w:fldChar", attr=("w:fldCharType", "begin"))
    _append_xml("w:instrText", text=' TOC \\o "1-3" \\h \\z \\u ')
    _append_xml("w:fldChar", attr=("w:fldCharType", "separate"))
    tip = p.add_run("（请在 Word 或 WPS 中右键此处选择「更新域」→「更新整个目录」）")
    set_run_font(tip, east_asia="宋体", latin="Times New Roman", size_pt=12.0)
    _append_xml("w:fldChar", attr=("w:fldCharType", "end"))


# ---------------------------------------------------------------------------
# 样式系统初始化
# ---------------------------------------------------------------------------

def configure_styles(doc: Document) -> None:
    """配置正文、标题 1/2/3 与 TOC 1/2/3 全部核心样式。"""
    # 正文 Normal：宋体/TNR 小四 12pt，1.25倍行距，段前段后0，首行缩进2字符，取消网格对齐
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(12.0)
    normal.font.color.rgb = BLACK
    rPr = normal._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), "Times New Roman")
    rFonts.set(qn("w:hAnsi"), "Times New Roman")
    rFonts.set(qn("w:cs"), "Times New Roman")
    rFonts.set(qn("w:eastAsia"), "宋体")

    npf = normal.paragraph_format
    npf.alignment = WD_ALIGN_PARAGRAPH.LEFT
    npf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    npf.line_spacing = 1.25
    npf.space_before = Pt(0.0)
    npf.space_after = Pt(0.0)
    set_first_line_chars(normal, 200, 24.0)
    disable_snap_to_grid(normal)

    heading_specs = [
        ("Heading 1", 15.0, WD_ALIGN_PARAGRAPH.CENTER, 0.0, 12.0, 0),
        ("Heading 2", 14.0, WD_ALIGN_PARAGRAPH.LEFT, 0.0, 0.0, 1),
        ("Heading 3", 12.0, WD_ALIGN_PARAGRAPH.LEFT, 0.0, 0.0, 2),
    ]
    for name, size_pt, align, sb, sa, outline_lvl in heading_specs:
        st = doc.styles[name]
        st.font.name = "Times New Roman"
        st.font.size = Pt(size_pt)
        st.font.bold = False
        st.font.color.rgb = BLACK
        srPr = st._element.get_or_add_rPr()
        srFonts = srPr.find(qn("w:rFonts"))
        if srFonts is None:
            srFonts = OxmlElement("w:rFonts")
            srPr.insert(0, srFonts)
        srFonts.set(qn("w:ascii"), "Times New Roman")
        srFonts.set(qn("w:hAnsi"), "Times New Roman")
        srFonts.set(qn("w:cs"), "Times New Roman")
        srFonts.set(qn("w:eastAsia"), "黑体")

        pf = st.paragraph_format
        pf.alignment = align
        pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        pf.line_spacing = 1.5
        pf.space_before = Pt(sb)
        pf.space_after = Pt(sa)
        pf.keep_with_next = True
        set_first_line_chars(st, 0, 0.0)
        disable_snap_to_grid(st)

        pPr = st._element.get_or_add_pPr()
        ol = pPr.find(qn("w:outlineLvl"))
        if ol is None:
            ol = OxmlElement("w:outlineLvl")
            pPr.append(ol)
        ol.set(qn("w:val"), str(outline_lvl))

    # TOC 1/2/3 样式：宋体/TNR 小四 12pt，1.25倍行距，段前段后0，取消网格对齐
    for idx, left_pt in enumerate((0.0, 12.0, 24.0), start=1):
        toc_name = f"TOC {idx}"
        if toc_name in doc.styles:
            tst = doc.styles[toc_name]
        else:
            from docx.enum.style import WD_STYLE_TYPE
            tst = doc.styles.add_style(toc_name, WD_STYLE_TYPE.PARAGRAPH)
        tst.font.name = "Times New Roman"
        tst.font.size = Pt(12.0)
        tst.font.color.rgb = BLACK
        trPr = tst._element.get_or_add_rPr()
        trFonts = trPr.find(qn("w:rFonts"))
        if trFonts is None:
            trFonts = OxmlElement("w:rFonts")
            trPr.insert(0, trFonts)
        trFonts.set(qn("w:ascii"), "Times New Roman")
        trFonts.set(qn("w:hAnsi"), "Times New Roman")
        trFonts.set(qn("w:cs"), "Times New Roman")
        trFonts.set(qn("w:eastAsia"), "宋体")

        tpf = tst.paragraph_format
        tpf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        tpf.line_spacing = 1.25
        tpf.space_before = Pt(0.0)
        tpf.space_after = Pt(0.0)
        tpf.left_indent = Pt(left_pt)
        set_first_line_chars(tst, 0, 0.0)
        disable_snap_to_grid(tst)


# ---------------------------------------------------------------------------
# 业务排版部件构建函数
# ---------------------------------------------------------------------------

def add_heading_paragraph(doc: Document, level: int, text: str) -> None:
    """按规范写入 标题1/2/3 段落，并显式补齐 run 字体以防样式继承偏差。"""
    style_name = f"Heading {level}"
    p = doc.add_paragraph(style=style_name)
    size_map = {1: 15.0, 2: 14.0, 3: 12.0}
    align_map = {
        1: WD_ALIGN_PARAGRAPH.CENTER,
        2: WD_ALIGN_PARAGRAPH.LEFT,
        3: WD_ALIGN_PARAGRAPH.LEFT,
    }
    sa_map = {1: 12.0, 2: 0.0, 3: 0.0}
    set_para_format(
        p,
        align=align_map[level],
        line_spacing=1.5,
        space_before_pt=0.0,
        space_after_pt=sa_map[level],
        first_line_chars=0,
        keep_with_next=True,
    )
    run = p.add_run(text)
    set_run_font(run, east_asia="黑体", latin="Times New Roman", size_pt=size_map[level], bold=False)


def add_body_paragraph(
    doc: Document,
    segments: Sequence[tuple[str, bool]],
    indent: bool = True,
) -> None:
    """
    写入标准正文段落；segments 为 (文本, 是否上标文献引用) 元组序列。
    正文：宋体/TNR 小四 12pt，1.25 倍行距，段前段后 0，首行缩进 2 字符，取消网格对齐。
    引用上标：Times New Roman 小五号 9pt 上标。
    """
    p = doc.add_paragraph(style="Normal")
    set_para_format(
        p,
        align=WD_ALIGN_PARAGRAPH.LEFT,
        line_spacing=1.25,
        space_before_pt=0.0,
        space_after_pt=0.0,
        first_line_chars=200 if indent else 0,
        first_line_pt=24.0 if indent else 0.0,
    )
    for text, is_cite in segments:
        r = p.add_run(text)
        if is_cite:
            set_run_font(
                r,
                east_asia="Times New Roman",
                latin="Times New Roman",
                size_pt=9.0,
                superscript=True,
            )
        else:
            set_run_font(r, east_asia="宋体", latin="Times New Roman", size_pt=12.0)


def generate_placeholder_diagram_png(width: int = 560, height: int = 200) -> io.BytesIO:
    """使用纯 Python 标准库生成简洁清晰的灰度示意图 PNG，用于合规插图占位。"""
    bg = (248, 250, 252)
    border = (60, 80, 110)
    box_fill = (226, 236, 248)
    accent = (45, 95, 165)

    # 构建 RGB 像素缓冲区
    rows = []
    for y in range(height):
        row = bytearray([0])  # filter type 0
        for x in range(width):
            # 外框
            if x < 2 or x >= width - 2 or y < 2 or y >= height - 2:
                rgb = border
            # 三个流程方块
            elif (
                (40 <= x <= 170 and 55 <= y <= 145)
                or (215 <= x <= 345 and 55 <= y <= 145)
                or (390 <= x <= 520 and 55 <= y <= 145)
            ):
                on_edge = (
                    x in (40, 41, 169, 170, 215, 216, 344, 345, 390, 391, 519, 520)
                    or y in (55, 56, 144, 145)
                )
                rgb = accent if on_edge else box_fill
            # 连接箭头横线
            elif (98 <= y <= 102) and ((171 <= x <= 214) or (346 <= x <= 389)):
                rgb = accent
            # 箭头三角形
            elif (206 <= x <= 214 and abs(y - 100) <= (214 - x)) or (
                381 <= x <= 389 and abs(y - 100) <= (389 - x)
            ):
                rgb = accent
            else:
                rgb = bg
            row.extend(rgb)
        rows.append(bytes(row))

    raw = b"".join(rows)

    def _chunk(chunk_type: bytes, data: bytes) -> bytes:
        crc = zlib.crc32(chunk_type + data) & 0xFFFFFFFF
        return struct.pack(">I", len(data)) + chunk_type + data + struct.pack(">I", crc)

    ihdr = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
    png = (
        b"\x89PNG\r\n\x1a\n"
        + _chunk(b"IHDR", ihdr)
        + _chunk(b"IDAT", zlib.compress(raw, level=9))
        + _chunk(b"IEND", b"")
    )
    return io.BytesIO(png)


def set_cell_borders(cell, **borders) -> None:
    """显式设置单元格边框，参数为 top/bottom/left/right -> (val, sz, color)。"""
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = tcPr.find(qn("w:tcBorders"))
    if tcBorders is None:
        tcBorders = OxmlElement("w:tcBorders")
        tcPr.append(tcBorders)
    for side, spec in borders.items():
        val, sz, color = spec
        el = tcBorders.find(qn(f"w:{side}"))
        if el is None:
            el = OxmlElement(f"w:{side}")
            tcBorders.append(el)
        el.set(qn("w:val"), val)
        if val != "none":
            el.set(qn("w:sz"), sz)
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), color)


def set_table_borders_three_line(table) -> None:
    """设置标准三线表：顶底 1.5 磅（sz=12）、表头下 1 磅（sz=8）、无左右和内部竖线。"""
    tblPr = table._tbl.tblPr
    existing = tblPr.find(qn("w:tblBorders"))
    if existing is not None:
        tblPr.remove(existing)
    tblBorders = parse_xml(
        f"""
        <w:tblBorders {nsdecls("w")}>
            <w:top w:val="single" w:sz="12" w:space="0" w:color="000000"/>
            <w:bottom w:val="single" w:sz="12" w:space="0" w:color="000000"/>
            <w:left w:val="none"/>
            <w:right w:val="none"/>
            <w:insideH w:val="none"/>
            <w:insideV w:val="none"/>
        </w:tblBorders>
        """
    )
    tblPr.append(tblBorders)

    total_rows = len(table.rows)
    for r_idx, row in enumerate(table.rows):
        for cell in row.cells:
            b = {
                "left": ("none", "0", "auto"),
                "right": ("none", "0", "auto"),
            }
            if r_idx == 0:
                b["top"] = ("single", "12", "000000")
                b["bottom"] = ("single", "8", "000000")
            elif r_idx == total_rows - 1:
                b["top"] = ("none", "0", "auto")
                b["bottom"] = ("single", "12", "000000")
            else:
                b["top"] = ("none", "0", "auto")
                b["bottom"] = ("none", "0", "auto")
            set_cell_borders(cell, **b)


def format_caption(kind: str, number: str, title: str) -> str:
    """拼接规范图名/表名：图/表与编号紧排，编号与题名之间保留 1 个中文全角空格。"""
    return f"{kind.strip()}{number.strip()}\u3000{title.strip()}"


def add_three_line_table(
    doc: Document,
    number: str,
    title: str,
    headers: Sequence[str],
    rows_data: Sequence[Sequence[str]],
    col_widths_cm: Sequence[float] | None = None,
) -> None:
    """写入规范表名（在表上，黑体五号居中，表X.Y<全角空格>题名）与标准三线表（行高固定 0.8cm，五号居中）。"""
    caption = format_caption("表", number, title)
    cap = doc.add_paragraph()
    set_para_format(
        cap,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        line_spacing=1.0,
        space_before_pt=12.0,  # 段前 1 行，与上文留一空行
        space_after_pt=0.0,
        first_line_chars=0,
        keep_with_next=True,
    )
    cap_run = cap.add_run(caption)
    set_run_font(cap_run, east_asia="黑体", latin="Times New Roman", size_pt=10.5)

    tbl = doc.add_table(rows=1 + len(rows_data), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False

    all_rows = [headers, *rows_data]
    for r_idx, row_values in enumerate(all_rows):
        row = tbl.rows[r_idx]
        row.height = Cm(0.8)
        row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
        # 显式写入 cantSplit，防止跨页拆行
        trPr = row._tr.get_or_add_trPr()
        if trPr.find(qn("w:cantSplit")) is None:
            trPr.append(OxmlElement("w:cantSplit"))
        if r_idx == 0 and trPr.find(qn("w:tblHeader")) is None:
            trPr.append(OxmlElement("w:tblHeader"))

        for c_idx, val in enumerate(row_values):
            cell = row.cells[c_idx]
            if col_widths_cm and c_idx < len(col_widths_cm):
                cell.width = Cm(col_widths_cm[c_idx])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            set_para_format(
                p,
                align=WD_ALIGN_PARAGRAPH.CENTER,
                line_spacing=1.0,
                space_before_pt=0.0,
                space_after_pt=0.0,
                first_line_chars=0,
            )
            r = p.add_run(val)
            set_run_font(r, east_asia="宋体", latin="Times New Roman", size_pt=10.5)

    set_table_borders_three_line(tbl)

    # 表格与下文留一空行
    spacer = doc.add_paragraph()
    set_para_format(spacer, align=WD_ALIGN_PARAGRAPH.LEFT, line_spacing=1.0)


def add_sample_figure(doc: Document, number: str, title: str) -> None:
    """写入居中插图（嵌入型，与上文留一空行）与图下黑体五号居中图名（图X.Y<全角空格>题名，段后 1 行）。"""
    caption = format_caption("图", number, title)
    fig_p = doc.add_paragraph()
    set_para_format(
        fig_p,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        line_spacing=1.0,
        space_before_pt=12.0,  # 图与上文留一空行
        space_after_pt=0.0,
        first_line_chars=0,
        keep_with_next=True,
    )
    img_stream = generate_placeholder_diagram_png()
    fig_p.add_run().add_picture(img_stream, width=Cm(11.5))

    cap_p = doc.add_paragraph()
    set_para_format(
        cap_p,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        line_spacing=1.0,
        space_before_pt=0.0,
        space_after_pt=12.0,  # 图名段后 1 行（与下文留一空行）
        first_line_chars=0,
    )
    cap_run = cap_p.add_run(caption)
    set_run_font(cap_run, east_asia="黑体", latin="Times New Roman", size_pt=10.5)


def add_numbered_equation(doc: Document, formula_text: str, number_text: str) -> None:
    """用居中制表位 + 右对齐制表位排布公式及行末靠右序号，上下文留半行（6pt）。"""
    p = doc.add_paragraph()
    set_para_format(
        p,
        align=WD_ALIGN_PARAGRAPH.LEFT,
        line_spacing=1.25,
        space_before_pt=6.0,
        space_after_pt=6.0,
        first_line_chars=0,
    )
    # 版心宽度 = 21.0 - 2.5 - 2.5 = 16.0 cm
    tabs = p.paragraph_format.tab_stops
    tabs.add_tab_stop(Cm(8.0), WD_TAB_ALIGNMENT.CENTER)
    tabs.add_tab_stop(Cm(16.0), WD_TAB_ALIGNMENT.RIGHT)

    r1 = p.add_run(f"\t{formula_text}\t{number_text}")
    set_run_font(r1, east_asia="宋体", latin="Times New Roman", size_pt=12.0)


# ---------------------------------------------------------------------------
# 各部件装配函数
# ---------------------------------------------------------------------------

def build_cover(doc: Document, args: argparse.Namespace) -> None:
    """构建第 1 节第 1 页：封面（无页眉、无页码）。"""
    school_cn = doc.add_paragraph()
    set_para_format(
        school_cn,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        line_spacing=1.25,
        space_before_pt=18.0,
        space_after_pt=4.0,
        first_line_chars=0,
    )
    r_cn = school_cn.add_run("贵州黔南经济学院")
    set_run_font(r_cn, east_asia="黑体", latin="Times New Roman", size_pt=26.0, bold=True)

    school_en = doc.add_paragraph()
    set_para_format(
        school_en,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        line_spacing=1.0,
        space_before_pt=0.0,
        space_after_pt=24.0,
        first_line_chars=0,
    )
    r_en = school_en.add_run("GUIZHOU QIANNAN ECONOMIC COLLEGE")
    set_run_font(r_en, east_asia="Times New Roman", latin="Times New Roman", size_pt=12.0, bold=True)

    main_t = doc.add_paragraph()
    set_para_format(
        main_t,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        line_spacing=1.5,
        space_before_pt=12.0,
        space_after_pt=36.0,
        first_line_chars=0,
    )
    r_mt = main_t.add_run("本科毕业论文（设计）")
    set_run_font(r_mt, east_asia="黑体", latin="Times New Roman", size_pt=32.0, bold=True)

    # 封面填写表格（4 列便于姓名/学号、指导教师/职称同行左右分列）
    cover_tbl = doc.add_table(rows=8, cols=4)
    cover_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cover_tbl.autofit = False

    # 清除整表默认边框
    tblPr = cover_tbl._tbl.tblPr
    existing = tblPr.find(qn("w:tblBorders"))
    if existing is not None:
        tblPr.remove(existing)
    tblPr.append(
        parse_xml(
            f"""
            <w:tblBorders {nsdecls("w")}>
                <w:top w:val="none"/><w:bottom w:val="none"/>
                <w:left w:val="none"/><w:right w:val="none"/>
                <w:insideH w:val="none"/><w:insideV w:val="none"/>
            </w:tblBorders>
            """
        )
    )

    widths = [Cm(3.2), Cm(4.6), Cm(2.4), Cm(4.6)]
    single_line_rows = [
        (0, "题　　目", args.title),
        (1, "学　　院", args.college),
        (2, "届　　别", args.grade),
        (3, "专　　业", args.major),
        (4, "班　　级", args.class_name),
        (7, "完成时间", args.date),
    ]
    split_rows = [
        (5, "学生姓名", args.author, "学　号", args.student_id),
        (6, "指导教师", args.advisor, "职　称", args.advisor_title),
    ]

    for r_idx in range(8):
        row = cover_tbl.rows[r_idx]
        row.height = Cm(1.25)
        row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
        for c_idx in range(4):
            row.cells[c_idx].width = widths[c_idx]
            row.cells[c_idx].vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    def _fill_cell(cell, text: str, underline: bool = False) -> None:
        p = cell.paragraphs[0]
        set_para_format(p, align=WD_ALIGN_PARAGRAPH.CENTER, line_spacing=1.25)
        r = p.add_run(text)
        set_run_font(r, east_asia="黑体", latin="Times New Roman", size_pt=16.0)
        if underline:
            set_cell_borders(cell, bottom=("single", "6", "000000"))

    for r_idx, label, value in single_line_rows:
        row = cover_tbl.rows[r_idx]
        _fill_cell(row.cells[0], label, underline=False)
        merged = row.cells[1].merge(row.cells[3])
        _fill_cell(merged, value, underline=True)

    for r_idx, l1, v1, l2, v2 in split_rows:
        row = cover_tbl.rows[r_idx]
        _fill_cell(row.cells[0], l1, underline=False)
        _fill_cell(row.cells[1], v1, underline=True)
        _fill_cell(row.cells[2], l2, underline=False)
        _fill_cell(row.cells[3], v2, underline=True)


def build_statements(doc: Document) -> None:
    """构建第 1 节第 2、3 页：原创性声明与关于使用授权的声明（有页眉、无页码）。"""
    # 原创性声明
    add_page_break_paragraph(doc)
    t1 = doc.add_paragraph()
    set_para_format(t1, align=WD_ALIGN_PARAGRAPH.CENTER, line_spacing=1.5, space_after_pt=12.0)
    set_run_font(t1.add_run("原创性声明"), east_asia="黑体", latin="Times New Roman", size_pt=18.0)

    b1 = doc.add_paragraph()
    set_para_format(b1, align=WD_ALIGN_PARAGRAPH.LEFT, line_spacing=1.25, first_line_chars=200, first_line_pt=30.0)
    set_run_font(
        b1.add_run(
            "本人郑重声明：本人所呈交的毕业论文（设计），是在指导老师的指导下独立进行研究所取得的成果。"
            "毕业论文（设计）中凡引用他人已经发表或未发表的成果、数据、观点等，均已明确注明出处。"
            "除文中已经注明引用的内容外，不包含任何其他个人或集体已经发表或撰写过的科研成果。"
            "对本文的研究成果做出重要贡献的个人和集体，均已在文中以明确方式标明。"
        ),
        east_asia="宋体",
        latin="Times New Roman",
        size_pt=15.0,
    )

    # 批注：“本声明的法律责任由本人承担。”前空 1 行，后空 2 行
    for _ in range(1):
        ep = doc.add_paragraph()
        set_para_format(ep, line_spacing=1.25)
    legal = doc.add_paragraph()
    set_para_format(legal, align=WD_ALIGN_PARAGRAPH.LEFT, line_spacing=1.25, first_line_chars=200, first_line_pt=30.0)
    set_run_font(legal.add_run("本声明的法律责任由本人承担。"), east_asia="宋体", latin="Times New Roman", size_pt=15.0)
    for _ in range(2):
        ep = doc.add_paragraph()
        set_para_format(ep, line_spacing=1.25)

    sig1 = doc.add_paragraph()
    set_para_format(sig1, align=WD_ALIGN_PARAGRAPH.LEFT, line_spacing=1.25, first_line_chars=200, first_line_pt=30.0)
    set_run_font(sig1.add_run("论文作者签名：　　　　　　　　　　日　期："), east_asia="宋体", latin="Times New Roman", size_pt=15.0)

    # 关于使用授权的声明
    add_page_break_paragraph(doc)
    t2 = doc.add_paragraph()
    set_para_format(t2, align=WD_ALIGN_PARAGRAPH.CENTER, line_spacing=1.5, space_after_pt=12.0)
    set_run_font(t2.add_run("关于使用授权的声明"), east_asia="黑体", latin="Times New Roman", size_pt=18.0)

    b2 = doc.add_paragraph()
    set_para_format(b2, align=WD_ALIGN_PARAGRAPH.LEFT, line_spacing=1.25, first_line_chars=200, first_line_pt=30.0)
    set_run_font(
        b2.add_run(
            "本人在指导老师指导下所完成的毕业论文（设计）及相关的资料（包括图纸、试验记录、原始数据、"
            "实物照片、图片、录音带、设计手稿等），知识产权归属贵州黔南经济学院。本人完全了解贵州黔南经济学院"
            "有关保存、使用毕业论文（设计）的规定，本人授权贵州黔南经济学院可以将本毕业论文（设计）的全部或部分"
            "内容编入有关数据库进行检索，可以采用任何复制手段保存和汇编本毕业论文（设计）。如果发表相关成果，"
            "一定征得指导教师同意，且第一署名单位为贵州黔南经济学院。本人离校后使用毕业论文（设计）或与该论文"
            "直接相关的学术论文或成果时，第一署名单位仍然为贵州黔南经济学院。"
        ),
        east_asia="宋体",
        latin="Times New Roman",
        size_pt=15.0,
    )

    # 批注：“论文作者签名”前空 2 行，后空 1 行
    for _ in range(2):
        ep = doc.add_paragraph()
        set_para_format(ep, line_spacing=1.25)
    sig2a = doc.add_paragraph()
    set_para_format(sig2a, align=WD_ALIGN_PARAGRAPH.LEFT, line_spacing=1.25, first_line_chars=200, first_line_pt=30.0)
    set_run_font(sig2a.add_run("论文作者签名：　　　　　　　　　　日　期："), east_asia="宋体", latin="Times New Roman", size_pt=15.0)
    for _ in range(1):
        ep = doc.add_paragraph()
        set_para_format(ep, line_spacing=1.25)
    sig2b = doc.add_paragraph()
    set_para_format(sig2b, align=WD_ALIGN_PARAGRAPH.LEFT, line_spacing=1.25, first_line_chars=200, first_line_pt=30.0)
    set_run_font(sig2b.add_run("指导教师签名：　　　　　　　　　　日　期："), east_asia="宋体", latin="Times New Roman", size_pt=15.0)


def build_front_matter(doc: Document, args: argparse.Namespace) -> None:
    """构建第 2 节：中文摘要、英文摘要、目录（大写罗马页码 I、II、III）。"""
    sec2 = doc.add_section(WD_SECTION.NEW_PAGE)
    configure_page_setup(sec2)
    sec2.different_first_page_header_footer = False
    sec2.header.is_linked_to_previous = False
    sec2.footer.is_linked_to_previous = False
    populate_standard_header(sec2.header)
    populate_page_number_footer(sec2.footer, preview_text="I")
    set_page_number_format(sec2, fmt="upperRoman", start=1)

    # --- 中文摘要 ---
    cn_title = doc.add_paragraph()
    set_para_format(cn_title, align=WD_ALIGN_PARAGRAPH.CENTER, line_spacing=1.5, space_after_pt=12.0)
    set_run_font(cn_title.add_run(args.title), east_asia="黑体", latin="Times New Roman", size_pt=18.0)

    info1 = doc.add_paragraph()
    set_para_format(info1, align=WD_ALIGN_PARAGRAPH.CENTER, line_spacing=1.25, space_after_pt=12.0)
    set_run_font(
        info1.add_run(f"专业：{args.major}　　　　学　　号：{args.student_id}"),
        east_asia="楷体",
        latin="Times New Roman",
        size_pt=12.0,
    )

    info2 = doc.add_paragraph()
    set_para_format(info2, align=WD_ALIGN_PARAGRAPH.CENTER, line_spacing=1.25, space_after_pt=12.0)
    set_run_font(
        info2.add_run(f"学生：{args.author}　　　　指导教师：{args.advisor}"),
        east_asia="楷体",
        latin="Times New Roman",
        size_pt=12.0,
    )

    # 摘要正文（合规示范约 380 汉字，严格落在 300-600 字且 1 页内）
    abs_p1 = doc.add_paragraph()
    set_para_format(abs_p1, align=WD_ALIGN_PARAGRAPH.LEFT, line_spacing=1.25, first_line_chars=0)
    set_run_font(abs_p1.add_run("摘要："), east_asia="黑体", latin="Times New Roman", size_pt=12.0)
    set_run_font(
        abs_p1.add_run(
            "在数字经济与区域协同发展加速推进的背景下，如何科学测度并持续提升区域经济高质量发展水平，"
            "已成为地方治理与产业转型的核心议题。本文以区域经济高质量发展评价体系为研究对象，"
            "立足新发展理念，系统梳理国内外高质量发展测度理论与多指标综合评价方法，构建涵盖创新驱动、"
            "产业协同、绿色低碳、开放共享与民生福祉五个维度的综合评价指标体系。"
        ),
        east_asia="宋体",
        latin="Times New Roman",
        size_pt=12.0,
    )

    abs_p2 = doc.add_paragraph()
    set_para_format(abs_p2, align=WD_ALIGN_PARAGRAPH.LEFT, line_spacing=1.25, first_line_chars=200, first_line_pt=24.0)
    set_run_font(
        abs_p2.add_run(
            "研究选取近十年区域面板统计数据与多源行业数据，综合运用熵权法、主成分分析与空间杜宾模型，"
            "对样本地区的经济高质量发展演进特征、区域差异格局及关键驱动因素进行实证检验。"
            "实证结果表明：样本期区域经济高质量发展指数呈稳步上升趋势，但创新投入强度与数字基础设施"
            "覆盖率在区域间仍存在显著梯度差异；数字要素赋能与产业结构升级对高质量发展具有显著正向促进效应。"
            "最后，结合地方资源禀赋与实证发现，本文从数字基建补短板、特色产业链延伸、要素市场化配置与"
            "绿色绩效考核机制四个方面提出具有可操作性的政策建议，为区域经济提质增效提供决策参考。"
        ),
        east_asia="宋体",
        latin="Times New Roman",
        size_pt=12.0,
    )

    kw_p = doc.add_paragraph()
    set_para_format(
        kw_p,
        align=WD_ALIGN_PARAGRAPH.LEFT,
        line_spacing=1.0,
        space_before_pt=12.0,  # 段前 1 行
        space_after_pt=0.0,
        first_line_chars=0,
    )
    set_run_font(kw_p.add_run("关键词："), east_asia="黑体", latin="Times New Roman", size_pt=10.5)
    set_run_font(
        kw_p.add_run("区域经济；高质量发展；大数据；综合评价"),
        east_asia="宋体",
        latin="Times New Roman",
        size_pt=12.0,
    )

    # --- 英文摘要 ---
    add_page_break_paragraph(doc)
    en_title = doc.add_paragraph()
    set_para_format(en_title, align=WD_ALIGN_PARAGRAPH.CENTER, line_spacing=1.25, space_after_pt=12.0)
    set_run_font(en_title.add_run(args.en_title), east_asia="Times New Roman", latin="Times New Roman", size_pt=18.0, bold=True)

    en_info1 = doc.add_paragraph()
    set_para_format(en_info1, align=WD_ALIGN_PARAGRAPH.CENTER, line_spacing=1.25, space_after_pt=12.0)
    set_run_font(
        en_info1.add_run(f"Major: {args.en_major}        Student ID: {args.student_id}"),
        east_asia="Times New Roman",
        latin="Times New Roman",
        size_pt=12.0,
    )

    en_info2 = doc.add_paragraph()
    set_para_format(en_info2, align=WD_ALIGN_PARAGRAPH.CENTER, line_spacing=1.25, space_after_pt=12.0)
    set_run_font(
        en_info2.add_run(f"Student: {args.en_author}        Instructor: {args.en_advisor}"),
        east_asia="Times New Roman",
        latin="Times New Roman",
        size_pt=12.0,
    )

    en_abs1 = doc.add_paragraph()
    set_para_format(en_abs1, align=WD_ALIGN_PARAGRAPH.LEFT, line_spacing=1.25, first_line_chars=0)
    set_run_font(en_abs1.add_run("Abstract: "), east_asia="Times New Roman", latin="Times New Roman", size_pt=12.0, bold=True)
    set_run_font(
        en_abs1.add_run(
            "Against the backdrop of rapid digital economic expansion and coordinated regional development, "
            "scientifically measuring and improving high-quality regional economic development has become a "
            "central issue for local governance and industrial transformation. Guided by the new development "
            "philosophy, this thesis constructs a comprehensive evaluation index system covering innovation "
            "drive, industrial synergy, green transition, openness, and public welfare."
        ),
        east_asia="Times New Roman",
        latin="Times New Roman",
        size_pt=12.0,
    )

    en_abs2 = doc.add_paragraph()
    set_para_format(en_abs2, align=WD_ALIGN_PARAGRAPH.LEFT, line_spacing=1.25, first_line_chars=200, first_line_pt=24.0)
    set_run_font(
        en_abs2.add_run(
            "Using ten-year regional panel statistics and multi-source industry datasets, this study applies "
            "the entropy weight method, principal component analysis, and spatial econometric modeling to "
            "examine spatiotemporal evolution and key driving factors. Empirical findings reveal a steady "
            "upward trajectory accompanied by significant regional gradients in innovation intensity and "
            "digital infrastructure. Targeted policy recommendations are proposed to support sustained "
            "quality improvement."
        ),
        east_asia="Times New Roman",
        latin="Times New Roman",
        size_pt=12.0,
    )

    en_kw = doc.add_paragraph()
    set_para_format(
        en_kw,
        align=WD_ALIGN_PARAGRAPH.LEFT,
        line_spacing=1.0,
        space_before_pt=12.0,  # 段前 1 行
        space_after_pt=0.0,
        first_line_chars=0,
    )
    set_run_font(en_kw.add_run("Key words: "), east_asia="Times New Roman", latin="Times New Roman", size_pt=12.0, bold=True)
    set_run_font(
        en_kw.add_run("Regional economy; High-quality development; Big data; Comprehensive evaluation"),
        east_asia="Times New Roman",
        latin="Times New Roman",
        size_pt=12.0,
    )

    # --- 目录 ---
    add_page_break_paragraph(doc)
    toc_title = doc.add_paragraph()
    set_para_format(toc_title, align=WD_ALIGN_PARAGRAPH.CENTER, line_spacing=1.5, space_after_pt=12.0)
    set_run_font(toc_title.add_run("目　录"), east_asia="宋体", latin="Times New Roman", size_pt=18.0, bold=True)
    add_toc_field(doc)


def build_main_body_and_back_matter(doc: Document, mode: str) -> None:
    """构建第 3 节：绪论 → 正文各章 → 结论 → 参考文献 → 附录 → 致谢（阿拉伯页码从 1 起）。"""
    sec3 = doc.add_section(WD_SECTION.NEW_PAGE)
    configure_page_setup(sec3)
    sec3.different_first_page_header_footer = False
    sec3.header.is_linked_to_previous = False
    sec3.footer.is_linked_to_previous = False
    populate_standard_header(sec3.header)
    populate_page_number_footer(sec3.footer, preview_text="1")
    set_page_number_format(sec3, fmt="decimal", start=1)

    is_sci = mode == "science"

    # --- 绪论（正文第 1 页） ---
    add_heading_paragraph(doc, 1, "绪　论")
    add_body_paragraph(
        doc,
        [
            ("随着我国经济由高速增长阶段转向高质量发展阶段，区域发展评价标准正从单一规模扩张向质量效益并重转变", False),
            ("[1]", True),
            ("。现有研究普遍指出，数字要素的深度渗透能够显著降低市场交易成本、提升全要素生产率并优化产业空间布局", False),
            ("[2,3]", True),
            ("。本章简要阐述本文的选题背景、研究意义、研究内容与技术路线，为后续理论分析与实证检验奠定基础。", False),
        ],
    )
    add_body_paragraph(
        doc,
        [
            ("本文拟重点解决三个核心问题：其一，如何基于大数据视角构建兼具科学性与可获得性的区域经济高质量发展评价指标体系；"
             "其二，样本区域高质量发展的时空分异特征及演进规律如何；其三，数字基础设施与产业协同升级对高质量发展的影响机制是什么。", False),
        ],
    )

    # --- 第 1 章 ---
    add_page_break_paragraph(doc)
    add_heading_paragraph(doc, 1, "1　文献综述与理论基础" if is_sci else "一、文献综述与理论基础")
    add_heading_paragraph(doc, 2, "1.1　国内外研究现状" if is_sci else "（一）国内外研究现状")
    add_body_paragraph(
        doc,
        [
            ("国外学者早期主要围绕经济增长质量与可持续福利指标展开探索，强调全要素生产率、人力资本与制度环境对长期增长的决定作用", False),
            ("[4,5]", True),
            ("。国内学者则紧密结合新发展理念，从创新、协调、绿色、开放、共享五个维度构建多层次综合测度框架", False),
            ("[6-8]", True),
            ("。", False),
        ],
    )
    add_heading_paragraph(doc, 3, "1.1.1　指标测度方法演进" if is_sci else "1、指标测度方法演进")
    add_body_paragraph(
        doc,
        [
            ("在权重赋值方面，客观赋权法（如熵权法、主成分分析法）有效减少了主观判断偏差，而主客观组合赋权则能兼顾专家经验与数据离散特征", False),
            ("[9]", True),
            ("。本文结合研究样本的数据特性，选用改进熵权法测算各维度指标权重。", False),
        ],
    )

    # --- 第 2 章（含合规图、标准三线表与编号公式） ---
    add_page_break_paragraph(doc)
    add_heading_paragraph(doc, 1, "2　研究设计与实证分析" if is_sci else "二、研究设计与实证分析")
    add_heading_paragraph(doc, 2, "2.1　研究框架与指标构建" if is_sci else "（一）研究框架与指标构建")
    add_body_paragraph(
        doc,
        [
            ("本研究遵循“理论建构—数据治理—权重测算—实证检验—政策建议”的闭环研究逻辑，具体研究技术路线如图2.1所示", False),
            ("[10]", True),
            ("。", False),
        ],
    )
    add_sample_figure(doc, "2.1", "区域经济高质量发展评价总体研究框架")

    add_heading_paragraph(doc, 2, "2.2　指标权重与模型设定" if is_sci else "（二）指标权重与模型设定")
    add_body_paragraph(
        doc,
        [
            ("依据科学性、系统性与数据可得性原则，本文选取五个一级维度构建综合评价体系，各维度权重与指标方向如表2.1所示", False),
            ("[11,12]", True),
            ("。", False),
        ],
    )
    add_three_line_table(
        doc,
        number="2.1",
        title="区域经济高质量发展评价一级维度与权重分布",
        headers=["一级维度", "核心表征指标", "指标方向", "权重占比"],
        rows_data=[
            ["创新驱动", "R&D 经费投入强度、万人专利授权量", "正向", "0.26"],
            ["产业协同", "第三产业占比、泰尔指数倒数", "正向", "0.22"],
            ["绿色低碳", "单位 GDP 能耗、优良空气天数比例", "负向/正向", "0.20"],
            ["开放共享", "外贸依存度、城乡居民收入比", "正向/负向", "0.17"],
            ["民生福祉", "人均财政教育支出、医疗床位密度", "正向", "0.15"],
        ],
        col_widths_cm=[3.2, 6.8, 3.0, 3.0],
    )
    add_body_paragraph(
        doc,
        [
            ("综合发展指数由标准化后的各指标得分与对应权重线性加权求得，其数学表达式如式（2.1）所示：", False),
        ],
    )
    add_numbered_equation(doc, "S_i = Σ (w_j × x_ij)    (i = 1, 2, ..., n; j = 1, 2, ..., m)", "（2.1）")
    add_body_paragraph(
        doc,
        [
            ("式（2.1）中，S_i 表示第 i 个区域的高质量发展综合得分，w_j 为第 j 项指标的熵权系数，x_ij 为标准化后的指标数值。", False),
        ],
    )

    # --- 第 3 章 ---
    add_page_break_paragraph(doc)
    add_heading_paragraph(doc, 1, "3　结果讨论与对策建议" if is_sci else "三、结果讨论与对策建议")
    add_heading_paragraph(doc, 2, "3.1　主要实证发现" if is_sci else "（一）主要实证发现")
    add_body_paragraph(
        doc,
        [
            ("实证测算结果显示，样本期内区域经济高质量发展总体水平持续跃升，创新驱动与绿色低碳维度贡献率提升最为显著", False),
            ("[13]", True),
            ("。进一步异质性检验表明，数字基础设施建设滞后地区在要素集聚与产业转型速度上明显弱于核心城市圈", False),
            ("[14,15]", True),
            ("。", False),
        ],
    )
    add_heading_paragraph(doc, 2, "3.2　政策建议" if is_sci else "（二）政策建议")
    add_body_paragraph(
        doc,
        [
            ("基于上述实证结论，地方政府应优先补齐算力与工业互联网等新型基础设施短板，强化产学研协同创新激励，"
             "推动传统优势产业绿色化数字化双转型，同时完善区域间利益共享与生态补偿机制。", False),
        ],
    )

    # --- 结论 ---
    add_page_break_paragraph(doc)
    add_heading_paragraph(doc, 1, "结　论")
    add_body_paragraph(
        doc,
        [
            ("本文围绕区域经济高质量发展综合评价问题开展了系统理论梳理与实证检验，得出以下主要结论："
             "第一，基于五大维度构建的综合评价指标体系能够客观刻画区域经济质量演进轨迹；"
             "第二，数字要素赋能与产业结构高级化是驱动高质量发展的关键引擎；"
             "第三，分区域、分阶段实施精准政策干预是缩小区域质量差距的现实路径。"
             "后续研究将进一步引入微观企业大数据，提升指标测度的颗粒度与动态响应能力。", False),
        ],
    )

    # --- 参考文献（15 条合规 GB/T 7714，含 8 条期刊 [J]，其中 3 条外文期刊） ---
    add_page_break_paragraph(doc)
    add_heading_paragraph(doc, 1, "参考文献")
    references = [
        "[1] 金碚. 关于“高质量发展”的经济学研究[J]. 中国工业经济, 2018(4): 5-18.",
        "[2] 赵涛, 张智, 梁上坤. 数字经济、创业活跃度与高质量发展: 来自中国城市的经验证据[J]. 管理世界, 2020, 36(10): 65-76.",
        "[3] 任保平, 李禹墨. 新时代我国高质量发展评判体系的构建及其转型路径[J]. 陕西师范大学学报(哲学社会科学版), 2018, 47(3): 105-113.",
        "[4] BARRO R J. Quantity and quality of economic growth[J]. Journal of Economic Growth, 2002, 7(2): 135-156.",
        "[5] BRYNJOLFSSON E, ROCK D, SYVERSON C. Artificial intelligence and the modern productivity paradox[J]. American Economic Journal: Macroeconomics, 2021, 13(1): 333-372.",
        "[6] 魏敏, 李书昊. 新时代中国经济高质量发展水平的测度研究[J]. 数量经济技术经济研究, 2018, 35(11): 3-20.",
        "[7] 马茹, 罗晖, 王宏伟, 等. 中国区域经济高质量发展评价指标体系及测度研究[J]. 中国软科学, 2019(7): 60-67.",
        "[8] GOLDMAN M, SMITH R, CHEN L, et al. Digital infrastructure and regional productivity convergence in emerging economies[J]. World Development, 2023, 162: 106128.",
        "[9] 蒋有绪, 郭泉水, 马娟, 等. 中国森林群落分类及其群落学特征[M]. 北京: 科学出版社, 1998.",
        "[10] 张军扩, 侯永志, 刘培林, 等. 高质量发展的目标要求和战略路径[M]. 北京: 人民出版社, 2019.",
        "[11] 李明华. 大数据驱动的区域经济评价模型优化研究[D]. 贵阳: 贵州财经大学, 2022.",
        "[12] 中国区域科学协会. 第十届中国区域经济高质量发展学术研讨会论文集[C]. 北京: 经济管理出版社, 2023.",
        "[13] 国家统计局. 2024年中国统计年鉴综合发展报告[R]. 北京: 中国统计出版社, 2024.",
        "[14] 王晓东. 以数字新质生产力赋能区域协同发展[N]. 经济日报, 2024-06-18(5).",
        "[15] 国家信息中心. 中国数字经济发展研究报告(2024)[EB/OL]. (2024-08-10)[2025-03-15]. http://www.sic.gov.cn/report/20240810.html.",
    ]
    for ref in references:
        rp = doc.add_paragraph()
        set_para_format(
            rp,
            align=WD_ALIGN_PARAGRAPH.LEFT,
            line_spacing=1.25,
            space_before_pt=0.0,
            space_after_pt=0.0,
            first_line_chars=0,
        )
        set_run_font(rp.add_run(ref), east_asia="宋体", latin="Times New Roman", size_pt=10.5)

    # --- 附录（可选） ---
    add_page_break_paragraph(doc)
    add_heading_paragraph(doc, 1, "附录一　指标数据来源与计算说明")
    add_body_paragraph(
        doc,
        [
            ("本附录列出论文实证分析所涉及原始指标的统计口径与极差标准化公式。若最终论文无需附录，可将本页整页删除并重新更新目录。", False),
        ],
    )

    # --- 致谢（不可省略） ---
    add_page_break_paragraph(doc)
    add_heading_paragraph(doc, 1, "致　谢")
    add_body_paragraph(
        doc,
        [
            ("光阴荏苒，四年本科求学生涯即将画上句号。本篇毕业论文从选题构思、文献检索、实证建模到最终定稿，"
             "始终得到指导教师的悉心指导与严格把关，在此谨向指导教师致以最诚挚的谢意。", False),
        ],
    )
    add_body_paragraph(
        doc,
        [
            ("同时，感谢学院各位授课教师在专业学习中给予的启发与教诲，也感谢同窗好友在数据整理与论文讨论过程中提供的无私帮助。", False),
        ],
    )


def build_thesis_docx(args: argparse.Namespace) -> Path:
    """装配完整合规论文模板并写入磁盘。"""
    doc = Document()
    enable_update_fields_on_open(doc)
    configure_styles(doc)

    # 第 1 节：封面（首页不同，无页眉无页码）+ 两份声明（有页眉无页码）
    sec1 = doc.sections[0]
    configure_page_setup(sec1)
    sec1.different_first_page_header_footer = True
    clear_header_or_footer(sec1.first_page_header)
    clear_header_or_footer(sec1.first_page_footer)
    populate_standard_header(sec1.header)
    clear_header_or_footer(sec1.footer)

    build_cover(doc, args)
    build_statements(doc)
    build_front_matter(doc, args)
    build_main_body_and_back_matter(doc, args.mode)

    out_path = Path(args.output).resolve()
    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))
    return out_path


def parse_args(argv: Iterable[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="生成符合《附件9 贵州黔南经济学院本科毕业论文（设计）撰写规范》的合规 .docx 模板"
    )
    parser.add_argument(
        "-o", "--output",
        default="qiannan_thesis_template.docx",
        help="输出 .docx 文件路径（默认：qiannan_thesis_template.docx）",
    )
    parser.add_argument(
        "--mode",
        choices=("science", "humanities"),
        default="science",
        help="章节编号体系：science（理工类 1/1.1/1.1.1）或 humanities（文科类 一、/（一）/1、）",
    )
    parser.add_argument("--title", default="基于大数据的区域经济高质量发展评价研究", help="中文题目（≤25汉字）")
    parser.add_argument(
        "--en-title",
        default="Evaluation of High-Quality Regional Economic Development Based on Big Data",
        help="外文题目（≤15实词）",
    )
    parser.add_argument("--college", default="经济学院", help="学院名称")
    parser.add_argument("--grade", default="2026届", help="届别")
    parser.add_argument("--major", default="经济学", help="专业名称")
    parser.add_argument("--en-major", default="Economics", help="英文专业名称")
    parser.add_argument("--class-name", default="经济 2201 班", help="班级")
    parser.add_argument("--author", default="张三", help="学生姓名")
    parser.add_argument("--en-author", default="Zhang San", help="英文学生姓名")
    parser.add_argument("--student-id", default="202210110101", help="学号")
    parser.add_argument("--advisor", default="李四", help="指导教师（两位用 张三/李四）")
    parser.add_argument("--en-advisor", default="Li Si", help="英文指导教师")
    parser.add_argument("--advisor-title", default="副教授", help="指导教师职称")
    parser.add_argument("--date", default="2026年5月10日", help="完成时间")
    return parser.parse_args(list(argv) if argv is not None else None)


def main(argv: Iterable[str] | None = None) -> int:
    args = parse_args(argv)
    out = build_thesis_docx(args)
    print(f"[完成] 已生成合规模板：{out}")
    print(f"       编号模式：{args.mode} | 三节分节：是 | TOC 域：已插入 | 三线表：已插入")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
