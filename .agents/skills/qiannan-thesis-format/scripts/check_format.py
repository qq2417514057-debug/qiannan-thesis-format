#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
贵州黔南经济学院本科毕业论文（设计）.docx 格式自动体检脚本。
逐项核查页面设置、三节分节与页眉页码、样式与网格对齐、结构部件与遗留占位符、
题目与摘要关键词硬指标、图表位置与三线表边框行高、参考文献数量格式及正文引用上标。
输出 [通过] / [警告] / [不通过] 清单与汇总；存在任意 [不通过] 项时返回退出码 1。
"""

from __future__ import annotations

import argparse
import re
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

from docx import Document
from docx.enum.table import WD_ROW_HEIGHT_RULE, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn


EXPECTED_HEADER = "贵州黔南经济学院本科毕业论文（设计）"
FORBIDDEN_MARKERS = (
    "阅后删除此文本框",
    "贵州财经大学商务学院",
    "**学院",
)
EN_FUNCTION_WORDS = {
    "a", "an", "the", "of", "in", "on", "at", "to", "for", "by", "with",
    "and", "or", "nor", "but", "as", "from", "into", "onto", "about",
    "between", "through", "over", "under", "after", "before", "during",
    "within", "without", "among", "upon", "per", "via", "than",
}

SONG_ALIASES = {"宋体", "SimSun", "NSimSun", "新宋体"}
HEI_ALIASES = {"黑体", "SimHei"}
TNR_ALIASES = {"Times New Roman"}


@dataclass
class CheckResult:
    status: str  # PASS | WARN | FAIL
    category: str
    item: str
    detail: str


class ThesisChecker:
    def __init__(self, docx_path: Path) -> None:
        self.docx_path = docx_path
        self.doc = Document(str(docx_path))
        self.results: list[CheckResult] = []

    def add(self, status: str, category: str, item: str, detail: str) -> None:
        self.results.append(CheckResult(status, category, item, detail))

    def pass_(self, cat: str, item: str, detail: str) -> None:
        self.add("PASS", cat, item, detail)

    def warn(self, cat: str, item: str, detail: str) -> None:
        self.add("WARN", cat, item, detail)

    def fail(self, cat: str, item: str, detail: str) -> None:
        self.add("FAIL", cat, item, detail)

    # ------------------------------------------------------------------
    # XML 解析工具
    # ------------------------------------------------------------------

    @staticmethod
    def _emu_to_cm(emu: int | None) -> float | None:
        if emu is None:
            return None
        return round(emu / 360000.0, 2)

    @staticmethod
    def _has_page_field(hf) -> bool:
        xml = hf._element.xml
        return bool(re.search(r"PAGE\b", xml)) and (
            "fldChar" in xml or "fldSimple" in xml
        )

    @staticmethod
    def _get_run_fonts(run, style_elem=None) -> tuple[str | None, str | None]:
        """提取 (eastAsia, latin) 字体，必要时回退到段落样式。"""
        ea = None
        latin = None
        rPr = run._r.find(qn("w:rPr"))
        if rPr is not None:
            rf = rPr.find(qn("w:rFonts"))
            if rf is not None:
                ea = rf.get(qn("w:eastAsia"))
                latin = rf.get(qn("w:ascii")) or rf.get(qn("w:hAnsi"))
        if run.font.name and not latin:
            latin = run.font.name
        if style_elem is not None and (not ea or not latin):
            srPr = style_elem.find(qn("w:rPr"))
            if srPr is not None:
                srf = srPr.find(qn("w:rFonts"))
                if srf is not None:
                    ea = ea or srf.get(qn("w:eastAsia"))
                    latin = latin or srf.get(qn("w:ascii")) or srf.get(qn("w:hAnsi"))
        return ea, latin

    @staticmethod
    def _get_run_size_pt(run, style=None) -> float | None:
        if run.font.size is not None:
            return round(run.font.size.pt, 1)
        if style is not None and style.font is not None and style.font.size is not None:
            return round(style.font.size.pt, 1)
        return None

    @staticmethod
    def _get_snap_to_grid(elem) -> str | None:
        pPr = elem.find(qn("w:pPr"))
        if pPr is None:
            return None
        snap = pPr.find(qn("w:snapToGrid"))
        if snap is None:
            return None
        return snap.get(qn("w:val"), "1")

    @staticmethod
    def _get_first_line_indent_info(p) -> tuple[int | None, float | None]:
        """返回 (firstLineChars, firstLine_pt)，若段落未设则回退样式。"""
        for elem in (p._element, p.style._element if p.style is not None else None):
            if elem is None:
                continue
            pPr = elem.find(qn("w:pPr"))
            if pPr is None:
                continue
            ind = pPr.find(qn("w:ind"))
            if ind is not None:
                flc = ind.get(qn("w:firstLineChars"))
                fl = ind.get(qn("w:firstLine"))
                flc_i = int(flc) if flc is not None else None
                fl_pt = round(int(fl) / 20.0, 1) if fl is not None else None
                if flc_i is not None or fl_pt is not None:
                    return flc_i, fl_pt
        return None, None

    @staticmethod
    def _get_effective_line_spacing(p) -> float | None:
        for obj in (p, p.style):
            if obj is None:
                continue
            ls = obj.paragraph_format.line_spacing
            if isinstance(ls, (int, float)):
                return round(float(ls), 2)
        return None

    @staticmethod
    def _get_effective_spacing_pt(p) -> tuple[float, float]:
        sb = p.paragraph_format.space_before
        sa = p.paragraph_format.space_after
        if sb is None and p.style is not None:
            sb = p.style.paragraph_format.space_before
        if sa is None and p.style is not None:
            sa = p.style.paragraph_format.space_after
        return (
            round(sb.pt, 1) if sb is not None else 0.0,
            round(sa.pt, 1) if sa is not None else 0.0,
        )

    @staticmethod
    def _get_effective_alignment(p):
        if p.alignment is not None:
            return p.alignment
        if p.style is not None and p.style.paragraph_format.alignment is not None:
            return p.style.paragraph_format.alignment
        return WD_ALIGN_PARAGRAPH.LEFT

    @staticmethod
    def _paragraph_has_page_break(p) -> bool:
        for br in p._element.findall(".//" + qn("w:br")):
            if br.get(qn("w:type")) == "page":
                return True
        if p.paragraph_format.page_break_before:
            return True
        return False

    @staticmethod
    def _paragraph_has_section_break(p) -> bool:
        pPr = p._element.find(qn("w:pPr"))
        return pPr is not None and pPr.find(qn("w:sectPr")) is not None

    @staticmethod
    def _paragraph_has_drawing(p) -> bool:
        return bool(
            p._element.findall(".//" + qn("w:drawing"))
            or p._element.findall(".//" + qn("w:pict"))
        )

    def _iter_body_blocks(self) -> list[tuple[str, object, int]]:
        """按文档物理顺序返回 (kind: 'p'|'tbl', obj, section_index)。"""
        blocks: list[tuple[str, object, int]] = []
        p_map = {p._element: p for p in self.doc.paragraphs}
        t_map = {t._element: t for t in self.doc.tables}
        sec_idx = 0
        for child in self.doc.element.body:
            if child in p_map:
                p = p_map[child]
                blocks.append(("p", p, sec_idx))
                if self._paragraph_has_section_break(p):
                    sec_idx += 1
            elif child in t_map:
                blocks.append(("tbl", t_map[child], sec_idx))
        return blocks

    # ------------------------------------------------------------------
    # 1. 页面设置检查
    # ------------------------------------------------------------------

    def check_page_setup(self) -> None:
        cat = "页面设置"
        bad_paper = []
        bad_margins = []
        bad_hf_dist = []
        for idx, sec in enumerate(self.doc.sections, start=1):
            w = self._emu_to_cm(sec.page_width)
            h = self._emu_to_cm(sec.page_height)
            if w is None or h is None or abs(w - 21.0) > 0.2 or abs(h - 29.7) > 0.2:
                bad_paper.append(f"第{idx}节({w}×{h}cm)")

            t = self._emu_to_cm(sec.top_margin)
            b = self._emu_to_cm(sec.bottom_margin)
            l = self._emu_to_cm(sec.left_margin)
            r = self._emu_to_cm(sec.right_margin)
            if (
                t is None or b is None or l is None or r is None
                or abs(t - 3.5) > 0.08
                or abs(b - 2.5) > 0.08
                or abs(l - 2.5) > 0.08
                or abs(r - 2.5) > 0.08
            ):
                bad_margins.append(f"第{idx}节(上{t}/下{b}/左{l}/右{r}cm)")

            hd = self._emu_to_cm(sec.header_distance)
            fd = self._emu_to_cm(sec.footer_distance)
            if hd is None or fd is None or abs(hd - 1.5) > 0.08 or abs(fd - 1.5) > 0.08:
                bad_hf_dist.append(f"第{idx}节(页眉{hd}/页脚{fd}cm)")

        if not bad_paper:
            self.pass_(cat, "纸型 A4", f"全部 {len(self.doc.sections)} 节均为 A4 (21.0×29.7cm)")
        else:
            self.fail(cat, "纸型 A4", f"存在非 A4 纸型：{', '.join(bad_paper)}")

        if not bad_margins:
            self.pass_(cat, "页边距", "全部节满足 上3.5/下2.5/左2.5/右2.5cm")
        else:
            self.fail(cat, "页边距", f"页边距不合规（应为上3.5/下2.5/左2.5/右2.5cm）：{', '.join(bad_margins)}")

        if not bad_hf_dist:
            self.pass_(cat, "页眉页脚距边界", "全部节满足 页眉1.5cm / 页脚1.5cm")
        else:
            self.fail(cat, "页眉页脚距边界", f"距边界不合规（应为 1.5cm）：{', '.join(bad_hf_dist)}")

    # ------------------------------------------------------------------
    # 2. 三节分节、页眉与页码体系检查
    # ------------------------------------------------------------------

    def _check_header_obj(self, header, label: str) -> str | None:
        text = "".join(p.text for p in header.paragraphs).strip()
        if text != EXPECTED_HEADER:
            return f"{label}页眉内容为「{text}」，应为「{EXPECTED_HEADER}」"
        for p in header.paragraphs:
            if not p.text.strip():
                continue
            if self._get_effective_alignment(p) != WD_ALIGN_PARAGRAPH.CENTER:
                return f"{label}页眉未居中"
            for run in p.runs:
                if not run.text.strip():
                    continue
                ea, _ = self._get_run_fonts(run, p.style._element if p.style else None)
                sz = self._get_run_size_pt(run, p.style)
                if ea and ea not in SONG_ALIASES:
                    return f"{label}页眉字体为 {ea}，应为宋体"
                if sz is None or abs(sz - 10.5) > 0.5:
                    return f"{label}页眉字号为 {sz}pt，应为五号(10.5pt)"
        return None

    def _check_footer_page_num_style(self, footer, label: str) -> str | None:
        if not self._has_page_field(footer):
            return f"{label}页脚缺少 PAGE 页码域"
        for p in footer.paragraphs:
            if not ("PAGE" in p._element.xml or p.text.strip()):
                continue
            if self._get_effective_alignment(p) != WD_ALIGN_PARAGRAPH.CENTER:
                return f"{label}页码未居中"
            for run in p.runs:
                rPr = run._r.find(qn("w:rPr"))
                if rPr is None and not run.text.strip():
                    continue
                _, latin = self._get_run_fonts(run, p.style._element if p.style else None)
                sz = self._get_run_size_pt(run, p.style)
                if latin and latin not in TNR_ALIASES:
                    return f"{label}页码字体为 {latin}，应为 Times New Roman"
                if sz is not None and abs(sz - 9.0) > 0.5:
                    return f"{label}页码字号为 {sz}pt，应为小五号(9pt)"
        return None

    def check_sections_headers_footers(self) -> None:
        cat = "分节与页眉页码"
        n_sec = len(self.doc.sections)
        if n_sec < 3:
            self.fail(cat, "三节分节结构", f"当前仅 {n_sec} 节，必须至少使用 3 节实现（封面不编、摘要目录罗马、正文阿拉伯1）")
            return
        elif n_sec == 3:
            self.pass_(cat, "三节分节结构", "检测到标准 3 节结构（分节符分隔）")
        else:
            self.warn(cat, "三节分节结构", f"检测到 {n_sec} 节（标准推荐 3 节），将按前 3 节规则重点核查")

        s1, s2, s3 = self.doc.sections[0], self.doc.sections[1], self.doc.sections[2]

        # 第 1 节：封面无页眉、整节无页码
        s1_cover_hdr = (
            "".join(p.text for p in s1.first_page_header.paragraphs).strip()
            if s1.different_first_page_header_footer
            else "".join(p.text for p in s1.header.paragraphs).strip()
        )
        s1_has_pg = self._has_page_field(s1.footer) or (
            s1.different_first_page_header_footer and self._has_page_field(s1.first_page_footer)
        )
        if s1_cover_hdr or s1_has_pg:
            reasons = []
            if s1_cover_hdr:
                reasons.append(f"封面出现页眉「{s1_cover_hdr}」")
            if s1_has_pg:
                reasons.append("第1节（封面/声明）出现页码域")
            self.fail(cat, "封面无页眉无页码", "；".join(reasons))
        else:
            self.pass_(cat, "封面无页眉无页码", "第1节封面无页眉且封面与声明页不编页码")

        # 第 2 节：大写罗马页码
        pg2 = s2._sectPr.find(qn("w:pgNumType"))
        fmt2 = pg2.get(qn("w:fmt")) if pg2 is not None else None
        err2 = self._check_footer_page_num_style(s2.footer, "第2节")
        if fmt2 != "upperRoman" or err2:
            detail = []
            if fmt2 != "upperRoman":
                detail.append(f"页码格式为 {fmt2}，应为 upperRoman(大写罗马)")
            if err2:
                detail.append(err2)
            self.fail(cat, "摘要与目录大写罗马页码", "；".join(detail))
        else:
            self.pass_(cat, "摘要与目录大写罗马页码", "第2节页码为大写罗马数字(I、II…)，居中，TNR 小五号(9pt)")

        # 第 3 节：阿拉伯数字从 1 起始
        pg3 = s3._sectPr.find(qn("w:pgNumType"))
        fmt3 = pg3.get(qn("w:fmt")) if pg3 is not None else None
        start3 = pg3.get(qn("w:start")) if pg3 is not None else None
        err3 = self._check_footer_page_num_style(s3.footer, "第3节")
        if fmt3 != "decimal" or start3 != "1" or err3:
            detail = []
            if fmt3 != "decimal":
                detail.append(f"页码格式为 {fmt3}，应为 decimal(阿拉伯数字)")
            if start3 != "1":
                detail.append(f"起始页码为 {start3}，应强制从 1 开始")
            if err3:
                detail.append(err3)
            self.fail(cat, "正文阿拉伯页码从1起始", "；".join(detail))
        else:
            self.pass_(cat, "正文阿拉伯页码从1起始", "第3节页码为阿拉伯数字且从 1 起编，居中，TNR 小五号(9pt)")

        # 页眉核查（第 2、3 节）
        hdr_errs = []
        for idx, sec in ((2, s2), (3, s3)):
            e = self._check_header_obj(sec.header, f"第{idx}节")
            if e:
                hdr_errs.append(e)
        if hdr_errs:
            self.fail(cat, "页眉文本与格式", "；".join(hdr_errs))
        else:
            self.pass_(cat, "页眉文本与格式", f"页眉为「{EXPECTED_HEADER}」，宋体五号(10.5pt)居中")

    # ------------------------------------------------------------------
    # 3. 样式、正文段落与章节分页检查
    # ------------------------------------------------------------------

    def check_styles_and_headings(self) -> None:
        cat = "样式与正文"
        # Normal 样式检查
        normal = self.doc.styles["Normal"]
        n_errs = []
        nrPr = normal._element.find(qn("w:rPr"))
        ea = latin = None
        if nrPr is not None:
            nrf = nrPr.find(qn("w:rFonts"))
            if nrf is not None:
                ea = nrf.get(qn("w:eastAsia"))
                latin = nrf.get(qn("w:ascii")) or nrf.get(qn("w:hAnsi"))
        nsz = round(normal.font.size.pt, 1) if normal.font.size else None
        nls = normal.paragraph_format.line_spacing
        nsb = round(normal.paragraph_format.space_before.pt, 1) if normal.paragraph_format.space_before else 0.0
        nsa = round(normal.paragraph_format.space_after.pt, 1) if normal.paragraph_format.space_after else 0.0
        nsnap = self._get_snap_to_grid(normal._element)

        if ea not in SONG_ALIASES:
            n_errs.append(f"中文字体={ea}(应为宋体)")
        if latin not in TNR_ALIASES:
            n_errs.append(f"西文字体={latin}(应为Times New Roman)")
        if nsz is None or abs(nsz - 12.0) > 0.5:
            n_errs.append(f"字号={nsz}pt(应为小四12pt)")
        if not isinstance(nls, (int, float)) or abs(float(nls) - 1.25) > 0.05:
            n_errs.append(f"行距={nls}(应为1.25倍)")
        if abs(nsb) > 0.5 or abs(nsa) > 0.5:
            n_errs.append(f"段前{nsb}pt/段后{nsa}pt(应均为0)")
        if nsnap != "0":
            n_errs.append("未取消「对齐到网格」")

        if n_errs:
            self.fail(cat, "正文(Normal)样式", "；".join(n_errs))
        else:
            self.pass_(cat, "正文(Normal)样式", "宋体/TNR 小四12pt，1.25倍行距，段前段后0，首行缩进2字符，已取消网格对齐")

        # 标题 1/2/3 样式检查
        h_specs = [
            ("Heading 1", "标题1", 15.0, WD_ALIGN_PARAGRAPH.CENTER, 0.0, 12.0),
            ("Heading 2", "标题2", 14.0, WD_ALIGN_PARAGRAPH.LEFT, 0.0, 0.0),
            ("Heading 3", "标题3", 12.0, WD_ALIGN_PARAGRAPH.LEFT, 0.0, 0.0),
        ]
        for sname, label, exp_sz, exp_align, exp_sb, exp_sa in h_specs:
            if sname not in self.doc.styles:
                self.fail(cat, f"{label}样式", f"文档缺少 {sname} 样式")
                continue
            st = self.doc.styles[sname]
            errs = []
            srPr = st._element.find(qn("w:rPr"))
            sea = None
            if srPr is not None:
                srf = srPr.find(qn("w:rFonts"))
                if srf is not None:
                    sea = srf.get(qn("w:eastAsia"))
            ssz = round(st.font.size.pt, 1) if st.font.size else None
            sls = st.paragraph_format.line_spacing
            salign = st.paragraph_format.alignment or WD_ALIGN_PARAGRAPH.LEFT
            ssb = round(st.paragraph_format.space_before.pt, 1) if st.paragraph_format.space_before else 0.0
            ssa = round(st.paragraph_format.space_after.pt, 1) if st.paragraph_format.space_after else 0.0

            if sea not in HEI_ALIASES:
                errs.append(f"字体={sea}(应为黑体)")
            if ssz is None or abs(ssz - exp_sz) > 0.5:
                errs.append(f"字号={ssz}pt(应为{exp_sz}pt)")
            if salign != exp_align:
                errs.append(f"对齐={salign}(应为{exp_align})")
            if not isinstance(sls, (int, float)) or abs(float(sls) - 1.5) > 0.08:
                errs.append(f"行距={sls}(应为1.5倍)")
            if abs(ssb - exp_sb) > 0.5 or abs(ssa - exp_sa) > 0.5:
                errs.append(f"段前{ssb}/段后{ssa}pt(应为{exp_sb}/{exp_sa}pt)")

            if errs:
                self.fail(cat, f"{label}样式", "；".join(errs))
            else:
                self.pass_(cat, f"{label}样式", f"黑体 {exp_sz}pt，1.5倍行距，段前{exp_sb}/段后{exp_sa}pt，对齐合规")

        # 实排正文段落抽检与章间分页符检查（若不足3节则从「绪论」起全文兜底扫描）
        blocks = self._iter_body_blocks()
        has_3_sec = len(self.doc.sections) >= 3
        sec3_h1_indices = []
        bad_body_paras = []
        checked_body_paras = 0
        in_refs = False
        in_main = False
        for i, (kind, obj, sec_idx) in enumerate(blocks):
            if kind != "p":
                continue
            p = obj
            txt = p.text.strip()
            compact = re.sub(r"[\s\u3000]+", "", txt)
            sname = p.style.name if p.style else ""
            if has_3_sec:
                if sec_idx < 2:
                    continue
                in_main = True
            else:
                if compact == "绪论" or sname == "Heading 1":
                    in_main = True
                if not in_main:
                    continue

            if sname == "Heading 1":
                sec3_h1_indices.append((i, txt))
                in_refs = compact == "参考文献"
                continue
            if in_refs or not txt:
                continue
            if sname == "Normal" and not re.match(r"^(图|表)\s*[\dA-Z]", txt) and "\t" not in p.text:
                checked_body_paras += 1
                ls = self._get_effective_line_spacing(p)
                flc, fl_pt = self._get_first_line_indent_info(p)
                snap = self._get_snap_to_grid(p._element) or self._get_snap_to_grid(p.style._element)
                has_indent = (flc is not None and 180 <= flc <= 220) or (fl_pt is not None and 20.0 <= fl_pt <= 28.0)
                if not has_indent or (ls is not None and abs(ls - 1.25) > 0.05) or snap != "0":
                    bad_body_paras.append(txt[:16])

        if checked_body_paras == 0:
            self.fail(cat, "正文段落首行缩进/行距/网格", "未在正文区域检测到有效正文段落")
        elif bad_body_paras:
            self.fail(cat, "正文段落首行缩进/行距/网格", f"发现 {len(bad_body_paras)}/{checked_body_paras} 处不合规正文段落，如：「{bad_body_paras[0]}…」")
        else:
            self.pass_(cat, "正文段落首行缩进/行距/网格", f"抽检 {checked_body_paras} 段正文：首行缩进2字符、1.25倍行距、取消网格对齐均合规")

        # 章间分页符检查（第 3 节除首个标题1「绪论」外，每个标题1前必须有分页符）
        missing_breaks = []
        for pos_idx, (blk_i, title_txt) in enumerate(sec3_h1_indices):
            if pos_idx == 0:
                continue
            cur_p = blocks[blk_i][1]
            has_br = self._paragraph_has_page_break(cur_p)
            if not has_br and blk_i > 0:
                # 向上回看紧邻的非文本/空段落是否含分页符
                k = blk_i - 1
                while k >= 0 and blocks[k][0] == "p":
                    prev_p = blocks[k][1]
                    if self._paragraph_has_page_break(prev_p) or self._paragraph_has_section_break(prev_p):
                        has_br = True
                        break
                    if prev_p.text.strip():
                        break
                    k -= 1
            if not has_br:
                missing_breaks.append(title_txt)

        if not sec3_h1_indices:
            self.fail(cat, "章间分页符", "正文第3节未检测到任何「标题 1」章节标题")
        elif missing_breaks:
            self.fail(cat, "章间分页符", f"以下章节前未使用分页符另起页：{', '.join(missing_breaks)}")
        else:
            self.pass_(cat, "章间分页符", f"正文全部 {len(sec3_h1_indices)} 个一级章节均规范另起页")

    # ------------------------------------------------------------------
    # 4. 结构部件、遗留文本与题目/摘要/关键词硬指标
    # ------------------------------------------------------------------

    @staticmethod
    def _count_cjk(text: str) -> int:
        return len(re.findall(r"[\u4e00-\u9fff]", text))

    @staticmethod
    def _count_en_content_words(text: str) -> int:
        words = re.findall(r"[A-Za-z]+(?:-[A-Za-z]+)*", text)
        return sum(1 for w in words if w.lower() not in EN_FUNCTION_WORDS)

    def check_structure_and_limits(self) -> None:
        cat = "结构与字数"
        all_xml = self.doc.element.xml
        for sec in self.doc.sections:
            all_xml += sec.header._element.xml + sec.footer._element.xml

        # 遗留批注/旧校名检查
        found_forbidden = [m for m in FORBIDDEN_MARKERS if m in all_xml]
        if found_forbidden:
            self.fail(cat, "遗留批注与旧校名清理", f"检测到禁止残留文本：{', '.join(found_forbidden)}")
        else:
            self.pass_(cat, "遗留批注与旧校名清理", "未残留文本框批注、旧校名或「**学院」占位符")

        # 必需部件与 TOC 域检查
        norm_texts = [re.sub(r"[\s\u3000]+", "", p.text) for p in self.doc.paragraphs]
        required_parts = [
            ("原创性声明", lambda t: t == "原创性声明"),
            ("关于使用授权的声明", lambda t: t == "关于使用授权的声明"),
            ("中文摘要", lambda t: t.startswith("摘要：") or t.startswith("摘要:") or t == "摘要"),
            ("英文摘要", lambda t: t.lower().startswith("abstract:") or t.lower().startswith("abstract：") or t.lower() == "abstract"),
            ("目录标题", lambda t: t == "目录"),
            ("绪论", lambda t: t == "绪论"),
            ("结论", lambda t: t == "结论"),
            ("参考文献", lambda t: t == "参考文献"),
            ("致谢", lambda t: t == "致谢"),
        ]
        missing_parts = [name for name, pred in required_parts if not any(pred(t) for t in norm_texts)]
        has_toc_field = bool(re.search(r"\bTOC\b", self.doc.element.body.xml))
        if not has_toc_field:
            missing_parts.append("自动目录TOC域")

        if missing_parts:
            self.fail(cat, "必需部件与目录域", f"缺失以下必需部件：{', '.join(missing_parts)}")
        else:
            self.pass_(cat, "必需部件与目录域", "声明、中英文摘要、自动TOC目录、绪论、结论、参考文献、致谢齐全")

        # 定位第 2 节段落（若不足 3 节则回退扫描全文）
        blocks = self._iter_body_blocks()
        has_3_sec = len(self.doc.sections) >= 3
        sec2_paras = [
            obj for kind, obj, sidx in blocks
            if kind == "p" and (sidx == 1 if has_3_sec else True) and obj.text.strip()
        ]

        # 中文题目（第 2 节首个非空段落，居中黑体小二）
        cn_title = sec2_paras[0].text.strip() if sec2_paras else ""
        cn_title_len = self._count_cjk(cn_title)
        if not cn_title:
            self.fail(cat, "中文题目字数", "未在第2节摘要首行识别到中文题目")
        elif cn_title_len > 25:
            self.fail(cat, "中文题目字数", f"中文题目含 {cn_title_len} 个汉字，超过上限 25 个汉字：「{cn_title}」")
        else:
            self.pass_(cat, "中文题目字数", f"中文题目 {cn_title_len} 个汉字（≤25汉字）：「{cn_title}」")

        # 中文摘要字数（从「摘要：」到「关键词：」前）
        abs_texts = []
        kw_line = ""
        in_cn_abs = False
        for p in sec2_paras:
            t = p.text.strip()
            if re.match(r"^摘\s*要[：:]", t) or t == "摘要":
                in_cn_abs = True
                body_part = re.sub(r"^摘\s*要[：:]?\s*", "", t)
                if body_part:
                    abs_texts.append(body_part)
                continue
            if in_cn_abs:
                if re.match(r"^关\s*键\s*词[：:]", t):
                    kw_line = t
                    in_cn_abs = False
                    break
                abs_texts.append(t)

        abs_full = "".join(abs_texts)
        abs_cjk = self._count_cjk(abs_full)
        if abs_cjk < 300 or abs_cjk > 600:
            self.fail(cat, "中文摘要字数", f"中文摘要正文约 {abs_cjk} 个汉字，应在 300—600 字且限 1 页内")
        else:
            self.pass_(cat, "中文摘要字数", f"中文摘要正文 {abs_cjk} 个汉字（符合 300—600 字、1 页内要求）")

        # 中文关键词检查（3-5个、全角分号）
        if not kw_line:
            self.fail(cat, "中文关键词", "未检测到「关键词：」行")
        else:
            kw_body = re.sub(r"^关\s*键\s*词[：:]\s*", "", kw_line).strip()
            has_bad_sep = any(sep in kw_body for sep in (";", ",", "，", "、"))
            items = [x.strip() for x in kw_body.split("；") if x.strip()]
            if has_bad_sep or not (3 <= len(items) <= 5):
                self.fail(cat, "中文关键词", f"关键词需 3—5 个且用全角分号「；」间隔，当前为：「{kw_body}」")
            else:
                self.pass_(cat, "中文关键词", f"共 {len(items)} 个关键词，全角分号分隔合规：{kw_body}")

        # 英文题目与英文关键词检查
        en_title = ""
        en_kw_line = ""
        for idx, p in enumerate(sec2_paras):
            t = p.text.strip()
            if re.match(r"^Abstract\s*[:：]?", t, re.I):
                # 向上找英文题目（跳过 Major/Student 两行）
                for k in range(idx - 1, -1, -1):
                    cand = sec2_paras[k].text.strip()
                    if not re.match(r"^(Major|Student)\s*[:：]", cand, re.I) and self._count_cjk(cand) == 0:
                        en_title = cand
                        break
            if re.match(r"^Key\s*words?\s*[:：]", t, re.I):
                en_kw_line = t

        if not en_title:
            self.fail(cat, "外文题目实词数", "未在英文摘要页识别到英文题目")
        else:
            en_cw = self._count_en_content_words(en_title)
            if en_cw > 15:
                self.fail(cat, "外文题目实词数", f"外文题目含 {en_cw} 个实词，超过上限 15 个实词：「{en_title}」")
            else:
                self.pass_(cat, "外文题目实词数", f"外文题目 {en_cw} 个实词（≤15实词）：「{en_title}」")

        if not en_kw_line:
            self.fail(cat, "英文关键词", "未检测到英文「Key words:」行")
        else:
            en_kw_body = re.sub(r"^Key\s*words?\s*[:：]\s*", "", en_kw_line, flags=re.I).strip()
            en_items = [x.strip() for x in en_kw_body.split(";") if x.strip()]
            if not (3 <= len(en_items) <= 5):
                self.fail(cat, "英文关键词", f"英文关键词需 3—5 个并以英文分号分隔，当前为：「{en_kw_body}」")
            else:
                self.pass_(cat, "英文关键词", f"共 {len(en_items)} 个英文关键词，分号分隔合规")

    # ------------------------------------------------------------------
    # 5. 图名、表名与三线表检查
    # ------------------------------------------------------------------

    def _check_caption_style(self, p, label: str) -> str | None:
        if self._get_effective_alignment(p) != WD_ALIGN_PARAGRAPH.CENTER:
            return f"{label}未居中"
        for run in p.runs:
            if not run.text.strip():
                continue
            ea, _ = self._get_run_fonts(run, p.style._element if p.style else None)
            sz = self._get_run_size_pt(run, p.style)
            if ea and ea not in HEI_ALIASES:
                return f"{label}字体为 {ea}，应为黑体"
            if sz is None or abs(sz - 10.5) > 0.5:
                return f"{label}字号为 {sz}pt，应为五号(10.5pt)"
        return None

    @staticmethod
    def _effective_border(tbl, row_idx: int, col_idx: int, side: str) -> tuple[str, int]:
        """获取表格某单元格某边的有效边框 (val, sz_eighths_pt)。"""
        cell = tbl.rows[row_idx].cells[col_idx]
        tcPr = cell._tc.find(qn("w:tcPr"))
        if tcPr is not None:
            tcB = tcPr.find(qn("w:tcBorders"))
            if tcB is not None:
                el = tcB.find(qn(f"w:{side}"))
                if el is not None:
                    val = el.get(qn("w:val"), "none")
                    sz = int(el.get(qn("w:sz"), "0")) if val not in ("none", "nil") else 0
                    return val, sz

        # 回退到 tblBorders
        tblB = tbl._tbl.tblPr.find(qn("w:tblBorders")) if tbl._tbl.tblPr is not None else None
        if tblB is not None:
            nrows = len(tbl.rows)
            ncols = len(tbl.columns)
            key = side
            if side == "top" and row_idx > 0:
                key = "insideH"
            elif side == "bottom" and row_idx < nrows - 1:
                key = "insideH"
            elif side == "left" and col_idx > 0:
                key = "insideV"
            elif side == "right" and col_idx < ncols - 1:
                key = "insideV"
            el = tblB.find(qn(f"w:{key}"))
            if el is not None:
                val = el.get(qn("w:val"), "none")
                sz = int(el.get(qn("w:sz"), "0")) if val not in ("none", "nil") else 0
                return val, sz
        return "none", 0

    def check_figures_and_tables(self) -> None:
        cat = "图表与三线表"
        blocks = self._iter_body_blocks()

        fig_caps = []
        fig_errs = []
        tbl_caps = []
        tbl_cap_errs = []
        data_tables = []

        has_3_sec = len(self.doc.sections) >= 3
        in_main = False
        for i, (kind, obj, sec_idx) in enumerate(blocks):
            if has_3_sec:
                if sec_idx < 2:
                    continue
            else:
                if kind == "p":
                    c = re.sub(r"[\s\u3000]+", "", obj.text.strip())
                    if c == "绪论" or (obj.style and obj.style.name == "Heading 1"):
                        in_main = True
                if not in_main:
                    continue
            if kind == "p":
                txt = obj.text.strip()
                if re.match(r"^图\s*(\d+\.\d+|[A-Z]\d+)", txt):
                    fig_caps.append(txt)
                    se = self._check_caption_style(obj, f"图名「{txt[:14]}」")
                    if se:
                        fig_errs.append(se)
                    if re.match(r"^图\s+(\d+\.\d+|[A-Z]\d+)", txt):
                        fig_errs.append(f"图名「{txt[:14]}」的「图」与编号之间不得有空格，应紧排（如 图2.1　题名）")
                    elif not re.match(r"^图(\d+\.\d+|[A-Z]\d+)\u3000\S", txt):
                        fig_errs.append(f"图名「{txt[:14]}」编号与题名之间须保留 1 个中文全角空格（如 图2.1　题名）")
                    # 检查图名是否在图下（向上紧邻块应含图；若向下紧邻块含图则判错）
                    prev_has_fig = i > 0 and blocks[i - 1][0] == "p" and self._paragraph_has_drawing(blocks[i - 1][1])
                    next_has_fig = i + 1 < len(blocks) and blocks[i + 1][0] == "p" and self._paragraph_has_drawing(blocks[i + 1][1])
                    if next_has_fig and not prev_has_fig:
                        fig_errs.append(f"图名「{txt[:14]}」位于图上方，必须在图下方")
                elif re.match(r"^表\s*(\d+\.\d+|[A-Z]\d+)", txt):
                    tbl_caps.append(txt)
                    se = self._check_caption_style(obj, f"表名「{txt[:14]}」")
                    if se:
                        tbl_cap_errs.append(se)
                    if re.match(r"^表\s+(\d+\.\d+|[A-Z]\d+)", txt):
                        tbl_cap_errs.append(f"表名「{txt[:14]}」的「表」与编号之间不得有空格，应紧排（如 表2.1　题名）")
                    elif not re.match(r"^表(\d+\.\d+|[A-Z]\d+)\u3000\S", txt):
                        tbl_cap_errs.append(f"表名「{txt[:14]}」编号与题名之间须保留 1 个中文全角空格（如 表2.1　题名）")
                    # 检查表名是否在表上（向下紧邻块应为表格）
                    next_is_tbl = i + 1 < len(blocks) and blocks[i + 1][0] == "tbl"
                    prev_is_tbl = i > 0 and blocks[i - 1][0] == "tbl"
                    if prev_is_tbl and not next_is_tbl:
                        tbl_cap_errs.append(f"表名「{txt[:14]}」位于表下方，必须在表上方")
                    elif not next_is_tbl:
                        tbl_cap_errs.append(f"表名「{txt[:14]}」下方未紧接 Word 原生表格")
            elif kind == "tbl":
                prev_txt = blocks[i - 1][1].text.strip() if (i > 0 and blocks[i - 1][0] == "p") else ""
                data_tables.append((i, obj, prev_txt))

        # 图名结果
        if not fig_caps:
            self.warn(cat, "插图与图名", "正文第3节未检测到「图X.Y」编号图名（若论文无插图可忽略）")
        elif fig_errs:
            self.fail(cat, "插图与图名", "；".join(fig_errs))
        else:
            self.pass_(cat, "插图与图名", f"共 {len(fig_caps)} 处图名均位于图下、分章紧排编号+全角空格、黑体五号居中")

        # 表名结果
        if not tbl_caps and not data_tables:
            self.warn(cat, "表名格式与位置", "正文第3节未检测到表格与表名（若论文无表格可忽略）")
        elif data_tables and not tbl_caps:
            self.fail(cat, "表名格式与位置", f"检测到 {len(data_tables)} 个数据表，但缺少「表X.Y」分章编号表名")
        elif tbl_cap_errs:
            self.fail(cat, "表名格式与位置", "；".join(tbl_cap_errs))
        else:
            self.pass_(cat, "表名格式与位置", f"共 {len(tbl_caps)} 处表名均位于表上、分章紧排编号+全角空格、黑体五号居中")

        # 三线表检查
        if not data_tables:
            return
        t_errs = []
        for idx, (_, tbl, prev_txt) in enumerate(data_tables, start=1):
            label = f"表#{idx}({prev_txt[:12] or '无表名'})"
            if not re.match(r"^表\s*(\d+\.\d+|[A-Z]\d+)", prev_txt):
                t_errs.append(f"{label}上方缺少规范分章表名")
            if tbl.alignment != WD_TABLE_ALIGNMENT.CENTER:
                t_errs.append(f"{label}未居中对齐")

            nrows = len(tbl.rows)
            ncols = len(tbl.columns)
            if nrows < 2:
                t_errs.append(f"{label}行数不足 2 行")
                continue

            # 1) 顶线 1.5pt (sz=12), 底线 1.5pt (sz=12), 表头下线 1.0pt (sz=8)
            top_v, top_sz = self._effective_border(tbl, 0, 0, "top")
            bot_v, bot_sz = self._effective_border(tbl, nrows - 1, 0, "bottom")
            hdr_v, hdr_sz = self._effective_border(tbl, 0, 0, "bottom")
            if top_v in ("none", "nil") or abs(top_sz - 12) > 2:
                t_errs.append(f"{label}顶线非1.5磅(当前val={top_v},sz={top_sz})")
            if bot_v in ("none", "nil") or abs(bot_sz - 12) > 2:
                t_errs.append(f"{label}底线非1.5磅(当前val={bot_v},sz={bot_sz})")
            if hdr_v in ("none", "nil") or abs(hdr_sz - 8) > 2:
                t_errs.append(f"{label}表头下线非1磅(当前val={hdr_v},sz={hdr_sz})")

            # 2) 无左右外竖线与内部竖线
            left_v, _ = self._effective_border(tbl, 0, 0, "left")
            right_v, _ = self._effective_border(tbl, 0, ncols - 1, "right")
            inner_v = "none"
            if ncols > 1:
                inner_v, _ = self._effective_border(tbl, 0, 0, "right")
            if left_v not in ("none", "nil") or right_v not in ("none", "nil") or inner_v not in ("none", "nil"):
                t_errs.append(f"{label}存在竖线(左={left_v}/右={right_v}/内竖={inner_v})，违反三线表无竖线要求")

            # 3) 行高固定 0.8cm 与表内宋体/TNR五号居中
            bad_h = False
            bad_cell = False
            for row in tbl.rows:
                h_cm = self._emu_to_cm(row.height)
                if row.height_rule != WD_ROW_HEIGHT_RULE.EXACTLY or h_cm is None or abs(h_cm - 0.8) > 0.05:
                    bad_h = True
                for cell in row.cells:
                    for p in cell.paragraphs:
                        if not p.text.strip():
                            continue
                        if self._get_effective_alignment(p) != WD_ALIGN_PARAGRAPH.CENTER:
                            bad_cell = True
                        for run in p.runs:
                            if not run.text.strip():
                                continue
                            ea, _ = self._get_run_fonts(run, p.style._element if p.style else None)
                            sz = self._get_run_size_pt(run, p.style)
                            if (ea and ea not in SONG_ALIASES) or sz is None or abs(sz - 10.5) > 0.5:
                                bad_cell = True
            if bad_h:
                t_errs.append(f"{label}行高非固定0.8cm")
            if bad_cell:
                t_errs.append(f"{label}表内文字非宋体/TNR五号居中")

        if t_errs:
            self.fail(cat, "三线表规范", "；".join(t_errs))
        else:
            self.pass_(cat, "三线表规范", f"全部 {len(data_tables)} 个表格均符合三线表边框(1.5/1.0/1.5磅无竖线)、0.8cm固定行高与五号居中")

    # ------------------------------------------------------------------
    # 6. 参考文献数量、格式与正文上标引用检查
    # ------------------------------------------------------------------

    def check_references_and_citations(self) -> None:
        cat = "参考文献与引用"
        blocks = self._iter_body_blocks()

        ref_paras = []
        body_paras_for_cite = []
        state = "before_body"

        has_3_sec = len(self.doc.sections) >= 3
        for kind, obj, sec_idx in blocks:
            if kind != "p":
                continue
            if has_3_sec and sec_idx < 2:
                continue
            p = obj
            txt = p.text.strip()
            compact = re.sub(r"[\s\u3000]+", "", txt)
            sname = p.style.name if p.style else ""

            if sname == "Heading 1" or compact in ("参考文献", "致谢") or compact.startswith("附录"):
                if compact == "参考文献":
                    state = "in_refs"
                    continue
                elif state == "in_refs":
                    state = "after_refs"
                    continue
                elif state == "before_body":
                    state = "in_body"
                    continue

            if state == "in_body" and txt:
                body_paras_for_cite.append(p)
            elif state == "in_refs" and txt:
                ref_paras.append(p)

        # 筛选编号条目 [n]
        ref_entries = [p for p in ref_paras if re.match(r"^\[\d+\]", p.text.strip())]
        total = len(ref_entries)
        journals = sum(1 for p in ref_entries if re.search(r"\[J(?:/OL)?\]", p.text, re.I))
        foreign = sum(1 for p in ref_entries if self._count_cjk(p.text) == 0 and len(re.findall(r"[A-Za-z]{3,}", p.text)) >= 4)

        qty_errs = []
        if total < 15:
            qty_errs.append(f"总数仅 {total} 篇（要求 ≥15 篇）")
        if journals < 5:
            qty_errs.append(f"期刊仅 {journals} 篇（要求 ≥5 篇）")
        if foreign < 1:
            qty_errs.append("未包含外文文献（要求须含外文）")

        if qty_errs:
            self.fail(cat, "参考文献数量与结构", "；".join(qty_errs))
        else:
            self.pass_(cat, "参考文献数量与结构", f"共 {total} 篇（≥15），期刊 {journals} 篇（≥5），外文 {foreign} 篇（≥1）")

        # 条目排版格式：宋体/TNR 五号 10.5pt，不缩进，1.25 倍行距
        ref_fmt_errs = []
        for idx, p in enumerate(ref_entries, start=1):
            flc, fl_pt = self._get_first_line_indent_info(p)
            if (flc is not None and flc > 0) or (fl_pt is not None and fl_pt > 1.0):
                ref_fmt_errs.append(f"条目[{idx}]存在首行缩进")
            ls = self._get_effective_line_spacing(p)
            if ls is not None and abs(ls - 1.25) > 0.05:
                ref_fmt_errs.append(f"条目[{idx}]行距={ls}(应为1.25)")
            for run in p.runs:
                if not run.text.strip():
                    continue
                ea, _ = self._get_run_fonts(run, p.style._element if p.style else None)
                sz = self._get_run_size_pt(run, p.style)
                if ea and ea not in SONG_ALIASES and ea not in TNR_ALIASES:
                    ref_fmt_errs.append(f"条目[{idx}]字体={ea}(应为宋体/TNR)")
                    break
                if sz is None or abs(sz - 10.5) > 0.5:
                    ref_fmt_errs.append(f"条目[{idx}]字号={sz}pt(应为五号10.5pt)")
                    break
            if len(ref_fmt_errs) >= 4:
                break

        if not ref_entries:
            self.fail(cat, "参考文献条目格式", "未检测到以 [1] 编号的参考文献条目")
        elif ref_fmt_errs:
            self.fail(cat, "参考文献条目格式", "；".join(ref_fmt_errs))
        else:
            self.pass_(cat, "参考文献条目格式", f"全部 {total} 条参考文献均为宋体/TNR 五号(10.5pt)、不缩进、1.25倍行距")

        # 正文引用上标检查（小五号 9pt 上标 [n]）
        cite_pattern = re.compile(r"\[\d+(?:[-,，]\d+)*\]")
        cite_count = 0
        bad_cites = []
        for p in body_paras_for_cite:
            if not cite_pattern.search(p.text):
                continue
            for run in p.runs:
                if cite_pattern.search(run.text):
                    cite_count += 1
                    is_sup = bool(run.font.superscript)
                    sz = self._get_run_size_pt(run, p.style)
                    if not is_sup or sz is None or abs(sz - 9.0) > 0.5:
                        bad_cites.append(f"{run.text.strip()}(上标={is_sup},字号={sz}pt)")

        if cite_count == 0:
            self.fail(cat, "正文引用上标", "正文中未检测到任何 [1] 样式的文献引用标注")
        elif bad_cites:
            self.fail(cat, "正文引用上标", f"存在非上标小五(9pt)引用标注：{', '.join(bad_cites[:5])}")
        else:
            self.pass_(cat, "正文引用上标", f"正文共检测到 {cite_count} 处文献引用，全部为上标小五号(9pt)")

    # ------------------------------------------------------------------
    # 主入口
    # ------------------------------------------------------------------

    def run_all(self) -> int:
        self.check_page_setup()
        self.check_sections_headers_footers()
        self.check_styles_and_headings()
        self.check_structure_and_limits()
        self.check_figures_and_tables()
        self.check_references_and_citations()

        label_map = {"PASS": "[通过]", "WARN": "[警告]", "FAIL": "[不通过]"}
        print(f"=== 贵州黔南经济学院本科毕业论文格式体检报告：{self.docx_path.name} ===")
        for r in self.results:
            print(f"{label_map[r.status]} [{r.category}] {r.item}：{r.detail}")

        n_pass = sum(1 for r in self.results if r.status == "PASS")
        n_warn = sum(1 for r in self.results if r.status == "WARN")
        n_fail = sum(1 for r in self.results if r.status == "FAIL")
        print("-" * 72)
        print(f"汇总：通过 {n_pass} | 警告 {n_warn} | 不通过 {n_fail}")
        return 1 if n_fail > 0 else 0


def parse_args(argv: Iterable[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="体检贵州黔南经济学院本科毕业论文（设计）.docx 格式合规性"
    )
    parser.add_argument("docx", help="待检查的 .docx 文件路径")
    return parser.parse_args(list(argv) if argv is not None else None)


def main(argv: Iterable[str] | None = None) -> int:
    args = parse_args(argv)
    path = Path(args.docx).resolve()
    if not path.is_file():
        print(f"[不通过] 文件不存在：{path}", file=sys.stderr)
        return 1
    checker = ThesisChecker(path)
    return checker.run_all()


if __name__ == "__main__":
    raise SystemExit(main())
