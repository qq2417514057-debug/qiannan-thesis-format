#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""黔南经济学院毕业论文格式 —— 补充体检（6 项硬检查 + 1 项估算）

与 check_format.py 并行使用，不修改主检查器。只覆盖主检查器未涉及的点：
  1. 图编号：唯一 + 章内连续
  2. 表编号：唯一 + 章内连续
  3. 参考文献编号：1..N 连续且唯一
  4. 摘要内不得出现图表编号、公式编号
  5. 关键词：全角分号分隔、不得用逗号、分号后不得留空格
  6. 目录 TOC 域层级必须为 1-3 级
  7. （估算）摘要占用行数，提示是否可能超出 1 页

用法：
    python check_extra.py 论文.docx
    python check_extra.py 论文.docx --strict    # 有警告也返回 1

退出码：0 通过；1 存在不通过；2 文件读不了。
"""
from __future__ import annotations

import argparse
import re
import sys

from docx import Document
from docx.oxml.ns import qn

PASS, WARN, FAIL = "PASS", "WARN", "FAIL"
MARK = {PASS: "[通过]", WARN: "[警告]", FAIL: "[不通过]"}

# 摘要页估算参数（A4 / 上3.5 下2.5 / 小四12pt / 1.25 倍行距）
PAGE_TEXT_PT = 23.7 * 28.35          # 可用高度 ≈ 672 pt
LINE_PT = 12 * 1.25 * 1.2            # 单行高 ≈ 18 pt
LINES_PER_PAGE = int(PAGE_TEXT_PT // LINE_PT)   # ≈ 37
CHARS_PER_LINE = 37                  # 16cm 宽、小四汉字
SUMMARY_HEAD_LINES = 5               # 题目 + 专业/学号 + 学生/导师 + 摘要标签占位


class Report:
    def __init__(self):
        self.items = []

    def add(self, level, name, detail=""):
        self.items.append((level, name, detail))

    def count(self, level):
        return sum(1 for i in self.items if i[0] == level)

    def render(self):
        lines = ["%s %s%s" % (MARK[l], n, (" —— " + d) if d else "")
                 for l, n, d in self.items]
        lines.append("")
        lines.append("补充体检汇总：通过 %d | 警告 %d | 不通过 %d"
                     % (self.count(PASS), self.count(WARN), self.count(FAIL)))
        return "\n".join(lines)


def norm(text):
    return re.sub(r"\s+", "", text or "")


def cjk_len(text):
    return sum(1 for c in (text or "") if "\u4e00" <= c <= "\u9fff")


def paragraphs(doc):
    return [p for p in doc.paragraphs]


# ---------------------------------------------------------------- 1/2 图表编号
def parse_captions(paras, word):
    """只取段首的 '图1.1' / '表1.1' 形式，正文中'如图1.1所示'不算。"""
    pat = re.compile(r"^%s\s*(\d+)\s*[\.．]\s*(\d+)" % word)
    out = []
    for p in paras:
        t = norm(p.text)
        m = pat.match(t)
        if m:
            out.append((int(m.group(1)), int(m.group(2)), p.text.strip()[:30]))
    return out


def check_numbering(paras, r, word):
    seq = parse_captions(paras, word)
    if not seq:
        r.add(WARN, "%s编号" % word, "未找到段首的「%s1.1」形式编号（若确无%s可忽略）" % (word, word))
        return
    pairs = [(a, b) for a, b, _ in seq]
    shown = "、".join("%s%d.%d" % (word, a, b) for a, b in pairs)
    if len(set(pairs)) != len(pairs):
        dup = sorted({x for x in pairs if pairs.count(x) > 1})
        r.add(FAIL, "%s编号 唯一性" % word,
              "重复：%s" % "、".join("%s%d.%d" % (word, a, b) for a, b in dup))
    else:
        r.add(PASS, "%s编号 唯一性" % word, shown)

    problems = []
    if pairs[0][1] != 1:
        problems.append("第%d章首个编号应为 %s%d.1，实际 %s%d.%d"
                        % (pairs[0][0], word, pairs[0][0], word, pairs[0][0], pairs[0][1]))
    for i in range(1, len(pairs)):
        chap, no = pairs[i]
        pchap, pno = pairs[i - 1]
        if chap < pchap:
            problems.append("%s%d.%d 出现在 %s%d.%d 之后（章号倒序）"
                            % (word, chap, no, word, pchap, pno))
        elif chap == pchap and no != pno + 1:
            problems.append("第%d章内 %s%d.%d 之后应为 %s%d.%d，实际是 %s%d.%d"
                            % (chap, word, pchap, pno, word, chap, pno + 1, word, chap, no))
        elif chap > pchap and no != 1:
            problems.append("第%d章首图/表编号应为 %s%d.1，实际 %s%d.%d"
                            % (chap, word, chap, word, chap, no))
    if problems:
        r.add(FAIL, "%s编号 连续性" % word, "；".join(problems[:4]))
    else:
        r.add(PASS, "%s编号 连续性" % word, "按章递增、章内从 1 连续")


# ---------------------------------------------------------------- 3 参考文献
def check_ref_numbers(paras, r):
    start = None
    for i, p in enumerate(paras):
        if norm(p.text).startswith("参考文献"):
            start = i
            break
    if start is None:
        r.add(FAIL, "参考文献编号", "未找到「参考文献」标题")
        return
    nums, entries = [], []
    for p in paras[start + 1:]:
        t = p.text.strip()
        key = norm(t)
        if key.startswith("附录") or key.startswith("致谢"):
            break
        m = re.match(r"^\[(\d+)\]", t)
        if m:
            nums.append(int(m.group(1)))
            entries.append(t[:26])
    if not nums:
        r.add(FAIL, "参考文献编号", "未找到形如 [1] 的条目")
        return
    expect = list(range(1, len(nums) + 1))
    if nums == expect:
        r.add(PASS, "参考文献编号", "共 %d 条，1..%d 连续且唯一" % (len(nums), len(nums)))
    else:
        bad = []
        if len(set(nums)) != len(nums):
            bad.append("有重复编号")
        if nums != sorted(nums):
            bad.append("顺序未按引用递增")
        missing = [n for n in expect if n not in nums]
        if missing:
            bad.append("缺号：%s" % missing[:6])
        extra = [n for n in nums if n > len(nums)]
        if extra:
            bad.append("超出序号：%s" % extra[:6])
        r.add(FAIL, "参考文献编号", "；".join(bad) or "编号序列异常：%s" % nums[:12])


# ---------------------------------------------------------------- 4 摘要洁净度
def find_summary(paras):
    start = None
    for i, p in enumerate(paras):
        if norm(p.text).startswith("摘要"):
            start = i
            break
    if start is None:
        return None
    body = []
    for p in paras[start:]:
        key = norm(p.text)
        if key.startswith("关键词") or key.startswith("Abstract"):
            break
        body.append(p.text)
    return "".join(body)


def check_summary_clean(paras, r):
    text = find_summary(paras)
    if text is None:
        r.add(FAIL, "摘要洁净度", "未找到「摘要」段落")
        return
    hits = []
    if re.search(r"图\s*\d+\s*[\.．]\s*\d+", text):
        hits.append("图表/图编号")
    if re.search(r"表\s*\d+\s*[\.．]\s*\d+", text):
        hits.append("表编号")
    if re.search(r"[（(]\s*\d+\s*[\.．]\s*\d+\s*[）)]", text):
        hits.append("公式编号")
    if re.search(r"\[\d+\]", text):
        hits.append("文献引用标注")
    if hits:
        r.add(FAIL, "摘要洁净度", "摘要中不得出现：%s" % "、".join(hits))
    else:
        r.add(PASS, "摘要洁净度", "无图表编号、公式编号、文献标注")

    n = cjk_len(text)
    lines = SUMMARY_HEAD_LINES + (n // CHARS_PER_LINE + 1 if n else 0)
    if lines <= LINES_PER_PAGE:
        r.add(PASS, "摘要页数估算", "约 %d 行 / 每页约 %d 行，正文 %d 字" % (lines, LINES_PER_PAGE, n))
    else:
        r.add(WARN, "摘要页数估算",
              "约 %d 行，可能超过 1 页（每页约 %d 行，正文 %d 字），请在 Word 里核实"
              % (lines, LINES_PER_PAGE, n))


# ---------------------------------------------------------------- 5 关键词分隔
def check_keywords(paras, r):
    line = None
    for p in paras:
        if norm(p.text).startswith("关键词"):
            line = p.text
            break
    if line is None:
        r.add(FAIL, "关键词分隔", "未找到「关键词：」行")
        return
    content = re.split(r"关键词\s*[:：]", line, maxsplit=1)[-1].strip()
    if not content:
        r.add(FAIL, "关键词分隔", "关键词内容为空")
        return
    problems = []
    if re.search(r"[,，、]", content):
        problems.append("出现逗号/顿号，应用全角分号「；」")
    if "；" not in content:
        problems.append("未使用全角分号「；」")
    if re.search(r"[；;]\s+", content):
        problems.append("分号后留有空格")
    if re.search(r"[；;]$", content):
        problems.append("末尾不应加标点")
    parts = [x for x in re.split(r"[；;]", content) if norm(x)]
    if not 3 <= len(parts) <= 5:
        problems.append("数量 %d 个，应为 3—5 个" % len(parts))
    if problems:
        r.add(FAIL, "关键词分隔", "；".join(problems))
    else:
        r.add(PASS, "关键词分隔", "%d 个，全角分号、无多余空格、末尾无标点" % len(parts))


# ---------------------------------------------------------------- 6 目录域层级
def check_toc_level(doc, r):
    instrs = []
    for el in doc.element.body.iter():
        if el.tag == qn("w:instrText") and el.text:
            if "TOC" in el.text.upper():
                instrs.append(el.text.strip())
    if not instrs:
        r.add(FAIL, "目录域", "未找到 TOC 域（应为引用→目录→自动目录）")
        return
    instr = instrs[0]
    m = re.search(r"\\o\s*[\"']([\d-]+)[\"']", instr)
    if not m:
        r.add(WARN, "目录域 层级", "未能解析 \\o 参数：%s" % instr[:60])
        return
    rng = m.group(1)
    if rng == "1-3":
        r.add(PASS, "目录域 层级", "\\o \"1-3\"，仅显示三级标题")
    else:
        r.add(FAIL, "目录域 层级",
              "\\o \"%s\"，规范要求只显示三级（应为 \"1-3\"）" % rng)


def main():
    ap = argparse.ArgumentParser(description="黔南经济学院毕业论文格式补充体检（6+1 项）")
    ap.add_argument("docx")
    ap.add_argument("--strict", action="store_true", help="有警告也返回非零退出码")
    args = ap.parse_args()

    if not args.docx.lower().endswith(".docx"):
        print("只支持 .docx（.doc 请先另存为 .docx）")
        return 2
    try:
        doc = Document(args.docx)
    except Exception as exc:  # noqa: BLE001
        print("无法读取文件：%s" % exc)
        return 2

    paras = paragraphs(doc)
    r = Report()
    for fn in (lambda: check_numbering(paras, r, "图"),
               lambda: check_numbering(paras, r, "表"),
               lambda: check_ref_numbers(paras, r),
               lambda: check_summary_clean(paras, r),
               lambda: check_keywords(paras, r),
               lambda: check_toc_level(doc, r)):
        try:
            fn()
        except Exception as exc:  # noqa: BLE001
            r.add(WARN, "检查项异常", str(exc))

    print("=" * 64)
    print("补充体检报告：%s" % args.docx)
    print("=" * 64)
    print(r.render())

    if r.count(FAIL):
        return 1
    if args.strict and r.count(WARN):
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
#（注：内容由AI生成）
