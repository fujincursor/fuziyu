#!/usr/bin/env python3
"""生成二年级上学期口算练习：10 套，每套 100 题，限时 10 分钟。

规则：
- 加法、减法都是两位数，和不超过 100，差大于 0
- 乘法、除法都在 9 以内，除法能整除、没有余数
- 每题只有一步，没有连加、连减和混合运算
"""

from __future__ import annotations

import random
import re
import sys
from dataclasses import dataclass
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor

FONT = "微软雅黑"
OUT = Path(__file__).with_name("二年级上学期-两位数四则运算-10分钟练习10套.docx")

PLUS, MINUS, TIMES, DIV, EQ = "＋", "－", "×", "÷", "＝"
OP_SYMBOL = {"+": PLUS, "-": MINUS, "*": TIMES, "/": DIV}
OP_COLOR = {"+": "1E7A46", "-": "C0392B", "*": "6C3483", "/": "1A5276"}
INK = "1B3A4B"
MUTED = "5D6D7E"
LINE = "8AA0B2"

# 每套：名称、加、减、乘、除、进位比例、退位比例、口诀最小值、口诀最大值
SETS = [
    ("入门", 40, 40, 10, 10, 0.15, 0.15, 1, 5),
    ("入门", 36, 36, 14, 14, 0.30, 0.25, 1, 5),
    ("基础", 32, 32, 18, 18, 0.45, 0.40, 1, 6),
    ("基础", 30, 30, 20, 20, 0.50, 0.50, 2, 6),
    ("巩固", 28, 28, 22, 22, 0.60, 0.55, 2, 7),
    ("巩固", 28, 28, 22, 22, 0.65, 0.60, 2, 8),
    ("提高", 26, 26, 24, 24, 0.70, 0.70, 2, 9),
    ("提高", 26, 26, 24, 24, 0.75, 0.75, 3, 9),
    ("综合", 25, 25, 25, 25, 0.70, 0.70, 2, 9),
    ("综合", 25, 25, 25, 25, 0.80, 0.80, 4, 9),
]


@dataclass(frozen=True)
class Q:
    a: int
    op: str
    b: int
    ans: int

    @property
    def symbol(self) -> str:
        return OP_SYMBOL[self.op]

    def spaced(self) -> str:
        return f"{self.a} {self.symbol} {self.b} {EQ}"

    def compact(self) -> str:
        return f"{self.a}{self.symbol}{self.b}{EQ}{self.ans}"


def carries(a: int, b: int) -> bool:
    return (a % 10) + (b % 10) >= 10


def borrows(a: int, b: int) -> bool:
    return (a % 10) < (b % 10)


def is_gentle(q: Q) -> bool:
    if q.op == "+":
        return not carries(q.a, q.b)
    if q.op == "-":
        return not borrows(q.a, q.b)
    return False


def pool_add(want_carry: bool) -> list[Q]:
    out = []
    for a in range(10, 91):
        for b in range(10, 101 - a):
            if carries(a, b) != want_carry:
                continue
            out.append(Q(a, "+", b, a + b))
    return out


def pool_sub(want_borrow: bool) -> list[Q]:
    out = []
    for a in range(11, 100):
        for b in range(10, a):
            if borrows(a, b) != want_borrow:
                continue
            out.append(Q(a, "-", b, a - b))
    return out


def pool_mul(lo: int, hi: int, trivial: bool) -> list[Q]:
    out = []
    for a in range(lo, hi + 1):
        for b in range(lo, hi + 1):
            is_triv = a == 1 or b == 1
            if is_triv != trivial:
                continue
            out.append(Q(a, "*", b, a * b))
    return out


def pool_div(lo: int, hi: int, two_digit: bool) -> list[Q]:
    out = []
    for quotient in range(max(lo, 1), hi + 1):
        for divisor in range(max(lo, 1), hi + 1):
            dividend = quotient * divisor
            if dividend < 1 or dividend > 81:
                continue
            if two_digit and dividend < 10:
                continue
            if (not two_digit) and dividend >= 10:
                continue
            if divisor == 1 or quotient == 1:
                continue
            out.append(Q(dividend, "/", divisor, quotient))
    return out


def draw(rng: random.Random, pool: list[Q], n: int, blocked: set[tuple]) -> list[Q]:
    cand = [q for q in pool if (q.op, q.a, q.b) not in blocked]
    if len(cand) < n:
        raise RuntimeError(f"题目不够：需要 {n}，只有 {len(cand)}（{pool[0].op if pool else '?'}）")
    rng.shuffle(cand)
    picked = cand[:n]
    for q in picked:
        blocked.add((q.op, q.a, q.b))
    return picked


def draw_split(rng, plain, hard, n, ratio, blocked) -> list[Q]:
    n_hard = int(round(n * ratio))
    n_plain = n - n_hard
    return draw(rng, plain, n_plain, blocked) + draw(rng, hard, n_hard, blocked)


def draw_mul(rng, lo, hi, n, blocked) -> list[Q]:
    core = pool_mul(lo, hi, trivial=False)
    triv = pool_mul(lo, hi, trivial=True) if lo == 1 else []
    n_triv = 0
    if triv:
        n_triv = min(len(triv), max(1, n // 10))
        if len(core) < n - n_triv:
            n_triv = n - len(core)
    picked = []
    if n - n_triv:
        picked += draw(rng, core, n - n_triv, blocked)
    if n_triv:
        picked += draw(rng, triv, n_triv, blocked)
    return picked


def draw_div(rng, lo, hi, n, blocked) -> list[Q]:
    two = pool_div(lo, hi, two_digit=True)
    one = pool_div(lo, hi, two_digit=False)
    picked: list[Q] = []
    for pool in (two, one):
        if len(picked) >= n:
            break
        need = n - len(picked)
        cand = [q for q in pool if (q.op, q.a, q.b) not in blocked]
        if not cand:
            continue
        rng.shuffle(cand)
        take = cand[:need]
        for q in take:
            blocked.add((q.op, q.a, q.b))
        picked.extend(take)
    if len(picked) < n:
        raise RuntimeError(f"除法题目不够：需要 {n}，只有 {len(picked)}（口诀 {lo}～{hi}）")
    return picked


def spread(rng: random.Random, groups: dict[str, list[Q]]) -> list[Q]:
    """按比例把加减乘除穿插开，避免乘除集中在最后。"""
    pools = {op: qs[:] for op, qs in groups.items() if qs}
    for qs in pools.values():
        rng.shuffle(qs)
    counts = {op: len(qs) for op, qs in pools.items()}
    total = sum(counts.values())
    placed = {op: 0 for op in counts}
    result: list[Q] = []
    last = None
    for step in range(total):
        options = [op for op, n in counts.items() if placed[op] < n and op != last]
        if not options:
            options = [op for op, n in counts.items() if placed[op] < n]

        def behind(op: str, step=step) -> float:
            return counts[op] * (step + 1) / total - placed[op]

        options.sort(key=behind, reverse=True)
        best = behind(options[0])
        shortlist = [op for op in options if best - behind(op) <= 0.08]
        rng.shuffle(shortlist)
        shortlist.sort(key=behind, reverse=True)
        op = shortlist[0]
        result.append(pools[op].pop())
        placed[op] += 1
        last = op
    return result


def pull_gentle(pool: list[Q], n: int) -> tuple[list[Q], list[Q]]:
    got, stay = [], []
    for q in pool:
        if len(got) < n and is_gentle(q):
            got.append(q)
        else:
            stay.append(q)
    return got, stay


def break_runs(items: list[Q]) -> list[Q]:
    """保证相邻两题的运算符号不同，避免孩子顺着一个符号往下写。"""
    items = items[:]

    def has_run(seq: list[Q]) -> bool:
        return any(seq[i].op == seq[i - 1].op for i in range(1, len(seq)))

    for i in range(1, len(items)):
        if items[i].op != items[i - 1].op:
            continue
        for j in range(len(items)):
            if j in (i, i - 1):
                continue
            trial = items[:]
            trial[i], trial[j] = trial[j], trial[i]
            if not has_run(trial):
                items = trial
                break
        else:
            raise RuntimeError(f"无法拆开连续符号，位置 {i + 1}")
    return items


def build_sets(seed: int = 20261214) -> list[list[Q]]:
    rng = random.Random(seed)
    blocked: set[tuple] = set()
    sets: list[list[Q]] = []
    for spec in SETS:
        _name, n_add, n_sub, n_mul, n_div, carry_r, borrow_r, lo, hi = spec
        local: set[tuple] = set()
        adds = draw_split(rng, pool_add(False), pool_add(True), n_add, carry_r, blocked)
        subs = draw_split(rng, pool_sub(False), pool_sub(True), n_sub, borrow_r, blocked)
        muls = draw_mul(rng, lo, hi, n_mul, local)
        divs = draw_div(rng, lo, hi, n_div, local)
        add_head, adds = pull_gentle(adds, 2)
        sub_head, subs = pull_gentle(subs, 2)
        if len(add_head) == 2 and len(sub_head) == 2:
            head = [add_head[0], sub_head[0], add_head[1], sub_head[1]]
            mixed = spread(rng, {"+": adds, "-": subs, "*": muls, "/": divs})
            sets.append(break_runs(head + mixed))
        else:
            sets.append(
                break_runs(
                    spread(rng, {"+": add_head + adds, "-": sub_head + subs, "*": muls, "/": divs})
                )
            )
    validate_sets(sets)
    return sets


def validate_sets(sets: list[list[Q]]) -> None:
    if len(sets) != 10:
        raise AssertionError(len(sets))
    seen_addsub = set()
    for index, (spec, qs) in enumerate(zip(SETS, sets), start=1):
        name, n_add, n_sub, n_mul, n_div, carry_r, borrow_r, lo, hi = spec
        if len(qs) != 100:
            raise AssertionError(f"第{index}套有 {len(qs)} 题")
        counts = {"+": 0, "-": 0, "*": 0, "/": 0}
        carry_n = borrow_n = 0
        local = set()
        for i, q in enumerate(qs):
            counts[q.op] += 1
            key = (q.op, q.a, q.b)
            if key in local:
                raise AssertionError(f"第{index}套第{i+1}题重复 {q.spaced()}")
            local.add(key)
            if q.op in "+-":
                if key in seen_addsub:
                    raise AssertionError(f"加减题跨套重复 {q.spaced()}")
                seen_addsub.add(key)
            if q.op == "+":
                if not (10 <= q.a <= 99 and 10 <= q.b <= 99 and q.ans == q.a + q.b <= 100):
                    raise AssertionError(q)
                if carries(q.a, q.b):
                    carry_n += 1
            elif q.op == "-":
                if not (10 <= q.b <= q.a <= 99 and q.ans == q.a - q.b >= 1):
                    raise AssertionError(q)
                if borrows(q.a, q.b):
                    borrow_n += 1
            elif q.op == "*":
                if not (lo <= q.a <= hi and lo <= q.b <= hi and q.ans == q.a * q.b):
                    raise AssertionError(q)
                if q.a > 9 or q.b > 9:
                    raise AssertionError(q)
            elif q.op == "/":
                if not (lo <= q.b <= hi and lo <= q.ans <= hi and q.a == q.b * q.ans):
                    raise AssertionError(q)
                if q.b > 9 or q.ans > 9 or q.a > 81:
                    raise AssertionError(q)
            else:
                raise AssertionError(q)
            if i >= 1 and qs[i].op == qs[i - 1].op:
                raise AssertionError(f"第{index}套第{i}题起符号连着相同")
        if counts != {"+": n_add, "-": n_sub, "*": n_mul, "/": n_div}:
            raise AssertionError((index, counts, spec))
        if carry_n != int(round(n_add * carry_r)):
            raise AssertionError((index, "进位", carry_n, int(round(n_add * carry_r))))
        if borrow_n != int(round(n_sub * borrow_r)):
            raise AssertionError((index, "退位", borrow_n, int(round(n_sub * borrow_r))))
        # 一步计算：展示串里只能有一个运算符号
        for q in qs:
            symbols = [ch for ch in q.spaced() if ch in "＋－×÷"]
            if symbols != [q.symbol]:
                raise AssertionError(q.spaced())


def mm_twips(mm: float) -> str:
    return str(int(round(mm * 1440 / 25.4)))


def set_run_font(run, size, bold=False, color=None, font=FONT):
    run.bold = bold
    run.italic = False
    run.font.size = Pt(size)
    run.font.name = font
    if color:
        run.font.color.rgb = RGBColor.from_string(color)
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rFonts.set(qn(attr), font)
    lang = rPr.find(qn("w:lang"))
    if lang is None:
        lang = OxmlElement("w:lang")
        rPr.append(lang)
    lang.set(qn("w:val"), "en-US")
    lang.set(qn("w:eastAsia"), "zh-CN")


def set_paragraph_spacing(paragraph, before=0, after=0, line=None):
    fmt = paragraph.paragraph_format
    fmt.space_before = Pt(before)
    fmt.space_after = Pt(after)
    if line is None:
        fmt.line_spacing = 1.0
    else:
        fmt.line_spacing = Pt(line)
        fmt.line_spacing_rule = WD_LINE_SPACING.EXACTLY


def shade_cell(cell, fill: str):
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:shd")):
        tcPr.remove(old)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    tcPr.append(shd)


def set_cell_margins(cell, top=0.6, bottom=0.4, left=0.8, right=0.8):
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:tcMar")):
        tcPr.remove(old)
    tcMar = OxmlElement("w:tcMar")
    for edge, value in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        node = OxmlElement(f"w:{edge}")
        node.set(qn("w:w"), mm_twips(value))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_valign(cell, value="center"):
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:vAlign")):
        tcPr.remove(old)
    align = OxmlElement("w:vAlign")
    align.set(qn("w:val"), value)
    tcPr.append(align)


def set_table_fixed(table, widths_mm: list[float]):
    table.autofit = False
    table.allow_autofit = False
    tbl = table._tbl
    tblPr = tbl.tblPr
    total = sum(widths_mm)
    tblW = tblPr.find(qn("w:tblW"))
    if tblW is None:
        tblW = OxmlElement("w:tblW")
        tblPr.append(tblW)
    tblW.set(qn("w:w"), mm_twips(total))
    tblW.set(qn("w:type"), "dxa")
    jc = tblPr.find(qn("w:jc"))
    if jc is None:
        jc = OxmlElement("w:jc")
        tblPr.append(jc)
    jc.set(qn("w:val"), "center")
    layout = tblPr.find(qn("w:tblLayout"))
    if layout is None:
        layout = OxmlElement("w:tblLayout")
        tblPr.append(layout)
    layout.set(qn("w:type"), "fixed")
    ind = tblPr.find(qn("w:tblInd"))
    if ind is None:
        ind = OxmlElement("w:tblInd")
        tblPr.append(ind)
    ind.set(qn("w:w"), "0")
    ind.set(qn("w:type"), "dxa")
    grid = tbl.find(qn("w:tblGrid"))
    if grid is not None:
        for child, width in zip(list(grid), widths_mm):
            child.set(qn("w:w"), mm_twips(width))
    for row in table.rows:
        for cell, width in zip(row.cells, widths_mm):
            tcPr = cell._tc.get_or_add_tcPr()
            tcW = tcPr.find(qn("w:tcW"))
            if tcW is None:
                tcW = OxmlElement("w:tcW")
                tcPr.append(tcW)
            tcW.set(qn("w:w"), mm_twips(width))
            tcW.set(qn("w:type"), "dxa")


def set_table_borders(table, color=LINE, sz="8"):
    tblPr = table._tbl.tblPr
    borders = tblPr.find(qn("w:tblBorders"))
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tblPr.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = borders.find(qn(f"w:{edge}"))
        if el is None:
            el = OxmlElement(f"w:{edge}")
            borders.append(el)
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), sz)
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)


def clear_table_borders(table):
    set_table_borders(table, color="FFFFFF", sz="0")
    tblPr = table._tbl.tblPr
    borders = tblPr.find(qn("w:tblBorders"))
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = borders.find(qn(f"w:{edge}"))
        el.set(qn("w:val"), "nil")


def set_row_height(row, mm: float):
    tr = row._tr
    trPr = tr.get_or_add_trPr()
    for old in trPr.findall(qn("w:trHeight")):
        trPr.remove(old)
    trHeight = OxmlElement("w:trHeight")
    trHeight.set(qn("w:val"), mm_twips(mm))
    trHeight.set(qn("w:hRule"), "exact")
    trPr.append(trHeight)
    if trPr.find(qn("w:cantSplit")) is None:
        trPr.append(OxmlElement("w:cantSplit"))


def prevent_row_split(table):
    for row in table.rows:
        trPr = row._tr.get_or_add_trPr()
        if trPr.find(qn("w:cantSplit")) is None:
            trPr.append(OxmlElement("w:cantSplit"))


def add_text(paragraph, text, size, bold=False, color=INK, align=None):
    if align is not None:
        paragraph.alignment = align
    run = paragraph.add_run(text)
    set_run_font(run, size, bold=bold, color=color)
    return run


def cell_paragraph(cell, clear=True):
    if clear:
        cell.text = ""
    paragraph = cell.paragraphs[0]
    set_paragraph_spacing(paragraph, 0, 0, 14)
    return paragraph


def add_page_number(paragraph):
    run = paragraph.add_run()
    set_run_font(run, 8, color=MUTED)
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    text = OxmlElement("w:t")
    text.text = "1"
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    r = run._r
    r.append(begin)
    r.append(instr)
    r.append(separate)
    r.append(text)
    r.append(end)


def configure_document(doc: Document):
    section = doc.sections[0]
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.left_margin = Mm(12)
    section.right_margin = Mm(12)
    section.top_margin = Mm(11)
    section.bottom_margin = Mm(11)
    section.header_distance = Mm(5)
    section.footer_distance = Mm(4)
    footer = section.footer
    footer.is_linked_to_previous = False
    paragraph = footer.paragraphs[0]
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(paragraph, 0, 0, 12)
    add_text(paragraph, "二年级上学期  ·  两位数四则运算口算  ·  第 ", 8, color=MUTED)
    add_page_number(paragraph)
    add_text(paragraph, " 页", 8, color=MUTED)
    normal = doc.styles["Normal"]
    normal.font.name = FONT
    normal.font.size = Pt(11)
    normal.font.color.rgb = RGBColor.from_string(INK)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.line_spacing = 1.0
    rPr = normal.element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rFonts.set(qn(attr), FONT)
    doc.core_properties.title = "二年级上学期两位数四则运算口算10套"
    doc.core_properties.subject = "每套100题，限时10分钟。乘除在9以内，没有连续计算。"
    doc.core_properties.category = "小学数学"


def add_answer_line(cell):
    paragraph = cell.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(paragraph, 0, 0, 12)
    paragraph.paragraph_format.left_indent = Mm(7)
    paragraph.paragraph_format.right_indent = Mm(7)
    run = paragraph.add_run(" ")
    set_run_font(run, 8, color=LINE)
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "8")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "7F8C9B")
    pBdr.append(bottom)
    pPr.append(pBdr)


def fill_problem_cell(cell, number: int, q: Q, alt: bool):
    set_cell_margins(cell, top=0.7, bottom=0.5, left=0.6, right=0.6)
    set_valign(cell, "center")
    if alt:
        shade_cell(cell, "F4FAFB")
    number_p = cell_paragraph(cell)
    number_p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    set_paragraph_spacing(number_p, 0, 0, 11)
    add_text(number_p, f"({number})", 8, bold=True, color="3D6F86")
    expr = cell.add_paragraph()
    expr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(expr, 0, 0, 20)
    add_text(expr, f"{q.a} ", 16, color=INK)
    add_text(expr, q.symbol, 16, bold=True, color=OP_COLOR[q.op])
    add_text(expr, f" {q.b} {EQ}", 16, color=INK)
    add_answer_line(cell)


def write_student_page(doc: Document, set_no: int, level: str, qs: list[Q], start_number: int):
    usable = 186.0
    title = doc.add_table(rows=1, cols=2)
    set_table_fixed(title, [118, 68])
    clear_table_borders(title)
    set_row_height(title.rows[0], 8)
    left = cell_paragraph(title.cell(0, 0))
    set_paragraph_spacing(left, 0, 0, 22)
    add_text(left, "二年级上学期口算", 16, bold=True, color=INK)
    right = cell_paragraph(title.cell(0, 1))
    right.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    set_paragraph_spacing(right, 0, 0, 22)
    add_text(right, f"第 {set_no} 套", 16, bold=True, color="1A5276")
    add_text(right, f"  ·  {level}", 12, color="1A5276")

    info = doc.add_paragraph()
    info.alignment = WD_ALIGN_PARAGRAPH.LEFT
    set_paragraph_spacing(info, 1, 0, 16)
    add_text(
        info,
        "姓名 __________    日期 __________    用时 ______ 分 ______ 秒    得分 ______ / 100",
        10,
        color=INK,
    )
    hint = doc.add_paragraph()
    set_paragraph_spacing(hint, 0, 2, 14)
    page_label = "1–50" if start_number == 1 else "51–100"
    add_text(hint, "口算写得数", 9, color=MUTED)
    add_text(hint, "   ＋加", 9, bold=True, color=OP_COLOR["+"])
    add_text(hint, "  －减", 9, bold=True, color=OP_COLOR["-"])
    add_text(hint, "  ×乘", 9, bold=True, color=OP_COLOR["*"])
    add_text(hint, "  ÷除", 9, bold=True, color=OP_COLOR["/"])
    add_text(hint, f"    每题只算一步    限时 10 分钟    本页第 {page_label} 题", 9, color=MUTED)

    cols = 5
    rows = 10
    table = doc.add_table(rows=rows, cols=cols)
    width = usable / cols
    set_table_fixed(table, [width] * cols)
    set_table_borders(table, color="B7C9D4", sz="6")
    for r in range(rows):
        set_row_height(table.rows[r], 23.2)
        for c in range(cols):
            number = start_number + r * cols + c
            fill_problem_cell(table.cell(r, c), number, qs[number - 1], alt=(r % 2 == 1))


def write_answer_page(doc: Document, set_no: int, level: str, qs: list[Q]):
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    set_paragraph_spacing(title, 0, 0, 22)
    add_text(title, f"第 {set_no} 套参考答案", 16, bold=True, color="7B241C")
    add_text(title, f"  ·  {level}", 12, color="7B241C")
    add_text(title, "      家长批改用，不要提前给孩子看", 10, color="A93226")

    carry_n = sum(1 for q in qs if q.op == "+" and carries(q.a, q.b))
    borrow_n = sum(1 for q in qs if q.op == "-" and borrows(q.a, q.b))
    n_add = sum(1 for q in qs if q.op == "+")
    n_sub = sum(1 for q in qs if q.op == "-")
    n_mul = sum(1 for q in qs if q.op == "*")
    n_div = sum(1 for q in qs if q.op == "/")
    meta = doc.add_paragraph()
    set_paragraph_spacing(meta, 1, 2, 14)
    add_text(
        meta,
        f"加法 {n_add} 题（进位 {carry_n}）    减法 {n_sub} 题（退位 {borrow_n}）    "
        f"乘法 {n_mul} 题    除法 {n_div} 题    每题 1 分，90 分及以上为优秀",
        9,
        color=MUTED,
    )

    cols = 5
    rows = 20
    table = doc.add_table(rows=rows, cols=cols)
    width = 186 / cols
    set_table_fixed(table, [width] * cols)
    set_table_borders(table, color="E6D5D2", sz="4")
    for r in range(rows):
        set_row_height(table.rows[r], 11.6)
        for c in range(cols):
            number = r * cols + c + 1
            q = qs[number - 1]
            cell = table.cell(r, c)
            set_cell_margins(cell, top=0.3, bottom=0.2, left=0.7, right=0.4)
            set_valign(cell, "center")
            if r % 2 == 1:
                shade_cell(cell, "FDF8F7")
            paragraph = cell_paragraph(cell)
            paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
            set_paragraph_spacing(paragraph, 0, 0, 14)
            add_text(paragraph, f"({number}) ", 9, color="7F8C9B")
            add_text(paragraph, f"{q.a}{q.symbol}{q.b}{EQ}", 10, color=INK)
            add_text(paragraph, str(q.ans), 11, bold=True, color="1A5276")


ENCOURAGEMENT = "小朋友，看清符号再动笔，你一定可以算出来。"


def write_front_cover(doc: Document):
    """封皮。一整页只留书名、一句鼓励，还有姓名。"""
    table = doc.add_table(rows=1, cols=1)
    set_table_fixed(table, [186])
    set_table_borders(table, color="1A5276", sz="12")
    set_row_height(table.rows[0], 248)
    cell = table.cell(0, 0)
    set_cell_margins(cell, top=12, bottom=12, left=10, right=10)
    set_valign(cell, "center")
    shade_cell(cell, "F7FBFD")

    kicker = cell_paragraph(cell)
    kicker.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(kicker, 0, 0, 20)
    add_text(kicker, "小学数学  ·  二年级上学期", 14, color="1A5276")

    title = cell.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(title, 6, 0, 40)
    add_text(title, "口算练习", 36, bold=True, color=INK)

    sub = cell.add_paragraph()
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(sub, 2, 0, 26)
    add_text(sub, "两位数四则运算", 20, color=INK)

    chips = cell.add_paragraph()
    chips.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(chips, 4, 2, 22)
    add_text(chips, "10 套", 14, bold=True, color="1A5276")
    add_text(chips, "     每套 100 题", 14, bold=True, color="1A5276")
    add_text(chips, "     限时 10 分钟", 14, bold=True, color="1A5276")

    quote = cell.add_paragraph()
    quote.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(quote, 10, 8, 32)
    quote.paragraph_format.left_indent = Mm(8)
    quote.paragraph_format.right_indent = Mm(8)
    add_text(quote, ENCOURAGEMENT, 18, bold=True, color="1E7A46")
    pPr = quote._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    for edge in ("top", "bottom"):
        line = OxmlElement(f"w:{edge}")
        line.set(qn("w:val"), "single")
        line.set(qn("w:sz"), "12")
        line.set(qn("w:space"), "8")
        line.set(qn("w:color"), "1E7A46")
        pBdr.append(line)
    pPr.append(pBdr)

    name = cell.add_paragraph()
    name.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(name, 8, 0, 22)
    add_text(name, "姓名 __________          班级 __________", 14, color=INK)


def write_cover(doc: Document):
    kicker = doc.add_paragraph()
    kicker.alignment = WD_ALIGN_PARAGRAPH.LEFT
    set_paragraph_spacing(kicker, 2, 0, 28)
    add_text(kicker, "使用说明", 20, bold=True, color=INK)

    chips = doc.add_paragraph()
    set_paragraph_spacing(chips, 1, 2, 18)
    add_text(chips, "10 套，每套 100 题，限时 10 分钟。", 12, color="1A5276")

    rule_title = doc.add_paragraph()
    set_paragraph_spacing(rule_title, 2, 1, 16)
    add_text(rule_title, "怎么做", 13, bold=True, color=INK)

    rules = [
        "加法、减法都是两位数。相加的和不超过 100，相减的差大于 0。",
        "乘法、除法都在 9 以内。除法用乘法口诀来想，都能整除，没有余数。",
        "每题只有一步。没有连加、连减，也没有加减乘除混合在一起的题。",
        "看清符号再写得数。到 10 分钟就停笔，记下用时和做对的题数。",
    ]
    for text in rules:
        paragraph = doc.add_paragraph()
        set_paragraph_spacing(paragraph, 0, 0, 16)
        add_text(paragraph, "·  " + text, 10.5, color=INK)

    ex_title = doc.add_paragraph()
    set_paragraph_spacing(ex_title, 3, 1, 16)
    add_text(ex_title, "四种题长这样", 13, bold=True, color=INK)

    examples = [
        ("加法", "46 ＋ 27 ＝ 73", "+"),
        ("减法", "80 － 36 ＝ 44", "-"),
        ("乘法", "6 × 8 ＝ 48", "*"),
        ("除法", "56 ÷ 7 ＝ 8", "/"),
    ]
    table = doc.add_table(rows=2, cols=4)
    set_table_fixed(table, [46.5] * 4)
    set_table_borders(table, color="D5E1EA", sz="6")
    for i, (label, sample, op) in enumerate(examples):
        top = table.cell(0, i)
        bottom = table.cell(1, i)
        shade_cell(top, "F4FAFB")
        set_cell_margins(top, 0.8, 0.2, 1, 1)
        set_cell_margins(bottom, 0.4, 0.8, 1, 1)
        set_valign(top, "center")
        set_valign(bottom, "center")
        p1 = cell_paragraph(top)
        p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_paragraph_spacing(p1, 0, 0, 14)
        add_text(p1, label, 10, bold=True, color=OP_COLOR[op])
        p2 = cell_paragraph(bottom)
        p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_paragraph_spacing(p2, 0, 0, 18)
        add_text(p2, sample, 13, color=INK)
    set_row_height(table.rows[0], 7)
    set_row_height(table.rows[1], 9)

    note = doc.add_paragraph()
    set_paragraph_spacing(note, 1, 1, 14)
    add_text(note, "不会出现 12＋8＋3，也不会出现 6×7＋2 或 10×3＋2×3 这样的连续计算。", 9, color=MUTED)

    diff_title = doc.add_paragraph()
    set_paragraph_spacing(diff_title, 2, 1, 16)
    add_text(diff_title, "十套由易到难", 13, bold=True, color=INK)

    diff_rows = [
        ("套次", "程度", "加减法", "乘除法"),
        ("第 1–2 套", "入门", "大多不进位、不退位", "口诀 1～5"),
        ("第 3–4 套", "基础", "大约一半要进位、退位", "口诀 1～6"),
        ("第 5–6 套", "巩固", "进位、退位更多", "扩展到 7、8"),
        ("第 7–8 套", "提高", "以进位、退位为主", "口诀里的 7、8、9"),
        ("第 9–10 套", "综合", "进位、退位为主", "2～9，乘除更多"),
    ]
    diff = doc.add_table(rows=len(diff_rows), cols=4)
    set_table_fixed(diff, [32, 24, 70, 60])
    set_table_borders(diff, color="D5E1EA", sz="4")
    for r, row_text in enumerate(diff_rows):
        set_row_height(diff.rows[r], 6.4)
        for c, text in enumerate(row_text):
            cell = diff.cell(r, c)
            set_cell_margins(cell, 0.3, 0.2, 1.2, 0.6)
            set_valign(cell, "center")
            if r == 0:
                shade_cell(cell, "E7F2F6")
            paragraph = cell_paragraph(cell)
            set_paragraph_spacing(paragraph, 0, 0, 12)
            add_text(paragraph, text, 9, bold=(r == 0), color=INK if r else MUTED if c else INK)

    print_title = doc.add_paragraph()
    set_paragraph_spacing(print_title, 3, 1, 16)
    add_text(print_title, "打印", 13, bold=True, color=INK)
    for text in (
        "A4 纸，纵向。第 1 页是封皮，第 2 页是说明，第 3–22 页给孩子做，第 23–32 页是答案。",
        "每套两页、共 100 题。可以两页一起限时 10 分钟，也可以每页限时 5 分钟。",
        "除法如果还没学，先做加减乘，除法回头用乘法口诀想。答案页不要提前发给孩子。",
    ):
        paragraph = doc.add_paragraph()
        set_paragraph_spacing(paragraph, 0, 0, 15)
        add_text(paragraph, "·  " + text, 10, color=INK)

    score = doc.add_paragraph()
    set_paragraph_spacing(score, 2, 0, 15)
    add_text(score, "每题 1 分，满分 100 分。90 分及以上优秀，80–89 分良好，60–79 分及格。", 10, color=MUTED)


def build_document(sets: list[list[Q]]) -> Document:
    doc = Document()
    configure_document(doc)
    for paragraph in list(doc.paragraphs):
        if not paragraph.text:
            paragraph._element.getparent().remove(paragraph._element)
    write_front_cover(doc)
    doc.add_page_break()
    write_cover(doc)
    for index, (spec, qs) in enumerate(zip(SETS, sets), start=1):
        level = spec[0]
        doc.add_page_break()
        write_student_page(doc, index, level, qs, 1)
        doc.add_page_break()
        write_student_page(doc, index, level, qs, 51)
    for index, (spec, qs) in enumerate(zip(SETS, sets), start=1):
        doc.add_page_break()
        write_answer_page(doc, index, spec[0], qs)
    return doc


def validate_document(path: Path, sets: list[list[Q]]) -> None:
    doc = Document(str(path))
    student_pages = []
    answer_pages = []
    for table in doc.tables:
        texts = []
        for row in table.rows:
            for cell in row.cells:
                texts.append(re.sub(r"\s+", " ", cell.text).strip())
        if (
            len(texts) == 50
            and re.match(r"\(\d+\)", texts[0])
            and EQ in texts[0]
            and not re.search(re.escape(EQ) + r"\s*\d", texts[0])
        ):
            student_pages.append(texts)
        elif len(texts) == 100 and texts[0].startswith("(1)") and re.search(re.escape(EQ) + r"\d", texts[0]):
            answer_pages.append(texts)
    if len(student_pages) != 20:
        raise AssertionError(f"学生页表格数量是 {len(student_pages)}，应为 20")
    if len(answer_pages) != 10:
        raise AssertionError(f"答案页表格数量是 {len(answer_pages)}，应为 10")
    for s, qs in enumerate(sets):
        page_a = student_pages[s * 2]
        page_b = student_pages[s * 2 + 1]
        for n, q in enumerate(qs, start=1):
            cell = page_a[n - 1] if n <= 50 else page_b[n - 51]
            if f"({n})" not in cell or q.spaced() not in cell.replace("  ", " "):
                # 运行被拆开后，空格可能还在
                compact_src = cell.replace(" ", "")
                expect = f"({n}){q.a}{q.symbol}{q.b}{EQ}"
                if expect not in compact_src:
                    raise AssertionError(f"第{s+1}套第{n}题排版不符：期望 {expect}，实际 {cell}")
            symbols = re.findall("[＋－×÷]", cell)
            if symbols != [q.symbol]:
                raise AssertionError(f"第{s+1}套第{n}题运算符号异常：{cell}")
        for n, q in enumerate(qs, start=1):
            cell = answer_pages[s][n - 1].replace(" ", "")
            expect = f"({n}){q.a}{q.symbol}{q.b}{EQ}{q.ans}"
            if cell != expect:
                raise AssertionError(f"答案不符：期望 {expect}，实际 {cell}")
    # 封面例题本身必须算对
    cover = "\n".join(p.text for p in doc.paragraphs)
    examples = "\n".join(cell.text for table in doc.tables for row in table.rows for cell in row.cells)
    for sample in ("46 ＋ 27 ＝ 73", "80 － 36 ＝ 44", "6 × 8 ＝ 48", "56 ÷ 7 ＝ 8"):
        if sample not in examples:
            raise AssertionError(f"封面缺少例题 {sample}")
    if "连续计算" not in cover:
        raise AssertionError("说明页没有写明不出现连续计算")
    all_text = cover + "\n" + "\n".join(
        cell.text for table in doc.tables for row in table.rows for cell in row.cells
    )
    if ENCOURAGEMENT not in all_text:
        raise AssertionError("封皮缺少鼓励的话")
    if "第 1 页是封皮" not in cover:
        raise AssertionError("说明页的页码没有改成封皮之后的页码")


def main():
    sets = build_sets()
    doc = build_document(sets)
    OUT.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT)
    validate_document(OUT, sets)
    print(f"已生成 {OUT}")
    for i, (spec, qs) in enumerate(zip(SETS, sets), start=1):
        carry_n = sum(1 for q in qs if q.op == "+" and carries(q.a, q.b))
        borrow_n = sum(1 for q in qs if q.op == "-" and borrows(q.a, q.b))
        two_digit_div = sum(1 for q in qs if q.op == "/" and q.a >= 10)
        print(
            f"第{i}套 {spec[0]}  加{spec[1]}(进位{carry_n}) 减{spec[2]}(退位{borrow_n}) "
            f"乘{spec[3]} 除{spec[4]}(两位数被除数{two_digit_div})  "
            f"开头：{'，'.join(q.spaced() for q in qs[:4])}"
        )


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        print(f"生成失败：{exc}", file=sys.stderr)
        raise
