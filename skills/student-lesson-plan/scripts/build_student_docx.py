#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""根据 lesson.json 生成「学员版网球课后教案」Word 文档（固定五大块版式）。

用法：
    python3 build_student_docx.py --data lesson.json
    python3 build_student_docx.py --data lesson.json --out "<学员>-<YYYY-MM-DD>教案.docx"

只依赖 python-docx（pip install python-docx）。
"""

import argparse
import json
import os
import re
import sys
from datetime import datetime

try:
    from docx import Document
    from docx.shared import Pt, Cm, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
except ImportError:
    sys.exit("缺少 python-docx，请先执行：pip install python-docx")

BLACK = RGBColor(0, 0, 0)
SONG = "宋体"
HEI = "黑体"
TNR = "Times New Roman"

# 首尾高亮文本框配色（浅黄底 + 金色实线）
BOX_FILL = "FFF6D9"
BOX_BORDER = "C9A227"
BOX_TEXT = RGBColor(0x4D, 0x38, 0x00)

# 完成情况反馈框配色（浅蓝底 + 蓝色虚线 + 深蓝标题，与首尾高亮框明显区分）
FEEDBACK_FILL = "E8F3FF"
FEEDBACK_BORDER = "2E75B6"
FEEDBACK_BORDER_SZ = "12"
FEEDBACK_TITLE_COLOR = RGBColor(0x1F, 0x4E, 0x79)

HEADER_FILL = "F2F2F2"
GRAY = RGBColor(0x80, 0x80, 0x80)

FEEDBACK_TITLE = "完成情况反馈（下次上课前告诉教练）"
FEEDBACK_QUESTIONS = ["是否完成？", "完成时遇到什么问题？", "哪个动作仍然不稳定？"]
HOMEWORK_MOTTO = "作业不只是布置任务，而是成为下一节课的教学依据💪"


# --------------------------------------------------------------------------
# 基础排版工具
# --------------------------------------------------------------------------
def set_run_font(run, east=SONG, ascii_=TNR, size=12, bold=False, color=BLACK):
    run.font.name = ascii_
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:ascii"), ascii_)
    rFonts.set(qn("w:hAnsi"), ascii_)
    rFonts.set(qn("w:eastAsia"), east)
    rFonts.set(qn("w:cs"), ascii_)


def style_font(style, east, ascii_, size, bold):
    style.font.name = ascii_
    style.font.size = Pt(size)
    style.font.bold = bold
    style.font.color.rgb = BLACK
    rPr = style.element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:ascii"), ascii_)
    rFonts.set(qn("w:hAnsi"), ascii_)
    rFonts.set(qn("w:eastAsia"), east)
    rFonts.set(qn("w:cs"), ascii_)
    for attr in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        if rFonts.get(qn(attr)) is not None:
            del rFonts.attrib[qn(attr)]


def setup_styles(doc):
    normal = doc.styles["Normal"]
    style_font(normal, SONG, TNR, 12, False)
    pf = normal.paragraph_format
    pf.line_spacing = 1.5
    pf.space_before = Pt(0)
    pf.space_after = Pt(4)
    pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf.first_line_indent = Pt(24)

    h1 = doc.styles["Heading 1"]
    style_font(h1, HEI, TNR, 14, True)
    h1.paragraph_format.space_before = Pt(10)
    h1.paragraph_format.space_after = Pt(5)
    h1.paragraph_format.first_line_indent = Pt(0)
    h1.paragraph_format.line_spacing = 1.5
    h1.paragraph_format.keep_with_next = True

    h2 = doc.styles["Heading 2"]
    style_font(h2, HEI, TNR, 12, True)
    h2.paragraph_format.space_before = Pt(8)
    h2.paragraph_format.space_after = Pt(4)
    h2.paragraph_format.first_line_indent = Pt(0)
    h2.paragraph_format.line_spacing = 1.5
    h2.paragraph_format.keep_with_next = True

    lb = doc.styles["List Bullet"]
    style_font(lb, SONG, TNR, 12, False)
    lb.paragraph_format.line_spacing = 1.5
    lb.paragraph_format.space_after = Pt(4)
    lb.paragraph_format.first_line_indent = Pt(0)
    lb.paragraph_format.left_indent = Cm(0.74)
    lb.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT


def para(doc, text, size=12, bold=False, east=SONG, indent=True,
         align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_after=4):
    p = doc.add_paragraph()
    run = p.add_run(text)
    set_run_font(run, east=east, size=size, bold=bold)
    p.paragraph_format.alignment = align
    p.paragraph_format.space_after = Pt(space_after)
    if not indent:
        p.paragraph_format.first_line_indent = Pt(0)
    return p


def bullet(doc, text):
    p = doc.add_paragraph(style="List Bullet")
    r = p.add_run(text)
    set_run_font(r, size=12)
    return p


def highlight_box(doc, text, before=2):
    """浅黄底纹 + 细边框的居中加粗段落，承担“高亮文本框”角色。"""
    p = doc.add_paragraph()
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    for edge in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "8")
        el.set(qn("w:space"), "6")
        el.set(qn("w:color"), BOX_BORDER)
        pBdr.append(el)
    pPr.append(pBdr)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), BOX_FILL)
    pPr.append(shd)
    pf = p.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf.first_line_indent = Pt(0)
    pf.left_indent = Cm(0.3)
    pf.right_indent = Cm(0.3)
    pf.space_before = Pt(before)
    pf.space_after = Pt(14)
    pf.line_spacing = 1.4
    run = p.add_run(text)
    set_run_font(run, east=SONG, size=12, bold=True, color=BOX_TEXT)
    return p


def feedback_block(doc):
    """课后练习清单表格之后的独立高亮文本框：完成情况反馈三问 + 灰色小字。

    用 1×1 表格实现文本框：浅蓝底 #E8F3FF + 蓝色虚线边框 #2E75B6 + 深蓝标题 #1F4E79，
    与首尾的浅黄底金边高亮框明显区分（不要改成同款）。
    """
    fb = doc.add_table(rows=1, cols=1)
    fb.alignment = WD_TABLE_ALIGNMENT.CENTER
    fb.autofit = False
    tblPr = fb._tbl.tblPr
    # 清掉 python-docx 默认的 tblW / tblLayout，避免重复元素
    for tag in ("tblW", "tblLayout"):
        for el in tblPr.findall(qn(f"w:{tag}")):
            tblPr.remove(el)
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), str(int(15.5 * 567)))
    tblW.set(qn("w:type"), "dxa")
    tblPr.append(tblW)
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)

    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "dashed")
        el.set(qn("w:sz"), FEEDBACK_BORDER_SZ)
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), FEEDBACK_BORDER)
        borders.append(el)
    tblPr.append(borders)

    mar = OxmlElement("w:tblCellMar")
    for side, w in (("top", "100"), ("left", "180"), ("bottom", "100"), ("right", "180")):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:w"), w)
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tblPr.append(mar)

    row = fb.rows[0]
    trPr = row._tr.get_or_add_trPr()
    cant = OxmlElement("w:cantSplit")
    cant.set(qn("w:val"), "true")
    trPr.append(cant)
    cell = row.cells[0]
    cell.width = Cm(15.5)
    shade(cell, FEEDBACK_FILL)

    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.first_line_indent = Pt(0)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.2
    r = p.add_run(FEEDBACK_TITLE)
    set_run_font(r, east=SONG, size=11, bold=True, color=FEEDBACK_TITLE_COLOR)
    for q in FEEDBACK_QUESTIONS:
        bp = cell.add_paragraph(style="List Bullet")
        bp.paragraph_format.space_after = Pt(2)
        rr = bp.add_run(q)
        set_run_font(rr, size=11)
    p2 = cell.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p2.paragraph_format.first_line_indent = Pt(0)
    p2.paragraph_format.space_before = Pt(5)
    p2.paragraph_format.space_after = Pt(0)
    r2 = p2.add_run(HOMEWORK_MOTTO)
    set_run_font(r2, size=10.5, color=GRAY)


def shade(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hexcolor)
    tcPr.append(shd)


def table_borders(table, sz=4):
    tblPr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), str(sz))
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "000000")
        borders.append(el)
    tblPr.append(borders)
    mar = OxmlElement("w:tblCellMar")
    for side in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:w"), "108" if side in ("left", "right") else "40")
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tblPr.append(mar)


def _row_flag(row, tag):
    trPr = row._tr.get_or_add_trPr()
    el = OxmlElement(tag)
    el.set(qn("w:val"), "true")
    trPr.append(el)


def make_table(doc, headers, rows, widths_cm, first_col_center=True,
               first_col_size=10.5):
    """rows: list of list[str]；widths_cm: list[float]"""
    ncols = len(headers)
    t = doc.add_table(rows=1 + len(rows), cols=ncols)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    table_borders(t)
    tblPr = t._tbl.tblPr
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), str(int(sum(widths_cm) * 567)))
    tblW.set(qn("w:type"), "dxa")
    tblPr.append(tblW)

    for i, h in enumerate(headers):
        c = t.rows[0].cells[i]
        c.width = Cm(widths_cm[i])
        c.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        shade(c, HEADER_FILL)
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.first_line_indent = Pt(0)
        p.paragraph_format.line_spacing = 1.0
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        set_run_font(r, size=10.5, bold=True)
    _row_flag(t.rows[0], "w:tblHeader")
    _row_flag(t.rows[0], "w:cantSplit")

    for ri, row in enumerate(rows):
        tr = t.rows[ri + 1]
        _row_flag(tr, "w:cantSplit")
        for ci, val in enumerate(row):
            c = tr.cells[ci]
            c.width = Cm(widths_cm[ci])
            c.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            p = c.paragraphs[0]
            p.paragraph_format.first_line_indent = Pt(0)
            p.paragraph_format.line_spacing = 1.0
            p.paragraph_format.space_after = Pt(0)
            if ci == 0 and first_col_center:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                r = p.add_run(val)
                set_run_font(r, size=first_col_size, bold=False)
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                if isinstance(val, dict):
                    # 带加粗小标题的单元格：{"title": "...", "text": "..."}
                    if val.get("title"):
                        r1 = p.add_run(val["title"])
                        set_run_font(r1, size=10.5, bold=True)
                    if val.get("text"):
                        r2 = p.add_run(val["text"])
                        set_run_font(r2, size=10.5, bold=False)
                else:
                    r = p.add_run(val)
                    set_run_font(r, size=10.5, bold=False)
    return t


def add_page_number(section):
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run()
    f1 = OxmlElement("w:fldChar")
    f1.set(qn("w:fldCharType"), "begin")
    it = OxmlElement("w:instrText")
    it.set(qn("xml:space"), "preserve")
    it.text = "PAGE"
    f2 = OxmlElement("w:fldChar")
    f2.set(qn("w:fldCharType"), "end")
    run._r.append(f1)
    run._r.append(it)
    run._r.append(f2)
    set_run_font(run, size=9)


def default_widths(ncols):
    total = 15.5
    if ncols == 2:
        return [3.2, 12.3]
    if ncols == 3:
        return [1.4, 7.1, 7.0]
    first = 3.0
    rest = (total - first) / (ncols - 1)
    return [first] + [rest] * (ncols - 1)


# --------------------------------------------------------------------------
# 主流程
# --------------------------------------------------------------------------
REQUIRED = ["title", "date", "student", "coach", "summary", "goals",
            "key_points", "mistakes", "homework", "closing"]
ALLOWED_TOP = set(REQUIRED)
ALLOWED_KP = {"title", "bullets", "table", "note", "after_lead", "after_bullets"}
ALLOWED_HW = {"title", "detail", "standard"}
MAX_TABLE_WIDTH_CM = 16.0  # A4 宽 21 cm，左右页边距各 2.5 cm，版心宽 16 cm


def _is_nonempty_str(v):
    return isinstance(v, str) and v.strip() != ""


def _is_number(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def validate(data):
    """严格校验 lesson.json；收集全部错误后一次列出再退出。"""
    if not isinstance(data, dict):
        print("lesson.json 校验失败，共 1 处问题：")
        print("  1. 顶层必须是一个 JSON 对象")
        raise SystemExit(1)

    errors = []

    def err(msg):
        errors.append(msg)

    def check_str_list(v, path):
        if not isinstance(v, list) or not v:
            err(f"{path} 必须是非空字符串列表")
            return
        for i, item in enumerate(v, 1):
            if not _is_nonempty_str(item):
                err(f"{path} 第 {i} 项必须是非空字符串")

    def check_table(tb, path):
        if not isinstance(tb, dict):
            err(f"{path} 必须是对象，包含 headers 和 rows")
            return
        for k in sorted(set(tb) - {"headers", "rows", "widths"}):
            err(f"{path} 有未知字段: {k}")
        headers = tb.get("headers")
        rows = tb.get("rows")
        ncols = None
        if not isinstance(headers, list) or not headers:
            err(f"{path}.headers 必须是非空字符串列表")
        else:
            ncols = len(headers)
            for i, h in enumerate(headers, 1):
                if not _is_nonempty_str(h):
                    err(f"{path}.headers 第 {i} 项必须是非空字符串")
        if not isinstance(rows, list) or not rows:
            err(f"{path}.rows 必须是非空二维列表")
        else:
            for ri, row in enumerate(rows, 1):
                if not isinstance(row, list):
                    err(f"{path}.rows 第 {ri} 行必须是列表")
                    continue
                if ncols is not None and len(row) != ncols:
                    err(f"{path}.rows 第 {ri} 行有 {len(row)} 列，与表头列数 {ncols} 不一致")
                for ci, cell in enumerate(row, 1):
                    if not _is_nonempty_str(cell):
                        err(f"{path}.rows 第 {ri} 行第 {ci} 列必须是非空字符串")
        if tb.get("widths") is not None:
            ws = tb["widths"]
            if not isinstance(ws, list) or not ws:
                err(f"{path}.widths 必须是非空数字列表")
            else:
                for wi, w in enumerate(ws, 1):
                    if not _is_number(w) or w <= 0:
                        err(f"{path}.widths 第 {wi} 项必须是正数")
                if ncols is not None and len(ws) != ncols:
                    err(f"{path}.widths 有 {len(ws)} 项，与列数 {ncols} 不一致")
                nums = [w for w in ws if _is_number(w)]
                if len(nums) == len(ws) and sum(nums) > MAX_TABLE_WIDTH_CM:
                    err(f"{path}.widths 列宽之和 {sum(nums):.2f} cm 超过上限 {MAX_TABLE_WIDTH_CM} cm")

    # 1) 顶层必填与未知字段
    missing = [k for k in REQUIRED if k not in data or data[k] in (None, "", [], {})]
    for k in missing:
        err(f"缺少必填字段或为空: {k}")
    for k in sorted(set(data) - ALLOWED_TOP):
        err(f"未知字段（检查是否拼错）: {k}")

    # 2) 顶层文本字段
    for k in ("title", "date", "student", "coach", "summary", "closing"):
        if k in data and k not in missing and not _is_nonempty_str(data[k]):
            err(f"{k} 必须是非空字符串")

    # 3) 日期格式与真实性
    d = data.get("date")
    if _is_nonempty_str(d) and "date" not in missing:
        if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", d):
            err(f"date 必须是 YYYY-MM-DD 格式，当前为: {d!r}")
        else:
            try:
                datetime.strptime(d, "%Y-%m-%d")
            except ValueError:
                err(f"date 不是真实存在的日期: {d}")

    # 4) goals
    if "goals" in data and "goals" not in missing:
        check_str_list(data["goals"], "goals")

    # 5) key_points
    if "key_points" in data and "key_points" not in missing:
        kps = data["key_points"]
        if not isinstance(kps, list) or not kps:
            err("key_points 必须是非空列表")
        else:
            content_keys = ("bullets", "table", "note", "after_lead", "after_bullets")
            for i, kp in enumerate(kps, 1):
                p = f"key_points 第 {i} 项"
                if not isinstance(kp, dict):
                    err(f"{p} 必须是对象")
                    continue
                for k in sorted(set(kp) - ALLOWED_KP):
                    err(f"{p} 有未知字段: {k}")
                if not _is_nonempty_str(kp.get("title")):
                    err(f"{p} 缺少 title 或 title 不是非空字符串")
                if not any(kp.get(k) not in (None, "", [], {}) for k in content_keys):
                    err(f"{p} 没有任何内容（bullets/table/note/after_lead/after_bullets 至少给一个）")
                if kp.get("bullets") is not None:
                    check_str_list(kp["bullets"], f"{p}.bullets")
                if kp.get("after_bullets") is not None:
                    check_str_list(kp["after_bullets"], f"{p}.after_bullets")
                if kp.get("after_lead") is not None:
                    if not _is_nonempty_str(kp["after_lead"]):
                        err(f"{p}.after_lead 必须是非空字符串")
                    elif kp.get("after_bullets") in (None, "", []):
                        err(f"{p} 有 after_lead 但缺少 after_bullets")
                if kp.get("note") is not None and not _is_nonempty_str(kp["note"]):
                    err(f"{p}.note 必须是非空字符串")
                if kp.get("table") is not None:
                    check_table(kp["table"], f"{p}.table")

    # 6) mistakes
    if "mistakes" in data and "mistakes" not in missing:
        ms = data["mistakes"]
        if not isinstance(ms, list) or not ms:
            err("mistakes 必须是非空列表（每项 [错误表现, 纠正方法]）")
        else:
            for i, row in enumerate(ms, 1):
                if not isinstance(row, list):
                    err(f"mistakes 第 {i} 行必须是 [错误表现, 纠正方法] 二元列表")
                    continue
                if len(row) != 2:
                    err(f"mistakes 第 {i} 行必须有 2 个元素（错误表现, 纠正方法），当前 {len(row)} 个")
                for ci, cell in enumerate(row, 1):
                    if not _is_nonempty_str(cell):
                        err(f"mistakes 第 {i} 行第 {ci} 列必须是非空字符串")

    # 7) homework
    if "homework" in data and "homework" not in missing:
        hw = data["homework"]
        if not isinstance(hw, list) or not hw:
            err("homework 必须是非空列表")
        else:
            for i, h in enumerate(hw, 1):
                p = f"homework 第 {i} 项"
                if not isinstance(h, dict):
                    err(f"{p} 必须是对象")
                    continue
                for k in sorted(set(h) - ALLOWED_HW):
                    err(f"{p} 有未知字段: {k}")
                if not _is_nonempty_str(h.get("title")):
                    err(f"{p} 缺少 title 或 title 不是非空字符串")
                if not _is_nonempty_str(h.get("standard")):
                    err(f"{p} 缺少 standard 或 standard 不是非空字符串")
                if h.get("detail") is not None and not isinstance(h["detail"], str):
                    err(f"{p}.detail 必须是字符串")

    if errors:
        print(f"lesson.json 校验失败，共 {len(errors)} 处问题：")
        for i, e in enumerate(errors, 1):
            print(f"  {i}. {e}")
        raise SystemExit(1)


def build(data, out_path):
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21)
    sec.page_height = Cm(29.7)
    sec.top_margin = sec.bottom_margin = Cm(2.5)
    sec.left_margin = sec.right_margin = Cm(2.5)
    setup_styles(doc)

    # 标题
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Pt(0)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.2
    r = p.add_run(data["title"])
    set_run_font(r, east=HEI, size=18, bold=True)

    # 副标题
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Pt(0)
    p.paragraph_format.space_after = Pt(10)
    p.paragraph_format.line_spacing = 1.0
    r = p.add_run(f'{data["date"]}  ｜  学员：{data["student"]}  ｜  教练：{data["coach"]}')
    set_run_font(r, size=10.5)

    # 顶部高亮总结框
    highlight_box(doc, data["summary"])

    # 一、今天的目标
    doc.add_heading("一、今天的目标", level=1)
    for g in data["goals"]:
        bullet(doc, g)

    # 二、动作要点
    doc.add_heading("二、动作要点", level=1)
    for idx, kp in enumerate(data["key_points"], 1):
        doc.add_heading(f'{idx}. {kp["title"]}', level=2)
        for b in kp.get("bullets", []):
            bullet(doc, b)
        if kp.get("table"):
            tb = kp["table"]
            headers = tb["headers"]
            rows = tb["rows"]
            widths = tb.get("widths") or default_widths(len(headers))
            table_extra(doc, headers, rows, widths)
        if kp.get("note"):
            para(doc, kp["note"])
        if kp.get("after_lead"):
            para(doc, kp["after_lead"], space_after=2)
        for b in kp.get("after_bullets", []):
            bullet(doc, b)

    # 三、常见错误提醒
    doc.add_heading("三、常见错误提醒", level=1)
    make_table(doc, ["错误表现", "纠正方法"], data["mistakes"], [5.5, 10.0])

    # 四、课后练习清单
    doc.add_heading("四、课后练习清单", level=1)
    rows = []
    for h in data["homework"]:
        cell = {"title": h["title"], "text": h.get("detail", "")}
        rows.append(["□", cell, h["standard"]])
    t = make_table(doc, ["完成", "练什么", "达标标准（数量 + 感觉）"], rows, [1.4, 7.1, 7.0])
    for row in t.rows[1:]:
        for r_ in row.cells[0].paragraphs[0].runs:
            r_.font.size = Pt(12)

    # 课后作业：完成情况反馈 + 灰色小字
    feedback_block(doc)

    # 尾部高亮框
    highlight_box(doc, data["closing"], before=12)

    add_page_number(sec)
    doc.save(out_path)


def table_extra(doc, headers, rows, widths):
    """动作要点里的通用表格（列数任意）。"""
    make_table(doc, headers, rows, widths)


def safe_name(text):
    cleaned = re.sub(r'[\\/:*?"<>|\s]+', "", text)
    cleaned = re.sub(r"\.{2,}", ".", cleaned).strip(".")
    return cleaned


def main():
    ap = argparse.ArgumentParser(description="生成学员版网球课后教案（.docx）")
    ap.add_argument("--data", required=True, help="lesson.json 路径")
    ap.add_argument("--out", default=None, help="输出 docx 路径（默认：<学员>-<日期>教案.docx）")
    args = ap.parse_args()

    try:
        with open(args.data, "r", encoding="utf-8") as f:
            data = json.load(f)
    except FileNotFoundError:
        raise SystemExit(f"找不到 lesson.json：{args.data}")
    except json.JSONDecodeError as e:
        raise SystemExit(f"lesson.json 不是合法 JSON（第 {e.lineno} 行第 {e.colno} 列）：{e.msg}")
    except OSError as e:
        raise SystemExit(f"无法读取 lesson.json：{e}")
    validate(data)

    student_part = safe_name(data["student"]) or "学员"
    out = args.out or f'{student_part}-{data["date"]}教案.docx'
    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    build(data, out)
    print("已生成:", os.path.abspath(out))


if __name__ == "__main__":
    main()