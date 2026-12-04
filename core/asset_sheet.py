# -*- coding: utf-8 -*-
"""《用于研发活动的固定（无形）资产使用清单/工时记录表》。

样表里没有这张表，所以按图片的样式用 python-docx 画：
29 列（序号…用途 + 12 个月工时 + 累计/占比/备注），按项目各出一张，
项目编号/名称/负责人/使用部门在数据行里纵向合并。

能填的：项目、部门、资产编号/名称、原值（页面补录）、1-12 月研发工时、
累计工时、工时占比；其余（类别、型号、数量、购置日期、责任人、用途）留白。
"""
from __future__ import annotations

from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

HEADERS = ["序号", "研发项目编号", "研发项目名称", "项目负责人", "使用部门",
           "资产编号", "资产名称", "资产类别", "型号", "数量", "购置日期",
           "原值", "资产责任部门", "用于研发活动的用途"]
MONTH_COLS = 12
TAIL = ["本月累计使用工时", "工时占比", "备注"]
NCOL = len(HEADERS) + MONTH_COLS + len(TAIL)          # 14 + 12 + 3 = 29

# 相对宽度，最后整体缩放到 A4 横向可用宽度 22.8cm
WIDTHS = [0.8, 1.0, 2.0, 0.8, 1.2, 1.9, 2.0, 0.9, 0.8, 0.6, 1.1, 1.5, 1.1, 1.1] + \
         [1.35] * MONTH_COLS + [1.5, 1.5, 0.7]
PAPER_CM = 36.9   # A3 横向：29 列在 A4 上月份列只有 0.9cm，数字必然折行
FONT = "宋体"
SIZE = 7
SHADE = "DEEAF6"


def _el(tag, **attrs):
    e = OxmlElement(tag)
    for k, v in attrs.items():
        e.set(qn("w:" + k), str(v))
    return e


def _shade(cell, color=SHADE):
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.append(_el("w:shd", val="clear", color="auto", fill=color))


# tblPr 子元素必须按 schema 顺序排，否则 Word 直接忽略（tblCellMar 尤其明显）
_ORDER = ["tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize",
          "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd",
          "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook", "tblCaption",
          "tblDescription"]


def _reorder(tblPr):
    def rank(el):
        tag = el.tag.split("}")[-1]
        return _ORDER.index(tag) if tag in _ORDER else len(_ORDER)
    kids = sorted(list(tblPr), key=rank)
    for k in list(tblPr):
        tblPr.remove(k)
    for k in kids:
        tblPr.append(k)


def _cell_margins(table, twips=28):
    tblPr = table._tbl.tblPr
    mar = tblPr.find(qn("w:tblCellMar"))
    if mar is None:
        mar = _el("w:tblCellMar")
        tblPr.append(mar)
    for side in ("top", "left", "bottom", "right"):
        e = mar.find(qn("w:" + side))
        if e is None:
            e = _el("w:" + side)
            mar.append(e)
        e.set(qn("w:w"), "0" if side in ("top", "bottom") else str(twips))
        e.set(qn("w:type"), "dxa")
    _reorder(tblPr)


def _borders(table):
    tblPr = table._tbl.tblPr
    borders = _el("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        borders.append(_el("w:" + side, val="single", sz="4", space="0", color="000000"))
    tblPr.append(borders)
    _reorder(tblPr)


def _fixed_layout(table, widths):
    """按 tblGrid 定宽：去掉单元格 tcW，只留网格 + 固定布局。

    只改 tcW 不生效 —— Word 认的是 tblGrid，合并后更容易被重新分配。
    """
    k = PAPER_CM / sum(widths)
    w = [x * k for x in widths]

    table.autofit = False
    tblPr = table._tbl.tblPr
    tblW = tblPr.find(qn("w:tblW"))
    if tblW is None:
        tblW = _el("w:tblW")
        tblPr.append(tblW)
    tblW.set(qn("w:type"), "dxa")
    tblW.set(qn("w:w"), str(int(PAPER_CM * 567)))

    lay = tblPr.find(qn("w:tblLayout"))
    if lay is None:
        lay = _el("w:tblLayout")
        tblPr.append(lay)
    lay.set(qn("w:type"), "fixed")

    tbl = table._tbl
    for tc in tbl.iter(qn("w:tc")):
        tcPr = tc.find(qn("w:tcPr"))
        if tcPr is None:
            continue
        tcw = tcPr.find(qn("w:tcW"))
        if tcw is not None:
            tcPr.remove(tcw)

    grid = tbl.find(qn("w:tblGrid"))
    for gc, width in zip(grid.findall(qn("w:gridCol")), w):
        gc.set(qn("w:w"), str(int(width * 567)))
    _reorder(tblPr)


def _tight(cell, twips=0):
    """单元格左右留白设 0（tblCellMar 有时会被样式压掉，单元格级最保险）。"""
    tcPr = cell._tc.get_or_add_tcPr()
    old = tcPr.find(qn("w:tcMar"))
    if old is not None:
        tcPr.remove(old)
    mar = _el("w:tcMar")
    for side in ("top", "left", "bottom", "right"):
        mar.append(_el("w:" + side, w="0" if side in ("top", "bottom") else str(twips),
                       type="dxa"))
    v = tcPr.find(qn("w:vAlign"))
    if v is not None:
        v.addprevious(mar)
    else:
        tcPr.append(mar)


_PPR_ORDER = ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr",
              "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs",
              "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct",
              "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
              "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents",
              "suppressOverlap", "jc", "textDirection", "textAlignment",
              "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr"]


def _ppr(p):
    """重排 pPr 子元素到 schema 顺序，并补上缩进 0 + 禁止西文中间换行。"""
    pPr = p._p.get_or_add_pPr()
    for tag in ("ind", "wordWrap", "snapToGrid"):
        old = pPr.find(qn("w:" + tag))
        if old is not None:
            pPr.remove(old)
    pPr.append(_el("w:wordWrap", val="0"))
    pPr.append(_el("w:snapToGrid", val="0"))    # 不吸附文档网格，否则一个网格只放得下一个字符
    pPr.append(_el("w:ind", left="0", right="0", firstLine="0"))

    def rank(el):
        tag = el.tag.split("}")[-1]
        return _PPR_ORDER.index(tag) if tag in _PPR_ORDER else len(_PPR_ORDER)
    kids = sorted(list(pPr), key=rank)
    for k in list(pPr):
        pPr.remove(k)
    for k in kids:
        pPr.append(k)


def _text(cell, value, bold=False, size=SIZE, align=WD_ALIGN_PARAGRAPH.CENTER):
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    p = cell.paragraphs[0]
    p.alignment = align
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = 1.0
    _ppr(p)
    run = p.add_run(str(value))
    run.font.name = FONT
    run.font.size = Pt(size)
    run.font.bold = bold
    rPr = run._element.get_or_add_rPr()
    rf = rPr.find(qn("w:rFonts"))
    if rf is not None:
        rf.set(qn("w:eastAsia"), FONT)
        rf.set(qn("w:cs"), FONT)
        rf.set(qn("w:hint"), "default")
    # szCs 不跟着 sz 走，Word 会按继承的 12pt 算数字宽度，导致窄列里数字被拆行
    for tag in ("w:sz", "w:szCs"):
        old = rPr.find(qn(tag))
        if old is not None:
            rPr.remove(old)
        rPr.append(_el(tag, val=str(int(size * 2))))


def _fmt(value):
    """原值列只有 1cm，用不带千分位的写法。"""
    if not value:
        return ""
    return f"{value:.2f}".rstrip("0").rstrip(".")


def _month_index(month: str) -> int:
    """'2026-04' → 3（0 基，对应 4 月列）。"""
    try:
        return int(str(month).split("-")[1]) - 1
    except (IndexError, ValueError):
        return -1


def _project_rows(ds, code):
    """该项目下有用工时或折旧分摊的资产，按资产汇总 12 个月工时。"""
    rows = {}
    for a in ds.assets:
        hours = [0.0] * MONTH_COLS
        used = False
        idx = _month_index(a.month)
        h = (a.hours or {}).get(code, 0.0)
        if 0 <= idx < MONTH_COLS and h:
            hours[idx] += h
            used = True
        if (a.alloc or {}).get(code):
            used = True
        if not used:
            continue
        key = a.code or a.name
        item = rows.setdefault(key, {"name": a.name, "dept": a.dept,
                                     "hours": [0.0] * MONTH_COLS,
                                     "std": 0.0, "alloc": 0.0})
        for i, v in enumerate(hours):
            item["hours"][i] += v
        item["std"] += (a.std_hours or 0.0)
        item["alloc"] += (a.alloc or {}).get(code, 0.0)
    return rows


def append(doc, ds, cfg):
    """把表追加到文档末尾，返回新增的元素列表（供分节使用）。"""
    body = doc.element.body
    before = {id(e) for e in body.iterchildren()}

    unit = (cfg or {}).get("unit_name", "")
    cost = (cfg or {}).get("asset_cost") or {}

    for p in ds.projects:
        rows = _project_rows(ds, p.code)
        if not rows:
            continue

        title = doc.add_paragraph()
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = title.add_run("用于研发活动的固定（无形）资产使用清单/工时记录表")
        r.font.name = FONT
        r.font.size = Pt(16)
        r.font.bold = True
        rPr = r._element.get_or_add_rPr()
        rf = rPr.find(qn("w:rFonts"))
        if rf is not None:
            rf.set(qn("w:eastAsia"), "宋体")

        head = doc.add_paragraph()
        head.alignment = WD_ALIGN_PARAGRAPH.LEFT
        hr = head.add_run("单位名称（盖章）：%s        编制：            审核：" % unit)
        hr.font.name = FONT
        hr.font.size = Pt(10.5)
        hrPr = hr._element.get_or_add_rPr()
        hrf = hrPr.find(qn("w:rFonts"))
        if hrf is not None:
            hrf.set(qn("w:eastAsia"), FONT)

        items = sorted(rows.items())
        n = len(items)
        table = doc.add_table(rows=3 + n, cols=NCOL)
        _borders(table)
        _cell_margins(table)

        # 表头：前 14 列与末尾 3 列纵向合并两行
        for c in list(range(len(HEADERS))) + [len(HEADERS) + MONTH_COLS + i for i in range(3)]:
            table.cell(0, c).merge(table.cell(1, c))
        table.cell(0, len(HEADERS)).merge(
            table.cell(0, len(HEADERS) + MONTH_COLS - 1))

        for i, h in enumerate(HEADERS):
            _text(table.cell(0, i), h, bold=True)
            _shade(table.cell(0, i))
        _text(table.cell(0, len(HEADERS)), "使用工时", bold=True)
        _shade(table.cell(0, len(HEADERS)))
        for m in range(MONTH_COLS):
            cell = table.cell(1, len(HEADERS) + m)
            _text(cell, "%d月" % (m + 1), bold=True)
            _shade(cell)
        for i, h in enumerate(TAIL):
            c = len(HEADERS) + MONTH_COLS + i
            _text(table.cell(0, c), h, bold=True)
            _shade(table.cell(0, c))

        # 合计行
        total_row = 2
        table.cell(total_row, 0).merge(table.cell(total_row, len(HEADERS) - 1))
        _text(table.cell(total_row, 0), "合计", bold=True)
        month_total = [sum(it["hours"][m] for _, it in items) for m in range(MONTH_COLS)]
        for m, v in enumerate(month_total):
            _text(table.cell(total_row, len(HEADERS) + m), f"{v:.2f}" if v else "")
        cum_total = sum(month_total)
        _text(table.cell(total_row, len(HEADERS) + MONTH_COLS), f"{cum_total:.2f}" if cum_total else "")
        _text(table.cell(total_row, len(HEADERS) + MONTH_COLS + 1), "100.00%" if cum_total else "")
        _text(table.cell(total_row, len(HEADERS) + MONTH_COLS + 2), "")

        # 数据行
        first = 3
        for i, (code, it) in enumerate(items):
            r = first + i
            _text(table.cell(r, 0), i + 1)
            _text(table.cell(r, 5), code)
            _text(table.cell(r, 6), it["name"])
            _text(table.cell(r, 11), _fmt(cost.get(code)))
            for m in range(MONTH_COLS):
                v = it["hours"][m]
                _text(table.cell(r, len(HEADERS) + m), f"{v:.2f}" if v else "")
            cum = sum(it["hours"])
            _text(table.cell(r, len(HEADERS) + MONTH_COLS), f"{cum:.2f}" if cum else "")
            base = it["std"] or sum(
                (a.std_hours or 0.0) for a in ds.assets
                if (a.code or a.name) == code)
            _text(table.cell(r, len(HEADERS) + MONTH_COLS + 1),
                  f"{cum / base * 100:.2f}%" if base else "")
            _text(table.cell(r, len(HEADERS) + MONTH_COLS + 2), "")

        # 项目四列纵向合并（数据行）
        if n > 1:
            for c in (1, 2, 3, 4):
                table.cell(first, c).merge(table.cell(first + n - 1, c))
        _text(table.cell(first, 1), p.code)
        _text(table.cell(first, 2), p.name)
        _text(table.cell(first, 3), "")
        _text(table.cell(first, 4), items[0][1]["dept"] if items else "")

        for row in table.rows:
            for cell in row.cells:
                _tight(cell)
        _fixed_layout(table, WIDTHS)

        # 行高
        for r in range(2):
            table.rows[r].height = Cm(1.75)
        table.rows[total_row].height = Cm(0.62)
        for r in range(first, first + n):
            table.rows[r].height = Cm(0.66)

    return [e for e in body.iterchildren() if id(e) not in before]
