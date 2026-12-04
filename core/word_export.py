# -*- coding: utf-8 -*-
"""Word《资料统计格式表》生成。

思路：整份样表当模板，按“页块”切分（每张附表一个块），
勾选的块保留、未勾选的块整块删除，再重排分页与横向/纵向节。
字体、行高、列宽、合并、边框全部沿用样表本身，不重绘。
"""
from __future__ import annotations

import copy

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from docx.table import Table
from docx.text.paragraph import Paragraph

from . import asset_sheet
from .readers import classify_material

BLOCK_DEF = [
    ("dep", "附表2 固定资产折旧费用分摊表", (0, 3), 0),
    ("intangible", "附表2 无形资产摊销费用分摊表", (4, 6), 1),
    ("labor", "附表3 研发人员人工成本分摊表", (7, 12), 2),
    ("material", "附表4 材料耗用记录表", (13, 22), 3),
    ("material_alloc", "附表5 材料成本分摊表", (23, 30), 4),
    ("other_alloc", "附表6 其他成本费用研发项目分摊表", (31, 40), 5),
    ("settle", "其他项目研发经费结算表", (42, 45), 6),
]
SECT_BREAK_IDX = 41
DEFAULT_SELECTED = ["dep", "labor", "material", "settle", "asset_list"]
LANDSCAPE_KEYS = ("dep", "intangible", "labor", "material", "material_alloc", "other_alloc")
ORDER = [b[0] for b in BLOCK_DEF]

# 附表3 列宽占比（列数固定 25）：总额按纸张可用宽度换算
LABOR_WIDTH_PCT = [2.4, 3.4, 5.4, 3.0, 1.6, 4.0, 4.4, 3.6, 1.8, 2.2] + \
                  [4.6] * 13 + [5.2, 3.0]
# 附表2 列宽（cm）：随项目数自动分配；2 个项目时用样表比例
DEP_LEAD_CM = [0.8, 1.5, 2.3, 0.9, 0.8, 0.8, 1.75]    # 序号…月折旧额
DEP_WIDE_MIN = 5                                        # 项目数达到此值整份附表改用 A3


def dep_widths(n, total_cm):
    """按项目数算附表2 每列宽度（cm），再整体缩放到纸张可用宽度。"""
    if n <= 2:
        return []
    raw = list(DEP_LEAD_CM) + [1.15] * n + [1.0] + [1.85] * n + [1.8]
    k = total_cm / sum(raw)
    return [w * k for w in raw]


class TemplateError(Exception):
    pass


def _tag(el):
    return el.tag.split("}")[-1]


def _check_template(doc):
    kids = list(doc.element.body.iterchildren())
    tbls = [i for i, k in enumerate(kids) if _tag(k) == "tbl"]
    if len(tbls) != 7:
        raise TemplateError(f"Word 样表应有 7 张表格，实际 {len(tbls)} 张，请使用原始样表")
    for blk in BLOCK_DEF:
        a, b = blk[2]
        if not (a <= tbls[blk[3]] <= b):
            raise TemplateError(
                f"「{blk[1]}」位置与样表不符，请使用原始《资料统计格式表.docx》")
    return kids


def _rewrite_paragraph(p, text):
    runs = p.runs
    if not runs:
        return p.add_run(text)
    runs[0].text = text
    for extra in runs[1:]:
        extra._element.getparent().remove(extra._element)
    return runs[0]


def _ref_run(cell):
    for p in cell.paragraphs:
        if p.runs:
            return p.runs[0]._element
    return None


def _table_ref_run(table):
    """取表体（跳过标题行）的文字 run 作为字体样板，避免数字变成标题黑体。"""
    rows = list(table.rows)
    for row in rows[1:] + rows[:1]:
        for cell in row.cells:
            r = _ref_run(cell)
            if r is not None and "".join(t.text or "" for t in r.iter(qn("w:t"))).strip():
                return r
    return None


def _set_cell(cell, value, ref=None):
    """写单元格，沿用表格已有字体；空值保持留白。"""
    if value is None or value == "":
        return
    p = cell.paragraphs[0]
    text = value if isinstance(value, str) else f"{value}"
    if p.runs:
        p.runs[0].text = text
        for extra in p.runs[1:]:
            extra._element.getparent().remove(extra._element)
    else:
        run = p.add_run(text)
        if ref is not None and ref.rPr is not None:
            run._element.insert(0, copy.deepcopy(ref.rPr))


def _clear_cell(cell):
    for p in cell.paragraphs:
        for r in p.runs:
            r.text = ""


def _set_money(cell, value, ref=None, size=None, font=None):
    if not value:
        return
    _set_cell(cell, f"{value:.2f}", ref)
    for p in cell.paragraphs:
        for r in p.runs:
            if size is not None:
                r.font.size = Pt(size)
            if font:
                r.font.name = font
                rPr = r._element.get_or_add_rPr()
                rf = rPr.find(qn("w:rFonts"))
                if rf is not None:
                    rf.set(qn("w:eastAsia"), font)
                    rf.set(qn("w:cs"), font)
                    rf.set(qn("w:hint"), "default")


def _resize_rows(table, first, count):
    """把数据行调成 count 行；末行为“合计”时不参与。"""
    rows = table.rows
    data = rows[first:]
    total_row = None
    if data and "合计" in data[-1].cells[0].text:
        total_row = data[-1]
        data = data[:-1]
    cur = len(data)
    if cur == count:
        return
    if count < cur:
        for r in data[count:]:
            r._tr.getparent().remove(r._tr)
        return
    proto = data[-1]._tr if data else rows[first]._tr
    anchor = total_row._tr if total_row is not None else None
    for _ in range(count - cur):
        new = copy.deepcopy(proto)
        if anchor is not None:
            anchor.addprevious(new)
        else:
            table._tbl.append(new)


def _rebuild_rows(table, first, count):
    """整段重建数据行：去掉纵向合并、清空样板文字，再按数量克隆。"""
    tbl = table._tbl
    trs = tbl.findall(qn("w:tr"))
    total_tr = None
    if trs:
        tail = "".join(t.text or "" for t in trs[-1].iter(qn("w:t")))
        if "合计" in tail:
            total_tr = trs[-1]
    data_trs = trs[first:-1] if total_tr is not None else trs[first:]
    proto = copy.deepcopy(data_trs[0]) if data_trs else None
    if proto is not None:
        for tc in proto.findall(qn("w:tc")):
            tcPr = tc.find(qn("w:tcPr"))
            if tcPr is None:
                continue
            for tag in ("w:vMerge", "w:gridSpan"):
                el = tcPr.find(qn(tag))
                if el is not None:
                    tcPr.remove(el)
        for t in proto.iter(qn("w:t")):
            t.text = ""
    for tr in data_trs:
        tbl.remove(tr)
    if proto is None:
        return
    for _ in range(count):
        new = copy.deepcopy(proto)
        if total_tr is not None:
            total_tr.addprevious(new)
        else:
            tbl.append(new)


def _page_break_para():
    p = OxmlElement("w:p")
    r = OxmlElement("w:r")
    br = OxmlElement("w:br")
    br.set(qn("w:type"), "page")
    r.append(br)
    p.append(r)
    return p


def _grid_span(tc):
    tcPr = tc.find(qn("w:tcPr"))
    if tcPr is None:
        return 1
    gs = tcPr.find(qn("w:gridSpan"))
    return int(gs.get(qn("w:val"))) if gs is not None else 1


def _set_span(tc, span):
    tcPr = tc.find(qn("w:tcPr"))
    if tcPr is None:
        tcPr = OxmlElement("w:tcPr")
        tc.insert(0, tcPr)
    gs = tcPr.find(qn("w:gridSpan"))
    if gs is None:
        gs = OxmlElement("w:gridSpan")
        tcPr.append(gs)
    gs.set(qn("w:val"), str(span))


def _insert_project_columns(table, before_col, extra):
    """在 before_col（1 基）前插入 extra 个项目列，跨列格自动加宽。"""
    tbl = table._tbl
    for tr in tbl.findall(qn("w:tr")):
        tcs = tr.findall(qn("w:tc"))
        col = 1
        for i, tc in enumerate(tcs):
            span = _grid_span(tc)
            if col <= before_col <= col + span - 1:
                if span == 1 and col == before_col:
                    proto = copy.deepcopy(tcs[i - 1])
                    for t in proto.iter(qn("w:t")):
                        t.text = ""
                    for _ in range(extra):
                        tc.addprevious(copy.deepcopy(proto))
                else:
                    _set_span(tc, span + extra)
                break
            col += span

    grid = tbl.find(qn("w:tblGrid"))
    cols = grid.findall(qn("w:gridCol"))
    src = cols[before_col - 2]
    for _ in range(extra):
        grid.insert(before_col - 1, copy.deepcopy(src))


def _label_project_columns(table, header_row, start_col, codes):
    """项目列标题：≤2 个沿用样表 A项目/B项目，超过则用真实项目编号。"""
    if len(codes) <= 2:
        return
    cells = table.rows[header_row].cells
    for k, code in enumerate(codes):
        cell = cells[start_col + k]
        _set_cell(cell, code)
        for p in cell.paragraphs:
            for r in p.runs:
                r.font.size = Pt(9)          # 项目编号用 9 磅，否则 RD01 会折行


def _set_table_width(table, total_cm, pct):
    """按比重排列宽：去掉单元格级 tcW，只保留 tblGrid + 固定布局，最稳。"""
    table.autofit = False
    tbl = table._tbl
    tblPr = tbl.tblPr
    tblW = tblPr.find(qn("w:tblW"))
    if tblW is None:
        tblW = OxmlElement("w:tblW")
        tblPr.append(tblW)
    tblW.set(qn("w:type"), "dxa")
    tblW.set(qn("w:w"), str(int(total_cm * 567)))
    mar = tblPr.find(qn("w:tblCellMar"))
    if mar is None:
        mar = OxmlElement("w:tblCellMar")
        tblPr.append(mar)
    for side in ("left", "right"):
        el = mar.find(qn("w:" + side))
        if el is None:
            el = OxmlElement("w:" + side)
            mar.append(el)
        el.set(qn("w:w"), "14")
        el.set(qn("w:type"), "dxa")
    for tc in tbl.iter(qn("w:tc")):
        tcPr = tc.find(qn("w:tcPr"))
        if tcPr is None:
            continue
        w = tcPr.find(qn("w:tcW"))
        if w is not None:
            tcPr.remove(w)
    grid = tbl.find(qn("w:tblGrid"))
    cols = grid.findall(qn("w:gridCol"))
    for i, p in enumerate(pct):
        if i < len(cols):
            cols[i].set(qn("w:w"), str(int(total_cm * p / 100.0 * 567)))


def _lock_grid(table, total_cm):
    """按样表自身的网格比例锁定列宽，避免 Word 自动收缩把数字挤成多行。"""
    grid = table._tbl.find(qn("w:tblGrid"))
    cols = [int(c.get(qn("w:w")) or 0) for c in grid.findall(qn("w:gridCol"))]
    s = sum(cols) or 1
    _set_table_width(table, total_cm, [c * 100.0 / s for c in cols])


def _sect_with(sect, size=None):
    s = copy.deepcopy(sect)
    if size:
        pgSz = s.find(qn("w:pgSz"))
        pgSz.set(qn("w:w"), str(size[0]))
        pgSz.set(qn("w:h"), str(size[1]))
        pgSz.set(qn("w:orient"), "landscape")
    return s


def _sect_para(sect):
    p = OxmlElement("w:p")
    pPr = OxmlElement("w:pPr")
    pPr.append(sect)
    p.append(pPr)
    return p


def prepare(ds, cfg):
    out = {}
    assets, dep_total = {}, 0.0
    for a in ds.assets:
        key = (a.code, a.name, a.dept)
        item = assets.setdefault(key, {"dep": 0.0, "alloc": {}})
        item["dep"] += a.dep
        for code, v in a.alloc.items():
            item["alloc"][code] = item["alloc"].get(code, 0.0) + v
        dep_total += a.dep
    out["assets"] = assets
    out["dep_total"] = dep_total
    out["dep_months"] = max(len({a.month for a in ds.assets}), 1)

    labor = {}
    for pm in ds.persons:
        for code, alloc in pm.alloc.items():
            key = (pm.empno, pm.name)
            item = labor.setdefault(key, {"dept": pm.dept, "alloc": {}})
            item["dept"] = pm.dept or item["dept"]
            dst = item["alloc"].setdefault(code, {k: 0.0 for k in alloc})
            for k, v in alloc.items():
                dst[k] = dst.get(k, 0.0) + v
    out["labor"] = labor

    mats = {}
    for d in ds.details:
        amt = d.amounts.get("直接投入费用", 0)
        if not amt:
            continue
        name = classify_material(d.summary)
        if not name:
            continue
        mats[(d.project, name)] = mats.get((d.project, name), 0.0) + amt
    out["materials"] = mats
    return out


# ---------------------------------------------------------------- 各表填充
def _fill_dep(table, ds, cfg, prep):
    cell = table.rows[1].cells[0]
    for p in cell.paragraphs:
        t = p.text.strip()
        if t.startswith("单位名称") and cfg.get("unit_name"):
            _rewrite_paragraph(p, f"单位名称：{cfg['unit_name']}")
        elif t.startswith("期间") and cfg.get("period_text"):
            _rewrite_paragraph(
                p, f"期间：{cfg['period_text']}                              单位：元，小时，%")

    rows = list(prep["assets"].items())
    _resize_rows(table, 5, max(len(rows), 1))
    ref = _table_ref_run(table)
    total_dep = prep["dep_total"] or 1.0
    months = prep["dep_months"]
    codes = [p.code for p in ds.projects]
    n = len(codes)
    if n > 2:
        _insert_project_columns(table, 13, n - 2)     # 分摊块（靠后先做）
        _insert_project_columns(table, 10, n - 2)     # 占比块
        _label_project_columns(table, 3, 7, codes)          # 占比块
        _label_project_columns(table, 3, 8 + n, codes)      # 分摊块起点随项目数右移
    ratio_start, alloc_start = 8, 9 + n
    for i, ((acode, aname, dept), item) in enumerate(rows):
        cells = table.rows[5 + i].cells
        _set_cell(cells[0], i + 1, ref)
        _set_cell(cells[1], aname, ref)
        _set_cell(cells[2], acode, ref)
        _set_money(cells[3], cfg.get("asset_cost", {}).get(acode), ref, size=9, font="宋体")
        _set_cell(cells[4], cfg.get("asset_years", {}).get(acode, ""), ref)
        _set_cell(cells[5], cfg.get("asset_residual", {}).get(acode, ""), ref)
        _set_money(cells[6], item["dep"] / months, ref, size=9, font="宋体")
        for k, code in enumerate(codes):
            share = item["alloc"].get(code, 0.0)
            _set_cell(cells[ratio_start - 1 + k],
                      f"{share / total_dep * 100:.2f}%" if total_dep else "", ref)
            _set_money(cells[alloc_start - 1 + k], share, ref, size=9, font="宋体")
    total = table.rows[4]
    ref = _table_ref_run(table)
    _set_money(total.cells[6], prep["dep_total"] / months, ref, size=9, font="宋体")
    for k, code in enumerate(codes):
        share = sum(it["alloc"].get(code, 0.0) for it in prep["assets"].values())
        _set_money(total.cells[alloc_start - 1 + k], share, ref, size=9, font="宋体")
    # 表体降号：资产编号 12 位、金额 10 位，12 磅必然折行；项目多时再降一档
    size = 9 if len(codes) <= 2 else (8 if len(codes) <= 7 else 7)
    for row in table.rows[4:]:
        for cell in row.cells:
            for p in cell.paragraphs:
                for r in p.runs:
                    r.font.size = Pt(size)
    table.autofit = False


def _fill_labor(table, ds, cfg, prep):
    labor = prep["labor"]
    person_extra = cfg.get("person_extra", {})
    rows = []
    for (empno, name), item in labor.items():
        for code, alloc in item["alloc"].items():
            total = sum(alloc.values())
            if total <= 0.005:
                continue
            rows.append((empno, name, item["dept"], code, alloc, total))
    rows.sort(key=lambda x: (x[3], x[0]))          # 按项目分组，便于纵向合并项目名
    _rebuild_rows(table, 2, max(len(rows), 1))
    ref = _table_ref_run(table)
    proj = {p.code: p for p in ds.projects}
    wage_total = {}
    for empno, name, dept, code, alloc, total in rows:
        wage_total[empno] = wage_total.get(empno, 0.0) + alloc.get("工资", 0.0)

    first_of_group = {i for i, r in enumerate(rows)
                      if i == 0 or rows[i - 1][3] != r[3]}
    for i, (empno, name, dept, code, alloc, total) in enumerate(rows):
        cells = table.rows[2 + i].cells
        p = proj.get(code)
        extra = person_extra.get(empno, {})
        ratio = (alloc.get("工资", 0.0) / wage_total[empno]) if wage_total[empno] else 0.0
        unemp = alloc.get("失业", 0.0)
        vals = {
            0: i + 1,
            1: cfg.get("unit_name", ""),
            2: p.name if p else "",
            3: code,
            4: f"{p.start}至{p.end}" if p and p.start and p.end else "",
            5: dept,
            6: empno,
            7: name,
            8: cfg.get("person_type", {}).get(empno, ""),
            9: cfg.get("person_in_team", {}).get(empno, ""),
            10: f"{alloc.get('工资', 0):.2f}",
            11: f"{extra.get('福利费', 0) * ratio:.2f}" if extra.get("福利费") else "",
            12: f"{extra.get('工会经费', 0) * ratio:.2f}" if extra.get("工会经费") else "",
            13: f"{extra.get('职工教育经费', 0) * ratio:.2f}" if extra.get("职工教育经费") else "",
            14: f"{alloc.get('医疗', 0):.2f}",
            15: f"{alloc.get('补充医疗', 0):.2f}",
            16: f"{extra.get('生育保险', 0) * ratio:.2f}" if extra.get("生育保险") else "",
            17: f"{alloc.get('工伤', 0):.2f}",
            18: f"{alloc.get('养老', 0):.2f}",
            19: f"{alloc.get('公积金', 0):.2f}",
            20: f"{extra.get('劳务费', 0) * ratio:.2f}" if extra.get("劳务费") else "",
            21: f"{alloc.get('年金', 0):.2f}",
            22: f"{unemp:.2f}",
            23: f"{total:.2f}",
            24: "失业险" if unemp else "",
        }
        for col, v in vals.items():
            if col in (1, 2, 3, 4) and i not in first_of_group:
                continue                            # 纵向合并格只在首行写
            _set_cell(cells[col], v, ref)

    # 基层企业名称/项目名称/项目编号/起止时间 按项目纵向合并，和样表一致
    groups = {}
    for i, r in enumerate(rows):
        groups.setdefault(r[3], []).append(i)
    for code, idxs in groups.items():
        if len(idxs) < 2:
            continue
        for col in (1, 2, 3, 4):
            for j, i in enumerate(idxs):
                tc = table.rows[2 + i].cells[col]._tc
                tcPr = tc.get_or_add_tcPr()
                vm = tcPr.find(qn("w:vMerge"))
                if vm is None:
                    vm = OxmlElement("w:vMerge")
                    tcPr.append(vm)
                if j == 0:
                    vm.set(qn("w:val"), "restart")
                elif vm.get(qn("w:val")) is not None:
                    del vm.attrib[qn("w:val")]

    last = table.rows[len(table.rows) - 1]
    ref = _table_ref_run(table)
    sums = {}
    for i in range(len(rows)):
        for col in range(10, 24):
            txt = table.rows[2 + i].cells[col].text.strip()
            if txt:
                try:
                    sums[col] = sums.get(col, 0.0) + float(txt)
                except ValueError:
                    pass
    for col, v in sums.items():
        _set_money(last.cells[col], v, ref)
    for row in table.rows[2:]:
        for cell in row.cells:
            for p in cell.paragraphs:
                for r in p.runs:
                    r.font.size = Pt(8.5)
                    r.font.name = "宋体"
                    rPr = r._element.get_or_add_rPr()
                    rf = rPr.find(qn("w:rFonts"))
                    if rf is not None:
                        rf.set(qn("w:eastAsia"), "宋体")
                        rf.set(qn("w:hint"), "default")



def _fill_material(table, ds, cfg, prep):
    mats = sorted(prep["materials"].items(), key=lambda kv: -kv[1])
    _resize_rows(table, 1, max(len(mats), 1))
    ref = _table_ref_run(table)
    total = 0.0
    for i, ((code, name), amt) in enumerate(mats):
        cells = table.rows[1 + i].cells
        _set_cell(cells[0], i + 1, ref)
        _set_cell(cells[1], name, ref)
        _set_money(cells[5], amt, ref)
        _set_cell(cells[6], code, ref)
        total += amt
    _set_money(table.rows[len(table.rows) - 1].cells[5], total, ref)


def _fill_material_alloc(table, ds, cfg, prep):
    codes = [p.code for p in ds.projects]
    agg = {}
    for (code, name), amt in prep["materials"].items():
        agg.setdefault(name, {}).setdefault(code, 0.0)
        agg[name][code] += amt
    items = sorted(agg.items(), key=lambda kv: -sum(kv[1].values()))
    n = len(codes)
    if n > 2:
        _insert_project_columns(table, 6, n - 2)      # 在“非研发项目”列前插
        _label_project_columns(table, 1, 3, codes)     # 表头第 2 行是 A项目/B项目
    _resize_rows(table, 2, max(len(items), 1))
    ref = _table_ref_run(table)
    for i, (name, per) in enumerate(items):
        cells = table.rows[2 + i].cells
        _set_cell(cells[0], i + 1, ref)
        _set_cell(cells[1], "燃料费" if name == "天然气" else name, ref)
        _set_money(cells[2], sum(per.values()), ref)
        for k, code in enumerate(codes):
            v = per.get(code, 0.0)
            if v:
                _set_money(cells[3 + k], v, ref)
            else:
                _clear_cell(cells[3 + k])
        _clear_cell(cells[3 + n])          # 非研发项目：辅助账无来源
    last = table.rows[len(table.rows) - 1]
    for col in range(2, 3 + n):
        total = 0.0
        for i in range(len(items)):
            txt = table.rows[2 + i].cells[col].text.strip()
            if txt:
                try:
                    total += float(txt)
                except ValueError:
                    pass
        _set_money(last.cells[col], total, ref)


def _fill_settle(table, p, cfg):
    rows = table.rows
    _set_cell(rows[0].cells[1], p.name)
    _set_cell(rows[1].cells[1], p.code)
    if p.stage:
        _set_cell(rows[2].cells[1], p.stage)
    else:
        for para in rows[2].cells[1].paragraphs:
            for r in para.runs:
                r.text = ""          # 样表占位“研究阶段/开发阶段”，无值时留白
    a = p.amounts
    staff = a.get("人员人工费用", 0)
    mat = a.get("直接投入费用", 0)
    other = a.get("其他相关费用", 0)
    dep = a.get("折旧费用", 0)
    ent = a.get("委托境内研发费用", 0)
    _set_money(rows[5].cells[1], staff)
    _set_money(rows[18].cells[1], mat)
    _set_money(rows[28].cells[1], other)
    _set_money(rows[34].cells[1], other)
    _set_money(rows[35].cells[1], dep)
    _set_money(rows[36].cells[1], dep)
    _set_money(rows[39].cells[1], ent)
    _set_money(rows[40].cells[1], ent)
    _set_money(rows[42].cells[1], staff + mat + other + dep + ent)


# ---------------------------------------------------------------- 段落填充
def _fill_block_paras(doc, elems, mapping):
    for el in elems:
        if _tag(el) != "p":
            continue
        p = Paragraph(el, doc)
        t = p.text.strip()
        for prefix, value in mapping.items():
            if t.startswith(prefix) and value:
                _rewrite_paragraph(p, f"{prefix}{value}")
                break


# ---------------------------------------------------------------- 主流程
def export_word(ds, cfg, template, out_path, selected, a3_labor=True):
    """template / out_path 支持路径或文件对象（插件里走内存 BytesIO）。"""
    doc = Document(template)
    kids = _check_template(doc)
    tables = doc.tables
    prep = prepare(ds, cfg)
    selected = set(selected)

    big = len(ds.projects) >= DEP_WIDE_MIN
    wide = a3_labor or big
    if "dep" in selected:
        _fill_dep(tables[0], ds, cfg, prep)
        widths = dep_widths(len(ds.projects), 36.92 if big else 22.8)
        if widths:
            total = sum(widths)
            _set_table_width(tables[0], total, [w * 100.0 / total for w in widths])
    if "labor" in selected:
        _fill_labor(tables[2], ds, cfg, prep)
        total_cm = 36.92 if wide else 22.82
        _set_table_width(tables[2], total_cm, LABOR_WIDTH_PCT)
    if "material" in selected:
        _fill_material(tables[3], ds, cfg, prep)
    if "material_alloc" in selected:
        _fill_material_alloc(tables[4], ds, cfg, prep)
    if "other_alloc" in selected:
        for row in tables[5].rows[2:]:
            for cell in row.cells[2:]:
                _clear_cell(cell)
    paper = 36.92 if big else 22.8
    for idx in (3, 4, 5):
        _lock_grid(tables[idx], paper)

    proj_names = "、".join(p.name for p in ds.projects)
    proj_codes = "、".join(p.code for p in ds.projects)
    period = cfg.get("period_text", "")
    common = {"单位名称：": cfg.get("unit_name", ""), "期间：": period}
    block_of = {b[0]: b[2] for b in BLOCK_DEF}

    if "labor" in selected:
        a, b = block_of["labor"]
        _fill_block_paras(doc, kids[a:b + 1], {"期间：": period})
    if "material" in selected:
        a, b = block_of["material"]
        _fill_block_paras(doc, kids[a:b + 1], {
            "单位名称：": cfg.get("unit_name", ""),
            "研发项目名称：": proj_names,
            "研发项目编号：": proj_codes,
            "期间：": period,
        })
    for key in ("material_alloc", "other_alloc"):
        if key in selected:
            a, b = block_of[key]
            _fill_block_paras(doc, kids[a:b + 1], common)

    if "settle" in selected:
        _fill_settle(tables[6], ds.projects[0], cfg)
        base = tables[6]._tbl
        anchor = base
        for p in ds.projects[1:]:
            brk = _page_break_para()
            new_tbl = copy.deepcopy(base)
            anchor.addnext(brk)
            brk.addnext(new_tbl)
            anchor = new_tbl
            _fill_settle(Table(new_tbl, doc), p, cfg)

    # ---- 删除未勾选的块
    body = doc.element.body
    cur = list(body.iterchildren())
    block_elems = {}
    for key, label, (a, b), _ in BLOCK_DEF:
        block_elems[key] = cur[a:b + 1]
    doomed = []
    for key in ORDER:
        if key not in selected:
            doomed.extend(block_elems[key])
    if "dep" not in selected and "intangible" in selected:
        doomed = [e for e in doomed if e is not cur[0]]
    for el in doomed:
        if el.getparent() is body:
            body.remove(el)

    # ---- 追加《固定资产使用清单/工时记录表》（样表里没有，现画）
    if "asset_list" in selected:
        block_elems["asset_list"] = asset_sheet.append(doc, ds, cfg)

    # ---- 去掉各块自带的分页符，统一在节内重新分页
    for key in ORDER:
        if key not in selected:
            continue
        els = block_elems[key]
        if els and _tag(els[0]) == "p":
            for br in list(els[0].iter(qn("w:br"))):
                if br.get(qn("w:type")) == "page":
                    br.getparent().remove(br)

    # ---- 重建节：附表3 可单独用 A3 横向，结算表纵向，其余 A4 横向
    land_sect = None
    for k in list(body.iterchildren()):
        if _tag(k) == "p":
            pPr = k.find(qn("w:pPr"))
            if pPr is not None and pPr.find(qn("w:sectPr")) is not None:
                land_sect = copy.deepcopy(pPr.find(qn("w:sectPr")))
                body.remove(k)
    body_sect = body.find(qn("w:sectPr"))
    if body_sect is not None:
        port_sect = copy.deepcopy(body_sect)
        body.remove(body_sect)
    else:
        port_sect = None

    def props_of(key):
        if key == "settle":
            return "P"
        if key == "asset_list":
            return "A3L"          # 29 列（含 12 个月）只有 A3 横向放得下
        if key == "labor":
            return "A3L" if wide else "A4L"
        if big:
            return "A3L"
        return "A4L"

    groups = []
    scan = list(ORDER) + (["asset_list"] if "asset_list" in selected else [])
    for key in scan:
        if key not in selected:
            continue
        pr = props_of(key)
        if groups and groups[-1][0] == pr:
            groups[-1][1].append(key)
        else:
            groups.append((pr, [key]))

    a3_size = (23811, 16838)          # A3 横向（twips）
    for pr, keys in groups[:-1]:
        sect = _sect_with(land_sect, a3_size if pr == "A3L" else None)
        block_elems[keys[-1]][-1].addnext(_sect_para(sect))
    # 节内：每张附表另起一页
    for pr, keys in groups:
        for key in keys[1:]:
            block_elems[key][0].addprevious(_page_break_para())

    last_props = groups[-1][0] if groups else "A4L"
    if last_props == "P" and port_sect is not None:
        body.append(port_sect)
    else:
        body.append(_sect_with(land_sect, a3_size if last_props == "A3L" else None))

    doc.save(out_path)
    return out_path
