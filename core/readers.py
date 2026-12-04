# -*- coding: utf-8 -*-
"""三张导入表的读取层。

不依赖固定行号：先用“表头文字 + 合并单元格填充后的表头路径”定位列，
再用“合计金额 / 合计”等文字定位汇总行，避免用户表格行数变化后取错数。
"""
from __future__ import annotations

import datetime
import re
from dataclasses import dataclass, field

import openpyxl


class ReadError(Exception):
    pass


# ---------------------------------------------------------------- 通用工具
def _grid(ws, max_row, max_col):
    """把合并单元格的值铺满整个区域，返回二维列表（1 基用 [r][c]）。"""
    vals = [[None] * (max_col + 1) for _ in range(max_row + 1)]
    for r in range(1, max_row + 1):
        for c in range(1, max_col + 1):
            vals[r][c] = ws.cell(r, c).value
    for rng in ws.merged_cells.ranges:
        v = ws.cell(rng.min_row, rng.min_col).value
        for r in range(rng.min_row, min(rng.max_row, max_row) + 1):
            for c in range(rng.min_col, min(rng.max_col, max_col) + 1):
                vals[r][c] = v
    return vals


def _txt(v):
    if v is None:
        return ""
    if isinstance(v, str):
        return v.strip()
    return str(v)


def _num(v):
    if v is None or v == "":
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace(",", "").strip()
    try:
        return float(s)
    except ValueError:
        return 0.0


def _blank_like_empty(v):
    """'=0' 这种公式残留在样表里，视为空。"""
    if v is None:
        return ""
    s = str(v).strip()
    if s.startswith("=") or s in ("0", "0.0", "0.00"):
        return ""
    return s


# ---------------------------------------------------------------- 数据模型
@dataclass
class Project:
    code: str
    name: str
    done: str = ""
    spend_type: str = ""
    start: str = ""
    end: str = ""
    stage: str = ""
    amounts: dict = field(default_factory=dict)   # 人员人工/直接投入/...

    @property
    def total(self):
        return sum(self.amounts.values())


@dataclass
class PersonMonth:
    month: str
    empno: str
    name: str
    dept: str
    std_hours: float
    rd_hours: dict = field(default_factory=dict)
    alloc: dict = field(default_factory=dict)     # {项目: {工资,养老,...}}


@dataclass
class AssetMonth:
    month: str
    code: str
    name: str
    dept: str
    dep: float
    ratio: dict = field(default_factory=dict)
    alloc: dict = field(default_factory=dict)
    hours: dict = field(default_factory=dict)     # 各项目研发工时
    std_hours: float = 0.0                        # 研发工时合计（当月）


@dataclass
class DetailRow:
    project: str
    date: object
    summary: str
    amounts: dict
    book: float = 0.0     # 会计凭证记载金额
    tax: float = 0.0      # 税法规定的归集金额


@dataclass
class Dataset:
    projects: list = field(default_factory=list)
    persons: list = field(default_factory=list)
    assets: list = field(default_factory=list)
    details: list = field(default_factory=list)
    src_names: dict = field(default_factory=dict)
    warnings: list = field(default_factory=list)

    # ---- 汇总口径
    def project_amount(self, code, key):
        for p in self.projects:
            if p.code == code:
                return p.amounts.get(key, 0.0)
        return 0.0

    def person_project_sum(self, code, key):
        return sum(p.alloc.get(code, {}).get(key, 0.0) for p in self.persons)

    def asset_project_sum(self, code):
        return sum(a.alloc.get(code, 0.0) for a in self.assets)

    def months(self):
        ms = sorted({p.month for p in self.persons} | {a.month for a in self.assets})
        return ms


CAT_KEYS = [
    ("人员人工费用", "人员人工费用"),
    ("直接投入费用", "直接投入费用"),
    ("折旧费用", "折旧费用"),
    ("无形资产摊销", "无形资产摊销"),
    ("新产品设计费等", "新产品设计费等"),
    ("其他相关费用", "其他相关费用"),
    ("委托境内", "委托境内研发费用"),
    ("委托境外", "委托境外研发费用"),
]


# ---------------------------------------------------------------- 辅助账
def _label_value(ws, r0, r1, label, max_c):
    """在 [r0, r1] 行里找“标签”，返回它右边第一个非空单元格。"""
    for r in range(r0, r1 + 1):
        for c in range(1, max_c + 1):
            if _txt(ws.cell(r, c).value).startswith(label):
                # 值就在标签右边一格；右侧为空就是真的没填，不能顺延取到下一个标签
                return _blank_like_empty(ws.cell(r, c + 1).value) if c + 1 <= max_c else ""
    return ""


def _project_markers(ws):
    """所有“项目编号”所在行号。

    兼容两种排版：
      · 一个文件多个 sheet，每个 sheet 一个项目（原始样表）；
      · 一个 sheet 里上下排多个项目（分摊表工具生成的）。
    """
    rows = []
    max_c = min(ws.max_column, 10)
    for r in range(1, ws.max_row + 1):
        for c in range(1, max_c + 1):
            if _txt(ws.cell(r, c).value).startswith("项目编号"):
                rows.append(r)
                break
    return rows


def read_aux(path):
    """读取《研发支出辅助账》。一个页签内可含多个项目块，按“项目编号”切分。"""
    wb = openpyxl.load_workbook(path, data_only=True)
    projects, details, warns = [], [], []

    for ws in wb.worksheets:
        max_c = ws.max_column
        marks = _project_markers(ws)
        if not marks:
            if ws.max_row > 3:
                warns.append(f"页签「{ws.title}」没找到“项目编号”，已跳过")
            continue

        for i, blk_start in enumerate(marks):
            blk_end = (marks[i + 1] - 1) if i + 1 < len(marks) else ws.max_row
            code = _label_value(ws, blk_start, blk_start + 2, "项目编号", max_c)
            if not code:
                warns.append(f"页签「{ws.title}」第 {blk_start} 行项目编号为空，已跳过")
                continue
            name = _label_value(ws, blk_start, blk_start + 2, "项目名称", max_c)
            p = Project(code=code, name=name,
                        done=_label_value(ws, blk_start, blk_start + 2, "完成情况", max_c),
                        spend_type=_label_value(ws, blk_start, blk_start + 2, "支出类型", max_c))

            # 表头：只看本块前 8 行，避免串到下一个项目
            colmap, base = {}, {}
            for r in range(blk_start, min(blk_start + 7, blk_end) + 1):
                for c in range(1, max_c + 1):
                    t = _txt(ws.cell(r, c).value)
                    for kw, key in CAT_KEYS:
                        if kw in t and key not in colmap:
                            colmap[key] = c
                    if "会计凭证" in t and "book" not in base:
                        base["book"] = c
                    if "税法规定" in t and "tax" not in base:
                        base["tax"] = c
            missing = [k for _, k in CAT_KEYS if k not in colmap]
            if missing:
                warns.append(f"{code} 缺少费用列：{'、'.join(missing)}")

            # 合计行：本块范围内最后一个“合计”
            total_row = None
            for r in range(blk_end, blk_start - 1, -1):
                if "合计" in _txt(ws.cell(r, 1).value) or "合计" in _txt(ws.cell(r, 2).value):
                    total_row = r
                    break
            if total_row is None:
                warns.append(f"{code} 未找到合计行，金额按 0 处理")
                total_row = blk_end

            for key, c in colmap.items():
                p.amounts[key] = round(_num(ws.cell(total_row, c).value), 2)
            for key in ("人员人工费用", "直接投入费用", "折旧费用", "无形资产摊销",
                        "新产品设计费等", "其他相关费用", "委托境内研发费用", "委托境外研发费用"):
                p.amounts.setdefault(key, 0.0)
            if not any(p.amounts.values()):
                warns.append(f"{code} 各项金额都是 0，确认源表是否漏数")
            projects.append(p)

            for r in range(blk_start, total_row):
                d = ws.cell(r, 1).value
                if not isinstance(d, datetime.datetime):
                    continue
                summary = _txt(ws.cell(r, 4).value)
                amt = {k: _num(ws.cell(r, c).value) for k, c in colmap.items()}
                if any(v for v in amt.values()):
                    details.append(DetailRow(
                        code, d, summary, amt,
                        book=_num(ws.cell(r, base["book"]).value) if "book" in base else 0.0,
                        tax=_num(ws.cell(r, base["tax"]).value) if "tax" in base else 0.0))

    wb.close()
    if not projects:
        raise ReadError("辅助账中没有读到任何项目（每个项目需有“项目编号：”行）")
    return projects, details, warns


# ---------------------------------------------------------------- 分摊表通用
def _paths(ws, header_rows, ncol):
    g = _grid(ws, header_rows, ncol)
    paths = {}
    for c in range(1, ncol + 1):
        parts = [_txt(g[r][c]) for r in range(1, header_rows + 1)]
        parts = [p for p in parts if p]
        paths[c] = "/".join(parts)
    return paths


def _pick(paths, *kws, exclude=()):
    """返回列号：路径中同时含所有关键字的列。"""
    hits = []
    for c, p in paths.items():
        if all(k in p for k in kws) and not any(e in p for e in exclude):
            hits.append(c)
    return hits


def _codes(paths, anchor_kw):
    """从形如 工资研发金额/RD01 的路径里取出项目编号。"""
    codes = []
    for c, p in paths.items():
        if anchor_kw in p:
            last = p.split("/")[-1]
            if re.fullmatch(r"[A-Za-z]{1,4}\d{1,4}", last) and last not in codes:
                codes.append((last, c))
    return codes


def _month_of(ws, title, paths):
    # 优先用明细首行的“研发月份 / 使用月份”，形如 2026-01 或 2026年1月
    for r in range(4, min(8, ws.max_row + 1)):
        s = _txt(ws.cell(r, 1).value)
        mm = re.search(r"(\d{4})\s*[-/年.]\s*(\d{1,2})", s)
        if mm:
            return f"{mm.group(1)}-{int(mm.group(2)):02d}"
    m = re.search(r"(\d{1,2})\s*月", title)
    if m:
        return f"--{int(m.group(1)):02d}"
    return title.strip()


# ---------------------------------------------------------------- 人工分摊表
def read_labor(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    persons, warns = [], []
    for ws in wb.worksheets:
        if ws.max_row < 5:
            continue
        ncol = ws.max_column
        paths = _paths(ws, 3, ncol)
        month = _month_of(ws, ws.title, paths)

        c_emp = next(iter(_pick(paths, "工号")), None)
        c_name = next(iter(_pick(paths, "姓名")), None)
        c_dept = next(iter(_pick(paths, "部门")), None)
        c_std = next(iter(_pick(paths, "标准工时总额")), None)
        if not (c_emp and c_name):
            warns.append(f"「{ws.title}」未识别到工号/姓名列，已跳过")
            continue

        codes = [c for c, _ in _codes(paths, "工资研发金额")]
        if not codes:
            warns.append(f"「{ws.title}」未识别到项目分摊列，已跳过")
            continue

        col = {"工资": {}, "养老": {}, "失业": {}, "工伤": {}, "医疗": {},
               "公积金": {}, "年金": {}, "补充医疗": {}}
        for code in codes:
            for key, kws in (("工资", ("工资研发金额",)), ("养老", ("养老",)),
                             ("失业", ("失业",)), ("工伤", ("工伤",)),
                             ("医疗", ("基本医疗",)), ("公积金", ("公积金研发金额",)),
                             ("年金", ("企业年金",)), ("补充医疗", ("补充医疗保险",))):
                hits = _pick(paths, *kws, code)
                hits = [c for c in hits if "研发金额" in paths[c] or "其他费用" in paths[c]]
                if hits:
                    col[key][code] = hits[0]
        c_rd = {}
        for code in codes:
            hits = [c for c in _pick(paths, "研发工时", code) if "占比" not in paths[c]
                    and "研发金额" not in paths[c]]
            if hits:
                c_rd[code] = hits[0]

        total_row = None
        for r in range(ws.max_row, 3, -1):
            if "合计" in _txt(ws.cell(r, 1).value):
                total_row = r
                break
        last = (total_row - 1) if total_row else ws.max_row

        for r in range(4, last + 1):
            empno = _txt(ws.cell(r, c_emp).value)
            name = _txt(ws.cell(r, c_name).value)
            if not empno and not name:
                continue
            pm = PersonMonth(month=month, empno=empno, name=name,
                             dept=_txt(ws.cell(r, c_dept).value) if c_dept else "",
                             std_hours=_num(ws.cell(r, c_std).value) if c_std else 0.0)
            for code in codes:
                alloc = {}
                for key in col:
                    c = col[key].get(code)
                    alloc[key] = round(_num(ws.cell(r, c).value), 6) if c else 0.0
                if sum(alloc.values()) > 0.0001:
                    pm.alloc[code] = alloc
                if code in c_rd:
                    pm.rd_hours[code] = round(_num(ws.cell(r, c_rd[code]).value), 4)
            if pm.alloc:
                persons.append(pm)
    wb.close()
    return persons, warns


# ---------------------------------------------------------------- 设备分摊表
def read_asset(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    assets, warns = [], []
    for ws in wb.worksheets:
        if ws.max_row < 5:
            continue
        paths = _paths(ws, 3, ws.max_column)
        month = _month_of(ws, ws.title, paths)
        c_code = next(iter(_pick(paths, "设备编号")), None)
        c_name = next(iter(_pick(paths, "设备名称")), None)
        c_dept = next(iter(_pick(paths, "部门")), None)
        c_dep = next(iter(_pick(paths, "月折旧")), None)
        codes = [c for c, _ in _codes(paths, "折旧分摊")]
        if not codes or not c_name:
            warns.append(f"「{ws.title}」未识别到设备或分摊列，已跳过")
            continue

        c_std = next(iter(_pick(paths, "研发工时合计")), None)
        hour_col = {code: col for code, col in _codes(paths, "研发工时")}
        ratio_col, alloc_col = {}, {}
        for code in codes:
            h = [c for c in _pick(paths, "研发占比", code) if "折旧分摊" not in paths[c]]
            if h:
                ratio_col[code] = h[0]
            h = _pick(paths, "折旧分摊", code)
            if h:
                alloc_col[code] = h[0]

        total_row = None
        for r in range(ws.max_row, 3, -1):
            if "合计" in _txt(ws.cell(r, 1).value):
                total_row = r
                break
        last = (total_row - 1) if total_row else ws.max_row
        for r in range(4, last + 1):
            nm = _txt(ws.cell(r, c_name).value)
            if not nm:
                continue
            a = AssetMonth(month=month,
                           code=_txt(ws.cell(r, c_code).value) if c_code else "",
                           name=nm,
                           dept=_txt(ws.cell(r, c_dept).value) if c_dept else "",
                           dep=_num(ws.cell(r, c_dep).value) if c_dep else 0.0)
            for code in codes:
                if code in ratio_col:
                    a.ratio[code] = round(_num(ws.cell(r, ratio_col[code]).value), 8)
                if code in alloc_col:
                    a.alloc[code] = round(_num(ws.cell(r, alloc_col[code]).value), 2)
                if code in hour_col:
                    a.hours[code] = round(_num(ws.cell(r, hour_col[code]).value), 2)
            if c_std:
                a.std_hours = round(_num(ws.cell(r, c_std).value), 2)
            if a.dep or a.alloc:
                assets.append(a)
    wb.close()
    return assets, warns


# ---------------------------------------------------------------- 材料归类
MATERIAL_RULES = [
    ("天然气", ("天然气",)),
    ("电费", ("电费", "用电")),
    ("水费", ("水费", "用水")),
    ("蒸汽", ("蒸汽",)),
    ("柴油", ("柴油",)),
    ("汽油", ("汽油",)),
    ("材料领用", ("领用",)),
]


def classify_material(summary):
    for name, kws in MATERIAL_RULES:
        if any(k in summary for k in kws):
            return name
    if "折旧" in summary:
        return ""
    return "其他直接投入"


def build_dataset(aux_path, labor_path=None, asset_path=None):
    projects, details, w1 = read_aux(aux_path)
    ds = Dataset(projects=projects, details=details)
    ds.src_names["aux"] = aux_path
    ds.warnings.extend(w1)
    if labor_path:
        ds.persons, w2 = read_labor(labor_path)
        ds.src_names["labor"] = labor_path
        ds.warnings.extend(w2)
    if asset_path:
        ds.assets, w3 = read_asset(asset_path)
        ds.src_names["asset"] = asset_path
        ds.warnings.extend(w3)
    return ds


# ---------------------------------------------------------------- 勾稽
def reconcile(ds):
    """返回 [(项目, 项目名, 对比项, 辅助账, 分摊表, 差异, 结论)]"""
    out = []
    for p in ds.projects:
        checks = []
        persons = ds.person_project_sum(p.code, "工资") + ds.person_project_sum(p.code, "养老") + \
            ds.person_project_sum(p.code, "失业") + ds.person_project_sum(p.code, "工伤") + \
            ds.person_project_sum(p.code, "医疗") + ds.person_project_sum(p.code, "公积金")
        if persons:
            checks.append(("人员人工费用", p.amounts.get("人员人工费用", 0), persons))
        other = ds.person_project_sum(p.code, "年金") + ds.person_project_sum(p.code, "补充医疗")
        if other:
            checks.append(("其他相关费用", p.amounts.get("其他相关费用", 0), other))
        dep = ds.asset_project_sum(p.code)
        if dep:
            checks.append(("折旧费用", p.amounts.get("折旧费用", 0), dep))
        for label, a, b in checks:
            diff = round(a - b, 2)
            out.append((p.code, p.name, label, round(a, 2), round(b, 2), diff,
                        "一致" if abs(diff) <= 0.05 else "需核对"))
    return out


def validate(ds):
    """辅助账自身是否平：逐行“归集金额 = 各类费用之和”。返回提示文本列表。"""
    warns = []
    for d in ds.details:
        s = round(sum(d.amounts.values()), 2)
        diff = round(s - d.tax, 2)
        if abs(diff) > 0.05:
            day = d.date.strftime("%Y-%m-%d") if hasattr(d.date, "strftime") else str(d.date)
            warns.append(
                f"{d.project} {day}「{d.summary[:26]}」归集金额 {d.tax:,.2f} 与分类合计 "
                f"{s:,.2f} 差 {diff:,.2f}")
    return warns

