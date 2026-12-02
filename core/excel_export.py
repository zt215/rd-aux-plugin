# -*- coding: utf-8 -*-
"""Excel 三张表：以样表为模板填充，按项目数动态删行/删列，保持原有格式。"""
from __future__ import annotations

import openpyxl

from .calc import hi_tech_values, summary_values
from .xlsx_util import (delete_cols_safe, delete_rows_safe, insert_cols_safe,
                        insert_rows_safe)

MONEY_FMT = "#0.00"


def _set(ws, row, col, value, money=False):
    c = ws.cell(row, col)
    if value is None or value == "":
        c.value = None
        return
    c.value = value
    if money:
        c.number_format = MONEY_FMT


def export_summary(ds, cfg, template, out_path, n_rows=7):
    """2021版研发支出辅助账汇总表。

    template / out_path 都支持文件路径或文件对象（插件里走内存 BytesIO）。
    """
    wb = openpyxl.load_workbook(template)
    ws = wb.worksheets[0]
    ws["D3"] = cfg.get("tax_no", "")
    ws["J3"] = cfg.get("tax_name", "")
    ws["O3"] = cfg.get("period", "")

    projects = ds.projects
    n = len(projects)
    if n > n_rows:
        insert_rows_safe(ws, 8 + n_rows, n - n_rows, style_row=8 + n_rows - 1)
    elif n < n_rows:
        delete_rows_safe(ws, 8 + n, n_rows - n)

    rows = []
    for i, p in enumerate(projects):
        r = 8 + i
        v = summary_values(p, cfg.get("adj_other", True), cfg.get("entrust_80", True))
        _set(ws, r, 1, p.code)
        _set(ws, r, 2, p.name)
        _set(ws, r, 3, p.done or None)
        _set(ws, r, 4, p.spend_type or None)
        for col, key in enumerate("EFGHIJKLMNOPQ", start=5):
            _set(ws, r, col, v[key], money=True)
        rows.append((p, v))

    base = 8 + n                       # 资本化金额小计所在行
    capital = [v for p, v in rows if p.spend_type == "资本化"]
    expense = [v for p, v in rows if p.spend_type != "资本化"]
    for offset, group in ((0, capital), (1, expense)):
        r = base + offset
        for col in range(5, 18):
            key = "EFGHIJKLMNOPQ"[col - 5]
            _set(ws, r, col, round(sum(g[key] for g in group), 2), money=True)
    r = base + 3                       # 金额合计
    for col in range(5, 18):
        key = "EFGHIJKLMNOPQ"[col - 5]
        _set(ws, r, col, round(sum(v[key] for _, v in rows), 2), money=True)

    wb.save(out_path)
    return out_path


def export_hi_tech(ds, cfg, template, out_path, layout="横", n_cols=5, n_rows=5):
    """高新口径结构表。layout='横' 项目为列，'纵' 项目为行。"""
    wb = openpyxl.load_workbook(template)
    ws = wb.worksheets[0]
    # 横表：B3 税号、H3 名称；纵表：B3 税号、J3 名称（表头合并位置不同）
    ws["B3"] = cfg.get("tax_no", "")
    ws["J3" if layout == "纵" else "H3"] = cfg.get("tax_name", "")
    ws["B4"] = cfg.get("period", "")

    projects = ds.projects
    n = len(projects)
    vals = [hi_tech_values(p, cfg.get("entrust_80", True), cfg.get("other_limit_20", False))
            for p in projects]
    # vals 顺序：一..七、内部、委托外部、其中境外、总计
    # 横表行序：8 内部、9-15 一..七、16 委托、17 境外、18 总计
    row_map = [7, 0, 1, 2, 3, 4, 5, 6, 8, 9, 10]
    row_of = list(range(8, 19))

    if layout == "横":
        if n > n_cols:
            insert_cols_safe(ws, 3 + n_cols, n - n_cols, style_col=3 + n_cols - 1,
                             extend_merges_ending_at=3 + n_cols - 1)
        for i, p in enumerate(projects):
            col = 3 + i
            _set(ws, 6, col, p.code)
            _set(ws, 7, col, p.name)
            for k, r in enumerate(row_of):
                _set(ws, r, col, round(vals[i][row_map[k]], 2), money=True)
        if n < n_cols:
            delete_cols_safe(ws, 3 + n, n_cols - n)
        total_col = 3 + n
        for k, r in enumerate(row_of):
            _set(ws, r, total_col, round(sum(v[row_map[k]] for v in vals), 2), money=True)
    else:
        if n > n_rows:
            insert_rows_safe(ws, 8 + n_rows, n - n_rows, style_row=8 + n_rows - 1)
        for i, p in enumerate(projects):
            r = 8 + i
            _set(ws, r, 1, p.code)
            _set(ws, r, 2, p.name)
            # C..I 七项，J 委托外部，K 其中境外，L 总计
            for col, k in [(3, 0), (4, 1), (5, 2), (6, 3), (7, 4), (8, 5), (9, 6),
                           (10, 8), (11, 9), (12, 10)]:
                _set(ws, r, col, round(vals[i][k], 2), money=True)
        if n < n_rows:
            delete_rows_safe(ws, 8 + n, n_rows - n)
        sub = 8 + n
        _set(ws, sub, 1, " 小计 ")
        for col, k in [(3, 0), (4, 1), (5, 2), (6, 3), (7, 4), (8, 5), (9, 6),
                       (10, 8), (11, 9), (12, 10)]:
            _set(ws, sub, col, round(sum(v[k] for v in vals), 2), money=True)

    wb.save(out_path)
    return out_path
