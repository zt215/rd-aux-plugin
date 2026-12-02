# -*- coding: utf-8 -*-
"""openpyxl 辅助：删除行/列时同步迁移合并单元格、行高、列宽。

openpyxl 原生 delete_rows / delete_cols 只搬动单元格与样式，
不搬合并区域、行高、列宽，会导致删行后表格错位。这里做完整补偿。
"""
from openpyxl.worksheet.cell_range import CellRange
from openpyxl.utils import get_column_letter, column_index_from_string


def _snapshot_row_heights(ws):
    return {r: d.height for r, d in ws.row_dimensions.items() if d.height is not None}


def _restore_row_heights(ws, heights, idx, amount):
    for r in list(ws.row_dimensions.keys()):
        del ws.row_dimensions[r]
    for r, h in heights.items():
        if r < idx:
            ws.row_dimensions[r].height = h
        elif r >= idx + amount:
            ws.row_dimensions[r - amount].height = h


def _snapshot_col_widths(ws):
    out = {}
    for k, d in ws.column_dimensions.items():
        if d.width:
            try:
                out[column_index_from_string(k)] = d.width
            except ValueError:
                continue
    return out


def _restore_col_widths(ws, widths, idx, amount):
    for k in list(ws.column_dimensions.keys()):
        del ws.column_dimensions[k]
    for c, w in widths.items():
        if c < idx:
            ws.column_dimensions[get_column_letter(c)].width = w
        elif c >= idx + amount:
            ws.column_dimensions[get_column_letter(c - amount)].width = w


def delete_rows_safe(ws, idx, amount):
    if amount <= 0:
        return
    merges = [CellRange(str(r)) for r in ws.merged_cells.ranges]
    for r in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(r))
    heights = _snapshot_row_heights(ws)
    ws.delete_rows(idx, amount)
    _restore_row_heights(ws, heights, idx, amount)

    kept = []
    for m in merges:
        if m.max_row < idx:
            kept.append(m)
        elif m.min_row >= idx + amount:
            m.shift(row_shift=-amount)
            kept.append(m)
        else:
            new_min = m.min_row if m.min_row < idx else idx
            new_max = m.max_row - amount if m.max_row >= idx + amount else idx - 1
            if new_max > new_min:
                kept.append(CellRange(min_col=m.min_col, max_col=m.max_col,
                                      min_row=new_min, max_row=new_max))
    for m in kept:
        ws.merge_cells(str(m))


def delete_cols_safe(ws, idx, amount):
    if amount <= 0:
        return
    merges = [CellRange(str(r)) for r in ws.merged_cells.ranges]
    for r in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(r))
    widths = _snapshot_col_widths(ws)
    ws.delete_cols(idx, amount)
    _restore_col_widths(ws, widths, idx, amount)

    kept = []
    for m in merges:
        if m.max_col < idx:
            kept.append(m)
        elif m.min_col >= idx + amount:
            m.shift(col_shift=-amount)
            kept.append(m)
        else:
            new_min = m.min_col if m.min_col < idx else idx
            new_max = m.max_col - amount if m.max_col >= idx + amount else idx - 1
            if new_max > new_min:
                kept.append(CellRange(min_col=new_min, max_col=new_max,
                                      min_row=m.min_row, max_row=m.max_row))
    for m in kept:
        ws.merge_cells(str(m))


def insert_rows_safe(ws, idx, amount, style_row=None):
    """在 idx 前插入 amount 行，并迁移合并单元格、行高；可复制 style_row 的样式。"""
    if amount <= 0:
        return
    merges = [CellRange(str(r)) for r in ws.merged_cells.ranges]
    for r in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(r))
    heights = _snapshot_row_heights(ws)
    ws.insert_rows(idx, amount)
    _restore_row_heights(ws, heights, idx, -amount)

    kept = []
    for m in merges:
        if m.min_row >= idx:
            m.shift(row_shift=amount)
            kept.append(m)
        elif m.max_row >= idx:
            m.max_row += amount          # 跨越插入点的合并区域随之拉长
            kept.append(m)
        else:
            kept.append(m)
    for m in kept:
        ws.merge_cells(str(m))

    if style_row:
        import copy as _copy
        src_h = ws.row_dimensions[style_row].height
        for r in range(idx, idx + amount):
            ws.row_dimensions[r].height = src_h
            for c in range(1, ws.max_column + 1):
                src = ws.cell(style_row, c)
                dst = ws.cell(r, c)
                if src.has_style:
                    dst._style = _copy.copy(src._style)


def insert_cols_safe(ws, idx, amount, style_col=None, extend_merges_ending_at=None):
    """在 idx 前插入 amount 列，并迁移合并单元格、列宽。

    extend_merges_ending_at：插入点左侧最后一列（如横表的项目列 G=7），
    结束于该列的合并区域（C5:G5 这类表头）需要一并拉长。
    """
    if amount <= 0:
        return
    merges = [CellRange(str(r)) for r in ws.merged_cells.ranges]
    for r in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(r))
    widths = _snapshot_col_widths(ws)
    ws.insert_cols(idx, amount)
    _restore_col_widths(ws, widths, idx, -amount)

    kept = []
    for m in merges:
        if m.min_col >= idx:
            m.shift(col_shift=amount)
            kept.append(m)
        elif m.max_col >= idx:
            m.max_col += amount
            kept.append(m)
        elif extend_merges_ending_at and m.max_col == extend_merges_ending_at:
            m.max_col += amount
            kept.append(m)
        else:
            kept.append(m)
    for m in kept:
        ws.merge_cells(str(m))

    if style_col:
        import copy as _copy
        src_w = ws.column_dimensions[get_column_letter(style_col)].width
        for c in range(idx, idx + amount):
            ws.column_dimensions[get_column_letter(c)].width = src_w
            for r in range(1, ws.max_row + 1):
                src = ws.cell(r, style_col)
                dst = ws.cell(r, c)
                if src.has_style:
                    dst._style = _copy.copy(src._style)
