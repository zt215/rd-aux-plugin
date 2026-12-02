# -*- coding: utf-8 -*-
"""金额计算：汇总表（加计扣除口径）与高新口径结构表。"""
from __future__ import annotations


def _r(x):
    return round(float(x or 0), 2)


def summary_values(p, adj_other=True, entrust_80=True):
    """返回汇总表一行的 13 个金额（E..Q）。"""
    f = _r(p.amounts.get("人员人工费用"))
    g = _r(p.amounts.get("直接投入费用"))
    h = _r(p.amounts.get("折旧费用"))
    i = _r(p.amounts.get("无形资产摊销"))
    j = _r(p.amounts.get("新产品设计费等"))
    k = _r(f + g + h + i + j)                     # 前五项小计
    l = _r(p.amounts.get("其他相关费用"))
    if adj_other:
        limit = k * 0.1 / 0.9                     # 其他相关费用限额（10%）
        m = _r(min(l, limit))
    else:
        m = l
    n = _r(p.amounts.get("委托境内研发费用"))
    o = _r(n * 0.8) if entrust_80 else n
    pp = _r(p.amounts.get("委托境外研发费用"))
    if entrust_80:
        cap = (k + m) * 2 / 3
        q = _r(min(pp * 0.8, cap))
    else:
        q = pp
    e = _r(k + m + o + q)
    return {"E": e, "F": f, "G": g, "H": h, "I": i, "J": j, "K": k,
            "L": l, "M": m, "N": n, "O": o, "P": pp, "Q": q}


def hi_tech_values(p, entrust_80=True, other_limit_20=False):
    """返回高新口径 8 项 + 内部小计 + 委托 + 总计。"""
    a1 = _r(p.amounts.get("人员人工费用"))
    a2 = _r(p.amounts.get("直接投入费用"))
    a3 = _r(p.amounts.get("折旧费用"))            # 长期待摊无数据源
    a4 = _r(p.amounts.get("无形资产摊销"))
    a5 = _r(p.amounts.get("新产品设计费等"))
    a6 = 0.0                                      # 装备调试与试验费用：无来源
    a7 = _r(p.amounts.get("其他相关费用"))
    if other_limit_20:
        head5 = _r(a1 + a2 + a3 + a4 + a5)
        a7 = _r(min(a7, head5 * 0.2 / 0.8))
    inner = _r(a1 + a2 + a3 + a4 + a5 + a6 + a7)
    ent = _r(p.amounts.get("委托境内研发费用") + p.amounts.get("委托境外研发费用"))
    ent_in = _r(ent * 0.8) if entrust_80 else ent
    abroad = _r(p.amounts.get("委托境外研发费用"))
    abroad_in = _r(abroad * 0.8) if entrust_80 else abroad
    total = _r(inner + ent_in)
    return [a1, a2, a3, a4, a5, a6, a7, inner, ent_in, abroad_in, total]
