# -*- coding: utf-8 -*-
"""把三张导入表跑成四份结果文件（全部在内存里，不落盘）。

桌面版和插件版共用 core 里的同一套 readers/calc/excel_export/word_export，
这里只是把「读文件、写文件」换成 BytesIO。
"""
from __future__ import annotations

import io
import os
from typing import Any, Dict, List, Tuple

from .excel_export import export_hi_tech, export_summary
from .readers import reconcile, validate
from .word_export import DEFAULT_SELECTED, export_word

TPL_SUMMARY = "dd2021版研发支出辅助账汇总表(2).xlsx"
TPL_HH = "高新口径结构表(横表).xlsx"
TPL_HV = "高新口径结构表(纵表).xlsx"
TPL_WORD = "资料统计格式表.docx"

FILE_NAMES = {
    "summary": "2021版研发支出辅助账汇总表.xlsx",
    "hitech_h": "高新口径结构表(横表).xlsx",
    "hitech_v": "高新口径结构表(纵表).xlsx",
    "word": "资料统计格式表.docx",
}

PERSON_EXTRA = ("福利费", "工会经费", "职工教育经费", "生育保险", "劳务费")


def tpl_dir() -> str:
    return os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                        "assets", "导出表样表")


def build_files(ds, cfg: Dict[str, Any], opts: Dict[str, Any],
                tpl_root: str = "") -> List[Tuple[str, bytes]]:
    """返回 [(文件名, 字节)]，只含勾选的项目。"""
    root = tpl_root or tpl_dir()
    out: List[Tuple[str, bytes]] = []

    if opts.get("summary", True):
        bio = io.BytesIO()
        export_summary(ds, cfg, os.path.join(root, TPL_SUMMARY), bio)
        out.append((FILE_NAMES["summary"], bio.getvalue()))

    if opts.get("hitech_h", True):
        bio = io.BytesIO()
        export_hi_tech(ds, cfg, os.path.join(root, TPL_HH), bio, "横")
        out.append((FILE_NAMES["hitech_h"], bio.getvalue()))

    if opts.get("hitech_v", True):
        bio = io.BytesIO()
        export_hi_tech(ds, cfg, os.path.join(root, TPL_HV), bio, "纵")
        out.append((FILE_NAMES["hitech_v"], bio.getvalue()))

    if opts.get("word", True):
        picked = [x for x in (opts.get("word_selected") or []) if x]
        if not picked:
            raise ValueError("Word 内一张附表都没勾选")
        bio = io.BytesIO()
        export_word(ds, cfg, os.path.join(root, TPL_WORD), bio, picked,
                    a3_labor=bool(cfg.get("a3_labor", True)))
        out.append((FILE_NAMES["word"], bio.getvalue()))

    if not out:
        raise ValueError("至少勾选一张输出表")
    return out


# ---------------------------------------------------------------------------
# 页面补录的数据回写到数据集
# ---------------------------------------------------------------------------
def _num(v, default=0.0) -> float:
    try:
        s = str(v).replace(",", "").strip()
        return float(s) if s else default
    except (TypeError, ValueError):
        return default


def apply_edits(ds, payload: Dict[str, Any], base_cfg: Dict[str, Any]) -> Dict[str, Any]:
    """把页面上改过的项目/人员/资产信息合并进 ds，并产出导出用的 cfg。"""
    cfg = dict(base_cfg or {})

    # 项目行
    proj_edit = {str(p.get("code")): p for p in (payload.get("projects") or [])
                 if isinstance(p, dict)}
    for p in ds.projects:
        e = proj_edit.get(p.code)
        if not e:
            continue
        for field in ("done", "spend_type", "start", "end", "stage"):
            if field in e:
                setattr(p, field if field != "end" else "end",
                        str(e.get(field) or "").strip()[:80])

    # 人员属性与附加费用
    ptype, team, extra = {}, {}, {}
    for row in payload.get("persons") or []:
        if not isinstance(row, dict):
            continue
        emp = str(row.get("empno") or "").strip()
        if not emp:
            continue
        if str(row.get("ptype") or "").strip():
            ptype[emp] = str(row["ptype"]).strip()[:20]
        if str(row.get("team") or "").strip():
            team[emp] = str(row["team"]).strip()[:10]
        got = {}
        for name in PERSON_EXTRA:
            v = _num(row.get(name), 0)
            if v:
                got[name] = v
        if got:
            extra[emp] = got
    cfg["person_type"] = ptype
    cfg["person_in_team"] = team
    cfg["person_extra"] = extra

    # 固定资产
    cost, years, residual = {}, {}, {}
    for row in payload.get("assets") or []:
        if not isinstance(row, dict):
            continue
        code = str(row.get("code") or "").strip()
        if not code:
            continue
        if _num(row.get("cost"), 0):
            cost[code] = _num(row.get("cost"))
        if str(row.get("years") or "").strip():
            years[code] = str(row["years"]).strip()[:20]
        if str(row.get("residual") or "").strip():
            residual[code] = str(row["residual"]).strip()[:20]
    cfg["asset_cost"] = cost
    cfg["asset_years"] = years
    cfg["asset_residual"] = residual

    cfg.setdefault("adj_other", True)
    cfg.setdefault("entrust_80", True)
    cfg.setdefault("a3_labor", True)
    return cfg


# ---------------------------------------------------------------------------
# 给页面用的数据集摘要
# ---------------------------------------------------------------------------
def summarize(ds) -> Dict[str, Any]:
    persons: Dict[str, Dict[str, Any]] = {}
    for pm in ds.persons:
        key = pm.empno or pm.name
        item = persons.setdefault(key, {"empno": key, "name": pm.name, "dept": pm.dept,
                                        "projects": set(), "wage": 0.0, "total": 0.0})
        item["dept"] = pm.dept or item["dept"]
        for code, alloc in pm.alloc.items():
            item["projects"].add(code)
            item["wage"] += alloc.get("工资", 0.0)
            item["total"] += sum(alloc.values())

    assets: Dict[str, Dict[str, Any]] = {}
    for a in ds.assets:
        key = a.code or a.name
        item = assets.setdefault(key, {"code": key, "name": a.name,
                                       "dep": 0.0, "projects": set()})
        item["dep"] += a.dep
        for code, v in a.alloc.items():
            if v:
                item["projects"].add(code)

    months = sorted({p.month for p in ds.persons} | {a.month for a in ds.assets})
    years = sorted({m.split("-")[0] for m in months if m[:2] == "20"})
    period = ""
    if months:
        first, last = months[0], months[-1]
        if first.split("-")[0] == last.split("-")[0]:
            period = "%s年%d-%d月" % (first.split("-")[0],
                                      int(first.split("-")[1]), int(last.split("-")[1]))
        else:
            period = "%s 至 %s" % (first, last)

    return {
        "projects": [{
            "code": p.code, "name": p.name, "done": p.done,
            "spend_type": p.spend_type, "start": p.start, "end": p.end,
            "stage": p.stage, "total": round(p.total, 2),
            "amounts": {k: round(v, 2) for k, v in p.amounts.items()},
        } for p in ds.projects],
        "persons": [{**v, "projects": sorted(v["projects"]),
                     "wage": round(v["wage"], 2), "total": round(v["total"], 2)}
                    for v in persons.values()],
        "assets": [{**v, "projects": sorted(v["projects"]), "dep": round(v["dep"], 2)}
                   for v in assets.values()],
        "period": {"year": years[-1] if years else "", "text": period},
        "months": months,
        "warnings": list(ds.warnings),
        "validate": validate(ds),
        "reconcile": [{"code": r[0], "project": r[1], "label": r[2],
                       "a": r[3], "b": r[4], "diff": r[5], "verdict": r[6]}
                      for r in reconcile(ds)],
    }
