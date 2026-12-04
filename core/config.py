# -*- coding: utf-8 -*-
"""插件默认配置 + 白名单收敛。

持久化的东西只有「基础信息 + 勾选偏好」，按登录账号存在平台数据库（store.py），
不写插件目录 —— 平台更新是整目录替换。
"""
from __future__ import annotations

from typing import Any, Dict

BOOL_KEYS = ("adj_other", "entrust_80", "a3_labor",
             "sel_summary", "sel_hitech_h", "sel_hitech_v", "sel_word")
STR_KEYS = ("tax_no", "tax_name", "unit_name", "period", "period_text")

WORD_ITEMS = ("dep", "intangible", "labor", "material",
              "material_alloc", "other_alloc", "settle", "asset_list")

DEFAULTS: Dict[str, Any] = {
    "tax_no": "",
    "tax_name": "",
    "unit_name": "",
    "period": "",
    "period_text": "",
    "adj_other": True,          # 其他相关费用 10% 限额调整
    "entrust_80": True,         # 委托研发按 80% 计入
    "a3_labor": True,           # 附表3 用 A3 横向
    "sel_summary": True,
    "sel_hitech_h": True,
    "sel_hitech_v": True,
    "sel_word": True,
    "word_selected": ["dep", "labor", "material", "settle", "asset_list"],
}


def server_defaults() -> Dict[str, Any]:
    cfg = dict(DEFAULTS)
    cfg["word_selected"] = list(DEFAULTS["word_selected"])
    return cfg


def apply_overrides(cfg: Dict[str, Any], data: Any, allow_secret: bool = True) -> Dict[str, Any]:
    """只认白名单键，前端塞别的进来一律忽略。"""
    if not isinstance(data, dict):
        return cfg
    for k in BOOL_KEYS:
        if k in data:
            cfg[k] = bool(data[k])
    for k in STR_KEYS:
        if k in data:
            cfg[k] = str(data[k] or "").strip()[:200]
    if isinstance(data.get("word_selected"), list):
        picked = [x for x in data["word_selected"] if x in WORD_ITEMS]
        cfg["word_selected"] = picked
    return cfg


def public(cfg: Dict[str, Any]) -> Dict[str, Any]:
    """给页面用：白名单 + 补默认值。"""
    out = {k: cfg.get(k, DEFAULTS.get(k)) for k in
           ("tax_no", "tax_name", "unit_name", "period", "period_text") +
           BOOL_KEYS}
    out["word_selected"] = [x for x in (cfg.get("word_selected") or [])
                            if x in WORD_ITEMS]
    return out
