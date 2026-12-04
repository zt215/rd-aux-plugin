# -*- coding: utf-8 -*-
"""研发辅助账出资料 —— 平台插件蓝图。

三个接口：
    GET  /                    页面（完整界面）
    POST /api/parse           上传三张表 → 解析结果（项目/人员/资产/勾稽）
    POST /api/generate        上传三张表 + 页面补录 → 打包 zip 下载

平台铁律：不开端口、不起线程、不写插件目录、不 import app；
随包资源用 os.path.dirname(__file__) 定位。
"""
from __future__ import annotations

import io
import json
import os
import tempfile
import time
import zipfile
from datetime import datetime

from flask import (Blueprint, jsonify, make_response, render_template, request,
                   send_file)

from auth import current_user, login_required      # 平台根目录提供，必须绝对导入

# 包内一律相对导入：平台按 plugins/<key>.views 加载，多个插件都有 core/、store.py，
# 用 `import core` 会命中别的插件已缓存的模块（页面 500：core.config 没有 apply_overrides）。
from . import store
from .core import config as cfgmod
from .core import pipeline
from .core.readers import build_dataset

KEY = "rd_aux"
URL_PREFIX = "/p/rd_aux"
MAX_MB = 30

bp = Blueprint(KEY, __name__, url_prefix=URL_PREFIX, template_folder="templates")

_META = {}


def _meta():
    global _META
    if not _META:
        try:
            with open(os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                   "plugin.json"), "r", encoding="utf-8-sig") as f:
                _META = json.load(f) or {}
        except (OSError, ValueError):
            _META = {}
    return _META


def _uid() -> int:
    try:
        u = current_user() or {}
        return int(u.get("id") or 0)
    except Exception:  # noqa: BLE001
        return 0


def _release_db() -> None:
    """取完配置立刻归还连接，别让长请求占着连接池。"""
    try:
        import auth
        auth._core().release_db()
    except Exception:  # noqa: BLE001
        pass


# ---------------------------------------------------------------------------
# 页面
# ---------------------------------------------------------------------------
@bp.route("/")
@login_required
def index():
    uid = _uid()
    saved = store.load(uid) or {}
    cfg = cfgmod.apply_overrides(cfgmod.server_defaults(), saved)
    _release_db()
    return render_template("%s_index.html" % KEY, user=current_user(),
                           cfg=cfgmod.public(cfg),
                           meta=_meta(),
                           title=_meta().get("name") or KEY,
                           saved_at=(store.load_meta(uid) or {}).get("saved_at", ""),
                           demo=None)


# ---------------------------------------------------------------------------
# 配置（基础信息 + 勾选偏好，按账号存）
# ---------------------------------------------------------------------------
@bp.get("/api/config")
@login_required
def api_config():
    uid = _uid()
    saved = store.load(uid) or {}
    cfg = cfgmod.apply_overrides(cfgmod.server_defaults(), saved)
    _release_db()
    out = cfgmod.public(cfg)
    out["_saved"] = bool(saved)
    out["_saved_at"] = (store.load_meta(uid) or {}).get("saved_at", "")
    resp = make_response(jsonify(out))
    resp.headers["Cache-Control"] = "no-store"
    return resp


@bp.post("/api/config")
@login_required
def api_config_save():
    uid = _uid()
    if uid <= 0:
        return jsonify({"ok": False, "error": "未识别到登录用户"}), 401
    data = request.get_json(force=True, silent=True) or {}
    body = data.get("cfg") if isinstance(data.get("cfg"), dict) else data
    new = dict(store.load(uid) or {})
    cfgmod.apply_overrides(new, body)
    ok = store.save(uid, new)
    out = cfgmod.public(cfgmod.apply_overrides(cfgmod.server_defaults(), new))
    out["ok"] = ok
    if not ok:
        out["error"] = "保存失败：数据库暂时不可用"
    return jsonify(out)


@bp.post("/api/config/reset")
@login_required
def api_config_reset():
    uid = _uid()
    ok = store.clear(uid)
    out = cfgmod.public(cfgmod.server_defaults())
    out["ok"] = ok
    if not ok:
        out["error"] = "清除失败：数据库暂时不可用"
    return jsonify(out)


# ---------------------------------------------------------------------------
# 上传与解析
# ---------------------------------------------------------------------------
def _read_upload(key: str, required: bool = False):
    """把上传的 xlsx 读成 BytesIO；没传返回 None。"""
    f = request.files.get(key)
    if not f or not f.filename:
        if required:
            raise ValueError("没收到文件：%s" % key)
        return None
    raw = f.read()
    if not raw:
        raise ValueError("文件是空的：%s" % f.filename)
    if len(raw) > MAX_MB * 1024 * 1024:
        raise ValueError("文件超过 %d MB：%s" % (MAX_MB, f.filename))
    if not raw[:2] == b"PK":
        raise ValueError("不是 xlsx 文件（只支持 .xlsx / .xlsm）：%s" % f.filename)
    return io.BytesIO(raw)


def _parse_from_request():
    aux = _read_upload("aux", required=True)
    labor = _read_upload("labor")
    asset = _read_upload("asset")
    t0 = time.monotonic()
    ds = build_dataset(aux, labor, asset)
    return ds, round(time.monotonic() - t0, 2)


@bp.post("/api/parse")
@login_required
def api_parse():
    try:
        ds, cost = _parse_from_request()
    except ValueError as e:
        return jsonify({"error": str(e)}), 400
    except Exception as e:  # noqa: BLE001
        return jsonify({"error": "%s: %s" % (type(e).__name__, e)}), 400

    out = pipeline.summarize(ds)
    out["elapsed"] = cost
    out["stats"] = {
        "projects": len(ds.projects),
        "persons": len(ds.persons),
        "assets": len(ds.assets),
        "details": len(ds.details),
    }
    return jsonify(out)


# ---------------------------------------------------------------------------
# 生成
# ---------------------------------------------------------------------------
@bp.post("/api/generate")
@login_required
def api_generate():
    payload_raw = request.form.get("payload") or ""
    try:
        payload = json.loads(payload_raw) if payload_raw else {}
    except ValueError:
        return jsonify({"error": "页面参数不是合法 JSON"}), 400

    try:
        ds, _ = _parse_from_request()
    except ValueError as e:
        return jsonify({"error": str(e)}), 400
    except Exception as e:  # noqa: BLE001
        return jsonify({"error": "%s: %s" % (type(e).__name__, e)}), 400

    uid = _uid()
    saved = store.load(uid) or {}
    base = cfgmod.apply_overrides(cfgmod.server_defaults(), saved)
    base = cfgmod.apply_overrides(base, payload.get("base") or {})
    _release_db()                       # 配置取完，连接还回去再干活

    opts = {
        "summary": bool(payload.get("sel_summary", True)),
        "hitech_h": bool(payload.get("sel_hitech_h", True)),
        "hitech_v": bool(payload.get("sel_hitech_v", True)),
        "word": bool(payload.get("sel_word", True)),
        "word_selected": [x for x in (payload.get("word_selected") or [])
                          if x in cfgmod.WORD_ITEMS],
    }

    try:
        cfg = pipeline.apply_edits(ds, payload, base)
        files = pipeline.build_files(ds, cfg, opts)
    except ValueError as e:
        return jsonify({"error": str(e)}), 400
    except Exception as e:  # noqa: BLE001
        return jsonify({"error": "%s: %s" % (type(e).__name__, e)}), 400

    bio = io.BytesIO()
    with zipfile.ZipFile(bio, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in files:
            z.writestr(name, data)
    bio.seek(0)

    ts = datetime.now().strftime("%Y%m%d_%H%M")
    name = "%s_%s.zip" % (_meta().get("name") or KEY, ts)
    return send_file(
        bio, as_attachment=True, download_name=name,
        mimetype="application/zip",
    )
