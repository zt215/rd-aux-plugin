# -*- coding: utf-8 -*-
"""本地预览（开发用，不进插件包）：起一个最小 Flask，把页面真实渲染出来。

    python dev_preview.py            # http://127.0.0.1:8765/p/rd_aux/
"""
from __future__ import annotations

import os
import sys
import types
from datetime import datetime

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))


class FakeDB:
    def __init__(self):
        self.rows = {}

    def cursor(self):
        return FakeCursor(self)

    def commit(self):
        pass

    def rollback(self):
        pass

    def close(self):
        pass


class FakeCursor:
    def __init__(self, db):
        self.db = db
        self._one = None

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        return False

    def execute(self, sql, args=None):
        s = " ".join(str(sql).split()).lower()
        self._one = None
        if s.startswith("create table"):
            return
        if s.startswith("select cfg_json"):
            row = self.db.rows.get(int(args[0]))
            self._one = {"cfg_json": row[0]} if row else None
            return
        if s.startswith("select updated_at"):
            row = self.db.rows.get(int(args[0]))
            self._one = {"updated_at": row[1]} if row else None
            return
        if s.startswith("insert into"):
            self.db.rows[int(args[0])] = (args[1], args[2] or datetime.now())
            return
        if s.startswith("delete from"):
            self.db.rows.pop(int(args[0]), None)
            return

    def fetchone(self):
        return self._one

    def fetchall(self):
        return []

    def close(self):
        pass


DB = FakeDB()
USER = {"id": 1001, "name": "张三（预览）"}

from functools import wraps  # noqa: E402
from flask import jsonify, session  # noqa: E402

mod = types.ModuleType("auth")
mod.get_db = lambda: DB
mod.current_user = lambda: USER


def login_required(f):
    @wraps(f)
    def wrapped(*a, **kw):
        if not session.get("uid"):
            session["uid"] = USER["id"]
        return f(*a, **kw)
    return wrapped


mod.login_required = login_required
mod._core = lambda: sys.modules["__main__"]
sys.modules["auth"] = mod


def release_db():
    pass


setattr(sys.modules["__main__"], "release_db", release_db)

from flask import Flask  # noqa: E402
from rd_aux import views  # noqa: E402

app = Flask(__name__, template_folder=os.path.join(HERE, "templates"))
app.secret_key = "preview"
app.register_blueprint(views.bp)

_MIN_BASE = """<!DOCTYPE html><html lang="zh-CN"><head><meta charset="utf-8">
<title>{% block title %}小工具{% endblock %}</title>
<style>
:root{--primary:#2f6fd0;--primary-soft:#eaf1fb;--border:#e3e6eb;--radius:8px;
--text:#1a1a1a;--text-2:#5a5a5a;--text-3:#8c8c8c;--success:#2e7d4f;--success-soft:#e6f4ec;
--warn:#a86a00;--warn-soft:#fdf3e2;--danger:#b3261e;--danger-soft:#fdeceb;
--shadow-lg:0 12px 32px rgba(15,23,42,.18);}
body{margin:0;background:#f3f4f6;font-family:"Microsoft YaHei","PingFang SC",system-ui,sans-serif;color:var(--text);}
.pl-wrap{max-width:1180px;margin:0 auto;padding:18px 20px 40px;background:#fff;min-height:100vh;box-sizing:border-box;}
.pl-head{display:flex;align-items:center;gap:10px;margin:0 0 8px;}
.pl-head h1{font-size:17px;margin:0;font-weight:600;}
.pl-who{margin-left:auto;background:var(--primary-soft);color:var(--primary);border-radius:999px;padding:2px 10px;font-size:12px;}
.pl-muted{color:var(--text-3);font-size:12.5px;}
.btn{border:1px solid var(--border);background:#fff;color:var(--text);border-radius:6px;padding:5px 12px;cursor:pointer;font-family:inherit;}
.btn:hover{background:#f6f8fb;}
.btn-primary{background:var(--primary);border-color:var(--primary);color:#fff;}
.btn-primary:hover{filter:brightness(1.06);}
.btn-ghost{background:#fff;}
</style></head><body>
<div class="pl-wrap">{% block body %}{% endblock %}</div>
{% block script %}{% endblock %}</body></html>"""

tmp = os.path.join(HERE, ".preview")
os.makedirs(tmp, exist_ok=True)
with open(os.path.join(tmp, "plugin_base.html"), "w", encoding="utf-8") as f:
    f.write(_MIN_BASE)

from jinja2 import ChoiceLoader, FileSystemLoader  # noqa: E402

app.jinja_loader = ChoiceLoader([FileSystemLoader(os.path.join(HERE, "templates")),
                                 FileSystemLoader(tmp)])
app.config["TEMPLATES_AUTO_RELOAD"] = True
app.jinja_env.auto_reload = True

@app.route("/demo/")
def demo():
    """带示例数据的页面（只看样式用）。"""
    from flask import render_template
    from core import pipeline
    from core.readers import build_dataset

    base = os.path.join(os.path.dirname(HERE), "样例")
    ds = build_dataset(os.path.join(base, "4-研发支出辅助账.xlsx"),
                       os.path.join(base, "5.研发费月分摊表-人工.xlsx"),
                       os.path.join(base, "6.研发费月分摊表-设备.xlsx"))
    data = pipeline.summarize(ds)
    data["stats"] = {"projects": len(ds.projects), "persons": len(ds.persons),
                     "assets": len(ds.assets), "details": len(ds.details)}
    cfg = views.cfgmod.public(views.cfgmod.server_defaults())
    return render_template("rd_aux_index.html", user=USER, cfg=cfg, meta=views._meta(),
                           title="研发辅助账出资料", saved_at="", demo=data)


if __name__ == "__main__":
    port = int(sys.argv[1]) if len(sys.argv) > 1 else 8765
    print("预览地址：http://127.0.0.1:%d/p/rd_aux/" % port)
    print("带示例数据：http://127.0.0.1:%d/demo/" % port)
    app.run(host="127.0.0.1", port=port, debug=False, use_reloader=False)
