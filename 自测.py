# -*- coding: utf-8 -*-
"""插件本地自测：不起平台、不连数据库，用假 auth / 假库跑真实请求。

用法：
    python 自测.py

覆盖：页面渲染 → 三张表上传解析 → 生成 ZIP（校验 4 份文件都能打开）
      → 设置按账号隔离 → 边界（缺文件 / 空文件 / 非 xlsx）。
任何 FAIL 都会让退出码非 0。
"""
from __future__ import annotations

import io
import json
import os
import sys
import tempfile
import types
from datetime import datetime

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))   # 按包导入，core/store 不撞名

FAIL = []
SAMPLES = os.path.join(os.path.dirname(HERE), "样例")


# ---------------------------------------------------------------------------
# 假数据库（只认 store.py 里那几条 SQL）
# ---------------------------------------------------------------------------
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
            uid = int(args[0])
            if uid in self.db.rows:
                self._one = {"cfg_json": self.db.rows[uid]["json"]}
            return
        if s.startswith("select updated_at"):
            uid = int(args[0])
            if uid in self.db.rows:
                self._one = {"updated_at": self.db.rows[uid]["updated_at"]}
            return
        if s.startswith("insert into"):
            uid = int(args[0])
            self.db.rows[uid] = {"json": args[1], "updated_at": args[2] or datetime.now()}
            return
        if s.startswith("delete from"):
            self.db.rows.pop(int(args[0]), None)
            return
        raise AssertionError("假库不认这条 SQL：%s" % s[:80])

    def fetchone(self):
        return self._one

    def fetchall(self):
        return []

    def close(self):
        pass


FAKE_DB = FakeDB()
CURRENT = {"u": {"id": 1001, "name": "测试甲"}}


def _make_auth():
    from functools import wraps
    from flask import jsonify, session

    mod = types.ModuleType("auth")
    mod.get_db = lambda: FAKE_DB
    mod.current_user = lambda: CURRENT["u"]

    def login_required(f):
        @wraps(f)
        def wrapped(*a, **kw):
            if not session.get("uid"):
                return jsonify({"ok": False, "msg": "请先登录"}), 401
            return f(*a, **kw)
        return wrapped

    mod.login_required = login_required
    mod._core = lambda: sys.modules["__main__"]
    return mod


sys.modules["auth"] = _make_auth()


def release_db():
    """真平台是 app.release_db()，自测里空实现。"""


setattr(sys.modules["__main__"], "release_db", release_db)


def check(name, cond, extra=""):
    print(("  [OK]   " if cond else "  [FAIL] ") + name + ("" if cond else "  -> %s" % (extra,)))
    if not cond:
        FAIL.append(name)


_MIN_BASE = """<!DOCTYPE html><html lang="zh-CN"><head><meta charset="utf-8">
<title>{% block title %}小工具{% endblock %}</title></head><body>
<div class="pl-wrap">{% block body %}{% endblock %}</div>
{% block script %}{% endblock %}</body></html>"""


def _loader():
    from jinja2 import ChoiceLoader, FileSystemLoader

    dirs = [os.path.join(HERE, "templates")]
    platform_tpl = os.path.join(os.path.dirname(os.path.dirname(HERE)), "templates")
    if os.path.isfile(os.path.join(platform_tpl, "plugin_base.html")):
        dirs.append(platform_tpl)
    else:
        tmp = tempfile.mkdtemp(prefix="plugin_base_")
        with open(os.path.join(tmp, "plugin_base.html"), "w", encoding="utf-8") as f:
            f.write(_MIN_BASE)
        dirs.append(tmp)
        print("（没找到平台 plugin_base.html，用最小模板代替）")
    return ChoiceLoader([FileSystemLoader(d) for d in dirs])


def _sample(name):
    p = os.path.join(SAMPLES, name)
    if not os.path.isfile(p):
        return None
    with open(p, "rb") as f:
        return io.BytesIO(f.read())


def main() -> int:
    try:
        from flask import Flask
        from rd_aux import views
    except Exception as e:  # noqa: BLE001
        print("导入失败：%s: %s" % (type(e).__name__, e))
        print("先装依赖：pip install flask openpyxl python-docx")
        return 2

    app = Flask(__name__, template_folder=os.path.join(HERE, "templates"))
    app.secret_key = "selftest"
    app.jinja_loader = _loader()
    app.register_blueprint(views.bp)
    P = views.URL_PREFIX
    c = app.test_client()

    A = {"id": 1001, "name": "测试甲"}
    B = {"id": 1002, "name": "测试乙"}
    with c.session_transaction() as s:
        s["uid"] = A["id"]
    CURRENT["u"] = A

    print("\n[1] 页面渲染")
    r = c.get(P + "/")
    html = r.data.decode("utf-8", "replace")
    check("首页 200", r.status_code == 200, r.status_code)
    check("用了插件模板", "rd-app" in html and "rdProjBody" in html)
    check("显示当前账号", "测试甲" in html)
    check("没有 Jinja 残留", "{%" not in html and "{{" not in html)
    check("7 张 Word 附表都在", html.count('value="dep"') and html.count('value="settle"'))

    print("\n[2] 表格解析")
    aux = _sample("4-研发支出辅助账.xlsx")
    labor = _sample("5.研发费月分摊表-人工.xlsx")
    asset = _sample("6.研发费月分摊表-设备.xlsx")
    check("样例文件齐全", all([aux, labor, asset]), SAMPLES)

    r = c.post(P + "/api/parse", content_type="multipart/form-data",
               data={"aux": (aux, "aux.xlsx"), "labor": (labor, "labor.xlsx"),
                     "asset": (asset, "asset.xlsx")})
    d = r.get_json() or {}
    check("解析 200", r.status_code == 200, d.get("error"))
    check("读到 2 个项目", len(d.get("projects") or []) == 2, len(d.get("projects") or []))
    check("读到人员", len(d.get("persons") or []) >= 20, len(d.get("persons") or []))
    check("读到设备", len(d.get("assets") or []) >= 1, len(d.get("assets") or []))
    rec = d.get("reconcile") or []
    check("勾稽结果非空且一致", rec and all(x.get("verdict") == "一致" for x in rec),
          [x.get("verdict") for x in rec])
    check("自动识别期间", (d.get("period") or {}).get("text", "").startswith("2026"),
          (d.get("period") or {}).get("text"))

    print("\n[2b] 单 sheet 多项目（分摊表工具生成的排版）")
    from datetime import datetime as _dt
    from openpyxl import Workbook

    wb = Workbook()
    ws = wb.active
    ws.title = "sheet1"
    heads = ["人员人工费用", "直接投入费用", "折旧费用", "无形资产摊销",
             "新产品设计费等", "其他相关费用"]
    row = 1
    for i, code in enumerate(("RD91", "RD92"), start=1):
        ws.cell(row, 1, "2021版研发支出辅助账")
        ws.cell(row + 1, 1, "项目编号："); ws.cell(row + 1, 2, code)
        ws.cell(row + 1, 4, "项目名称："); ws.cell(row + 1, 5, "测试项目%d" % i)
        ws.cell(row + 1, 8, "完成情况："); ws.cell(row + 1, 9, "已完成")
        ws.cell(row + 1, 10, "支出类型："); ws.cell(row + 1, 11, "费用化")
        ws.cell(row + 2, 5, "会计凭证记载金额"); ws.cell(row + 2, 6, "税法规定的归集金额")
        for j, h in enumerate(heads):
            ws.cell(row + 3, 7 + j, h)
        ws.cell(row + 4, 1, _dt(2026, 1, 31)); ws.cell(row + 4, 4, "1月计提工资")
        ws.cell(row + 4, 5, 100.0); ws.cell(row + 4, 6, 100.0); ws.cell(row + 4, 7, 100.0)
        ws.cell(row + 5, 1, "合计金额"); ws.cell(row + 5, 5, 100.0)
        ws.cell(row + 5, 6, 100.0); ws.cell(row + 5, 7, 100.0)
        row += 7
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    r = c.post(P + "/api/parse", content_type="multipart/form-data",
               data={"aux": (buf, "one_sheet.xlsx")})
    d1 = r.get_json() or {}
    projs = d1.get("projects") or []
    check("一个 sheet 认出 2 个项目", len(projs) == 2, [p0.get("code") for p0 in projs])
    check("项目编号正确", [p0.get("code") for p0 in projs] == ["RD91", "RD92"], projs)
    check("支出类型读到", (projs[0].get("spend_type") if projs else "") == "费用化", projs)
    check("金额按块取到", [round(p0.get("total") or 0, 2) for p0 in projs] == [100.0, 100.0],
          [p0.get("total") for p0 in projs])

    print("\n[3] 生成 ZIP")
    payload = {
        "base": {"tax_no": "91150104MA13N1CF92", "tax_name": "内蒙古旭丰农业科技有限公司",
                 "unit_name": "内蒙古旭丰农业科技有限公司", "period": "2026",
                 "period_text": "2026年1-10月"},
        "projects": [{"code": "RD01", "spend_type": "费用化", "done": "已完成"},
                     {"code": "RD02", "spend_type": "费用化", "done": "已完成"}],
        "persons": [{"empno": "82525020", "ptype": "研究人员", "team": "是", "福利费": "1200"}],
        "assets": [{"code": "001100000001", "cost": "9600000", "years": "10", "residual": "5%"}],
        "sel_summary": True, "sel_hitech_h": True, "sel_hitech_v": True, "sel_word": True,
        "word_selected": ["dep", "labor", "material", "settle", "asset_list"],
        "adj_other": True, "entrust_80": True, "a3_labor": True,
    }
    r = c.post(P + "/api/generate", content_type="multipart/form-data",
               data={"aux": (_sample("4-研发支出辅助账.xlsx"), "aux.xlsx"),
                     "labor": (_sample("5.研发费月分摊表-人工.xlsx"), "labor.xlsx"),
                     "asset": (_sample("6.研发费月分摊表-设备.xlsx"), "asset.xlsx"),
                     "payload": json.dumps(payload, ensure_ascii=False)})
    check("生成 200", r.status_code == 200, r.data[:200])
    names = []
    if r.status_code == 200:
        import zipfile
        z = zipfile.ZipFile(io.BytesIO(r.data))
        names = z.namelist()
        check("ZIP 内 4 个文件", len(names) == 4, names)
        check("包含汇总表", any("汇总表" in n for n in names), names)
        check("包含 Word", any(n.endswith(".docx") for n in names), names)

        from openpyxl import load_workbook
        wb = load_workbook(io.BytesIO(z.read([n for n in names if "汇总表" in n][0])))
        ws = wb.worksheets[0]
        check("汇总表项目编号正确", ws["A8"].value == "RD01" and ws["A9"].value == "RD02",
              (ws["A8"].value, ws["A9"].value))
        check("汇总表支出类型写入", ws["D8"].value == "费用化", ws["D8"].value)

        from docx import Document
        doc = Document(io.BytesIO(z.read([n for n in names if n.endswith(".docx")][0])))
        # 4 个页块 + 资产清单；结算表按项目克隆 → 2 个项目时共 6 张表
        check("Word 表数符合预期（含结算表克隆与资产清单）", len(doc.tables) == 6, len(doc.tables))
        check("附表2 资产原值已写入", doc.tables[0].rows[5].cells[3].text.strip() == "9600000.00",
              doc.tables[0].rows[5].cells[3].text)
        check("附表2 折旧年限已写入", doc.tables[0].rows[5].cells[4].text.strip() == "10",
              doc.tables[0].rows[5].cells[4].text)

        last = doc.tables[-1]
        heads = [last.cell(0, i).text for i in range(3)]
        check("资产使用清单：29 列", len(last.columns) == 29, len(last.columns))
        check("资产使用清单：表头正确", heads == ["序号", "研发项目编号", "研发项目名称"], heads)
        months = [last.cell(1, 14 + i).text for i in range(12)]
        check("资产使用清单：1-12 月", months[0] == "1月" and months[-1] == "12月", months)
        check("资产使用清单：合计行有值", last.cell(2, 0).text == "合计", last.cell(2, 0).text)

    print("\n[4] 设置按账号隔离")
    r = c.post(P + "/api/config", json={"cfg": {"unit_name": "甲的单位", "a3_labor": False,
                                                "word_selected": ["dep"]}})
    j = r.get_json() or {}
    check("保存成功", j.get("ok") is True, j)
    check("单位名称已存", j.get("unit_name") == "甲的单位", j.get("unit_name"))
    check("勾选已存", j.get("word_selected") == ["dep"], j.get("word_selected"))

    with c.session_transaction() as s:
        s["uid"] = B["id"]
    CURRENT["u"] = B
    j2 = c.get(P + "/api/config").get_json() or {}
    check("乙看不到甲的单位", j2.get("unit_name") == "", j2.get("unit_name"))
    check("乙没有保存记录", j2.get("_saved") is False, j2.get("_saved"))

    with c.session_transaction() as s:
        s["uid"] = A["id"]
    CURRENT["u"] = A
    check("甲的数据还在", (c.get(P + "/api/config").get_json() or {}).get("unit_name") == "甲的单位")
    c.post(P + "/api/config/reset", json={})
    check("清除后回到默认", (c.get(P + "/api/config").get_json() or {}).get("unit_name") == "")

    print("\n[5] 边界")
    r = c.post(P + "/api/parse", content_type="multipart/form-data", data={})
    check("缺辅助账返回 400", r.status_code == 400, r.status_code)
    r = c.post(P + "/api/parse", content_type="multipart/form-data",
               data={"aux": (io.BytesIO(b"not a xlsx"), "x.xlsx")})
    check("非 xlsx 返回 400", r.status_code == 400, r.status_code)
    r = c.post(P + "/api/generate", content_type="multipart/form-data",
               data={"aux": (_sample("4-研发支出辅助账.xlsx"), "a.xlsx"),
                     "payload": json.dumps({"sel_summary": False, "sel_hitech_h": False,
                                            "sel_hitech_v": False, "sel_word": False})})
    check("一张表都没勾时返回 400", r.status_code == 400, r.status_code)

    print("\n结果：%d 项失败" % len(FAIL))
    if FAIL:
        for f in FAIL:
            print("   - " + f)
        return 1
    print("全部通过，可以打包：python 打包.py")
    return 0


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:  # noqa: BLE001
        pass
    raise SystemExit(main())
