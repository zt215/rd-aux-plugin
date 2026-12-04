# -*- coding: utf-8 -*-
"""把当前版本发布到 GitHub Releases（建仓库 / 推送 / 建 Release / 传附件）。

用法：
    python tools/publish_github.py --push          # 建仓库(如需) + 推送 + 打包 + Release
    python tools/publish_github.py --dry-run       # 只打包看内容，不碰 GitHub
    python tools/publish_github.py --notes "改了什么"

Token 查找顺序：--token → 环境变量 GITHUB_TOKEN → tools/github_token.txt（不入库）
"""
from __future__ import annotations

import argparse
import json
import os
import re
import subprocess
import sys
import urllib.error
import urllib.request
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
PLUGIN_JSON = os.path.join(ROOT, "plugin.json")
with open(PLUGIN_JSON, encoding="utf-8-sig") as _f:
    META = json.load(_f)
KEY = str(META["key"]).strip()

API = "https://api.github.com"
UPLOAD = "https://uploads.github.com"
TOKEN_FILE = os.path.join(HERE, "github_token.txt")
DEFAULT_REPO = "zt215/rd-aux-plugin"
ASSET_STEM = "rd-aux-plugin"
REPO_DESC = "平台插件：研发辅助账出资料（辅助账+人工/设备分摊 → 汇总表/高新横纵表/Word 资料汇总表）"
UA = "rd-aux-plugin-publisher"

# 与 打包.py 一致：只收这些（开发脚本不进包）
INCLUDE_FILES = ("plugin.json", "__init__.py", "views.py", "store.py",
                 "requirements.txt", "README.md")
INCLUDE_DIRS = ("core", "templates", "assets")
EXCLUDE_EXT = {".pyc", ".pyo", ".log", ".tmp", ".bak"}


def read_version() -> str:
    with open(PLUGIN_JSON, encoding="utf-8-sig") as f:
        return str(json.load(f)["version"]).strip()


def load_token(cli_token: str) -> str:
    if cli_token:
        return cli_token.strip()
    env = os.environ.get("GITHUB_TOKEN", "").strip()
    if env:
        return env
    if os.path.exists(TOKEN_FILE):
        with open(TOKEN_FILE, encoding="utf-8") as f:
            tok = f.read().strip()
            if tok:
                return tok
    print("[!] 没有 token：粘到 %s，或设环境变量 GITHUB_TOKEN。" % TOKEN_FILE)
    sys.exit(2)


def git(*args) -> str:
    return subprocess.run(["git", "-C", ROOT] + list(args), capture_output=True,
                          text=True, encoding="utf-8").stdout.strip()


def guess_repo() -> str:
    url = git("remote", "get-url", "origin")
    m = re.search(r"github\.com[:/]+([^/]+)/([^/.]+)", url or "")
    return "%s/%s" % (m.group(1), m.group(2)) if m else DEFAULT_REPO


def collect() -> list:
    items = []
    for rel in INCLUDE_FILES:
        p = os.path.join(ROOT, rel)
        if os.path.isfile(p):
            items.append((rel, p))
    for d in INCLUDE_DIRS:
        base = os.path.join(ROOT, d)
        for dirpath, dirnames, filenames in os.walk(base):
            dirnames[:] = [x for x in dirnames if x not in ("__pycache__", ".git")]
            for fn in sorted(filenames):
                if os.path.splitext(fn)[1].lower() in EXCLUDE_EXT:
                    continue
                full = os.path.join(dirpath, fn)
                items.append((os.path.relpath(full, ROOT).replace("\\", "/"), full))
    return items


def build_zip(version: str) -> str:
    out_dir = os.path.join(ROOT, "dist")
    os.makedirs(out_dir, exist_ok=True)
    path = os.path.join(out_dir, "%s-v%s.zip" % (ASSET_STEM, version))
    if os.path.exists(path):
        os.remove(path)
    items = collect()
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for rel, full in items:
            z.write(full, "%s/%s" % (KEY, rel))
    return path


def api(method: str, path: str, body=None, tok: str = "", base: str = API, raw=None):
    url = base + path
    data = raw if raw is not None else (
        json.dumps(body).encode("utf-8") if body is not None else None)
    req = urllib.request.Request(url, data=data, method=method, headers={
        "Authorization": "Bearer " + tok,
        "User-Agent": UA,
        "Accept": "application/vnd.github+json",
        "Content-Type": "application/zip" if raw is not None else "application/json",
    })
    try:
        with urllib.request.urlopen(req, timeout=180) as r:
            txt = r.read().decode("utf-8", "replace")
            return r.status, (json.loads(txt) if txt.strip().startswith(("{", "[")) else txt)
    except urllib.error.HTTPError as e:
        return e.code, e.read().decode("utf-8", "replace")[:400]


def ensure_repo(repo: str, tok: str) -> None:
    s, d = api("GET", "/repos/%s" % repo, None, tok)
    if s == 200:
        if isinstance(d, dict) and d.get("private"):
            print("[!] 仓库是私有的，平台读不到，请改成 Public")
        else:
            print("仓库已存在：%s" % (d.get("html_url") if isinstance(d, dict) else repo))
        return
    name = repo.split("/")[-1]
    s2, d2 = api("POST", "/user/repos",
                 {"name": name, "private": False, "description": REPO_DESC,
                  "has_issues": True, "has_wiki": False}, tok)
    if s2 not in (200, 201):
        print("建仓库失败：%s %s" % (s2, d2))
        sys.exit(1)
    print("已创建公开仓库：%s" % (d2.get("html_url") if isinstance(d2, dict) else repo))


def default_notes(tag: str, version: str) -> str:
    return (
        "研发辅助账出资料 %s\n\n"
        "## 功能\n"
        "- 导入「研发支出辅助账 + 人工月分摊表 + 设备月分摊表」三张 Excel\n"
        "- 输出：2021版辅助账汇总表、高新口径横表/纵表、Word 资料统计格式表（7 张附表按勾选）\n"
        "- 缺失字段（完成情况、支出类型、项目起止、岗位类别、资产原值/年限/残值）页面补录，"
        "**不填即留白**\n"
        "- 自动勾稽：人员人工、其他相关费用、折旧三项与分摊表逐项对账，差异直接列在日志里\n"
        "- 项目数自适应：附表2/5 项目列自动增减，横向附表达 5 个项目自动转 A3\n"
        "- 基础信息与勾选偏好按**登录账号**保存，换电脑不用重填\n\n"
        "## 安装\n"
        "平台 → 小工具 → 安装插件 → **GitHub** 页签填 `zt215/rd-aux-plugin`；\n"
        "或上传本 Release 的 `%s-v%s.zip`（包内 `%s/` 顶层目录，含 plugin.json）。\n\n"
        "## 口径\n"
        "- 人员人工 = 应发工资 + 公司部分社保（养老/医疗/失业/工伤）+ 住房公积金\n"
        "- 企业年金、补充医疗计入其他相关费用\n"
        "- 附表3 无失业保险列，填入「其他」列并备注\n\n"
        "tag 与 plugin.json 的 version 必须一致（本包 %s ↔ %s）\n"
        % (tag, ASSET_STEM, version, KEY, tag, version))


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--repo", default=None)
    ap.add_argument("--token", default="")
    ap.add_argument("--notes", default="")
    ap.add_argument("--push", action="store_true")
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--no-create", action="store_true")
    args = ap.parse_args()

    version = read_version()
    tag = "v" + version
    repo = args.repo or guess_repo()

    print("插件 %s  版本 %s  tag %s  仓库 %s" % (KEY, version, tag, repo))
    dirty = git("status", "--porcelain")
    if dirty:
        print("[!] 工作区有未提交改动：")
        for line in dirty.splitlines()[:8]:
            print("   " + line)

    zp = build_zip(version)
    print("安装包：%s（%.0f KB）" % (zp, os.path.getsize(zp) / 1024))
    with zipfile.ZipFile(zp) as z:
        names = z.namelist()
    if names[0].split("/")[0] != KEY:
        print("[!] 包内顶层目录不是 %s，平台装不上" % KEY)
        return 1
    print("包结构：%s/ 下 %d 个文件" % (KEY, len(names)))
    if args.dry_run:
        for n in names:
            print("   ", n)
        return 0

    tok = load_token(args.token)
    if not args.no_create:
        ensure_repo(repo, tok)

    if not git("remote"):
        subprocess.run(["git", "-C", ROOT, "remote", "add", "origin",
                        "https://github.com/%s.git" % repo], check=False)
        print("已设置 origin")

    if args.push:
        branch = git("rev-parse", "--abbrev-ref", "HEAD") or "main"
        print("推送到 %s %s …" % (repo, branch))
        r = subprocess.run(["git", "-C", ROOT, "push", "-u", "origin", branch],
                           capture_output=True, text=True, encoding="utf-8")
        print((r.stdout or "") + (r.stderr or ""))
        if r.returncode != 0:
            return 1
        r = subprocess.run(["git", "-C", ROOT, "push", "origin", tag],
                           capture_output=True, text=True, encoding="utf-8")
        print((r.stdout or "") + (r.stderr or ""))

    body = {
        "tag_name": tag,
        "target_commitish": git("rev-parse", "HEAD") or "main",
        "name": "%s 研发辅助账出资料" % tag,
        "body": args.notes or default_notes(tag, version),
        "draft": False,
        "prerelease": False,
    }
    s, d = api("POST", "/repos/%s/releases" % repo, body, tok)
    if s == 422:
        s2, d = api("GET", "/repos/%s/releases/tags/%s" % (repo, tag), None, tok)
        if s2 != 200:
            print("建 Release 失败：%s %s" % (s, d))
            return 1
        print("Release 已存在（tag %s），改为更新附件" % tag)
    elif s not in (200, 201):
        print("建 Release 失败：%s %s" % (s, d))
        return 1

    rel_id = d["id"]
    asset_name = "%s-v%s.zip" % (ASSET_STEM, version)
    s3, assets = api("GET", "/repos/%s/releases/%d/assets" % (repo, rel_id), None, tok)
    if s3 == 200 and isinstance(assets, list):
        for a in assets:
            if a.get("name") == asset_name:
                api("DELETE", "/repos/%s/releases/assets/%d" % (repo, a["id"]), None, tok)
                print("已删除旧附件：" + asset_name)
                break

    with open(zp, "rb") as f:
        raw = f.read()
    s4, d4 = api("POST", "/repos/%s/releases/%d/assets?name=%s" % (repo, rel_id, asset_name),
                 None, tok, base=UPLOAD, raw=raw)
    if s4 not in (200, 201):
        print("上传附件失败：%s %s" % (s4, d4))
        return 1

    s5, d5 = api("GET", "/repos/%s/releases/tags/%s" % (repo, tag), None, tok)
    url = d5.get("html_url") if isinstance(d5, dict) else ""
    print("\n发布完成：%s" % url)
    if isinstance(d5, dict):
        for a in d5.get("assets", []):
            if a.get("name") == asset_name:
                print("附件：%s（%.0f KB）" % (a.get("browser_download_url"),
                                              a.get("size", 0) / 1024))
    return 0


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:  # noqa: BLE001
        pass
    raise SystemExit(main())
