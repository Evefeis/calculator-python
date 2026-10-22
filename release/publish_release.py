#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""按 tag 发布 GitHub Release（幂等）—— 建 Release + 上传 exe 附件。

与既有两支脚本的分工：
  · `upload_releases.sh` 遍历**全部**里程碑，已存在的 Release 会报 422（噪声大）；
  · `upload_assets.py`   只上传、**要求 Release 已存在**，且会对每个 tag 重传一遍。
本脚本次补上「只处理指定 tag」这一档：已存在就复用、并先删同名附件再传，
避免 422 / 重复附件。

用法：
    export GITHUB_TOKEN=ghp_xxx
    python release/publish_release.py v2.9.2 v2.3.7-toolbox
"""
import json
import os
import sys
import urllib.error
import urllib.parse
import urllib.request

REPO = "Evefeis/calculator-python"
API = "https://api.github.com"
ROOT = r"D:\calculator_python"

# tag -> (说明文件, exe 相对路径, Release 显示名, 附件名(必须 ASCII), 是否预发布)
MILESTONES = {
    # ---- 2026-10-22：两条线的最新版本 ----
    "v2.3.8-toolbox": ("release/notes/v2.3.8-toolbox.md",
                       r"研发工具箱\v2.3.8\dist\研发工具箱_2.3.8_x64-setup.exe",
                       "RD-Toolbox-v2.3.8-setup.exe", False),
    "v1.1.9": ("release/notes/v1.1.9.md",
               r"pythonProject1\dist\成本核算v1.1.9.exe",
               "BOM-Cost-Calculator-v1.1.9.exe", False),
    "v1.1.8": ("release/notes/v1.1.8-lineA.md",
               r"pythonProject1\dist\成本核算v1.1.8.exe",
               "BOM-Cost-Calculator-v1.1.8.exe", False),
    "v1.1.7": ("release/notes/v1.1.7-lineA.md",
               r"pythonProject1\dist\成本核算v1.1.7.exe",
               "BOM-Cost-Calculator-v1.1.7.exe", False),
    "v2.9.2": ("release/notes/v2.9.2.md",
               r"BOM成本核算\v2.9.2\成本核算v2.9.2.exe",
               "BOM-Cost-Calculator-v2.9.2.exe", False),
    "v2.9.1": ("release/notes/v2.9.1.md",
               r"BOM成本核算\v2.9.1\成本核算v2.9.1.exe",
               "BOM-Cost-Calculator-v2.9.1.exe", False),
    "v2.3.7-toolbox": ("release/notes/v2.3.7-toolbox.md",
                       r"研发工具箱\v2.3.7\研发工具箱 v2.3.7.exe",
                       "RD-Toolbox-v2.3.7.exe", False),
    "v2.3.6-toolbox": ("release/notes/v2.3.6-toolbox.md",
                       r"研发工具箱\v2.3.6\研发工具箱 v2.3.6.exe",
                       "RD-Toolbox-v2.3.6.exe", False),
    "v2.3.5-toolbox": ("release/notes/v2.3.5-toolbox.md",
                       r"研发工具箱\v2.3.5\v2.8.3\研发工具箱.exe",
                       "RD-Toolbox-v2.3.5.exe", True),
    "v1.9-toolbox": ("release/notes/v1.9-toolbox.md",
                     r"研发工具箱\v1.9\研发工具箱 v1.9.exe",
                     "RD-Toolbox-v1.9.exe", True),
    "v1.4-toolbox": ("release/notes/v1.4-toolbox.md",
                     r"研发工具箱\v1.4\研发工具箱 v1.4.exe",
                     "RD-Toolbox-v1.4.exe", True),
}


def call(method, path, payload=None, raw=None, ctype=None):
    url = path if path.startswith("http") else API + path
    data = raw if raw is not None else (
        json.dumps(payload).encode() if payload is not None else None)
    req = urllib.request.Request(url, data=data, method=method)
    req.add_header("Authorization", "Bearer " + TOKEN)
    req.add_header("Accept", "application/vnd.github+json")
    req.add_header("X-GitHub-Api-Version", "2022-11-28")
    if ctype:
        req.add_header("Content-Type", ctype)
    try:
        with urllib.request.urlopen(req) as r:
            body = r.read()
            return r.status, (json.loads(body) if body.strip() else None)
    except urllib.error.HTTPError as e:
        body = e.read()
        return e.code, (json.loads(body) if body.strip() else None)


def ensure_release(tag, notes_path, name, prerelease):
    st, rel = call("GET", f"/repos/{REPO}/releases/tags/{tag}")
    notes = open(os.path.join(ROOT, notes_path), encoding="utf-8").read()
    if st == 200 and rel:
        st2, rel2 = call("PATCH", f"/repos/{REPO}/releases/{rel['id']}",
                         {"name": name, "body": notes, "prerelease": prerelease})
        if st2 == 200:
            print(f"  Release  : 已存在，正文已刷新 (id={rel2['id']})")
            return rel2
        print(f"  Release  : 已存在 (id={rel['id']})，正文刷新失败 HTTP {st2}")
        return rel
    st, rel = call("POST", f"/repos/{REPO}/releases",
                   {"tag_name": tag, "name": name, "body": notes,
                    "prerelease": prerelease, "draft": False})
    if st != 201 or not rel:
        print(f"  [错误] 创建 Release 失败 HTTP {st}: {str(rel)[:200]}")
        return None
    print(f"  Release  : 已创建 (id={rel['id']})")
    return rel


def put_asset(rel, exe_abs, display):
    # 先删同名旧附件
    st, assets = call("GET", f"/repos/{REPO}/releases/{rel['id']}/assets?per_page=100")
    if st == 200 and assets:
        for a in assets:
            if a["name"] == display:
                d, _ = call("DELETE", f"/repos/{REPO}/releases/assets/{a['id']}")
                print(f"  旧附件   : 已删除同名 {a['name']} (HTTP {d})")
    data = open(exe_abs, "rb").read()
    base = rel["upload_url"].split("{")[0]
    url = base + "?name=" + urllib.parse.quote(display)
    st, res = call("POST", url, raw=data, ctype="application/octet-stream")
    if st in (200, 201):
        print(f"  附件     : 上传成功 {res.get('size', 0) / 1048576:.1f} MB")
        print(f"  下载     : {res.get('browser_download_url', '')}")
        return True
    print(f"  [错误] 附件上传失败 HTTP {st}: {str(res)[:200]}")
    return False


def main():
    global TOKEN
    TOKEN = os.environ.get("GITHUB_TOKEN", "")
    tags = sys.argv[1:]
    if not TOKEN:
        print("[错误] 未设置 GITHUB_TOKEN")
        return 2
    if not tags:
        print("用法: python release/publish_release.py <tag> [tag ...]")
        return 2

    bad = 0
    for tag in tags:
        print("=" * 52)
        print(f"  {tag}")
        print("=" * 52)
        if tag not in MILESTONES:
            print(f"  [跳过] 未登记该 tag：{tag}")
            bad += 1
            continue
        notes_path, exe_rel, display, pre = MILESTONES[tag]
        exe_abs = os.path.join(ROOT, exe_rel)
        if not os.path.isfile(exe_abs):
            print(f"  [跳过] exe 不存在：{exe_rel}")
            bad += 1
            continue
        if not os.path.isfile(os.path.join(ROOT, notes_path)):
            print(f"  [跳过] 说明文件不存在：{notes_path}")
            bad += 1
            continue
        print(f"  exe      : {exe_rel}")
        print(f"  大小     : {os.path.getsize(exe_abs) / 1048576:.1f} MB")
        rel = ensure_release(tag, notes_path, display.rsplit(".exe")[0], pre)
        if rel is None:
            bad += 1
            continue
        if not put_asset(rel, exe_abs, display):
            bad += 1
        print()
    print("=" * 52)
    print(f"  完成，失败 {bad} 个")
    print(f"  https://github.com/{REPO}/releases")
    print("=" * 52)
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
