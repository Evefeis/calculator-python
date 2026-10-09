#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""按里程碑上传 exe 到已建好的 GitHub Release。

用法：
    export GITHUB_TOKEN=ghp_xxx
    python release/upload_assets.py

说明：建 tag / 建 Release 由 upload_releases.sh 负责（需 git 操作权限）；
     本脚本只做附件上传（需 PAT），两者分开是因为凭据类型不同。
"""
import json
import mimetypes
import os
import sys
import urllib.parse
import urllib.request

REPO = "Evefeis/calculator-python"
API = "https://api.github.com"

# (tag, exe 相对路径, 上传后的文件名)
ASSETS = [
    # ---- 线 A：标准 BOM 专线（v1.1.7 起）----
    ("v1.1.8",
     r"pythonProject1\dist\成本核算v1.1.8.exe",
     "BOM-Cost-Calculator-v1.1.8.exe"),
    ("v1.1.7",
     r"pythonProject1\dist\成本核算v1.1.7.exe",
     "BOM-Cost-Calculator-v1.1.7.exe"),

    # ---- 线 B：综合工作台线（v2.8.6 起）----
    ("v2.9.2",
     r"BOM成本核算\v2.9.2\成本核算v2.9.2.exe",
     "BOM-Cost-Calculator-v2.9.2.exe"),
    ("v2.9.1",
     r"BOM成本核算\v2.9.1\成本核算v2.9.1.exe",
     "BOM-Cost-Calculator-v2.9.1.exe"),
    ("v2.3.7-toolbox",
     r"研发工具箱\v2.3.7\研发工具箱 v2.3.7.exe",
     "RD-Toolbox-v2.3.7.exe"),
    ("v2.3.6-toolbox",
     r"研发工具箱\v2.3.6\研发工具箱 v2.3.6.exe",
     "RD-Toolbox-v2.3.6.exe"),
    ("v2.3.5-toolbox",
     r"研发工具箱\v2.3.5\v2.8.3\研发工具箱.exe",
     "RD-Toolbox-v2.3.5.exe"),
    ("v1.9-toolbox",
     r"研发工具箱\v1.9\研发工具箱 v1.9.exe",
     "RD-Toolbox-v1.9.exe"),
    ("v1.4-toolbox",
     r"研发工具箱\v1.4\研发工具箱 v1.4.exe",
     "RD-Toolbox-v1.4.exe"),
]


def api_get(path):
    req = urllib.request.Request(API + path)
    req.add_header("Authorization", "Bearer " + TOKEN)
    req.add_header("Accept", "application/vnd.github+json")
    req.add_header("X-GitHub-Api-Version", "2022-11-28")
    with urllib.request.urlopen(req) as r:
        return json.loads(r.read().decode())


def upload(url, path, name):
    """把本地文件 PUT 到 uploads.github.com

    upload_url 形如 .../assets{?name,label}，需把尾部模板换成实际查询串。
    """
    base = url.split("{")[0]  # 去掉 {?name,label} 模板段
    full = base + "?name=" + urllib.parse.quote(name)
    data = open(path, "rb").read()
    ctype = mimetypes.guess_type(name)[0] or "application/octet-stream"
    req = urllib.request.Request(full, data=data, method="PUT")
    req.add_header("Authorization", "Bearer " + TOKEN)
    req.add_header("Content-Type", ctype)
    req.add_header("Content-Length", str(len(data)))
    req.add_header("X-GitHub-Api-Version", "2022-11-28")
    with urllib.request.urlopen(req) as r:
        return json.loads(r.read().decode())


def main():
    global TOKEN
    TOKEN = os.environ.get("GITHUB_TOKEN", "")
    if not TOKEN:
        print("[错误] 未设置 GITHUB_TOKEN")
        return 1

    # 现有 release: tag -> (id, upload_url)
    releases = {}
    for r in api_get(f"/repos/{REPO}/releases?per_page=100"):
        releases[r["tag_name"]] = (r["id"], r["upload_url"])
        if r["assets"]:
            print(f"[提示] {r['tag_name']} 已有 {len(r['assets'])} 个附件，将覆盖同名文件")

    ok = fail = skip = 0
    for tag, rel_path, display in ASSETS:
        print("=" * 46)
        print(f"  {tag}  ->  {display}")
        print("=" * 46)

        if tag not in releases:
            print(f"[跳过] Release 不存在：{tag}（先跑 upload_releases.sh）")
            skip += 1
            continue
        if not os.path.isfile(rel_path):
            print(f"[跳过] exe 不存在：{rel_path}")
            skip += 1
            continue

        size = os.path.getsize(rel_path)
        print(f"  本地 : {rel_path}")
        print(f"  大小 : {size / 1048576:.1f} MB")

        _, upload_url = releases[tag]
        try:
            print("  上传中，请耐心等待…")
            res = upload(upload_url, rel_path, display)
            print(f"  ✓ 上传成功 -> {res.get('browser_download_url', '')}")
            ok += 1
        except urllib.error.HTTPError as e:
            body = e.read().decode(errors="ignore")[:300]
            print(f"  ✗ 上传失败 HTTP {e.code}: {body}")
            fail += 1
        except Exception as e:  # noqa: BLE001
            print(f"  ✗ 上传异常: {e}")
            fail += 1
        print()

    print("=" * 46)
    print(f"  成功 {ok} / 失败 {fail} / 跳过 {skip}")
    print(f"  https://github.com/{REPO}/releases")
    print("=" * 46)
    return 0 if fail == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
