#!/usr/bin/env bash
# ============================================================
# 按里程碑创建 GitHub Release 并上传对应 exe
#
# 前提：设置环境变量 GITHUB_TOKEN
#   export GITHUB_TOKEN=ghp_xxxxxxxx
#
# 用法：bash release/upload_releases.sh
# ============================================================
set -uo pipefail

REPO="Evefeis/calculator-python"
ROOT="D:/calculator_python"
API="https://api.github.com"

# ---------- 里程碑清单：tag|说明文件|exe路径|名称|是否预发布 ----------
# 格式： TAG|NOTES|EXE|DISPLAY_NAME|PRE_RELEASE
MILESTONES=(
  "v1.4-toolbox|release/notes/v1.4-toolbox.md|研发工具箱/v1.4/研发工具箱 v1.4.exe|研发工具箱 v1.4.exe|true"
  "v1.9-toolbox|release/notes/v1.9-toolbox.md|研发工具箱/v1.9/研发工具箱 v1.9.exe|研发工具箱 v1.9.exe|true"
  "v2.3.5-toolbox|release/notes/v2.3.5-toolbox.md|研发工具箱/v2.3.5/v2.8.3/研发工具箱.exe|研发工具箱 v2.3.5.exe|true"
  "v2.3.6-toolbox|release/notes/v2.3.6-toolbox.md|研发工具箱/v2.3.6/研发工具箱 v2.3.6.exe|研发工具箱 v2.3.6.exe|false"
  "v2.3.7-toolbox|release/notes/v2.3.7-toolbox.md|研发工具箱/v2.3.7/研发工具箱 v2.3.7.exe|研发工具箱 v2.3.7.exe|false"
  "v2.9.1|release/notes/v2.9.1.md|BOM成本核算/v2.9.1/成本核算v2.9.1.exe|成本核算v2.9.1.exe|false"
  "v2.9.2|release/notes/v2.9.2.md|BOM成本核算/v2.9.2/成本核算v2.9.2.exe|成本核算v2.9.2.exe|false"
)

if [ -z "${GITHUB_TOKEN:-}" ]; then
  echo "[错误] 未设置 GITHUB_TOKEN"
  echo ""
  echo "获取方式："
  echo "  https://github.com/settings/tokens/new"
  echo "  勾选 scope: write:packages（若仓库是 public 需 repo）"
  echo ""
  echo "然后：export GITHUB_TOKEN=ghp_你的token"
  exit 1
fi

cd "$ROOT"

for entry in "${MILESTONES[@]}"; do
  IFS='|' read -r TAG NOTES EXE DISPLAY PRERELEASE <<< "$entry"

  echo "=============================================="
  echo "  $TAG"
  echo "=============================================="

  if [ ! -f "$EXE" ]; then
    echo "[跳过] exe 不存在：$EXE"
    continue
  fi
  if [ ! -f "$NOTES" ]; then
    echo "[跳过] 说明文件不存在：$NOTES"
    continue
  fi

  SIZE=$(stat -c%s "$EXE")
  echo "exe    : $EXE"
  echo "大小   : $(( SIZE / 1048576 )) MB"
  echo "说明   : $NOTES"

  # ---------- 1. 确保 tag 存在（指向当前 main） ----------
  SHA=$(git rev-parse HEAD)
  if git ls-remote --tags origin "refs/tags/$TAG" 2>/dev/null | grep -q .; then
    echo "tag    : 已存在，跳过创建"
  else
    git tag -a "$TAG" -m "release: $TAG" "$SHA" 2>/dev/null
    git push origin "$TAG" 2>/dev/null
    echo "tag    : 已创建并推送 -> $(git rev-parse --short "$TAG")"
  fi

  # ---------- 2. 创建 Release ----------
  PR_FLAG="false"
  [ "$PRERELEASE" = "true" ] && PR_FLAG="true"

  RESP=$(curl -sS -X POST "$API/repos/$REPO/releases" \
    -H "Authorization: Bearer $GITHUB_TOKEN" \
    -H "Accept: application/vnd.github+json" \
    -H "X-GitHub-Api-Version: 2022-11-28" \
    -d "{
      \"tag_name\": \"$TAG\",
      \"name\": \"$DISPLAY\",
      \"body\": $(python -c "import json,sys;print(json.dumps(open(sys.argv[1],encoding='utf-8').read()))" "$NOTES"),
      \"prerelease\": $PR_FLAG,
      \"draft\": false
    }")

  REL_ID=$(echo "$RESP" | python -c "import json,sys;print(json.load(sys.stdin).get('id',''))" 2>/dev/null)

  if [ -z "$REL_ID" ]; then
    echo "[错误] 创建 Release 失败："
    echo "$RESP" | head -5
    continue
  fi
  echo "release: 已创建 id=$REL_ID"

  # ---------- 3. 上传 exe 附件 ----------
  echo "上传中...（$(( SIZE / 1048576 )) MB，请耐心等待）"
  UPLOAD=$(curl -sS -X POST \
    "$(echo "$RESP" | python -c "import json,sys;print(json.load(sys.stdin)['upload_url'].split('{')[0])")" \
    -H "Authorization: Bearer $GITHUB_TOKEN" \
    -H "Content-Type: application/octet-stream" \
    --data-binary "@$EXE" \
    "?name=$(python -c "import urllib.parse,sys;print(urllib.parse.quote(sys.argv[1]))" "$DISPLAY")")

  OK=$(echo "$UPLOAD" | python -c "import json,sys;print(json.load(sys.stdin).get('id',''))" 2>/dev/null)
  if [ -n "$OK" ]; then
    echo "附件   : 上传成功"
    URL=$(echo "$UPLOAD" | python -c "import json,sys;print(json.load(sys.stdin).get('browser_download_url',''))" 2>/dev/null)
    echo "下载地址: $URL"
  else
    echo "[错误] 附件上传失败："
    echo "$UPLOAD" | head -5
  fi
  echo ""
done

echo "=============================================="
echo "  全部处理完成"
echo "  https://github.com/$REPO/releases"
echo "=============================================="
