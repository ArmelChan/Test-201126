#!/bin/bash
# KARY Markdown 轉檔工具：Linux／macOS 啟動（終端機執行：./start.sh，可加 --port 8766 等參數）
# 首次執行（或 requirements.txt 更新後）會在 .venv 安裝依賴，需要上網；之後日常轉檔不需網絡。
cd "$(dirname "$0")" || exit 1
VENV=".venv"
STAMP="$VENV/installed-requirements.txt"

fail() { echo "$1"; [ -t 0 ] && read -r -p "按 Enter 關閉…" _; exit 1; }

if [ ! -x "$VENV/bin/python" ] || ! cmp -s requirements.txt "$STAMP"; then
  echo "安裝／更新依賴（約 450 MB，需時 1–5 分鐘，需要上網）…"
  if [ ! -x "$VENV/bin/python" ]; then
    PY=""
    for c in python3.13 python3.12 python3.14 python3; do
      if command -v "$c" >/dev/null 2>&1 &&
         "$c" -c 'import sys; sys.exit(0 if (3,12) <= sys.version_info[:2] <= (3,14) else 1)' 2>/dev/null; then
        PY="$c"; break
      fi
    done
    [ -n "$PY" ] || fail "找不到 Python 3.12–3.14。請先安裝 Python 3.13 再執行。"
    rm -rf "$VENV"
    "$PY" -m venv "$VENV" || fail "未能建立 Python 環境。"
  fi
  "$VENV/bin/python" -m pip install --disable-pip-version-check --no-input -r requirements.txt ||
    fail "安裝失敗：請檢查網絡後再執行一次。"
  cp requirements.txt "$STAMP"
  echo "依賴已安裝。"
fi

exec "$VENV/bin/python" app.py "$@"
