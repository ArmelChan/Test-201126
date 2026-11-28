#!/bin/bash
# KARY Markdown 轉檔工具：macOS（及 Linux）啟動程式。
# 首次執行會在 .venv 建立獨立 Python 環境（只需上網一次）；之後完全離線運作。
cd "$(dirname "$0")" || exit 1
VENV=".venv"

pause_exit() { echo; read -r -p "按 Enter 關閉…" _; exit 1; }

if [ ! -f "$VENV/.kary-installed" ]; then
  echo "首次設定：安裝 MarkItDown（約 300 MB，需時 1–5 分鐘，只需上網一次）"
  PY=""
  for c in python3.13 python3.12 python3.14 python3; do
    if command -v "$c" >/dev/null 2>&1 &&
       "$c" -c 'import sys; sys.exit(0 if (3,12) <= sys.version_info[:2] <= (3,14) else 1)' 2>/dev/null; then
      PY="$c"; break
    fi
  done
  if [ -z "$PY" ]; then
    echo "找不到 Python 3.12–3.14。請到 https://www.python.org/downloads/macos/ 安裝 Python 3.13 後再試。"
    pause_exit
  fi
  rm -rf "$VENV"
  "$PY" -m venv "$VENV" &&
    "$VENV/bin/python" -m pip install --disable-pip-version-check --no-input -r requirements.txt &&
    touch "$VENV/.kary-installed" || { echo "安裝失敗：請檢查網絡後再執行一次。"; pause_exit; }
  echo "設定完成。"
fi

exec "$VENV/bin/python" app.py "$@"
