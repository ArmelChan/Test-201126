#!/bin/bash
# 斷網驗證（開發用，Linux）：在只有 loopback 的網絡命名空間內啟動工具，
# 用 Chromium 開網頁並跑完整 E2E（六條路徑）。需要 root 或 user namespace。
# 執行：sudo bash tests/offline_check.sh   （或在 root container 內直接執行）
set -euo pipefail
cd "$(dirname "$0")/.."
exec unshare -n bash -c '
  set -euo pipefail
  # 新命名空間的 loopback 預設關閉，先開啟（不需要 ip 指令）
  python3 -c "import fcntl,socket,struct; s=socket.socket(socket.AF_INET,socket.SOCK_DGRAM); fcntl.ioctl(s,0x8914,struct.pack(\"16sH\",b\"lo\",0x1|0x8|0x40))"
  unset HTTPS_PROXY HTTP_PROXY https_proxy http_proxy ALL_PROXY all_proxy NO_PROXY no_proxy
  if python3 -c "import socket; socket.create_connection((\"1.1.1.1\",443),timeout=3)" 2>/dev/null; then
    echo "✗ 仍可連外網，測試無效"; exit 1
  fi
  echo "✓ 已確認：外網不可連（只有 loopback）"
  if getent hosts pypi.org >/dev/null 2>&1 && python3 -c "import socket; socket.create_connection((\"pypi.org\",443),timeout=3)" 2>/dev/null; then
    echo "✗ 仍可連 pypi.org"; exit 1
  fi
  .venv/bin/python app.py --no-browser --port 8765 > .run/offline-server.log 2>&1 &
  SERVER=$!
  trap "kill $SERVER 2>/dev/null || true" EXIT
  for i in $(seq 1 30); do curl -s -o /dev/null http://localhost:8765/api/health && break; sleep 0.5; done
  echo "✓ 網頁可開啟：$(curl -s -o /dev/null -w "%{http_code}" http://localhost:8765/)"
  DOCUMD_URL=http://localhost:8765/ node tests/e2e_browser.cjs "${1:-}"
' bash "${1:-}"
