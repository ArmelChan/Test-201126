#!/bin/bash
# 停止在背景或另一個終端機運行的工具：./stop.sh          （預設連接埠 8765）
#                                     ./stop.sh 8766     （指定連接埠）
cd "$(dirname "$0")" || exit 1
PORT="${1:-8765}"
PIDFILE=".run/documd-$PORT.pid"
if [ ! -f "$PIDFILE" ]; then
  echo "連接埠 $PORT 沒有由本工具啟動的程式（找不到 $PIDFILE）。"
  exit 0
fi
PID="$(cat "$PIDFILE")"
if kill -0 "$PID" 2>/dev/null; then
  kill -TERM "$PID"
  for _ in $(seq 1 20); do kill -0 "$PID" 2>/dev/null || break; sleep 0.25; done
  if kill -0 "$PID" 2>/dev/null; then echo "程式未能停止（PID $PID）。"; exit 1; fi
  echo "已停止（連接埠 $PORT）。"
else
  echo "程式已不在運行，清除舊紀錄。"
fi
rm -f "$PIDFILE"
