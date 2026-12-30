#!/bin/bash
# macOS：在 Finder 雙擊此檔即可啟動（實際工作由 start.sh 完成）。
exec "$(dirname "$0")/start.sh" "$@"
