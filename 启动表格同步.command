#!/bin/zsh

if ! command -v python3 >/dev/null; then
    print -r -- "找不到 Python 3，无法启动表格同步。"
    exit 1
fi
exec python3 "${0:A:h}/desktop_control.py" start
