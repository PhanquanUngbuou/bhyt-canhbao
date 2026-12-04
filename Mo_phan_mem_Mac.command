#!/bin/bash
# Bấm đúp để mở phần mềm trên máy Mac. Lần đầu sẽ tự cài thư viện (cần mạng).
cd "$(dirname "$0")"
if [ ! -x ".venv/bin/python" ]; then
  echo "Lần đầu chạy: đang cài đặt..."
  python3 -m venv .venv && .venv/bin/pip install -q -r requirements.txt || { echo "Cài đặt lỗi"; read; exit 1; }
fi
.venv/bin/python chay.py
