#!/usr/bin/env bash
cd "$(dirname "$0")/app" || exit 1
echo "سیستم حسابداری بارچالانی روی http://localhost:8000"
python3 server.py
