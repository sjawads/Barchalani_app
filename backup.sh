#!/usr/bin/env bash
set -e
cd "$(dirname "$0")"
mkdir -p backups
STAMP=$(date +%Y%m%d-%H%M)
python3 - << PY
import sqlite3, os
src = os.environ.get("BARCHALANI_DB", "data/barchalani.db")
dst = "backups/barchalani-$STAMP.db"
c = sqlite3.connect(src); o = sqlite3.connect(dst)
with o: c.backup(o)
o.close(); c.close()
print("بکاپ ساخته شد:", dst)
PY
