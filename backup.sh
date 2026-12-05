#!/usr/bin/env bash
# بکاپ دیتابیس بارچالانی — نسخه سالم و بدون قفل (sqlite backup API)
# استفاده:  ./backup.sh
# زمان‌بندی شبانه (crontab -e):
#   0 2 * * *  /path/to/barchalani/backup.sh >> /var/log/barchalani-backup.log 2>&1
# تعداد نسخه‌های نگه‌داری‌شده (پیش‌فرض ۳۰):
#   BARCHALANI_BACKUP_KEEP=60 ./backup.sh
set -euo pipefail
cd "$(dirname "$0")"
mkdir -p backups
STAMP=$(date +%Y%m%d-%H%M)
KEEP="${BARCHALANI_BACKUP_KEEP:-30}"

python3 - "$STAMP" <<'PY'
import os, sqlite3, sys
stamp = sys.argv[1]
src = os.environ.get("BARCHALANI_DB", "data/barchalani.db")
if not os.path.exists(src):
    sys.exit("دیتابیس پیدا نشد: %s" % src)
dst = "backups/barchalani-%s.db" % stamp
c = sqlite3.connect(src)
o = sqlite3.connect(dst)
with o:
    c.backup(o)
o.close()
c.close()
ok = sqlite3.connect(dst).execute("PRAGMA integrity_check").fetchone()[0]
print("بکاپ ساخته شد: %s  (integrity: %s, %d KB)" % (dst, ok, os.path.getsize(dst) // 1024))
PY

# نگه‌داشتن فقط KEEP نسخه آخر
ls -1t backups/barchalani-*.db 2>/dev/null | tail -n +$((KEEP + 1)) | while read -r f; do
  rm -f "$f"
done

# اختیاری: کپی به فضای ابری (rclone نصب باشد)
# rclone copy backups/ remote:barchalani-backups/ --max-age 2d
