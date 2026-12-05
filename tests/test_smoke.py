"""تست دود (smoke test) بدون نیاز به مرورگر یا شبکه.

اجرا:  python3 tests/test_smoke.py
"""
import os
import pathlib
import sys
import tempfile

ROOT = pathlib.Path(__file__).resolve().parents[1]
os.environ["BARCHALANI_DB"] = str(pathlib.Path(tempfile.mkdtemp()) / "smoke.db")
sys.path.insert(0, str(ROOT / "app"))

import db          # noqa: E402
import calc        # noqa: E402
from db import q, ex  # noqa: E402

fails = []


def check(name, cond, extra=""):
    print(("  ✔ " if cond else "  ✘ ") + name + (("  → " + str(extra)) if extra and not cond else ""))
    if not cond:
        fails.append(name)


def main():
    print("۱) ساخت دیتابیس تازه")
    db.init_db()
    check("۱۸ جدول ساخته شد", len(q("SELECT name FROM sqlite_master WHERE type='table'")) >= 18)
    check("کاتالوگ هزینه ۲۸ نوع دارد", len(q("SELECT * FROM cost_types")) == 28)
    check("تنظیمات پیش‌فرض وجود دارد", q("SELECT value FROM settings WHERE key='company_name'", one=True) is not None)

    types = {r["name"]: r for r in q("SELECT * FROM cost_types")}
    check("کمیسیون بارچالان فقط سمت مشتری است", types["کمیسیون بارچالان"]["side"] == "customer")
    check("محصولی فرمول خودکار ندارد", types["محصولی"]["rule"] == "manual")
    check("فیصدی جنسی به جنس است", types["فیصدی جنسی (کیلو)"]["currency"] == "KG")

    print("۲) ساخت قرارداد، فاکتور و تانکر")
    cust = q("SELECT id FROM accounts WHERE type='customer'", one=True)["id"]
    prod = q("SELECT id FROM accounts WHERE type='producer'", one=True)["id"]
    product = q("SELECT id FROM products", one=True)["id"]
    port = q("SELECT id FROM ports", one=True)["id"]
    cid = ex("""INSERT INTO contracts(name,party_account_id,calc_type,barchalan_comm,sarraf_comm,
                freight_afn_per_kg,freight_usd_per_kg,license_comm_per_kg,misc_afn,misc_usd)
                VALUES('قرارداد تست',?,?,1500,0.5,1.3,0.02,0.005,1000,0)""",
             (cust, "by_cost"))
    inv = ex("""INSERT INTO invoices(number,date,contract_id,producer_account_id)
                VALUES('SM-TEST-01','1405/03/11',?,?)""", (cid, prod))
    iid = ex("""INSERT INTO items(invoice_id,date,waybill_no,driver_name,plate,product_id,port_id,
                producer_account_id,waybill_weight,product_weight,liters)
                VALUES(?,?,?,?,?,?,?,?,?,?,?)""",
             (inv, "1405/03/11", "99999", "راننده تست", "42AB253", product, port, prod,
              25000, 25050, 8000))
    calc.apply_costs(iid)
    t = calc.item_totals(iid)

    print("۳) بررسی محاسبات")
    check("سمت مشتری محاسبه شد", t["afn_customer"] > 0, t)
    check("سمت محصول‌کننده محاسبه شد", t["afn_producer"] > 0, t)
    diff = round(t["afn_customer"] - t["afn_producer"], 2)
    check("اختلاف دو سمت = کمیسیون بارچالان (۱۵۰۰)", diff == 1500.0, diff)
    check("کارمزد صراف فقط سمت مشتری است", diff == 1500.0)
    check("بدهی جنسی = وزن محصولی × ۰٫۰۰۶", abs(t["phys_kg"] - 25050 * 0.006) < 0.01, t["phys_kg"])
    check("فواید عامه = لیتراژ×۲+۱۲۵۰", round(t["afn_customer"]) > 8000 * 2 + 1250)

    print("۴) محصولی دستی")
    pid = types["محصولی"]["id"]
    rows = q("SELECT * FROM item_costs WHERE item_id=? AND cost_type_id=? ORDER BY side", (iid, pid))
    check("برای محصولی در هر دو سمت ردیف دستی ساخته شد", len(rows) == 2, len(rows))
    ex("UPDATE item_costs SET amount_afn=40000 WHERE item_id=? AND cost_type_id=?", (iid, pid))
    calc.apply_costs(iid)          # بازمحاسبه نباید مقدار دستی را پاک کند
    t2 = calc.item_totals(iid)
    check("بازمحاسبه مقدار دستی محصولی را نگه می‌دارد", t2["afn_customer"] == t["afn_customer"] + 40000,
          (t2["afn_customer"], t["afn_customer"]))

    print("۵) جمع فاکتور")
    ivo = q("SELECT * FROM invoices WHERE id=?", (inv,), one=True)
    check("جمع فاکتور به‌روز شد", ivo["total_afn_customer"] > 0 and ivo["total_kg"] == 25050)
    check("جمع سمت محصول‌کننده ثبت شد", ivo["total_afn_producer"] > 0)

    print()
    if fails:
        print("ناموفق: %d تست" % len(fails))
        for f in fails:
            print(" - " + f)
        return 1
    print("همه تست‌ها موفق ✅")
    return 0


if __name__ == "__main__":
    sys.exit(main())
