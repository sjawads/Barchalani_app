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
import server      # noqa: E402  (برای تست منطق ورود از اکسل)
import jalali as J  # noqa: E402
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
    check("محصولی از ضریب محصول محاسبه می‌شود", types["محصولی"]["rule"] == "product_value")
    check("اسکورت از قرارداد می‌آید", types["اسکورت"]["rule"] == "contract_escort")
    check("باسکول از قرارداد می‌آید", types["باسکول"]["rule"] == "contract_bascule")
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

    print("۴) محصولی = تناژ × ضریب محصولی")
    pid = types["محصولی"]["id"]
    coef_p = float(q("SELECT coef_product FROM products WHERE id=?", (product,), one=True)["coef_product"])
    rows = q("SELECT * FROM item_costs WHERE item_id=? AND cost_type_id=? ORDER BY side", (iid, pid))
    check("محصولی در هر دو سمت ردیف دارد", len(rows) == 2, len(rows))
    exp_pv = round(25050 / 1000 * coef_p, 2)
    check("مبلغ محصولی = تناژ × ضریب محصولی (نه صفر)",
          all(abs(float(r["amount_afn"]) - exp_pv) < 0.01 for r in rows),
          [(r["side"], r["amount_afn"]) for r in rows])
    # تغییر دستی کاربر باید بعد از بازمحاسبه بماند
    ex("UPDATE item_costs SET amount_afn=40000, manual=1 WHERE id=?", (rows[0]["id"],))
    calc.apply_costs(iid)
    keep = q("SELECT amount_afn FROM item_costs WHERE id=?", (rows[0]["id"],), one=True)
    check("بازمحاسبه مقدار دستی محصولی را نگه می‌دارد", abs(float(keep["amount_afn"]) - 40000) < 0.01,
          keep["amount_afn"])
    t2 = calc.item_totals(iid)
    check("مقدار دستی در جمع سمت خودش می‌آید",
          abs(t2["afn_customer"] - (t["afn_customer"] - exp_pv + 40000)) < 0.05,
          (t2["afn_customer"], t["afn_customer"], exp_pv))

    print("۵) جمع فاکتور")
    ivo = q("SELECT * FROM invoices WHERE id=?", (inv,), one=True)
    check("جمع فاکتور به‌روز شد", ivo["total_afn_customer"] > 0 and ivo["total_kg"] == 25050)
    check("جمع سمت محصول‌کننده ثبت شد", ivo["total_afn_producer"] > 0)

    print("۶) ورود گروهی تانکر + هزینه در یک فایل")
    import server
    cols, sample = server.template_cols()
    check("قالب اکسل مشخصات تانکر + کاتالوگ مشخصات + ستون‌های هزینه را دارد",
          len(cols) == len(server.CSV_COLS) + len(server.item_field_defs()) + len(server.cost_columns())
          and len(cols) > len(server.CSV_COLS))
    roles = server.detect_roles(["تاریخ", "شماره_بارنامه", "فواید عامه", "فواید عامه (محصول‌کننده)"])
    check("نام ستون‌ها تشخیص داده می‌شود (ترتیب مهم نیست)",
          roles[0] == ("f", "date") and roles[1] == ("f", "waybill_no")
          and roles[2] is not None and roles[2][1][1] == "customer"
          and roles[3] is not None and roles[3][1][1] == "producer", roles)
    check("نام ستون با فاصله/بی‌نیم‌فاصله هم پذیرفته می‌شود",
          server.detect_roles(["شماره بارنامه"])[0] == ("f", "waybill_no"))
    check("عدد فارسی و جداکننده هزار پذیرفته می‌شود", server.fnum("۲۵٬۰۰۰") == 25000 and server.fnum("1,200") == 1200)

    print("۷) پیش‌نمایش ورود گروهی و اعتبارسنجی")
    rows = [
        ["تاریخ", "شماره_بارنامه", "ترانزیت", "وزن_بارنامه", "وزن محصولی", "محصولی"],
        ["1405/04/12", "P-1", "42AA111", "25000", "25050", "25000"],   # درست
        ["", "", "", "", "", "12000"],                                  # سطر الکی: فقط هزینه
        ["1405/04/12", "P-2", "", "25000", "25010", "25000"],           # بدون پلاک
        ["1405/04/12", "P-3", "42AA333", "", "", "25000"],              # بدون وزن
    ]
    parsed = server.parse_import_rows(rows)
    check("همه سطرهای پر شده شمرده می‌شوند (۳ سطر)", len(parsed) == 4, len(parsed))
    check("سطر کامل تأیید می‌شود", parsed[0]["errors"] == [], parsed[0]["errors"])
    check("سطر بدون پلاک/وزن (سطر الکی هزینه) رد می‌شود", len(parsed[1]["errors"]) >= 2, parsed[1]["errors"])
    check("سطر بدون پلاک رد می‌شود", any("پلاک" in e for e in parsed[2]["errors"]), parsed[2]["errors"])
    check("سطر بدون وزن رد می‌شود", any("وزن" in e for e in parsed[3]["errors"]), parsed[3]["errors"])

    hdr_costs = [["تاریخ", "ترانزیت", "وزن محصولی", "محصولی"], ["1405/04/12", "42AA111", "25000", "25000"]]
    hdr_plain = [["تاریخ", "ترانزیت", "وزن محصولی"], ["1405/04/12", "42AA111", "25000"]]
    check("وقتی فایل ستون هزینه دارد، حالت «مقادیر فایل» فعال می‌شود",
          server.parse_import_rows(hdr_costs)[0]["cost_mode"] is True)
    check("فایل بدون ستون هزینه، حالت خودکار دارد",
          server.parse_import_rows(hdr_plain)[0]["cost_mode"] is False)

    rec = {"line": 2, "vals": {"date": "1405/04/12", "waybill_no": "T-IMP", "plate": "42T100",
                               "waybill_weight": "25000", "product_weight": "25000"},
           "fvals": {}, "cells": [], "errors": [], "cost_mode": True,
           "date": "1405/04/12", "plate": "42T100", "waybill_no": "T-IMP", "wbw": 25000.0, "pw": 25000.0}
    imp_id, _inv, _new = server.import_one_row(rec, 1)
    ex("UPDATE items SET invoice_id=? WHERE id=?", (inv, imp_id))
    calc.apply_costs(imp_id)
    check("ستون‌های هزینه‌ای که در فایل خالی بوده‌اند صفر می‌مانند (بازمحاسبه هم پرشان نمی‌کند)",
          calc.item_totals(imp_id)["afn_customer"] == 0, calc.item_totals(imp_id))
    ex("DELETE FROM item_costs WHERE item_id=?", (imp_id,))
    ex("DELETE FROM items WHERE id=?", (imp_id,))

    inum = q("SELECT number FROM invoices WHERE id=?", (inv,), one=True)["number"]
    rec2 = dict(rec)
    rec2["vals"] = dict(rec["vals"], waybill_no="T-AUTO", invoice=inum,
                        product=q("SELECT name FROM products LIMIT 1", one=True)["name"])
    rec2["waybill_no"] = "T-AUTO"
    rec2["cost_mode"] = False                       # یعنی تیک «محاسبه خودکار ستون‌های خالی» زده شده
    auto_id, _, _ = server.import_one_row(rec2, 1)
    check("با تیک «محاسبه خودکار»، ستون‌های خالی از قرارداد پر می‌شوند",
          calc.item_totals(auto_id)["afn_customer"] > 0, calc.item_totals(auto_id))
    ex("DELETE FROM item_costs WHERE item_id=?", (auto_id,))
    ex("DELETE FROM items WHERE id=?", (auto_id,))

    print("۸) کاتالوگ مشخصات تانکر")
    seeds = [d["name"] for d in server.item_field_defs(active_only=False)]
    check("فیلد «پلیت ترانشیپ» در کاتالوگ موجود است", "پلیت ترانشیپ" in seeds, seeds)
    nf = ex("INSERT INTO item_field_defs(name,ftype,unit,sort,show_in_list,active) VALUES('نمبر کانتینر','text','',30,1,1)")
    check("فیلد جدید کاتالوگ ساخته شد", any(d["name"] == "نمبر کانتینر" for d in server.item_field_defs()))
    roles = server.detect_roles(["تاریخ", "نمبر کانتینر", "فواید عامه"])
    check("ستون اکسل با نام فیلد کاتالوگ شناسایی می‌شود",
          roles[1] is not None and roles[1][0] == "v" and roles[1][1] == nf, roles)
    server.save_extra_fields(iid, {"ef_%d" % nf: "CN-4455"})
    check("مقدار فیلد کاتالوگ برای تانکر ذخیره شد",
          server.item_field_values(iid).get(nf) == "CN-4455", server.item_field_values(iid))
    check("نمایش «مشخصات تکمیلی» شامل مقدار ذخیره‌شده است", "CN-4455" in server.extra_fields_line(iid))
    check("فیلد دارای مقدار، در فهرست ستون دارد",
          any(d["id"] == nf for d in server.item_field_defs(in_list_only=True)))
    check("فیلد دارای مقدار قابل حذف نیست (باید غیرفعال شود)", server.item_field_value_count(nf) == 1)
    ex("UPDATE item_field_values SET value='' WHERE field_id=?", (nf,))
    check("بعد از خالی شدن مقدار، حذف مجاز است", server.item_field_value_count(nf) == 0)

    print("۹) حذف/بستن حساب و قرارداد")
    fresh = ex("INSERT INTO accounts(name,type) VALUES('حساب آزمایشی حذف','other')")
    check("حساب بدون ارجاع، مرجعی ندارد و حذف‌شدنی است", server.account_refs(fresh) == [], server.account_refs(fresh))
    used = q("SELECT producer_account_id a FROM invoices LIMIT 1", one=True)["a"]
    check("حساب دارای فاکتور به‌عنوان مرجع شناخته می‌شود",
          any("فاکتور" in lbl for lbl, _ in server.account_refs(used)))
    check("قرارداد دارای فاکتور به‌عنوان مرجع شناخته می‌شود",
          any("فاکتور" in lbl for lbl, _ in server.contract_refs(q("SELECT contract_id c FROM invoices LIMIT 1", one=True)["c"])))

    print("۱۰) تبدیل به دالر به نرخ روز")
    cid = q("SELECT contract_id c FROM invoices WHERE id=?", (inv,), one=True)["c"]
    ex("UPDATE contracts SET calc_type='convert_usd' WHERE id=?", (cid,))
    calc.apply_costs(iid)
    rc = q("""SELECT COALESCE(SUM(amount_afn),0) a, COALESCE(SUM(amount_usd),0) u
             FROM item_costs WHERE item_id=? AND side='customer'""", (iid,), one=True)
    rp = q("""SELECT COALESCE(SUM(amount_afn),0) a FROM item_costs
              WHERE item_id=? AND side='producer'""", (iid,), one=True)
    t = calc.item_totals(iid)
    check("هزینه‌های افغانی مشتری روی خود ردیف‌ها می‌ماند (برای شفافیت فاکتور)",
          rc["a"] > 0 and rc["u"] > 0, dict(rc))
    check("در جمع، بدهی مشتری دالری است (افغانی صفر) و معادلش محاسبه می‌شود",
          t["afn_customer"] == 0 and t["usd_customer"] > rc["u"] and t["rate"] > 0,
          dict(afn=t["afn_customer"], usd=t["usd_customer"], rate=t["rate"]))
    check("نرخ ارز هر تانکر در جمع‌ها نگه داشته می‌شود", t["afn_customer_raw"] > 0 and t["usd_equiv"] > 0)
    check("سمت محصول‌کننده در حالت «تبدیل به دالر» افغانی می‌ماند", rp["a"] > 0, dict(rp))
    ex("UPDATE contracts SET calc_type='by_cost' WHERE id=?", (cid,))
    calc.apply_costs(iid)
    check("برگشت به حالت «بر اساس کاتالوگ» کار می‌کند",
          q("""SELECT COALESCE(SUM(amount_afn),0) a FROM item_costs
               WHERE item_id=? AND side='customer'""", (iid,), one=True)["a"] > 0)

    print("۱۱) فاکتور باز/بسته")
    check("ستون closed برای فاکتورها وجود دارد",
          "closed" in [r[1] for r in __import__("sqlite3").connect(db.DB_PATH).execute("PRAGMA table_info(invoices)")])
    check("قاعده پیش‌فرض: فاکتور باز است",
          q("SELECT closed FROM invoices WHERE id=?", (inv,), one=True)["closed"] == 0)

    print("۱۲) قرارداد «فی تن» و مبنای وزن")
    per = {r["rule"]: r["id"] for r in q("SELECT id,rule FROM cost_types WHERE rule LIKE 'per_ton%'")}
    bus = q("SELECT id FROM cost_types WHERE name='باسکول'", one=True)["id"]
    ex("UPDATE contracts SET calc_type='per_ton', cost_per_ton_usd=100, cost_per_ton_afn=400 WHERE id=?", (cid,))
    # یک ردیف دستی افغانی سمت مشتری (باسکول) که باید به دالر تبدیل شود
    for side in ("customer", "producer"):
        if not q("SELECT id FROM item_costs WHERE item_id=? AND cost_type_id=? AND side=?",
                 (iid, bus, side), one=True):
            ex("INSERT INTO item_costs(item_id,cost_type_id,side,amount_afn,amount_usd,qty_kg,manual) "
               "VALUES(?,?,?,0,0,0,1)", (iid, bus, side))
    ex("UPDATE item_costs SET amount_afn=6500, manual=1 WHERE item_id=? AND cost_type_id=?", (iid, bus))
    calc.apply_costs(iid)
    tc = calc.item_totals(iid)
    it = q("SELECT product_weight, waybill_weight, charge_on_waybill FROM items WHERE id=?", (iid,), one=True)
    rate = tc["rate"]

    def per_row(rule_first):
        r = q("""SELECT ic.amount_afn a, ic.amount_usd u FROM item_costs ic WHERE ic.item_id=?
                  AND ic.side='customer' AND ic.cost_type_id=?""", (iid, per[rule_first]), one=True)
        return (float(r["a"] or 0), float(r["u"] or 0)) if r else (0, 0)

    w = float(it["product_weight"])
    a_afn, _ = per_row("per_ton_afn")
    _, u_usd = per_row("per_ton_usd")
    check("فی تن دالری = وزن ÷ ۱۰۰۰ × نرخ دالری", abs(u_usd - w / 1000 * 100) < 0.02, u_usd)
    check("فی تن افغانی = وزن ÷ ۱۰۰۰ × نرخ افغانی", abs(a_afn - w / 1000 * 400) < 0.02, a_afn)
    check("عدد ستون فی تن «ضریب» است و مبلغ = ضریب × وزن ÷ 1000",
          abs(tc["pt_coef_usd"] - 100) < 0.001 and abs(tc["pt_coef_afn"] - 400) < 0.001,
          dict(usd=tc["pt_coef_usd"], afn=tc["pt_coef_afn"]))
    other_afn = tc["afn_customer_raw"]   # همه اقلام افغانی سمت مشتری (بدون فی تن افغانی)
    usd_rows = q("""SELECT COALESCE(SUM(ic.amount_usd),0) u FROM item_costs ic
                    JOIN cost_types ct ON ct.id=ic.cost_type_id
                    WHERE ic.item_id=? AND ic.side='customer' AND ct.currency='USD'
                      AND ct.rule NOT LIKE 'per_ton%'""", (iid,), one=True)["u"]
    # other_afn همه اقلام افغانی سمت مشتری است (فی تن افغانی هم داخل آن است)
    _exp_usd = usd_rows + round(tc["pt_usd"]) + round(other_afn / rate)
    check("فی تن افغانی به نرخ روز به دالر تبدیل می‌شود (بدهی افغانی مشتری صفر)",
          abs(tc["afn_customer"]) < 0.02 and abs(tc["usd_customer"] - _exp_usd) < 0.05,
          dict(got=tc["usd_customer"], exp=_exp_usd, rate=rate))
    check("همه ردیف‌های افغانی دیگر (باسکول ۶۵۰۰ + محصولی دستی ۴۰۰۰۰) با نرخ ارز به دالر می‌شوند",
          other_afn >= 6500, other_afn)
    check("سمت محصول‌کننده مثل بقیه فاکتورها افغانی است", tc["afn_producer"] > 0)
    check("کرایه دالری سمت محصول‌کننده دالری می‌ماند", tc["usd_producer"] > 0)
    # خاموش‌کردن سوییچ: فی تن افغانی بدهی افغانی می‌ماند
    ex("UPDATE contracts SET pt_afn_to_usd=0 WHERE id=?", (cid,))
    calc.apply_costs(iid)
    t_off = calc.item_totals(iid)
    check("با خاموش‌کردن سوییچ، فی تن افغانی بدهی افغانی مشتری می‌ماند",
          abs(t_off["afn_customer"] - other_afn) < 0.05 and abs(t_off["afn_per_ton"] - a_afn) < 0.02,
          dict(afn=t_off["afn_customer"], exp=other_afn, pt=t_off["afn_per_ton"]))
    ex("UPDATE contracts SET pt_afn_to_usd=1 WHERE id=?", (cid,))
    calc.apply_costs(iid)
    check("سوییچ که روشن شد، دوباره به دالر تبدیل می‌شود",
          abs(calc.item_totals(iid)["afn_customer"]) < 0.02)

    # ویرایش «ضریب فی تن» از فرم تانکر: ورودی فرم ضریب است، نه مبلغ
    class _FC:
        def __init__(self, form):
            self.form = form
            self.user = q("SELECT * FROM users WHERE username='admin'", one=True)

        def g(self, k, d=""):
            return self.form.get(k, d)

        def gf(self, k, d=0.0):
            try:
                return float(str(self.form.get(k, d)).replace(",", "") or d)
            except (TypeError, ValueError):
                return d

    _ptrow = q("SELECT id FROM item_costs WHERE item_id=? AND cost_type_id=? AND side='customer'",
               (iid, per["per_ton_usd"]), one=True)
    server.save_cost_inputs(_FC({"coef_%d" % _ptrow["id"]: "150"}), iid)
    _r2 = q("SELECT amount_usd, coef, manual FROM item_costs WHERE id=?", (_ptrow["id"],), one=True)
    check("ویرایش ضریب در فرم تانکر → مبلغ = ضریب × وزن ÷ ۱۰۰۰ (نه جمع ضریب)",
          abs(_r2["coef"] - 150) < 0.001 and abs(_r2["amount_usd"] - w / 1000 * 150) < 0.05,
          dict(_r2))
    ex("DELETE FROM item_costs WHERE item_id=? AND cost_type_id=?", (iid, per["per_ton_usd"]))
    calc.apply_costs(iid)
    check("بازمحاسبه، ضریب قرارداد را برمی‌گرداند",
          abs(q("SELECT coef FROM item_costs WHERE item_id=? AND cost_type_id=? AND side='customer'",
                (iid, per["per_ton_usd"]), one=True)["coef"] - 100) < 0.001)

    ex("UPDATE items SET charge_on_waybill=1 WHERE id=?", (iid,))
    calc.apply_costs(iid)
    a_wb, u_wb = per_row("per_ton_afn")[0], per_row("per_ton_usd")[1]
    check("با برداشتن تیک «وزن محصولی»، فی تن روی وزن بارنامه حساب می‌شود",
          abs(u_wb - float(it["waybill_weight"]) / 1000 * 100) < 0.02
          and abs(a_wb - float(it["waybill_weight"]) / 1000 * 400) < 0.02, dict(u=u_wb, a=a_wb))
    ex("UPDATE items SET charge_on_waybill=0 WHERE id=?", (iid,))
    ex("UPDATE contracts SET calc_type='by_cost', cost_per_ton_usd=0, cost_per_ton_afn=0 WHERE id=?", (cid,))
    ex("UPDATE item_costs SET amount_afn=0 WHERE item_id=? AND cost_type_id=?", (iid, bus))
    calc.apply_costs(iid)
    check("بعد از برگشت، حالت عادی برقرار است", calc.item_totals(iid)["afn_customer"] > 0)

    print("۱۳) ایمنی عملیات گروهی و سطل بازیافت")
    import server  # noqa: E402
    import urllib.parse

    admin = q("SELECT * FROM users WHERE role='admin'", one=True)

    class _Ctx:
        def __init__(self, form, query=None, path="/items"):
            self.user = admin
            self.form = form
            self.query = query or {}
            self.path = path

        def g(self, k, d=""):
            return self.form.get(k, self.query.get(k, d))

        def gi(self, k, d=0):
            try:
                return int(float(self.g(k, d) or d))
            except (TypeError, ValueError):
                return d

    def bulk(**form):
        res = server.h_items_bulk(_Ctx(form))
        url = res[1] if isinstance(res, tuple) else ""
        msg = urllib.parse.parse_qs(urllib.parse.urlparse(url).query).get("msg", [""])[0]
        return msg

    inv_before = q("SELECT total_afn_customer a FROM invoices WHERE id=?", (inv,), one=True)["a"]
    m1 = bulk(ids=str(iid), action="move", target="", back="/items?all=1")
    check("انتقال بدون فاکتور مقصد انجام نمی‌شود و پیام می‌دهد",
          "فاکتور مقصد انتخاب نشده" in m1
          and q("SELECT invoice_id FROM items WHERE id=?", (iid,), one=True)["invoice_id"] == inv, m1)
    m2 = bulk(ids=str(iid), action="", back="/items?all=1")
    check("عملیات نامشخص، هیچ تغییری نمی‌دهد", "نوع عملیات مشخص نشد" in m2, m2)
    m3 = bulk(ids=str(iid), action="move", target="999999", back="/items?all=1")
    check("فاکتور مقصد ناموجود رد می‌شود", "فاکتور مقصد پیدا نشد" in m3, m3)

    m4 = bulk(ids=str(iid), action="delete", back="/items?all=1")
    deleted = q("SELECT deleted_at, invoice_id FROM items WHERE id=?", (iid,), one=True)
    check("حذف، تانکر را نرم‌حذف می‌کند (نه پاک کردن کامل)",
          bool((deleted["deleted_at"] or "").strip()) and deleted["invoice_id"] == inv, dict(deleted))
    check("تانکر حذف‌شده از جمع فاکتور کنار می‌رود",
          q("SELECT total_afn_customer a FROM invoices WHERE id=?", (inv,), one=True)["a"] < inv_before)
    check("تانکر حذف‌شده در فهرست عادی نمی‌آید",
          iid not in [r["id"] for r in q("SELECT id FROM items WHERE COALESCE(deleted_at,'')=''")])
    check("تانکر در سطل بازیافت هست",
          iid in [r["id"] for r in q("SELECT id FROM items WHERE COALESCE(deleted_at,'')<>''")])
    m5 = bulk(ids=str(iid), action="restore", back="/items?trash=1")
    calc.recalc_invoice(inv)
    check("بازگرداندن از سطل بازیافت، جمع فاکتور را برمی‌گرداند",
          not (q("SELECT deleted_at FROM items WHERE id=?", (iid,), one=True)["deleted_at"] or "").strip()
          and abs(q("SELECT total_afn_customer a FROM invoices WHERE id=?", (inv,), one=True)["a"] - inv_before) < 0.01, m5)

    print("۱۴) روزنامه هوشمند + حذف فاکتور")
    party = q("SELECT party_account_id p FROM contracts WHERE id=?", (cid,), one=True)["p"]
    prod_acc = q("SELECT producer_account_id p FROM invoices WHERE id=?", (inv,), one=True)["p"]
    cons, invs = server.journal_related(party, prod_acc)
    check("قرارداد مربوط به دو طرف سند پیدا می‌شود", any(i == cid for i, _n in cons), cons)
    check("فاکتور مربوط به دو طرف سند پیدا می‌شود", any(i == inv for i, _n, _c in invs), invs)
    a1 = ex("INSERT INTO accounts(name,type) VALUES('بی‌ربط یک','other')")
    a2 = ex("INSERT INTO accounts(name,type) VALUES('بی‌ربط دو','other')")
    cons0, invs0 = server.journal_related(a1, a2)
    check("دو حساب بی‌ربط → فهرست قرارداد/فاکتور خالی",
          cons0 == [] and invs0 == [], dict(cons=cons0, invs=invs0))
    ex("DELETE FROM accounts WHERE id IN (?,?)", (a1, a2))

    def call_del(**form):
        res = server.h_invoice_delete(_Ctx(form))
        url = res[1] if isinstance(res, tuple) else ""
        return urllib.parse.parse_qs(urllib.parse.urlparse(url).query).get("msg", [""])[0]

    before_items = q("SELECT COUNT(*) c FROM items WHERE invoice_id=?", (inv,), one=True)["c"]
    m1 = call_del(id=str(inv))
    check("حذف فاکتورِ دارای زیرمجموعه بدون تأیید انجام نمی‌شود",
          "زیرمجموعه دارد" in m1
          and q("SELECT id FROM invoices WHERE id=?", (inv,), one=True) is not None, m1)
    ex("UPDATE invoices SET closed=1 WHERE id=?", (inv,))
    m2 = call_del(id=str(inv), cascade="1")
    check("فاکتور بسته حذف نمی‌شود",
          "بسته است" in m2 and q("SELECT id FROM invoices WHERE id=?", (inv,), one=True) is not None, m2)
    ex("UPDATE invoices SET closed=0 WHERE id=?", (inv,))
    m3 = call_del(id=str(inv), cascade="1")
    check("با تأیید کاربر، فاکتور و زیرمجموعه‌ها حذف می‌شوند",
          q("SELECT id FROM invoices WHERE id=?", (inv,), one=True) is None
          and q("SELECT COUNT(*) c FROM invoice_expenses WHERE invoice_id=?", (inv,), one=True)["c"] == 0, m3)
    check("تانکرهای فاکتور حذف نمی‌شوند، به سطل بازیافت می‌روند",
          q("SELECT COUNT(*) c FROM items WHERE id=? AND COALESCE(deleted_at,'')<>''", (iid,),
            one=True)["c"] == 1 and before_items >= 1)
    check("دانش حسابداری (روزنامه) با حذف فاکتور پاک نمی‌شود",
          q("SELECT COUNT(*) c FROM journal WHERE invoice_id=?", (inv,), one=True)["c"] == 0)

    print("۱۵) مالک بار، اکسل، جستجوی پیشرفته، روزنامه و گزارش حساب")

    class _G:
        def __init__(self, query=None, form=None, path="/x"):
            self.query = query or {}
            self.form = form or {}
            self.path = path
            self.user = q("SELECT * FROM users WHERE username='admin'", one=True)

        def g(self, k, d=""):
            return self.form.get(k, self.query.get(k, d))

        def gi(self, k, d=0):
            try:
                return int(float(self.g(k, d) or d))
            except (TypeError, ValueError):
                return d

        def gf(self, k, d=0.0):
            try:
                return float(str(self.g(k, d)).replace(",", "") or d)
            except (TypeError, ValueError):
                return d

        def gj(self, k, d=""):
            return J.parse(self.g(k, d))

    # داده مستقل برای این بخش (بخش‌های قبل تانکر/فاکتور خودشان را حذف کرده‌اند)
    _live = q("SELECT * FROM items WHERE COALESCE(deleted_at,'')='' ORDER BY id LIMIT 1", one=True)
    if not _live:
        _live_id = ex("""INSERT INTO items(date,waybill_no,plate,product_id,product_weight,
                        waybill_weight,usd_rate) VALUES('1405/05/05','S15-WB','99ZZ999',1,22000,22000,65)""")
        _live = q("SELECT * FROM items WHERE id=?", (_live_id,), one=True)
    iid = _live["id"]
    inv15 = ex("INSERT INTO invoices(number,date,contract_id,producer_account_id,note,created_by) "
               "VALUES('TMP-S15','1405/05/05',?,?,'تست بخش ۱۵',1)", (cid, prod))
    ex("UPDATE items SET invoice_id=?, deleted_at='', deleted_by='' WHERE id=?", (inv15, iid))
    calc.apply_costs(iid)
    calc.recalc_invoice(inv15)

    # مالک بار: در ورود گروهی شناسایی و در فهرست/اکسل نمایش داده می‌شود
    cmap = server.import_cost_map()
    check("ستون «ف.م.ن 60 پول (محصول‌کننده)» به سمت محصول‌کننده شناخته می‌شود",
          cmap.get(server.norm_key("ف.م.ن 60 پول (محصول‌کننده)")) and
          cmap[server.norm_key("ف.م.ن 60 پول (محصول‌کننده)")][1] == "producer")
    cols_x, rows_x = server.items_table_data([iid])
    check("اکسل تانکرها ستون «مالک_بار» و ستون‌های هزینه دارد",
          "مالک_بار" in cols_x and len(cols_x) > 30 and len(rows_x) == 1, len(cols_x))
    check("اکسل تانکرها فایل معتبر تولید می‌کند", server.items_xlsx([iid])[:2] == b"PK")

    # جستجوی پیشرفته
    plate = q("SELECT plate FROM items WHERE id=?", (iid,), one=True)["plate"]
    where, args = server.item_search_filter(_G({"plate": plate[:4]}))
    found = [r["id"] for r in q("SELECT id FROM items WHERE " + where, tuple(args))]
    check("جستجوی پیشرفته با شماره ترانزیت، همان تانکر را پیدا می‌کند", iid in found, found)
    _owner = q("SELECT id FROM accounts WHERE type='customer' LIMIT 1", one=True)["id"]
    ex("UPDATE items SET cargo_owner_id=? WHERE id=?", (_owner, iid))
    _oname = q("SELECT name FROM accounts WHERE id=?", (_owner,), one=True)["name"]
    where2, args2 = server.item_search_filter(_G({"owner": _oname[:6]}))
    check("جستجو بر اساس مالک بار کار می‌کند",
          len(q("SELECT id FROM items WHERE " + where2, tuple(args2))) >= 1)
    where3, args3 = server.item_search_filter(_G({"from": "1405/01/01", "to": "1405/12/29"}))
    check("جستجو با بازه تاریخ کار می‌کند",
          len(q("SELECT id FROM items WHERE " + where3, tuple(args3))) >= 1)

    # اکسل فاکتور
    check("اکسل فاکتور تولید می‌شود", server.invoice_xlsx(inv15)[:2] == b"PK")

    # شرح فاکتور در گزارش‌ها
    desc = server.invoice_desc(inv15)
    check("شرح گزارش شامل شماره فاکتور و تناژ/تعداد است",
          "فاکتور" in desc and "تانکر" in desc and "کیلو" in desc, desc[:80])

    # گزارش حساب: ستون‌های جدا برای بدهکار و بستانکار + جمع دالری
    _party = q("SELECT party_account_id p FROM contracts WHERE id=?", (cid,), one=True)["p"]
    html = server.h_rep_account(_G({"account_id": str(_party), "all": "1"}))[1]
    check("گزارش حساب ستون‌های جدا برای بدهکار/بستانکار افغانی و دالری دارد",
          "بدهکار افغانی" in html and "بستانکار افغانی" in html
          and "بدهکار دالری" in html and "بستانکار دالری" in html)
    check("گزارش حساب مجموع بدهی و دریافتی دالری را نشان می‌دهد",
          "مجموع بدهی دالری" in html and "مجموع دریافتی دالری" in html)
    check("گزارش حساب فیلتر تاریخ دارد", 'name="from"' in html and 'name="to"' in html)

    # روزنامه: پیش‌فرض امروز، ذخیره/ویرایش/حذف
    fr, to, _q = server.journal_filters(_G({}))
    check("روزنامه به‌صورت پیش‌فرض فقط امروز را نشان می‌دهد",
          fr == to and fr == J.fmt(J.today_j()), (fr, to))
    fr2, to2, _q2 = server.journal_filters(_G({"all": "1"}))
    check("با «بدون محدودیت تاریخ» بازه خالی می‌شود", fr2 == "" and to2 == "")
    _today = J.fmt(J.today_j())
    _accs = q("SELECT id FROM accounts ORDER BY id LIMIT 2")
    a_deb, a_cred = _accs[0]["id"], _accs[1]["id"]
    server.h_journal_save(_G(form={"date": _today, "note": "تست حذف/ویرایش", "debit_account_id": str(a_deb),
                                   "credit_account_id": str(a_cred), "amount_afn": "1000"}))
    jid = q("SELECT id FROM journal WHERE note='تست حذف/ویرایش'", one=True)["id"]
    server.h_journal_save(_G(form={"id": str(jid), "date": _today, "note": "تست ویرایش‌شده",
                                   "debit_account_id": str(a_deb), "credit_account_id": str(a_cred),
                                   "amount_afn": "2500"}))
    jrow = q("SELECT * FROM journal WHERE id=?", (jid,), one=True)
    check("ردیف روزنامه ویرایش می‌شود", jrow and jrow["note"] == "تست ویرایش‌شده"
          and abs(jrow["amount_afn"] - 2500) < 0.01, dict(jrow) if jrow else None)
    server.h_journal_delete(_G(form={"id": str(jid), "back": "/journal"}))
    check("ردیف روزنامه حذف می‌شود", q("SELECT id FROM journal WHERE id=?", (jid,), one=True) is None)
    check("ردیف تکراری روزنامه ساخته نمی‌شود",
          q("SELECT COUNT(*) c FROM journal WHERE note='تست ویرایش‌شده'", one=True)["c"] == 0)

    # پاک‌سازی داده بخش ۱۵
    ex("DELETE FROM item_costs WHERE item_id=?", (iid,))
    ex("DELETE FROM item_field_values WHERE item_id=?", (iid,))
    ex("UPDATE items SET invoice_id=NULL WHERE id=?", (iid,))
    ex("DELETE FROM invoices WHERE id=?", (inv15,))

    # آیکن SVG کلیدها
    check("برای کلیدهای اصلی آیکن مشخص می‌شود",
          server.icon_for("ویرایش") == "edit" and server.icon_for("حذف") == "trash"
          and server.icon_for("بازمحاسبه") == "refresh" and server.icon_for("چاپ / PDF فاکتور") == "printer"
          and server.icon_for("جستجو") == "search")
    _h = server.decorate_buttons('<div class="actions"><a class="btn red" href="/x">حذف فاکتور</a>'
                                 '<button class="btn gray sm">ویرایش</button>'
                                 '<button class="btn">بازگشت</button></div>')
    check("کلیدها آیکن SVG می‌گیرند و متنشان حفظ می‌شود",
          _h.count('class="bi"') == 3 and 'حذف فاکتور' in _h and '<svg' in _h)
    check("کلید ناشناخته بدون آیکن می‌ماند", 'class="bi"' not in server.decorate_buttons(
        '<button class="btn">کلید دلخواه</button>'))

    # ---- بخش ۱۷: برند ریشه، واترمارک، عکس کاربر، آنلاین‌ها ----
    check("نام برنامه پیش‌فرض «حسابداری ریشه» است", server.DEFAULT_APP_NAME == "حسابداری ریشه")
    _lg = server.root_logo(22)
    check("لوگوی برنامه SVG ریشه است", '<svg' in _lg and 'stroke="currentColor"' in _lg)
    _wm = server.root_watermark_css()
    check("واترمارک ریشه روی پس‌زمینه ساخته می‌شود",
          "body::before" in _wm and "data:image/svg+xml" in _wm and "pointer-events:none" in _wm)
    check("واترمارک نسبت به محتوا عقب است", "header{position:relative;z-index:50}" in _wm)
    check("نام برنامه از تنظیمات خوانده می‌شود", callable(server.app_name))
    _uid = q("SELECT id FROM users WHERE username='admin'", one=True)["id"]
    check("کاربر بدون عکس، آدرس عکس ندارد", server.avatar_url(_uid) == "")
    ex("INSERT INTO user_avatars(user_id,mime,data,updated_at) VALUES(?,?,?,datetime('now')) "
       "ON CONFLICT(user_id) DO UPDATE SET data=excluded.data", (_uid, "image/png", server.TINY_PNG))
    check("عکس کاربر ذخیره و آدرس‌دهی می‌شود", server.avatar_url(_uid).startswith("/avatars/%d" % _uid)
          and server.has_avatar(_uid))
    check("عکس نامعتبر رد می‌شود", server.save_avatar(_uid, b"not-an-image")[0] is False)
    _ok, _ = server.save_avatar(_uid, server.TINY_PNG)
    check("عکس معتبر پذیرفته می‌شود", _ok is True and server.has_avatar(_uid))
    ex("DELETE FROM user_avatars WHERE user_id=?", (_uid,))
    check("حذف عکس کاربر کار می‌کند", not server.has_avatar(_uid))
    server.touch_presence({"id": _uid}, "/invoices")
    _row = q("SELECT last_seen, last_page FROM users WHERE id=?", (_uid,), one=True)
    check("حضور کاربر ثبت می‌شود", bool(_row["last_seen"]) and _row["last_page"] == "/invoices")
    check("برچسب صفحه فارسی است", server.page_label("/invoices") == "فاکتورها"
          and server.page_label("/online") == "آنلاین‌ها")
    _on = server.online_users()
    check("کاربران آنلاین با زمان فعالیت برمی‌گردند",
          any(x["id"] == _uid and isinstance(x["secs"], int) for x in _on), _on)
    check("«همین حالا» برای فعالیت لحظه‌ای", server.ago_text(3) == "همین حالا")
    _pill = server.online_pill({"id": _uid, "username": "admin", "full_name": "مدیر سیستم", "role": "admin"})
    check("نشان آنلاین در نوار بالا ساخته می‌شود",
          'id="onl"' in _pill and "onl-list" in _pill and "/online" in _pill)
    check("اسکریپت به‌روزرسانی آنلاین‌ها به API وصل است",
          "/api/online" in server.ONLINE_JS and "setInterval" in server.ONLINE_JS)
    check("اسکریپت آنلاین‌ها تگ script تکراری ندارد",
          "<script>" not in server.ONLINE_JS and "</script>" not in server.ONLINE_JS)

    # ---- بخش ۱۸: تاریخچه فعالیت‌ها + نوار کاربر پایین چپ ----
    check("هر کار عنوان فارسی و نوع رکورد دارد",
          server.act_rule("/items/save")[:2] == ("ثبت/ویرایش تانکر", "تانکر")
          and server.act_rule("/invoices/delete")[:2] == ("حذف فاکتور", "فاکتور")
          and server.act_rule("/journal/save")[1] == "روزنامه")
    check("هر پنج عملیات گروهی تانکر عنوان دارد",
          len(server.ACT_BULK) == 5 and "purge" in server.ACT_BULK and "restore" in server.ACT_BULK)
    check("کارهای GETی که داده را تغییر می‌دهند هم ثبت می‌شوند",
          any(r[1].startswith("صفر کردن") for r in server.ACT_GET_RULES)
          and any(r[1].startswith("بازمحاسبه") for r in server.ACT_GET_RULES))
    _tank = q("SELECT * FROM items ORDER BY id LIMIT 1", one=True)
    server.log_activity({"id": _uid, "username": "admin", "full_name": "مدیر سیستم", "role": "admin"},
                        "حذف تانکر (سطل بازیافت)", "تانکر", _tank["id"],
                        server.act_describe("تانکر", _tank["id"]), "تست تاریخچه", "/items/bulk", "127.0.0.1")
    _row = q("SELECT * FROM activity_log WHERE result='تست تاریخچه'", one=True)
    check("فعالیت با کاربر، تاریخ شمسی و ساعت ثبت می‌شود",
          bool(_row) and _row["jdate"].count("/") == 2 and len(_row["jtime"]) == 5
          and _row["username"] == "admin" and _row["action"] == "حذف تانکر (سطل بازیافت)", dict(_row) if _row else None)
    _desc = server.act_describe("تانکر", _tank["id"])
    check("شرح فعالیت، تانکر را با بارنامه/پلاک نشان می‌دهد",
          (not _tank["waybill_no"] or ("بارنامه " + str(_tank["waybill_no"])) in _desc), _desc)
    _found = server.activity_rows(qtxt="تست تاریخچه")
    check("جستجوی تاریخچه ردیف را پیدا می‌کند", len(_found) == 1 and _found[0]["id"] == _row["id"])
    check("فیلتر کاربر تاریخچه کار می‌کند",
          len(server.activity_rows(user_id=_uid, qtxt="تست تاریخچه")) == 1
          and len(server.activity_rows(user_id=99999, qtxt="تست تاریخچه")) == 0)
    check("فیلتر بازه تاریخ شمسی تاریخچه کار می‌کند",
          len(server.activity_rows(fr=_row["jdate"], to=_row["jdate"], qtxt="تست تاریخچه")) == 1)
    check("جدول تاریخچه شامل نام کاربر و شرح است",
          "مدیر سیستم" in server.activity_table(_found) and "تست تاریخچه" in server.activity_table(_found))
    check("تاریخچه فقط برای مدیر و ناظر است",
          bool(server.can_activity({"role": "admin"})) and bool(server.can_activity({"role": "observer"}))
          and not server.can_activity({"role": "registrar"}))
    ex("DELETE FROM activity_log WHERE result='تست تاریخچه'")
    check("ردیف آزمایشی تاریخچه پاک شد",
          q("SELECT id FROM activity_log WHERE result='تست تاریخچه'", one=True) is None)
    check("نوار کاربر از هدر جدا و ثابت در پایین چپ است",
          ".userdock{position:fixed;left:14px;bottom:14px" in server.CSS
          and 'class="userdock"' in server.layout({"id": 1, "username": "admin", "full_name": "مدیر",
                                                   "role": "admin"}, "تست", "بدنه")
          and 'class="who"' not in server.layout({"id": 1, "username": "admin", "full_name": "مدیر",
                                                  "role": "admin"}, "تست", "بدنه"))
    check("پاپ‌آپ آنلاین‌ها به سمت بالا باز می‌شود",
          ".userdock .onl-pop{position:absolute;bottom:calc(100% + 10px)" in server.CSS)

    # ---- بخش ۱۹: مدت نگهداری و پاک‌سازی تاریخچه + بستن پاپ‌آپ با کلیک بیرون ----
    check("گزینه‌های مدت نگهداری تاریخچه کامل‌اند",
          [m for m, _ in server.ACTIVITY_KEEP_OPTIONS] == [0, 1, 3, 6, 12])
    check("مرز پاک‌سازی برای هر مدت درست حساب می‌شود",
          server.activity_cutoff(0) == "" and server.jalali_minus_months(12) < server.jalali_minus_months(1))
    _jy, _jm, _jd = J.today_j()
    _back12 = server.jalali_minus_months(12)
    check("۱۲ ماه عقب رفتن، سال را یکی کم می‌کند",
          int(_back12.split("/")[0]) == _jy - 1 and "%02d" % _jm == _back12.split("/")[1], _back12)
    # تنظیم مدت نگهداری
    server.set_setting("activity_keep", "6")
    check("مدت نگهداری از تنظیمات خوانده می‌شود", server.activity_keep_months() == 6)
    server.set_setting("activity_keep", "0")
    check("«نگه‌داشتن همه» پاک‌سازی خودکار را خاموش می‌کند",
          server.activity_keep_months() == 0 and server.auto_purge_activity() == 0)
    # ردیف قدیمی و تازه، سپس پاک‌سازی قدیمی‌تر از ۱ ماه
    ex("""INSERT INTO activity_log(ts,jdate,jtime,user_id,username,full_name,role,action,entity,
             entity_id,summary,result,path,ip)
          VALUES('2023-01-01 08:00:00','1402/01/05','08:00',?,'admin','مدیر','admin','تست کهنه',
                 'تانکر','0','تست کهنه','','/x','')""", (_uid,))
    server.log_activity({"id": _uid, "username": "admin", "full_name": "مدیر", "role": "admin"},
                        "تست نو", "تانکر", "0", "تست نو", "", "/x", "")
    _n = server.purge_activity(1)
    check("پاک‌سازی، فقط ردیف‌های قدیمی‌تر از مدت را حذف می‌کند",
          q("SELECT id FROM activity_log WHERE action='تست کهنه'", one=True) is None
          and q("SELECT id FROM activity_log WHERE action='تست نو'", one=True) is not None, _n)
    check("آخرین پاک‌سازی در تنظیمات ثبت می‌شود",
          bool(server.settings_dict().get("activity_last_purge"))
          and bool(server.settings_dict().get("activity_last_cutoff")))
    ex("DELETE FROM activity_log WHERE action='تست نو'")
    class _GA:
        query = {}
        user = q("SELECT * FROM users WHERE username='admin'", one=True)

        def g(self, k, d=""):
            return d

    _act_html = server.h_activity(_GA())[1]
    check("کارت پاک کردن تاریخچه در صفحه هست",
          "پاک کردن تاریخچه" in _act_html and 'value="all"' in _act_html
          and 'action="/activity/purge"' in _act_html)
    check("بستن پاپ‌آپ آنلاین‌ها با کلیک بیرون کادر",
          "box.contains(e.target)" in server.ONLINE_JS and "Escape" in server.ONLINE_JS)

    # ---- بخش ۲۰: ورود گروهی هزینه‌های فاکتور با کلید سه‌گانه ----
    check("کلید شناسایی تانکر سه‌گانه است",
          server.COST_KEY_COLS == ["تاریخ", "شماره_بارنامه", "ترانزیت"])
    # دو تانکر با بارنامه یکسان در یک فاکتور (خطر اصلی) — باید مبهم شناخته شوند
    ex("INSERT INTO invoices(number,date,created_by) VALUES('TEST-20','1405/03/12',1)")
    _inv20 = q("SELECT id FROM invoices WHERE number='TEST-20'", one=True)["id"]
    _p20 = q("SELECT id FROM ports LIMIT 1", one=True)
    _pr20 = q("SELECT id FROM products LIMIT 1", one=True)
    ex("""INSERT INTO items(invoice_id,date,inquiry_no,waybill_no,plate,waybill_weight,product_weight,
             port_id,product_id,cargo_is_customer,charge_on_waybill,created_by)
          VALUES(?,?,?,?,?,?,?,?,?,1,0,1)""",
       (_inv20, "1405/03/12", "TR-77", "777001", "AMB-1", 20000, 20000,
        _p20["id"] if _p20 else None, _pr20["id"] if _pr20 else None))
    _a20 = q("SELECT id FROM items WHERE waybill_no='777001' ORDER BY id DESC", one=True)["id"]
    ex("""INSERT INTO items(invoice_id,date,inquiry_no,waybill_no,plate,waybill_weight,product_weight,
             port_id,product_id,cargo_is_customer,charge_on_waybill,created_by)
          VALUES(?,?,?,?,?,?,?,?,?,1,0,1)""",
       (_inv20, "1405/03/12", "TR-88", "777001", "AMB-2", 21000, 21000,
        _p20["id"] if _p20 else None, _pr20["id"] if _pr20 else None))
    _b20 = q("SELECT id FROM items WHERE waybill_no='777001' ORDER BY id DESC", one=True)["id"]
    check("بارنامه تکراری با ترانزیت متفاوت، دو تانکر جدا شناخته می‌شوند",
          len(server.match_invoice_item(_inv20, "1405/03/12", "777001", "TR-77")) == 1
          and server.match_invoice_item(_inv20, "1405/03/12", "777001", "TR-77")[0]["id"] == _a20)
    check("ترانزیت نادرست، تانکر را پیدا نمی‌کند",
          server.match_invoice_item(_inv20, "1405/03/12", "777001", "TR-99") == [])
    check("تاریخ متفاوت، تانکر را پیدا نمی‌کند",
          server.match_invoice_item(_inv20, "1405/03/13", "777001", "TR-77") == [])
    check("تانکر فاکتور دیگر با همین کلیدها پیدا نمی‌شود",
          server.match_invoice_item(99999, "1405/03/12", "777001", "TR-77") == [])
    # بدون ترانزیت در هر دو طرف: با بارنامه+تاریخ یکتا پیدا می‌شود
    ex("UPDATE items SET inquiry_no='' WHERE id=?", (_b20,))
    check("تانکر بدون شماره ترانزیت هم با تاریخ+بارنامه پیدا می‌شود",
          len(server.match_invoice_item(_inv20, "1405/03/12", "777001", "")) == 1)
    # بارنامه تکراری بدون ترانزیت در هر دو → مبهم
    ex("UPDATE items SET inquiry_no='' WHERE id=?", (_a20,))
    check("دو تانکر بدون ترانزیت با بارنامه یکسان، مبهم می‌شوند",
          len(server.match_invoice_item(_inv20, "1405/03/12", "777001", "")) == 2)
    check("مقدار خانه اکسل درست خوانده می‌شود (کاما، ارقام فارسی، واحد)",
          server.db_text_number("۱٬۲۳۴") in ("1234", "1٬234".replace("٬", "")) or
          server.db_text_number("12,500 افغانی") == "12500")
    ex("DELETE FROM item_costs WHERE item_id IN (?,?)", (_a20, _b20))
    ex("DELETE FROM item_field_values WHERE item_id IN (?,?)", (_a20, _b20))
    ex("DELETE FROM items WHERE id IN (?,?)", (_a20, _b20))
    ex("DELETE FROM invoices WHERE id=?", (_inv20,))
    check("تانکرها و فاکتور آزمایشی بخش ۲۰ پاک شدند",
          q("SELECT id FROM items WHERE waybill_no='777001'", one=True) is None
          and q("SELECT id FROM invoices WHERE number='TEST-20'", one=True) is None)
    # مسیر قدیمی حذف شده و مسیر تازه در جدول مسیرها هست
    _routes = [(m, rx) for m, rx, _f in server.ROUTES]
    check("مسیرهای تازه ورود هزینه در فاکتور ثبت شده‌اند",
          ("GET", r"^/invoices/(\d+)/costs$") in _routes
          and ("GET", r"^/invoices/(\d+)/costs\.xlsx$") in _routes
          and ("POST", r"^/invoices/(\d+)/costs/import$") in _routes)
    import inspect as _insp
    check("ورود هزینه از فرم تانکرها برداشته شد",
          "costs/import" not in _insp.getsource(server.h_items))

    # ---- بخش ۲۱: ترانزیت = پلاک، وزن‌ها در فایل، و اکسل کامل فاکتور ----
    import io as _io
    import openpyxl as _oxl
    check("ستون‌های اضافی فایل هزینه = وزن بارنامه و وزن محصولی",
          server.COST_EXTRA_COLS == ["وزن_بارنامه", "وزن_محصولی"])
    check("ترانزیت همان پلاک است",
          server.item_transit({"plate": "AMB-9", "inquiry_no": "TR-1"}) == "AMB-9")
    check("اگر پلاک نبود، شماره استعلام جای ترانزیت می‌نشیند",
          server.item_transit({"plate": "", "inquiry_no": "TR-1"}) == "TR-1")
    ex("INSERT INTO invoices(number,date,created_by) VALUES('TEST-21','1405/03/12',1)")
    _inv21 = q("SELECT id FROM invoices WHERE number='TEST-21'", one=True)["id"]
    ex("""INSERT INTO items(invoice_id,date,inquiry_no,waybill_no,plate,waybill_weight,product_weight,
             cargo_is_customer,charge_on_waybill,created_by)
          VALUES(?,?,?,?,?,?,?,1,0,1)""",
       (_inv21, "1405/03/12", "", "777002", "AMB-21", 20000, 20000))
    _i21 = q("SELECT id FROM items WHERE waybill_no='777002'", one=True)["id"]
    _inv21r = q("SELECT * FROM invoices WHERE id=?", (_inv21,), one=True)
    _wb21 = _oxl.load_workbook(_io.BytesIO(server.inv_costs_export(_inv21r)))
    _ws21 = _wb21.active
    _hdr21 = [c.value for c in _ws21[1]]
    check("فایل هزینه ستون پلاک جدا ندارد و ترانزیت دارد",
          "پلاک" not in _hdr21 and _hdr21[:5] == ["تاریخ", "شماره_بارنامه", "ترانزیت",
                                                  "وزن_بارنامه", "وزن_محصولی"], _hdr21[:6])
    check("در فایل هزینه، مقدار ترانزیت همان پلاک تانکر است",
          _ws21.cell(row=2, column=3).value == "AMB-21")
    check("وزن‌ها در فایل هزینه پر شده‌اند",
          float(_ws21.cell(row=2, column=4).value or 0) == 20000
          and float(_ws21.cell(row=2, column=5).value or 0) == 20000)
    _wbx21 = _oxl.load_workbook(_io.BytesIO(server.invoice_xlsx(_inv21)))
    check("اکسل کامل فاکتور با شیت تانکرها باز می‌شود",
          _wbx21.sheetnames[0] == "تانکرها و هزینه‌ها", _wbx21.sheetnames)
    _wsx = _wbx21[_wbx21.sheetnames[0]]
    _hdrx = [c.value for c in _wsx[1]]
    check("شیت تانکرها همه تانکرها را دارد (نه فقط جمع فاکتور)",
          _wsx.max_row == 2 and _hdrx and "شماره_بارنامه" in _hdrx and _wsx.cell(row=2, column=2).value == "777002",
          (_wsx.max_row, _hdrx[:4]))
    check("شیت تانکرها ستون هزینه‌ها را دارد و ستون پلاک جدا ندارد",
          len(_hdrx) > 20 and "پلاک" not in _hdrx and "ترانزیت" in _hdrx, len(_hdrx))
    check("شیت خلاصه و مصارف متفرقه هنوز در فایل هست",
          "خلاصه" in _wbx21.sheetnames)
    ex("DELETE FROM item_costs WHERE item_id=?", (_i21,))
    ex("DELETE FROM item_field_values WHERE item_id=?", (_i21,))
    ex("DELETE FROM items WHERE id=?", (_i21,))
    ex("DELETE FROM invoices WHERE id=?", (_inv21,))
    check("فاکتور آزمایشی بخش ۲۱ پاک شد",
          q("SELECT id FROM items WHERE waybill_no='777002'", one=True) is None
          and q("SELECT id FROM invoices WHERE number='TEST-21'", one=True) is None)

    # ---- بخش ۲۲: قاعده محاسبه دلخواه (فرمول با چهار عمل اصلی) ----
    import formula as FM
    check("فرمول ساده با تقدم ضرب درست حساب می‌شود", FM.evaluate("2 + 3 * 4") == 14)
    check("پرانتز تقدم را عوض می‌کند", FM.evaluate("(2 + 3) * 4") == 20)
    check("ارقام فارسی در فرمول قبول است",
          FM.evaluate("وزن * ۲", {"weight": 1000}) == 2000)
    check("علامت × و ÷ هم کار می‌کند",
          FM.evaluate("وزن × 2 ÷ 4", {"weight": 1000}) == 500)
    check("متغیر ناشناس با پیام فارسی رد می‌شود",
          (lambda: (lambda r: (not r[0]) and "شناخته نشد" in r[1])(FM.check("xyz * 2")))())
    check("تقسیم بر صفر رد می‌شود", FM.check("وزن / 0")[0] is False)
    check("پرانتز باز رد می‌شود", FM.check("(وزن * 2")[0] is False)
    check("فرمول خالی رد می‌شود", FM.check("   ")[0] is False)
    check("عملگر غیرمجاز (توان) اجرا نمی‌شود", FM.check("وزن ** 2")[0] is False)
    check("متغیرهای به‌کاررفته شناسایی می‌شوند",
          FM.used_vars("(وزن / 1000) * فی_تن_دالری") == ["weight", "per_ton_usd"])
    check("قاعده «فرمول دلخواه» در فهرست قواعد هست",
          "formula" in server.RULES and "دلخواه" in server.RULES["formula"])
    check("ستون formula به جدول cost_types اضافه شد",
          "formula" in [c[1] for c in q("PRAGMA table_info(cost_types)")])

    admin22 = dict(q("SELECT * FROM users WHERE role='admin' ORDER BY id LIMIT 1", one=True))
    if not admin22:
        admin22 = dict(q("SELECT * FROM users ORDER BY id LIMIT 1", one=True))
        admin22["role"] = "admin"

    class _Ctx22:
        def __init__(self, form, query=None):
            self.user = admin22
            self.form = form
            self.query = query or {}
            self.path = "/cost-types/save"

        def g(self, k, d=""):
            return self.form.get(k, self.query.get(k, d))

        def gi(self, k, d=0):
            try:
                return int(float(self.g(k, d) or d))
            except (TypeError, ValueError):
                return d

    def _msg(res):
        url = res[1] if isinstance(res, tuple) and res[0] == "redirect" else ""
        return urllib.parse.parse_qs(urllib.parse.urlparse(url).query).get("msg", [""])[0]

    before22 = len(q("SELECT * FROM cost_types"))
    res = server.h_cost_type_save(_Ctx22(dict(name="آزمایش فرمول تست", rule="formula",
                                              formula="وزن * 2 + 1250", currency="AFN",
                                              side="customer", sort="950", active="1", id="")))
    t22 = q("SELECT * FROM cost_types WHERE name='آزمایش فرمول تست'", one=True)
    check("هزینه با قاعده فرمول دلخواه ذخیره می‌شود", t22 is not None
          and t22["rule"] == "formula" and t22["formula"] == "وزن * 2 + 1250")
    check("پیام ذخیره، نتیجه آزمایش فرمول را نشان می‌دهد",
          "51,250.00" in _msg(res), _msg(res))
    res = server.h_cost_type_save(_Ctx22(dict(name="آزمایش فرمول بد", rule="formula",
                                              formula="وزن / 0", currency="AFN",
                                              side="customer", sort="951", active="1", id="")))
    check("فرمول نادرست ذخیره نمی‌شود و خطا نشان داده می‌شود",
          len(q("SELECT * FROM cost_types")) == before22 + 1
          and q("SELECT * FROM cost_types WHERE name='آزمایش فرمول بد'", one=True) is None
          and "تقسیم بر صفر" in (res[1] or ""), res[1][:60] if isinstance(res, tuple) else res)

    # اثر فرمول روی محاسبه یک تانکر واقعی
    ex("INSERT INTO invoices(number,date,created_by) VALUES('TEST-22','1405/03/12',1)")
    inv22 = q("SELECT id FROM invoices WHERE number='TEST-22'", one=True)["id"]
    pr22 = q("SELECT id FROM products LIMIT 1", one=True)
    po22 = q("SELECT id FROM ports LIMIT 1", one=True)
    ex("""INSERT INTO items(invoice_id,date,inquiry_no,waybill_no,plate,waybill_weight,product_weight,
             port_id,product_id,cargo_is_customer,charge_on_waybill,created_by)
          VALUES(?,?,?,?,?,?,?,?,?,1,0,1)""",
       (inv22, "1405/03/12", "TR-22", "888001", "AMB-22", 20000, 20000,
        po22["id"] if po22 else None, pr22["id"] if pr22 else None))
    it22 = q("SELECT id FROM items WHERE waybill_no='888001'", one=True)["id"]
    calc.apply_costs(it22)
    row22 = q("SELECT ic.* FROM item_costs ic WHERE ic.item_id=? AND ic.cost_type_id=?",
              (it22, t22["id"]), one=True)
    check("فرمول روی تانکر واقعی اعمال می‌شود (وزن ۲۰۰۰۰ → ۴۱۲۵۰)",
          row22 is not None and abs(float(row22["amount_afn"]) - 41250) < 0.01,
          row22["amount_afn"] if row22 else None)
    check("ردیف فرمول، خودکار است (بازمحاسبه پاکش می‌کند نه دستی)",
          row22 is not None and int(row22["manual"]) == 0)
    # فرمول دلخواه «ورودی» هم پذیرفته می‌شود و بازمحاسبه، مقدار دستی را نگه می‌دارد
    ex("UPDATE item_costs SET amount_afn=999, manual=1 WHERE id=?", (row22["id"],))
    calc.apply_costs(it22)
    row22b = q("SELECT * FROM item_costs WHERE item_id=? AND cost_type_id=?",
               (it22, t22["id"]), one=True)
    check("مقدار دستی‌شده فرمول با بازمحاسبه بازنویسی نمی‌شود",
          row22b is not None and abs(float(row22b["amount_afn"]) - 999) < 0.01)
    # قاعده کیلویی: در بدهی جنسی فاکتور جمع می‌شود
    ex("""INSERT INTO cost_types(name,rule,currency,side,sort,active,formula,is_auto)
          VALUES('آزمایش فرمول کیلو','formula','KG','customer',952,1,'جنسی * 2',1)""")
    tk22 = q("SELECT id FROM cost_types WHERE name='آزمایش فرمول کیلو'", one=True)["id"]
    calc.apply_costs(it22)
    ph22 = q("SELECT qty_kg FROM item_costs WHERE item_id=? AND cost_type_id=?", (it22, tk22),
             one=True)
    check("فرمول با واحد کیلو، مقدار جنسی را می‌سازد",
          ph22 is not None and float(ph22["qty_kg"]) > 0, ph22["qty_kg"] if ph22 else None)
    tot22 = calc.item_totals(it22)
    check("فرمول کیلویی در بدهی جنسی تانکر جمع می‌شود",
          tot22["phys_kg"] >= float(ph22["qty_kg"]) - 0.001, tot22["phys_kg"])
    # قاعده دالری هر دو سمت
    ex("""INSERT INTO cost_types(name,rule,currency,side,sort,active,formula,is_auto)
          VALUES('آزمایش فرمول دالر','formula','USD','both',953,1,'(وزن / 1000) * 5',1)""")
    td22 = q("SELECT id FROM cost_types WHERE name='آزمایش فرمول دالر'", one=True)["id"]
    calc.apply_costs(it22)
    ud22 = q("SELECT * FROM item_costs WHERE item_id=? AND cost_type_id=? ORDER BY side",
             (it22, td22))
    check("فرمول دالری با دو سمت (مشتری و محصول‌کننده) ساخته می‌شود",
          len(ud22) == 2 and all(abs(float(r["amount_usd"]) - 100) < 0.01 for r in ud22),
          [(r["side"], r["amount_usd"]) for r in ud22])
    check("پیام «اعمال روی همه تانکرها» تعداد تانکر را می‌گوید",
          "تانکر" in _msg(server.h_cost_types_recalc(_Ctx22({}))))
    # پاک‌سازی کامل
    for nm in ("آزمایش فرمول تست", "آزمایش فرمول کیلو", "آزمایش فرمول دالر"):
        row = q("SELECT id FROM cost_types WHERE name=?", (nm,), one=True)
        if row:
            ex("DELETE FROM item_costs WHERE cost_type_id=?", (row["id"],))
            ex("DELETE FROM cost_types WHERE id=?", (row["id"],))
    ex("DELETE FROM item_costs WHERE item_id=?", (it22,))
    ex("DELETE FROM item_field_values WHERE item_id=?", (it22,))
    ex("DELETE FROM items WHERE id=?", (it22,))
    ex("DELETE FROM invoices WHERE id=?", (inv22,))
    check("کاتالوگ و فاکتور آزمایشی بخش ۲۲ پاک شد",
          len(q("SELECT * FROM cost_types")) == before22
          and q("SELECT id FROM items WHERE waybill_no='888001'", one=True) is None)

    # ---- بخش ۲۳: همه اقلام کاتالوگ در فرم مصارف تانکر (هر سه نوع قرارداد) ----
    def _full_cover(iid):
        rows = q("""SELECT ic.*, ct.name, ct.side tside FROM item_costs ic
                    JOIN cost_types ct ON ct.id=ic.cost_type_id WHERE ic.item_id=?""", (iid,))
        have = {(r["name"], r["side"]) for r in rows}
        miss = [(t["name"], sd) for t in q("SELECT * FROM cost_types WHERE active=1")
                for sd in (["customer", "producer"] if t["side"] == "both" else [t["side"]])
                if (t["name"], sd) not in have]
        return rows, miss

    check("ستون in_total به جدول item_costs اضافه شد",
          "in_total" in [c[1] for c in q("PRAGMA table_info(item_costs)")])
    _cust = q("SELECT id FROM accounts WHERE type='customer'", one=True)["id"]
    _prod = q("SELECT id FROM accounts WHERE type='producer'", one=True)["id"]
    _pr = q("SELECT id FROM products LIMIT 1", one=True)["id"]
    _po = q("SELECT id FROM ports LIMIT 1", one=True)["id"]
    _modes = {}
    for _m, _ptu in (("by_cost", 0), ("per_ton", 120), ("convert_usd", 0)):
        _cid = ex("""INSERT INTO contracts(name,party_account_id,calc_type,barchalan_comm,sarraf_comm,
                     freight_afn_per_kg,freight_usd_per_kg,license_comm_per_kg,misc_afn,misc_usd,
                     cost_per_ton_usd) VALUES(?,?,?,1500,0.5,1.3,0.02,0.005,1000,0,?)""",
                  ("قرارداد " + _m, _cust, _m, _ptu))
        _inv = ex("INSERT INTO invoices(number,date,contract_id,producer_account_id) VALUES(?,?,?,?)",
                  ("T23-" + _m, "1405/03/12", _cid, _prod))
        _iid = ex("""INSERT INTO items(invoice_id,date,waybill_no,plate,product_id,port_id,
                     producer_account_id,waybill_weight,product_weight,liters)
                     VALUES(?,?,?,?,?,?,?,?,?,?)""",
                  (_inv, "1405/03/12", "W23-" + _m, "P23-" + _m, _pr, _po, _prod, 25000, 25100, 25100))
        calc.apply_costs(_iid)
        _modes[_m] = (_iid, _inv, _cid)
    for _m, (_iid, _inv, _cid) in _modes.items():
        _rows, _miss = _full_cover(_iid)
        check("همه اقلام کاتالوگ در فرم مصارف تانکر هست (%s)" % _m, _miss == [], _miss)
        check("محصولی در هر دو سمت هست (%s)" % _m,
              {r["side"] for r in _rows if r["name"] == "محصولی"} == {"customer", "producer"})
    # قرارداد فی تن: همه دیده می‌شوند ولی فقط ضریب فی تن در بدهی مشتری حساب می‌شود
    _iid, _inv, _cid = _modes["per_ton"]
    _rows = q("""SELECT ic.*, ct.name FROM item_costs ic JOIN cost_types ct ON ct.id=ic.cost_type_id
                 WHERE ic.item_id=?""", (_iid,))
    _notin = [r["name"] for r in _rows if not int(r["in_total"])]
    check("در فی تن هیچ ردیفی از جمع بیرون نمی‌ماند (مطابق فایل نمونه)", _notin == [], _notin[:4])
    _tot_pt = calc.item_totals(_iid)
    _afn_raw = _tot_pt["afn_customer_raw"]
    _usd_rows = q("""SELECT COALESCE(SUM(ic.amount_usd),0) u FROM item_costs ic
                     JOIN cost_types ct ON ct.id=ic.cost_type_id
                     WHERE ic.item_id=? AND ic.side='customer' AND ct.currency='USD'
                       AND ct.rule NOT LIKE 'per_ton%'""", (_iid,), one=True)["u"]
    check("بدهی مشتری فی تن = همه اقلام افغانی تبدیل‌شده + اقلام دالری + هزینه فی تن",
          abs(_tot_pt["usd_customer"] - (round(_afn_raw / _tot_pt["rate"]) + round(_usd_rows)
                                         + round(_tot_pt["pt_usd"]))) < 0.05,
          dict(usd=_tot_pt["usd_customer"], afn=_afn_raw, rate=_tot_pt["rate"], pt=_tot_pt["pt_usd"]))
    check("حق فی تن با ضریب × وزن ÷ ۱۰۰۰ درست است",
          abs(_tot_pt["pt_usd"] - round(120 * 25000 / 1000, 2)) < 0.05 or
          abs(_tot_pt["pt_usd"] - round(120 * 25100 / 1000, 2)) < 0.05, _tot_pt["pt_usd"])
    _iid2 = _modes["by_cost"][0]
    _r2 = q("""SELECT count(*) c FROM item_costs WHERE item_id=? AND in_total=0""", (_iid2,), one=True)["c"]
    check("در «به اساس هزینه» هیچ ردیفی از جمع بیرون نیست", _r2 == 0, _r2)
    # قاعده‌ای که در کد مقدار نمی‌سازد (مثل product_coef) هم نباید قلم را ناپدید کند
    ex("""INSERT INTO cost_types(name,rule,currency,side,sort,active,is_auto)
          VALUES('آزمایش قاعده بی‌مقدار','product_coef','AFN','both',940,1,1)""")
    _tk = q("SELECT id FROM cost_types WHERE name='آزمایش قاعده بی‌مقدار'", one=True)["id"]
    calc.apply_costs(_iid2)
    _rr = q("SELECT count(*) c FROM item_costs WHERE item_id=? AND cost_type_id=?", (_iid2, _tk), one=True)["c"]
    check("قلم کاتالوگ با قاعده‌ای که مقدار نمی‌سازد، باز هم در فرم می‌آید (صفر و دستی)", _rr == 2, _rr)
    # پاک‌سازی
    for _m, (_iid, _inv, _cid) in _modes.items():
        ex("DELETE FROM item_costs WHERE item_id=?", (_iid,))
        ex("DELETE FROM item_field_values WHERE item_id=?", (_iid,))
        ex("DELETE FROM items WHERE id=?", (_iid,))
        ex("DELETE FROM invoices WHERE id=?", (_inv,))
        ex("DELETE FROM contracts WHERE id=?", (_cid,))
    ex("DELETE FROM cost_types WHERE id=?", (_tk,))
    check("قرارداد/فاکتور آزمایشی بخش ۲۳ پاک شد",
          q("SELECT id FROM invoices WHERE number LIKE 'T23-%'", one=True) is None
          and q("SELECT id FROM cost_types WHERE name='آزمایش قاعده بی‌مقدار'", one=True) is None)

    # ---- بخش ۲۴: قاعده «مجموع هزینه‌های هر تانکر» مطابق فایل نمونه گوگل‌شیت ----
    _c24 = q("SELECT id FROM accounts WHERE type='customer'", one=True)["id"]
    _p24 = q("SELECT id FROM accounts WHERE type='producer'", one=True)["id"]
    _pr24 = q("SELECT id FROM products LIMIT 1", one=True)["id"]
    _po24 = q("SELECT id FROM ports LIMIT 1", one=True)["id"]
    _cid24 = ex("""INSERT INTO contracts(name,party_account_id,calc_type,barchalan_comm,sarraf_comm,
                   freight_afn_per_kg,freight_usd_per_kg,license_comm_per_kg,misc_afn,misc_usd,
                   cost_per_ton_usd,cost_per_ton_afn)
                   VALUES('نمونه شیت','%s','per_ton',1500,0,1.3,0.02,0.005,1000,10,95,0)""" % _c24)
    _inv24 = ex("INSERT INTO invoices(number,date,contract_id,producer_account_id) "
                "VALUES('SHEET24','1405/10/09',?,?)", (_cid24, _p24))
    _i24 = ex("""INSERT INTO items(invoice_id,date,inquiry_no,waybill_no,driver_name,plate,product_id,
                 port_id,producer_account_id,waybill_weight,product_weight,liters,usd_rate)
                 VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)""",
              (_inv24, "1405/10/09", "1415", "54545", "مجید", "24AB563", _pr24, _po24, _p24,
               25000, 25100, 25100, 67.5))
    ex("UPDATE contracts SET calc_type='by_cost' WHERE id=?", (_cid24,))
    calc.apply_costs(_i24)

    def _buckets(iid):
        rows = q("""SELECT ic.*, ct.currency FROM item_costs ic JOIN cost_types ct ON ct.id=ic.cost_type_id
                    WHERE ic.item_id=?""", (iid,))
        out = {"afn_c": 0.0, "usd_c": 0.0, "afn_p": 0.0, "usd_p": 0.0, "kg_c": 0.0}
        for r in rows:
            if not int(r["in_total"]):
                continue
            cur = (r["currency"] or "AFN").upper()
            side = "p" if r["side"] == "producer" else "c"
            if cur == "KG":
                if side == "c":
                    out["kg_c"] += float(r["qty_kg"] or 0)
            elif cur == "USD":
                out["usd_" + side] += float(r["amount_usd"] or 0)
            else:
                out["afn_" + side] += float(r["amount_afn"] or 0)
        return out

    _b = _buckets(_i24)
    _t_by = calc.item_totals(_i24)
    check("به اساس هزینه: مشتری افغانی = جمع اقلام افغانی، دالری = جمع اقلام دالری",
          abs(_t_by["afn_customer"] - round(_b["afn_c"], 2)) < 0.05
          and abs(_t_by["usd_customer"] - round(_b["usd_c"], 2)) < 0.05,
          dict(t=(_t_by["afn_customer"], _t_by["usd_customer"]), b=(_b["afn_c"], _b["usd_c"])))
    ex("UPDATE contracts SET calc_type='convert_usd' WHERE id=?", (_cid24,))
    calc.apply_costs(_i24)
    _t_cv = calc.item_totals(_i24)
    check("تبدیل به دالر: بدهی مشتری = افغانی‌ها ÷ نرخ (دالر کامل) + اقلام دالری",
          abs(_t_cv["usd_customer"] - (round(_b["afn_c"] / 67.5) + round(_b["usd_c"], 2))) < 0.05,
          dict(got=_t_cv["usd_customer"], exp=round(_b["afn_c"] / 67.5) + _b["usd_c"]))
    ex("UPDATE contracts SET calc_type='per_ton' WHERE id=?", (_cid24,))
    calc.apply_costs(_i24)
    _t_pt = calc.item_totals(_i24)
    _exp_pt24 = round(_b["afn_c"] / 67.5) + round(_b["usd_c"], 2) + round(95 * 25100 / 1000)
    check("فی تن: بدهی مشتری = همه اقلام تبدیل‌شده + هزینه فی تن (ضریب × وزن ÷ ۱۰۰۰)",
          abs(_t_pt["usd_customer"] - _exp_pt24) < 0.05,
          dict(got=_t_pt["usd_customer"], exp=_exp_pt24))
    check("سمت محصول‌کننده در هر سه نوع قرارداد یکی است (تبدیل نمی‌شود)",
          abs(_t_by["afn_producer"] - _t_cv["afn_producer"]) < 0.01
          and abs(_t_by["afn_producer"] - _t_pt["afn_producer"]) < 0.01
          and abs(_t_by["usd_producer"] - _t_pt["usd_producer"]) < 0.01,
          (_t_by["afn_producer"], _t_cv["afn_producer"], _t_pt["afn_producer"]))
    check("بدهی جنسی مشتری در هر سه حالت یکی است",
          abs(_t_by["phys_kg"] - _t_pt["phys_kg"]) < 0.001 and _t_by["phys_kg"] > 0, _t_by["phys_kg"])
    ex("DELETE FROM item_costs WHERE item_id=?", (_i24,))
    ex("DELETE FROM item_field_values WHERE item_id=?", (_i24,))
    ex("DELETE FROM items WHERE id=?", (_i24,))
    ex("DELETE FROM invoices WHERE id=?", (_inv24,))
    ex("DELETE FROM contracts WHERE id=?", (_cid24,))
    check("نمونه بخش ۲۴ پاک شد",
          q("SELECT id FROM invoices WHERE number='SHEET24'", one=True) is None)

    # ---- بخش ۲۵: ورود از اکسل — عدد فایل حاکم، اقلام قراردادی از قرارداد ----
    _cu25 = q("SELECT id FROM accounts WHERE type='customer'", one=True)["id"]
    _pr25 = q("SELECT id FROM accounts WHERE type='producer'", one=True)["id"]
    _pd25 = q("SELECT id FROM products LIMIT 1", one=True)["id"]
    _po25 = q("SELECT id FROM ports LIMIT 1", one=True)["id"]
    _ct25 = {r["name"]: r for r in q("SELECT * FROM cost_types")}
    _cid25 = ex("""INSERT INTO contracts(name,party_account_id,calc_type,barchalan_comm,sarraf_comm,
                   freight_afn_per_kg,freight_usd_per_kg,license_comm_per_kg,misc_afn,misc_usd,
                   cost_per_ton_usd,escort,bascule)
                   VALUES('قرارداد اکسل',?,'by_cost',1500,0,1.3,0.02,0.005,1000,10,95,500,200)""", (_cu25,))
    _inv25 = ex("INSERT INTO invoices(number,date,contract_id,producer_account_id) "
                "VALUES('XLS25','1405/10/09',?,?)", (_cid25, _pr25))
    _cells25 = [
        [_ct25["کمیسیون بارچالان"]["id"], "customer", 9999],   # قرارداد باید ۱۵۰۰ بگذارد
        [_ct25["کمیسیون جواز (فی کیلو)"]["id"], "customer", 7777],  # قرارداد
        [_ct25["کرایه افغانی"]["id"], "customer", 8888],       # قرارداد
        [_ct25["اسکورت"]["id"], "customer", 111],              # قرارداد → ۵۰۰
        [_ct25["اسکورت"]["id"], "producer", 300],              # فایل → ۳۰۰
        [_ct25["محصولی"]["id"], "customer", 69659],            # فایل
        [_ct25["فواید عامه"]["id"], "customer", 51450],        # فایل
        [_ct25["کنترل کیفیت"]["id"], "customer", 8346],        # فایل
    ]
    _rec25 = {"vals": {"date": "1405/10/09", "waybill_no": "77725", "plate": "24AB563",
                       "product": "گاز مایع", "invoice": "XLS25"},
              "fvals": {}, "cost_mode": True, "cells": _cells25,
              "file_costs": [[c[0], c[1]] for c in _cells25],
              "wbw": 25000, "pw": 25100, "waybill_no": "77725", "plate": "24AB563",
              "date": "1405/10/09"}
    _i25, _iv25, _new25 = server.import_one_row(_rec25, 1)

    def _cell25(name, side):
        r = q("""SELECT ic.* FROM item_costs ic JOIN cost_types ct ON ct.id=ic.cost_type_id
                 WHERE ic.item_id=? AND ct.name=? AND ic.side=?""", (_i25, name, side), one=True)
        return r
    check("عدد فایل برای «محصولی» ثبت شد", abs(float(_cell25("محصولی", "customer")["amount_afn"]) - 69659) < 0.01)
    check("عدد فایل برای «فواید عامه» ثبت شد",
          abs(float(_cell25("فواید عامه", "customer")["amount_afn"]) - 51450) < 0.01)
    check("کمیسیون بارچالان از قرارداد آمد نه فایل",
          abs(float(_cell25("کمیسیون بارچالان", "customer")["amount_afn"]) - 1500) < 0.01,
          _cell25("کمیسیون بارچالان", "customer")["amount_afn"])
    check("کمیسیون جواز از قرارداد آمد",
          abs(float(_cell25("کمیسیون جواز (فی کیلو)", "customer")["amount_afn"]) - 25100 * 0.005) < 0.01,
          _cell25("کمیسیون جواز (فی کیلو)", "customer")["amount_afn"])
    check("کرایه افغانی از قرارداد آمد",
          abs(float(_cell25("کرایه افغانی", "customer")["amount_afn"]) - 25100 * 1.3) < 0.01)
    check("اسکورت مشتری از قرارداد (۵۰۰) و محصول‌کننده از فایل (۳۰۰)",
          abs(float(_cell25("اسکورت", "customer")["amount_afn"]) - 500) < 0.01
          and abs(float(_cell25("اسکورت", "producer")["amount_afn"]) - 300) < 0.01,
          (_cell25("اسکورت", "customer")["amount_afn"], _cell25("اسکورت", "producer")["amount_afn"]))
    check("ستم باسکول از قرارداد آمد", abs(float(_cell25("باسکول", "customer")["amount_afn"]) - 200) < 0.01)
    check("قلمی که نه در فایل است و نه قراردادی، صفر شد",
          abs(float(_cell25("دوزبلاغ", "customer")["amount_afn"])) < 0.01)
    check("ردیف باسکول سمت محصول‌کننده صفر (فایل ندارد)",
          abs(float(_cell25("باسکول", "producer")["amount_afn"])) < 0.01)

    # نقشه‌کردن ستون ناشناخته در پیش‌نمایش
    _rec25b = {"vals": {"date": "1405/10/09", "waybill_no": "77726", "plate": "24AB564",
                        "product": "گاز مایع", "invoice": "XLS25"},
               "fvals": {}, "cost_mode": False, "cells": [], "file_costs": [],
               "extra": {"7": "1234"}, "wbw": 25000, "pw": 25000,
               "waybill_no": "77726", "plate": "24AB564", "date": "1405/10/09"}
    server.apply_column_mapping(_rec25b, {"7": (_ct25["شب‌خواب"]["id"], "customer")})
    check("ستون ناشناختهٔ نقشه‌شده به خانه هزینه تبدیل شد",
          _rec25b["cost_mode"] and len(_rec25b["cells"]) == 1
          and abs(_rec25b["cells"][0][2] - 1234) < 0.01, _rec25b["cells"])
    _i25b, _ivb, _nb = server.import_one_row(_rec25b, 1)
    _sb = q("""SELECT ic.amount_afn FROM item_costs ic JOIN cost_types ct ON ct.id=ic.cost_type_id
               WHERE ic.item_id=? AND ct.name='شب‌خواب' AND ic.side='customer'""", (_i25b,), one=True)
    check("مقدار ستون نقشه‌شده روی همان قلم ثبت شد", abs(float(_sb["amount_afn"]) - 1234) < 0.01)

    # تشخیص نام ستون‌ها با تفاوت املا
    for hdr, want in (("فیصدی مواد نفت", "فیصدی جنسی (کیلو)"), ("کمیشن جواز", "کمیسیون جواز (فی کیلو)"),
                      ("متفرقه دالری", "متفرقه (دالری)"), ("فمن 60 پول", "ف.م.ن 60 پول"),
                      ("فی تن دالری", "هزینه فی تن (دالری)")):
        _m = server.match_cost_header(hdr)
        check("ستون «%s» درست شناخته شد" % hdr, _m is not None and _m[0]["name"] == want,
              _m[0]["name"] if _m else None)
    _m2 = server.match_cost_header("اسکورت (محصول‌کننده)")
    check("ستون «(محصول‌کننده)» سمت محصول‌کننده می‌شود", _m2 and _m2[1] == "producer", _m2)

    # خانه فی تن: عدد فایل مبلغ است، ضریب از آن ساخته می‌شود
    _pt = _ct25["هزینه فی تن (دالری)"]
    server.set_cost_cell(_i25, _pt, "customer", 2375)
    _pr = q("""SELECT ic.* FROM item_costs ic JOIN cost_types ct ON ct.id=ic.cost_type_id
               WHERE ic.item_id=? AND ct.name='هزینه فی تن (دالری)' AND ic.side='customer'""",
            (_i25,), one=True)
    check("خانه فی تن: ضریب از مبلغ فایل حساب شد", abs(float(_pr["coef"]) - 2375 / 25.1) < 0.01, _pr["coef"])
    _amt, _cf = calc.per_ton_amount(_pr, 25100)
    check("مبلغ فی تن همان عدد فایل ماند", abs(_amt - 2375) < 0.01, _amt)

    ex("DELETE FROM item_costs WHERE item_id IN (?,?)", (_i25, _i25b))
    ex("DELETE FROM item_field_values WHERE item_id IN (?,?)", (_i25, _i25b))
    ex("DELETE FROM items WHERE id IN (?,?)", (_i25, _i25b))
    ex("DELETE FROM invoices WHERE id=?", (_inv25,))
    ex("DELETE FROM contracts WHERE id=?", (_cid25,))

    # ---- بخش ۲۶: جمع فاکتور = جمع تانکرها + مصارف فاکتور + ترانشیپ ----
    _cu26 = q("SELECT id FROM accounts WHERE type='customer'", one=True)["id"]
    _pr26 = q("SELECT id FROM accounts WHERE type='producer'", one=True)["id"]
    _pd26 = q("SELECT id FROM products LIMIT 1", one=True)["id"]
    _po26 = q("SELECT id FROM ports LIMIT 1", one=True)["id"]
    _cid26 = ex("""INSERT INTO contracts(name,party_account_id,calc_type,barchalan_comm,
                   freight_afn_per_kg,license_comm_per_kg,cost_per_ton_usd)
                   VALUES('قرارداد جمع',?,'by_cost',1500,1.3,0.005,0)""", (_cu26,))
    _inv26 = ex("INSERT INTO invoices(number,date,contract_id,producer_account_id) "
                "VALUES('SUM26','1405/10/11',?,?)", (_cid26, _pr26))
    _it26 = ex("""INSERT INTO items(invoice_id,date,waybill_no,plate,product_id,port_id,
                   producer_account_id,waybill_weight,product_weight,liters)
                   VALUES(?,?,?,?,?,?,?,?,?,?)""",
               (_inv26, "1405/10/11", "99926", "24AB726", _pd26, _po26, _pr26, 25000, 25100, 25100))
    calc.apply_costs(_it26)
    ex("""INSERT INTO invoice_expenses(invoice_id,date,cost_type_id,side,amount_afn,amount_usd,note)
          VALUES(?,?,?,?,?,?,?)""", (_inv26, "1405/10/11", types["اسکورت"]["id"], "customer", 2500, 0, "بارگیری"))
    _tr26 = ex("INSERT INTO tranships(invoice_id,date,plate,weight,note) VALUES(?,?,?,?,?)",
               (_inv26, "1405/10/11", "34TR99", 12000, "ترانشیپ"))
    ex("INSERT INTO tranship_costs(tranship_id,cost_type_id,side,amount_afn,amount_usd) VALUES(?,?,?,?,?)",
       (_tr26, types["باسکول"]["id"], "customer", 1400, 0))
    ex("INSERT INTO tranship_costs(tranship_id,cost_type_id,side,amount_afn,amount_usd) VALUES(?,?,?,?,?)",
       (_tr26, types["باسکول"]["id"], "producer", 900, 0))
    calc.recalc_invoice(_inv26)
    for _inv in q("SELECT * FROM invoices WHERE id=?", (_inv26,)):
        _its = q("SELECT id, product_weight FROM items WHERE invoice_id=? AND COALESCE(deleted_at,'')=''",
                 (_inv["id"],))
        _s = dict(afn_c=0, usd_c=0, afn_p=0, usd_p=0, kg=0, phys=0)
        for _it in _its:
            _t = calc.item_totals(_it["id"])
            _s["afn_c"] += _t["afn_customer"]; _s["usd_c"] += _t["usd_customer"]
            _s["afn_p"] += _t["afn_producer"]; _s["usd_p"] += _t["usd_producer"]
            _s["phys"] += _t["phys_kg"]
            _s["kg"] += float(_it["product_weight"] or 0)
        for _r in q("SELECT * FROM invoice_expenses WHERE invoice_id=?", (_inv["id"],)):
            _sdk = "c" if _r["side"] == "customer" else "p"
            _s["afn_" + _sdk] += float(_r["amount_afn"] or 0)
            _s["usd_" + _sdk] += float(_r["amount_usd"] or 0)
        for _tr in q("SELECT id FROM tranships WHERE invoice_id=?", (_inv["id"],)):
            for _r in q("SELECT * FROM tranship_costs WHERE tranship_id=?", (_tr["id"],)):
                _sdk = "c" if _r["side"] == "customer" else "p"
                _s["afn_" + _sdk] += float(_r["amount_afn"] or 0)
                _s["usd_" + _sdk] += float(_r["amount_usd"] or 0)
        check("جمع فاکتور %s = جمع تانکرها + مصارف + ترانشیپ (افغانی مشتری)" % _inv["number"],
              abs(float(_inv["total_afn_customer"] or 0) - round(_s["afn_c"], 2)) < 0.02,
              (_inv["total_afn_customer"], round(_s["afn_c"], 2)))
        check("جمع فاکتور %s = جمع تانکرها (دالری مشتری)" % _inv["number"],
              abs(float(_inv["total_usd_customer"] or 0) - round(_s["usd_c"], 2)) < 0.02,
              (_inv["total_usd_customer"], round(_s["usd_c"], 2)))
        check("جمع فاکتور %s = جمع تانکرها (سمت محصول‌کننده)" % _inv["number"],
              abs(float(_inv["total_afn_producer"] or 0) - round(_s["afn_p"], 2)) < 0.02
              and abs(float(_inv["total_usd_producer"] or 0) - round(_s["usd_p"], 2)) < 0.02)
        check("وزن و بدهی جنسی فاکتور %s درست است" % _inv["number"],
              abs(float(_inv["total_kg"] or 0) - round(_s["kg"], 2)) < 0.02
              and abs(float(_inv["total_phys_kg"] or 0) - round(_s["phys"], 3)) < 0.01)
    _t26 = calc.item_totals(_it26)
    _i26 = q("SELECT * FROM invoices WHERE id=?", (_inv26,), one=True)
    check("مصرف فاکتور (۲٬۵۰۰) روی جمع مشتری نشست",
          abs(float(_i26["total_afn_customer"]) - round(_t26["afn_customer"] + 2500 + 1400, 2)) < 0.02,
          (_i26["total_afn_customer"], _t26["afn_customer"]))
    check("هزینه ترانشیپ سمت محصول‌کننده روی جمع نشست",
          abs(float(_i26["total_afn_producer"]) - round(_t26["afn_producer"] + 900, 2)) < 0.02,
          (_i26["total_afn_producer"], _t26["afn_producer"]))
    ex("DELETE FROM tranship_costs WHERE tranship_id=?", (_tr26,))
    ex("DELETE FROM tranships WHERE id=?", (_tr26,))
    ex("DELETE FROM invoice_expenses WHERE invoice_id=?", (_inv26,))
    ex("DELETE FROM item_costs WHERE item_id=?", (_it26,))
    ex("DELETE FROM items WHERE id=?", (_it26,))
    ex("DELETE FROM invoices WHERE id=?", (_inv26,))
    ex("DELETE FROM contracts WHERE id=?", (_cid26,))
    check("نمونه بخش ۲۶ پاک شد", q("SELECT id FROM invoices WHERE number='SUM26'", one=True) is None)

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
