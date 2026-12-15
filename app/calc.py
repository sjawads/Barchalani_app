"""موتور محاسبه هزینه‌ها — همه قواعد در یک جا و قابل ویرایش."""
from db import q, ex

TON = 1000.0  # حساب ما به کیلو است: 25000 kg = 25.000 تن


def usd_rate_for(item):
    """نرخ ارز روز: اول نرخ ثبت‌شده روی تانکر، بعد نرخ جدول نرخ ارز، وگرنه 65."""
    if item["usd_rate"]:
        return float(item["usd_rate"])
    row = q("SELECT usd_afn FROM exchange_rates WHERE date=?", (item["date"],), one=True)
    if row:
        return float(row["usd_afn"])
    return 65.0


def ctx_for_item(item):
    product = q("SELECT * FROM products WHERE id=?", (item["product_id"],), one=True)
    port = q("SELECT * FROM ports WHERE id=?", (item["port_id"],), one=True)
    contract = None
    if item["invoice_id"]:
        inv = q("SELECT * FROM invoices WHERE id=?", (item["invoice_id"],), one=True)
        if inv and inv["contract_id"]:
            contract = q("SELECT * FROM contracts WHERE id=?", (inv["contract_id"],), one=True)
    return product, port, contract, usd_rate_for(item)


def base_weight(item):
    """وزن مبنای هزینه: وزن محصولی؛ در صورت انتخاب، وزن بارنامه."""
    return float(item["waybill_weight"]) if item["charge_on_waybill"] else float(item["product_weight"])


def compute_rows(item):
    """تولید ردیف‌های خودکار هزینه برای یک تانکر."""
    product, port, contract, rate = ctx_for_item(item)
    w = base_weight(item)
    liters = float(item["liters"] or 0)
    if not liters:
        liters = w
    ct = (contract["calc_type"] if contract else "by_cost")
    rows = []

    def add(name, rule, currency, side, afn=0.0, usd=0.0, kg=0.0):
        c = q("SELECT * FROM cost_types WHERE name=? AND active=1", (name,), one=True)
        if not c:
            return
        for s in (["customer", "producer"] if c["side"] == "both" else [c["side"]]):
            rows.append(dict(cost_type_id=c["id"], name=c["name"], rule=rule, currency=c["currency"],
                             side=s, amount_afn=round(afn, 2), amount_usd=round(usd, 2), qty_kg=round(kg, 3)))

    if product is None:
        return rows

    p60 = float(product["coef_60"])
    qty_phys = w * p60                      # kg جنسی — ۲۵۰۰۰ × ۰.۰۰۶ = ۱۵۰ کیلو
    market = float(product["market_price"])

    per_ton_mode = (ct == "per_ton")
    if not per_ton_mode:
        add("فواید عامه", "fawaed", "AFN", "customer", afn=liters * 2 + 1250)
        add("ف.م.ن ۶۰ پول", "fnm60cash", "AFN", "customer",
            afn=(qty_phys / TON) * market * rate, kg=qty_phys)
        add("ف.م.ن ۲۰ پول", "fnm20", "AFN", "customer", afn=w * float(product["coef_20"]))
        add("کنترل کیفیت", "qc", "AFN", "customer", afn=w * float(product["coef_qc"]) * rate)
        if port:
            add("دوزبلاغ", "dozbolagh", "AFN", "both", afn=float(port["dozbolagh"]))
        add("ترانسپورت", "transport", "AFN", "both", afn=w * float(product["coef_transport"]))
        if contract:
            add("کرایه افغانی", "freight_afn", "AFN", "both", afn=w * float(contract["freight_afn_per_kg"]))
            add("کرایه دالری", "freight_usd", "USD", "both",
                usd=w * float(contract["freight_usd_per_kg"]))
            add("کمیسیون جواز (فی کیلو)", "license_kg", "AFN", "customer",
                afn=w * float(contract["license_comm_per_kg"]))
            add("کمیسیون بارچالان", "contract_afn", "AFN", "both", afn=float(contract["barchalan_comm"]))
            add("متفرقه (افغانی)", "contract_afn_misc", "AFN", "both", afn=float(contract["misc_afn"]))
            add("متفرقه (دالری)", "contract_usd", "USD", "both", usd=float(contract["misc_usd"]))
    elif contract:
        # حالت «فی تن»: یک مبلغ واحد؛ اگر دالری صفر بود، افغانی حساب می‌شود
        if float(contract["cost_per_ton_usd"]) > 0:
            add("هزینه فی تن (دالری)", "per_ton_usd", "USD", "customer",
                usd=(w / TON) * float(contract["cost_per_ton_usd"]))
        else:
            add("هزینه فی تن (افغانی)", "per_ton_afn", "AFN", "customer",
                afn=(w / TON) * float(contract["cost_per_ton_afn"]))

    # فیصدی جنسی: به ازای هر تن، p60 × ۱۰۰۰ کیلو از همان جنس
    # در حالت «فی تن» می‌شود آن را از قرارداد خاموش کرد (پیش‌فرض: روشن)
    show_phys = True
    if ct == "per_ton" and contract and "physical_in_per_ton" in contract.keys():
        show_phys = bool(contract["physical_in_per_ton"])
    if show_phys:
        add("فیصدی جنسی (کیلو)", "physical", "KG", "customer", kg=qty_phys)

    # کمیسیون صراف: بر مجموع هزینه افغانی سمت مشتری
    if contract and float(contract["sarraf_comm"]):
        total_afn = sum(r["amount_afn"] for r in rows if r["side"] == "customer")
        add("کمیسیون صراف", "sarraf", "AFN", "customer",
            afn=total_afn * float(contract["sarraf_comm"]) / 100000.0)

    # حالت «تبدیل به دالر به نرخ روز»: همان مبلغ افغانی به دالر تبدیل و
    # مبلغ افغانی صفر می‌شود تا مشتری فقط یک‌بار (دالری) بدهکار شود.
    # فقط سمت مشتری دالری می‌شود؛ سمت محصول‌کننده به افغانی می‌ماند.
    if ct == "convert_usd" and rate:
        for r in rows:
            if r["currency"] == "AFN" and r["side"] == "customer" and r["amount_afn"]:
                r["amount_usd"] = round(r["amount_afn"] / rate, 2)
                r["amount_afn"] = 0.0
    return rows


def apply_costs(item_id):
    """بازسازی ردیف‌های خودکار؛ ردیف‌های دستی/ویرایش‌شده دست‌نخورده می‌مانند."""
    item = q("SELECT * FROM items WHERE id=?", (item_id,), one=True)
    if not item:
        return
    ex("DELETE FROM item_costs WHERE item_id=? AND manual=0", (item_id,))
    kept = {(r["cost_type_id"], r["side"]) for r in q(
        "SELECT cost_type_id, side FROM item_costs WHERE item_id=?", (item_id,))}
    for r in compute_rows(item):
        if (r["cost_type_id"], r["side"]) in kept:
            continue
        ex("""INSERT INTO item_costs(item_id,cost_type_id,side,amount_afn,amount_usd,qty_kg,manual)
              VALUES(?,?,?,?,?,?,0)""",
           (item_id, r["cost_type_id"], r["side"], r["amount_afn"], r["amount_usd"], r["qty_kg"]))
    # انواع «دستی» (مثل محصولی) فرمول ندارند؛ ردیف صفر با manual=1 ساخته می‌شود تا
    # در صفحه تانکر قابل ورود باشد و با بازمحاسبه بعدی پاک نشود.
    # قرارداد «تبدیل به دالر»: هر مبلغ افغانی باقی‌مانده در سمت مشتری (مثل ردیف دستی محصولی)
    # با نرخ ارز همان تانکر به دالر تبدیل می‌شود تا مشتری فقط دالری بدهکار باشد.
    product, port, contract, rate = ctx_for_item(item)
    if contract and contract["calc_type"] == "convert_usd" and rate:
        ex("""UPDATE item_costs SET amount_usd=ROUND(amount_afn/?, 2), amount_afn=0
              WHERE item_id=? AND side='customer' AND amount_afn<>0""", (rate, item_id))
    for t in q("SELECT id, side FROM cost_types WHERE active=1 AND rule='manual'"):
        sides = ["customer", "producer"] if t["side"] == "both" else [t["side"]]
        for sd in sides:
            if (t["id"], sd) in kept:
                continue
            ex("""INSERT INTO item_costs(item_id,cost_type_id,side,amount_afn,amount_usd,qty_kg,manual)
                  VALUES(?,?,?,0,0,0,1)""", (item_id, t["id"], sd))
    recalc_invoice(item["invoice_id"])


def item_totals(item_id):
    rows = q("""SELECT ic.*, ct.rule FROM item_costs ic JOIN cost_types ct ON ct.id=ic.cost_type_id
                WHERE ic.item_id=?""", (item_id,))
    t = dict(afn_customer=0, usd_customer=0, afn_producer=0, usd_producer=0, phys_kg=0)
    for r in rows:
        if r["side"] == "customer":
            t["afn_customer"] += r["amount_afn"]
            t["usd_customer"] += r["amount_usd"]
        else:
            t["afn_producer"] += r["amount_afn"]
            t["usd_producer"] += r["amount_usd"]
        if r["rule"] == "physical":      # فقط ردیف فیصدی جنسی، نه تکرار ۶۰ پول
            t["phys_kg"] += r["qty_kg"]
    return t


def recalc_invoice(invoice_id):
    if not invoice_id:
        return
    inv = q("SELECT * FROM invoices WHERE id=?", (invoice_id,), one=True)
    if not inv:
        return
    items = q("SELECT * FROM items WHERE invoice_id=?", (invoice_id,))
    tot = dict(afn_customer=0, usd_customer=0, afn_producer=0, usd_producer=0, kg=0, phys=0)
    for it in items:
        t = item_totals(it["id"])
        tot["afn_customer"] += t["afn_customer"]
        tot["usd_customer"] += t["usd_customer"]
        tot["afn_producer"] += t["afn_producer"]
        tot["usd_producer"] += t["usd_producer"]
        tot["kg"] += float(it["product_weight"] or 0)
        tot["phys"] += t["phys_kg"]
    for r in q("SELECT * FROM invoice_expenses WHERE invoice_id=?", (invoice_id,)):
        if r["side"] == "customer":
            tot["afn_customer"] += r["amount_afn"]
            tot["usd_customer"] += r["amount_usd"]
        else:
            tot["afn_producer"] += r["amount_afn"]
            tot["usd_producer"] += r["amount_usd"]
    for tr in q("SELECT * FROM tranships WHERE invoice_id=?", (invoice_id,)):
        for r in q("SELECT * FROM tranship_costs WHERE tranship_id=?", (tr["id"],)):
            if r["side"] == "customer":
                tot["afn_customer"] += r["amount_afn"]
                tot["usd_customer"] += r["amount_usd"]
            else:
                tot["afn_producer"] += r["amount_afn"]
                tot["usd_producer"] += r["amount_usd"]
    ex("""UPDATE invoices SET total_afn_customer=?, total_usd_customer=?, total_afn_producer=?,
          total_usd_producer=?, total_kg=?, total_phys_kg=? WHERE id=?""",
       (round(tot["afn_customer"], 2), round(tot["usd_customer"], 2), round(tot["afn_producer"], 2),
        round(tot["usd_producer"], 2), tot["kg"], round(tot["phys"], 3), invoice_id))


def next_invoice_number(date_str):
    """شماره فاکتور: پیشوند + سال + شماره سریال (مثلاً SM-1405-01)."""
    year = date_str.split("/")[0]
    prefix = q("SELECT value FROM settings WHERE key='invoice_prefix'", one=True)
    prefix = prefix["value"] if prefix else "SM"
    rows = q("SELECT number FROM invoices WHERE number LIKE ?", ("%s-%s-%%" % (prefix, year),))
    n = 0
    for r in rows:
        try:
            n = max(n, int(r["number"].split("-")[-1]))
        except (ValueError, IndexError):
            pass
    return "%s-%s-%02d" % (prefix, year, n + 1)
