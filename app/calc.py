"""موتور محاسبه هزینه‌ها — همه قواعد در یک جا و قابل ویرایش."""
import formula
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


def formula_values(item, product, port, contract, rate, w, liters, qty_phys):
    """مقادیر متغیرهایی که در فرمول دلخواه قابل استفاده‌اند (هر چیز نبود = ۰)."""
    def f(row, key):
        try:
            return float(row[key] or 0) if row is not None else 0.0
        except (KeyError, IndexError):
            return 0.0
    return {
        "weight": float(w or 0), "waybill_weight": float(item["waybill_weight"] or 0),
        "product_weight": float(item["product_weight"] or 0), "ton": float(w or 0) / TON,
        "liters": float(liters or 0), "rate": float(rate or 0), "phys": float(qty_phys or 0),
        "coef60": f(product, "coef_60"), "coef20": f(product, "coef_20"),
        "coef_qc": f(product, "coef_qc"), "coef_transport": f(product, "coef_transport"),
        "market": f(product, "market_price"), "dozbolagh": f(port, "dozbolagh"),
        "freight_afn_kg": f(contract, "freight_afn_per_kg"),
        "freight_usd_kg": f(contract, "freight_usd_per_kg"),
        "license_kg": f(contract, "license_comm_per_kg"),
        "barchalan": f(contract, "barchalan_comm"), "misc_afn": f(contract, "misc_afn"),
        "misc_usd": f(contract, "misc_usd"), "per_ton_usd": f(contract, "cost_per_ton_usd"),
        "per_ton_afn": f(contract, "cost_per_ton_afn"), "sarraf": f(contract, "sarraf_comm"),
        "coef_product": f(product, "coef_product"),
        "product_value": float(w or 0) / TON * f(product, "coef_product"),
        "escort": f(contract, "escort"), "bascule": f(contract, "bascule"),
    }


FORMULA_ERRORS = []


def formula_rows(item, values):
    """ردیف‌های هزینه‌هایی که قاعده‌شان «فرمول دلخواه» است."""
    rows = []
    for t in q("SELECT * FROM cost_types WHERE active=1 AND rule='formula' ORDER BY sort, id"):
        text = (t["formula"] or "").strip() if "formula" in t.keys() else ""
        if not text:
            continue
        try:
            val = formula.evaluate(text, values)
        except formula.FormulaError as e:
            FORMULA_ERRORS.append((t["name"], str(e)))
            continue
        cur = t["currency"]
        sides = ["customer", "producer"] if t["side"] == "both" else [t["side"]]
        for sd in sides:
            rows.append(dict(
                cost_type_id=t["id"], name=t["name"], rule="formula", currency=cur, side=sd,
                amount_afn=round(val, 2) if cur == "AFN" else 0.0,
                amount_usd=round(val, 2) if cur == "USD" else 0.0,
                qty_kg=round(val, 3) if cur == "KG" else 0.0, coef=0.0, formula=text))
    return rows


def compute_rows(item):
    """تولید ردیف‌های خودکار هزینه برای یک تانکر."""
    product, port, contract, rate = ctx_for_item(item)
    w = base_weight(item)
    liters = float(item["liters"] or 0)
    if not liters:
        liters = w
    ct = (contract["calc_type"] if contract else "by_cost")
    rows = []

    def add(name, rule, currency, side, afn=0.0, usd=0.0, kg=0.0, coef=0.0, only=None):
        c = q("SELECT * FROM cost_types WHERE name=? AND active=1", (name,), one=True)
        if not c:
            return
        for s in (["customer", "producer"] if c["side"] == "both" else [c["side"]]):
            if only and s not in only:
                continue
            rows.append(dict(cost_type_id=c["id"], name=c["name"], rule=rule, currency=c["currency"],
                             side=s, amount_afn=round(afn, 2), amount_usd=round(usd, 2),
                             qty_kg=round(kg, 3), coef=round(coef, 6)))

    # قاعده‌های دلخواه کاربر (فرمول با چهار عمل اصلی) — حتی اگر کالای تانکر ثبت نشده باشد
    _phys_for_formula = (w * float(product["coef_60"])) if product is not None else 0.0
    rows.extend(formula_rows(item, formula_values(item, product, port, contract, rate,
                                                   w, liters, _phys_for_formula)))

    if product is None:
        return rows

    p60 = float(product["coef_60"])
    qty_phys = w * p60                      # kg جنسی — ۲۵۰۰۰ × ۰.۰۰۶ = ۱۵۰ کیلو
    market = float(product["market_price"])

    # ردیف‌های استاندارد کاتالوگ؛ در حالت «فی تن» بعداً سمت مشتری صفر می‌شود
    if True:
        # محصولی = تناژ × ضریب محصولی (ضریب در «کالاها» ثبت می‌شود) — هر دو سمت
        add("محصولی", "product_value", "AFN", "both",
            afn=(w / TON) * float(product["coef_product"] or 0))
        add("فواید عامه", "fawaed", "AFN", "customer", afn=liters * 2 + 1250)
        add("ف.م.ن 60 پول", "fnm60cash", "AFN", "customer",
            afn=(qty_phys / TON) * market * rate, kg=qty_phys)
        add("ف.م.ن 20 پول", "fnm20", "AFN", "customer", afn=w * float(product["coef_20"]))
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
            # اسکورت و باسکول: مبلغ توافق‌شده در قرارداد — سمت مشتری (سمت محصول‌کننده دستی/فایل)
            add("اسکورت", "contract_escort", "AFN", "customer",
                afn=float(contract["escort"] or 0), only=("customer",))
            add("باسکول", "contract_bascule", "AFN", "customer",
                afn=float(contract["bascule"] or 0), only=("customer",))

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

    # حالت «فی تن»: هزینه فی تن به‌صورت ردیف اضافه می‌شود؛ عددِ واردشده «ضریب» است
    # و مبلغ هر تانکر = ضریب × وزن ÷ ۱۰۰۰. بقیه اقلام هم ساخته و در جمع حساب می‌شوند
    # (قاعده فایل نمونه: بدهی مشتری = همه اقلام افغانی تبدیل‌شده + اقلام دالری + فی تن).
    if ct == "per_ton" and contract:
        c_usd = float(contract["cost_per_ton_usd"] or 0)
        c_afn = float(contract["cost_per_ton_afn"] or 0)
        if c_usd > 0:
            add("هزینه فی تن (دالری)", "per_ton_usd", "USD", "customer",
                usd=(w / TON) * c_usd, coef=c_usd)
        if c_afn > 0:
            add("هزینه فی تن (افغانی)", "per_ton_afn", "AFN", "customer",
                afn=(w / TON) * c_afn, coef=c_afn)
    return rows


def apply_costs(item_id):
    """بازسازی ردیف‌های خودکار؛ ردیف‌های دستی/ویرایش‌شده دست‌نخورده می‌مانند."""
    item = q("SELECT * FROM items WHERE id=?", (item_id,), one=True)
    if not item:
        return
    ex("DELETE FROM item_costs WHERE item_id=? AND manual=0", (item_id,))
    kept = {(r["cost_type_id"], r["side"]): r for r in q(
        "SELECT id, cost_type_id, side, placeholder FROM item_costs WHERE item_id=?", (item_id,))}
    made = set()
    for r in compute_rows(item):
        key = (r["cost_type_id"], r["side"])
        if key in kept:
            # ردیف «نمایشی» (placeholder) که تا حالا قاعده مقداری برایش نداشت: حالا پر می‌شود
            if int(kept[key]["placeholder"] or 0):
                ex("""UPDATE item_costs SET amount_afn=?,amount_usd=?,qty_kg=?,coef=?,manual=0,
                      placeholder=0,in_total=? WHERE id=?""",
                   (r["amount_afn"], r["amount_usd"], r["qty_kg"], r.get("coef", 0),
                    int(r.get("in_total", 1)), kept[key]["id"]))
            continue
        if key in made:
            continue
        made.add(key)
        ex("""INSERT INTO item_costs(item_id,cost_type_id,side,amount_afn,amount_usd,qty_kg,coef,manual,
              in_total,placeholder) VALUES(?,?,?,?,?,?,?,0,?,0)""",
           (item_id, r["cost_type_id"], r["side"], r["amount_afn"], r["amount_usd"], r["qty_kg"],
            r.get("coef", 0), int(r.get("in_total", 1))))
    # قاعده طلایی: هر قلم فعال کاتالوگ هزینه باید در فرم مصارف تانکر یک ردیف داشته باشد —
    # هر قاعده‌ای (دستی، .فی تن، تبدیل به دالر، فرمول دلخواه) و هر سمت. ردیفی که هیچ قاعده‌ای
    # برایش مقدار نساخت، صفر و «دستی» ساخته می‌شود تا کاربر خودش پر کند (و با بازمحاسبه پاک نشود).
    for t in q("SELECT id, side, rule FROM cost_types WHERE active=1"):
        sides = ["customer", "producer"] if t["side"] == "both" else [t["side"]]
        for sd in sides:
            if (t["id"], sd) in kept or (t["id"], sd) in made:
                continue
            made.add((t["id"], sd))
            ex("""INSERT INTO item_costs(item_id,cost_type_id,side,amount_afn,amount_usd,qty_kg,manual,
                  in_total,placeholder) VALUES(?,?,?,0,0,0,1,1,1)""", (item_id, t["id"], sd))
    recalc_invoice(item["invoice_id"])


CUSTOMER_USD_MODES = ("convert_usd", "per_ton")


def item_contract(item):
    """قرارداد تانکر (از فاکتور) و نرخ ارز همان تانکر."""
    inv = q("SELECT * FROM invoices WHERE id=?", (item["invoice_id"],), one=True) if item["invoice_id"] else None
    con = q("SELECT * FROM contracts WHERE id=?", (inv["contract_id"],), one=True) if inv and inv["contract_id"] else None
    return con, usd_rate_for(item)


PT_RULES = ("per_ton_usd", "per_ton_afn")

# قاعده‌هایی که قیمتشان «از قرارداد» گرفته می‌شود (ورود از اکسل این‌ها را از قرارداد پر می‌کند)
CONTRACT_RULES = ("contract_afn", "contract_afn_misc", "contract_usd", "freight_afn", "freight_usd",
                  "license_kg", "per_ton_usd", "per_ton_afn", "sarraf")
# اسکورت/باسکول فقط سمت مشتری از قرارداد می‌آید
CONTRACT_RULES_CUSTOMER_ONLY = ("contract_escort", "contract_bascule")


def per_ton_amount(row, weight):
    """مبلغ ردیف فی تن = ضریب × وزن ÷ 1000 (ضریب همان عددی است که کاربر وارد می‌کند)."""
    try:
        coef = float(row["coef"] or 0)
    except (KeyError, IndexError):
        coef = 0.0
    if not coef:
        # ردیف‌های قدیمی که فقط مبلغ دارند: ضریب از مبلغ حساب می‌شود
        amt = float(row["amount_usd"] or 0) + float(row["amount_afn"] or 0)
        coef = (amt / (weight / TON)) if weight else 0
    return round(coef * weight / TON, 2), round(coef, 6)


def item_totals(item_id):
    """جمع هزینه‌های یک تانکر برای مشتری و محصول‌کننده.

    قاعده (مطابق فایل نمونه «مجموع هزینه‌های هر تانکر»):
    • هر قلم هزینه با واحد خودش جمع می‌شود: افغانی ← افغانی، دالری ← دالری، کیلو ← بدهی جنسی.
    • سمت محصول‌کننده هیچ‌وقت تبدیل نمی‌شود: افغانی، دالری و جنسی جدا جمع می‌شوند.
    • سمت مشتری بر اساس نوع محاسبه قرارداد:
        - «به اساس هزینه»: افغانی‌ها افغانی، دالری‌ها دالری.
        - «تبدیل به دالر به نرخ روز»: همه اقلام افغانی با نرخ ارز همان تانکر به دالر
          تبدیل می‌شوند و با اقلام دالری جمع می‌شوند (بدهی افغانی = ۰).
        - «فی تن»: مثل حالت تبدیل به دالر، به‌علاوه هزینه فی تن (ضریب × وزن ÷ ۱۰۰۰).
          اگر فی تن افغانی باشد و سوییچ «تبدیل به دالر» خاموش، همان افغانی می‌ماند.
    """
    rows = q("""SELECT ic.*, ct.rule, ct.name, ct.currency FROM item_costs ic
                JOIN cost_types ct ON ct.id=ic.cost_type_id WHERE ic.item_id=?""", (item_id,))
    _item = q("SELECT * FROM items WHERE id=?", (item_id,), one=True)
    _con, _rate = item_contract(_item) if _item else (None, 0)
    _mode = (_con["calc_type"] if _con else "by_cost")
    _w = base_weight(_item) if _item else 0.0
    t = dict(afn_customer=0, usd_customer=0, afn_producer=0, usd_producer=0, phys_kg=0,
             afn_customer_raw=0, usd_equiv=0, rate=0, afn_per_ton=0,
             pt_usd=0, pt_afn=0, pt_coef_usd=0, pt_coef_afn=0, pt_afn_usd=0, pt_afn_conv=0,
             kg_customer=0, kg_producer=0)

    afn = {"customer": 0.0, "producer": 0.0}
    usd = {"customer": 0.0, "producer": 0.0}
    kg = {"customer": 0.0, "producer": 0.0}
    pt_afn_kept = 0.0          # فی تن افغانی که به دالر تبدیل نمی‌شود
    pt_afn_conv_sum = 0.0      # فی تن افغانی که با نرخ روز به دالر می‌رود (برای نمایش)

    for r in rows:
        if not int(r["in_total"] if "in_total" in r.keys() else 1):
            continue
        side = "producer" if r["side"] == "producer" else "customer"
        cur = (r["currency"] or "AFN").upper()
        # ردیف‌های «فی تن»: عددِ ردیف ضریب است؛ مبلغ = ضریب × وزن ÷ 1000
        if r["rule"] in PT_RULES:
            amt, coef = per_ton_amount(r, _w)
            if r["rule"] == "per_ton_usd":
                usd[side] += amt
                if side == "customer":
                    t["pt_usd"] += amt
                    t["pt_coef_usd"] = max(t["pt_coef_usd"], coef)
            else:
                if side == "customer":
                    t["pt_afn"] += amt
                    t["pt_coef_afn"] = max(t["pt_coef_afn"], coef)
                # فی تن افغانی مثل بقیه اقلام افغانی در سبد افغانی می‌نشیند و در
                # «تبدیل به دالر» با همان نرخ، همراه بقیه به دالر تبدیل می‌شود.
                afn[side] += amt
                if side == "customer" and _mode == "per_ton":
                    if _con and _con["pt_afn_to_usd"] and _rate:
                        t["pt_afn_conv"] = 1
                        pt_afn_conv_sum += amt
                    else:
                        pt_afn_kept += amt
            continue
        if cur == "KG":
            kg[side] += float(r["qty_kg"] or 0)
        elif cur == "USD":
            usd[side] += float(r["amount_usd"] or 0)
        else:
            afn[side] += float(r["amount_afn"] or 0)

    if pt_afn_conv_sum and _rate:
        t["pt_afn_usd"] = round(pt_afn_conv_sum / _rate, 2)
    # سمت محصول‌کننده: همیشه بدون تبدیل
    t["afn_producer"] = round(afn["producer"], 2)
    t["usd_producer"] = round(usd["producer"], 2)
    t["kg_producer"] = round(kg["producer"], 3)
    # بدهی جنسی مشتری (قلم کیلویی)
    t["phys_kg"] = round(kg["customer"], 3)
    t["kg_customer"] = t["phys_kg"]
    t["afn_customer_raw"] = round(afn["customer"], 2)
    t["rate"] = _rate

    if _mode == "convert_usd" or _mode == "per_ton":
        if _mode == "per_ton" and pt_afn_kept and not t["pt_afn_conv"]:
            # فی تن افغانی و سوییچ تبدیل خاموش: همه اقلام افغانی افغانی می‌مانند
            t["afn_customer"] = round(afn["customer"], 2)
            t["usd_customer"] = round(usd["customer"], 2)
            t["afn_per_ton"] = round(pt_afn_kept, 2)
        else:
            # تبدیل افغانی‌ها به دالر، مثل فایل نمونه: گرد به دالر کامل
            conv = float(round(afn["customer"] / _rate)) if _rate else 0.0
            t["usd_equiv"] = conv
            if _mode == "per_ton":
                # هزینه فی تن هم گرد به دالر کامل می‌شود
                pt_rounded = float(round(t["pt_usd"]))
                old_pt = t["pt_usd"]
                t["pt_usd"] = pt_rounded
                t["usd_customer"] = round(conv + (usd["customer"] - old_pt) + pt_rounded, 2)
            else:
                t["usd_customer"] = round(conv + usd["customer"], 2)
            t["afn_customer"] = 0.0
    else:
        t["afn_customer"] = round(afn["customer"], 2)
        t["usd_customer"] = round(usd["customer"], 2)
    return t


def recalc_invoice(invoice_id):
    if not invoice_id:
        return
    inv = q("SELECT * FROM invoices WHERE id=?", (invoice_id,), one=True)
    if not inv:
        return
    items = q("SELECT * FROM items WHERE invoice_id=? AND COALESCE(deleted_at,'')=''", (invoice_id,))
    tot = dict(afn_customer=0, usd_customer=0, afn_producer=0, usd_producer=0, kg=0, phys=0)
    for it in items:
        t = item_totals(it["id"])
        tot["afn_customer"] += t["afn_customer"]
        tot["usd_customer"] += t["usd_customer"]
        tot["afn_producer"] += t["afn_producer"]
        tot["usd_producer"] += t["usd_producer"]
        tot["kg"] += float(it["product_weight"] or 0)
        tot["phys"] += t["phys_kg"]
    # اگر قرارداد «دالری» است (تبدیل به دالر / فی تن)، مصارف و ترانشیپ افغانی هم به دالر می‌شوند
    inv_con = q("SELECT * FROM contracts WHERE id=?", (inv["contract_id"],), one=True) if inv["contract_id"] else None
    inv_usd_mode = bool(inv_con and inv_con["calc_type"] in CUSTOMER_USD_MODES)
    rates = []
    for it in items:
        _c, _r = item_contract(it)
        if _r:
            rates.append(float(_r))
    inv_rate = (sum(rates) / len(rates)) if rates else 0

    def add_customer(afn, usd):
        if inv_usd_mode and inv_rate and afn:
            tot["usd_customer"] += round(float(afn) / inv_rate, 2)
            tot["usd_customer"] += float(usd or 0)
        else:
            tot["afn_customer"] += float(afn or 0)
            tot["usd_customer"] += float(usd or 0)

    for r in q("SELECT * FROM invoice_expenses WHERE invoice_id=?", (invoice_id,)):
        if r["side"] == "customer":
            add_customer(r["amount_afn"], r["amount_usd"])
        else:
            tot["afn_producer"] += r["amount_afn"]
            tot["usd_producer"] += r["amount_usd"]
    for tr in q("SELECT * FROM tranships WHERE invoice_id=?", (invoice_id,)):
        for r in q("SELECT * FROM tranship_costs WHERE tranship_id=?", (tr["id"],)):
            if r["side"] == "customer":
                add_customer(r["amount_afn"], r["amount_usd"])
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
