"""اسکیمای دیتابیس، دسترسی و داده‌های اولیه (SQLite — بدون کتابخانه خارجی)."""
import os
import sqlite3
import hashlib
import secrets
from datetime import datetime

DB_PATH = os.environ.get("BARCHALANI_DB", os.path.join(os.path.dirname(__file__), "..", "data", "barchalani.db"))

SCHEMA = """
PRAGMA journal_mode=WAL;
PRAGMA foreign_keys=ON;

CREATE TABLE IF NOT EXISTS users(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  username TEXT UNIQUE NOT NULL,
  password TEXT NOT NULL,
  full_name TEXT NOT NULL,
  role TEXT NOT NULL,           -- admin | registrar | producer | observer | accountant
  active INTEGER NOT NULL DEFAULT 1,
  account_id INTEGER                -- برای نقش محصول‌کننده: حساب مرتبط
);

-- عکس کاربر (اختیاری) — اگر نباشد، هیچ دایره‌ای در نوار بالا نشان داده نمی‌شود
CREATE TABLE IF NOT EXISTS user_avatars(
  user_id INTEGER PRIMARY KEY REFERENCES users(id),
  mime TEXT NOT NULL DEFAULT 'image/png',
  data BLOB NOT NULL,
  updated_at TEXT DEFAULT CURRENT_TIMESTAMP
);

-- تاریخچه فعالیت‌ها: چه کسی، چه زمانی، چه کاری کرد
CREATE TABLE IF NOT EXISTS activity_log(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  ts TEXT NOT NULL,                  -- تاریخ/ساعت میلادی محلی افغانستان: YYYY-MM-DD HH:MM:SS
  jdate TEXT NOT NULL DEFAULT '',    -- همان لحظه به شمسی: 1405/09/07
  jtime TEXT NOT NULL DEFAULT '',    -- ساعت: 14:32
  user_id INTEGER,
  username TEXT DEFAULT '',
  full_name TEXT DEFAULT '',
  role TEXT DEFAULT '',
  action TEXT NOT NULL,              -- «حذف تانکر»، «ثبت فاکتور»، …
  entity TEXT DEFAULT '',            -- تانکر / فاکتور / روزنامه / …
  entity_id TEXT DEFAULT '',         -- شناسه رکورد (اگر باشد)
  summary TEXT DEFAULT '',           -- شرح دقیق: پلاک/شماره فاکتور/مبلغ
  result TEXT DEFAULT '',            -- پیام نتیجه («به سطل بازیافت رفت»)
  path TEXT DEFAULT '',              -- مسیر درخواست
  ip TEXT DEFAULT ''
);
CREATE INDEX IF NOT EXISTS idx_activity_ts ON activity_log(ts);
CREATE INDEX IF NOT EXISTS idx_activity_user ON activity_log(user_id);
CREATE INDEX IF NOT EXISTS idx_activity_entity ON activity_log(entity, entity_id);

CREATE TABLE IF NOT EXISTS settings(
  key TEXT PRIMARY KEY,
  value TEXT
);

-- حساب‌ها / طرف‌حساب‌ها
CREATE TABLE IF NOT EXISTS accounts(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  name TEXT NOT NULL UNIQUE,
  type TEXT NOT NULL,               -- customer | sarrafi | person | producer | other
  closed INTEGER NOT NULL DEFAULT 0,
  note TEXT,
  created_at TEXT DEFAULT CURRENT_TIMESTAMP
);

-- کالاها + ضرایب تعرفه
CREATE TABLE IF NOT EXISTS products(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  name TEXT NOT NULL UNIQUE,
  coef_product REAL NOT NULL DEFAULT 1,     -- ضریب محصول
  coef_60 REAL NOT NULL DEFAULT 0,          -- ضریب فیصدی ۶۰ پول (و جنسی)
  coef_20 REAL NOT NULL DEFAULT 0,          -- ضریب فیصدی ۲۰ پول
  coef_qc REAL NOT NULL DEFAULT 0,          -- ضریب کنترل کیفیت
  coef_transport REAL NOT NULL DEFAULT 0,   -- ضریب ترانسپورت
  customs_price REAL NOT NULL DEFAULT 0,    -- قیمت بار در گمرک
  customs_rate REAL NOT NULL DEFAULT 0,     -- نرخ ارز گمرک
  market_price REAL NOT NULL DEFAULT 0,     -- قیمت بار در بازار
  active INTEGER NOT NULL DEFAULT 1
);

CREATE TABLE IF NOT EXISTS ports(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  name TEXT NOT NULL UNIQUE,
  dozbolagh REAL NOT NULL DEFAULT 0,
  producer_account_id INTEGER REFERENCES accounts(id),
  active INTEGER NOT NULL DEFAULT 1
);

CREATE TABLE IF NOT EXISTS licenses(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  name TEXT NOT NULL UNIQUE,
  active INTEGER NOT NULL DEFAULT 1
);

-- قراردادها
CREATE TABLE IF NOT EXISTS contracts(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  name TEXT NOT NULL,
  party_account_id INTEGER NOT NULL REFERENCES accounts(id),
  calc_type TEXT NOT NULL DEFAULT 'by_cost',   -- by_cost | per_ton | convert_usd
  cost_per_ton_usd REAL NOT NULL DEFAULT 0,
  cost_per_ton_afn REAL NOT NULL DEFAULT 0,
  freight_afn_per_kg REAL NOT NULL DEFAULT 0,
  freight_usd_per_kg REAL NOT NULL DEFAULT 0,
  license_comm_per_kg REAL NOT NULL DEFAULT 0,
  barchalan_comm REAL NOT NULL DEFAULT 0,
  sarraf_comm REAL NOT NULL DEFAULT 0,      -- به ازای هر ۱۰۰٬۰۰۰ افغانی
  misc_afn REAL NOT NULL DEFAULT 0,
  misc_usd REAL NOT NULL DEFAULT 0,
  escort REAL NOT NULL DEFAULT 0,
  bascule REAL NOT NULL DEFAULT 0,
  physical_in_per_ton INTEGER NOT NULL DEFAULT 1,  -- در حالت فی تن، فیصدی جنسی هم حساب شود؟
  closed INTEGER NOT NULL DEFAULT 0,
  note TEXT,
  created_at TEXT DEFAULT CURRENT_TIMESTAMP
);

-- کاتالوگ هزینه‌ها (قابل افزودن/غیرفعال‌کردن)
CREATE TABLE IF NOT EXISTS cost_types(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  name TEXT NOT NULL UNIQUE,
  rule TEXT NOT NULL DEFAULT 'manual',  -- manual | ... | formula (فرمول دلخواه کاربر)
  formula TEXT NOT NULL DEFAULT '',     -- وقتی rule='formula': متن فرمول با وزن/نرخ/فی تن…
  currency TEXT NOT NULL DEFAULT 'AFN', -- AFN | USD | KG | BOTH
  side TEXT NOT NULL DEFAULT 'customer',-- customer | producer | both
  sort INTEGER NOT NULL DEFAULT 100,
  is_auto INTEGER NOT NULL DEFAULT 1,
  active INTEGER NOT NULL DEFAULT 1
);

-- فاکتور
CREATE TABLE IF NOT EXISTS invoices(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  number TEXT NOT NULL UNIQUE,
  date TEXT NOT NULL,                -- 1405/03/11
  contract_id INTEGER REFERENCES contracts(id),
  producer_account_id INTEGER REFERENCES accounts(id),
  tranship INTEGER NOT NULL DEFAULT 0,
  note TEXT,
  total_afn_customer REAL NOT NULL DEFAULT 0,
  total_usd_customer REAL NOT NULL DEFAULT 0,
  total_afn_producer REAL NOT NULL DEFAULT 0,
  total_usd_producer REAL NOT NULL DEFAULT 0,
  total_kg REAL NOT NULL DEFAULT 0,
  total_phys_kg REAL NOT NULL DEFAULT 0,
  created_by INTEGER REFERENCES users(id),
  created_at TEXT DEFAULT CURRENT_TIMESTAMP
);

-- تانکرها (اقلام فاکتور)
CREATE TABLE IF NOT EXISTS items(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  invoice_id INTEGER REFERENCES invoices(id),
  date TEXT NOT NULL,
  inquiry_no TEXT,
  waybill_no TEXT,
  driver_name TEXT,
  driver_phone TEXT,
  plate TEXT,
  product_id INTEGER REFERENCES products(id),
  port_id INTEGER REFERENCES ports(id),
  license_id INTEGER REFERENCES licenses(id),
  cargo_owner_id INTEGER REFERENCES accounts(id),   -- مالک بار
  producer_account_id INTEGER REFERENCES accounts(id),
  waybill_weight REAL NOT NULL DEFAULT 0,
  product_weight REAL NOT NULL DEFAULT 0,
  liters REAL NOT NULL DEFAULT 0,
  origin TEXT,
  cargo_is_customer INTEGER NOT NULL DEFAULT 1,     -- بار مال مشتری؟
  charge_on_waybill INTEGER NOT NULL DEFAULT 0,     -- هزینه بر اساس وزن بارنامه؟
  usd_rate REAL NOT NULL DEFAULT 0,                 -- نرخ ارز روز
  note TEXT,
  created_by INTEGER REFERENCES users(id),
  created_at TEXT DEFAULT CURRENT_TIMESTAMP
);

-- هزینه‌های هر تانکر
CREATE TABLE IF NOT EXISTS item_costs(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  item_id INTEGER NOT NULL REFERENCES items(id) ON DELETE CASCADE,
  cost_type_id INTEGER NOT NULL REFERENCES cost_types(id),
  side TEXT NOT NULL DEFAULT 'customer',
  amount_afn REAL NOT NULL DEFAULT 0,
  amount_usd REAL NOT NULL DEFAULT 0,
  qty_kg REAL NOT NULL DEFAULT 0,
  manual INTEGER NOT NULL DEFAULT 0,
  note TEXT
);

-- مصارف متفرقه فاکتور (مستقل از تانکر)
CREATE TABLE IF NOT EXISTS invoice_expenses(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  invoice_id INTEGER NOT NULL REFERENCES invoices(id) ON DELETE CASCADE,
  date TEXT,
  cost_type_id INTEGER REFERENCES cost_types(id),
  side TEXT NOT NULL DEFAULT 'customer',
  amount_afn REAL NOT NULL DEFAULT 0,
  amount_usd REAL NOT NULL DEFAULT 0,
  note TEXT
);

-- ترانشیپ
CREATE TABLE IF NOT EXISTS tranships(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  invoice_id INTEGER NOT NULL REFERENCES invoices(id) ON DELETE CASCADE,
  date TEXT,
  plate TEXT,
  driver_name TEXT,
  driver_phone TEXT,
  weight REAL NOT NULL DEFAULT 0,
  note TEXT
);

CREATE TABLE IF NOT EXISTS tranship_costs(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  tranship_id INTEGER NOT NULL REFERENCES tranships(id) ON DELETE CASCADE,
  cost_type_id INTEGER REFERENCES cost_types(id),
  side TEXT NOT NULL DEFAULT 'customer',
  amount_afn REAL NOT NULL DEFAULT 0,
  amount_usd REAL NOT NULL DEFAULT 0,
  note TEXT
);

-- روزنامه
CREATE TABLE IF NOT EXISTS journal(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  date TEXT NOT NULL,
  note TEXT,
  debit_account_id INTEGER NOT NULL REFERENCES accounts(id),
  credit_account_id INTEGER NOT NULL REFERENCES accounts(id),
  amount_afn REAL NOT NULL DEFAULT 0,
  amount_usd REAL NOT NULL DEFAULT 0,
  contract_id INTEGER REFERENCES contracts(id),
  invoice_id INTEGER REFERENCES invoices(id),
  created_by INTEGER REFERENCES users(id),
  created_at TEXT DEFAULT CURRENT_TIMESTAMP
);

-- رسیدات فیصدی مواد نفت (جنسی)
CREATE TABLE IF NOT EXISTS oil_receipts(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  date TEXT NOT NULL,
  note TEXT,
  debit_account_id INTEGER NOT NULL REFERENCES accounts(id),
  credit_account_id INTEGER NOT NULL REFERENCES accounts(id),
  qty_kg REAL NOT NULL DEFAULT 0,
  contract_id INTEGER REFERENCES contracts(id),
  invoice_id INTEGER REFERENCES invoices(id),
  created_by INTEGER REFERENCES users(id)
);

CREATE TABLE IF NOT EXISTS exchange_rates(
  date TEXT PRIMARY KEY,      -- 1405/03/11
  usd_afn REAL NOT NULL
);

CREATE TABLE IF NOT EXISTS audit_log(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  at TEXT DEFAULT CURRENT_TIMESTAMP,
  user_id INTEGER,
  action TEXT,
  entity TEXT,
  entity_id INTEGER,
  detail TEXT
);

CREATE INDEX IF NOT EXISTS ix_items_invoice ON items(invoice_id);
CREATE TABLE IF NOT EXISTS item_field_defs(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  name TEXT NOT NULL UNIQUE,
  ftype TEXT NOT NULL DEFAULT 'text',        -- text | num | date | select | check
  options TEXT DEFAULT '',                   -- برای نوع انتخابی: گزینه‌ها با ویرگول
  unit TEXT DEFAULT '',
  required INTEGER NOT NULL DEFAULT 0,
  show_in_list INTEGER NOT NULL DEFAULT 1,
  sort INTEGER NOT NULL DEFAULT 100,
  active INTEGER NOT NULL DEFAULT 1,
  note TEXT DEFAULT '',
  created_at TEXT DEFAULT (datetime('now'))
);
CREATE TABLE IF NOT EXISTS import_batches(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  token TEXT NOT NULL UNIQUE,
  kind TEXT DEFAULT 'items',
  payload TEXT DEFAULT '',
  created_at TEXT DEFAULT (datetime('now'))
);
CREATE TABLE IF NOT EXISTS item_field_values(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  item_id INTEGER NOT NULL,
  field_id INTEGER NOT NULL,
  value TEXT DEFAULT '',
  UNIQUE(item_id, field_id)
);
CREATE INDEX IF NOT EXISTS ix_costs_item ON item_costs(item_id);
CREATE INDEX IF NOT EXISTS ix_journal_date ON journal(date);
"""


def connect():
    os.makedirs(os.path.dirname(os.path.abspath(DB_PATH)), exist_ok=True)
    con = sqlite3.connect(DB_PATH)
    con.row_factory = sqlite3.Row
    con.execute("PRAGMA foreign_keys=ON")
    return con


def q(sql, args=(), one=False):
    with connect() as con:
        cur = con.execute(sql, args)
        rows = cur.fetchall()
        return (rows[0] if rows else None) if one else rows


def ex(sql, args=()):
    with connect() as con:
        cur = con.execute(sql, args)
        con.commit()
        return cur.lastrowid


def hash_pw(pw, salt=None):
    salt = salt or secrets.token_hex(8)
    h = hashlib.pbkdf2_hmac("sha256", pw.encode(), salt.encode(), 60000).hex()
    return "%s$%s" % (salt, h)


def check_pw(pw, stored):
    try:
        salt, _ = stored.split("$", 1)
    except ValueError:
        return False
    return secrets.compare_digest(hash_pw(pw, salt), stored)


MIGRATIONS = [
    # سطل بازیافت تانکرها: حذف نرم (هیچ تانکری واقعاً پاک نمی‌شود)
    ("items", "deleted_at", "TEXT DEFAULT ''"),
    ("items", "deleted_by", "TEXT DEFAULT ''"),
    ("contracts", "physical_in_per_ton", "INTEGER NOT NULL DEFAULT 1"),
    ("invoices", "closed", "INTEGER NOT NULL DEFAULT 0"),
    ("item_field_defs", "print_inv", "INTEGER NOT NULL DEFAULT 1"),
    # ضریب «فی تن» روی هر ردیف هزینه: مبلغ = ضریب × وزن ÷ 1000
    ("item_costs", "coef", "REAL NOT NULL DEFAULT 0"),
    ("contracts", "pt_afn_to_usd", "INTEGER NOT NULL DEFAULT 1"),
    # آخرین حضور کاربر (برای نمایش «آنلاین‌ها»)
    ("users", "last_seen", "TEXT DEFAULT ''"),
    ("users", "last_page", "TEXT DEFAULT ''"),
    # قاعده محاسبه دلخواه: کاربر با + - * / و متغیرها فرمول می‌نویسد
    ("cost_types", "formula", "TEXT NOT NULL DEFAULT ''"),
    # آیا این ردیف در جمع هزینه‌های تانکر حساب شود؟ (۰ = فقط نمایش/اطلاع)
    ("item_costs", "in_total", "INTEGER NOT NULL DEFAULT 1"),
    # ردیف «نمایشی» که قاعده هنوز برایش مقداری نساخته؛ اگر قاعده بعداً مقدار ساخت، پر می‌شود
    ("item_costs", "placeholder", "INTEGER NOT NULL DEFAULT 0"),
]


ITEM_FIELD_SEEDS = [
    # name, ftype, unit, sort, show_in_list, note
    ("پلیت ترانشیپ", "text", "", 20, 1, "پلیت موتر ترانشیپ‌شده"),
]


def migrate(con):
    """ستون‌ها/جدول‌های جدید را به دیتابیس‌های قدیمی اضافه می‌کند."""
    for table, col, decl in MIGRATIONS:
        cols = [r[1] for r in con.execute("PRAGMA table_info(%s)" % table)]
        if cols and col not in cols:
            con.execute("ALTER TABLE %s ADD COLUMN %s %s" % (table, col, decl))
    # قاعده‌های تازه (فقط روی ردیف‌هایی که کاربر عوض نکرده است): محصولی از ضریب محصول،
    # اسکورت/باسکول از قرارداد
    for _name, _rule in (("محصولی", "product_value"), ("اسکورت", "contract_escort"),
                         ("باسکول", "contract_bascule")):
        con.execute("UPDATE cost_types SET rule=? WHERE name=? AND rule='manual'", (_rule, _name))
    # کاتالوگ مشخصات تانکر: فیلدهای پیش‌فرضی که در نسخه‌های قدیمی نبودند
    for name, ftype, unit, sort, in_list, note in ITEM_FIELD_SEEDS:
        con.execute("""INSERT INTO item_field_defs(name,ftype,unit,sort,show_in_list,active,note)
                       SELECT ?,?,?,?,?,1,?
                       WHERE NOT EXISTS(SELECT 1 FROM item_field_defs WHERE name=?)""",
                    (name, ftype, unit, sort, in_list, note, name))


PERSIAN_DIGITS = "۰۱۲۳۴۵۶۷۸۹"
ARABIC_DIGITS = "٠١٢٣٤٥٦٧٨٩"


def latinize_digits(text):
    """ارقام فارسی/عربی را به لاتین تبدیل می‌کند."""
    if not text:
        return text
    return text.translate(str.maketrans(PERSIAN_DIGITS + ARABIC_DIGITS, "0123456789" * 2))


def latinize_labels(con):
    """برچسب‌های سیستمی (نام کاتالوگ هزینه و فیلدهای مشخصات تانکر) را با ارقام لاتین می‌کند."""
    for table, col in (("cost_types", "name"), ("products", "name"), ("item_field_defs", "label")):
        try:
            rows = con.execute("SELECT id, %s FROM %s" % (col, table)).fetchall()
        except Exception:
            continue
        for rid, val in rows:
            new = latinize_digits(val)
            if new != val:
                con.execute("UPDATE %s SET %s=? WHERE id=?" % (table, col), (new, rid))


def init_db():
    with connect() as con:
        con.executescript(SCHEMA)
        migrate(con)
        latinize_labels(con)
        con.commit()
    if not q("SELECT id FROM users LIMIT 1"):
        seed()


COST_TYPES = [
    # name, rule, currency, side, sort, is_auto
    # قاعده: تقریباً همه هزینه‌هایی که مشتری بدهکار می‌شود، محصول‌کننده بستانکار می‌شود
    # (side='both') — به‌جز کمیسیون بارچالان که اجرت کار ما است و فقط سمت مشتری می‌ماند.
    ("محصولی", "product_value", "AFN", "both", 10, 0),
    ("فواید عامه", "fawaed", "AFN", "both", 20, 1),
    ("ف.م.ن 60 پول", "fnm60cash", "AFN", "both", 30, 1),
    ("فیصدی جنسی (کیلو)", "physical", "KG", "customer", 35, 1),
    ("ف.م.ن 20 پول", "fnm20", "AFN", "both", 40, 1),
    ("کنترل کیفیت", "qc", "AFN", "both", 50, 1),
    ("دوزبلاغ", "dozbolagh", "AFN", "both", 60, 1),
    ("ترانسپورت", "transport", "AFN", "both", 70, 1),
    ("کرایه افغانی", "freight_afn", "AFN", "both", 80, 1),
    ("کرایه دالری", "freight_usd", "USD", "both", 85, 1),
    ("کمیسیون جواز (فی کیلو)", "license_kg", "AFN", "both", 90, 1),
    ("کمیسیون بارچالان", "contract_afn", "AFN", "customer", 100, 1),
    ("متفرقه (افغانی)", "contract_afn_misc", "AFN", "both", 110, 1),
    ("متفرقه (دالری)", "contract_usd", "USD", "both", 115, 1),
    ("کمیسیون صراف", "sarraf", "AFN", "both", 120, 1),
    ("هزینه فی تن (دالری)", "per_ton_usd", "USD", "customer", 125, 1),
    ("هزینه فی تن (افغانی)", "per_ton_afn", "AFN", "customer", 130, 1),
    # دستی — کاربر (یا ورود گروهی از اکسل) مبلغ را می‌دهد
    ("خدمات بندری", "manual", "AFN", "both", 200, 0),
    ("فیس ورود و توقیفی", "manual", "AFN", "both", 205, 0),
    ("خدمات خط آهن", "manual", "AFN", "both", 210, 0),
    ("کش کردن واگن", "manual", "AFN", "both", 215, 0),
    ("فورم انتقال", "manual", "AFN", "both", 220, 0),
    ("اسناد برگشتی", "manual", "AFN", "both", 225, 0),
    ("اسکورت", "contract_escort", "AFN", "both", 230, 0),
    ("باسکول", "contract_bascule", "AFN", "both", 235, 0),
    ("شب‌خواب", "manual", "AFN", "both", 240, 0),
    ("کمیسیون بانک", "manual", "AFN", "both", 245, 0),
    ("متفرقه دستی", "manual", "AFN", "both", 250, 0),
]

PRODUCTS = [
    # name, coef_product, coef60, coef20, coef_qc, coef_transport, customs_price, customs_rate, market_price
    ("گاز مایع", 1, 0.006, 0.2, 0.005, -0.13, 500, 66.66, 680),
    ("پطرول", 1, 0.006, 0.2, 0.005, -0.13, 620, 66.66, 780),
    ("دیزل", 1, 0.006, 0.2, 0.005, -0.13, 600, 66.66, 760),
    ("تی سی 1 (TC1)", 1, 0.006, 0.2, 0.005, -0.13, 580, 66.66, 720),
    ("بیس آیل", 1, 0.006, 0.2, 0.005, -0.13, 450, 66.66, 640),
]


def seed():
    with connect() as con:
        c = con.cursor()
        # کاربران
        users = [
            ("admin", "admin123", "مدیر سیستم", "admin"),
            ("registrar", "reg123", "ثبت‌کننده مرز", "registrar"),
            ("producer", "prod123", "محصول‌کننده", "producer"),
            ("observer", "obs123", "ناظر", "observer"),
            ("accountant", "acc123", "حسابدار", "accountant"),
        ]
        for un, pw, fn, role in users:
            c.execute("INSERT INTO users(username,password,full_name,role) VALUES(?,?,?,?)",
                      (un, hash_pw(pw), fn, role))

        # حساب‌ها
        accs = [("شرکت محمدی", "customer"), ("شرکت مرادی", "customer"), ("شرکت الف", "customer"),
                ("صرافی محمدی", "sarrafi"), ("صرافی حاجی رحیم", "sarrafi"),
                ("کارمند تورغندی", "producer"), ("کارمند روزنک", "producer"),
                ("علی رضا (راننده)", "person")]
        for n, t in accs:
            c.execute("INSERT INTO accounts(name,type) VALUES(?,?)", (n, t))

        prod_acc = c.execute("SELECT id FROM accounts WHERE name='کارمند تورغندی'").fetchone()[0]
        cust_acc = c.execute("SELECT id FROM accounts WHERE name='شرکت محمدی'").fetchone()[0]

        c.execute("INSERT INTO ports(name,dozbolagh,producer_account_id) VALUES(?,?,?)",
                  ("تورغندی", 6260, prod_acc))
        c.execute("INSERT INTO ports(name,dozbolagh) VALUES(?,?)", ("اسلام قلعه", 5800))
        c.execute("INSERT INTO ports(name,dozbolagh) VALUES(?,?)", ("روزنک", 5400))
        c.execute("INSERT INTO ports(name,dozbolagh) VALUES(?,?)", ("حیرتان", 6000))

        for n in ["برادران مرادی", "اعتماد نفت پطرولیم"]:
            c.execute("INSERT INTO licenses(name) VALUES(?)", (n,))

        for p in PRODUCTS:
            c.execute("""INSERT INTO products(name,coef_product,coef_60,coef_20,coef_qc,coef_transport,
                         customs_price,customs_rate,market_price) VALUES(?,?,?,?,?,?,?,?,?)""", p)

        for ct in COST_TYPES:
            c.execute("""INSERT INTO cost_types(name,rule,currency,side,sort,is_auto)
                         VALUES(?,?,?,?,?,?)""", ct)

        c.execute("""INSERT INTO contracts(name,party_account_id,calc_type,cost_per_ton_usd,cost_per_ton_afn,
                     freight_afn_per_kg,freight_usd_per_kg,license_comm_per_kg,barchalan_comm,sarraf_comm,
                     misc_afn,misc_usd,escort,bascule,note)
                     VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                  ("گاز شرکت مرادی", cust_acc, "by_cost", 90, 5850, 1.3, 0.02, 0.005, 1500, 300,
                   1500, 20, 500, 1000, "قرارداد نمونه"))



        # تنظیمات (سربرگ و فوتر فاکتور)
        for k, v in [("company_name", "شرکت بارچالانی"), ("company_phone", "0700 000 000"),
                     ("company_email", "info@example.com"), ("company_address", "هرات، افغانستان"),
                     ("invoice_title", "فاکتور خدمات بارچالانی"),
                     ("footer_text", "از همکاری شما سپاسگزاریم."), ("logo", ""),
                     ("invoice_prefix", "SM"), ("sarraf_base", "100000"), ("lock_date", "")]:
            c.execute("INSERT OR REPLACE INTO settings(key,value) VALUES(?,?)", (k, v))

        # نرخ ارز نمونه
        c.execute("INSERT OR REPLACE INTO exchange_rates(date,usd_afn) VALUES(?,?)", ("1405/03/11", 65))
        con.commit()
