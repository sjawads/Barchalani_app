"""موتور فرمول دلخواه هزینه — کاربر با چهار عمل اصلی (+ − × ÷) و پرانتز قاعده می‌سازد.

نمونه‌ها:
    وزن * 2 + 1250
    (وزن / 1000) * فی_تن_دالری
    لیتراژ * 3 + دوزبلاغ
    جنسی * قیمت_بازار * نرخ_ارز / 1000

این ماژول هیچ‌وقت از eval استفاده نمی‌کند: متن به توکن می‌شکند و با یک تحلیل‌گر
کوچک (recursive descent) حساب می‌شود، پس فقط عدد، متغیرهای مجاز، پرانتز و چهار
عمل اصلی اجرا می‌شوند.
"""
import re

from db import latinize_digits

# کلید لاتین → (برچسب فارسی، توضیح، نام‌های دیگرِ قابل قبول در فرمول)
VARS = {
    "weight": ("وزن", "وزن مبنای هزینه (کیلو) — وزن محصولی، یا وزن بارنامه اگر هزینه روی بارنامه باشد",
               ["وزن", "وزن_مبنا", "وزنمبنا", "w"]),
    "waybill_weight": ("وزن_بارنامه", "وزن بارنامه (کیلو)", ["وزن_بارنامه", "وزنبارنامه", "wb"]),
    "product_weight": ("وزن_محصولی", "وزن محصولی (کیلو)", ["وزن_محصولی", "وزنمحصولی", "wp"]),
    "ton": ("تن", "وزن مبنا به تن (وزن ÷ 1000)", ["تن", "t", "ton"]),
    "liters": ("لیتراژ", "لیتراژ تانکر", ["لیتراژ", "لیتر", "l"]),
    "rate": ("نرخ_ارز", "نرخ دالر به افغانی همان روز", ["نرخ_ارز", "نرخارز", "نرخ", "rate"]),
    "phys": ("جنسی", "کیلو جنسی (وزن × ضریب 60 پول)", ["جنسی", "فیصدی_جنسی", "فیصدیجنسی", "phys"]),
    "coef60": ("ضریب_60", "ضریب 60 پول محصول", ["ضریب_60", "ضریب60", "c60"]),
    "coef20": ("ضریب_20", "ضریب 20 پول محصول", ["ضریب_20", "ضریب20", "c20"]),
    "coef_qc": ("ضریب_کنترل", "ضریب کنترل کیفیت محصول", ["ضریب_کنترل", "ضریبکنترل", "cqc"]),
    "coef_transport": ("ضریب_ترانسپورت", "ضریب ترانسپورت محصول",
                       ["ضریب_ترانسپورت", "ضریباترانسپورت", "ctr"]),
    "market": ("قیمت_بازار", "قیمت بازار (قیمت_بازار محصول)", ["قیمت_بازار", "قیمتبازار", "market"]),
    "dozbolagh": ("دوزبلاغ", "دوزبلاغ بندرِ همان تانکر", ["دوزبلاغ", "dozbolagh"]),
    "freight_afn_kg": ("کرایه_افغانی", "کرایه افغانی فی کیلو (از قرارداد)",
                       ["کرایه_افغانی", "کرایه_افغانی_فی_کیلو", "کرایه افغانی فی کیلو", "freight_afn"]),
    "freight_usd_kg": ("کرایه_دالری", "کرایه دالری فی کیلو (از قرارداد)",
                       ["کرایه_دالری", "کرایه_دالری_فی_کیلو", "کرایه دالری فی کیلو", "freight_usd"]),
    "license_kg": ("کمیسیون_جواز", "کمیسیون جواز فی کیلو (از قرارداد)",
                   ["کمیسیون_جواز", "کمیسیون_جواز_فی_کیلو", "license_kg"]),
    "barchalan": ("کمیسیون_بارچالان", "کمیسیون بارچالان (ثابت قرارداد)",
                  ["کمیسیون_بارچالان", "بارچالان", "barchalan"]),
    "misc_afn": ("متفرقه_افغانی", "متفرقه افغانی قرارداد", ["متفرقه_افغانی", "misc_afn"]),
    "misc_usd": ("متفرقه_دالری", "متفرقه دالری قرارداد", ["متفرقه_دالری", "misc_usd"]),
    "per_ton_usd": ("فی_تن_دالری", "هزینه فی تن دالری قرارداد", ["فی_تن_دالری", "فی_تن_دالر", "per_ton_usd"]),
    "per_ton_afn": ("فی_تن_افغانی", "هزینه فی تن افغانی قرارداد", ["فی_تن_افغانی", "per_ton_afn"]),
    "sarraf": ("ضریب_صراف", "ضریب کمیسیون صراف قرارداد", ["ضریب_صراف", "صراف", "sarraf"]),
}

# نام فارسی هر کلید (برای نمایش در فرم‌ها و پیام‌ها)
LABELS = {k: v[0] for k, v in VARS.items()}


def _plain(s):
    """ارقام لاتین + حذف نیم‌فاصله/فاصله + یکسان‌سازی علامت‌های ریاضی."""
    s = latinize_digits(s or "")
    s = (s.replace("\u200c", "").replace("\u200f", "").replace("\u200e", "")
          .replace("\u00a0", ""))
    for a, b in (("×", "*"), ("✕", "*"), ("·", "*"), ("٭", "*"), ("÷", "/"), ("∕", "/"),
                 ("−", "-"), ("–", "-"), ("—", "-"), ("٫", "."), ("،", ""), (",", ""),
                 ("٬", ""), (" ", ""), ("\t", ""), ("\n", ""), ("\r", "")):
        s = s.replace(a, b)
    return s


# نام فارسی/لاتین → کلید داخلی
_ALIASES = {}
for _key, (_label, _desc, _names) in VARS.items():
    for _n in list(_names) + [_label]:
        _ALIASES[_plain(_n)] = _key
_ALIASES["_"] = ""


class FormulaError(ValueError):
    """متن فرمول نادرست است؛ پیام فارسی برای نمایش به کاربر."""


NUM_RE = re.compile(r"\d+(?:\.\d+)?|\.\d+")


def tokenize(text):
    s = _plain(text)
    tokens = []
    i = 0
    n = len(s)
    while i < n:
        ch = s[i]
        if ch in "+-*/()":
            tokens.append(ch)
            i += 1
            continue
        m = NUM_RE.match(s, i)
        if m:
            tokens.append(float(m.group(0)))
            i = m.end()
            continue
        # متغیر: هر چیزی تا عملگر بعدی
        j = i
        while j < n and s[j] not in "+-*/()":
            j += 1
        name = s[i:j]
        tokens.append(("name", name))
        i = j
    return tokens


class _Parser:
    def __init__(self, tokens, values):
        self.t = tokens
        self.i = 0
        self.values = values or {}
        self.used = []

    def peek(self):
        return self.t[self.i] if self.i < len(self.t) else None

    def take(self):
        tok = self.peek()
        self.i += 1
        return tok

    def parse(self):
        if not self.t:
            raise FormulaError("فرمول خالی است.")
        val = self.expr()
        if self.i != len(self.t):
            raise FormulaError("بخش اضافی در فرمول: «%s» — عملگرها را بررسی کنید."
                               % self.t[self.i] if isinstance(self.t[self.i], str)
                               else "بخش اضافی در فرمول.")
        return val

    def expr(self):
        val = self.term()
        while self.peek() in ("+", "-"):
            op = self.take()
            rhs = self.term()
            val = val + rhs if op == "+" else val - rhs
        return val

    def term(self):
        val = self.factor()
        while self.peek() in ("*", "/"):
            op = self.take()
            rhs = self.factor()
            if op == "*":
                val = val * rhs
            else:
                if rhs == 0:
                    raise FormulaError("تقسیم بر صفر در فرمول — مقدار مخرج صفر است.")
                val = val / rhs
        return val

    def factor(self):
        tok = self.peek()
        if tok is None:
            raise FormulaError("فرمول ناقص است (آخر آن یک عملگر یا پرانتز مانده).")
        if tok == "-":
            self.take()
            return -self.factor()
        if tok == "+":
            self.take()
            return self.factor()
        if tok == "(":
            self.take()
            val = self.expr()
            if self.peek() != ")":
                raise FormulaError("پرانتز باز مانده است؛ تعداد «(» و «)» باید برابر باشد.")
            self.take()
            return val
        self.take()
        if isinstance(tok, float):
            return tok
        if isinstance(tok, tuple) and tok[0] == "name":
            key = _ALIASES.get(tok[1])
            if not key:
                raise FormulaError("متغیر «%s» شناخته نشد؛ فقط از متغیرهای فهرست پایین استفاده کنید."
                                   % tok[1])
            self.used.append(key)
            try:
                return float(self.values.get(key, 0) or 0)
            except (TypeError, ValueError):
                return 0.0
        raise FormulaError("علامت «%s» در فرمول مجاز نیست؛ فقط + - * / و پرانتز." % str(tok))


def evaluate(text, values=None):
    """مقدار عددی فرمول را برمی‌گرداند (خطای FormulaError با پیام فارسی)."""
    if not (text or "").strip():
        raise FormulaError("فرمول خالی است.")
    p = _Parser(tokenize(text), values)
    val = p.parse()
    if val != val or val in (float("inf"), float("-inf")):
        raise FormulaError("نتیجه فرمول عدد معتبر نیست.")
    return round(float(val), 4)


def used_vars(text):
    """فهرست متغیرهایی که در فرمول به کار رفته‌اند (برای نمایش)."""
    keys = []
    for tok in tokenize(text):
        if isinstance(tok, tuple) and tok[0] == "name":
            k = _ALIASES.get(tok[1])
            if k and k not in keys:
                keys.append(k)
    return keys


SAMPLE = {
    "weight": 25000.0, "waybill_weight": 25000.0, "product_weight": 25050.0, "ton": 25.0,
    "liters": 25000.0, "rate": 65.0, "phys": 150.0, "coef60": 0.006, "coef20": 0.002,
    "coef_qc": 0.001, "coef_transport": 0.012, "market": 900.0, "dozbolagh": 3000.0,
    "freight_afn_kg": 5.0, "freight_usd_kg": 0.08, "license_kg": 0.5, "barchalan": 2000.0,
    "misc_afn": 500.0, "misc_usd": 10.0, "per_ton_usd": 120.0, "per_ton_afn": 7000.0,
    "sarraf": 0.5,
}


def check(text):
    """اعتبارسنجی فرمول با مقادیر نمونه — (ok, پیام یا نتیجه)."""
    try:
        val = evaluate(text, SAMPLE)
    except FormulaError as e:
        return False, str(e)
    return True, val


def variables_rows():
    """جدول راهنما: (برچسب، نام‌های قابل نوشتن، توضیح)."""
    rows = []
    for key, (label, desc, names) in VARS.items():
        rows.append((label, "، ".join(names[:2]), desc))
    return rows
