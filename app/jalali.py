"""تبدیل تاریخ هجری شمسی <-> میلادی (بدون کتابخانه خارجی)."""
from datetime import date, datetime, timedelta, timezone

AFG_TZ = timezone(timedelta(hours=4, minutes=30))
MONTHS = ["حمل", "ثور", "جوزا", "سرطان", "اسد", "سنبله",
          "میزان", "عقرب", "قوس", "جدی", "دلو", "حوت"]
DAYS = ["شنبه", "یکشنبه", "دوشنبه", "سه‌شنبه", "چهارشنبه", "پنجشنبه", "جمعه"]


def g2j(gy, gm, gd):
    g_d_m = [0, 31, 59, 90, 120, 151, 181, 212, 243, 273, 304, 334]
    if gy > 1600:
        jy = 979
        gy -= 1600
    else:
        jy = 0
        gy -= 621
    gy2 = gy + 1 if gm > 2 else gy
    days = (365 * gy) + ((gy2 + 3) // 4) - ((gy2 + 99) // 100) + ((gy2 + 399) // 400) \
        - 80 + gd + g_d_m[gm - 1]
    jy += 33 * (days // 12053)
    days %= 12053
    jy += 4 * (days // 1461)
    days %= 1461
    if days > 365:
        jy += (days - 1) // 365
        days = (days - 1) % 365
    if days < 186:
        jm = days // 31 + 1
        jd = days % 31 + 1
    else:
        jm = (days - 186) // 30 + 7
        jd = (days - 186) % 30 + 1
    return jy, jm, jd


def j2g(jy, jm, jd):
    """جست‌وجوی دودویی روی تاریخ میلادی — همیشه با g2j هم‌خوان است."""
    lo = date(jy + 620, 1, 1)
    hi = date(jy + 623, 12, 31)
    target = (jy, jm, jd)
    while lo <= hi:
        mid = lo + (hi - lo) // 2
        cur = g2j(mid.year, mid.month, mid.day)
        if cur == target:
            return mid
        if cur < target:
            lo = mid + timedelta(days=1)
        else:
            hi = mid - timedelta(days=1)
    raise ValueError("تاریخ شمسی نامعتبر: %s/%s/%s" % (jy, jm, jd))


def today_g():
    return datetime.now(AFG_TZ).date()


def today_j():
    d = today_g()
    return g2j(d.year, d.month, d.day)


def fmt(j):
    """(1405,3,11) -> '1405/03/11'"""
    if not j:
        return "—"
    return "%04d/%02d/%02d" % (j[0], j[1], j[2])


def parse(s):
    """'1405/3/11' یا '1405-03-11' -> (1405,3,11)"""
    if not s:
        return today_j()
    s = str(s).strip().replace("-", "/").replace(".", "/")
    parts = [p for p in s.split("/") if p != ""]
    if len(parts) != 3:
        raise ValueError("قالب تاریخ باید ۱۴۰۵/۰۳/۱۱ باشد")
    y, m, d = (int(p) for p in parts)
    if not (1 <= m <= 12 and 1 <= d <= 31):
        raise ValueError("تاریخ نامعتبر")
    j2g(y, m, d)  # اعتبارسنجی
    return (y, m, d)


def key(j):
    """کلید قابل مقایسه مرتب‌سازی: 14050311"""
    return j[0] * 10000 + j[1] * 100 + j[2]


def month_len(jy, jm):
    return 31 if jm <= 6 else (30 if jm <= 11 else (30 if leap(jy) else 29))


def leap(jy):
    """سال کبیسه شمسی (چرخه ۳۳ ساله) — حوت ۳۰ روز"""
    return (jy % 33) in (1, 5, 9, 13, 17, 22, 26, 30)


def month_name(jm):
    return MONTHS[jm - 1]


def period_of(j):
    """دوره مالی یک‌ماهه: '1405/03'"""
    return "%04d/%02d" % (j[0], j[1])


def fiscal_year(j):
    return j[0]


def fy_range(jy):
    return ("%04d/01/01" % jy, "%04d/12/%02d" % (jy, month_len(jy, 12)))


def in_range(j, start, end):
    k = key(j)
    return key(start) <= k <= key(end)
