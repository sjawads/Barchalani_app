"""سرور برنامه حسابداری بارچالانی — Python stdlib + SQLite (بدون وابستگی خارجی)."""
import csv
import io
import os
import re
import json
import secrets
import urllib.parse
from html.parser import HTMLParser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

import jalali as J
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from db import q, ex, init_db, connect, check_pw, latinize_digits
import calc
import formula

HOST = os.environ.get("BARCHALANI_HOST", "0.0.0.0")
PORT = int(os.environ.get("BARCHALANI_PORT", "8000"))
SESSIONS = {}   # token -> user dict

ROLE_LABEL = {
    "admin": "مدیر سیستم",
    "registrar": "ثبت‌کننده (مرز)",
    "producer": "محصول‌کننده",
    "observer": "ناظر",
    "accountant": "حسابدار",
}

# دسترسی‌ها: هر نقش چه کارهایی می‌تواند بکند
PERMS = {
    "admin": {"masters", "invoice", "item", "cost", "journal", "oil", "report", "user", "delete", "settings"},
    "accountant": {"invoice", "item", "cost", "journal", "oil", "report"},
    "registrar": {"item"},
    "producer": {"cost", "report"},
    "observer": {"report"},
}


def can(user, action):
    return bool(user) and action in PERMS.get(user["role"], set())

def can_read(u, action):
    """خواندن: ناظر همه‌چیز را می‌بیند، بقیه نیاز به دسترسی همان بخش دارند."""
    if not u:
        return False
    if u["role"] == "observer":
        return True
    return can(u, action)


def guard_read(u, action, label):
    if not can_read(u, action):
        return ("html", layout(u, "دسترسی", '<div class="err">نقش شما (%s) به %s دسترسی ندارد.</div>'
                               % (esc(ROLE_LABEL.get(u["role"], u["role"])), esc(label))))
    return None




# ─────────────────────────── قالب HTML ───────────────────────────
def esc(v):
    if v is None:
        return ""
    return (str(v).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            .replace('"', "&quot;"))


def money(v):
    try:
        v = float(v or 0)
    except (TypeError, ValueError):
        return "0"
    return "{:,.0f}".format(v) if abs(v) >= 1 else ("{:,.3f}".format(v).rstrip("0").rstrip("."))


FONT_CSS = """
@font-face{font-family:Vazirmatn;src:url('/static/fonts/Vazirmatn-Regular.woff2') format('woff2');
  font-weight:400;font-style:normal;font-display:swap}
@font-face{font-family:Vazirmatn;src:url('/static/fonts/Vazirmatn-Medium.woff2') format('woff2');
  font-weight:500;font-style:normal;font-display:swap}
@font-face{font-family:Vazirmatn;src:url('/static/fonts/Vazirmatn-Bold.woff2') format('woff2');
  font-weight:700;font-style:normal;font-display:swap}
"""

CSS = FONT_CSS + """
:root{--bg:#0f172a;--card:#ffffff;--line:#e2e8f0;--ink:#1e293b;--mut:#64748b;--acc:#0d6b7a;--acc2:#0f766e;--warn:#b45309;--bad:#b91c1c}
*{box-sizing:border-box}
body{margin:0;font-family:Vazirmatn,Tahoma,"Segoe UI",sans-serif;background:#f1f5f9;color:var(--ink);direction:rtl;font-size:13.6px;line-height:1.85;-webkit-font-smoothing:antialiased;text-rendering:optimizeLegibility;font-feature-settings:"ss01" 0,"ss02" 0;font-variant-numeric:normal}
a{color:var(--acc);text-decoration:none}a:hover{text-decoration:underline}
/* ---------- نوار بالا ---------- */
header{background:linear-gradient(120deg,#0b5563 0%,#0d6b7a 45%,#0f766e 100%);color:#fff;
  padding:0 18px;display:flex;gap:14px;align-items:center;flex-wrap:wrap;position:sticky;top:0;z-index:40;
  box-shadow:0 6px 22px -10px #0b556380,inset 0 -1px 0 #ffffff1f;min-height:56px}
header .brand{display:flex;align-items:center;gap:9px;font-weight:700;font-size:16px;letter-spacing:-.2px;
  white-space:nowrap;padding:8px 0}
header .brand .lg{display:inline-flex;align-items:center;justify-content:center;color:#eafffb;
  filter:drop-shadow(0 1px 2px #00000033)}
header .brand .bname{font-weight:700}
/* عکس کاربر (اگر ثبت شده باشد) */
header .who .avt{width:28px;height:28px;border-radius:50%;object-fit:cover;
  border:1.5px solid #ffffff66;background:#ffffff1f}
/* نشان آنلاین‌ها */
header .onl{position:relative}
header .onl summary{list-style:none;cursor:pointer;display:inline-flex;align-items:center;gap:6px;
  background:#ffffff14;border:1px solid #ffffff2e;border-radius:11px;padding:5px 9px;font-size:12px;
  color:#eafffb;user-select:none}
header .onl summary::-webkit-details-marker{display:none}
header .onl .dot{width:7px;height:7px;border-radius:50%;background:#34d399;
  box-shadow:0 0 0 3px #34d39933;animation:onlp 2s infinite}
header .onl .dot.off{background:#94a3b8;box-shadow:none;animation:none}
@keyframes onlp{0%,100%{opacity:1}50%{opacity:.45}}
header .onl-pop{position:absolute;top:calc(100% + 8px);inset-inline-end:0;min-width:240px;max-width:340px;z-index:60;
  background:#fff;color:#0f172a;border:1px solid #cbd5e1;border-radius:12px;padding:8px;
  box-shadow:0 18px 40px #0f172a2e}
header .onl-pop .onl-h{font-size:11.5px;font-weight:700;color:#0d6b7a;padding:4px 6px 6px}
header .onl-pop ul{list-style:none;margin:0;padding:0;max-height:240px;overflow:auto}
header .onl-pop li{display:block;padding:6px 8px;border-radius:8px;font-size:12.5px;line-height:1.5}
header .onl-pop li .nmx{display:block;font-weight:700;white-space:nowrap}
header .onl-pop li:hover{background:#f1f5f9}
header .onl-pop li .mut{display:block;font-size:11px;white-space:nowrap}
header .onl-pop .onl-all{display:block;text-align:center;margin-top:6px;padding:6px;border-radius:8px;
  background:#e6f4f3;color:#0d6b7a;font-size:12px;font-weight:600}
header nav{display:flex;gap:3px;flex-wrap:wrap;font-size:13px;padding:7px 4px;align-items:center}
header nav a{color:#dff7f4;padding:7px 11px;border-radius:9px;line-height:1.1;white-space:nowrap;
  border:1px solid transparent;transition:background .16s,border-color .16s,color .16s,transform .16s}
header nav a:hover{background:#ffffff1f;border-color:#ffffff2e;color:#fff;text-decoration:none;transform:translateY(-1px)}
header nav a.on{background:#ffffff;color:#0b5563;font-weight:700;border-color:#ffffff;
  box-shadow:0 4px 14px -6px #00000066}
/* ---------- نوار کاربر (پایین سمت چپ صفحه، ثابت) ---------- */
.userdock{position:fixed;left:14px;bottom:14px;z-index:70;display:flex;align-items:center;gap:9px;
  font-size:12.5px;background:linear-gradient(120deg,#0b5563,#0d6b7a 60%,#0f766e);color:#fff;
  border:1px solid #ffffff2e;border-radius:13px;padding:6px 11px;white-space:nowrap;
  box-shadow:0 10px 28px -12px #0b556399,inset 0 -1px 0 #ffffff1f}
.userdock .avt{width:26px;height:26px;border-radius:50%;object-fit:cover;
  border:1.5px solid #ffffff66;background:#ffffff1f}
.userdock .nm{display:flex;flex-direction:column;line-height:1.35;color:#fff;text-decoration:none}
.userdock .nm b{font-weight:600;font-size:12.5px}
.userdock .nm span{opacity:.75;font-size:11px}
.userdock .nm:hover b{text-decoration:underline}
.userdock a.out{color:#fff;background:#ffffff1f;border:1px solid #ffffff33;border-radius:8px;
  padding:3px 9px;font-size:11.5px}
.userdock a.out:hover{background:#ffffff33;text-decoration:none}
.userdock .onl{position:relative}
.userdock .onl summary{list-style:none;cursor:pointer;display:inline-flex;align-items:center;gap:6px;
  background:#ffffff14;border:1px solid #ffffff2e;border-radius:11px;padding:4px 9px;font-size:12px;
  color:#eafffb;user-select:none}
.userdock .onl summary::-webkit-details-marker{display:none}
.userdock .onl .dot{width:7px;height:7px;border-radius:50%;background:#34d399;
  box-shadow:0 0 0 3px #34d39933;animation:onlp 2s infinite}
.userdock .onl .dot.off{background:#94a3b8;box-shadow:none;animation:none}
@keyframes onlp{0%,100%{opacity:1}50%{opacity:.45}}
/* پاپ‌آپ آنلاین‌ها از پایین باز می‌شود (نوار کاربر پایین صفحه است) */
.userdock .onl-pop{position:absolute;bottom:calc(100% + 10px);left:0;min-width:240px;max-width:340px;z-index:80;
  background:#fff;color:#0f172a;border:1px solid #cbd5e1;border-radius:12px;padding:8px;
  box-shadow:0 18px 40px #0f172a2e}
.userdock .onl-pop .onl-h{font-size:11.5px;font-weight:700;color:#0d6b7a;padding:4px 6px 6px}
.userdock .onl-pop ul{list-style:none;margin:0;padding:0;max-height:240px;overflow:auto}
.userdock .onl-pop li{display:block;padding:6px 8px;border-radius:8px;font-size:12.5px;line-height:1.5}
.userdock .onl-pop li .nmx{display:block;font-weight:700;white-space:nowrap}
.userdock .onl-pop li:hover{background:#f1f5f9}
.userdock .onl-pop li .mut{display:block;font-size:11px;white-space:nowrap}
.userdock .onl-pop .onl-all{display:block;text-align:center;margin-top:6px;padding:6px;border-radius:8px;
  background:#e6f4f3;color:#0d6b7a;font-size:12px;font-weight:600}
@media (max-width:760px){
  header{padding:0 10px;gap:8px}
  header nav{font-size:12.2px;width:100%;padding:0 0 8px;order:3}
  header nav a{padding:6px 9px}
  .userdock{left:8px;bottom:8px;gap:7px;padding:5px 8px;font-size:12px}
  .userdock .nm{display:none}
}
main{padding:20px 18px 82px;max-width:1440px;margin:0 auto}
h1{font-size:21px;font-weight:700;margin:0 0 16px;letter-spacing:-.3px;padding-inline-start:11px;border-inline-start:4px solid var(--acc);line-height:1.5}
h2{font-size:15.5px;font-weight:700;margin:18px 0 10px;color:#0f172a}
.card{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:16px;margin-bottom:16px;box-shadow:0 1px 3px #0f172a0d,0 8px 24px -18px #0f172a33}
.grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(190px,1fr));gap:12px}
.kpi{background:linear-gradient(180deg,#ffffff,#fbfdfe);border:1px solid var(--line);border-radius:12px;padding:13px 14px;box-shadow:0 1px 2px #0f172a0a;transition:transform .12s,box-shadow .12s}
.kpi:hover{transform:translateY(-1px);box-shadow:0 6px 18px -12px #0f172a55}
.kpi b{display:block;font-size:20px;font-weight:700;color:var(--acc);margin-top:3px;font-variant-numeric:tabular-nums;letter-spacing:-.2px}
table{width:100%;border-collapse:collapse;font-size:12.9px;background:#fff}
th,td{padding:8px 10px;border-bottom:1px solid var(--line);text-align:right;vertical-align:middle;line-height:1.7}
th{background:#f4f8fa;font-weight:700;color:#33545e;position:sticky;top:0;font-size:12.2px;letter-spacing:.1px;border-bottom:1px solid #d8e3e8}
tbody tr:hover{background:#f6fbfc}
tfoot td{font-weight:700;background:#f1f5f9}
.num{font-variant-numeric:tabular-nums;direction:ltr;text-align:right;white-space:nowrap;letter-spacing:.1px}
/* ستون‌های عددی هم‌راستا با عنوان ستون (راست) تا مبلغ درست زیر سربرگ بنشیند */
th.num,td.num{text-align:right}
.btn{display:inline-flex;align-items:center;justify-content:center;gap:6px;background:var(--acc);color:#fff;border:1px solid transparent;border-radius:9px;padding:8px 14px;font-size:13px;font-weight:500;line-height:1.2;cursor:pointer;font-family:inherit;white-space:nowrap;transition:background .15s,box-shadow .15s,border-color .15s;box-shadow:0 1px 2px #0f172a1a}
.btn:active{transform:translateY(1px)}
.btn:hover{background:var(--acc2);text-decoration:none;color:#fff}
.btn.gray{background:#64748b}.btn.red{background:var(--bad)}
.btn.gray{background:#f1f5f9;color:#334155;border-color:#cbd5e1;box-shadow:0 1px 2px #0f172a0f}
.btn.gray:hover{background:#e2e8f0;color:#0f172a}
.btn.red{box-shadow:0 1px 3px #b91c1c33}
.btn.sm{padding:4px 9px;font-size:12px;gap:5px}
input,select,textarea{font-family:inherit;font-size:13.2px;padding:8px 10px;border:1px solid #cbd5e1;border-radius:9px;width:100%;background:#fff;transition:border-color .15s,box-shadow .15s}
input:focus,select:focus,textarea:focus{outline:0;border-color:var(--acc);box-shadow:0 0 0 3px #0d6b7a1f}
label{display:block;font-size:12.2px;font-weight:500;color:#475569;margin-bottom:5px}
.f{margin-bottom:10px}
.form-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(210px,1fr));gap:0 14px}
.actions{margin-top:12px;display:flex;gap:8px;flex-wrap:wrap;align-items:center}
.pill{display:inline-block;padding:2px 9px;border-radius:99px;font-size:11px;font-weight:500;background:#e0f2fe;color:#075985}
.pill.g{background:#dcfce7;color:#166534}.pill.r{background:#fee2e2;color:#991b1b}.pill.y{background:#fef3c7;color:#92400e}
.mut{color:var(--mut);font-size:12.2px;line-height:1.8}
.err{background:#fee2e2;color:#991b1b;padding:8px 12px;border-radius:8px;margin-bottom:10px;font-size:13px}
.ok{background:#dcfce7;color:#166534;padding:8px 12px;border-radius:8px;margin-bottom:10px;font-size:13px}
.warn{background:#fef3c7;color:#92400e;padding:8px 12px;border-radius:8px;margin-bottom:10px;font-size:13px}
.login{max-width:360px;margin:8vh auto}
.tabs{display:flex;gap:8px;margin-bottom:12px;flex-wrap:wrap}
.tabs a{padding:6px 12px;border-radius:8px;background:#e2e8f0;font-size:13px}
.tabs a.on{background:var(--acc);color:#fff}
.scroll{overflow:auto;max-height:70vh;border:1px solid var(--line);border-radius:12px;background:#fff}
@media print{header,.tabs,.actions{display:none}}

/* ---------- منوی آبشاری با جستجو ---------- */
.ss{position:relative;display:block;width:100%}
.ss.ss-inline{display:inline-block;width:auto;min-width:12em;max-width:24em}
.ss-btn{display:flex;align-items:center;justify-content:space-between;gap:6px;width:100%;min-height:38px;
  font-family:inherit;font-size:13.2px;padding:8px 10px;border:1px solid #cbd5e1;border-radius:9px;
  background:#fff;color:#1e293b;cursor:pointer;text-align:right;line-height:1.45}
.ss-btn:hover{border-color:#94a3b8}
.ss-btn:focus{outline:0;border-color:var(--acc);box-shadow:0 0 0 3px #0d6b7a1f}
.ss-btn .lbl{flex:1;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.ss-btn .lbl.ph{color:#94a3b8}
.ss-btn .car{flex:0 0 auto;width:0;height:0;border-left:4px solid transparent;
  border-right:4px solid transparent;border-top:5px solid #64748b;margin-top:2px}
.ss-btn:disabled{background:#f1f5f9;color:#94a3b8;cursor:not-allowed}
/* ---------- کلیدها و آیکن‌ها ---------- */
.btn .bi{display:inline-flex;align-items:center;justify-content:center;flex:0 0 auto;
  width:15px;height:15px;opacity:.95}
.btn .bi svg{width:15px;height:15px;display:block}
.btn .bt{display:inline-block}
.btn.sm .bi,.btn.sm .bi svg{width:13px;height:13px}
.btn:hover .bi{opacity:1}
.btn:focus-visible{outline:2px solid #0d6b7a;outline-offset:2px}
/* فاصله بیشتر بین کلید خطرناک و بقیه، تا اشتباهی زده نشود */
.actions > .btn.red,.toolbar > .btn.red{margin-inline-start:8px}
.actions form + form .btn{margin-inline-start:2px}
.ss-pop{position:fixed;z-index:9999;display:none;flex-direction:column;gap:6px;background:#fff;
  border:1px solid #cbd5e1;border-radius:12px;box-shadow:0 14px 34px #0f172a2e;padding:8px}
.ss-pop.open{display:flex}
.ss-q{width:100%;font-size:13px;padding:7px 9px;border:1px solid #cbd5e1;border-radius:8px}
.ss-list{list-style:none;margin:0;padding:0;overflow:auto;flex:1 1 auto}
.ss-it{display:flex;justify-content:space-between;gap:8px;padding:6px 9px;border-radius:8px;
  font-size:13px;cursor:pointer;color:#1e293b}
/* گزینه‌های فیلترشده باید واقعاً پنهان شوند (display:flex قاعده [hidden] را باطل می‌کرد) */
.ss-it[hidden],.ss-grp[hidden],.ss-empty[hidden]{display:none!important}
.ss-it.act{background:#e6f4f3}
.ss-it[aria-selected="true"]{background:var(--acc);color:#fff}
.ss-grp{font-size:11px;font-weight:700;color:#0d6b7a;padding:6px 9px 2px;cursor:default}
.ss-empty{padding:8px 9px;color:#94a3b8;font-size:12.5px}
.ss-native{position:absolute!important;left:0!important;top:0!important;width:100%!important;
  height:100%!important;opacity:0!important;pointer-events:none!important;margin:0!important;
  padding:0!important;border:0!important}
@media print{.ss-pop{display:none!important}.ss-btn{display:none!important}
  .ss-native{position:static!important;opacity:1!important;height:auto!important;
    pointer-events:auto!important;border:1px solid #cbd5e1!important;padding:8px 10px!important}}

/* ---------- مسیر راهنما (breadcrumb) ---------- */
.crumbs{display:flex;flex-wrap:wrap;align-items:center;gap:7px;font-size:12px;color:#64748b;margin:0 0 10px}
.crumbs a{color:var(--acc);text-decoration:none;font-weight:600}
.crumbs a:hover{text-decoration:underline}
.crumbs .sep{color:#cbd5e1}
.crumbs .cur{color:#1e293b;font-weight:700}
.crumbs .back{margin-inline-start:auto;border:1px solid #cbd5e1;border-radius:8px;padding:3px 10px;
  color:#475569;font-weight:600;background:#fff}
.crumbs .back:hover{border-color:var(--acc);color:var(--acc);text-decoration:none}
.pin{border:1px dashed #99d3cd;background:#f2fbfa;border-radius:9px;padding:7px 10px;font-size:13px;
  color:#0f172a;font-weight:600}
/* ---------- جدول هزینهٔ فشرده ---------- */
.costgrid{display:grid;grid-template-columns:1fr 1fr;gap:12px}
@media(max-width:820px){.costgrid{grid-template-columns:1fr}}
.costbox{border:1px solid #e2e8f0;border-radius:10px;overflow:hidden}
.costbox h3{margin:0;padding:7px 10px;font-size:12.5px;background:#f0fdfa;color:#0f766e;
  border-bottom:1px solid #e2e8f0;display:flex;justify-content:space-between}
.costbox h3 span{font-weight:600;color:#0d6b7a;font-variant-numeric:tabular-nums}
table.dense{width:100%;border-collapse:collapse}
table.dense th{font-size:10.5px;color:#64748b;font-weight:600;text-align:right;padding:4px 8px;
  background:#f8fafc;border-bottom:1px solid #eef2f6}
table.dense td{padding:2px 6px;border-bottom:1px solid #f1f5f9;font-size:12px}
table.dense tr:last-child td{border-bottom:0}
table.dense td.n{text-align:left;width:104px}
table.dense td.n input{width:100%;padding:4px 6px;font-size:12px;border-radius:7px;text-align:left;
  direction:ltr;font-variant-numeric:tabular-nums}
table.dense tfoot td{padding:6px 8px;background:#f8fafc;font-weight:700;font-size:12px;color:#0f766e}
.kpis{display:flex;flex-wrap:wrap;gap:8px;margin:0 0 12px}
.kpis .k{background:#fff;border:1px solid #e2e8f0;border-radius:10px;padding:6px 11px;min-width:120px}
.kpis .k span{display:block;font-size:10.5px;color:#64748b}
.kpis .k b{font-size:14px;color:#0f172a}
.savebar{position:sticky;bottom:0;z-index:6;background:#fff;border-top:1px solid #e2e8f0;
  padding:9px 10px;display:flex;flex-wrap:wrap;gap:8px;margin-top:10px}

.toolbar{margin:0 0 12px;padding:8px 10px;background:#fff;border:1px solid #e2e8f0;border-radius:11px;gap:6px}
.toolbar .btn{box-shadow:none}

.note-box{border:1px solid #e2e8f0;background:#fff;border-radius:10px;padding:8px 11px;margin:0 0 10px;font-size:12.5px}
.note-box summary{cursor:pointer;color:#334155;list-style:none}
.note-box summary::-webkit-details-marker{display:none}
.note-box summary .lnk{color:var(--acc);margin-inline-start:9px;font-size:11.5px;font-weight:600}
.note-box summary:hover .lnk{text-decoration:underline}
.note-box textarea{width:100%;margin-top:8px;font-size:13px;border:1px solid #cbd5e1;border-radius:9px;padding:8px 10px}

.tabs .tabsep{width:1px;height:20px;background:#dbe3ea;align-self:center;margin:0 8px}
.tabs a.flt{padding:5px 12px;font-size:12px;color:#475569;background:#fff;border:1px solid #dbe3ea}
.tabs a.flt.on{background:var(--acc);color:#fff;border-color:var(--acc)}
td form{display:inline-block;margin:0}
td form .btn{vertical-align:middle}

p.extras{margin:4px 0 2px;font-size:12.5px;color:#0f172a;background:#f1f7f8;border:1px solid #d8ebee;border-radius:8px;padding:6px 10px}

.actions.bulkbar{position:sticky;top:0;z-index:5;background:#fff;border:1px solid #e2e8f0;border-radius:10px;
  padding:8px 10px;margin:0 0 8px;box-shadow:0 2px 8px rgba(15,23,42,.05)}
.actions.bulkbar .pill[data-count]{background:#f1f5f9;color:#0f172a;font-size:12px;padding:4px 10px;border-radius:8px}

label.chk-inline{display:inline-flex;align-items:center;gap:6px;font-size:12.5px;color:#334155;
  background:#f8fafc;border:1px solid #e2e8f0;border-radius:9px;padding:6px 10px;cursor:pointer}
label.chk-inline input{margin:0}

details.newinv{border:1px solid #cfe3e7;background:#f4fafb;border-radius:10px;padding:8px 12px;margin:0 0 8px}
details.newinv summary{cursor:pointer;font-weight:600;font-size:12.5px;color:#0d6b7a;list-style:none}
details.newinv summary::-webkit-details-marker{display:none}
details.newinv[open] summary{margin-bottom:8px}
details.newinv .form-grid{gap:10px}
"""

NAV = [
    ("/", "داشبورد", None),
    ("/invoices", "فاکتورها", "invoice"),
    ("/items", "تانکرها", "item"),
    ("/journal", "روزنامه", "journal"),
    ("/oil", "رسیدات جنسی", "oil"),
    ("/reports", "گزارش‌ها", "report"),
    ("/contracts", "قراردادها", "masters"),
    ("/accounts", "حساب‌ها", "masters"),
    ("/products", "کالاها", "masters"),
    ("/ports", "بنادر", "masters"),
    ("/cost-types", "کاتالوگ هزینه", "masters"),
    ("/items/fields", "کاتالوگ مشخصات تانکر", "masters"),
    ("/users", "کاربران", "user"),
    ("/activity", "تاریخچه فعالیت", "settings"),
    ("/settings", "تنظیمات فاکتور", "settings"),
]


PRINT_REPORT_CSS = FONT_CSS + """
@page{size:A4 landscape;margin:12mm}
/* ارقام لاتین (خاموش کردن فرم فارسی ارقام در فونت) */
*{font-feature-settings:"ss01" 0,"ss02" 0;font-variant-numeric:normal}
body.printing{background:#fff}
body.printing header,body.printing nav{display:none}
body.printing main{padding:0;max-width:none}
body.printing .phead{display:flex;justify-content:space-between;align-items:flex-end;border-bottom:3px solid #0d6b7a;
  padding-bottom:8px;margin-bottom:14px;font-size:13px}
body.printing .pbrand{font-weight:700;color:#0d6b7a;font-size:16px}
body.printing .pttl{text-align:left;font-weight:700;font-size:15px}
body.printing .card{border:0;box-shadow:none;padding:0;margin:0 0 14px}
body.printing table{font-size:10.5px}
body.printing th,body.printing td{padding:4px 6px}
body.printing a{color:#111827;text-decoration:none}
body.printing .pfoot{border-top:2px solid #0d6b7a;margin-top:16px;padding-top:6px;font-size:10px;color:#4b5563}
@media print{.noprint{display:none}}
"""


APP_JS = r"""
(function () {
  function norm(s) {
    s = (s == null) ? '' : ('' + s);
    s = s.replace(/[\u064A\u0649]/g, '\u06CC').replace(/\u0643/g, '\u06A9');
    s = s.replace(/[\u200B-\u200F\u061C\u202A-\u202E]/g, '');
    s = s.replace(/[\u064B-\u065F\u0640]/g, '');
    s = s.replace(/[\u06F0-\u06F9]/g, function (d) { return String.fromCharCode(d.charCodeAt(0) - 1728); });
    s = s.replace(/[\u0660-\u0669]/g, function (d) { return String.fromCharCode(d.charCodeAt(0) - 1584); });
    return s.replace(/\s+/g, ' ').trim().toLowerCase();
  }

  var active = null;

  function closeAll() {
    if (!active) return;
    active.pop.classList.remove('open');
    active.btn.setAttribute('aria-expanded', 'false');
    active = null;
  }

  function build(sel) {
    if (sel.getAttribute('data-ss') === '1') return;
    if (sel.multiple || Number(sel.getAttribute('size') || 1) > 1) return;
    sel.setAttribute('data-ss', '1');

    var wrap = document.createElement('div');
    wrap.className = 'ss';

    var btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'ss-btn';
    btn.setAttribute('aria-haspopup', 'listbox');
    btn.setAttribute('aria-expanded', 'false');
    var lbl = document.createElement('span'); lbl.className = 'lbl';
    var car = document.createElement('span'); car.className = 'car';
    btn.appendChild(lbl); btn.appendChild(car);

    var pop = document.createElement('div'); pop.className = 'ss-pop';
    var q = document.createElement('input');
    q.type = 'text'; q.className = 'ss-q'; q.placeholder = 'جستجو…';
    q.setAttribute('autocomplete', 'off');
    q.setAttribute('aria-label', 'جستجو در فهرست');
    var list = document.createElement('ul');
    list.className = 'ss-list'; list.setAttribute('role', 'listbox');
    var empty = document.createElement('div');
    empty.className = 'ss-empty'; empty.textContent = 'موردی پیدا نشد'; empty.hidden = true;
    pop.appendChild(q); pop.appendChild(list); pop.appendChild(empty);

    var st = sel.getAttribute('style') || '';
    if (/width\s*:\s*auto/.test(st)) wrap.className = 'ss ss-inline';

    sel.parentNode.insertBefore(wrap, sel);
    wrap.appendChild(btn);
    wrap.appendChild(sel);
    wrap.appendChild(pop);
    sel.classList.add('ss-native');

    function mkItem(o) {
      var li = document.createElement('li');
      li.className = 'ss-it';
      li.setAttribute('role', 'option');
      li.setAttribute('aria-selected', 'false');
      li.setAttribute('data-v', o.value);
      li.setAttribute('data-t', norm(o.textContent));
      var sp = document.createElement('span');
      sp.textContent = o.textContent;
      li.appendChild(sp);
      li.addEventListener('mousedown', function (e) { e.preventDefault(); choose(o.value); });
      return li;
    }

    function buildList() {
      list.innerHTML = '';
      Array.prototype.forEach.call(sel.children, function (n) {
        if (n.tagName === 'OPTGROUP') {
          var g = document.createElement('li');
          g.className = 'ss-grp'; g.textContent = n.label;
          list.appendChild(g);
          Array.prototype.forEach.call(n.children, function (o) {
            if (o.tagName === 'OPTION') list.appendChild(mkItem(o));
          });
        } else if (n.tagName === 'OPTION') {
          list.appendChild(mkItem(n));
        }
      });
    }
    buildList();

    function sync() {
      var o = sel.options[sel.selectedIndex];
      var t = o ? (o.textContent || '').trim() : '';
      lbl.textContent = t;
      lbl.className = 'lbl' + ((sel.value === '' || sel.value == null) ? ' ph' : '');
      btn.disabled = !!sel.disabled;
      Array.prototype.forEach.call(list.children, function (el) {
        if (el.hasAttribute('data-v'))
          el.setAttribute('aria-selected', el.getAttribute('data-v') === sel.value ? 'true' : 'false');
      });
    }
    sync();

    var shown = [], cur = -1;

    function paint() {
      shown.forEach(function (el, i) { el.classList.toggle('act', i === cur); });
      if (cur >= 0 && shown[cur]) {
        var el = shown[cur], top = el.offsetTop, h = el.offsetHeight;
        var lb = list.scrollTop, lh = list.clientHeight;
        if (top < lb) list.scrollTop = top;
        else if (top + h > lb + lh) list.scrollTop = top + h - lh;
      }
    }

    function filter() {
      var nq = norm(q.value), n = 0;
      shown = [];
      Array.prototype.forEach.call(list.children, function (el) {
        if (el.className === 'ss-grp') { el.hidden = !!nq; return; }
        var ok = !nq || (el.getAttribute('data-t') || '').indexOf(nq) >= 0;
        el.hidden = !ok;
        if (ok) { n++; shown.push(el); }
      });
      empty.hidden = n > 0;
      cur = 0;
      for (var i = 0; i < shown.length; i++) {
        if (shown[i].getAttribute('aria-selected') === 'true') { cur = i; break; }
      }
      paint();
    }

    function vh() {
      return (window.visualViewport && window.visualViewport.height) || window.innerHeight;
    }

    function place() {
      var r = btn.getBoundingClientRect();
      var vw = (window.visualViewport && window.visualViewport.width) || window.innerWidth;
      var H = vh();
      var wide = sel.getAttribute('data-ss-wide') === '1';
      var w = Math.max(Math.min(r.width, vw - 16), Math.min(wide ? 440 : 230, vw - 16));
      pop.style.width = w + 'px';
      pop.style.left = Math.max(8, Math.min(r.left, vw - w - 8)) + 'px';
      var h = Math.min(list.scrollHeight + 92, H * 0.7);
      var top = r.bottom + 6;
      if (top + h > H - 8 && r.top > h + 12) top = r.top - h - 6;
      pop.style.top = Math.max(6, top) + 'px';
      pop.style.maxHeight = h + 'px';
    }
    if (window.visualViewport) {
      window.visualViewport.addEventListener('resize', function () {
        if (active === api) place();
      });
    }

    function open() {
      if (sel.disabled) return;
      if (active && active !== api) closeAll();
      pop.classList.add('open');
      btn.setAttribute('aria-expanded', 'true');
      q.value = '';
      filter();
      place();
      q.focus();
      active = api;
    }

    function close() {
      pop.classList.remove('open');
      btn.setAttribute('aria-expanded', 'false');
      if (active === api) active = null;
    }

    function choose(v) {
      sel.value = v;
      sync();
      close();
      sel.dispatchEvent(new Event('change', { bubbles: true }));
      btn.focus();
    }

    var api = { open: open, close: close, btn: btn, pop: pop, sel: sel,
                rebuild: function () { buildList(); sync(); } };

    btn.addEventListener('click', function () {
      if (pop.classList.contains('open')) close(); else open();
    });
    btn.addEventListener('keydown', function (e) {
      if (e.key === 'ArrowDown' || e.key === 'Enter' || e.key === ' ') { e.preventDefault(); open(); }
    });
    q.addEventListener('input', filter);
    q.addEventListener('keydown', function (e) {
      if (e.key === 'ArrowDown') { e.preventDefault(); if (cur < shown.length - 1) { cur++; paint(); } }
      else if (e.key === 'ArrowUp') { e.preventDefault(); if (cur > 0) { cur--; paint(); } }
      else if (e.key === 'Enter') { e.preventDefault(); if (cur >= 0 && shown[cur]) choose(shown[cur].getAttribute('data-v')); }
      else if (e.key === 'Escape') { e.preventDefault(); close(); btn.focus(); }
      else if (e.key === 'Tab') { close(); }
    });
    sel.addEventListener('change', sync);
    sel.__ss = api;   // برای وقتی گزینه‌ها با جاوااسکریپت عوض می‌شوند
    window.addEventListener('resize', function () { if (active === api) place(); });
    document.addEventListener('scroll', function () { if (active === api) place(); }, true);
  }

  // ساخت آدرس گزارش با پرچم print یا xlsx (بدون new URL)
  // بعد از عوض‌کردن گزینه‌های یک <select> با جاوااسکریپت، فهرست جستجوپذیر را نو می‌کند
  window.bkRefreshSelect = function (sel) {
    if (sel && sel.__ss) { sel.__ss.rebuild(); }
    return false;
  };

  window.bkRep = function (mode) {
    var other = (mode === 'print') ? 'xlsx' : 'print';
    var qs = location.search.replace(/^\?/, '').split('&').filter(function (p) {
      if (!p) return false;
      var k = p.split('=')[0];
      return k !== mode && k !== other;
    });
    qs.push(mode + '=1');
    return location.pathname + '?' + qs.join('&');
  };

  window.bkCheckAll = function (formId, on) {
    var boxes = document.querySelectorAll('input[type=checkbox][form="' + formId + '"]');
    Array.prototype.forEach.call(boxes, function (c) {
      if (!c.disabled) c.checked = !!on;
    });
    window.bkCount(formId);
    return false;
  };

  window.bkCollect = function (formId, hiddenName, panelId) {
    var boxes = document.querySelectorAll('input[type=checkbox][form="' + formId + '"]');
    var vals = [];
    Array.prototype.forEach.call(boxes, function (c) { if (c.checked && !c.disabled) vals.push(c.value); });
    if (!vals.length) {
      alert('اول تانکرها را از فهرست تیک بزنید (یا «انتخاب همه» را بزنید).');
      return false;
    }
    var form = document.getElementById(panelId || 'newinv');
    var hid = form ? form.querySelector('input[name="' + hiddenName + '"]') : null;
    if (!hid) return false;
    hid.value = vals.join(',');
    return true;
  };

  window.bkNewInv = function (sel) {
    if (sel && sel.value === '__new__') {
      var d = document.getElementById('newinv-panel');
      if (d) {
        d.open = true;
        d.scrollIntoView({ block: 'center', behavior: 'smooth' });
        var f = d.querySelector('input[name=date]');
        if (f) f.focus();
      }
    }
    return false;
  };

  window.bkCount = function (formId) {
    var boxes = document.querySelectorAll('input[type=checkbox][form="' + formId + '"]');
    var n = 0, tot = 0, sum = 0;
    Array.prototype.forEach.call(boxes, function (c) {
      if (c.disabled) return;
      tot++;
      if (c.checked) { n++; sum += parseFloat(c.getAttribute('data-amt') || '0') || 0; }
    });
    var out = document.querySelector('[data-count="' + formId + '"]');
    if (out) out.textContent = n ? (n + ' از ' + tot + ' انتخاب شده') : 'هیچ‌کدام انتخاب نشده';
    var sm = document.querySelector('[data-sum="' + formId + '"]');
    if (sm) sm.textContent = sum ? fmt(sum) : '0';
    return n;
  };

  function bindMoney() {
    Array.prototype.forEach.call(document.querySelectorAll('input[inputmode="decimal"]'), function (inp) {
      if (inp.getAttribute('data-money') === '1') return;
      inp.setAttribute('data-money', '1');
      var fmtNow = function () {
        var raw = (inp.value || '').replace(/,/g, '').replace(/[^0-9.\-]/g, '');
        if (raw === '' || raw === '-' || raw === '.') { inp.value = raw; return; }
        var parts = raw.split('.');
        var w0 = parts[0].replace(/^-/, '').replace(/^0+(?=\d)/, '');
        var whole = (parts[0].charAt(0) === '-' ? '-' : '') + w0.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
        inp.value = parts.length > 1 ? whole + '.' + parts[1].slice(0, 3) : whole;
      };
      inp.addEventListener('input', fmtNow);
      fmtNow();
    });
  }

  function bindChecks() {
    var boxes = document.querySelectorAll('input[type=checkbox][form]');
    Array.prototype.forEach.call(boxes, function (c) {
      if (c.getAttribute('data-bk') === '1') return;
      c.setAttribute('data-bk', '1');
      c.addEventListener('change', function () { window.bkCount(c.getAttribute('form')); });
    });
    Array.prototype.forEach.call(document.querySelectorAll('[data-count-form]'), function (el) {
      window.bkCount(el.getAttribute('data-count-form'));
    });
  }

  // برگشت با دکمه «بازگشت»ِ مرورگر: صفحه از حافظه/کش مرورگر با وضعیت قدیمی فرم
  // (تیک‌های تانکرها) برمی‌گشت. در این حالت صفحه از سرور نو می‌شود تا وضعیت تازه دیده شود.
  window.addEventListener('pageshow', function (e) {
    if (e.persisted && !window.__bkReloaded) { window.__bkReloaded = 1; location.reload(); }
  });
  try {
    var _nav = performance.getEntriesByType('navigation')[0];
    if (_nav && _nav.type === 'back_forward') {
      var _k = 'bk-back-reload:' + location.pathname + location.search;
      if (sessionStorage.getItem(_k) !== '1') {
        sessionStorage.setItem(_k, '1');
        location.reload();
      } else {
        sessionStorage.removeItem(_k);
      }
    }
  } catch (err) { }

  function init() {
    bindChecks();
    bindMoney();
    Array.prototype.forEach.call(document.querySelectorAll('select'), function (s) {
      if (s.getAttribute('data-plain') === '1') return;
      if (s.parentNode && s.parentNode.className === 'ss') return;
      build(s);
    });
  }

  document.addEventListener('click', function (e) {
    if (!active) return;
    if (!active.pop.contains(e.target) && !active.btn.contains(e.target)) closeAll();
  });
  document.addEventListener('keydown', function (e) {
    if (e.key === 'Escape' && active) closeAll();
  });

  function fmt(n) {
    return n.toLocaleString('en-US', { maximumFractionDigits: 2 });
  }

  function liveSums() {
    Array.prototype.forEach.call(document.querySelectorAll('.costbox'), function (box) {
      var out = box.querySelector('[data-live]');
      var inputs = box.querySelectorAll('input[name]');
      if (!out || !inputs.length) return;
      function run() {
        var a = 0, u = 0, k = 0;
        Array.prototype.forEach.call(inputs, function (inp) {
          var v = parseFloat((inp.value || '').replace(/,/g, ''));
          if (isNaN(v)) v = 0;
          var n = inp.getAttribute('name') || '';
          if (n.indexOf('coef_') === 0) {
            var cur2 = inp.getAttribute('data-cur') || 'USD';
            var w2 = parseFloat(inp.getAttribute('data-w') || '0') || 0;
            var amt2 = v * w2 / 1000;
            if (cur2 === 'USD') u += amt2; else a += amt2;
            var o2 = inp.parentNode.querySelector('[data-pt]');
            if (o2) o2.textContent = fmt(amt2);
          }
          else if (n.indexOf('afn_') === 0) a += v;
          else if (n.indexOf('usd_') === 0) u += v;
          else if (n.indexOf('kg_') === 0) k += v;
        });
        var parts = [];
        if (Math.abs(a) > 0.0001) parts.push(fmt(a) + ' افغانی');
        if (Math.abs(u) > 0.0001) parts.push(fmt(u) + ' دالر');
        if (Math.abs(k) > 0.0001) parts.push(fmt(k) + ' کیلو');
        out.textContent = 'جمع: ' + (parts.length ? parts.join(' | ') : '0');
      }
      box.addEventListener('input', run);
      run();
    });
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', function () { init(); liveSums(); });
  } else { init(); liveSums(); }
})();
"""


class _TableParser(HTMLParser):
    """جدول‌های HTML را به سطر/خانه تبدیل می‌کند (برای خروجی اکسل)."""

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.tables, self.depth, self.row, self.cell = [], 0, None, None

    def handle_starttag(self, tag, attrs):
        if tag == "table":
            self.depth += 1
            if self.depth == 1:
                self.tables.append([])
        elif tag == "tr" and self.depth and self.tables:
            self.row = []
        elif tag in ("td", "th") and self.row is not None:
            self.cell = []
        elif tag == "br" and self.cell is not None:
            self.cell.append(" ")

    def handle_endtag(self, tag):
        if tag == "table":
            self.depth = max(0, self.depth - 1)
        elif tag == "tr" and self.row is not None:
            if self.tables and self.row:
                self.tables[-1].append(self.row)
            self.row = None
        elif tag in ("td", "th") and self.cell is not None:
            if self.row is not None:
                self.row.append(" ".join("".join(self.cell).split()))
            self.cell = None

    def handle_data(self, data):
        if self.cell is not None:
            self.cell.append(data)


def _num_or_text(v):
    t = str(v).replace(",", "").replace("٬", "").replace("٫", ".").strip()
    if t in ("", "-", "—"):
        return v
    try:
        f = float(t)
        return int(f) if f.is_integer() and abs(f) < 1e15 else f
    except ValueError:
        return v


def xlsx_from_html(html, title="گزارش"):
    """از خروجی HTML یک گزارش، فایل اکسل می‌سازد (هر جدول یک شیت)."""
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    tp = _TableParser()
    tp.feed(html)
    tables = [t for t in tp.tables if t and len(t) > 1]
    if not tables:
        raise RuntimeError("در این صفحه جدولی برای خروجی پیدا نشد.")
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    fill = PatternFill("solid", start_color="0D6B7A", end_color="0D6B7A")
    for idx, tbl in enumerate(tables[:8], start=1):
        ws = wb.create_sheet("جدول %d" % idx)
        ws.sheet_view.rightToLeft = True
        for r in tbl:
            ws.append([_num_or_text(c) for c in r])
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF", size=10)
            cell.fill = fill
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.freeze_panes = "A2"
        for col in range(1, ws.max_column + 1):
            width = 12
            for row in range(1, min(ws.max_row, 200) + 1):
                v = ws.cell(row=row, column=col).value
                if v is not None:
                    width = max(width, min(34, len(str(v)) + 4))
            ws.column_dimensions[get_column_letter(col)].width = width
    if not wb.sheetnames:
        ws = wb.create_sheet("گزارش")
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


STATIC_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "static")
STATIC_TYPES = {".woff2": "font/woff2", ".woff": "font/woff", ".ttf": "font/ttf",
                ".css": "text/css; charset=utf-8", ".js": "application/javascript; charset=utf-8",
                ".png": "image/png", ".jpg": "image/jpeg", ".jpeg": "image/jpeg",
                ".svg": "image/svg+xml", ".txt": "text/plain; charset=utf-8",
                ".ico": "image/x-icon"}


def static_file(rel):
    """خواندن امن فایل استاتیک؛ (ctype, bytes) یا None."""
    rel = urllib.parse.unquote(rel or "").lstrip("/")
    full = os.path.abspath(os.path.join(STATIC_DIR, rel))
    if not full.startswith(STATIC_DIR + os.sep) or not os.path.isfile(full):
        return None
    ctype = STATIC_TYPES.get(os.path.splitext(full)[1].lower(), "application/octet-stream")
    with open(full, "rb") as f:
        return ctype, f.read()



# ---------------- آیکن‌های SVG کلیدها ----------------
# هر آیکن: مسیرهای SVG با stroke (بدون fill) تا با رنگ کلید هم‌رنگ شود
ICONS = {
    "plus":      '<path d="M12 5v14M5 12h14"/>',
    "edit":      '<path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L7 19l-4 1 1-4 12.5-12.5z"/>',
    "trash":     '<path d="M3 6h18"/><path d="M8 6V4h8v2"/><path d="M6 6l1 14h10l1-14"/>'
                 '<path d="M10 11v5M14 11v5"/>',
    "refresh":   '<path d="M20.5 12a8.5 8.5 0 1 1-2.6-6.1"/><path d="M21 3v6h-6"/>',
    "printer":   '<path d="M6 9V3h12v6"/><path d="M6 18H4v-7h16v7h-2"/><path d="M6 14h12v7H6z"/>',
    "table":     '<rect x="3" y="4" width="18" height="16" rx="2"/><path d="M3 10h18M9 10v10M15 10v10"/>',
    "download":  '<path d="M12 3v12"/><path d="M7 11l5 5 5-5"/><path d="M4 21h16"/>',
    "upload":    '<path d="M12 21V9"/><path d="M7 13l5-5 5 5"/><path d="M4 3h16"/>',
    "check":     '<path d="M20 6.5 9.5 17 4 11.5"/>',
    "x":         '<path d="M18 6 6 18M6 6l12 12"/>',
    "back":      '<path d="M20 12H4"/><path d="M10 6l-6 6 6 6"/>',
    "search":    '<circle cx="11" cy="11" r="7"/><path d="M20 20l-3.6-3.6"/>',
    "eye":       '<path d="M2 12s3.8-7 10-7 10 7 10 7-3.8 7-10 7S2 12 2 12z"/><circle cx="12" cy="12" r="3"/>',
    "lock":      '<rect x="5" y="11" width="14" height="10" rx="2"/><path d="M8 11V7a4 4 0 0 1 8 0v4"/>',
    "unlock":    '<rect x="5" y="11" width="14" height="10" rx="2"/><path d="M8 11V7a4 4 0 0 1 7-2.6"/>',
    "minus":     '<circle cx="12" cy="12" r="9"/><path d="M8 12h8"/>',
    "undo":      '<path d="M3.5 12a8.5 8.5 0 1 0 2.6-6.1"/><path d="M3 3v6h6"/>',
    "play":      '<path d="M7 4l13 8-13 8V4z"/>',
    "filter":    '<path d="M3 5h18M6 12h12M10 19h4"/>',
    "user":      '<circle cx="12" cy="8" r="4"/><path d="M4 21a8 8 0 0 1 16 0"/>',
    "gear":      '<circle cx="12" cy="12" r="3.5"/><path d="M12 2v3M12 19v3M2 12h3M19 12h3'
                 'M5 5l2 2M17 17l2 2M19 5l-2 2M7 17l-2 2"/>',
    "receipt":   '<path d="M6 3h12v18l-3-2-3 2-3-2-3 2V3z"/><path d="M9 8h6M9 12h6M9 16h3"/>',
    "doc":       '<path d="M6 3h8l4 4v14H6V3z"/><path d="M14 3v4h4"/><path d="M9 13h6M9 17h6"/>',
    "calculator": '<rect x="5" y="3" width="14" height="18" rx="2"/><path d="M8 7h8"/>'
                  '<path d="M8 12h1M12 12h1M16 12h.01M8 16h1M12 16h1M16 16h.01"/>',
    "exchange":  '<path d="M7 4 3 8l4 4"/><path d="M3 8h13"/><path d="M17 20l4-4-4-4"/><path d="M21 16H8"/>',
    "calendar":  '<rect x="3" y="5" width="18" height="16" rx="2"/><path d="M3 10h18M8 3v4M16 3v4"/>',
    "chart":     '<path d="M4 20V10M10 20V4M16 20v-7M22 20H2"/>',
    "coins":     '<ellipse cx="12" cy="6" rx="8" ry="3"/><path d="M4 6v6c0 1.7 3.6 3 8 3s8-1.3 8-3V6"/>'
                 '<path d="M4 12v6c0 1.7 3.6 3 8 3s8-1.3 8-3v-6"/>',
    "truck":     '<path d="M3 7h11v9H3z"/><path d="M14 10h3.5l3.5 3.5V16h-7"/><circle cx="7" cy="18" r="2"/>'
                 '<circle cx="17" cy="18" r="2"/>',
    "ban":       '<circle cx="12" cy="12" r="9"/><path d="M5.6 5.6l12.8 12.8"/>',
    "copy":      '<rect x="9" y="9" width="11" height="12" rx="2"/><path d="M5 15H4V4h11v1"/>',
    "selectall": '<rect x="3" y="3" width="7" height="7" rx="1"/><rect x="14" y="3" width="7" height="7" rx="1"/>'
                 '<rect x="3" y="14" width="7" height="7" rx="1"/><rect x="14" y="14" width="7" height="7" rx="1"/>',
    "move":      '<path d="M4 12h16"/><path d="M14 6l6 6-6 6"/>',
    "logout":    '<path d="M14 4h-8v16h8"/><path d="M10 12h11"/><path d="M18 8l4 4-4 4"/>',
    "info":      '<circle cx="12" cy="12" r="9"/><path d="M12 8h.01M12 11v6"/>',
    "home":      '<path d="M3 11l9-8 9 8"/><path d="M6 10v10h12V10"/>',
}

# قواعد انتخاب آیکن بر اساس متن کلید (первый مطابق، برنده است)
BUTTON_ICON_RULES = [
    (("حذف فیلتر", "حذف محدودیت"), "x"),
    (("حذف همیشگی", "حذف"), "trash"),
    (("ویرایش",), "edit"),
    (("بازمحاسبه", "بازمحاسبه خودکار", "محاسبه"), "refresh"),
    (("چاپ", "pdf"), "printer"),
    (("جستجو",), "search"),
    (("ورود گروهی", "بارگذاری", "آپلود"), "upload"),
    (("اکسل", "xlsx"), "table"),
    (("دانلود", "قالب", "نمونه"), "download"),
    (("ثبت دریافتی", "دریافتی", "رسید"), "coins"),
    (("ذخیره",), "check"),
    (("افزودن", "جدید", "ایجاد", "＋", "ثبت تانکر", "ثبت ردیف", "ثبت مصرف", "ساخت"), "plus"),
    (("ثبت", "تایید", "تأیید"), "check"),
    (("انصراف", "لغو"), "x"),
    (("بازگشت", "برگشت"), "back"),
    (("نمایش", "دیدن", "مشاهده"), "eye"),
    (("بستن فاکتور", "بستن قرارداد", "بستن"), "lock"),
    (("بازکردن", "باز کردن"), "unlock"),
    (("برداشتن", "جدا کردن"), "minus"),
    (("بازگرداندن", "بازگردان", "برگردان"), "undo"),
    (("اجرا",), "play"),
    (("فیلتر",), "filter"),
    (("کاربر",), "user"),
    (("تنظیمات",), "gear"),
    (("فاکتور", "دریافتی"), "receipt"),
    (("قرارداد",), "doc"),
    (("گزارش",), "chart"),
    (("نرخ ارز", "نرخ", "تبدیل"), "exchange"),
    (("تاریخ", "امروز"), "calendar"),
    (("انتخاب همه",), "selectall"),
    (("هیچ‌کدام", "هیچ کدام"), "ban"),
    (("انتقال", "سطل بازیافت"), "move"),
    (("صفر کردن", "صفر"), "ban"),
    (("کپی",), "copy"),
    (("خروج",), "logout"),
    (("حساب", "مانده"), "coins"),
    (("تانکر", "ترانشیپ"), "truck"),
    (("استفاده", "راهنما"), "info"),
]


def _icon_svg(name):
    """آیکن SVG به‌صورت رشته (کوچک، هم‌رنگ متن)."""
    body = ICONS.get(name)
    if not body:
        return ""
    return ('<span class="bi" aria-hidden="true"><svg viewBox="0 0 24 24" fill="none" '
            'stroke="currentColor" stroke-width="2" stroke-linecap="round" '
            'stroke-linejoin="round">%s</svg></span>' % body)


def icon_for(text):
    """آیکن مناسب برای متن یک کلید."""
    t = (text or "").replace("\u200c", " ").replace("‌", " ").strip().lower()
    t = " ".join(t.split())
    for keys, name in BUTTON_ICON_RULES:
        for k in keys:
            if k.replace("\u200c", " ").lower() in t:
                return name
    return ""


BTN_RE = re.compile(r'<(button|a)\b([^>]*\bclass="[^"]*\bbtn\b[^"]*"[^>]*)>([^<>]{1,48})</\1>',
                    re.UNICODE)


def decorate_buttons(html):
    """کنار متن هر کلید، آیکن SVG مرتبط را می‌گذارد (یک‌بار در هر رندر)."""
    if not html or 'class="bi"' in html:
        return html

    def rep(m):
        tag, attrs, text = m.group(1), m.group(2), m.group(3)
        if 'class="bi"' in attrs:
            return m.group(0)
        name = icon_for(text)
        if not name:
            return m.group(0)
        return '<%s%s>%s<span class="bt">%s</span></%s>' % (tag, attrs, _icon_svg(name), text, tag)

    return BTN_RE.sub(rep, html)



# ---------------- هویت برنامه (ریشه) ----------------
DEFAULT_APP_NAME = "حسابداری ریشه"

# لوگوی برنامه: یک ریشه/جوانه با شاخه‌های ریشه (SVG، هم‌رنگ با نوار بالا)
ROOT_SVG_PATHS = (
    '<path d="M16 3.5v9"/>'                                  # ساقه
    '<path d="M16 7.5c-3.2 0-5.6-2-6.2-5.2 3.3.4 5.6 2.4 6.2 5.2z"/>'   # برگ چپ
    '<path d="M16 7.5c3.2 0 5.6-2 6.2-5.2-3.3.4-5.6 2.4-6.2 5.2z"/>'    # برگ راست
    '<path d="M16 12.5c0 4.2-2.4 7-6.4 8.6"/>'               # ریشه چپ
    '<path d="M16 12.5c0 4.2 2.4 7 6.4 8.6"/>'               # ریشه راست
    '<path d="M16 16.5c0 4-1.1 7.2-3.6 9.8"/>'               # ریشه میانی چپ
    '<path d="M16 16.5c0 4 1.1 7.2 3.6 9.8"/>'               # ریشه میانی راست
    '<path d="M16 12.5V22"/>'                                # ریشه اصلی
)


def app_name():
    return (settings_dict().get("app_name") or DEFAULT_APP_NAME).strip() or DEFAULT_APP_NAME


def root_logo(size=22, cls="lg"):
    """لوگوی برنامه (ریشه) به‌صورت SVG درون‌خطی."""
    return ('<span class="%s" aria-hidden="true"><svg viewBox="0 0 32 32" width="%d" height="%d" '
            'fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" '
            'stroke-linejoin="round">%s</svg></span>' % (cls, size, size, ROOT_SVG_PATHS))


ROOT_WATERMARK_PATHS = (
    # ساقه اصلی
    '<path d="M120 2v52"/>'
    # ریشه‌های اصلی چپ و راست
    '<path d="M120 54c-8 8-20 12-33 18-16 7-27 17-34 30"/>'
    '<path d="M120 54c8 8 20 12 33 18 16 7 27 17 34 30"/>'
    # ریشه‌های میانی
    '<path d="M120 66c-3 14-10 24-21 32-9 7-15 16-18 27"/>'
    '<path d="M120 66c3 14 10 24 21 32 9 7 15 16 18 27"/>'
    # ریشه عمودی
    '<path d="M120 54v62c0 12-3 23-9 32"/>'
    # موهای ریشه
    '<path d="M87 72c-15 3-27 10-36 20"/>'
    '<path d="M153 72c15 3 27 10 36 20"/>'
    '<path d="M60 92c-13 2-24 7-33 15"/>'
    '<path d="M180 92c13 2 24 7 33 15"/>'
    '<path d="M99 98c-9 6-16 14-20 23"/>'
    '<path d="M141 98c9 6 16 14 20 23"/>'
)


def root_watermark_css():
    """نقش ریشه در پس‌زمینه صفحه (خیلی کم‌رنگ)."""
    svg = ('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 240 150" fill="none" '
           'stroke="#0d6b7a" stroke-width="6" stroke-linecap="round" stroke-linejoin="round">'
           + ROOT_WATERMARK_PATHS + '</svg>')
    uri = "data:image/svg+xml;utf8," + urllib.parse.quote(svg)
    return ("body::before{content:'';position:fixed;inset:0;pointer-events:none;z-index:0;"
            "background-image:url(\"" + uri + "\");background-repeat:no-repeat;"
            "background-position:center 58%;background-size:min(64vmin,620px) auto;opacity:.07}"
            "main{position:relative;z-index:1}header{position:relative;z-index:50}")


# ---------------- حضور کاربران (آنلاین‌ها) ----------------
PRESENCE_TOUCH = {}
ONLINE_WINDOW_MIN = 5


def has_avatar(uid):
    if not uid:
        return False
    return q("SELECT 1 x FROM user_avatars WHERE user_id=?", (uid,), one=True) is not None


def avatar_url(uid):
    row = q("SELECT updated_at FROM user_avatars WHERE user_id=?", (uid,), one=True)
    if not row:
        return ""
    return "/avatars/%d?v=%s" % (uid, urllib.parse.quote(str(row["updated_at"] or "")))


def touch_presence(user, path):
    """آخرین حضور کاربر را ثبت می‌کند (حداکثر هر ۲۵ ثانیه یک نوشتن)."""
    import time as _time
    uid = user.get("id") if isinstance(user, dict) else None
    if not uid:
        return
    now = _time.time()
    prev = PRESENCE_TOUCH.get(uid) or (0, "")
    if now - prev[0] < 25 and prev[1] == path:
        return
    PRESENCE_TOUCH[uid] = (now, path)
    try:
        ex("UPDATE users SET last_seen=strftime('%Y-%m-%d %H:%M:%S','now'), last_page=? WHERE id=?",
           (path, uid))
    except Exception:
        pass


def online_users(window_min=ONLINE_WINDOW_MIN):
    """کاربرانی که در چند دقیقه اخیر روی سیستم کار کرده‌اند."""
    return q("""SELECT u.id, u.username, u.full_name, u.role, u.last_page, u.last_seen,
                       CAST(strftime('%s','now') - strftime('%s', u.last_seen) AS INTEGER) secs
                FROM users u
                WHERE COALESCE(u.last_seen,'')<>'' AND u.active=1
                  AND u.last_seen >= datetime('now', ?)
                ORDER BY u.last_seen DESC""", ("-%d minutes" % window_min,))


PAGE_LABELS = [
    ("/invoices/", "فرم فاکتور"), ("/invoices", "فاکتورها"), ("/items/import", "ورود گروهی تانکر"),
    ("/items/search", "جستجوی تانکرها"), ("/items/new", "ثبت تانکر"), ("/items/edit", "ویرایش تانکر"),
    ("/items/fields", "کاتالوگ مشخصات"), ("/items/", "تانکر"), ("/items", "تانکرها"),
    ("/journal/new", "ثبت روزنامه"), ("/journal/edit", "ویرایش روزنامه"), ("/journal", "روزنامه"),
    ("/contracts", "قراردادها"), ("/accounts", "حساب‌ها"), ("/products", "کالاها"), ("/ports", "بنادر"),
    ("/cost-types", "کاتالوگ هزینه"), ("/settings", "تنظیمات"), ("/users", "کاربران"),
    ("/reports/account", "گزارش حساب"), ("/reports/contract", "گزارش قرارداد"), ("/reports", "گزارش‌ها"),
    ("/oil", "رسیدات جنسی"), ("/rates", "نرخ ارز"), ("/profile", "پروفایل"), ("/online", "آنلاین‌ها"),
    ("/login", "صفحه ورود"),
]


def page_label(path):
    p = (path or "/").split("?")[0]
    for key, label in PAGE_LABELS:
        if p.startswith(key):
            return label
    return "داشبورد" if p in ("/", "") else p


def ago_text(secs):
    secs = int(secs or 0)
    if secs < 60:
        return "همین حالا"
    if secs < 3600:
        return "%d دقیقه پیش" % (secs // 60)
    return "%d ساعت پیش" % (secs // 3600)


def online_pill(user, users_list=None):
    """نشان «آنلاین» در نوار کاربر + فهرست بازشو (به سمت بالا باز می‌شود)."""
    users_list = online_users() if users_list is None else users_list
    n = len(users_list)
    items = []
    for u in users_list:
        me = " (شما)" if user and u["id"] == user["id"] else ""
        items.append('<li><span class="nmx">%s%s</span><span class="mut">%s — %s</span></li>'
                     % (esc(u["full_name"] or u["username"]), me,
                        esc(page_label(u["last_page"])), esc(ago_text(u["secs"]))))
    more = ""
    if can_activity(user):
        more = '<a class="onl-all" href="/activity" style="margin-top:4px">تاریخچه فعالیت‌ها</a>'
    return ('<details class="onl" id="onl">'
            '<summary><span class="dot%s"></span><span id="onl-n">%d</span> آنلاین</summary>'
            '<div class="onl-pop"><div class="onl-h">هم‌اکنون روی سیستم (%d نفر)</div>'
            '<ul id="onl-list">%s</ul>'
            '<a class="onl-all" href="/online">کاربران آنلاین</a>%s</div></details>'
            % ("" if n else " off", n, n,
               "".join(items) or '<li class="mut">کسی آنلاین نیست.</li>', more))


ONLINE_JS = """
(function () {
  var box = document.getElementById('onl');
  if (!box) return;
  function refresh() {
    fetch('/api/online', { headers: { 'X-Requested-With': 'fetch' } })
      .then(function (r) { return r.json(); })
      .then(function (d) {
        var n = document.getElementById('onl-n');
        if (n) n.textContent = d.count;
        var dot = box.querySelector('.dot');
        if (dot) dot.className = 'dot' + (d.count ? '' : ' off');
        var ul = document.getElementById('onl-list');
        if (ul) {
          ul.innerHTML = d.users.length ? d.users.map(function (u) {
            return '<li><span class="nmx">' + u.name + (u.me ? ' (شما)' : '') + '</span>' +
                   '<span class="mut">' + u.page + ' — ' + u.ago + '</span></li>';
          }).join('') : '<li class="mut">کسی آنلاین نیست.</li>';
        }
      })
      .catch(function () {});
  }
  refresh();
  setInterval(refresh, 20000);
  document.addEventListener('visibilitychange', function () {
    if (!document.hidden) refresh();
  });
  // کلیک بیرون کادر = بسته شدن؛ Esc هم می‌بندد
  document.addEventListener('click', function (e) {
    if (box.open && !box.contains(e.target)) box.open = false;
  });
  document.addEventListener('keydown', function (e) {
    if (e.key === 'Escape' && box.open) box.open = false;
  });
})();
"""


# ---------------- تاریخچه فعالیت‌ها ----------------
# هر عملیات ثبت/ویرایش/حذف با نام کاربر، زمان (شمسی و میلادی) و شرح دقیق ذخیره می‌شود
# تا در کار چند‌کاربره معلوم باشد «چه کسی، کِی، چه کاری کرد».
ACT_RULES = [
    ("/login", "ورود به سیستم", "کاربر", None),
    ("/logout", "خروج از سیستم", "کاربر", None),
    ("/accounts/save", "ثبت/ویرایش حساب", "حساب", "id"),
    ("/accounts/delete", "حذف حساب", "حساب", "id"),
    ("/accounts/open", "بازکردن حساب", "حساب", "id"),
    ("/products/save", "ثبت/ویرایش کالا", "کالا", "id"),
    ("/ports/save", "ثبت/ویرایش بندر", "بندر", "id"),
    ("/licenses/save", "ثبت/ویرایش جواز", "جواز", "id"),
    ("/cost-types/save", "ثبت/ویرایش کاتالوگ هزینه", "کاتالوگ هزینه", "id"),
    ("/users/save", "ثبت/ویرایش کاربر", "کاربر", "id"),
    ("/contracts/save", "ثبت/ویرایش قرارداد", "قرارداد", "id"),
    ("/contracts/close", "بستن قرارداد", "قرارداد", "id"),
    ("/contracts/open", "بازکردن قرارداد", "قرارداد", "id"),
    ("/contracts/delete", "حذف قرارداد", "قرارداد", "id"),
    ("/items/fields/save", "ثبت/ویرایش مشخصه تانکر", "کاتالوگ مشخصات", "id"),
    ("/items/fields/delete", "حذف مشخصه تانکر", "کاتالوگ مشخصات", "id"),
    ("/items/fields/toggle", "تغییر وضعیت مشخصه تانکر", "کاتالوگ مشخصات", "id"),
    ("/items/save", "ثبت/ویرایش تانکر", "تانکر", "id"),
    ("/items/delete", "حذف تانکر (سطل بازیافت)", "تانکر", "ids"),
    ("/items/bulk", "عملیات گروهی تانکرها", "تانکر", "ids"),
    ("/items/costs/save", "ثبت هزینه‌های تانکر", "تانکر", "item_id"),
    ("/items/costs/action", "عملیات هزینه‌های تانکر", "تانکر", "ids"),
    ("/items/costs/import", "ورود هزینه‌ها از اکسل (مسیر قدیمی)", "تانکر", "invoice_id"),
    ("/items/import/commit", "ورود گروهی تانکرها از اکسل", "تانکر", None),
    ("/items/new-invoice", "ساخت فاکتور از تانکرها", "فاکتور", None),
    ("/items/xlsx", "خروجی اکسل تانکرها", "تانکر", "ids"),
    ("/invoices/save", "ثبت/ویرایش فاکتور", "فاکتور", "id"),
    ("/invoices/delete", "حذف فاکتور", "فاکتور", "id"),
    ("/invoices/close", "بستن فاکتور", "فاکتور", "id"),
    ("/invoices/open", "بازکردن فاکتور", "فاکتور", "id"),
    ("/invoices/recalc-all", "بازمحاسبه جمع همه فاکتورها", "فاکتور", None),
    ("/invoices/note/save", "ذخیره شرح فاکتور", "فاکتور", "id"),
    ("/invoices/expense/save", "ثبت مصرف متفرقه", "فاکتور", "invoice_id"),
    ("/invoices/expense/delete", "حذف مصرف متفرقه", "فاکتور", "invoice_id"),
    ("/invoices/tranship/save", "ثبت ترانشیپ", "فاکتور", "invoice_id"),
    ("/invoices/import", "ورود گروهی تانکرها از اکسل", "فاکتور", "invoice_id"),
    ("/journal/save", "ثبت/ویرایش سند روزنامه", "روزنامه", "id"),
    ("/journal/delete", "حذف سند روزنامه", "روزنامه", "id"),
    ("/journal/import", "ورود روزنامه از اکسل", "روزنامه", None),
    ("/oil/save", "ثبت رسید جنسی", "رسید جنسی", "id"),
    ("/rates/save", "تغییر نرخ ارز", "تنظیمات", None),
    ("/settings/save", "تغییر تنظیمات", "تنظیمات", None),
    ("/profile/avatar", "تغییر عکس کاربر", "پروفایل", None),
    ("/profile/password", "تغییر رمز عبور", "پروفایل", None),
]

# کارهایی که با GET انجام می‌شوند (صفر کردن، کپی، بازمحاسبه) هم ثبت می‌شوند
ACT_GET_RULES = [
    (r"^/items/(\d+)/customer/zero$", "صفر کردن سمت مشتری (تانکر)", "تانکر"),
    (r"^/items/(\d+)/producer/zero$", "صفر کردن سمت محصول‌کننده (تانکر)", "تانکر"),
    (r"^/items/(\d+)/producer/copy$", "کپی هزینه مشتری به محصول‌کننده", "تانکر"),
    (r"^/items/(\d+)/recalc$", "بازمحاسبه تانکر", "تانکر"),
    (r"^/contracts/(\d+)/recalc$", "بازمحاسبه قرارداد", "قرارداد"),
    (r"^/cost-types/recalc$", "اعمال قاعده‌های هزینه روی همه تانکرها", "کاتالوگ هزینه"),
]

# کارهای POSTی که شناسه در مسیر دارند
ACT_POST_RULES = [
    (r"^/invoices/(\d+)/costs/import$", "ورود گروهی هزینه‌های فاکتور از اکسل", "فاکتور"),
]

# انواع عملیات گروهی تانکرها
ACT_BULK = {
    "move": "انتقال تانکر به فاکتور دیگر",
    "free": "برداشتن تانکر از فاکتور",
    "delete": "حذف تانکر (سطل بازیافت)",
    "restore": "بازگرداندن تانکر از سطل بازیافت",
    "purge": "حذف همیشگی تانکر",
}

ACT_ENTITY_SQL = {
    "تانکر": "SELECT waybill_no, plate, date FROM items WHERE id=?",
    "فاکتور": "SELECT number, date FROM invoices WHERE id=?",
    "حساب": "SELECT name FROM accounts WHERE id=?",
    "قرارداد": "SELECT name FROM contracts WHERE id=?",
    "کاربر": "SELECT full_name, username FROM users WHERE id=?",
    "کالا": "SELECT name FROM products WHERE id=?",
    "بندر": "SELECT name FROM ports WHERE id=?",
    "کاتالوگ هزینه": "SELECT name FROM cost_types WHERE id=?",
    "روزنامه": "SELECT note, amount_afn, amount_usd, date FROM journal WHERE id=?",
}


def act_rule(path):
    """(عنوان کار، نوع رکورد، کلید شناسه) برای یک مسیر POST."""
    for p, action, entity, id_key in ACT_RULES:
        if p == path:
            return action, entity, id_key
    return "", "", None


def _ids_of(form, key):
    if not key:
        return []
    raw = form.get(key) or ""
    out = []
    for part in str(raw).replace(",", " ").split():
        if part.isdigit():
            out.append(int(part))
    return out


def act_describe(entity, rid):
    """شرح خوانا از یک رکورد (پلاک/شماره فاکتور/نام…)."""
    sql = ACT_ENTITY_SQL.get(entity)
    if not sql or not rid:
        return ""
    try:
        row = q(sql, (rid,), one=True)
    except Exception:
        row = None
    if not row:
        return ""
    if entity == "تانکر":
        bits = []
        if row["waybill_no"]:
            bits.append("بارنامه " + str(row["waybill_no"]))
        if row["plate"]:
            bits.append("پلاک " + str(row["plate"]))
        if row["date"]:
            bits.append("تاریخ " + str(row["date"]))
        return " | ".join(bits)
    if entity == "فاکتور":
        return "شماره " + str(row["number"])
    if entity == "کاربر":
        return " | ".join(x for x in (row["full_name"], row["username"]) if x)
    if entity == "روزنامه":
        bits = []
        if row["note"]:
            bits.append(str(row["note"]))
        if row["amount_afn"]:
            bits.append("افغانی %s" % money(row["amount_afn"]))
        if row["amount_usd"]:
            bits.append("دالر %s" % money(row["amount_usd"]))
        return " | ".join(bits)
    return str(row["name"] or "")


def act_summary(entity, ids, form):
    """شرح کوتاه: یک رکورد با جزئیات، چند رکورد با شمارش."""
    ids = [i for i in ids if i]
    if not ids:
        for k in ("note", "name", "number"):
            if form.get(k):
                return str(form[k])[:120]
        return ""
    if len(ids) == 1:
        return act_describe(entity, ids[0]) or ("شناسه %d" % ids[0])
    names = [act_describe(entity, i) for i in ids[:3]]
    names = [n for n in names if n]
    txt = "، ".join(names)
    if len(ids) > 3:
        txt += " و %d مورد دیگر" % (len(ids) - 3)
    return txt or ("%d مورد" % len(ids))


def act_result(res):
    """پیام نتیجه از آدرس بازگشت (msg=…) — همان چیزی که کاربر روی صفحه می‌بیند."""
    try:
        if res and res[0] == "redirect":
            qs = urllib.parse.parse_qs(urllib.parse.urlparse(res[1]).query)
            return (qs.get("msg") or [""])[0][:300]
    except Exception:
        pass
    return ""


def log_activity(user, action, entity="", entity_id="", summary="", result="", path="", ip=""):
    """یک ردیف در تاریخچه فعالیت‌ها ثبت می‌کند."""
    if not action:
        return
    now = J.datetime.now(J.AFG_TZ)
    jy, jm, jd = J.g2j(now.year, now.month, now.day)
    ex("""INSERT INTO activity_log(ts,jdate,jtime,user_id,username,full_name,role,
             action,entity,entity_id,summary,result,path,ip)
          VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
       (now.strftime("%Y-%m-%d %H:%M:%S"), "%04d/%02d/%02d" % (jy, jm, jd),
        now.strftime("%H:%M"), (user or {}).get("id"), (user or {}).get("username") or "",
        (user or {}).get("full_name") or "", (user or {}).get("role") or "",
        action, entity or "", str(entity_id or ""), (summary or "")[:300],
        (result or "")[:300], path or "", ip or ""))


def act_form_summary(entity, form):
    """شرح از خود فرم (وقتی رکورد تازه ساخته شده و شناسه نداریم)."""
    if entity == "تانکر":
        bits = []
        if form.get("waybill_no"):
            bits.append("بارنامه " + str(form["waybill_no"]))
        if form.get("plate"):
            bits.append("پلاک " + str(form["plate"]))
        if form.get("date"):
            bits.append("تاریخ " + str(form["date"]))
        return " | ".join(bits)
    if entity == "فاکتور":
        return ("شماره " + str(form["number"])) if form.get("number") else ""
    return ""


def log_request(user, method, path, form, res, ip=""):
    """ثبت خودکار نتیجه یک درخواست در تاریخچه (بدون دست‌زدن به تک‌تک هندلرها)."""
    if not res or res[0] != "redirect":
        return
    action, entity, ids = "", "", []
    if method == "POST":
        action, entity, id_key = act_rule(path)
        ids = _ids_of(form, id_key)
        if not action:
            for rx, act, ent in ACT_POST_RULES:
                mt = re.match(rx, path)
                if mt:
                    action, entity = act, ent
                    ids = [int(g) for g in mt.groups() if g and g.isdigit()]
                    break
        if path == "/items/bulk":
            action = ACT_BULK.get((form.get("action") or form.get("op") or "").strip(), "")
    elif method == "GET":
        for rx, act, ent in ACT_GET_RULES:
            mt = re.match(rx, path)
            if mt:
                action, entity = act, ent
                ids = [int(g) for g in mt.groups() if g and g.isdigit()]
                break
    if not action:
        return
    msg = act_result(res)
    # اگر کار انجام نشده باشد (پیام «انجام نشد»)، چیزی در تاریخچه ثبت نمی‌شود
    if msg and ("انجام نشد" in msg or "تغییر نکرد" in msg or "پیدا نشد" in msg):
        return
    if path == "/login":
        uname = (form.get("username") or "").strip()
        row = q("SELECT * FROM users WHERE username=?", (uname,), one=True)
        log_activity(dict(row) if row else None, action, entity, "",
                     ("نام کاربری " + uname) if uname else "", msg, path, ip)
        return
    if user is None:
        return
    # اگر شناسه در فرم نبود، از آدرس بازگشت (‎/items/259‎) برداشته می‌شود
    if not ids:
        mt = re.search(r"/(\d+)(?:$|[?/])", urllib.parse.urlparse(res[1]).path)
        if mt:
            ids = [int(mt.group(1))]
    summary = act_summary(entity, ids, form)
    if not summary:
        summary = act_form_summary(entity, form)
    log_activity(user, action, entity, ",".join(str(i) for i in ids[:20]), summary, msg, path, ip)


# مدت نگهداری تاریخچه (ماه) — 0 یعنی هیچ‌وقت پاک نشود
ACTIVITY_KEEP_OPTIONS = [(0, "نگه‌داشتن همه (بدون پاک‌سازی خودکار)"),
                         (1, "۱ ماه"), (3, "۳ ماه"), (6, "۶ ماه"), (12, "۱ سال")]


def activity_keep_months():
    """مدت نگهداری تنظیم‌شده برای تاریخچه فعالیت‌ها (ماه؛ 0 = همیشه)."""
    try:
        v = int(float(settings_dict().get("activity_keep", "0") or 0))
    except (TypeError, ValueError):
        return 0
    return v if v in (0, 1, 3, 6, 12) else 0


def jalali_minus_months(months):
    """تاریخ شمسی «n ماه پیش» به شکل 1405/09/07 (برای مقایسه رشته‌ای)."""
    jy, jm, jd = J.today_j()
    total = (jy * 12 + (jm - 1)) - int(months)
    ny, nm = divmod(total, 12)
    nm += 1
    nd = min(jd, J.month_len(ny, nm))
    return "%04d/%02d/%02d" % (ny, nm, nd)


def activity_cutoff(months):
    """مرز پاک‌سازی: ردیف‌های قدیمی‌تر از این تاریخ حذف می‌شوند ('' = پاک نکن)."""
    if not months:
        return ""
    return jalali_minus_months(months)


def purge_activity(months=None, everything=False):
    """پاک کردن تاریخچه: همه، یا ردیف‌های قدیمی‌تر از n ماه. تعداد حذف‌شده را برمی‌گرداند."""
    if everything:
        n = q("SELECT COUNT(*) c FROM activity_log", one=True)["c"]
        ex("DELETE FROM activity_log")
        cutoff = "همه"
    else:
        cutoff = activity_cutoff(months if months is not None else activity_keep_months())
        if not cutoff:
            return 0
        n = q("SELECT COUNT(*) c FROM activity_log WHERE substr(jdate,1,10) < ?", (cutoff,), one=True)["c"]
        ex("DELETE FROM activity_log WHERE substr(jdate,1,10) < ?", (cutoff,))
    set_setting("activity_last_purge", J.fmt(J.today_j()))
    set_setting("activity_last_cutoff", cutoff)
    set_setting("activity_last_purge_count", str(n))
    return n


def auto_purge_activity(force=False):
    """پاک‌سازی خودکار تاریخچه بر اساس تنظیمات — حداکثر یک بار در روز."""
    months = activity_keep_months()
    if not months:
        return 0
    today = J.fmt(J.today_j())
    if not force and (settings_dict().get("activity_auto_date") or "") == today:
        return 0
    n = purge_activity(months)
    set_setting("activity_auto_date", today)
    return n


def activity_rows(user_id=None, action="", entity="", fr="", to="", qtxt="", limit=300):
    """ردیف‌های تاریخچه با فیلتر کاربر/نوع کار/رکورد/بازه تاریخ شمسی/جستجو."""
    sql = "SELECT * FROM activity_log WHERE 1=1"
    args = []
    if user_id:
        sql += " AND user_id=?"
        args.append(int(user_id))
    if action:
        sql += " AND action=?"
        args.append(action)
    if entity:
        sql += " AND entity=?"
        args.append(entity)
    if fr and to:
        sql += " AND substr(jdate,1,10) BETWEEN ? AND ?"
        args += [fr, to]
    elif fr:
        sql += " AND substr(jdate,1,10)>=?"
        args.append(fr)
    elif to:
        sql += " AND substr(jdate,1,10)<=?"
        args.append(to)
    if qtxt:
        sql += (" AND (summary LIKE ? OR result LIKE ? OR username LIKE ? OR full_name LIKE ?"
                " OR entity_id LIKE ? OR path LIKE ?)")
        like = "%" + qtxt + "%"
        args += [like] * 6
    sql += " ORDER BY id DESC LIMIT ?"
    args.append(int(limit))
    return q(sql, args)


def activity_filters(c):
    """فیلترهای تاریخچه فعالیت‌ها (بازه شمسی + جستجو)."""
    fr = (c.query.get("from") or "").strip()
    to = (c.query.get("to") or "").strip()
    for name, val in (("from", fr), ("to", to)):
        if val:
            try:
                fixed = J.fmt(J.parse(val))
            except Exception:
                fixed = ""
            if name == "from":
                fr = fixed
            else:
                to = fixed
    return (fr, to, (c.query.get("q") or "").strip(),
            (c.query.get("user") or "").strip(), (c.query.get("action") or "").strip(),
            (c.query.get("entity") or "").strip())


def activity_table(rows, empty="هنوز فعالیتی ثبت نشده است."):
    out = []
    for r in rows:
        out.append(dict(
            when="<b>%s</b><br><span class=\"mut\">%s</span>" % (esc(r["jdate"]), esc(r["jtime"])),
            who="<b>%s</b><br><span class=\"mut\">%s</span>" % (
                esc(r["full_name"] or r["username"] or "—"), esc(r["username"] or "")),
            action="<b>%s</b><br><span class=\"mut\">%s</span>" % (esc(r["action"]), esc(r["entity"] or "")),
            detail=esc(r["summary"] or "—") + (
                ('<br><span class="mut">' + esc(r["result"]) + '</span>') if r["result"] else ""),
            rid=esc(r["entity_id"] or "—")))
    return rows_to_table(out, [("when", "تاریخ و ساعت", "", True), ("who", "کاربر", "", True),
                               ("action", "کار", "", True), ("detail", "شرح", "", True),
                               ("rid", "شناسه")], empty=empty)


def can_activity(u):
    """تاریخچه فعالیت‌ها: مدیر و ناظر."""
    return bool(u) and u["role"] in ("admin", "observer")


def h_activity(c):
    """صفحه «تاریخچه فعالیت‌ها»."""
    u = c.user
    if not u:
        return ("redirect", "/login")
    if not can_activity(u):
        return ("html", layout(u, "دسترسی ندارید",
                              '<div class="err">تاریخچه فعالیت‌ها فقط برای مدیر سیستم و ناظر است.</div>'
                              '<p class="mut"><a href="/">بازگشت به داشبورد</a></p>'))
    try:
        auto_purge_activity()          # پاک‌سازی خودکار بر اساس مدت نگهداری تنظیم‌شده
    except Exception:
        pass
    fr, to, qtxt, uid, action, entity = activity_filters(c)
    rows = activity_rows(int(uid) if uid.isdigit() else None, action, entity, fr, to, qtxt)
    st = settings_dict()
    keep = activity_keep_months()
    keep_label = dict(ACTIVITY_KEEP_OPTIONS).get(keep, "—")
    last_purge = (st.get("activity_last_purge") or "").strip()
    last_count = (st.get("activity_last_purge_count") or "").strip()
    purge_note = ('نگهداری فعلی: <b>%s</b>' % keep_label)
    last_cutoff = (st.get("activity_last_cutoff") or "").strip()
    if last_purge:
        purge_note += ' | آخرین پاک‌سازی: <b>%s</b>' % esc(last_purge)
        if last_cutoff and last_cutoff != "همه":
            purge_note += ' (قدیمی‌تر از %s)' % esc(last_cutoff)
        if last_count:
            purge_note += ' — %s ردیف' % esc(last_count)
    if u["role"] == "admin":
        keep_opts = "".join(
            '<option value="%s">قدیمی‌تر از %s</option>' % (m, esc(lbl))
            for m, lbl in ACTIVITY_KEEP_OPTIONS if m)
        purge_box = ('<div class="card"><h2>پاک کردن تاریخچه</h2>'
                     '<p class="mut">' + purge_note + '</p>'
                     '<form method="post" action="/activity/purge" class="actions" '
                     'onsubmit="return confirm(\'ردیف‌های انتخاب‌شده از تاریخچه پاک می‌شوند و برگشت‌پذیر '
                     'نیستند. مطمئن هستید؟\')">'
                     '<div class="f" style="max-width:280px;margin:0"><label>چه چیزی پاک شود؟</label>'
                     '<select name="scope"><option value="">— انتخاب کنید —</option>'
                     + keep_opts +
                     '<option value="all">همه تاریخچه (بدون استثنا)</option></select></div>'
                     '<button class="btn red">پاک کردن</button>'
                     '<a class="btn gray" href="/settings">تغییر مدت نگهداری</a></form>'
                     '<p class="mut">پاک‌سازی خودکار: اگر در تنظیمات «مدت نگهداری تاریخچه» را ۱، ۳، ۶ یا ۱۲ ماه '
                     'بگذارید، ردیف‌های قدیمی‌تر روزی یک بار خودکار پاک می‌شوند (گزینه «نگه‌داشتن همه» این کار را '
                     'خاموش می‌کند).</p></div>')
    else:
        purge_box = ('<p class="mut">نگهداری تاریخچه: <b>%s</b>%s</p>'
                     % (keep_label, (' — آخرین پاک‌سازی: <b>%s</b>' % esc(last_purge)) if last_purge else ''))

    users_opts = "".join('<option value="%s" %s>%s</option>' % (
        r["id"], "selected" if uid == str(r["id"]) else "", esc(r["full_name"] or r["username"]))
        for r in q("SELECT id, username, full_name FROM users ORDER BY full_name"))
    acts = "".join('<option value="%s" %s>%s</option>' % (esc(a), "selected" if action == a else "", esc(a))
                   for a in [r["action"] for r in q(
                       "SELECT DISTINCT action FROM activity_log ORDER BY action")])
    ents = "".join('<option value="%s" %s>%s</option>' % (esc(a), "selected" if entity == a else "", esc(a))
                   for a in [r["entity"] for r in q(
                       "SELECT DISTINCT entity FROM activity_log WHERE entity<>'' ORDER BY entity")])
    body = ('<h1>تاریخچه فعالیت‌ها</h1>'
            '<p class="mut">هر ثبت، ویرایش، حذف، ورود و خروج با نام کاربر و ساعت دقیق اینجا ثبت می‌شود؛ '
            'پس معلوم است کدام تانکر را چه کسی و کِی حذف یا تغییر داده. حداکثر ۳۰۰ ردیف آخر نمایش داده می‌شود.</p>'
            '<div class="card"><form method="get" action="/activity">'
            '<div class="form-grid">'
            '<div class="f"><label>کاربر</label><select name="user"><option value="">همه کاربران</option>'
            + users_opts + '</select></div>'
            '<div class="f"><label>نوع کار</label><select name="action"><option value="">همه کارها</option>'
            + acts + '</select></div>'
            '<div class="f"><label>بخش</label><select name="entity"><option value="">همه بخش‌ها</option>'
            + ents + '</select></div>'
            '<div class="f"><label>از تاریخ</label><input type="text" name="from" value="'
            + esc(fr) + '" placeholder="1405/09/01"></div>'
            '<div class="f"><label>تا تاریخ</label><input type="text" name="to" value="'
            + esc(to) + '" placeholder="1405/09/30"></div>'
            '<div class="f"><label>جستجو</label><input type="text" name="q" value="'
            + esc(qtxt) + '" placeholder="پلاک، شماره فاکتور، نام کاربر…"></div>'
            '</div><div class="actions"><button class="btn">نمایش</button>'
            '<a class="btn gray" href="/activity">پاک کردن فیلترها</a>'
            '<a class="btn gray" href="/activity?from=&amp;to=&amp;all=1">همه فعالیت‌ها</a></div></form></div>'
            + purge_box + activity_table(rows))
    return ("html", layout(u, "تاریخچه فعالیت‌ها", body, "/activity", c.query.get("msg")))


def h_activity_purge(c):
    """پاک کردن تاریخچه فعالیت‌ها (فقط مدیر): همه یا قدیمی‌تر از ۱/۳/۶/۱۲ ماه."""
    u = c.user
    if not u:
        return ("redirect", "/login")
    if not u["role"] == "admin":
        return msg_ok(c, "/activity", "پاک کردن تاریخچه فقط کار مدیر سیستم است.")
    scope = (c.g("scope") or "").strip()
    if scope == "all":
        n = purge_activity(everything=True)
        return msg_ok(c, "/activity", "همه تاریخچه فعالیت‌ها پاک شد (%d ردیف)." % n)
    if scope.isdigit() and int(scope) in (1, 3, 6, 12):
        months = int(scope)
        n = purge_activity(months)
        keep = dict(ACTIVITY_KEEP_OPTIONS).get(months, "%d ماه" % months)
        return msg_ok(c, "/activity",
                      "فعالیت‌های قدیمی‌تر از %s پاک شد (%d ردیف)." % (keep, n))
    return msg_ok(c, "/activity", "مدت مورد نظر انتخاب نشده؛ هیچ ردیفی پاک نشد.")


def item_activity_card(item_id):
    """کارت «تاریخچه این تانکر» برای صفحه تانکر."""
    rows = q("""SELECT * FROM activity_log WHERE entity='تانکر'
                AND (',' || entity_id || ',') LIKE ? ORDER BY id DESC LIMIT 40""",
             ("%," + str(item_id) + ",%",))
    if not rows:
        return ""
    return ('<div class="card"><h2>تاریخچه این تانکر</h2>'
            '<p class="mut">چه کسی و کِی این تانکر را ثبت، ویرایش یا حذف کرده است.</p>'
            + activity_table(rows, empty="") + '</div>')


def layout(user, title, body, active=None, msg=None, err=None, p=False, crumbs=None):
    if user:
        links = "".join(
            '<a href="%s" class="%s">%s</a>' % (u, "on" if u == active else "", esc(t))
            for u, t, perm in NAV if perm is None or can(user, perm) or user["role"] == "observer")
        _nm = esc(user["full_name"] or user["username"])
        _av = avatar_url(user["id"])
        bar = ('<header><div class="brand">' + root_logo()
               + '<span class="bname">' + esc(app_name()) + '</span></div>'
               '<nav>' + links + '</nav></header>')
        # نوار کاربر: پایین سمت چپ صفحه، ثابت — تا با تغییر اندازه صفحه جابه‌جا نشود
        dock = ('<div class="userdock">'
                + ('<img class="avt" src="%s" alt="عکس کاربر">' % _av if _av else '')
                + online_pill(user)
                + '<a class="nm" href="/profile" title="پروفایل و عکس من"><b>' + _nm + '</b><span>'
                + esc(ROLE_LABEL.get(user["role"], user["role"])) + '</span></a>'
                '<a class="out" href="/logout">خروج</a></div>')
    else:
        bar = ('<header><div class="brand">' + root_logo()
               + '<span class="bname">' + esc(app_name()) + '</span></div></header>')
        dock = '' 
    if crumbs:
        parts = []
        for i, (label, url) in enumerate(crumbs):
            last = (i == len(crumbs) - 1)
            if last or not url:
                parts.append('<span class="cur">%s</span>' % esc(label))
            else:
                parts.append('<a href="%s">%s</a>' % (esc(url), esc(label)))
                parts.append('<span class="sep">›</span>')
        body = ('<nav class="crumbs">%s<a class="back" href="#" onclick="history.back();return false">'
                '→ بازگشت</a></nav>' % "".join(parts)) + body
    body = decorate_buttons(body)      # آیکن SVG کنار متن کلیدها
    msgs = ""
    if err:
        msgs += '<div class="err">%s</div>' % esc(err)
    if msg:
        msgs += '<div class="ok">%s</div>' % esc(msg)

    # حالت چاپ/PDF گزارش‌ها (‎?print=1‎)
    if p:
        st = settings_dict()
        head = ('<div class="phead"><div class="pbrand">%s<br><span class="mut" style="font-size:11px">'
                '%s | %s</span></div><div class="pttl">%s<BR><span class="mut" style="font-size:11px">'
                'تاریخ چاپ: %s</span></div></div>'
                % (esc(st.get("company_name", "")), esc(st.get("company_phone", "")),
                   esc(st.get("company_address", "")), esc(title), esc(J.fmt(J.today_j()))))
        bar = ''
        dock = ''
        body = head + body
        msgs = ('<div class="noprint" style="text-align:left;margin-bottom:8px">'
                '<button class="btn" onclick="window.print()">چاپ / ذخیره PDF</button></div>')
        tail = ('<div class="pfoot">%s</div>' % esc(st.get("footer_text", "")))
    else:
        if user and active == "/reports":
            body = ('<div class="noprint actions">'
                    '<a class="btn gray" href="#" onclick="location.href=bkRep(\'print\');return false;">'
                    'چاپ / PDF این گزارش</a>'
                    '<a class="btn gray" href="#" onclick="location.href=bkRep(\'xlsx\');return false;">'
                    'دانلود اکسل این گزارش</a></div>'
                    + body)
        tail = ''
    script = "" if p else "<script>" + APP_JS + ONLINE_JS + "</script>"
    page = ('<!doctype html><html lang="fa" dir="rtl"><head><meta charset="utf-8">'
            '<meta name="viewport" content="width=device-width,initial-scale=1">'
            "<title>%s</title><style>%s%s</style></head><body class=\"%s\">%s<main>%s%s%s</main>%s</body></html>"
            % (esc(title), CSS + ("" if p else root_watermark_css()), PRINT_REPORT_CSS if p else "",
               "printing" if p else "", bar, msgs, body, tail, dock))
    return page.replace("</body></html>", script + "</body></html>")


def rows_to_table(rows, cols, total_row=None, empty="موردی ثبت نشده است."):
    if not rows:
        return '<p class="mut">%s</p>' % esc(empty)
    th = "".join("<th>%s</th>" % esc(c[1]) for c in cols)
    trs = []
    for r in rows:
        tds = []
        for c in cols:
            v = r[c[0]] if not callable(c[0]) else c[0](r)
            cls = ' class="num"' if len(c) > 2 and c[2] == "num" else ""
            tds.append("<td%s>%s</td>" % (cls, v if (len(c) > 3 and c[3]) else esc(v)))
        trs.append("<tr>%s</tr>" % "".join(tds))
    foot = ""
    if total_row:
        foot = "<tfoot><tr>%s</tr></tfoot>" % "".join(
            "<td>%s</td>" % (v if len(total_row) > i and total_row[i][1] else "") for i, v in enumerate(total_row))
    return '<div class="scroll"><table><thead><tr>%s</tr></thead><tbody>%s</tbody>%s</table></div>' % (th, "".join(trs), foot)


def txt(name, label, value="", req=False, type="text", hint="", extra=""):
    return ('<div class="f"><label>%s%s</label><input type="%s" name="%s" value="%s" %s %s>%s</div>'
            % (esc(label), " *" if req else "", type, name, esc(value), "required" if req else "",
               extra, '<div class="mut">%s</div>' % esc(hint) if hint else ""))


def num(name, label, value=0, req=False, hint="", step="any"):
    return txt(name, label, value, req, "number", hint, 'step="%s"' % step)


def datef(name, label, value=None, req=True):
    return txt(name, label, J.fmt(value or J.today_j()), req, "text", "قالب: 1405/03/11")


def sel(name, label, options, value=None, req=False, hint="", extra=""):
    opts = "".join('<option value="%s"%s>%s</option>'
                   % (esc(v), " selected" if str(v) == str(value) else "", esc(t)) for v, t in options)
    return ('<div class="f"><label>%s%s</label><select name="%s" %s %s>%s</select>%s</div>'
            % (esc(label), " *" if req else "", name, "required" if req else "", extra, opts,
               '<div class="mut">%s</div>' % esc(hint) if hint else ""))


def chk(name, label, checked=False):
    return ('<div class="f"><label style="color:#1e293b"><input type="checkbox" name="%s" value="1" %s '
            'style="width:auto"> %s</label></div>' % (name, "checked" if checked else "", esc(label)))


def frm(action, fields, submit="ذخیره", hidden=None, danger=False):
    h = "".join('<input type="hidden" name="%s" value="%s">' % (k, esc(v)) for k, v in (hidden or {}).items())
    return ('<form method="post" action="%s">%s<div class="form-grid">%s</div>'
            '<div class="actions"><button class="btn%s" type="submit">%s</button>'
            '<a class="btn gray" href="javascript:history.back()">انصراف</a></div></form>'
            % (esc(action), h, "".join(fields), " red" if danger else "", esc(submit)))


def account_options(types=None, include_closed=False):
    sql = "SELECT id,name,type FROM accounts"
    args = []
    if types:
        sql += " WHERE type IN (%s)" % ",".join("?" * len(types))
        args += list(types)
        if not include_closed:
            sql += " AND closed=0"
    elif not include_closed:
        sql += " WHERE closed=0"
    return [(r["id"], "%s (%s)" % (r["name"], ACC_TYPE.get(r["type"], r["type"])))
            for r in q(sql + " ORDER BY name", tuple(args))]


ACC_TYPE = {"customer": "مشتری", "sarrafi": "صرافی", "person": "اشخاص",
            "producer": "محصول‌کننده", "other": "دیگر"}

CALC_TYPES = {"by_cost": "به اساس هزینه", "per_ton": "فی تن",
              "convert_usd": "تبدیل به دالر به نرخ روز"}


# ─────────────────────────── هسته HTTP ───────────────────────────
class Ctx:
    def __init__(self, method, path, query, form, user, params=(), ip=""):
        self.method, self.path, self.query, self.form = method, path, query, form
        self.user, self.params = user, params
        self.ip = ip or ""
        self.flash = ""

    def g(self, k, default=""):
        v = self.form.get(k, self.query.get(k, default))
        return v if v is not None else default

    def gi(self, k, default=0):
        try:
            return int(float(self.g(k, default) or default))
        except (TypeError, ValueError):
            return default

    def gf(self, k, default=0.0):
        try:
            return float(str(self.g(k, default) or default).replace(",", ""))
        except (TypeError, ValueError):
            return default

    def gj(self, k, default=None):
        return J.parse(self.g(k, "")) if self.g(k, "") else (default or J.today_j())


def need(u, action):
    if not u:
        return ("redirect", "/login")
    if not can(u, action):
        return ("html", layout(u, "دسترسی ندارید",
                               '<div class="err">نقش شما (%s) اجازه این کار را ندارد.</div>'
                               % esc(ROLE_LABEL.get(u["role"], u["role"]))))
    return None


def msg_ok(c, url, text):
    return ("redirect", url + ("&" if "?" in url else "?") + "msg=" + urllib.parse.quote(text))


def recalc_many(*invoice_ids):
    """جمع چند فاکتور را از نو می‌سازد (وقتی تانکر جابه‌جا، ویرایش یا حذف می‌شود)."""
    done = set()
    for i in invoice_ids:
        try:
            i = int(i or 0)
        except (TypeError, ValueError):
            continue
        if i and i not in done:
            done.add(i)
            calc.recalc_invoice(i)


def item_invoice(iid):
    """شماره فاکتور فعلی یک تانکر (یا None)."""
    r = q("SELECT invoice_id FROM items WHERE id=?", (iid,), one=True)
    return r["invoice_id"] if r else None


# ---------------- ورود / خروج ----------------
def h_login_form(c):
    body = ('<div class="card login"><h1>ورود به سیستم</h1>'
            + frm("/login", [txt("username", "نام کاربری", req=True),
                             txt("password", "رمز عبور", type="password", req=True)], "ورود")
            + '<p class="mut" style="margin-top:12px">کاربران نمونه: admin/admin123 — accountant/acc123 — '
              'registrar/reg123 — producer/prod123 — observer/obs123</p></div>')
    return ("html", layout(None, "ورود", body))


def h_login(c):
    un, pw = c.g("username").strip(), c.g("password")
    u = q("SELECT * FROM users WHERE username=? AND active=1", (un,), one=True)
    if not u or not check_pw(pw, u["password"]):
        return ("html", layout(None, "ورود", '<div class="card login"><div class="err">نام کاربری یا رمز '
                               'اشتباه است.</div>' + frm("/login", [txt("username", "نام کاربری", un),
                               txt("password", "رمز عبور", type="password")], "ورود") + "</div>"))
    tok = secrets.token_urlsafe(24)
    SESSIONS[tok] = dict(u)
    return ("redirect", "/", [("Set-Cookie", "sid=%s; Path=/; HttpOnly; SameSite=Lax" % tok)])


def h_logout(c):
    if c.user:
        log_activity(c.user, "خروج از سیستم", "کاربر", c.user["id"],
                     c.user["full_name"] or c.user["username"], "", "/logout", c.ip or "")
    return ("redirect", "/login", [("Set-Cookie", "sid=; Path=/; Max-Age=0")])


# ---------------- داشبورد ----------------
def svg_bars(points, width=560, height=210, color="#0d6b7a", money_fmt=True):
    """نمودار ستونی ساده و راست‌به‌چپ (SVG بدون کتابخانه بیرونی)."""
    if not points:
        return '<p class="mut">داده‌ای برای نمایش نیست.</p>'
    pad_r, pad_l, pad_t, pad_b = 8, 8, 16, 26
    n = len(points)
    vals = [v for _, v in points]
    vmax = max(vals + [0])
    vmin = min(vals + [0])
    span = (vmax - vmin) or 1
    plot_w = width - pad_r - pad_l
    plot_h = height - pad_t - pad_b
    bw = max(6.0, plot_w / n * 0.62)
    zero_y = pad_t + plot_h * (vmax / span)
    parts = ['<svg viewBox="0 0 %d %d" width="100%%" height="%d" style="overflow:visible">' % (width, height, height)]
    parts.append('<line x1="%d" y1="%.1f" x2="%d" y2="%.1f" stroke="#cbd5e1"/>'
                 % (pad_l, zero_y, width - pad_r, zero_y))
    for i, (label, v) in enumerate(points):
        # راست‌به‌چپ: اولین ماه در سمت راست
        x = pad_l + plot_w - (i + 0.5) * plot_w / n - bw / 2
        h = abs(v) / span * plot_h
        y = zero_y - h if v >= 0 else zero_y
        col = color if v >= 0 else "#b91c1c"
        parts.append('<rect x="%.1f" y="%.1f" width="%.1f" height="%.1f" rx="3" fill="%s" opacity="0.9">'
                     '<title>%s: %s</title></rect>' % (x, y, bw, max(h, 1), col, esc(str(label)),
                                                       esc(money(v) if money_fmt else str(v))))
        parts.append('<text x="%.1f" y="%d" font-size="9" fill="#64748b" text-anchor="middle">%s</text>'
                     % (x + bw / 2, height - 8, esc(str(label)[:9])))
        if v:
            parts.append('<text x="%.1f" y="%.1f" font-size="8.5" fill="#334155" text-anchor="middle">%s</text>'
                         % (x + bw / 2, y - 3 if v >= 0 else y + h + 10, esc(money(v) if money_fmt else str(v))))
    parts.append("</svg>")
    return "".join(parts)


def svg_hbars(points, width=520, row_h=30, color="#0f766e"):
    """نمودار میله‌ای افقی برای مقایسه اقلام (مثل مشتریان)."""
    if not points:
        return '<p class="mut">داده‌ای برای نمایش نیست.</p>'
    vmax = max([v for _, v in points] + [1])
    height = row_h * len(points) + 10
    bar_max = width * 0.62
    parts = ['<svg viewBox="0 0 %d %d" width="100%%" height="%d">' % (width, height, height)]
    for i, (label, v) in enumerate(points):
        y = i * row_h + 6
        w = max(2.0, v / vmax * bar_max)
        parts.append('<text x="%d" y="%d" font-size="11" fill="#334155" text-anchor="end">%s</text>'
                     % (width - 4, y + 15, esc(str(label)[:22])))
        parts.append('<rect x="%.1f" y="%d" width="%.1f" height="%d" rx="4" fill="%s" opacity="0.9">'
                     '<title>%s</title></rect>' % (width - 8 - bar_max, y, w, row_h - 12, color, esc(money(v))))
        parts.append('<text x="%.1f" y="%d" font-size="10" fill="#0f172a" text-anchor="start">%s</text>'
                     % (width - 8 - bar_max - 6, y + 14, esc(money(v))))
    parts.append("</svg>")
    return "".join(parts)


def h_dash(c):
    u = c.user
    if not u:
        return ("redirect", "/login")
    ty, tm, _td = J.today_j()
    fy = J.fiscal_year((ty, tm, _td))
    f0, f1 = J.fy_range(fy)
    m0 = "%04d/%02d/01" % (ty, tm)
    m1 = "%04d/%02d/%02d" % (ty, tm, J.month_len(ty, tm))

    def inv_stats(d0, d1):
        return q("""SELECT COUNT(*) n, COALESCE(SUM(total_afn_customer),0) a,
                    COALESCE(SUM(total_usd_customer),0) b, COALESCE(SUM(total_kg),0) k,
                    COALESCE(SUM(total_phys_kg),0) ph, COALESCE(SUM(total_afn_producer),0) c
                    FROM invoices WHERE date BETWEEN ? AND ?""", (d0, d1), one=True)

    mm = inv_stats(m0, m1)
    yy = inv_stats(f0, f1)
    items_m = q("SELECT COUNT(*) n FROM items WHERE date BETWEEN ? AND ?", (m0, m1), one=True)["n"]
    items_y = q("SELECT COUNT(*) n FROM items WHERE date BETWEEN ? AND ?", (f0, f1), one=True)["n"]
    recv = 0.0
    for a in q("SELECT id FROM accounts WHERE type IN ('customer','sarrafi') AND closed=0"):
        b = account_full_balance(a["id"])["afn"]
        if b > 0:
            recv += b
    phys_debt = yy["ph"] - q("SELECT COALESCE(SUM(qty_kg),0) k FROM oil_receipts WHERE date BETWEEN ? AND ?",
                             (f0, f1), one=True)["k"]

    kpis = [
        ("فاکتورهای این ماه (%s %d)" % (J.month_name(tm), ty), money(mm["n"])),
        ("وزن محصولی این ماه (کیلو)", money(mm["k"])),
        ("درآمد مشتری این ماه (افغانی)", money(mm["a"])),
        ("مفاد این ماه (افغانی)", money(mm["a"] - mm["c"])),
        ("فاکتورهای سال مالی %s" % fy, money(yy["n"])),
        ("تانکرهای سال مالی", money(items_y)),
        ("مفاد سال مالی (افغانی)", money(yy["a"] - yy["c"])),
        ("مجموع طلب از مشتریان و صرافی‌ها", money(recv)),
        ("بدهی جنسی سال مالی (کیلو)", money(phys_debt)),
    ]
    cards = "".join('<div class="kpi"><span class="mut">%s</span><b>%s</b></div>' % (esc(t), esc(v)) for t, v in kpis)

    # نمودار مفاد ماهانه سال مالی
    monthly = []
    for m in range(1, 13):
        d0 = "%04d/%02d/01" % (fy, m)
        d1 = "%04d/%02d/%02d" % (fy, m, J.month_len(fy, m))
        r = inv_stats(d0, d1)
        monthly.append((J.month_name(m), r["a"] - r["c"]))
    chart1 = svg_bars(monthly)

    # ۵ مشتری بزرگ
    top = q("""SELECT ct.party_account_id aid, COALESCE(SUM(i.total_afn_customer),0) a
               FROM invoices i JOIN contracts ct ON ct.id=i.contract_id
               WHERE i.date BETWEEN ? AND ?
               GROUP BY ct.party_account_id ORDER BY a DESC LIMIT 5""", (f0, f1))
    chart2 = svg_hbars([(acc_name(r["aid"]), r["a"]) for r in top])

    lock = get_lock_date()
    lock_html = ('<div class="ok">دوره مالی تا تاریخ %s قفل است — ثبت و تغییر سند در آن مجاز نیست.</div>'
                 % esc(lock)) if lock else ""

    quick = ('<div class="actions">'
             + ('<a class="btn" href="/invoices/new">فاکتور جدید</a>' if can(u, "invoice") else "")
             + ('<a class="btn" href="/items/new">ثبت تانکر</a>' if can(u, "item") else "")
             + ('<a class="btn" href="/journal/new">ثبت روزنامه</a>' if can(u, "journal") else "")
             + '<a class="btn gray" href="/reports">گزارش‌ها</a></div>')

    last = q("SELECT * FROM invoices ORDER BY id DESC LIMIT 8")
    rows = [dict(number=r["number"], date=r["date"],
                 cus=money(r["total_afn_customer"]), cus_usd=money(r["total_usd_customer"]),
                 kg=money(r["total_kg"]), link='<a href="/invoices/%d">%s</a>' % (r["id"], esc(r["number"])))
            for r in last]
    tbl = rows_to_table(rows, [("link", "شماره فاکتور", "", True), ("date", "تاریخ"),
                               ("kg", "وزن (کیلو)", "num"), ("cus", "هزینه مشتری افغانی", "num"),
                               ("cus_usd", "دالری", "num")])

    body = ('<h1>داشبورد مدیریتی</h1>' + lock_html
            + '<div class="grid">' + cards + '</div>'
            + '<div class="card" style="margin-top:16px">' + quick + '</div>'
            + '<div class="grid" style="grid-template-columns:1fr 1fr;margin-top:16px">'
              '<div class="card"><h2>مفاد ماهانه — سال مالی %d (افغانی)</h2>' % fy + chart1 + '</div>'
              '<div class="card"><h2>5 مشتری بزرگ — سال مالی %d</h2>' % fy + chart2 + '</div>'
            + '</div>'
            + '<h2>آخرین فاکتورها</h2>' + tbl)
    return ("html", layout(u, "داشبورد", body, "/", c.query.get("msg")))


# ---------------- حساب‌ها ----------------
def h_accounts(c):
    r = need(c.user, "masters") if c.user["role"] != "observer" else None
    if r:
        return r
    show_all = bool(c.query.get("all"))
    rows = []
    sel_closed = "" if show_all else " WHERE closed=0"
    for a in q("SELECT * FROM accounts" + sel_closed + " ORDER BY type,name"):
        bal = q("""SELECT COALESCE(SUM(CASE WHEN debit_account_id=? THEN amount_afn ELSE 0 END),0)
                   - COALESCE(SUM(CASE WHEN credit_account_id=? THEN amount_afn ELSE 0 END),0) b
                   FROM journal""", (a["id"], a["id"]), one=True)["b"]
        rows.append(dict(name=esc(a["name"]), type=ACC_TYPE.get(a["type"], a["type"]),
                         closed="<span class='pill r'>بسته</span>" if a["closed"] else "<span class='pill g'>باز</span>",
                         bal='<span class="num">%s</span>' % money(bal),
                         act=('<a class="btn sm gray" href="/accounts/edit/%d">ویرایش</a> ' % a["id"]
                              + ('<form method="post" action="/accounts/open" style="display:inline">'
                                 '<input type="hidden" name="id" value="%d">'
                                 '<button class="btn sm gray">بازکردن</button></form>' % a["id"]
                                 if a["closed"] else "")
                              + ('<form method="post" action="/accounts/delete" style="display:inline" '
                                 'onsubmit="return confirm(\'این حساب حذف شود؟ اگر جایی استفاده شده باشد، '
                                 'حذف انجام نمی‌شود.\')"><input type="hidden" name="id" value="%d">'
                                 '<button class="btn sm red">حذف</button></form>' % a["id"]))))
    body = ('<h1>حساب‌ها / طرف‌حساب‌ها</h1><div class="tabs"><a class="on" href="/accounts">حساب‌ها</a>'
            '<a href="/contracts">قراردادها</a><span class="tabsep"></span>'
            '<a class="flt %s" href="/accounts">فقط باز</a>'
            '<a class="flt %s" href="/accounts?all=1">همه (با بسته‌شده‌ها)</a></div>'
            % ("on" if not show_all else "", "on" if show_all else "")
            + rows_to_table(rows, [("name", "نام حساب"), ("type", "نوع"), ("bal", "مانده (افغانی)", "", True),
                                   ("closed", "وضعیت", "", True), ("act", "", "", True)],
                            empty="حسابی یافت نشد.")
            + ('<div class="actions"><a class="btn" href="/accounts/new">حساب جدید</a></div>'))
    return ("html", layout(c.user, "حساب‌ها", body, "/accounts", c.query.get("msg")))


def account_refs(aid):
    """جاهایی که به این حساب ارجاع داده‌اند (برای جلوگیری از حذف)."""
    checks = [
        ("سند روزنامه", "SELECT COUNT(*) c FROM journal WHERE debit_account_id=? OR credit_account_id=?", (aid, aid)),
        ("فاکتور (محصول‌کننده)", "SELECT COUNT(*) c FROM invoices WHERE producer_account_id=?", (aid,)),
        ("تانکر (محصول‌کننده/مالک بار)", "SELECT COUNT(*) c FROM items WHERE producer_account_id=? OR cargo_owner_id=?", (aid, aid)),
        ("قرارداد", "SELECT COUNT(*) c FROM contracts WHERE party_account_id=?", (aid,)),
        ("رسید تیل", "SELECT COUNT(*) c FROM oil_receipts WHERE debit_account_id=? OR credit_account_id=?", (aid, aid)),
        ("کاربر", "SELECT COUNT(*) c FROM users WHERE account_id=?", (aid,)),
    ]
    out = []
    for label, sql, args in checks:
        n = q(sql, args, one=True)["c"]
        if n:
            out.append((label, n))
    return out


def h_account_delete(c):
    r = need(c.user, "masters")
    if r:
        return r
    aid = c.gi("id")
    a = q("SELECT * FROM accounts WHERE id=?", (aid,), one=True)
    if not a:
        return msg_ok(c, "/accounts", "حساب پیدا نشد.")
    refs = account_refs(aid)
    if refs:
        txt = "، ".join("%s (%d)" % (lb, n) for lb, n in refs)
        return ("html", layout(c.user, "حذف امکان ندارد",
                               '<div class="err">این حساب در %s استفاده شده و حذف نمی‌شود؛ '
                               'به‌جای حذف، آن را «بسته» کنید تا در فهرست‌ها و منوها دیده نشود.</div>'
                               '<div class="actions"><a class="btn gray" href="/accounts">بازگشت به حساب‌ها</a>'
                               '<a class="btn" href="/accounts/edit/%d">بستن حساب</a></div>' % (esc(txt), aid)))
    ex("DELETE FROM accounts WHERE id=?", (aid,))
    return msg_ok(c, "/accounts", "حساب حذف شد.")


def h_account_open(c):
    r = need(c.user, "masters")
    if r:
        return r
    ex("UPDATE accounts SET closed=0 WHERE id=?", (c.gi("id"),))
    return msg_ok(c, "/accounts?all=1", "حساب باز شد.")


def account_form(a=None):
    a = a or {}
    return frm("/accounts/save", [
        txt("name", "نام حساب", a.get("name", ""), True),
        sel("type", "نوع حساب", [(k, v) for k, v in ACC_TYPE.items()], a.get("type", "customer"), True),
        chk("closed", "حساب بسته شود (در گزارش‌ها دیده نمی‌شود)", bool(a.get("closed"))),
        txt("note", "توضیحات", a.get("note", "")),
    ], hidden={"id": a.get("id", "")})


def h_account_new(c):
    r = need(c.user, "masters")
    return r or ("html", layout(c.user, "حساب جدید", '<h1>حساب جدید</h1><div class="card">%s</div>'
                                % account_form(), "/accounts"))


def h_account_edit(c, aid):
    r = need(c.user, "masters")
    if r:
        return r
    a = dict(q("SELECT * FROM accounts WHERE id=?", (int(aid),), one=True))
    return ("html", layout(c.user, "ویرایش حساب", '<h1>ویرایش حساب</h1><div class="card">%s</div>'
                           % account_form(a), "/accounts"))


def h_account_save(c):
    r = need(c.user, "masters")
    if r:
        return r
    name, typ = c.g("name").strip(), c.g("type")
    if not name:
        return ("html", layout(c.user, "خطا", '<div class="err">نام حساب الزامی است.</div>'))
    if c.gi("id"):
        if c.g("closed") and abs(account_balance(c.gi("id"))) > 0.5:
            return ("html", layout(c.user, "خطا", '<div class="err">مانده حساب صفر نیست؛ بستن مجاز نیست.</div>'))
        ex("UPDATE accounts SET name=?,type=?,closed=?,note=? WHERE id=?",
           (name, typ, 1 if c.g("closed") else 0, c.g("note"), c.gi("id")))
    else:
        ex("INSERT INTO accounts(name,type,closed,note) VALUES(?,?,?,?)",
           (name, typ, 1 if c.g("closed") else 0, c.g("note")))
    return msg_ok(c, "/accounts", "حساب ذخیره شد.")


def account_balance(aid):
    row = q("""SELECT COALESCE(SUM(CASE WHEN debit_account_id=? THEN amount_afn ELSE 0 END),0)
               - COALESCE(SUM(CASE WHEN credit_account_id=? THEN amount_afn ELSE 0 END),0) b
               FROM journal""", (aid, aid), one=True)
    return row["b"] if row else 0


# ---------------- کالاها ----------------
PROD_FIELDS = [("coef_product", "ضریب محصول (مبلغ هر تن — محصولی = تناژ × همین عدد)"),
               ("coef_60", "ضریب فیصدی 60 پول / جنسی"),
               ("coef_20", "ضریب فیصدی 20 پول"), ("coef_qc", "ضریب کنترل کیفیت"),
               ("coef_transport", "ضریب ترانسپورت"), ("customs_price", "قیمت بار در گمرک"),
               ("customs_rate", "نرخ ارز گمرک"), ("market_price", "قیمت بار در بازار")]


def h_products(c):
    r = need(c.user, "masters") if c.user["role"] != "observer" else None
    if r:
        return r
    rows = []
    for p in q("SELECT * FROM products ORDER BY name"):
        rows.append(dict(name=esc(p["name"]), cp=money(p["coef_product"]),
                         f60=p["coef_60"], f20=p["coef_20"], qc=p["coef_qc"],
                         tr=p["coef_transport"], mk=money(p["market_price"]),
                         act='<a class="btn sm gray" href="/products/edit/%d">ویرایش</a>' % p["id"]))
    body = ('<h1>کالاها و ضرایب تعرفه</h1>' + rows_to_table(
        rows, [("name", "کالا"), ("cp", "ضریب محصولی", "num"),
               ("f60", "ضریب 60 پول", "num"), ("f20", "ضریب 20 پول", "num"),
               ("qc", "ضریب کنترل کیفیت", "num"), ("tr", "ضریب ترانسپورت", "num"),
               ("mk", "قیمت بازار", "num"), ("act", "", "", True)])
        + '<div class="actions"><a class="btn" href="/products/new">کالای جدید</a></div>')
    return ("html", layout(c.user, "کالاها", body, "/products", c.query.get("msg")))


def product_form(p=None):
    p = p or {}
    return frm("/products/save", [txt("name", "نام کالا", p.get("name", ""), True)] +
               [num(k, lbl, p.get(k, 0), True) for k, lbl in PROD_FIELDS], hidden={"id": p.get("id", "")})


def h_product_new(c):
    r = need(c.user, "masters")
    return r or ("html", layout(c.user, "کالای جدید", '<h1>کالای جدید</h1><div class="card">%s</div>'
                                % product_form(), "/products"))


def h_product_edit(c, pid):
    r = need(c.user, "masters")
    if r:
        return r
    p = dict(q("SELECT * FROM products WHERE id=?", (int(pid),), one=True))
    return ("html", layout(c.user, "ویرایش کالا", '<h1>ویرایش کالا</h1><div class="card">%s</div>'
                           % product_form(p), "/products"))


def h_product_save(c):
    r = need(c.user, "masters")
    if r:
        return r
    vals = [c.gf(k) for k, _ in PROD_FIELDS]
    if c.gi("id"):
        ex("UPDATE products SET name=?," + ",".join("%s=?" % k for k, _ in PROD_FIELDS) + " WHERE id=?",
           tuple([c.g("name")] + vals + [c.gi("id")]))
    else:
        ex("INSERT INTO products(name," + ",".join(k for k, _ in PROD_FIELDS) + ") VALUES(" +
           ",".join("?" * (len(PROD_FIELDS) + 1)) + ")", tuple([c.g("name")] + vals))
    return msg_ok(c, "/products", "کالا ذخیره شد.")


# ---------------- بنادر / جوازها ----------------
def h_ports(c):
    r = need(c.user, "masters") if c.user["role"] != "observer" else None
    if r:
        return r
    rows = [dict(name=esc(p["name"]), dz=money(p["dozbolagh"]),
                 prod=esc(acc_name(p["producer_account_id"])),
                 act='<a class="btn sm gray" href="/ports/edit/%d">ویرایش</a>' % p["id"])
            for p in q("SELECT * FROM ports ORDER BY name")]
    lic = [dict(name=esc(l["name"]), act='<a class="btn sm gray" href="/licenses/edit/%d">ویرایش</a>' % l["id"])
           for l in q("SELECT * FROM licenses ORDER BY name")]
    body = ('<h1>بنادر و جوازهای محصولی</h1><div class="card"><h2>بنادر</h2>'
            + rows_to_table(rows, [("name", "بندر"), ("dz", "دوزبلاغ", "num"),
                                   ("prod", "محصول‌کننده پیش‌فرض"), ("act", "", "", True)])
            + '<div class="actions"><a class="btn sm" href="/ports/new">بندر جدید</a></div></div>'
            '<div class="card"><h2>جوازهای محصولی</h2>'
            + rows_to_table(lic, [("name", "نام جواز"), ("act", "", "", True)])
            + '<div class="actions"><a class="btn sm" href="/licenses/new">جواز جدید</a></div></div>')
    return ("html", layout(c.user, "بنادر", body, "/ports", c.query.get("msg")))


def acc_name(aid):
    if not aid:
        return ""
    a = q("SELECT name FROM accounts WHERE id=?", (aid,), one=True)
    return a["name"] if a else ""


def h_port_new(c):
    r = need(c.user, "masters")
    return r or ("html", layout(c.user, "بندر جدید", '<h1>بندر جدید</h1><div class="card">%s</div>'
                                % frm("/ports/save", [txt("name", "نام بندر", req=True),
                                                      num("dozbolagh", "دوزبلاغ"),
                                                      sel("producer_account_id", "محصول‌کننده پیش‌فرض",
                                                          [("", "—")] + account_options(["producer"]))]),
                                "/ports"))


def h_port_edit(c, pid):
    r = need(c.user, "masters")
    if r:
        return r
    p = dict(q("SELECT * FROM ports WHERE id=?", (int(pid),), one=True))
    return ("html", layout(c.user, "ویرایش بندر", '<h1>ویرایش بندر</h1><div class="card">%s</div>'
                           % frm("/ports/save", [txt("name", "نام بندر", p["name"], True),
                                                 num("dozbolagh", "دوزبلاغ", p["dozbolagh"]),
                                                 sel("producer_account_id", "محصول‌کننده پیش‌فرض",
                                                     [("", "—")] + account_options(["producer"]),
                                                     p["producer_account_id"])],
                                 hidden={"id": p["id"]}), "/ports"))


def h_port_save(c):
    r = need(c.user, "masters")
    if r:
        return r
    pa = c.gi("producer_account_id") or None
    if c.gi("id"):
        ex("UPDATE ports SET name=?,dozbolagh=?,producer_account_id=? WHERE id=?",
           (c.g("name"), c.gf("dozbolagh"), pa, c.gi("id")))
    else:
        ex("INSERT INTO ports(name,dozbolagh,producer_account_id) VALUES(?,?,?)",
           (c.g("name"), c.gf("dozbolagh"), pa))
    return msg_ok(c, "/ports", "بندر ذخیره شد.")


def h_license_new(c):
    r = need(c.user, "masters")
    return r or ("html", layout(c.user, "جواز جدید", '<h1>جواز جدید</h1><div class="card">%s</div>'
                                % frm("/licenses/save", [txt("name", "نام جواز", req=True)]), "/ports"))


def h_license_edit(c, lid):
    r = need(c.user, "masters")
    if r:
        return r
    l = q("SELECT * FROM licenses WHERE id=?", (int(lid),), one=True)
    return ("html", layout(c.user, "ویرایش جواز", '<h1>ویرایش جواز</h1><div class="card">%s</div>'
                           % frm("/licenses/save", [txt("name", "نام جواز", l["name"], True)],
                                 hidden={"id": l["id"]}), "/ports"))


def h_license_save(c):
    r = need(c.user, "masters")
    if r:
        return r
    if c.gi("id"):
        ex("UPDATE licenses SET name=? WHERE id=?", (c.g("name"), c.gi("id")))
    else:
        ex("INSERT INTO licenses(name) VALUES(?)", (c.g("name"),))
    return msg_ok(c, "/ports", "جواز ذخیره شد.")


# ---------------- کاتالوگ هزینه ----------------
RULES = {"manual": "دستی (کاربر ثبت می‌کند)", "product_coef": "وزن × ضریب محصول",
         "fawaed": "لیتراژ × 2 + 1250", "fnm60cash": "فیصدی 60 پول (نقدی)",
         "fnm20": "وزن × ضریب 20 پول", "physical": "فیصدی جنسی (کیلو)",
         "qc": "وزن × ضریب کنترل کیفیت × نرخ ارز", "dozbolagh": "دوزبلاغ بندر",
         "transport": "وزن × ضریب ترانسپورت", "freight_afn": "وزن × کرایه افغانی فی کیلو",
         "freight_usd": "وزن × کرایه دالری فی کیلو", "license_kg": "وزن × کمیسیون جواز فی کیلو",
         "contract_afn": "کمیسیون بارچالان (قرارداد)", "contract_afn_misc": "متفرقه افغانی قرارداد",
         "contract_usd": "متفرقه دالری قرارداد", "sarraf": "مجموع هزینه افغانی × ضریب صراف ÷ 100000",
         "per_ton_usd": "فی تن دالاری × (وزن÷1000)", "per_ton_afn": "فی تن افغانی × (وزن÷1000)",
         "formula": "فرمول دلخواه (خودم می‌نویسم)"}


def h_cost_types(c):
    r = need(c.user, "masters") if c.user["role"] != "observer" else None
    if r:
        return r
    def _rule_cell(t):
        if t["rule"] == "formula":
            f = (t["formula"] or "").strip() if "formula" in t.keys() else ""
            return ("<span class='pill'>فرمول دلخواه</span> "
                    "<code style='direction:ltr;display:inline-block'>%s</code>" % esc(f)) if f \
                else "<span class='pill r'>فرمول خالی</span>"
        return esc(RULES.get(t["rule"], t["rule"]))

    rows = [dict(name=esc(t["name"]), rule=_rule_cell(t),
                 cur=esc({"AFN": "افغانی", "USD": "دالری", "KG": "کیلو (جنسی)"}.get(t["currency"], t["currency"])),
                 side=esc({"customer": "مشتری", "producer": "محصول‌کننده", "both": "هر دو"}[t["side"]]),
                 sort=t["sort"],
                 st="<span class='pill g'>فعال</span>" if t["active"] else "<span class='pill r'>غیرفعال</span>",
                 act='<a class="btn sm gray" href="/cost-types/edit/%d">ویرایش</a>' % t["id"])
            for t in q("SELECT * FROM cost_types ORDER BY sort,id")]
    body = ('<h1>کاتالوگ هزینه‌ها</h1><p class="mut">هر نوع هزینه یک ردیف است؛ برای افزودن هزینه جدید فقط '
            'همین‌جا اضافه کنید — نیازی به تغییر ساختار نیست.</p>'
            + rows_to_table(rows, [("name", "نام هزینه"), ("rule", "قاعده محاسبه"), ("cur", "واحد"),
                                   ("side", "سمت پیش‌فرض"), ("sort", "ترتیب"), ("st", "وضعیت", "", True),
                                   ("act", "", "", True)])
            + ('<div class="actions"><a class="btn" href="/cost-types/new">هزینه جدید</a>'
               '<a class="btn gray" href="/cost-types/recalc" '
               'onclick="return confirm(\'قاعده‌های فعلی روی همه تانکرها اعمال شود؟ مقادیر دستی حفظ می‌شود.\')">'
               'اعمال روی همه تانکرها</a>'
               '<a class="btn gray" href="/cost-types/test">آزمایش فرمول</a>'
               '<a class="btn gray" href="/items/fields">کاتالوگ مشخصات تانکر</a></div>'))
    return ("html", layout(c.user, "کاتالوگ هزینه", body, "/cost-types", c.query.get("msg")))


def cost_type_form(t=None):
    t = t or {}
    return frm("/cost-types/save", [
        txt("name", "نام هزینه", t.get("name", ""), True),
        sel("rule", "قاعده محاسبه", list(RULES.items()), t.get("rule", "manual"),
            hint="«دستی» یعنی کاربر مبلغ را خودش وارد می‌کند؛ «فرمول دلخواه» را خودتان با + - * / می‌نویسید."),
        txt("formula", "فرمول دلخواه (اگر قاعده = فرمول دلخواه)",
            (t.get("formula") or "") if "formula" in (t.keys() if hasattr(t, "keys") else {}) else "",
            False, "text",
            "نمونه: وزن * 2 + 1250  یا  (وزن / 1000) * فی_تن_دالری — نام متغیرها از جدول راهنما پایین صفحه.",
            'style="direction:ltr;font-family:monospace" placeholder="وزن * 2 + 1250"'),
        sel("currency", "واحد", [("AFN", "افغانی"), ("USD", "دالری"), ("KG", "کیلو (جنسی)")],
            t.get("currency", "AFN")),
        sel("side", "سمت پیش‌فرض", [("customer", "مشتری"), ("producer", "محصول‌کننده"), ("both", "هر دو")],
            t.get("side", "customer")),
        num("sort", "ترتیب نمایش", t.get("sort", 100)),
        sel("active", "وضعیت", [("1", "فعال"), ("0", "غیرفعال")], t.get("active", 1)),
    ], hidden={"id": t.get("id", "")})


def formula_help_card():
    """کارت راهنما + آزمایش سریع فرمول (قاعده محاسبه دلخواه)."""
    rows = [dict(lbl=esc(a), nm=esc(b), desc=esc(cc)) for a, b, cc in formula.variables_rows()]
    return ('<div class="card"><h2>راهنمای فرمول دلخواه</h2>'
            '<p class="mut">فقط چهار عمل اصلی و پرانتز: <code>+</code> <code>-</code> <code>*</code> '
            '<code>/</code> و <code>( )</code>. عدد و نام متغیر از جدول زیر. تقسیم بر صفر و نام ناشناس '
            'رد می‌شود. اعداد فارسی هم قبول است.</p>'
            '<div class="actions" style="margin:8px 0">'
            '<span class="mut">نمونه‌ها: </span>'
            '<code>وزن * 2 + 1250</code> <code>(وزن / 1000) * فی_تن_دالری</code> '
            '<code>لیتراژ * 3 + دوزبلاغ</code> <code>جنسی * قیمت_بازار * نرخ_ارز / 1000</code></div>'
            + rows_to_table(rows, [("lbl", "نام متغیر"), ("nm", "می‌توانید این‌طور بنویسید"),
                                   ("desc", "یعنی چه")])
            + '<h2 style="margin-top:14px">آزمایش فرمول با یک تانکر نمونه</h2>'
            '<p class="mut">وزن نمونه ۲۵٬۰۰۰ کیلو، نرخ ارز ۶۵ و بقیه مقادیر پیش‌فرض است؛ بهتر است '
            'قبل از ذخیره، عدد را ببینید.</p>'
            '<form method="get" action="/cost-types/test" class="actions">'
            '<input type="text" name="formula" placeholder="وزن * 2 + 1250" required '
            'style="direction:ltr;font-family:monospace;max-width:280px">'
            '<input type="number" name="weight" value="25000" step="any" style="max-width:120px">'
            '<button class="btn gray">آزمایش</button></form></div>')


def h_cost_type_new(c):
    r = need(c.user, "masters")
    return r or ("html", layout(c.user, "هزینه جدید",
                                '<h1>هزینه جدید</h1><div class="card">%s</div>%s'
                                % (cost_type_form(), formula_help_card()), "/cost-types"))


def h_cost_type_edit(c, tid):
    r = need(c.user, "masters")
    if r:
        return r
    t = dict(q("SELECT * FROM cost_types WHERE id=?", (int(tid),), one=True))
    return ("html", layout(c.user, "ویرایش هزینه",
                           '<h1>ویرایش هزینه</h1><div class="card">%s</div>%s'
                           % (cost_type_form(t), formula_help_card()), "/cost-types"))


def h_cost_type_test(c):
    """آزمایش فرمول با مقادیر نمونه — نتیجه پیش از ذخیره معلوم می‌شود."""
    r = need(c.user, "masters")
    if r:
        return r
    text = c.g("formula")
    vals = dict(formula.SAMPLE)
    try:
        w = float(str(c.g("weight") or "25000").replace(",", ""))
        if w:
            vals["weight"] = w
            vals["waybill_weight"] = w
            vals["product_weight"] = w
            vals["ton"] = w / 1000.0
            vals["liters"] = w
    except ValueError:
        pass
    ok, res = formula.check(text)
    if ok:
        try:
            res = formula.evaluate(text, vals)
        except formula.FormulaError as e:
            ok, res = False, str(e)
    if ok:
        body = ('<div class="card"><h2>نتیجه آزمایش</h2>'
                '<p>فرمول <code style="direction:ltr">%s</code> با وزن %s کیلو = '
                '<b style="font-size:20px">%s</b></p>'
                '<p class="mut">این عدد در واحد خودِ هزینه (افغانی/دالری/کیلو) روی هر تانکر ثبت می‌شود.</p>'
                '<div class="actions"><a class="btn" href="/cost-types">بازگشت به کاتالوگ</a>'
                '<a class="btn gray" href="javascript:history.back()">اصلاح فرمول</a></div></div>'
                % (esc(text), esc("{:,.0f}".format(vals["weight"])), esc("{:,.2f}".format(res))))
    else:
        body = ('<div class="card"><h2>فرمول نادرست است</h2>'
                '<div class="err">%s</div>'
                '<div class="actions"><a class="btn gray" href="javascript:history.back()">اصلاح فرمول</a>'
                '<a class="btn gray" href="/cost-types">کاتالوگ هزینه‌ها</a></div></div>' % esc(res))
    return ("html", layout(c.user, "آزمایش فرمول", body, "/cost-types"))


def h_cost_type_save(c):
    r = need(c.user, "masters")
    if r:
        return r
    rule = c.g("rule") or "manual"
    ftext = (c.g("formula") or "").strip()
    if rule == "formula":
        ok, res = formula.check(ftext)
        if not ok:
            # ذخیره نمی‌شود؛ همان فرم با پیام خطا برمی‌گردد تا کاربر درستش کند
            t = dict(name=c.g("name"), rule=rule, formula=ftext,
                     currency=c.g("currency") or "AFN", side=c.g("side") or "customer",
                     sort=c.gi("sort", 100), active=c.gi("active", 1), id=c.gi("id"))
            return ("html", layout(
                c.user, "ویرایش هزینه",
                '<h1>ویرایش هزینه</h1><div class="card"><div class="err">فرمول ذخیره نشد: %s</div>%s</div>%s'
                % (esc(res), cost_type_form(t), formula_help_card()), "/cost-types", err=str(res)))
    args = (c.g("name"), rule, c.g("currency"), c.g("side"), c.gi("sort", 100), c.gi("active", 1), ftext)
    if c.gi("id"):
        ex("UPDATE cost_types SET name=?,rule=?,currency=?,side=?,sort=?,active=?,formula=? WHERE id=?",
           args + (c.gi("id"),))
    else:
        ex("INSERT INTO cost_types(name,rule,currency,side,sort,active,formula,is_auto) "
           "VALUES(?,?,?,?,?,?,?,0)", args)
    note = "ذخیره شد."
    if rule == "formula":
        ok, res = formula.check(ftext)
        if ok:
            note += (" آزمایش با وزن ۲۵٬۰۰۰ کیلو: %s — برای اعمال روی تانکرهای موجود، "
                     "«اعمال روی همه تانکرها» را در کاتالوگ بزنید." % "{:,.2f}".format(res))
    return msg_ok(c, "/cost-types", note)


def h_cost_types_recalc(c):
    """قاعده‌های تازه را روی همه تانکرهای موجود اعمال می‌کند (مقادیر دستی حفظ می‌شوند)."""
    r = need(c.user, "masters")
    if r:
        return r
    ids = [r_["id"] for r_ in q("SELECT id FROM items WHERE COALESCE(deleted_at,'')='' ORDER BY id")]
    calc.FORMULA_ERRORS[:] = []
    for iid in ids:
        calc.apply_costs(iid)
    bad = list(calc.FORMULA_ERRORS)
    text = "%d تانکر با قاعده‌های فعلی از نو محاسبه شد (مقادیر دستی دست‌نخورده ماند)." % len(ids)
    if bad:
        seen = []
        for nm, er in bad:
            one = "%s: %s" % (nm, er)
            if one not in seen:
                seen.append(one)
        text += " فرمول نادرست: " + "؛ ".join(seen[:3])
    return msg_ok(c, "/cost-types", text)


# ---------------- کاربران ----------------
# ---------------- عکس کاربر / پروفایل / آنلاین‌ها ----------------
def save_avatar(uid, raw):
    """عکس کاربر را ذخیره می‌کند؛ (ok, پیام)."""
    if not raw:
        return True, ""
    if len(raw) > 700_000:
        return False, "عکس بزرگ است (بیشتر از 700 کیلوبایت)؛ کوچک‌تر کنید."
    head = raw[:16]
    if head[:2] == b"\xff\xd8":
        mime = "image/jpeg"
    elif head[:8] == b"\x89PNG\r\n\x1a\n":
        mime = "image/png"
    elif head[:3] == b"GIF":
        mime = "image/gif"
    elif head[:4] == b"RIFF" and raw[8:12] == b"WEBP":
        mime = "image/webp"
    elif b"<svg" in raw[:400].lower():
        mime = "image/svg+xml"
    else:
        return False, "فایل عکس شناسایی نشد؛ PNG، JPG، WEBP یا SVG بفرستید."
    ex("""INSERT INTO user_avatars(user_id,mime,data,updated_at) VALUES(?,?,?,datetime('now'))
          ON CONFLICT(user_id) DO UPDATE SET mime=excluded.mime, data=excluded.data,
          updated_at=excluded.updated_at""", (uid, mime, raw))
    return True, ""


TINY_PNG = (b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01"
            b"\x08\x06\x00\x00\x00\x1f\x15\xc4\x89\x00\x00\x00\nIDATx\x9cc\x00\x01\x00\x00\x05"
            b"\x00\x01\r\n-\xb4\x00\x00\x00\x00IEND\xaeB`\x82")


def h_avatar(c, uid):
    """سرو کردن عکس کاربر (اگر نبود، یک پیکسل شفاف)."""
    row = q("SELECT mime, data FROM user_avatars WHERE user_id=?", (int(uid),), one=True)
    if not row:
        return ("raw", ("image/png", TINY_PNG, None))
    return ("raw", (row["mime"], bytes(row["data"]), None))


def h_api_online(c):
    """فهرست زنده کاربران آنلاین (برای نوار بالا)."""
    if not c.user:
        return ("json", {"count": 0, "users": []})
    data = []
    for u in online_users():
        data.append({"name": u["full_name"] or u["username"],
                     "page": page_label(u["last_page"]), "ago": ago_text(u["secs"]),
                     "me": u["id"] == c.user["id"]})
    return ("json", {"count": len(data), "users": data})


def h_online(c):
    u = c.user
    if not u:
        return ("redirect", "/login")
    now_list = online_users()
    rows_now = [dict(name='<b>%s</b>' % esc(x["full_name"] or x["username"]),
                     user=esc(x["username"]), role=esc(ROLE_LABEL.get(x["role"], x["role"])),
                     page=esc(page_label(x["last_page"])), ago=esc(ago_text(x["secs"])))
                for x in now_list]
    recent = []
    for x in q("""SELECT u.*, CAST(strftime('%s','now') - strftime('%s', u.last_seen) AS INTEGER) secs
                  FROM users u WHERE COALESCE(u.last_seen,'')<>'' ORDER BY u.last_seen DESC LIMIT 30"""):
        on = (x["secs"] is not None) and (x["secs"] <= ONLINE_WINDOW_MIN * 60)
        recent.append(dict(name=esc(x["full_name"] or x["username"]), user=esc(x["username"]),
                           role=esc(ROLE_LABEL.get(x["role"], x["role"])),
                           page=esc(page_label(x["last_page"])), ago=esc(ago_text(x["secs"])),
                           status=('<span style="color:#0f9d76">● آنلاین</span>' if on
                                   else '<span class="mut">آفلاین</span>')))
    body = ('<h1>کاربران آنلاین</h1>'
            '<p class="mut">«آنلاین» یعنی در %d دقیقه اخیر روی سیستم کار کرده باشد. این صفحه هر ۲۰ ثانیه '
            'خودکار به‌روز می‌شود.</p>' % ONLINE_WINDOW_MIN
            + rows_to_table(rows_now, [("name", "کاربر", "", True), ("user", "نام کاربری"),
                                       ("role", "نقش"), ("page", "آخرین صفحه"), ("ago", "آخرین فعالیت")],
                            empty="همین حالا کسی آنلاین نیست.")
            + '<h2 style="margin-top:20px">آخرین فعالیت‌ها</h2>'
            + rows_to_table(recent, [("name", "کاربر"), ("user", "نام کاربری"), ("role", "نقش"),
                                     ("status", "وضعیت", "", True), ("page", "آخرین صفحه"),
                                     ("ago", "آخرین فعالیت")],
                            empty="هنوز فعالیتی ثبت نشده است."))
    return ("html", layout(u, "کاربران آنلاین", body, "/online"))


def h_profile(c):
    u = c.user
    if not u:
        return ("redirect", "/login")
    row = q("SELECT * FROM users WHERE id=?", (u["id"],), one=True)
    av = avatar_url(u["id"])
    if av:
        photo = ('<img src="' + esc(av) + '" alt="عکس من" style="width:96px;height:96px;'
                 'border-radius:50%;object-fit:cover;border:1px solid #cbd5e1">')
    else:
        photo = ('<p class="mut">عکسی برای شما ثبت نشده است؛ تا وقتی عکس نگذارید، در نوار بالا '
                 'هیچ دایره‌ای نشان داده نمی‌شود.</p>')
    body = ('<h1>پروفایل من</h1>'
            '<div class="card"><h2>عکس کاربر</h2>' + photo +
            '<form method="post" action="/profile/avatar" enctype="multipart/form-data">'
            '<div class="f"><label>انتخاب عکس (PNG، JPG، WEBP — کمتر از ۷۰۰ کیلوبایت)</label>'
            '<input type="file" name="avatar" accept="image/png,image/jpeg,image/webp,image/gif" '
            'style="width:auto"></div>'
            + ('<label class="mut" style="display:block;margin:6px 0"><input type="checkbox" '
               'name="remove_avatar" value="1" style="width:auto"> عکس فعلی حذف شود</label>' if av else '')
            + '<div class="actions"><button class="btn">ذخیره عکس</button></div></form></div>'
            '<div class="card"><h2>تغییر رمز عبور</h2>'
            '<form method="post" action="/profile/password">'
            '<div class="form-grid">'
            '<div class="f"><label>رمز فعلی</label><input type="password" name="old_password" autocomplete="current-password"></div>'
            '<div class="f"><label>رمز جدید</label><input type="password" name="new_password" autocomplete="new-password"></div>'
            '<div class="f"><label>تکرار رمز جدید</label><input type="password" name="new_password2" autocomplete="new-password"></div>'
            '</div><div class="actions"><button class="btn">تغییر رمز</button></div></form></div>'
            '<div class="card"><h2>مشخصات</h2><p class="mut">نام کاربری: <b>' + esc(row["username"]) +
            '</b> | نام: <b>' + esc(row["full_name"]) + '</b> | نقش: <b>' +
            esc(ROLE_LABEL.get(row["role"], row["role"])) +
            '</b><br>برای تغییر نام و نقش با مدیر سیستم تماس بگیرید.</p></div>')
    return ("html", layout(u, "پروفایل", body, "/profile", c.query.get("msg")))


def h_profile_avatar(c):
    u = c.user
    if not u:
        return ("redirect", "/login")
    if c.g("remove_avatar"):
        ex("DELETE FROM user_avatars WHERE user_id=?", (u["id"],))
        return msg_ok(c, "/profile", "عکس شما حذف شد.")
    raw = c.form.get("__avatar") or b""
    if not raw:
        return msg_ok(c, "/profile", "عکسی انتخاب نشده بود.")
    ok, msg = save_avatar(u["id"], raw)
    if not ok:
        return msg_ok(c, "/profile", msg)
    return msg_ok(c, "/profile", "عکس شما ذخیره شد.")


def h_profile_password(c):
    u = c.user
    if not u:
        return ("redirect", "/login")
    row = q("SELECT * FROM users WHERE id=?", (u["id"],), one=True)
    if not check_pw(c.g("old_password"), row["password"]):
        return msg_ok(c, "/profile", "رمز فعلی درست نیست؛ رمز تغییر نکرد.")
    n1, n2 = c.g("new_password"), c.g("new_password2")
    if len(n1) < 5:
        return msg_ok(c, "/profile", "رمز جدید باید حداقل ۵ حرف باشد.")
    if n1 != n2:
        return msg_ok(c, "/profile", "رمز جدید و تکرار آن یکی نیست.")
    from db import hash_pw
    ex("UPDATE users SET password=? WHERE id=?", (hash_pw(n1), u["id"]))
    return msg_ok(c, "/profile", "رمز عبور تغییر کرد.")


def h_users(c):
    r = need(c.user, "user")
    if r:
        return r
    rows = [dict(username=esc(u["username"]), name=esc(u["full_name"]),
                 role=esc(ROLE_LABEL.get(u["role"], u["role"])),
                 st="<span class='pill g'>فعال</span>" if u["active"] else "<span class='pill r'>غیرفعال</span>",
                 act='<a class="btn sm gray" href="/users/edit/%d">ویرایش</a>' % u["id"])
            for u in q("SELECT * FROM users ORDER BY id")]
    return ("html", layout(c.user, "کاربران", '<h1>کاربران</h1>'
                           + rows_to_table(rows, [("username", "نام کاربری"), ("name", "نام"),
                                                  ("role", "نقش"), ("st", "وضعیت", "", True),
                                                  ("act", "", "", True)])
                           + '<div class="actions"><a class="btn" href="/users/new">کاربر جدید</a></div>',
                           "/users", c.query.get("msg")))


def user_form(u=None):
    u = u or {}
    return frm("/users/save", [
        txt("username", "نام کاربری", u.get("username", ""), True),
        txt("full_name", "نام کامل", u.get("full_name", ""), True),
        sel("role", "نقش", [(k, v) for k, v in ROLE_LABEL.items()], u.get("role", "observer"), True),
        txt("password", "رمز عبور", "", type="password", hint="برای ویرایش، خالی بگذارید تا تغییر نکند." if u else ""),
        sel("active", "وضعیت", [("1", "فعال"), ("0", "غیرفعال")], u.get("active", 1)),
    ], hidden={"id": u.get("id", "")})


def h_user_new(c):
    r = need(c.user, "user")
    return r or ("html", layout(c.user, "کاربر جدید", '<h1>کاربر جدید</h1><div class="card">%s</div>'
                                % user_form(), "/users"))


def h_user_edit(c, uid):
    r = need(c.user, "user")
    if r:
        return r
    u = dict(q("SELECT * FROM users WHERE id=?", (int(uid),), one=True))
    return ("html", layout(c.user, "ویرایش کاربر", '<h1>ویرایش کاربر</h1><div class="card">%s</div>'
                           % user_form(u), "/users"))


def h_user_save(c):
    r = need(c.user, "user")
    if r:
        return r
    from db import hash_pw
    if c.gi("id"):
        ex("UPDATE users SET username=?,full_name=?,role=?,active=? WHERE id=?",
           (c.g("username"), c.g("full_name"), c.g("role"), c.gi("active", 1), c.gi("id")))
        if c.g("password"):
            ex("UPDATE users SET password=? WHERE id=?", (hash_pw(c.g("password")), c.gi("id")))
    else:
        ex("INSERT INTO users(username,password,full_name,role,active) VALUES(?,?,?,?,?)",
           (c.g("username"), hash_pw(c.g("password") or "123456"), c.g("full_name"),
            c.g("role"), c.gi("active", 1)))
    return msg_ok(c, "/users", "کاربر ذخیره شد.")


# ---------------- فاکتورها ----------------
def invoice_contract_opts():
    return [("", "— بدون قرارداد —")] + [(r["id"], "«%s» — %s" % (r["name"], acc_name(r["party_account_id"])))
                                        for r in q("SELECT * FROM contracts WHERE closed=0 ORDER BY name")]


def calc_mode_note(con):
    """توضیح خوانا برای مشتری: نوع محاسبه این قرارداد."""
    if not con:
        return ""
    ct = con["calc_type"]
    if ct == "per_ton":
        if float(con["cost_per_ton_usd"] or 0) > 0:
            return "نوع محاسبه: فی تن — %s دالر برای هر تن" % money(con["cost_per_ton_usd"])
        if float(con["cost_per_ton_afn"] or 0) > 0:
            return "نوع محاسبه: فی تن — %s افغانی برای هر تن" % money(con["cost_per_ton_afn"])
        return "نوع محاسبه: فی تن — نرخ فی تن در قرارداد تعیین نشده است"
    if ct == "convert_usd":
        return "نوع محاسبه: همه هزینه‌ها به دالر به نرخ ارز روز تبدیل شده است"
    return "نوع محاسبه: به اساس هزینه (هر قلم جدا)"


def h_invoices(c):
    u = c.user
    if not u:
        return ("redirect", "/login")
    g = guard_read(u, "invoice", "فهرست فاکتورها")
    if g:
        return g
    if u["role"] == "producer":
        return ("html", layout(u, "دسترسی", '<div class="err">نقش محصول‌کننده به فهرست فاکتورها دسترسی ندارد؛ '
                               'از بخش تانکرها و گزارش حساب خود استفاده کنید.</div>'))
    show_all = bool(c.query.get("all"))
    show_closed = bool(c.query.get("closed"))
    cond = "" if show_all else (" WHERE closed=1" if show_closed else " WHERE closed=0")
    rows = []
    for r in q("SELECT * FROM invoices" + cond + " ORDER BY date DESC, id DESC"):
        n_items = q("SELECT COUNT(*) c FROM items WHERE invoice_id=? AND COALESCE(deleted_at,'')=''",
                    (r["id"],), one=True)["c"]
        rows.append(dict(num='<a href="/invoices/%d">%s</a>' % (r["id"], esc(r["number"])),
                         date=r["date"], con=esc(contract_name(r["contract_id"])),
                         prod=esc(acc_name(r["producer_account_id"])),
                         n=money(n_items),
                         kg=money(r["total_kg"]), afn=money(r["total_afn_customer"]),
                         usd=money(r["total_usd_customer"]), phys=money(r["total_phys_kg"]),
                         tr=("<span class='pill y'>ترانشیپ</span>" if r["tranship"] else "")
                            + (" <span class='pill r'>بسته</span>" if r["closed"] else ""),
                         act=((('<form method="post" action="/invoices/%s" style="display:inline">'
                                '<input type="hidden" name="id" value="%d">'
                                '<button class="btn sm gray">%s</button></form>'
                                % ("open" if r["closed"] else "close", r["id"],
                                   "بازکردن" if r["closed"] else "بستن"))
                               if can(u, "invoice") else "")
                              + ("" if r["closed"] or not can(u, "delete") else
                                 ('<form method="post" action="/invoices/delete" style="display:inline" '
                                  'onsubmit="return confirm(\'فاکتور %s حذف شود؟ اگر زیرمجموعه داشته باشد '
                                  'همراه آن حذف می‌شود (تانکرها به سطل بازیافت می‌روند).\')">'
                                  '<input type="hidden" name="id" value="%d">'
                                  '<input type="hidden" name="cascade" value="1">'
                                  '<button class="btn sm red">حذف</button></form>'
                                  % (esc(r["number"]).replace("'", "\\'"), r["id"]))))))
    tabs = ('<div class="tabs"><a class="%s" href="/invoices">باز</a>'
            '<a class="%s" href="/invoices?closed=1">بسته</a>'
            '<a class="%s" href="/invoices?all=1">همه</a></div>'
            % ("on" if not show_all and not show_closed else "",
               "on" if show_closed else "", "on" if show_all else ""))
    body = ('<h1>فاکتورها</h1>' + tabs + rows_to_table(
        rows, [("num", "شماره", "", True), ("date", "تاریخ"), ("con", "قرارداد"), ("prod", "محصول‌کننده"),
               ("n", "تعداد تانکر", "num"), ("kg", "وزن (کیلو)", "num"),
               ("afn", "هزینه مشتری افغانی", "num"),
               ("usd", "دالری", "num"), ("phys", "جنسی (کیلو)", "num"), ("tr", "", "", True),
               ("act", "", "", True)])
        + ('<div class="actions"><a class="btn" href="/invoices/new">فاکتور جدید</a>'
           
           '<a class="btn gray" href="/invoices/template.xlsx">قالب اکسل فاکتورها</a>'
           '<a class="btn gray" href="/invoices/recalc-all" '
           'onclick="return confirm(\'جمع همه فاکتورها از روی تانکرها و مصارف از نو ساخته می‌شود. ادامه؟\')">'
           'بازمحاسبه جمع همه فاکتورها</a></div>'
           if can(u, "invoice") else ""))
    return ("html", layout(u, "فاکتورها", body, "/invoices", c.query.get("msg")))


# ---------------- ورود/خروجی اکسل داخل فاکتور ----------------
def invoice_xlsx(iid):
    """اکسل این فاکتور: تانکرها و هزینه‌های هر تانکر (شیت اول) + خلاصه + مصارف متفرقه."""
    inv = q("SELECT * FROM invoices WHERE id=?", (int(iid),), one=True)
    if not inv:
        return None
    ids = [r["id"] for r in q("SELECT id FROM items WHERE invoice_id=? AND COALESCE(deleted_at,'')='' "
                              "ORDER BY date, id", (inv["id"],))]
    cols, rows = items_table_data(ids)
    wb = Workbook()
    # شیت اول = تانکرها و هزینه‌های هر تانکر (تا با باز کردن فایل، همین دیده شود)
    ws_items = wb.active
    ws_items.title = "تانکرها و هزینه‌ها"
    if ids:
        write_sheet(ws_items, cols, rows)
    else:
        ws_items.sheet_view.rightToLeft = True
        ws_items.append(["این فاکتور تانکر ندارد."])
    ws = wb.create_sheet("خلاصه")
    ws.sheet_view.rightToLeft = True
    con = q("SELECT * FROM contracts WHERE id=?", (inv["contract_id"],), one=True) if inv["contract_id"] else None
    info = [("شماره فاکتور", inv["number"]), ("تاریخ", inv["date"]),
            ("قرارداد", con["name"] if con else "—"),
            ("مشتری (طرف قرارداد)", acc_name(con["party_account_id"]) if con else "—"),
            ("محصول‌کننده", acc_name(inv["producer_account_id"]) or "—"),
            ("تعداد تانکر", len(ids)), ("وزن محصولی (کیلو)", float(inv["total_kg"] or 0)),
            ("هزینه مشتری افغانی", float(inv["total_afn_customer"] or 0)),
            ("هزینه مشتری دالری", float(inv["total_usd_customer"] or 0)),
            ("هزینه محصول‌کننده افغانی", float(inv["total_afn_producer"] or 0)),
            ("هزینه محصول‌کننده دالری", float(inv["total_usd_producer"] or 0)),
            ("بدهی جنسی (کیلو)", float(inv["total_phys_kg"] or 0)),
            ("وضعیت", "بسته" if inv["closed"] else "باز"), ("شرح", inv["note"] or "")]
    ws.append(["عنوان", "مقدار"])
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="0D6B7A")
    for k, v in info:
        ws.append([k, v])
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 42
    exp = q("SELECT ie.*, ct.name FROM invoice_expenses ie LEFT JOIN cost_types ct ON ct.id=ie.cost_type_id "
            "WHERE ie.invoice_id=? ORDER BY ie.id", (inv["id"],))
    if exp:
        ws2 = wb.create_sheet("مصارف متفرقه")
        ws2.sheet_view.rightToLeft = True
        ws2.append(["تاریخ", "نوع", "سمت", "مبلغ افغانی", "مبلغ دالری", "توضیح"])
        for cell in ws2[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="0D6B7A")
        for r in exp:
            ws2.append([r["date"], r["name"] or "متفرقه",
                        "مشتری" if r["side"] == "customer" else "محصول‌کننده",
                        float(r["amount_afn"] or 0), float(r["amount_usd"] or 0), r["note"] or ""])
        for i, w_ in enumerate([12, 22, 14, 16, 14, 26], start=1):
            ws2.column_dimensions[get_column_letter(i)].width = w_
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def h_invoice_xlsx(c, iid):
    u = c.user
    if not u:
        return ("redirect", "/login")
    inv = q("SELECT * FROM invoices WHERE id=?", (int(iid),), one=True)
    if not inv:
        return ("html404", layout(u, "یافت نشد", '<div class="err">فاکتور وجود ندارد.</div>'))
    data = invoice_xlsx(inv["id"])
    name = ("invoice-%s.xlsx" % inv["number"]).replace("/", "-")
    return ("raw", (XLSX_CT, data, "attachment; filename=%s" % name))


def h_invoice_import_page(c, iid):
    """صفحه ورود گروهی از اکسل داخل یک فاکتور."""
    u = c.user
    inv = q("SELECT * FROM invoices WHERE id=?", (int(iid),), one=True)
    if not inv:
        return ("html404", layout(u, "یافت نشد", '<div class="err">فاکتور وجود ندارد.</div>'))
    con = q("SELECT * FROM contracts WHERE id=?", (inv["contract_id"],), one=True) if inv["contract_id"] else None
    body = ('<h1>ورود گروهی تانکرها از اکسل — فاکتور %s</h1><div class="card">'
            '<p class="mut">هر سطر این فایل یک تانکر است و <b>مستقیم در همین فاکتور</b> ثبت می‌شود '
            '(قرارداد: %s — مشتری: %s — محصول‌کننده: %s). لازم نیست بعد از ورود، هر تانکر را جداگانه '
            'ادیت کنید؛ مشخصات و هزینه‌ها یک‌جا وارد می‌شوند.</p>'
            '<p class="mut">ستون‌ها با نامشان شناخته می‌شوند، پس ترتیب مهم نیست: تاریخ، شماره_بارنامه، راننده، '
            'شماره_تماس، ترانزیت، نوع_بار، وزن_بارنامه، وزن_محصولی، بندر، <b>مالک_بار</b>، مبدا و بعد '
            'همه ستون‌های هزینه (ستونی که آخرش «(محصول‌کننده)» دارد به سمت محصول‌کننده ثبت می‌شود، '
            'مثل «ف.م.ن 60 پول (محصول‌کننده)»).</p>'
            '<p class="mut">قاعده: خانه‌ای که در فایل خالی باشد <b>صفر</b> ثبت می‌شود (نه محاسبه خودکار)؛ '
            'در صفحه پیش‌نمایش می‌توانید «ستون‌های خالی خودکار محاسبه شوند» را تیک بزنید.</p>'
            '<div class="actions"><a class="btn" href="/invoices/%d/import/sample.xlsx">دانلود فایل نمونه (با داده)</a>'
            '<a class="btn gray" href="/invoices/%d/import/template.xlsx">قالب خالی</a>'
            '<a class="btn gray" href="/invoices/%d">بازگشت به فاکتور</a></div>'
            '<form method="post" action="/invoices/%d/import" enctype="multipart/form-data">'
            '<div class="f"><label>فایل اکسل (xlsx) یا CSV</label>'
            '<input type="file" name="file" accept=".xlsx,.xlsm,.csv,.txt" style="width:auto"></div>'
            '<div class="actions"><button class="btn">بارگذاری و پیش‌نمایش</button></div></form>'
            '<p class="mut" style="margin-top:10px">یا محتوای CSV را اینجا بچسبانید:</p>'
            '<form method="post" action="/invoices/%d/import"><div class="f">'
            '<textarea name="csv" rows="6" placeholder="تاریخ,شماره_بارنامه,ترانزیت,راننده,وزن_بارنامه,وزن_محصولی,مالک_بار,نوع_بار,فواید عامه,هزینه فی تن (دالری)"></textarea>'
            '</div><div class="actions"><button class="btn">پردازش متن</button></div></form></div>'
            % (esc(inv["number"]), esc(con["name"] if con else "—"),
               esc(acc_name(con["party_account_id"]) if con else "—"),
               esc(acc_name(inv["producer_account_id"]) or "—"),
               inv["id"], inv["id"], inv["id"], inv["id"], inv["id"]))
    return ("html", layout(u, "ورود گروهی به فاکتور", body, "/invoices",
                           crumbs=[("فاکتورها", "/invoices"), (inv["number"], "/invoices/%d" % inv["id"]),
                                   ("ورود گروهی", None)]))


def h_invoice_import_post(c, iid):
    """بارگذاری فایل داخل فاکتور → همان مرحله پیش‌نمایش ورود گروهی."""
    u = c.user
    if not u:
        return ("redirect", "/login")
    r = need(u, "item")
    if r:
        return r
    inv = q("SELECT * FROM invoices WHERE id=?", (int(iid),), one=True)
    if not inv:
        return ("html404", layout(u, "یافت نشد", '<div class="err">فاکتور وجود ندارد.</div>'))
    if inv["closed"]:
        return msg_ok(c, "/invoices/%d" % inv["id"],
                      "فاکتور %s بسته است؛ اول آن را باز کنید تا بتوان تانکر وارد کرد." % inv["number"])
    c.form = dict(c.form)
    c.form["pin_invoice"] = str(inv["id"])
    return h_items_import_post(c)


def h_invoice_import_sample_file(c, iid):
    u = c.user
    if not u:
        return ("redirect", "/login")
    data = invoice_import_sample(int(iid), with_data=True)
    return ("raw", (XLSX_CT, data, "attachment; filename=invoice-import-sample.xlsx"))


def h_invoice_import_template_file(c, iid):
    u = c.user
    if not u:
        return ("redirect", "/login")
    data = invoice_import_sample(int(iid), with_data=False)
    return ("raw", (XLSX_CT, data, "attachment; filename=invoice-import-template.xlsx"))


def h_items_import_sample(c):
    """فایل نمونه ورود گروهی تانکرها (با چند سطر داده)."""
    u = c.user
    if not u:
        return ("redirect", "/login")
    data = invoice_import_sample(None, with_data=True)
    return ("raw", (XLSX_CT, data, "attachment; filename=items-import-sample.xlsx"))


def invoice_import_sample(iid, with_data=True):
    """فایل نمونه ورود گروهی (برای فاکتور یا کلی)."""
    inv = q("SELECT * FROM invoices WHERE id=?", (int(iid),), one=True) if iid else None
    cols = list(CSV_COLS) + [d["name"] for d in item_field_defs()] + \
           [name for name, _c, _sd in cost_columns()]
    if inv:
        cols = [c for c in cols if c not in ("فاکتور",)]
    base = ["1405/03/11", "10225", "علی رضا", "0799252525", "42AB253", "گاز مایع",
            "25000", "25050", "تورغندی", "شرکت محمدی", "", "کابل"]
    if inv is None:
        base[10] = ""          # ستون فاکتور خالی
    n_cost = len(cost_columns())
    row1 = list(base) + ["" for _ in item_field_defs()] + ["" for _ in range(n_cost)]
    rows = [row1]
    if with_data:
        for k in range(1, 3):
            r2 = list(base)
            r2[1] = str(10225 + k)
            r2[4] = "4%sAB25%s" % (k, k)
            r2[6] = str(25000 + k * 500)
            r2[7] = str(25050 + k * 500)
            r2[2] = "راننده نمونه %d" % (k + 1)
            rows.append(r2 + ["" for _ in item_field_defs()] + ["" for _ in range(n_cost)])
    widths = [13, 14, 16, 14, 13, 14, 13, 13, 14, 18, 16, 14]
    return xlsx_rows(cols, rows, widths=widths, title="نمونه ورود گروهی")


def contract_name(cid):
    if not cid:
        return "—"
    r = q("SELECT name FROM contracts WHERE id=?", (cid,), one=True)
    return r["name"] if r else "—"


def invoice_form(inv=None):
    inv = inv or {}
    return frm("/invoices/save", [
        datef("date", "تاریخ فاکتور", inv.get("date") and J.parse(inv["date"])),
        txt("number", "شماره فاکتور", inv.get("number", ""), hint="خالی بگذارید تا سیستم شماره بدهد."),
        sel("contract_id", "قرارداد", invoice_contract_opts(), inv.get("contract_id"), True),
        sel("producer_account_id", "محصول‌کننده", [("", "—")] + account_options(["producer"]),
            inv.get("producer_account_id"), True, "یک فاکتور فقط تانکرهای یک محصول‌کننده را دارد."),
        chk("tranship", "این فاکتور ترانشیپ دارد", bool(inv.get("tranship"))),
        txt("note", "شرح", inv.get("note", "")),
    ], hidden={"id": inv.get("id", "")})


def h_invoice_new(c):
    r = need(c.user, "invoice")
    if r:
        return r
    crumbs = [("فاکتورها", "/invoices"), ("فاکتور جدید", None)]
    return ("html", layout(c.user, "فاکتور جدید", '<h1>فاکتور جدید</h1><div class="card">%s</div>'
                           % invoice_form(), "/invoices", crumbs=crumbs))


def h_invoice_edit(c, iid):
    r = need(c.user, "invoice")
    if r:
        return r
    inv = dict(q("SELECT * FROM invoices WHERE id=?", (int(iid),), one=True))
    crumbs = [("فاکتورها", "/invoices"), (inv["number"], "/invoices/%d" % int(iid)), ("ویرایش", None)]
    return ("html", layout(c.user, "ویرایش فاکتور", '<h1>ویرایش فاکتور %s</h1><div class="card">%s</div>'
                           % (esc(inv["number"]), invoice_form(inv)), "/invoices", crumbs=crumbs))


def h_invoice_save(c):
    r = need(c.user, "invoice")
    if r:
        return r
    d = J.fmt(c.gj("date"))
    if period_locked(d):
        return lock_error(c, d, "/invoices")
    cid = c.gi("contract_id") or None
    if not cid:
        return ("html", layout(c.user, "خطا", '<div class="err">قرارداد الزامی است.</div>'))
    prod = c.gi("producer_account_id") or None
    if c.gi("id"):
        old = q("SELECT contract_id, producer_account_id FROM invoices WHERE id=?", (c.gi("id"),), one=True)
        ex("UPDATE invoices SET date=?,number=?,contract_id=?,producer_account_id=?,tranship=?,note=? WHERE id=?",
           (d, c.g("number") or q("SELECT number FROM invoices WHERE id=?", (c.gi("id"),), one=True)["number"],
            cid, prod, 1 if c.g("tranship") else 0, c.g("note"), c.gi("id")))
        changed = old and (old["contract_id"] != cid or old["producer_account_id"] != prod)
        if changed:
            # قرارداد یا محصول‌کننده عوض شده: هزینه همه تانکرهای این فاکتور از نو ساخته شود
            for it in q("SELECT id FROM items WHERE invoice_id=?", (c.gi("id"),)):
                calc.apply_costs(it["id"])
        calc.recalc_invoice(c.gi("id"))
        return msg_ok(c, "/invoices/%d" % c.gi("id"), "فاکتور ویرایش شد.")
    number = c.g("number").strip() or calc.next_invoice_number(d)
    nid = ex("""INSERT INTO invoices(number,date,contract_id,producer_account_id,tranship,note,created_by)
                VALUES(?,?,?,?,?,?,?)""",
             (number, d, cid, prod, 1 if c.g("tranship") else 0, c.g("note"), c.user["id"]))
    # انتقال تانکرهای انتخاب‌شده (اگر از صفحه تانکرها آمده باشد)
    for iid in c.form.get("item_ids", "").split(","):
        if iid.strip().isdigit():
            ex("UPDATE items SET invoice_id=?, producer_account_id=? WHERE id=?",
               (nid, prod, int(iid)))
            calc.apply_costs(int(iid))
    return msg_ok(c, "/invoices/%d" % nid, "فاکتور ساخته شد.")


def h_invoice_close(c, on=True):
    r = need(c.user, "invoice")
    if r:
        return r
    iid = c.gi("id")
    inv = q("SELECT * FROM invoices WHERE id=?", (iid,), one=True)
    if not inv:
        return msg_ok(c, "/invoices", "فاکتور پیدا نشد.")
    ex("UPDATE invoices SET closed=? WHERE id=?", (1 if on else 0, iid))
    return msg_ok(c, "/invoices/%d" % iid,
                  "فاکتور بسته شد؛ در فهرست «بسته» دیده می‌شود." if on else "فاکتور باز شد.")


def h_invoice_closed(c):
    return h_invoice_close(c, True)


def h_invoice_opened(c):
    return h_invoice_close(c, False)


def h_invoice_note_save(c):
    r = need(c.user, "invoice")
    if r:
        return r
    iid = c.gi("id")
    ex("UPDATE invoices SET note=? WHERE id=?", (c.g("note").strip(), iid))
    return msg_ok(c, "/invoices/%d" % iid, "شرح فاکتور ذخیره شد.")


def h_invoices_recalc(c):
    """جمع همه فاکتورها را از روی تانکرها و مصارف دوباره می‌سازد (ابزار ترمیم)."""
    r = need(c.user, "invoice")
    if r:
        return r
    n = 0
    for inv in q("SELECT id FROM invoices ORDER BY id"):
        calc.recalc_invoice(inv["id"])
        n += 1
    return msg_ok(c, "/invoices", "جمع %d فاکتور بازمحاسبه شد." % n)


def inv_rate_of(invoice_id):
    """میانگین نرخ ارز تانکرهای فاکتور (برای تبدیل فی تن افغانی به دالر)."""
    items = q("SELECT * FROM items WHERE invoice_id=? AND COALESCE(deleted_at,'')=''", (invoice_id,))
    rates = [float(calc.usd_rate_for(it) or 0) for it in items]
    rates = [r for r in rates if r]
    return (sum(rates) / len(rates)) if rates else 0


def h_invoice_view(c, iid):
    u = c.user
    if not u:
        return ("redirect", "/login")
    if u["role"] == "producer":
        return ("html", layout(u, "دسترسی", '<div class="err">دسترسی به این فاکتور ندارید.</div>'))
    inv = q("SELECT * FROM invoices WHERE id=?", (int(iid),), one=True)
    if not inv:
        return ("html", layout(u, "یافت نشد", '<div class="err">فاکتور وجود ندارد.</div>'))
    items = q("SELECT * FROM items WHERE invoice_id=? AND COALESCE(deleted_at,'')='' ORDER BY id", (inv["id"],))
    inv_con = q("SELECT * FROM contracts WHERE id=?", (inv["contract_id"],), one=True) if inv["contract_id"] else None
    usd_mode = bool(inv_con and inv_con["calc_type"] in calc.CUSTOMER_USD_MODES)
    irows = []
    pt_sum = dict(usd=0.0, afn=0.0, afn_usd=0.0)
    for it in items:
        t = calc.item_totals(it["id"])
        pt_sum["usd"] += t.get("pt_usd", 0)
        pt_sum["afn"] += t.get("pt_afn", 0)
        pt_sum["afn_usd"] += t.get("pt_afn_usd", 0)
        _cp = []
        if t.get("pt_coef_usd"):
            _cp.append("%s $/تن" % money(t["pt_coef_usd"]))
        if t.get("pt_coef_afn"):
            _cp.append("%s ؋/تن" % money(t["pt_coef_afn"]))
        afn_val = t["afn_customer"]
        irows.append(dict(id=it["id"], date=it["date"], plate=esc(it["plate"]), driver=esc(it["driver_name"]),
                          prod=esc(prod_name(it["product_id"])), wb=money(it["waybill_weight"]),
                          w=money(it["product_weight"]), lit=money(it["liters"]),
                          pt=(" + ".join(_cp) if _cp else "—"),
                          act=(('<form method="post" action="/items/bulk" style="display:inline">'
                                '<input type="hidden" name="ids" value="%d">'
                                '<input type="hidden" name="action" value="free">'
                                '<input type="hidden" name="back" value="/invoices/%d">'
                                '<button class="btn sm gray" title="تانکر از این فاکتور جدا می‌شود '
                                '(حذف نمی‌شود)">برداشتن</button></form> '
                                '<form method="post" action="/items/bulk" style="display:inline" '
                                'onsubmit="return confirm(\'تانکر %s از فاکتور جدا و به سطل بازیافت '
                                'منتقل شود؟ (بعداً قابل بازگرداندن است)\')">'
                                '<input type="hidden" name="ids" value="%d">'
                                '<input type="hidden" name="action" value="delete">'
                                '<input type="hidden" name="back" value="/invoices/%d">'
                                '<button class="btn sm red">حذف</button></form>')
                               % (it["id"], inv["id"], esc(it["waybill_no"] or it["id"]).replace("'", "\\'"),
                                  it["id"], inv["id"])
                               if (can(u, "item") or can(u, "invoice")) and not inv["closed"] else ""),
                          afn=money(afn_val), usd=money(t["usd_customer"]),
                          rate=money(t["rate"]) if usd_mode and t["rate"] else "—",
                          ph=money(t["phys_kg"]),
                          link='<a href="/items/%d">%s</a>' % (it["id"], esc(it["waybill_no"] or it["id"]))))
    icols = [("link", "بارنامه", "", True), ("date", "تاریخ"), ("plate", "ترانزیت"),
             ("driver", "راننده"), ("prod", "نوع بار"), ("wb", "وزن بارنامه", "num"),
             ("w", "وزن محصولی", "num"), ("lit", "لیتراژ", "num"),
             ("pt", "ضریب فی تن", "num"), ("afn", "هزینه مشتری (افغانی)", "num")]
    if usd_mode:
        icols.append(("rate", "نرخ ارز", "num"))
    icols += [("usd", "دالری", "num"), ("ph", "جنسی (کیلو)", "num"), ("act", "", "", True)]
    tbl = rows_to_table(irows, icols, empty="تانکری به این فاکتور وصل نیست.")
    head = ('<div class="grid">'
            '<div class="kpi"><span class="mut">تعداد تانکر</span><b>%s</b></div>'
            '<div class="kpi"><span class="mut">وزن محصولی (کیلو)</span><b>%s</b></div>'
            '<div class="kpi"><span class="mut">هزینه مشتری (افغانی)</span><b>%s</b></div>'
            '<div class="kpi"><span class="mut">هزینه مشتری (دالری)</span><b>%s</b></div>'
            '<div class="kpi"><span class="mut">هزینه محصول‌کننده (افغانی)</span><b>%s</b></div>'
            '<div class="kpi"><span class="mut">بدهی جنسی (کیلو)</span><b>%s</b></div></div>'
            % (len(items), money(inv["total_kg"]), money(inv["total_afn_customer"]),
               money(inv["total_usd_customer"]), money(inv["total_afn_producer"]), money(inv["total_phys_kg"])))
    if pt_sum["usd"] or pt_sum["afn"]:
        _pt = ""
        if pt_sum["usd"]:
            _pt += ('<div class="kpi"><span class="mut">مجموع فی تن (دالری)</span><b>%s</b></div>'
                    % money(pt_sum["usd"]))
        if pt_sum["afn"]:
            _pt += ('<div class="kpi"><span class="mut">مجموع فی تن (افغانی)%s</span><b>%s</b></div>'
                    % (" — به دالر تبدیل شد" if pt_sum["afn_usd"] else "", money(pt_sum["afn"])))
            _pt += ('<div class="kpi"><span class="mut">معادل دالری فی تن افغانی (نرخ روز)</span><b>%s</b></div>'
                    % money(pt_sum["afn_usd"] if pt_sum["afn_usd"] else
                            (pt_sum["afn"] / (inv_rate_of(inv["id"]) or 1))))
        head = (head[:-len("</div>")] + _pt + "</div>") if head.endswith("</div>") else head + _pt
    info = ('<p class="mut">تاریخ: %s | قرارداد: %s | محصول‌کننده: %s %s</p>'
            % (esc(inv["date"]), esc(contract_name(inv["contract_id"])),
               esc(acc_name(inv["producer_account_id"])),
               ("| <span class='pill y'>ترانشیپ دارد</span>" if inv["tranship"] else "")
               + (" <span class='pill r'>بسته</span>" if inv["closed"] else "")))
    if can(u, "invoice"):
        note_box = ('<details class="note-box"><summary><span class="mut">شرح فاکتور:</span> %s'
                    '<span class="lnk">ویرایش</span></summary>'
                    '<form method="post" action="/invoices/note/save">'
                    '<input type="hidden" name="id" value="%d">'
                    '<textarea name="note" rows="2" placeholder="توضیح یا شرح این فاکتور…">%s</textarea>'
                    '<div class="actions"><button class="btn sm">ذخیره شرح</button></div></form></details>'
                    % (esc(inv["note"] or "— ثبت نشده —"), inv["id"], esc(inv["note"] or "")))
    else:
        note_box = ('<p class="mut">شرح فاکتور: %s</p>' % esc(inv["note"] or "—"))
    exp_rows = [dict(d=esc(e["date"] or ""), t=esc(cost_name(e["cost_type_id"])),
                     side="مشتری" if e["side"] == "customer" else "محصول‌کننده",
                     afn=money(e["amount_afn"]), usd=money(e["amount_usd"]), note=esc(e["note"] or ""),
                     act='<form method="post" action="/invoices/expense/delete" style="display:inline">'
                         '<input type="hidden" name="id" value="%d"><input type="hidden" name="invoice_id" value="%d">'
                         '<button class="btn sm red">حذف</button></form>' % (e["id"], inv["id"]))
                for e in q("SELECT * FROM invoice_expenses WHERE invoice_id=?", (inv["id"],))]
    exp = ('<div class="card"><h2>مصارف متفرقه فاکتور (مستقل از تانکر)</h2>'
           + rows_to_table(exp_rows, [("d", "تاریخ"), ("t", "نوع"), ("side", "سمت"), ("afn", "افغانی", "num"),
                                      ("usd", "دالری", "num"), ("note", "توضیح"), ("act", "", "", True)],
                           empty="مصرف متفرقه‌ای ثبت نشده.")
           + (frm("/invoices/expense/save", [
               '<input type="hidden" name="invoice_id" value="%d">' % inv["id"],
               datef("date", "تاریخ"),
               sel("cost_type_id", "نوع هزینه", [(r["id"], r["name"]) for r in
                                                 q("SELECT * FROM cost_types WHERE active=1 ORDER BY sort,id")]),
               sel("side", "سمت", [("customer", "مشتری"), ("producer", "محصول‌کننده")], "customer"),
               num("amount_afn", "مبلغ افغانی"), num("amount_usd", "مبلغ دالری"),
               txt("note", "توضیح")], "افزودن مصرف", hidden=None) if can(u, "invoice") else "")
           + "</div>")
    tr_rows = [dict(d=esc(t["date"] or ""), p=esc(t["plate"] or ""), dr=esc(t["driver_name"] or ""),
                    ph=esc(t["driver_phone"] or ""), w=money(t["weight"]))
               for t in q("SELECT * FROM tranships WHERE invoice_id=?", (inv["id"],))]
    trans = ""
    if inv["tranship"] or tr_rows:
        trans = ('<div class="card"><h2>ترانشیپ</h2>'
                 + rows_to_table(tr_rows, [("d", "تاریخ ترانشیپ"), ("p", "شماره موتر"), ("dr", "دریور"),
                                           ("ph", "شماره تماس"), ("w", "وزن", "num")])
                 + (frm("/invoices/tranship/save", ['<input type="hidden" name="invoice_id" value="%d">' % inv["id"],
                                                    datef("date", "تاریخ ترانشیپ"), txt("plate", "شماره موتر"),
                                                    txt("driver_name", "اسم دریور"), txt("driver_phone", "شماره تماس"),
                                                    num("weight", "وزن (کیلو)")], "افزودن ترانشیپ")
                    if can(u, "invoice") else "") + "</div>")
    del_btn = ""
    _ch = invoice_children(inv["id"])
    _n = _ch["items"] + _ch["expenses"] + _ch["tranships"]
    if can(u, "invoice") and can(u, "delete"):
        if inv["closed"]:
            del_btn = ('<span class="mut" title="فاکتور بسته قابل حذف نیست">حذف فاکتور (بسته است)</span>')
        else:
            _msg = ("فاکتور %s حذف شود؟" % inv["number"])
            if _n:
                _msg += (" این فاکتور %d تانکر، %d مصرف متفرقه و %d ترانشیپ دارد؛"
                         " زیرمجموعه‌های آن هم حذف می‌شوند (تانکرها به سطل بازیافت می‌روند)."
                         % (_ch["items"], _ch["expenses"], _ch["tranships"]))
            else:
                _msg += " این کار برگشت‌پذیر نیست."
            del_btn = ('<form method="post" action="/invoices/delete" style="display:inline" '
                       'onsubmit="return confirm(\'%s\')">'
                       '<input type="hidden" name="id" value="%d">'
                       '<input type="hidden" name="cascade" value="1">'
                       '<button class="btn red">حذف فاکتور</button></form>'
                       % (esc(_msg).replace("'", "\\'"), inv["id"]))
    acts = ""
    if can(u, "invoice"):
        acts = ('<div class="actions"><a class="btn" href="/invoices/%d/print" target="_blank">چاپ / PDF فاکتور</a>'
                '<a class="btn gray" href="/items/new?invoice_id=%d">افزودن تانکر به این فاکتور</a>'
                '<a class="btn gray" href="/invoices/%d/import">ورود گروهی از اکسل (داخل این فاکتور)</a>'
                '<a class="btn gray" href="/invoices/%d/costs">ورود گروهی هزینه‌ها (اکسل)</a>'
                '<a class="btn gray" href="/invoices/%d/xlsx">ذخیره اکسل این فاکتور (تانکرها و هزینه‌ها)</a>'
                '<a class="btn gray" href="/invoices/edit/%d">ویرایش فاکتور</a>'
                '<a class="btn gray" href="/journal/new?invoice_id=%d">ثبت دریافتی برای این فاکتور</a>'
                '<form method="post" action="/invoices/%s" style="display:inline" %s>'
                '<input type="hidden" name="id" value="%d">'
                '<button class="btn gray">%s</button></form>'
                '%s</div>'
                % (inv["id"], inv["id"], inv["id"], inv["id"], inv["id"], inv["id"], inv["id"],
                   "open" if inv["closed"] else "close",
                   'onsubmit="return confirm(\'فاکتور باز شود؟\')"' if inv["closed"]
                   else 'onsubmit="return confirm(\'فاکتور بسته شود؟ در فهرست «بسته» می‌رود و در آبشاری‌ها '
                        'دیده نمی‌شود.\')"',
                   inv["id"], "بازکردن فاکتور" if inv["closed"] else "بستن فاکتور",
                   del_btn))
    body = ('<h1>فاکتور %s</h1>%s%s%s%s<div class="card"><h2>تانکرها</h2>%s</div>%s%s'
            % (esc(inv["number"]), info, note_box, head, acts, tbl, exp, trans))
    crumbs = [("فاکتورها", "/invoices"), (inv["number"], None)]
    return ("html", layout(u, inv["number"], body, "/invoices", c.query.get("msg"), crumbs=crumbs))


def prod_name(pid):
    if not pid:
        return "—"
    r = q("SELECT name FROM products WHERE id=?", (pid,), one=True)
    return r["name"] if r else "—"


def cost_name(cid):
    if not cid:
        return "—"
    r = q("SELECT name FROM cost_types WHERE id=?", (cid,), one=True)
    return r["name"] if r else "—"


def invoice_children(iid):
    """زیرمجموعه‌های فاکتور: تانکرها، مصارف، ترانشیپ، ردیف‌های روزنامه."""
    return dict(
        items=q("SELECT COUNT(*) c FROM items WHERE invoice_id=?", (iid,), one=True)["c"],
        expenses=q("SELECT COUNT(*) c FROM invoice_expenses WHERE invoice_id=?", (iid,), one=True)["c"],
        tranships=q("SELECT COUNT(*) c FROM tranships WHERE invoice_id=?", (iid,), one=True)["c"],
        journal=q("SELECT COUNT(*) c FROM journal WHERE invoice_id=?", (iid,), one=True)["c"],
    )


def h_invoice_delete(c):
    """حذف فاکتور + زیرمجموعه‌ها. فاکتور بسته حذف نمی‌شود."""
    r = need(c.user, "invoice")
    if r:
        return r
    if not can(c.user, "delete"):
        return need(c.user, "delete")
    iid = c.gi("id")
    inv = q("SELECT * FROM invoices WHERE id=?", (iid,), one=True)
    if not inv:
        return msg_ok(c, "/invoices", "فاکتور پیدا نشد.")
    if inv["closed"]:
        return msg_ok(c, "/invoices/%d" % iid,
                      "فاکتور «%s» بسته است و حذف نمی‌شود؛ اول آن را باز کنید." % inv["number"])
    ch = invoice_children(iid)
    if (ch["items"] or ch["expenses"] or ch["tranships"]) and c.g("cascade") != "1":
        return msg_ok(c, "/invoices/%d" % iid,
                      "این فاکتور زیرمجموعه دارد (%d تانکر، %d مصرف، %d ترانشیپ)؛ برای حذف باید "
                      "«زیرمجموعه‌ها هم حذف شوند» را تأیید کنید." %
                      (ch["items"], ch["expenses"], ch["tranships"]))
    # تانکرها به سطل بازیافت می‌روند (قابل بازگرداندن) و مصارف/ترانشیپ پاک می‌شوند
    for it in q("SELECT id FROM items WHERE invoice_id=?", (iid,)):
        ex("UPDATE items SET invoice_id=NULL, deleted_at=?, deleted_by=? WHERE id=?",
           (J.fmt(J.today_j()), c.user["username"], it["id"]))
    ex("DELETE FROM invoice_expenses WHERE invoice_id=?", (iid,))
    ex("DELETE FROM tranship_costs WHERE tranship_id IN (SELECT id FROM tranships WHERE invoice_id=?)", (iid,))
    ex("DELETE FROM tranships WHERE invoice_id=?", (iid,))
    ex("UPDATE journal SET invoice_id=NULL WHERE invoice_id=?", (iid,))   # سند حسابداری پاک نمی‌شود
    ex("DELETE FROM invoices WHERE id=?", (iid,))
    return msg_ok(c, "/invoices",
                  "فاکتور «%s» حذف شد%s." %
                  (inv["number"], (" و %d تانکر آن به سطل بازیافت رفت" % ch["items"]) if ch["items"] else ""))


def h_invoice_expense_save(c):
    r = need(c.user, "invoice")
    if r:
        return r
    ex("""INSERT INTO invoice_expenses(invoice_id,date,cost_type_id,side,amount_afn,amount_usd,note)
          VALUES(?,?,?,?,?,?,?)""",
       (c.gi("invoice_id"), J.fmt(c.gj("date")), c.gi("cost_type_id") or None, c.g("side"),
        c.gf("amount_afn"), c.gf("amount_usd"), c.g("note")))
    calc.recalc_invoice(c.gi("invoice_id"))
    return msg_ok(c, "/invoices/%d" % c.gi("invoice_id"), "مصرف متفرقه ثبت شد.")


def h_invoice_expense_delete(c):
    r = need(c.user, "invoice")
    if r:
        return r
    ex("DELETE FROM invoice_expenses WHERE id=?", (c.gi("id"),))
    calc.recalc_invoice(c.gi("invoice_id"))
    return msg_ok(c, "/invoices/%d" % c.gi("invoice_id"), "حذف شد.")


def h_tranship_save(c):
    r = need(c.user, "invoice")
    if r:
        return r
    ex("INSERT INTO tranships(invoice_id,date,plate,driver_name,driver_phone,weight) VALUES(?,?,?,?,?,?)",
       (c.gi("invoice_id"), J.fmt(c.gj("date")), c.g("plate"), c.g("driver_name"),
        c.g("driver_phone"), c.gf("weight")))
    calc.recalc_invoice(c.gi("invoice_id"))
    return msg_ok(c, "/invoices/%d" % c.gi("invoice_id"), "ترانشیپ ثبت شد.")


# ---------------- تانکرها ----------------
# ---------------- کاتالوگ مشخصات تانکر ----------------
FIELD_TYPES = [("text", "متن"), ("num", "عدد"), ("date", "تاریخ"), ("select", "انتخابی"), ("check", "تیک (بله/خیر)")]


def item_field_defs(active_only=True, in_list_only=False):
    sql = "SELECT * FROM item_field_defs"
    cond = []
    if active_only:
        cond.append("active=1")
    if in_list_only:
        cond.append("show_in_list=1")
    if cond:
        sql += " WHERE " + " AND ".join(cond)
    return q(sql + " ORDER BY sort,id")


def item_field_values(iid):
    return {r["field_id"]: r["value"] for r in
            q("SELECT field_id,value FROM item_field_values WHERE item_id=?", (iid,))}


def item_field_value_count(fid):
    return q("SELECT COUNT(*) c FROM item_field_values WHERE field_id=? AND value<>''", (fid,), one=True)["c"]


def extra_field_input(d, value):
    """یک ورودی فرم برای فیلد کاتالوگ مشخصات می‌سازد."""
    name = "ef_%d" % d["id"]
    label = d["name"] + ((" (%s)" % d["unit"]) if d["unit"] else "")
    hint = d["note"] or ""
    if d["ftype"] == "num":
        return num(name, label, value or "", d["required"], hint)
    if d["ftype"] == "date":
        return datef(name, label, J.parse(value) if value else None, d["required"])
    if d["ftype"] == "select":
        opts = [("", "—")] + [(o.strip(), o.strip()) for o in (d["options"] or "").split(",") if o.strip()]
        return sel(name, label, opts, value, d["required"], hint)
    if d["ftype"] == "check":
        return chk(name, label, value == "1")
    return txt(name, label, value, d["required"], "text", hint)


def extra_fields_form(iid=None):
    vals = item_field_values(iid) if iid else {}
    return [extra_field_input(d, vals.get(d["id"], "")) for d in item_field_defs()]


def save_extra_fields(iid, form):
    for d in item_field_defs(active_only=False):
        key = "ef_%d" % d["id"]
        if d["ftype"] == "check":
            val = "1" if form.get(key) else "0"
        else:
            if key not in form:
                continue
            val = (form.get(key) or "").strip()
        cur = q("SELECT id FROM item_field_values WHERE item_id=? AND field_id=?", (iid, d["id"]), one=True)
        if cur:
            ex("UPDATE item_field_values SET value=? WHERE id=?", (val, cur["id"]))
        elif val:
            ex("INSERT INTO item_field_values(item_id,field_id,value) VALUES(?,?,?)", (iid, d["id"], val))


def extra_fields_line(iid):
    """خط خواندنی «مشخصات تکمیلی» برای صفحه تانکر."""
    out = []
    for r in q("""SELECT d.name,d.unit,v.value FROM item_field_values v
                  JOIN item_field_defs d ON d.id=v.field_id
                  WHERE v.item_id=? AND v.value<>'' AND v.value<>'0' ORDER BY d.sort,d.id""", (iid,)):
        out.append("%s: <b>%s</b>" % (esc(r["name"]), esc(r["value"] + ((" " + r["unit"]) if r["unit"] else ""))))
    return ('<p class="extras">%s</p>' % " &nbsp;|&nbsp; ".join(out)) if out else ""


def h_item_fields(c):
    r = need(c.user, "masters")
    if r:
        return r
    rows = []
    for d in q("SELECT * FROM item_field_defs ORDER BY sort,id"):
        rows.append(dict(name=esc(d["name"]), ty=esc(dict(FIELD_TYPES).get(d["ftype"], d["ftype"])),
                         opt=esc(d["options"] or "—"), unit=esc(d["unit"] or "—"),
                         lst="✔" if d["show_in_list"] else "—",
                         pinv="✔" if d["print_inv"] else "—",
                         req="✔" if d["required"] else "—",
                         st="<span class='pill g'>فعال</span>" if d["active"] else "<span class='pill r'>غیرفعال</span>",
                         act=('<a class="btn sm gray" href="/items/fields/edit/%d">ویرایش</a> ' % d["id"]
                              + ('<form method="post" action="/items/fields/toggle" style="display:inline">'
                                 '<input type="hidden" name="id" value="%d">'
                                 '<button class="btn sm gray">%s</button></form>'
                                 % (d["id"], "غیرفعال" if d["active"] else "فعال"))
                              + (' <form method="post" action="/items/fields/delete" style="display:inline" '
                                 'onsubmit="return confirm(\'این فیلد از کاتالوگ حذف شود؟\')">'
                                 '<input type="hidden" name="id" value="%d">'
                                 '<button class="btn sm red">حذف</button></form>' % d["id"]))))
    body = ('<h1>کاتالوگ مشخصات تانکر</h1>'
            '<p class="mut">هر چیزی که لازم است در مشخصات تانکر پرسیده شود (مثل «پلیت ترانشیپ»، '
            '«نمبر کانتینر»، «شماره جواز»…) همین‌جا اضافه کنید — بدون تغییر ساختار برنامه. '
            'فیلد جدید بی‌درنگ در فرم ثبت/ویرایش تانکر، قالب اکسل و صفحه تانکر ظاهر می‌شود.</p>'
            + rows_to_table(rows, [("name", "نام فیلد"), ("ty", "نوع"), ("opt", "گزینه‌ها"), ("unit", "واحد"),
                                   ("lst", "در فهرست", "", True), ("pinv", "در فاکتور چاپی", "", True),
                                   ("req", "اجباری", "", True),
                                   ("st", "وضعیت", "", True), ("act", "", "", True)])
            + ('<div class="actions"><a class="btn" href="/items/fields/new">فیلد جدید</a>'
               '<a class="btn gray" href="/cost-types">کاتالوگ هزینه‌ها</a>'
               '<a class="btn gray" href="/items">بازگشت به تانکرها</a></div>'))
    return ("html", layout(c.user, "کاتالوگ مشخصات", body, "/items", c.query.get("msg")))


def item_field_form(d=None):
    d = d or {}
    return frm("/items/fields/save", [
        txt("name", "نام فیلد", d.get("name", ""), True,
            hint="همین نام در ستون اکسل هم شناسایی می‌شود."),
        sel("ftype", "نوع", FIELD_TYPES, d.get("ftype", "text")),
        txt("options", "گزینه‌ها (برای نوع انتخابی)", d.get("options", ""),
            hint="با ویرگول جدا کنید: بله, خیر, ندارد"),
        txt("unit", "واحد", d.get("unit", ""), hint="مثلاً کیلو، لیتر، افغانی — خالی بگذارید اگر ندارد."),
        num("sort", "ترتیب نمایش", d.get("sort", 100)),
        txt("note", "توضیح راهنما", d.get("note", "")),
        chk("show_in_list", "در فهرست تانکرها ستون داشته باشد", bool(d.get("show_in_list", 1))),
        chk("print_inv", "در فاکتور چاپی/PDF زیر هر تانکر بیاید", bool(d.get("print_inv", 1))),
        chk("required", "پر کردن آن اجباری باشد", bool(d.get("required", 0))),
        chk("active", "فعال", bool(d.get("active", 1))),
    ], hidden={"id": d.get("id", "")})


def h_item_field_new(c):
    r = need(c.user, "masters")
    if r:
        return r
    return ("html", layout(c.user, "فیلد جدید", '<h1>فیلد جدید مشخصات تانکر</h1><div class="card">%s</div>'
                           % item_field_form(), "/items", crumbs=[("تانکرها", "/items"),
                                                                  ("کاتالوگ مشخصات", "/items/fields"),
                                                                  ("فیلد جدید", None)]))


def h_item_field_edit(c, fid):
    r = need(c.user, "masters")
    if r:
        return r
    d = q("SELECT * FROM item_field_defs WHERE id=?", (int(fid),), one=True)
    if not d:
        return ("html", layout(c.user, "یافت نشد", '<div class="err">فیلد وجود ندارد.</div>'))
    return ("html", layout(c.user, "ویرایش فیلد", '<h1>ویرایش فیلد</h1><div class="card">%s</div>'
                           % item_field_form(dict(d)), "/items",
                           crumbs=[("تانکرها", "/items"), ("کاتالوگ مشخصات", "/items/fields"),
                                   (d["name"], None)]))


def h_item_field_save(c):
    r = need(c.user, "masters")
    if r:
        return r
    name = c.g("name").strip()
    if not name:
        return msg_ok(c, "/items/fields", "نام فیلد خالی است.")
    vals = (c.g("ftype"), c.g("options").strip(), c.g("unit").strip(), c.gf("sort"),
            1 if c.g("show_in_list") else 0, 1 if c.g("required") else 0, 1 if c.g("active") else 0,
            c.g("note").strip(), 1 if c.g("print_inv") else 0)
    dup = q("SELECT id FROM item_field_defs WHERE name=?", (name,), one=True)
    if c.gi("id"):
        if dup and dup["id"] != c.gi("id"):
            return msg_ok(c, "/items/fields", "فیلدی با همین نام از قبل هست.")
        ex("""UPDATE item_field_defs SET name=?,ftype=?,options=?,unit=?,sort=?,show_in_list=?,
              required=?,active=?,note=?,print_inv=? WHERE id=?""", (name,) + vals + (c.gi("id"),))
    else:
        if dup:
            return msg_ok(c, "/items/fields", "فیلدی با همین نام از قبل هست.")
        ex("""INSERT INTO item_field_defs(name,ftype,options,unit,sort,show_in_list,required,active,note,print_inv)
              VALUES(?,?,?,?,?,?,?,?,?,?)""", (name,) + vals)
    return msg_ok(c, "/items/fields", "فیلد مشخصات ذخیره شد.")


def h_item_field_toggle(c):
    r = need(c.user, "masters")
    if r:
        return r
    d = q("SELECT * FROM item_field_defs WHERE id=?", (c.gi("id"),), one=True)
    if not d:
        return msg_ok(c, "/items/fields", "فیلد پیدا نشد.")
    ex("UPDATE item_field_defs SET active=? WHERE id=?", (0 if d["active"] else 1, d["id"]))
    return msg_ok(c, "/items/fields", "وضعیت فیلد عوض شد.")


def h_item_field_delete(c):
    r = need(c.user, "masters")
    if r:
        return r
    fid = c.gi("id")
    d = q("SELECT * FROM item_field_defs WHERE id=?", (fid,), one=True)
    if not d:
        return msg_ok(c, "/items/fields", "فیلد پیدا نشد.")
    n = item_field_value_count(fid)
    if n:
        return ("html", layout(c.user, "حذف نشد",
                              '<div class="err">این فیلد در %d تانکر مقدار دارد و حذف نمی‌شود؛ '
                              'به‌جای حذف آن را «غیرفعال» کنید تا در فرم‌های جدید دیده نشود و '
                              'مقادیر قبلی محفوظ بماند.</div>'
                              '<div class="actions"><a class="btn gray" href="/items/fields">بازگشت</a>'
                              '<form method="post" action="/items/fields/toggle" style="display:inline">'
                              '<input type="hidden" name="id" value="%d">'
                              '<button class="btn">غیرفعال کردن</button></form></div>'
                              % (n, fid)))
    ex("DELETE FROM item_field_defs WHERE id=?", (fid,))
    return msg_ok(c, "/items/fields", "فیلد حذف شد.")


def invoice_options(only_open=True, limit=400):
    """گزینه‌های «انتخاب فاکتور» با نام شرکت، تعداد تانکر، تاریخ و شرح فاکتور.

    متن گزینه در جستجوی همین کادر جستجو می‌شود، پس با نام شرکت هم می‌توان فاکتور را پیدا کرد.
    """
    cond = " WHERE v.closed=0" if only_open else ""
    sql = ("""SELECT v.id, v.number, v.date, COALESCE(v.note,'') note,
                     COALESCE((SELECT name FROM accounts WHERE id=ct.party_account_id),'') customer,
                     COALESCE((SELECT name FROM accounts WHERE id=v.producer_account_id),'') producer,
                     (SELECT COUNT(*) FROM items i WHERE i.invoice_id=v.id
                        AND COALESCE(i.deleted_at,'')='') n
              FROM invoices v LEFT JOIN contracts ct ON ct.id=v.contract_id""" + cond +
           " ORDER BY v.id DESC LIMIT ?")
    out = []
    for r in q(sql, (limit,)):
        parts = [r["number"]]
        if r["customer"]:
            parts.append(r["customer"])
        if r["n"]:
            parts.append("%d تانکر" % r["n"])
        if r["date"]:
            parts.append(r["date"])
        if r["note"]:
            parts.append(r["note"][:40])
        out.append((r["id"], " · ".join(parts)))
    return out


def new_invoice_panel():
    """پنل «ایجاد فاکتور جدید برای تانکرهای انتخاب‌شده» در فهرست تانکرها."""
    cons = q("SELECT id,name FROM contracts WHERE closed=0 ORDER BY name")
    prods = q("SELECT id,name FROM accounts WHERE type='producer' AND closed=0 ORDER BY name")
    return ('<details class="newinv" id="newinv-panel">'
            '<summary>＋ ساخت فاکتور جدید برای تانکرهای انتخاب‌شده (بدون رفتن به فرم فاکتورها)</summary>'
            '<form id="newinv" method="post" action="/items/new-invoice" '
            'onsubmit="return bkCollect(\'bulk\', \'ids\', \'newinv\')">'
            '<input type="hidden" name="ids">'
            '<div class="form-grid">'
            + datef("date", "تاریخ فاکتور")
            + txt("number", "شماره فاکتور", "", hint="خالی بگذارید = شماره خودکار (مثل SM-1405-02)")
            + sel("contract_id", "قرارداد", [(r["id"], r["name"]) for r in cons], cons[0]["id"] if cons else None, True)
            + sel("producer_account_id", "محصول‌کننده",
                  [(r["id"], r["name"]) for r in prods], prods[0]["id"] if prods else None, True)
            + chk("tranship", "این فاکتور ترانشیپ دارد")
            + txt("note", "شرح فاکتور", "")
            + '</div><div class="actions">'
            '<button class="btn">ایجاد فاکتور و انتقال تانکرهای انتخاب‌شده</button>'
            '<span class="mut" style="font-size:12px">قرارداد و محصول‌کننده از همین‌جا گرفته می‌شود و '
            'هزینه‌های تانکرها بازمحاسبه می‌شوند.</span></div></form></details>')


def h_items_new_invoice(c):
    """ساخت فاکتور از همان فهرست تانکرها و انتقال تانکرهای انتخاب‌شده به آن."""
    r = need(c.user, "invoice")
    if r:
        return r
    ids = [int(x) for x in c.form.get("ids", "").split(",") if x.strip().isdigit()]
    if not ids:
        return msg_ok(c, "/items", "هیچ تانکری انتخاب نشده بود؛ اول تانکرها را تیک بزنید.")
    d = J.fmt(c.gj("date"))
    if period_locked(d):
        return lock_error(c, d, "/items")
    cid = c.gi("contract_id") or None
    prod = c.gi("producer_account_id") or None
    if not cid:
        return ("html", layout(c.user, "خطا", '<div class="err">قرارداد الزامی است؛ در پنل «ساخت فاکتور جدید» '
                              'قرارداد را انتخاب کنید.</div><div class="actions">'
                              '<a class="btn gray" href="/items">بازگشت به تانکرها</a></div>'))
    if not prod:
        return ("html", layout(c.user, "خطا", '<div class="err">محصول‌کننده الزامی است؛ یک فاکتور فقط تانکرهای '
                              'یک محصول‌کننده را دارد.</div><div class="actions">'
                              '<a class="btn gray" href="/items">بازگشت به تانکرها</a></div>'))
    number = c.g("number").strip() or calc.next_invoice_number(d)
    if q("SELECT id FROM invoices WHERE number=?", (number,), one=True):
        return msg_ok(c, "/items", "شماره فاکتور «%s» از قبل هست؛ شماره دیگری بدهید یا خالی بگذارید." % number)
    nid = ex("""INSERT INTO invoices(number,date,contract_id,producer_account_id,tranship,note,created_by)
                VALUES(?,?,?,?,?,?,?)""",
             (number, d, cid, prod, 1 if c.g("tranship") else 0, c.g("note"), c.user["id"]))
    moved = 0
    for iid in ids:
        old_inv = item_invoice(iid)
        ex("UPDATE items SET invoice_id=?, producer_account_id=? WHERE id=?", (nid, prod, iid))
        calc.apply_costs(iid)
        recalc_many(old_inv, nid)
        moved += 1
    calc.recalc_invoice(nid)
    return msg_ok(c, "/invoices/%d" % nid, "فاکتور %s ساخته شد و %d تانکر به آن منتقل شد." % (number, moved))


def h_items(c):
    u = c.user
    if not u:
        return ("redirect", "/login")
    where, args = [], []
    # سطل بازیافت: تانکرهای حذف‌نرم‌شده
    trash = bool(c.query.get("trash"))
    where.append("COALESCE(deleted_at,'')<>''" if trash else "COALESCE(deleted_at,'')=''")
    # پیش‌فرض: فقط تانکرهای بدون فاکتور تا فهرست کلی سنگین بار نشود
    show_all = bool(c.query.get("all"))
    only_free = (not trash) and (bool(c.query.get("free")) or
                                 (not show_all and not c.query.get("invoice_id")))
    sc_from = (c.query.get("from") or "").strip()
    sc_to = (c.query.get("to") or "").strip()
    if c.query.get("invoice_id"):
        where.append("invoice_id=?")
        args.append(int(c.query["invoice_id"]))
    if only_free:
        where.append("invoice_id IS NULL")
    for val, op in ((sc_from, ">="), (sc_to, "<=")):
        if val:
            try:
                where.append("date %s ?" % op)
                args.append(J.fmt(J.parse(val)))
            except Exception:
                pass
    if u["role"] == "producer" and u["account_id"]:
        where.append("producer_account_id=?")
        args.append(u["account_id"])
    sql = "SELECT * FROM items" + (" WHERE " + " AND ".join(where) if where else "") + " ORDER BY date DESC, id DESC"
    list_defs = [] if trash else item_field_defs(in_list_only=True)
    fmap = {(r["item_id"], r["field_id"]): r["value"] for r in
            q("""SELECT v.item_id,v.field_id,v.value FROM item_field_values v
                  JOIN item_field_defs d ON d.id=v.field_id
                  WHERE d.show_in_list=1 AND d.active=1""")}
    rows = []
    for it in q(sql, tuple(args)):
        t = calc.item_totals(it["id"])
        if trash:
            op = ('<form method="post" action="/items/bulk" style="display:inline">'
                  '<input type="hidden" name="ids" value="%d">'
                  '<input type="hidden" name="action" value="restore">'
                  '<input type="hidden" name="back" value="/items?trash=1">'
                  '<button class="btn sm gray">بازگرداندن</button></form> '
                  '<form method="post" action="/items/bulk" style="display:inline" '
                  'onsubmit="return confirm(\'این تانکر برای همیشه حذف شود؟\')">'
                  '<input type="hidden" name="ids" value="%d">'
                  '<input type="hidden" name="action" value="purge">'
                  '<input type="hidden" name="back" value="/items?trash=1">'
                  '<button class="btn sm red">حذف همیشگی</button></form>' % (it["id"], it["id"]))
            rows.append(dict(chk=op, link='<a href="/items/%d">%s</a>' % (it["id"], esc(it["waybill_no"] or it["id"])),
                             date=esc(it["deleted_at"] or "—"), plate=esc(it["plate"]),
                             driver=esc(it["driver_name"]), own=esc(acc_name(it["cargo_owner_id"]) or "—"),
                             prod=esc(prod_name(it["product_id"])),
                             w=money(it["product_weight"]),
                             inv=esc(q("SELECT number FROM invoices WHERE id=?", (it["invoice_id"],), one=True)["number"]
                                     if it["invoice_id"] else "—"),
                             afn=money(t["afn_customer"]), ph=money(t["phys_kg"])))
            continue
        rows.append(dict(chk='<input type="checkbox" name="ids" value="%d" form="bulk" style="width:auto">' % it["id"],
                         link='<a href="/items/%d">%s</a>' % (it["id"], esc(it["waybill_no"] or it["id"])),
                         date=it["date"], plate=esc(it["plate"]), driver=esc(it["driver_name"]),
                         own=esc(acc_name(it["cargo_owner_id"]) or "—"),
                         prod=esc(prod_name(it["product_id"])), w=money(it["product_weight"]),
                         inv=esc(q("SELECT number FROM invoices WHERE id=?", (it["invoice_id"],), one=True)["number"]
                                 if it["invoice_id"] else "—"),
                         afn=money(t["afn_customer"]), ph=money(t["phys_kg"])))
        for d in list_defs:
            rows[-1]["x%d" % d["id"]] = esc(fmap.get((it["id"], d["id"]), ""))
    col_chk = ("chk", "عملیات", "", True) if trash else ("chk", "", "", True)
    col_date = "حذف‌شده در" if trash else "تاریخ"
    tbl = rows_to_table(rows, [col_chk, ("link", "بارنامه", "", True), ("date", col_date),
                               ("plate", "ترانزیت"), ("driver", "راننده"), ("own", "مالک بار"),
                               ("prod", "نوع بار"),
                               ("w", "وزن محصولی", "num"), ("inv", "فاکتور"), ("afn", "هزینه مشتری", "num"),
                               ("ph", "جنسی (کیلو)", "num")]
                              + [("x%d" % d["id"], d["name"]) for d in list_defs],
                              empty=("سطل بازیافت خالی است." if trash else "موردی ثبت نشده است."))
    bulk = ""
    if can(u, "item") or can(u, "invoice"):
        sc_inv = esc(c.query.get("invoice_id", ""))
        sc_free = 1 if only_free else 0
        back_url = c.path + ("?" + urllib.parse.urlencode({k: v for k, v in c.query.items() if k != "msg"})
                             if any(k != "msg" for k in c.query) else "")
        if trash:
            act_opts = ('<option value="restore">بازگرداندن از سطل بازیافت</option>'
                        '<option value="purge">حذف همیشگی</option>')
        else:
            act_opts = ('<option value="">— نوع عملیات —</option>'
                        '<option value="move">انتقال به فاکتور</option>'
                        '<option value="free">برداشتن از فاکتور</option>'
                        '<option value="delete">انتقال به سطل بازیافت</option>')
        bar_tpl = ('<form id="bulk" method="post" action="/items/bulk" class="actions bulkbar">'
                   '<input type="hidden" name="invoice_id" value="%s">'
                   '<input type="hidden" name="free" value="%d">'
                   '<input type="hidden" name="back" value="%s">'
                   '<button type="button" class="btn gray sm" onclick="return bkCheckAll(\'bulk\', true)">انتخاب همه</button>'
                   '<button type="button" class="btn gray sm" onclick="return bkCheckAll(\'bulk\', false)">هیچ‌کدام</button>'
                   '<span class="pill" data-count="bulk" data-count-form="bulk">هیچ‌کدام انتخاب نشده</span>'
                   '<span class="mut">تانکرهای انتخاب‌شده:</span>'
                   '<select name="action" style="width:auto">' + act_opts + '</select>'
                   + ("" if trash else
                      '<select name="target" id="bulk-target" style="width:auto" data-ss-wide="1" '
                      'onchange="return bkNewInv(this)">'
                      '<option value="">— فاکتور مقصد (با نام شرکت جستجو کنید) —</option>%s'
                      '<option value="__new__">＋ ایجاد فاکتور جدید…</option></select>')
                   + '<button class="btn gray sm" name="do" value="export" title="همه مشخصات و هزینه‌ها">'
                     'خروجی اکسل انتخاب‌شده‌ها</button>'
                   + '<button class="btn">اجرا</button></form>')
        bulk = bar_tpl % (sc_inv, sc_free, esc(back_url)) if trash else bar_tpl % (
            sc_inv, sc_free, esc(back_url),
            "".join('<option value="%d">%s</option>' % (iid, esc(lbl))
                    for iid, lbl in invoice_options()))
        if trash:
            bulk += ('<form method="post" action="/items/bulk" class="actions" '
                     'onsubmit="return confirm(\'همه %d تانکرِ سطل بازیافت بازگردانده شوند؟\')">'
                     '<input type="hidden" name="all" value="1"><input type="hidden" name="trash" value="1">'
                     '<input type="hidden" name="action" value="restore">'
                     '<input type="hidden" name="back" value="/items?trash=1">'
                     '<button class="btn sm">بازگرداندن همه</button></form>' % len(rows))
        else:
            bulk += ('<form method="post" action="/items/bulk" class="actions" '
                     'onsubmit="return confirm(\'همه %d تانکرِ این فهرست به سطل بازیافت بروند؟ '
                     '(بعداً قابل بازگرداندن است)\')">'
                     '<input type="hidden" name="all" value="1"><input type="hidden" name="action" value="delete">'
                     '<input type="hidden" name="trash" value="0"><input type="hidden" name="back" value="%s">'
                     '<input type="hidden" name="invoice_id" value="%s"><input type="hidden" name="free" value="%d">'
                     '<input type="hidden" name="from" value="%s"><input type="hidden" name="to" value="%s">'
                     '<button class="btn red sm">انتقال همه به سطل بازیافت</button>'
                     '<span class="mut">از «سطل بازیافت» قابل بازگرداندن است.</span></form>'
                     % (len(rows), esc(back_url), sc_inv, sc_free, esc(sc_from), esc(sc_to)))
        if not trash:
            bulk += new_invoice_panel()

    qs_keep = ("&from=%s&to=%s" % (urllib.parse.quote(sc_from), urllib.parse.quote(sc_to))) \
        if (sc_from or sc_to) else ""
    tab_free = "/items?free=1" + qs_keep
    tab_all = "/items?all=1" + qs_keep
    n_trash = q("SELECT COUNT(*) c FROM items WHERE COALESCE(deleted_at,'')<>''", one=True)["c"]
    tabs = ('<div class="tabs"><a class="%s" href="%s">بدون فاکتور (پیش‌فرض)</a>'
            '<a class="%s" href="%s">همه تانکرها</a>'
            '<a class="%s" href="/items?trash=1">سطل بازیافت%s</a>' % (
                "on" if only_free else "", esc(tab_free),
                "on" if show_all and not trash else "", esc(tab_all),
                "on" if trash else "", (" (%d)" % n_trash) if n_trash else ""))
    if c.query.get("invoice_id"):
        tabs += '<a class="flt on" href="/items?invoice_id=%s">تانکرهای این فاکتور</a>' % esc(c.query["invoice_id"])
    tabs += '<span class="tabsep"></span></div>'
    datebar = ('<form method="get" class="actions" style="margin:0 0 8px">'
               '<input type="hidden" name="%s" value="1">'
               '<span class="mut">از تاریخ</span>'
               '<input name="from" value="%s" placeholder="1405/01/01" style="width:120px" '
               'inputmode="numeric" autocomplete="off">'
               '<span class="mut">تا تاریخ</span>'
               '<input name="to" value="%s" placeholder="1405/12/29" style="width:120px" '
               'inputmode="numeric" autocomplete="off">'
               '<button class="btn sm">فیلتر تاریخ</button>'
               '%s</form>'
               % ("all" if show_all else "free", esc(sc_from), esc(sc_to),
                  '<a class="btn gray sm" href="%s">حذف فیلتر تاریخ</a>' % esc(tab_free if not show_all else tab_all)))
    cnt = ('<p class="mut" style="margin:0 0 6px">%d تانکر در این فهرست'
           '%s%s</p>' % (len(rows),
                         (" | از %s" % esc(sc_from)) if sc_from else "",
                         (" | تا %s" % esc(sc_to)) if sc_to else ""))
    body = ('<h1>تانکرها</h1>' + tabs + datebar + cnt
            + bulk + tbl
            + ('<div class="actions"><a class="btn" href="/items/new">ثبت تانکر</a>'
               '<a class="btn gray" href="/items/search">جستجوی پیشرفته + خروجی اکسل</a>'
               '<a class="btn gray" href="/items/import">ورود گروهی از اکسل (مشخصات + هزینه‌ها)</a>'
               '<a class="btn gray" href="/items/template.csv">دانلود قالب تانکرها</a>'
               '<a class="btn gray" href="/items/fields">کاتالوگ مشخصات تانکر</a></div>' if can(u, "item") else "")
            )
    return ("html", layout(u, "تانکرها", body, "/items", c.query.get("msg")))


def item_form(it=None, invoice_id=None):
    it = it or {}
    inv_id = it.get("invoice_id") or invoice_id or ""
    inv_row = q("SELECT * FROM invoices WHERE id=?", (int(inv_id),), one=True) if inv_id else None
    # اگر از داخل یک فاکتور ثبت می‌شود، فاکتور/مشتری/محصول‌کننده دوباره پرسیده نمی‌شود
    pin_invoice = bool(inv_row) and not it.get("id")
    inv_opts = [("", "— بدون فاکتور (ثبت از مرز) —")] + invoice_options()
    fields = []
    if pin_invoice:
        con = q("SELECT * FROM contracts WHERE id=?", (inv_row["contract_id"],), one=True) if inv_row["contract_id"] else None
        fields.append('<div class="f"><label>فاکتور</label>'
                      '<div class="pin">%s — %s</div>'
                      '<input type="hidden" name="invoice_id" value="%d">'
                      '<div class="mut">قرارداد: %s — مشتری و محصول‌کننده از همین فاکتور گرفته می‌شود.</div></div>'
                      % (esc(inv_row["number"]), esc(acc_name(inv_row["producer_account_id"]) or "بدون محصول‌کننده"),
                         inv_row["id"], esc(con["name"] if con else "—")))
    else:
        fields.append(sel("invoice_id", "فاکتور", inv_opts, inv_id,
                          hint="ثبت‌کننده مرز می‌تواند خالی بگذارد؛ بعداً به فاکتور منتقل می‌شود."))
    fields += [
        datef("date", "تاریخ", it.get("date") and J.parse(it["date"])),
        txt("inquiry_no", "شماره استعلام", it.get("inquiry_no", "")),
        txt("waybill_no", "شماره بارنامه", it.get("waybill_no", "")),
        txt("driver_name", "راننده", it.get("driver_name", "")),
        txt("driver_phone", "شماره تماس راننده", it.get("driver_phone", "")),
        txt("plate", "ترانزیت (شماره موتر)", it.get("plate", "")),
        sel("product_id", "نوع بار", [(r["id"], r["name"]) for r in q("SELECT * FROM products WHERE active=1")],
            it.get("product_id"), True),
        sel("port_id", "بندر", [(r["id"], r["name"]) for r in q("SELECT * FROM ports WHERE active=1")],
            it.get("port_id"), True),
        sel("license_id", "جواز محصولی", [("", "—")] + [(r["id"], r["name"]) for r in q("SELECT * FROM licenses")],
            it.get("license_id")),
    ]
    if not inv_row:
        fields += [
            sel("cargo_owner_id", "مالک بار (مشتری)", [("", "—")] + account_options(["customer"]),
                it.get("cargo_owner_id")),
            sel("producer_account_id", "محصول‌کننده", [("", "—")] + account_options(["producer"]),
                it.get("producer_account_id")),
        ]
    fields += [
        num("waybill_weight", "وزن بارنامه (کیلو)", it.get("waybill_weight", 0), True),
        num("product_weight", "وزن محصولی (کیلو)", it.get("product_weight", 0), True,
            hint="25000 کیلو = 25.000 تن"),
        num("liters", "لیتراژ", it.get("liters", 0), hint="خالی = برابر وزن"),
        txt("origin", "مبدا", it.get("origin", "")),
        num("usd_rate", "نرخ ارز روز (افغانی/دالر)", it.get("usd_rate", 0),
            hint="خالی = از جدول نرخ ارز همان روز"),
        chk("use_product_weight", "محاسبه همه هزینه‌ها از روی وزن محصولی (پیش‌فرض)",
            not bool(it.get("charge_on_waybill", 0))),
        txt("note", "شرح", it.get("note", "")),
    ]
    extras = extra_fields_form(it.get("id"))
    if extras:
        fields += ['<div class="f" style="grid-column:1/-1"><label style="color:#0d6b7a">'
                   'مشخصات تکمیلی (کاتالوگ مشخصات)</label>'
                   '<a class="lnk" href="/items/fields" style="margin-inline-start:8px;font-size:11.5px">'
                   'افزودن/ویرایش فیلدها</a></div>'] + extras
    return frm("/items/save", fields, hidden={"id": it.get("id", "")})


def h_item_new(c):
    r = need(c.user, "item")
    if r:
        return r
    inv = q("SELECT * FROM invoices WHERE id=?", (c.gi("invoice_id"),), one=True) if c.query.get("invoice_id") else None
    crumbs = [("تانکرها", "/items")]
    if inv:
        crumbs += [("فاکتورها", "/invoices"), (inv["number"], "/invoices/%d" % inv["id"])]
    crumbs.append(("ثبت تانکر", None))
    return ("html", layout(c.user, "ثبت تانکر", '<h1>ثبت تانکر</h1><div class="card">%s</div>'
                           % item_form(invoice_id=c.query.get("invoice_id")), "/items", crumbs=crumbs))


def h_item_edit(c, iid):
    r = need(c.user, "item")
    if r:
        return r
    it = dict(q("SELECT * FROM items WHERE id=?", (int(iid),), one=True))
    crumbs = [("تانکرها", "/items"), (it.get("waybill_no") or str(iid), "/items/%d" % int(iid)),
              ("ویرایش", None)]
    return ("html", layout(c.user, "ویرایش تانکر", '<h1>ویرایش تانکر</h1><div class="card">%s</div>'
                           % item_form(it), "/items", crumbs=crumbs))


def h_item_save(c):
    r = need(c.user, "item")
    if r:
        return r
    d = J.fmt(c.gj("date"))
    if period_locked(d):
        return lock_error(c, d, "/items")
    inv_id = c.gi("invoice_id") or None
    prod = c.gi("producer_account_id") or None
    cargo = c.gi("cargo_owner_id") or None
    if inv_id:
        # محصول‌کننده و مشتری از فاکتور گرفته می‌شود (نه از فرم)
        row = q("SELECT producer_account_id, contract_id FROM invoices WHERE id=?", (inv_id,), one=True)
        if row:
            prod = prod or row["producer_account_id"]
            if not cargo and row["contract_id"]:
                con = q("SELECT party_account_id FROM contracts WHERE id=?", (row["contract_id"],), one=True)
                cargo = con["party_account_id"] if con else None
    charge_wb = 0 if c.g("use_product_weight") else 1
    cargo_flag = 1
    if c.gi("id"):
        old_it = q("SELECT cargo_is_customer FROM items WHERE id=?", (c.gi("id"),), one=True)
        cargo_flag = int(old_it["cargo_is_customer"] or 0) if old_it else 1
    args = (inv_id, d, c.g("inquiry_no"), c.g("waybill_no"), c.g("driver_name"), c.g("driver_phone"),
            c.g("plate"), c.gi("product_id") or None, c.gi("port_id") or None, c.gi("license_id") or None,
            cargo, prod, c.gf("waybill_weight"), c.gf("product_weight"),
            c.gf("liters"), c.g("origin"), cargo_flag,
            charge_wb, c.gf("usd_rate"), c.g("note"))
    if c.gi("id"):
        old_inv = item_invoice(c.gi("id"))
        ex("""UPDATE items SET invoice_id=?,date=?,inquiry_no=?,waybill_no=?,driver_name=?,driver_phone=?,
              plate=?,product_id=?,port_id=?,license_id=?,cargo_owner_id=?,producer_account_id=?,
              waybill_weight=?,product_weight=?,liters=?,origin=?,cargo_is_customer=?,charge_on_waybill=?,
              usd_rate=?,note=? WHERE id=?""", args + (c.gi("id"),))
        save_extra_fields(c.gi("id"), c.form)
        calc.apply_costs(c.gi("id"))
        recalc_many(old_inv, inv_id)
        return msg_ok(c, "/items/%d" % c.gi("id"), "تانکر ویرایش و هزینه‌ها بازمحاسبه شد.")
    nid = ex("""INSERT INTO items(invoice_id,date,inquiry_no,waybill_no,driver_name,driver_phone,plate,
                product_id,port_id,license_id,cargo_owner_id,producer_account_id,waybill_weight,
                product_weight,liters,origin,cargo_is_customer,charge_on_waybill,usd_rate,note,created_by)
                VALUES(""" + ",".join("?" * 21) + ")", args + (c.user["id"],))
    if not c.gf("liters"):
        ex("UPDATE items SET liters=? WHERE id=?", (c.gf("product_weight"), nid))
    save_extra_fields(nid, c.form)
    calc.apply_costs(nid)
    recalc_many(inv_id)
    return msg_ok(c, "/items/%d" % nid, "تانکر ثبت شد.")


def h_item_view(c, iid):
    u = c.user
    if not u:
        return ("redirect", "/login")
    it = q("SELECT * FROM items WHERE id=?", (int(iid),), one=True)
    if not it:
        return ("html", layout(u, "یافت نشد", '<div class="err">تانکر وجود ندارد.</div>'))
    if u["role"] == "producer" and u["account_id"] and it["producer_account_id"] != u["account_id"]:
        return ("html", layout(u, "دسترسی", '<div class="err">این تانکر مربوط شما نیست.</div>'))
    t = calc.item_totals(it["id"])
    inv = q("SELECT * FROM invoices WHERE id=?", (it["invoice_id"],), one=True) if it["invoice_id"] else None
    crumbs = [("تانکرها", "/items")]
    if inv:
        crumbs += [("فاکتورها", "/invoices"), (inv["number"], "/invoices/%d" % inv["id"])]
    crumbs.append((it["waybill_no"] or str(it["id"]), None))

    deleted = bool((it["deleted_at"] or "").strip())
    dbar = ""
    if deleted:
        dbar = ('<div class="err" style="display:flex;gap:10px;align-items:center;flex-wrap:wrap">'
                '<b>این تانکر در سطل بازیافت است</b> (حذف‌شده در %s توسط %s) — در فهرست تانکرها '
                'و جمع فاکتور حساب نمی‌شود.'
                '<form method="post" action="/items/bulk" style="display:inline">'
                '<input type="hidden" name="ids" value="%d">'
                '<input type="hidden" name="action" value="restore">'
                '<input type="hidden" name="back" value="/items/%d">'
                '<button class="btn sm">بازگرداندن</button></form></div>'
                % (esc(it["deleted_at"]), esc(it["deleted_by"] or "—"), it["id"], it["id"]))
    info = dbar + ('<p class="mut">تاریخ %s | راننده %s | ترانزیت %s | بارنامه %s | فاکتور %s | مبدا %s</p>'
            % (esc(it["date"]), esc(it["driver_name"] or "—"), esc(it["plate"] or "—"),
               esc(it["waybill_no"] or "—"),
               ('<a href="/invoices/%d">%s</a>' % (inv["id"], esc(inv["number"])) if inv else "بدون فاکتور"),
               esc(it["origin"] or "—")))
    extras_line = extra_fields_line(it["id"])
    info = info + extras_line
    kpis = '<div class="kpis">' + "".join(
        '<div class="k"><span>%s</span><b>%s</b></div>' % (k, v) for k, v in [
            ("وزن بارنامه (کیلو)", money(it["waybill_weight"])),
            ("وزن محصولی (کیلو)", money(it["product_weight"])),
            ("لیتراژ", money(it["liters"])),
            ("مبنای هزینه", "وزن بارنامه" if it["charge_on_waybill"] else "وزن محصولی (پیش‌فرض)"),
            ("هزینه مشتری (افغانی)", money(t["afn_customer"])),
            ("هزینه مشتری (دالری)", money(t["usd_customer"])),
            ("هزینه محصول‌کننده (افغانی)", money(t["afn_producer"])),
            ("بدهی جنسی", "%s کیلو" % money(t["phys_kg"])),
        ] + ([("نرخ ارز این تانکر", money(t["rate"])),
              ("معادل دالری هزینه‌های افغانی", money(t["usd_equiv"]))]
             if t["rate"] and t["afn_customer_raw"] else [])) + "</div>"

    costs = q("""SELECT ic.*, ct.name, ct.currency, ct.is_auto, ct.rule FROM item_costs ic
                 JOIN cost_types ct ON ct.id=ic.cost_type_id WHERE ic.item_id=? ORDER BY ct.sort, ic.id""",
              (it["id"],))
    _bw = calc.base_weight(it)
    can_edit = can(u, "cost")
    unit_of = {"AFN": "افغانی", "USD": "دالر", "KG": "کیلو"}

    def cost_box(side, title):
        rows = [r for r in costs if r["side"] == side]
        _cnt = [r for r in rows if int(r["in_total"] if "in_total" in r.keys() else 1)]
        tot_afn = sum(float(r["amount_afn"] or 0) for r in _cnt)
        tot_usd = sum(float(r["amount_usd"] or 0) for r in _cnt)
        tot_kg = sum(float(r["qty_kg"] or 0) for r in _cnt
                     if (r["currency"] or "").upper() == "KG")
        parts = []
        for v, uu in ((tot_afn, "افغانی"), (tot_usd, "دالر"), (tot_kg, "کیلو")):
            if abs(v) > 0.0001:
                parts.append("%s %s" % (money(v), uu))
        sumtxt = "جمع: " + " | ".join(parts) if parts else "جمع: 0"
        if not rows:
            return ('<div class="costbox"><h3>%s <span data-live>%s</span></h3>'
                    '<p class="mut" style="padding:9px;margin:0">ردیفی نیست.</p></div>' % (esc(title), sumtxt))
        trs = []
        for r in rows:
            cur = (r["currency"] or "AFN").upper()
            cur = cur if cur in ("AFN", "USD", "KG") else "AFN"
            if (cur == "AFN" and abs(float(r["amount_afn"] or 0)) < 0.0001
                    and abs(float(r["amount_usd"] or 0)) > 0.0001):
                cur = "USD"          # قرارداد «تبدیل به دالر»: مقدار در ستون دالری است
            val = {"AFN": r["amount_afn"], "USD": r["amount_usd"], "KG": r["qty_kg"]}[cur]
            is_pt = r["rule"] in calc.PT_RULES
            pill = "<span class='pill r'>دستی</span>" if r["manual"] else "<span class='pill'>خودکار</span>"
            if not int(r["in_total"] if "in_total" in r.keys() else 1):
                pill += (" <span class='pill' title='در قرارداد فی تن، بدهی مشتری فقط از ضریب فی تن "
                         "حساب می‌شود'>برای اطلاع</span>")
            if is_pt:
                # در ردیف «فی تن» عددِ خانه «ضریب» است: مبلغ = ضریب × وزن ÷ 1000
                amt, coef = calc.per_ton_amount(r, _bw)
                cu = "USD" if r["rule"] == "per_ton_usd" else "AFN"
                if can_edit:
                    cell = ('<input class="num" inputmode="decimal" autocomplete="off" name="coef_%d" '
                            'data-cur="%s" data-w="%s" value="%s" title="ضریب فی تن؛ مبلغ = ضریب × وزن ÷ 1000">'
                            '<span class="mut" style="font-size:11px;display:block">= '
                            '<b data-pt>%s</b> %s</span>'
                            % (r["id"], cu, _bw, ("%g" % round(float(coef or 0), 4)), money(amt),
                               "دالر" if cu == "USD" else "افغانی"))
                else:
                    cell = ('<b>%s</b> <span class="mut" style="font-size:11px">(ضریب %s)</span>'
                            % (money(amt), money(coef)))
                trs.append('<tr><td>%s <span class="mut" style="font-size:10px">ضریب فی تن</span></td>'
                           '<td class="n">%s</td><td style="width:52px">%s</td></tr>'
                           % (esc(r["name"]), cell, pill))
                continue
            if can_edit:
                field = {"AFN": "afn_%d", "USD": "usd_%d", "KG": "kg_%d"}[cur] % r["id"]
                cell = ('<input class="num" inputmode="decimal" autocomplete="off" name="%s" value="%s">'
                        % (field, ("%g" % round(float(val or 0), 3))))
            else:
                cell = '<b>%s</b>' % money(val)
            trs.append('<tr><td>%s <span class="mut" style="font-size:10px">%s</span></td>'
                       '<td class="n">%s</td><td style="width:52px">%s</td></tr>'
                       % (esc(r["name"]), unit_of[cur], cell, pill))
        return ('<div class="costbox"><h3>%s <span data-live>%s</span></h3>'
                '<table class="dense"><thead><tr><th>هزینه</th><th style="text-align:left">مبلغ</th>'
                '<th>وضعیت</th></tr></thead><tbody>%s</tbody></table></div>'
                % (esc(title), sumtxt, "".join(trs)))

    grid = ('<div class="costgrid">%s%s</div>' % (cost_box("customer", "سمت مشتری"),
                                                   cost_box("producer", "سمت محصول‌کننده")))
    if any(not int(r["in_total"] if "in_total" in r.keys() else 1) for r in costs):
        grid += ('<div class="card" style="margin-top:10px"><p class="mut" style="margin:0">'
                 'ردیف‌های «برای اطلاع» در جمع بدهی مشتری حساب نمی‌شوند؛ چون قرارداد این فاکتور '
                 '«فی تن» است و بدهی مشتری از ضریب فی تن ساخته می‌شود. مقدارشان را می‌توانید ببینید '
                 'و ویرایش کنید.</p></div>')

    if inv:
        back = ('<a class="btn gray" href="/invoices/%d">بازگشت به فاکتور %s</a>'
                '<a class="btn" href="/items/new?invoice_id=%d">ثبت تانکر بعدی در این فاکتور</a>'
                % (inv["id"], esc(inv["number"]), inv["id"]))
    else:
        back = '<a class="btn gray" href="/items">بازگشت به تانکرها</a>'
    if can_edit:
        tbl = ('<div class="card"><form id="costform" method="post" action="/items/costs/action">'
               '<input type="hidden" name="item_id" value="%d">%s'
               '<div class="savebar"><button class="btn" name="action" value="save">ذخیره هزینه‌ها</button>'
               '<span class="mut" style="font-size:12px">جمع‌ها با ذخیره، در فاکتور هم به‌روز می‌شود.</span>'
               '</div></form></div>' % (it["id"], grid))
    else:
        tbl = '<div class="card">%s</div>' % grid
    # کلیدهای عملیات، بالای فرم و زیر مجموع‌ها
    if can_edit:
        ACT = "/items/costs/action"
        tools = ('<div class="actions toolbar">%s'
                 '<a class="btn gray sm" href="/items/%d/recalc" title="مقادیر دستی حفظ می‌شود">بازمحاسبه خودکار</a>'
                 '<a class="btn gray sm" href="/items/edit/%d">ویرایش مشخصات تانکر</a>'
                 '<button type="submit" form="costform" formaction="%s" name="action" value="copy" '
                 'class="btn gray sm" title="مقادیر فعلی جدول (حتی ذخیره‌نشده) کپی می‌شود">'
                 'کپی هزینه مشتری به محصول‌کننده</button>'
                 '<button type="submit" form="costform" formaction="%s" name="action" value="zero_customer" '
                 'class="btn red sm" onclick="return confirm(\'همه اقلام سمت مشتری صفر می‌شود. مطمئن هستید؟\')">'
                 'صفر کردن سمت مشتری</button>'
                 '<button type="submit" form="costform" formaction="%s" name="action" value="zero_producer" '
                 'class="btn red sm" onclick="return confirm(\'همه اقلام سمت محصول‌کننده صفر می‌شود. مطمئن هستید؟\')">'
                 'صفر کردن سمت محصول‌کننده</button></div>'
                 % (back, it["id"], it["id"], ACT, ACT, ACT))
    else:
        tools = '<div class="actions">%s</div>' % back
    body = ('<h1>تانکر %s</h1>%s%s%s%s%s'
            % (esc(it["waybill_no"] or it["id"]), info, kpis, tools, tbl,
               item_activity_card(it["id"])))
    return ("html", layout(u, "تانکر", body, "/items", c.query.get("msg"), crumbs=crumbs))


def save_cost_inputs(c, iid):
    """مقادیر فرم هزینه‌ها را ذخیره می‌کند (بدون بازمحاسبه فاکتور)."""
    ids = set()
    for k in list(c.form.keys()):
        for pre in ("afn_", "usd_", "kg_", "coef_"):
            if k.startswith(pre) and k[len(pre):].isdigit():
                ids.add(int(k[len(pre):]))
    for cid in ids:
        cur = q("SELECT * FROM item_costs WHERE id=?", (cid,), one=True)
        if not cur or cur["item_id"] != iid:
            continue
        afn, usd, kg = float(cur["amount_afn"] or 0), float(cur["amount_usd"] or 0), float(cur["qty_kg"] or 0)
        touched = False
        # ردیف «فی تن»: ورودی ضریب است، مبلغ از ضریب × وزن ÷ 1000 ساخته می‌شود
        ck = "coef_%d" % cid
        if ck in c.form:
            rule = q("""SELECT ct.rule FROM item_costs ic JOIN cost_types ct ON ct.id=ic.cost_type_id
                        WHERE ic.id=?""", (cid,), one=True)
            if rule and rule["rule"] in calc.PT_RULES:
                row = q("SELECT * FROM items WHERE id=?", (iid,), one=True)
                coef = c.gf(ck)
                amt = round(coef * calc.base_weight(row) / calc.TON, 2) if row else 0.0
                if rule["rule"] == "per_ton_usd":
                    usd = amt
                else:
                    afn = amt
                ex("UPDATE item_costs SET amount_afn=?,amount_usd=?,qty_kg=?,coef=?,manual=1,"
                   "placeholder=0 WHERE id=?", (afn, usd, kg, coef, cid))
                continue
        for pre, val in (("afn_", afn), ("usd_", usd), ("kg_", kg)):
            key = "%s%d" % (pre, cid)
            if key in c.form:
                new = c.gf(key)
                if abs(new - val) > 0.0001:
                    touched = True
                if pre == "afn_":
                    afn = new
                elif pre == "usd_":
                    usd = new
                else:
                    kg = new
        manual = 1 if (touched or cur["manual"]) else 0
        ph = 0 if touched else int(cur["placeholder"] or 0)
        ex("UPDATE item_costs SET amount_afn=?,amount_usd=?,qty_kg=?,manual=?,placeholder=? WHERE id=?",
           (afn, usd, kg, manual, ph, cid))


def do_zero_side(iid, side):
    ex("UPDATE item_costs SET amount_afn=0, amount_usd=0, qty_kg=0, manual=1, placeholder=0 "
       "WHERE item_id=? AND side=?", (iid, side))


def do_producer_copy(iid):
    """هزینه‌های مشتری به سمت محصول‌کننده کپی می‌شود (مقادیر فعلی جدول)."""
    for row in q("SELECT * FROM item_costs WHERE item_id=? AND side='customer'", (iid,)):
        p = q("SELECT * FROM item_costs WHERE item_id=? AND cost_type_id=? AND side='producer'",
              (iid, row["cost_type_id"]), one=True)
        if p:
            ex("UPDATE item_costs SET amount_afn=?, amount_usd=?, qty_kg=?, manual=1, "
               "placeholder=0 WHERE id=?",
               (row["amount_afn"], row["amount_usd"], row["qty_kg"], p["id"]))
        else:
            ex("""INSERT INTO item_costs(item_id,cost_type_id,side,amount_afn,amount_usd,qty_kg,manual)
                  VALUES(?,?,'producer',?,?,?,1)""",
               (iid, row["cost_type_id"], row["amount_afn"], row["amount_usd"], row["qty_kg"]))


def h_item_costs_save(c):
    r = need(c.user, "cost")
    if r:
        return r
    iid = c.gi("item_id")
    save_cost_inputs(c, iid)
    row = q("SELECT invoice_id FROM items WHERE id=?", (iid,), one=True)
    calc.recalc_invoice(row["invoice_id"] if row else None)
    return msg_ok(c, "/items/%d" % iid, "هزینه‌ها ذخیره شد.")


def h_item_costs_action(c):
    """ذخیره + اجرای یک عملیات (کپی/صفر کردن) روی همان مقادیری که در فرم است."""
    r = need(c.user, "cost")
    if r:
        return r
    iid = c.gi("item_id")
    act = c.g("action") or "save"
    save_cost_inputs(c, iid)
    if act == "copy":
        do_producer_copy(iid)
        msg = "هزینه‌های مشتری (شامل تغییرات ذخیره‌نشده) به سمت محصول‌کننده کپی شد."
    elif act == "zero_customer":
        do_zero_side(iid, "customer")
        msg = "همه اقلام سمت مشتری صفر شد."
    elif act == "zero_producer":
        do_zero_side(iid, "producer")
        msg = "همه اقلام سمت محصول‌کننده صفر شد."
    else:
        msg = "هزینه‌ها ذخیره شد."
    row = q("SELECT invoice_id FROM items WHERE id=?", (iid,), one=True)
    calc.recalc_invoice(row["invoice_id"] if row else None)
    return msg_ok(c, "/items/%d" % iid, msg)


def h_item_recalc(c, iid):
    r = need(c.user, "cost")
    if r:
        return r
    iid = int(iid)
    if c.g("all"):
        ex("DELETE FROM item_costs WHERE item_id=?", (iid,))
        calc.apply_costs(iid)
        return msg_ok(c, "/items/%s" % iid, "همه هزینه‌ها از صفر محاسبه شد.")
    # فقط ردیف‌های خودکار از نو ساخته می‌شوند؛ مقادیر دستی (مثل محصولی) حفظ می‌شود
    calc.apply_costs(iid)
    return msg_ok(c, "/items/%s" % iid, "ردیف‌های خودکار از نو محاسبه شد (مقادیر دستی حفظ شد).")


def h_items_bulk(c):
    """عملیات گروهی تانکرها — با اعتبارسنجی سخت‌گیرانه؛ هیچ ورودی ناقصی باعث تغییر داده نمی‌شود."""
    u = c.user
    if not can(u, "item") and not can(u, "invoice"):
        return need(u, "item")

    # برگشت به همان فهرستی که کاربر در آن بود (برای اینکه نتیجه را ببیند)
    back = (c.g("back") or "").strip()
    if not back.startswith("/") or back.startswith("//"):
        back = "/items"

    ids = [int(x) for x in c.form.get("ids", "").split(",") if x.strip().isdigit()]
    if c.g("all") == "1":
        where, args = [], []
        if c.gi("invoice_id"):
            where.append("invoice_id=?")
            args.append(c.gi("invoice_id"))
        if c.g("free"):
            where.append("invoice_id IS NULL")
        if c.g("trash"):
            where.append("COALESCE(deleted_at,'')<>''")
        else:
            where.append("COALESCE(deleted_at,'')=''")
        for val, op in ((c.g("from"), ">="), (c.g("to"), "<=")):
            if val:
                try:
                    where.append("date %s ?" % op)
                    args.append(J.fmt(J.parse(val)))
                except Exception:
                    pass
        if u["role"] == "producer" and u["account_id"]:
            where.append("producer_account_id=?")
            args.append(u["account_id"])
        ids = [r["id"] for r in q("SELECT id FROM items" + (" WHERE " + " AND ".join(where) if where else ""),
                                  tuple(args))]
    if not ids:
        return msg_ok(c, back, "هیچ تانکری انتخاب نشده بود؛ هیچ تغییری انجام نشد.")
    if (c.g("do") or "") == "export":       # خروجی اکسل تانکرهای انتخاب‌شده
        return ("raw", (XLSX_CT, items_xlsx(ids), "attachment; filename=tankers-selected.xlsx"))

    action = (c.g("action") or "").strip()
    target = c.gi("target") or None

    # ── اعتبارسنجی قبل از هر تغییری ──
    if action not in ("move", "free", "delete", "restore", "purge"):
        return msg_ok(c, back, "نوع عملیات مشخص نشد؛ هیچ تغییری انجام نشد. "
                              "یکی از گزینه‌های «انتقال»، «برداشتن از فاکتور» یا «حذف» را انتخاب کنید.")
    if action == "move":
        if not target:
            return msg_ok(c, back, "فاکتور مقصد انتخاب نشده؛ هیچ تانکری منتقل نشد. "
                                  "اول از آبشاری «فاکتور مقصد» فاکتور را انتخاب کنید "
                                  "(یا «＋ ایجاد فاکتور جدید…» را بزنید).")
        dest = q("SELECT * FROM invoices WHERE id=?", (target,), one=True)
        if not dest:
            return msg_ok(c, back, "فاکتور مقصد پیدا نشد؛ هیچ تانکری منتقل نشد.")
        if dest["closed"]:
            return msg_ok(c, back, "فاکتور مقصد «%s» بسته است؛ اول آن را باز کنید." % dest["number"])
    if action == "purge" and u["role"] != "admin":
        return need(u, "delete")

    # ── اجرا ──
    done = 0
    skipped = 0
    for iid in ids:
        row = q("SELECT * FROM items WHERE id=?", (iid,), one=True)
        if not row:
            skipped += 1
            continue
        trashed = bool((row["deleted_at"] or "").strip()) if "deleted_at" in row.keys() else False
        old_inv = row["invoice_id"]
        if action == "delete":
            if trashed:
                skipped += 1
                continue
            ex("UPDATE items SET deleted_at=?, deleted_by=? WHERE id=?",
               (J.fmt(J.today_j()), u["username"], iid))
            recalc_many(old_inv)
            done += 1
        elif action == "restore":
            if not trashed:
                skipped += 1
                continue
            ex("UPDATE items SET deleted_at='', deleted_by='' WHERE id=?", (iid,))
            recalc_many(old_inv)
            done += 1
        elif action == "purge":
            ex("DELETE FROM item_costs WHERE item_id=?", (iid,))
            ex("DELETE FROM item_field_values WHERE item_id=?", (iid,))
            ex("DELETE FROM items WHERE id=?", (iid,))
            recalc_many(old_inv)
            done += 1
        elif action == "move":
            if old_inv == target:
                skipped += 1
                continue
            ex("UPDATE items SET invoice_id=?, deleted_at='', deleted_by='' WHERE id=?", (target, iid))
            calc.apply_costs(iid)
            recalc_many(old_inv, target)
            done += 1
        elif action == "free":
            if not old_inv:
                skipped += 1
                continue
            ex("UPDATE items SET invoice_id=NULL WHERE id=?", (iid,))
            calc.apply_costs(iid)
            recalc_many(old_inv)
            done += 1

    names = {"move": "منتقل شد", "free": "از فاکتور برداشته شد", "delete": "به سطل بازیافت رفت",
             "restore": "بازگردانده شد", "purge": "برای همیشه حذف شد"}
    msg = "%d تانکر %s." % (done, names[action])
    if skipped:
        msg += " (%d مورد لازم نبود یا در وضعیت دیگری بود.)" % skipped
    if done == 0:
        msg = "هیچ تغییری انجام نشد؛ موارد انتخاب‌شده در وضعیت مناسب این عملیات نبودند."
    if action == "move" and done:
        dest = q("SELECT number FROM invoices WHERE id=?", (target,), one=True)
        msg = "%d تانکر به فاکتور %s منتقل شد." % (done, dest["number"] if dest else target)
    if action == "delete" and done:
        msg += " از فهرست تانکرها → «سطل بازیافت» می‌توانید بازگردانید."
    return msg_ok(c, back, msg)



# ---------------- خروجی اکسل تانکرها + جستجوی پیشرفته ----------------
XLSX_CT = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def item_costs_map(ids):
    """{item_id: {(cost_type_id, side): (afn, usd, kg)}} برای خروجی اکسل."""
    out = {}
    if not ids:
        return out
    ph = ",".join("?" * len(ids))
    for r in q("SELECT * FROM item_costs WHERE item_id IN (%s)" % ph, tuple(ids)):
        out.setdefault(r["item_id"], {})[(r["cost_type_id"], r["side"])] = (
            float(r["amount_afn"] or 0), float(r["amount_usd"] or 0), float(r["qty_kg"] or 0))
    return out


def items_table_data(ids):
    """(ستون‌ها، سطرها) برای اکسل تانکرها — همه مشخصات، کاتالوگ، هزینه‌ها و جمع‌ها."""
    ids = [int(x) for x in ids]
    if not ids:
        ids = [r["id"] for r in q("SELECT id FROM items WHERE COALESCE(deleted_at,'')='' ORDER BY date, id")]
    ph = ",".join("?" * len(ids))
    items = q("SELECT * FROM items WHERE id IN (%s) ORDER BY date, id" % ph, tuple(ids))
    fields = item_field_defs(active_only=False)
    vals = {}
    if fields:
        fph = ",".join("?" * len(fields))
        for r in q("SELECT * FROM item_field_values WHERE field_id IN (%s)" % fph,
                   tuple(d["id"] for d in fields)):
            vals[(r["item_id"], r["field_id"])] = r["value"]
    costs = cost_columns()
    cmap = item_costs_map([it["id"] for it in items])
    cols = (["ردیف", "شماره_بارنامه", "تاریخ", "ترانزیت", "راننده", "شماره_تماس", "مالک_بار",
             "نوع_بار", "بندر", "وزن_بارنامه", "وزن_محصولی", "لیتراژ", "مبدا", "فاکتور", "قرارداد",
             "محصول‌کننده"] + [d["name"] for d in fields] + [name for name, _c, _sd in costs]
            + ["جمع مشتری افغانی", "جمع مشتری دالری", "هزینه محصول‌کننده افغانی",
               "هزینه محصول‌کننده دالری", "بدهی جنسی (کیلو)", "ضریب فی تن دالری",
               "ضریب فی تن افغانی", "وضعیت", "یادداشت"])
    data_rows = []
    for n, it in enumerate(items, start=1):
        t = calc.item_totals(it["id"])
        inv = q("SELECT * FROM invoices WHERE id=?", (it["invoice_id"],), one=True) if it["invoice_id"] else None
        row = [n, it["waybill_no"] or "", it["date"], it["plate"] or "", it["driver_name"] or "",
               it["driver_phone"] or "", acc_name(it["cargo_owner_id"]) or "",
               prod_name(it["product_id"]) or "",
               (q("SELECT name FROM ports WHERE id=?", (it["port_id"],), one=True) or {"name": ""})["name"]
               if it["port_id"] else "",
               float(it["waybill_weight"] or 0), float(it["product_weight"] or 0),
               float(it["liters"] or 0), it["origin"] or "",
               inv["number"] if inv else "", contract_name(inv["contract_id"]) if inv else "",
               acc_name(it["producer_account_id"]) or ""]
        row += [vals.get((it["id"], d["id"]), "") for d in fields]
        cm = cmap.get(it["id"], {})
        for _name, ct, side in costs:
            a, u, kk = cm.get((ct["id"], side), (0.0, 0.0, 0.0))
            cur = (ct["currency"] or "AFN").upper()
            row.append(round(kk if cur == "KG" else (u if cur == "USD" else a), 2))
        row += [round(float(t["afn_customer_raw"] or 0), 2), round(float(t["usd_customer"] or 0), 2),
                round(float(t["afn_producer"] or 0), 2), round(float(t["usd_producer"] or 0), 2),
                round(float(t["phys_kg"] or 0), 3), round(float(t.get("pt_coef_usd") or 0), 4),
                round(float(t.get("pt_coef_afn") or 0), 4),
                ("سطل بازیافت" if (it["deleted_at"] or "").strip() else "عادی"),
                it["note"] or ""]
        data_rows.append(row)
    return cols, data_rows


ITEM_XLSX_WIDTHS = [6, 14, 12, 13, 18, 14, 18, 13, 12, 13, 13, 10, 14, 15, 18, 20]


def write_sheet(ws, cols, rows):
    ws.sheet_view.rightToLeft = True
    ws.append(cols)
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="0D6B7A")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for row in rows:
        ws.append(row)
    for i, w_ in enumerate(ITEM_XLSX_WIDTHS, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w_
    for i in range(len(ITEM_XLSX_WIDTHS) + 1, len(cols) + 1):
        ws.column_dimensions[get_column_letter(i)].width = 16
    ws.freeze_panes = "B2"


def items_xlsx(ids, title="تانکرها"):
    """فایل اکسل تانکرها."""
    cols, rows = items_table_data(ids)
    wb = Workbook()
    ws = wb.active
    ws.title = title[:30]
    write_sheet(ws, cols, rows)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def item_search_filter(c):
    """شرط‌های جستجوی پیشرفته تانکرها از query‌استرینگ."""
    where, args = ["COALESCE(deleted_at,'')=''"], []
    gv = lambda k: (c.query.get(k) or "").strip()

    def like(col, val):
        if val:
            where.append("%s LIKE ?" % col)
            args.append("%" + val + "%")

    like("plate", gv("plate"))
    like("waybill_no", gv("waybill"))
    like("driver_name", gv("driver"))
    like("origin", gv("origin"))
    if gv("owner"):
        where.append("cargo_owner_id IN (SELECT id FROM accounts WHERE name LIKE ?)")
        args.append("%" + gv("owner") + "%")
    if gv("product"):
        where.append("product_id IN (SELECT id FROM products WHERE name LIKE ?)")
        args.append("%" + gv("product") + "%")
    if gv("port"):
        where.append("port_id IN (SELECT id FROM ports WHERE name LIKE ?)")
        args.append("%" + gv("port") + "%")
    if gv("invoice"):
        where.append("invoice_id IN (SELECT id FROM invoices WHERE number LIKE ?)")
        args.append("%" + gv("invoice") + "%")
    if gv("state") == "free":
        where.append("invoice_id IS NULL")
    elif gv("state") == "linked":
        where.append("invoice_id IS NOT NULL")
    if gv("from"):
        try:
            where.append("date>=?")
            args.append(J.fmt(J.parse(gv("from"))))
        except Exception:
            pass
    if gv("to"):
        try:
            where.append("date<=?")
            args.append(J.fmt(J.parse(gv("to"))))
        except Exception:
            pass
    for key, col, op in (("wmin", "product_weight", ">="), ("wmax", "product_weight", "<=")):
        if gv(key):
            try:
                where.append("%s %s ?" % (col, op))
                args.append(float(gv(key).replace(",", "")))
            except ValueError:
                pass
    if gv("fval"):
        if gv("fid"):
            where.append("id IN (SELECT item_id FROM item_field_values WHERE field_id=? AND value LIKE ?)")
            args += [int(gv("fid")), "%" + gv("fval") + "%"]
        else:
            where.append("id IN (SELECT item_id FROM item_field_values WHERE value LIKE ?)")
            args.append("%" + gv("fval") + "%")
    return " AND ".join(where), args


def h_items_xlsx(c):
    """خروجی اکسل: یا تانکرهای انتخاب‌شده (POST ids) یا نتایج جستجو (GET)."""
    u = c.user
    if not u:
        return ("redirect", "/login")
    g = guard_read(u, "item", "تانکرها")
    if g:
        return g
    ids = [int(x) for x in (c.form.get("ids", "") if c.form else "").split(",") if x.strip().isdigit()]
    if ids:
        data = items_xlsx(ids)
        name = "tankers-selected.xlsx"
    else:
        where, args = item_search_filter(c)
        rows = q("SELECT id FROM items WHERE " + where + " ORDER BY date, id", tuple(args))
        data = items_xlsx([r["id"] for r in rows])
        name = "tankers-search.xlsx"
    return ("raw", (XLSX_CT, data, "attachment; filename=%s" % name))


def h_items_search(c):
    u = c.user
    if not u:
        return ("redirect", "/login")
    g = guard_read(u, "item", "تانکرها")
    if g:
        return g
    where, args = item_search_filter(c)
    items = q("SELECT * FROM items WHERE " + where + " ORDER BY date DESC, id DESC LIMIT 500", tuple(args))
    flds = item_field_defs()
    irows = []
    for it in items:
        t = calc.item_totals(it["id"])
        irows.append(dict(
            chk='<input type="checkbox" name="ids" value="%d" form="expx" style="width:auto">' % it["id"],
            link='<a href="/items/%d">%s</a>' % (it["id"], esc(it["waybill_no"] or it["id"])),
            date=it["date"], plate=esc(it["plate"]), driver=esc(it["driver_name"]),
            own=esc(acc_name(it["cargo_owner_id"]) or "—"), prod=esc(prod_name(it["product_id"])),
            w=money(it["product_weight"]),
            inv=esc((q("SELECT number FROM invoices WHERE id=?", (it["invoice_id"],), one=True) or
                     {"number": "—"})["number"] if it["invoice_id"] else "بدون فاکتور"),
            afn=money(t["afn_customer"]), usd=money(t["usd_customer"])))
    qs = urllib.parse.urlencode({k: v for k, v in c.query.items() if k != "msg"})
    fields_opts = ('<option value="">همه مشخصات کاتالوگ</option>' +
                   "".join('<option value="%d"%s>%s</option>'
                           % (d["id"], " selected" if str(d["id"]) == (c.query.get("fid") or "") else "",
                              esc(d["name"])) for d in flds))
    val = lambda k: esc((c.query.get(k) or ""))
    form = ('<div class="card"><form method="get" action="/items/search">'
            '<div class="form-grid">'
            '<div class="f"><label>شماره ترانزیت (پلاک)</label>'
            '<input name="plate" value="%s" autocomplete="off" placeholder="42AB253"></div>'
            '<div class="f"><label>شماره بارنامه</label><input name="waybill" value="%s" autocomplete="off"></div>'
            '<div class="f"><label>راننده</label><input name="driver" value="%s" autocomplete="off"></div>'
            '<div class="f"><label>مالک بار</label><input name="owner" value="%s" autocomplete="off" placeholder="شرکت محمدی"></div>'
            '<div class="f"><label>نوع جنس</label><input name="product" value="%s" autocomplete="off" placeholder="گاز مایع"></div>'
            '<div class="f"><label>بندر</label><input name="port" value="%s" autocomplete="off"></div>'
            '<div class="f"><label>شماره فاکتور</label><input name="invoice" value="%s" autocomplete="off"></div>'
            '<div class="f"><label>وضعیت فاکتور</label><select name="state">'
            '<option value="">همه</option>'
            '<option value="free"%s>بدون فاکتور</option>'
            '<option value="linked"%s>داخل فاکتور</option></select></div>'
            '<div class="f"><label>از تاریخ</label><input name="from" value="%s" placeholder="1405/01/01" inputmode="numeric" autocomplete="off"></div>'
            '<div class="f"><label>تا تاریخ</label><input name="to" value="%s" placeholder="1405/12/29" inputmode="numeric" autocomplete="off"></div>'
            '<div class="f"><label>وزن از (کیلو)</label><input name="wmin" value="%s" inputmode="decimal" autocomplete="off"></div>'
            '<div class="f"><label>وزن تا (کیلو)</label><input name="wmax" value="%s" inputmode="decimal" autocomplete="off"></div>'
            '<div class="f"><label>مشخصه کاتالوگ</label><select name="fid">%s</select></div>'
            '<div class="f"><label>مقدار مشخصه</label><input name="fval" value="%s" autocomplete="off" placeholder="مثلاً شماره جواز محصولی"></div>'
            '</div><div class="actions"><button class="btn">جستجو</button>'
            '<a class="btn gray" href="/items/search">پاک کردن</a></div></form></div>'
            % (val("plate"), val("waybill"), val("driver"), val("owner"), val("product"), val("port"),
               val("invoice"), " selected" if c.query.get("state") == "free" else "",
               " selected" if c.query.get("state") == "linked" else "",
               val("from"), val("to"), val("wmin"), val("wmax"), fields_opts, val("fval")))
    exp = ('<form id="expx" method="post" action="/items/xlsx" class="actions bulkbar">'
           '<button type="button" class="btn gray sm" onclick="return bkCheckAll(\'expx\', true)">انتخاب همه</button>'
           '<button type="button" class="btn gray sm" onclick="return bkCheckAll(\'expx\', false)">هیچ‌کدام</button>'
           '<span class="pill" data-count="expx" data-count-form="expx">هیچ‌کدام انتخاب نشده</span>'
           '<button class="btn">خروجی اکسل انتخاب‌شده‌ها</button>'
           '<a class="btn gray" href="/items/xlsx?%s">اکسل همه نتایج</a></form>' % esc(qs))
    body = ('<h1>جستجوی پیشرفته تانکرها</h1>' + form
            + '<p class="mut" style="margin:8px 0 6px">%d تانکر پیدا شد%s.</p>'
              % (len(items), " (حداکثر ۵۰۰ مورد نمایش داده می‌شود)" if len(items) >= 500 else "")
            + exp
            + rows_to_table(irows, [("chk", "", "", True), ("link", "بارنامه", "", True), ("date", "تاریخ"),
                                    ("plate", "ترانزیت"), ("driver", "راننده"), ("own", "مالک بار"),
                                    ("prod", "نوع بار"), ("w", "وزن محصولی", "num"), ("inv", "فاکتور"),
                                    ("afn", "هزینه مشتری", "num"), ("usd", "دالری", "num")],
                            empty="با این مشخصات تانکری پیدا نشد."))
    return ("html", layout(u, "جستجوی تانکرها", body, "/items",
                           crumbs=[("تانکرها", "/items"), ("جستجوی پیشرفته", None)]))


# ---------------- قراردادها ----------------
def h_contracts(c):
    u = c.user
    if not u:
        return ("redirect", "/login")
    if not (can(u, "masters") or can(u, "invoice")):
        g = guard_read(u, "masters", "قراردادها")
        if g:
            return g
    show_all = bool(c.query.get("all"))
    rows = []
    for r in q("SELECT * FROM contracts" + ("" if show_all else " WHERE closed=0") + " ORDER BY id DESC"):
        bal = contract_balance(r["id"])
        rows.append(dict(name='<a href="/reports/contract?contract_id=%d">%s</a>' % (r["id"], esc(r["name"])),
                         party=esc(acc_name(r["party_account_id"])),
                         ct=esc(CALC_TYPES.get(r["calc_type"], r["calc_type"])),
                         afn=money(bal["afn"]), usd=money(bal["usd"]),
                         st="<span class='pill r'>بسته</span>" if r["closed"] else "<span class='pill g'>باز</span>",
                         act=('<a class="btn sm gray" href="/contracts/edit/%d">ویرایش</a> ' % r["id"]
                              + ('<a class="btn sm gray" href="/contracts/%d/recalc" '
                                 'title="هزینه همه تانکرهای فاکتورهای این قرارداد از نو ساخته می‌شود'
                                 ' (ردیف‌های دستی حفظ می‌شود)" '
                                 'onclick="return confirm(\'هزینه همه تانکرهای فاکتورهای این قرارداد از نو '
                                 'ساخته شود؟ مقادیر دستی حفظ می‌شود.\')">بازمحاسبه</a> ' % r["id"]
                                 if can(u, "masters") else "")
                              + ('<form method="post" action="/contracts/open" style="display:inline">'
                                 '<input type="hidden" name="id" value="%d">'
                                 '<button class="btn sm gray">بازکردن</button></form>' % r["id"]
                                 if r["closed"] else "")
                              + ('<form method="post" action="/contracts/delete" style="display:inline" '
                                 'onsubmit="return confirm(\'این قرارداد حذف شود؟ اگر فاکتور یا سندی داشته باشد، '
                                 'حذف انجام نمی‌شود.\')"><input type="hidden" name="id" value="%d">'
                                 '<button class="btn sm red">حذف</button></form>' % r["id"]))))
    body = ('<h1>قراردادها</h1><div class="tabs"><a href="/accounts">حساب‌ها</a>'
            '<a class="on" href="/contracts">قراردادها</a>'
            '<span class="tabsep"></span><a class="flt %s" href="/contracts">فقط باز</a>'
            '<a class="flt %s" href="/contracts?all=1">همه (با بسته‌شده‌ها)</a></div>'
            % ("on" if not show_all else "", "on" if show_all else "")
            + rows_to_table(rows, [("name", "نام قرارداد", "", True), ("party", "طرف قرارداد"), ("ct", "نوع محاسبه"),
                                   ("afn", "مانده افغانی", "num"), ("usd", "مانده دالری", "num"),
                                   ("st", "وضعیت", "", True), ("act", "", "", True)])
            + ('<div class="actions"><a class="btn" href="/contracts/new">قرارداد جدید</a>'
               '</div>' if can(u, "masters") else ""))
    return ("html", layout(u, "قراردادها", body, "/contracts", c.query.get("msg")))


def contract_balance(cid):
    con = q("SELECT * FROM contracts WHERE id=?", (cid,), one=True)
    if not con:
        return {"afn": 0, "usd": 0}
    inv = q("""SELECT COALESCE(SUM(total_afn_customer),0) afn, COALESCE(SUM(total_usd_customer),0) usd
               FROM invoices WHERE contract_id=?""", (cid,), one=True)
    pay = q("""SELECT COALESCE(SUM(amount_afn),0) afn, COALESCE(SUM(amount_usd),0) usd FROM journal
               WHERE contract_id=? AND credit_account_id=?""", (cid, con["party_account_id"]), one=True)
    return {"afn": inv["afn"] - pay["afn"], "usd": inv["usd"] - pay["usd"]}


def contract_refs(cid):
    checks = [
        ("فاکتور", "SELECT COUNT(*) c FROM invoices WHERE contract_id=?", (cid,)),
        ("سند روزنامه", "SELECT COUNT(*) c FROM journal WHERE contract_id=?", (cid,)),
        ("رسید تیل", "SELECT COUNT(*) c FROM oil_receipts WHERE contract_id=?", (cid,)),
    ]
    out = []
    for label, sql, args in checks:
        n = q(sql, args, one=True)["c"]
        if n:
            out.append((label, n))
    return out


def h_contract_delete(c):
    r = need(c.user, "masters")
    if r:
        return r
    cid = c.gi("id")
    ct = q("SELECT * FROM contracts WHERE id=?", (cid,), one=True)
    if not ct:
        return msg_ok(c, "/contracts", "قرارداد پیدا نشد.")
    refs = contract_refs(cid)
    if refs:
        txt = "، ".join("%s (%d)" % (lb, n) for lb, n in refs)
        return ("html", layout(c.user, "حذف امکان ندارد",
                               '<div class="err">این قرارداد در %s استفاده شده و حذف نمی‌شود؛ '
                               'به‌جای حذف، آن را «ببندید» تا در فهرست‌ها دیده نشود.</div>'
                               '<div class="actions"><a class="btn gray" href="/contracts">بازگشت به قراردادها</a>'
                               '<a class="btn" href="/contracts/edit/%d">بستن قرارداد</a></div>' % (esc(txt), cid)))
    ex("DELETE FROM contracts WHERE id=?", (cid,))
    return msg_ok(c, "/contracts", "قرارداد حذف شد.")


def h_contract_open(c):
    r = need(c.user, "masters")
    if r:
        return r
    ex("UPDATE contracts SET closed=0 WHERE id=?", (c.gi("id"),))
    return msg_ok(c, "/contracts?all=1", "قرارداد باز شد.")


def contract_form(ct=None):
    ct = ct or {}
    return frm("/contracts/save", [
        txt("name", "نام قرارداد", ct.get("name", ""), True),
        sel("party_account_id", "طرف قرارداد", account_options(["customer"]), ct.get("party_account_id"), True),
        sel("calc_type", "نوع محاسبه", list(CALC_TYPES.items()), ct.get("calc_type", "by_cost"), True,
            "1) به اساس هزینه  2) فی تن  3) تبدیل به دالر به نرخ روز"),
        num("cost_per_ton_usd", "هزینه فی تن (دالری)", ct.get("cost_per_ton_usd", 0)),
        num("cost_per_ton_afn", "هزینه فی تن (افغانی)", ct.get("cost_per_ton_afn", 0)),
        num("freight_afn_per_kg", "کرایه افغانی فی کیلو", ct.get("freight_afn_per_kg", 0)),
        num("freight_usd_per_kg", "کرایه دالری فی کیلو", ct.get("freight_usd_per_kg", 0)),
        num("license_comm_per_kg", "کمیسیون جواز فی کیلو", ct.get("license_comm_per_kg", 0)),
        num("barchalan_comm", "کمیسیون بارچالان", ct.get("barchalan_comm", 0)),
        num("sarraf_comm", "کمیسیون صراف (فی 100,000 افغانی)", ct.get("sarraf_comm", 0)),
        num("misc_afn", "متفرقه افغانی", ct.get("misc_afn", 0)),
        num("misc_usd", "متفرقه دالری", ct.get("misc_usd", 0)),
        num("escort", "اسکورت (پیش‌فرض)", ct.get("escort", 0)),
        num("bascule", "باسکول (پیش‌فرض)", ct.get("bascule", 0)),
        txt("note", "شرح", ct.get("note", "")),
        ('<div class="f"><label>در حالت «فی تن» فیصدی جنسی هم حساب شود؟</label>'
         '<label style="display:flex;gap:7px;align-items:center;font-weight:400;color:#1e293b">'
         '<input type="checkbox" name="physical_in_per_ton" value="1"%s style="width:auto"> '
         'بله (اگر خاموش باشد، در فاکتور فقط هزینه فی تن می‌آید)</label></div>'
         % (" checked" if ct.get("physical_in_per_ton", 1) else "")),
        ('<div class="f"><label>فی تن افغانی</label>'
         '<label style="display:flex;gap:7px;align-items:center;font-weight:400;color:#1e293b">'
         '<input type="checkbox" name="pt_afn_to_usd" value="1"%s style="width:auto"> '
         'به دالر به نرخ روز تبدیل شود (بدهی مشتری دالری حساب می‌شود)</label>'
         '<span class="mut" style="font-size:11.5px">اگر خاموش باشد، فی تن افغانی بدهی افغانی مشتری می‌ماند.</span></div>'
         % (" checked" if ct.get("pt_afn_to_usd", 1) else "")),
    ], hidden={"id": ct.get("id", "")})


def h_contract_new(c):
    r = need(c.user, "masters")
    return r or ("html", layout(c.user, "قرارداد جدید", '<h1>قرارداد جدید</h1><div class="card">%s</div>'
                                % contract_form(), "/contracts"))


def h_contract_edit(c, cid):
    r = need(c.user, "masters")
    if r:
        return r
    ct = dict(q("SELECT * FROM contracts WHERE id=?", (int(cid),), one=True))
    bal = contract_balance(ct["id"])
    warn = ""
    if abs(bal["afn"]) > 0.5 or abs(bal["usd"]) > 0.5:
        warn = ('<div class="warn">مانده این قرارداد صفر نیست (افغانی %s / دالری %s) — بستن مجاز نیست.</div>'
                % (money(bal["afn"]), money(bal["usd"])))
    body = ('<h1>ویرایش قرارداد</h1>%s<div class="card">%s</div>' % (warn, contract_form(ct))
            + ('<div class="card"><h2>بستن قرارداد</h2><form method="post" action="/contracts/close">'
               '<input type="hidden" name="id" value="%d"><p class="mut">آیا مطمئن هستید؟ قرارداد بسته در '
               'گزارش‌ها نمایش داده نمی‌شود.</p><button class="btn red">بستن قرارداد</button></form></div>' % ct["id"]
               if not ct["closed"] else ""))
    return ("html", layout(c.user, "قرارداد", body, "/contracts"))


def h_contract_save(c):
    r = need(c.user, "masters")
    if r:
        return r
    args = (c.g("name"), c.gi("party_account_id"), c.g("calc_type"), c.gf("cost_per_ton_usd"),
            c.gf("cost_per_ton_afn"), c.gf("freight_afn_per_kg"), c.gf("freight_usd_per_kg"),
            c.gf("license_comm_per_kg"), c.gf("barchalan_comm"), c.gf("sarraf_comm"),
            c.gf("misc_afn"), c.gf("misc_usd"), c.gf("escort"), c.gf("bascule"), c.g("note"),
            1 if c.g("physical_in_per_ton") else 0, 1 if c.g("pt_afn_to_usd") else 0)
    if c.gi("id"):
        ex("""UPDATE contracts SET name=?,party_account_id=?,calc_type=?,cost_per_ton_usd=?,cost_per_ton_afn=?,
              freight_afn_per_kg=?,freight_usd_per_kg=?,license_comm_per_kg=?,barchalan_comm=?,sarraf_comm=?,
              misc_afn=?,misc_usd=?,escort=?,bascule=?,note=?,physical_in_per_ton=?,
              pt_afn_to_usd=? WHERE id=?""",
           args + (c.gi("id"),))
        n = recalc_contract_items(c.gi("id"))
        return msg_ok(c, "/contracts",
                      "قرارداد ذخیره شد و هزینه %d تانکر آن از نو محاسبه شد." % n)
    else:
        ex("""INSERT INTO contracts(name,party_account_id,calc_type,cost_per_ton_usd,cost_per_ton_afn,
              freight_afn_per_kg,freight_usd_per_kg,license_comm_per_kg,barchalan_comm,sarraf_comm,
              misc_afn,misc_usd,escort,bascule,note,physical_in_per_ton,pt_afn_to_usd) VALUES(""" + ",".join("?" * 17) + ")", args)
    return msg_ok(c, "/contracts", "قرارداد ذخیره شد.")


def recalc_contract_items(cid, reset_manual=False):
    """همه تانکرهای فاکتورهای یک قرارداد را از نو محاسبه می‌کند."""
    n = 0
    for it in q("""SELECT i.id FROM items i JOIN invoices v ON v.id=i.invoice_id
                  WHERE v.contract_id=?""", (cid,)):
        if reset_manual:
            ex("DELETE FROM item_costs WHERE item_id=?", (it["id"],))
        calc.apply_costs(it["id"])
        n += 1
    for v in q("SELECT id FROM invoices WHERE contract_id=?", (cid,)):
        calc.recalc_invoice(v["id"])
    return n


def h_contract_recalc(c, cid):
    r = need(c.user, "masters")
    if r:
        return r
    n = recalc_contract_items(int(cid), reset_manual=bool(c.query.get("reset")))
    return msg_ok(c, "/contracts",
                  "هزینه %d تانکر این قرارداد بازمحاسبه شد%s."
                  % (n, " (مقادیر دستی هم از نو ساخته شد)" if c.query.get("reset") else
                     " (ردیف‌های دستی حفظ شد)"))


def h_contract_close(c):
    r = need(c.user, "masters")
    if r:
        return r
    bal = contract_balance(c.gi("id"))
    if abs(bal["afn"]) > 0.5 or abs(bal["usd"]) > 0.5:
        return ("html", layout(c.user, "خطا", '<div class="err">مانده قرارداد صفر نیست؛ بستن مجاز نیست.</div>'))
    ex("UPDATE contracts SET closed=1 WHERE id=?", (c.gi("id"),))
    return msg_ok(c, "/contracts", "قرارداد بسته شد.")


# ---------------- روزنامه ----------------
def journal_filters(c):
    """فیلترهای روزنامه: بازه تاریخ (پیش‌فرض امروز) و جستجوی متن."""
    u_all = c.query.get("all") == "1" or c.query.get("from") == "" and c.query.get("to") == ""
    fr = (c.query.get("from") or "").strip()
    to = (c.query.get("to") or "").strip()
    qtxt = (c.query.get("q") or "").strip()
    if not fr and not to and not c.query.get("all") and not qtxt:
        fr = to = J.fmt(J.today_j())          # پیش‌فرض: فقط ردیف‌های امروز
    if fr:
        try:
            fr = J.fmt(J.parse(fr))
        except Exception:
            fr = ""
    if to:
        try:
            to = J.fmt(J.parse(to))
        except Exception:
            to = ""
    return fr, to, qtxt


def journal_rows(fr, to, qtxt, limit=None):
    """ردیف‌های روزنامه با فیلتر تاریخ و جستجو (شرح/طرف حساب/قرارداد/فاکتور)."""
    sql, args, where = "SELECT * FROM journal", [], []
    if fr:
        where.append("date>=?")
        args.append(fr)
    if to:
        where.append("date<=?")
        args.append(to)
    if qtxt:
        where.append("""(note LIKE ? OR contract_id IN (SELECT id FROM contracts WHERE name LIKE ?)
                        OR invoice_id IN (SELECT id FROM invoices WHERE number LIKE ?)
                        OR debit_account_id IN (SELECT id FROM accounts WHERE name LIKE ?)
                        OR credit_account_id IN (SELECT id FROM accounts WHERE name LIKE ?))""")
        args += ["%%%s%%" % qtxt] * 5
    if where:
        sql += " WHERE " + " AND ".join(where)
    sql += " ORDER BY date DESC, id DESC" + (" LIMIT %d" % limit if limit else "")
    return q(sql, tuple(args))


def h_journal(c):
    u = c.user
    if not u:
        return ("redirect", "/login")
    g = guard_read(u, "journal", "روزنامه")
    if g:
        return g
    fr, to, qtxt = journal_filters(c)
    data = journal_rows(fr, to, qtxt, limit=2000)
    rows = []
    edit_ok = can(u, "journal")
    for r in data:
        act = ""
        if edit_ok:
            act = ('<a class="btn sm gray" href="/journal/edit/%d">ویرایش</a> '
                   '<form method="post" action="/journal/delete" style="display:inline" '
                   'onsubmit="return confirm(\'این ردیف روزنامه حذف شود؟\')">'
                   '<input type="hidden" name="id" value="%d">'
                   '<input type="hidden" name="back" value="/journal">'
                   '<button class="btn sm red">حذف</button></form>' % (r["id"], r["id"]))
        rows.append(dict(date=r["date"], note=esc(r["note"] or ""),
                         dr=esc(acc_name(r["debit_account_id"])), cr=esc(acc_name(r["credit_account_id"])),
                         afn=money(r["amount_afn"]), usd=money(r["amount_usd"]),
                         con=esc(contract_name(r["contract_id"])),
                         inv=esc(q("SELECT number FROM invoices WHERE id=?", (r["invoice_id"],), one=True)["number"]
                                 if r["invoice_id"] else "—"), act=act))
    tot_a = sum(float(r["amount_afn"] or 0) for r in data)
    tot_u = sum(float(r["amount_usd"] or 0) for r in data)
    qs_x = urllib.parse.urlencode({"from": fr, "to": to, "q": qtxt})
    fbar = ('<form method="get" class="actions" style="margin:0 0 8px">'
            '<span class="mut">از تاریخ</span>'
            '<input name="from" value="%s" placeholder="1405/01/01" style="width:115px" inputmode="numeric" autocomplete="off">'
            '<span class="mut">تا تاریخ</span>'
            '<input name="to" value="%s" placeholder="1405/12/29" style="width:115px" inputmode="numeric" autocomplete="off">'
            '<input name="q" value="%s" placeholder="جستجو در شرح یا طرف حساب…" style="width:210px" autocomplete="off">'
            '<button class="btn sm">نمایش</button>'
            '<a class="btn gray sm" href="/journal?all=1">بدون محدودیت تاریخ</a>'
            '<a class="btn gray sm" href="/journal">امروز</a></form>'
            % (esc(fr), esc(to), esc(qtxt)))
    body = ('<h1>روزنامه</h1>'
            '<p class="mut" style="margin:0 0 8px">پیش‌فرض: فقط ردیف‌های امروز (%s). با بازه تاریخ یا جستجو '
            'می‌توانید ردیف‌های بیشتری ببینید.</p>' % esc(J.fmt(J.today_j()))
            + fbar
            + ('<p class="mut" style="margin:0 0 6px">%d ردیف | مجموع افغانی: <b>%s</b> | مجموع دالری: <b>%s</b></p>'
               % (len(data), money(tot_a), money(tot_u)))
            + rows_to_table(rows, [("date", "تاریخ"), ("note", "شرح"), ("dr", "بدهکار"), ("cr", "بستانکار"),
                                   ("afn", "مبلغ افغانی", "num"), ("usd", "مبلغ دالری", "num"),
                                   ("con", "قرارداد"), ("inv", "فاکتور"), ("act", "", "", True)],
                           empty="در این بازه ردیفی ثبت نشده است.")
            + ('<div class="actions"><a class="btn" href="/journal/new">ثبت ردیف جدید</a>'
               '<a class="btn gray" href="/journal/xlsx?%s">خروجی اکسل همین فهرست</a>'
               '<a class="btn gray" href="/journal/import">ورود گروهی از اکسل</a>'
               '<a class="btn gray" href="/journal/template.xlsx">قالب اکسل روزنامه</a></div>'
               % esc(qs_x) if can(u, "journal") else ""))
    return ("html", layout(u, "روزنامه", body, "/journal", c.query.get("msg")))


def h_journal_xlsx(c):
    """خروجی اکسل روزنامه — همان بازه/جستجویی که انتخاب شده است."""
    u = c.user
    if not u:
        return ("redirect", "/login")
    g = guard_read(u, "journal", "روزنامه")
    if g:
        return g
    fr, to, qtxt = journal_filters(c)
    data = journal_rows(fr, to, qtxt)
    cols = ["تاریخ", "شرح", "حساب بدهکار", "حساب بستانکار", "مبلغ افغانی", "مبلغ دالری",
            "قرارداد", "فاکتور"]
    wb = Workbook()
    ws = wb.active
    ws.title = "روزنامه"
    ws.sheet_view.rightToLeft = True
    ws.append(cols)
    for cell in ws[1]:
        cell.font = Font(bold=True)
    for r in data:
        ws.append([r["date"], r["note"] or "", acc_name(r["debit_account_id"]),
                   acc_name(r["credit_account_id"]), float(r["amount_afn"] or 0),
                   float(r["amount_usd"] or 0), contract_name(r["contract_id"]),
                   (q("SELECT number FROM invoices WHERE id=?", (r["invoice_id"],), one=True)["number"]
                    if r["invoice_id"] else "")])
    for i, w_ in enumerate([12, 34, 22, 22, 15, 15, 22, 14], start=1):
        ws.column_dimensions[get_column_letter(i)].width = w_
    buf = io.BytesIO()
    wb.save(buf)
    name = "journal-%s.xlsx" % (fr or "all").replace("/", "-")
    return ("raw", ("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    buf.getvalue(), "attachment; filename=%s" % name))


def journal_related(deb, cred):
    """قراردادها و فاکتورهای مربوط به دو حساب انتخاب‌شده (بدهکار/بستانکار)."""
    ids = [x for x in (deb, cred) if x]
    if not ids:
        return [], []
    ph = ",".join("?" * len(ids))
    # قراردادهایی که طرف قرارداد یکی از این دو حساب است
    cons = {r["id"]: r["name"] for r in q(
        "SELECT id,name FROM contracts WHERE closed=0 AND party_account_id IN (%s) ORDER BY name" % ph,
        tuple(ids))}
    # فاکتورهایی که محصول‌کننده‌شان یکی از این دو حساب است یا قراردادشان مربوط است
    inv_sql = ("SELECT v.id, v.number, v.contract_id, c.name cname FROM invoices v "
               "LEFT JOIN contracts c ON c.id=v.contract_id WHERE v.closed=0 AND (v.producer_account_id IN (%s)"
               " OR c.party_account_id IN (%s)) ORDER BY v.id DESC LIMIT 300" % (ph, ph))
    invs = q(inv_sql, tuple(ids) + tuple(ids))
    for r in invs:                      # قرارداد فاکتورهای مربوط هم به فهرست قرارداد اضافه شود
        if r["contract_id"] and r["cname"]:
            cons.setdefault(r["contract_id"], r["cname"])
    return sorted(cons.items(), key=lambda x: x[1]), [
        (r["id"], r["number"], r["contract_id"]) for r in invs]


def journal_form(row=None):
    """فرم ثبت/ویرایش ردیف روزنامه (با آبشاری‌های جستجوپذیر و فیلترشده)."""
    row = row or {}
    deb = row.get("debit_account_id") or ""
    cred = row.get("credit_account_id") or ""
    con_pairs, inv_pairs = journal_related(deb, cred)
    ready = bool(deb and cred)
    con_opts = [("", "—")] + [(i, n) for i, n in con_pairs]
    inv_opts = [("", "—")] + [(i, n) for i, n, _cid in inv_pairs]
    if row.get("contract_id") and row["contract_id"] not in [i for i, _ in con_opts]:
        con_opts.append((row["contract_id"], contract_name(row["contract_id"])))
    if row.get("invoice_id") and row["invoice_id"] not in [i for i, _ in inv_opts]:
        inv_opts.append((row["invoice_id"],
                         (q("SELECT number FROM invoices WHERE id=?", (row["invoice_id"],), one=True) or
                          {"number": "—"})["number"]))
    lock = "" if ready else " disabled"
    return frm("/journal/save", [
        datef("date", "تاریخ", row.get("date") and J.parse(row["date"])),
        txt("note", "شرح", row.get("note", "")),
        sel("debit_account_id", "حساب بدهکار", account_options(), deb, True, extra='id="j-debit"'),
        sel("credit_account_id", "حساب بستانکار", account_options(), cred, True, extra='id="j-credit"'),
        txt("amount_afn", "مبلغ افغانی", ("%g" % float(row.get("amount_afn") or 0)) if row else "",
            False, "text", "", 'inputmode="decimal"'),
        txt("amount_usd", "مبلغ دالری", ("%g" % float(row.get("amount_usd") or 0)) if row else "",
            False, "text", "", 'inputmode="decimal"'),
        sel("contract_id", "قرارداد", con_opts, row.get("contract_id"), False,
            hint="فقط قراردادهای طرفین همین سند",
            extra='id="j-contract"' + lock),
        sel("invoice_id", "فاکتور", inv_opts, row.get("invoice_id"), False,
            hint="با انتخاب فاکتور، قراردادش خودکار پر می‌شود",
            extra='id="j-invoice"' + lock),
    ], hidden={"id": row.get("id", "")})


JOURNAL_JS = """
<script>
(function () {
  var deb = document.getElementById('j-debit'), cred = document.getElementById('j-credit');
  var con = document.getElementById('j-contract'), inv = document.getElementById('j-invoice');
  if (!deb || !cred || !con || !inv) return;

  function fill(sel, items) {
    var cur = sel.value;
    sel.innerHTML = '<option value="">—</option>';
    items.forEach(function (it) {
      var o = document.createElement('option');
      o.value = it[0]; o.textContent = it[1];
      if (it[2] !== undefined) o.setAttribute('data-contract', it[2] || '');
      sel.appendChild(o);
    });
    sel.value = items.some(function (i) { return String(i[0]) === String(cur); }) ? cur : '';
    if (window.bkRefreshSelect) window.bkRefreshSelect(sel);
  }

  function lock(on) {
    con.disabled = on; inv.disabled = on;
    if (window.bkRefreshSelect) { window.bkRefreshSelect(con); window.bkRefreshSelect(inv); }
  }

  function refresh() {
    var a = deb.value, b = cred.value;
    if (!a || !b || a === b) { fill(con, []); fill(inv, []); lock(true); return; }
    fetch('/api/journal/opts?debit=' + encodeURIComponent(a) + '&credit=' + encodeURIComponent(b))
      .then(function (r) { return r.json(); })
      .then(function (d) {
        fill(con, d.contracts || []);
        fill(inv, d.invoices || []);
        lock(false);
      })
      .catch(function () { lock(false); });
  }

  function pickContract() {
    var o = inv.options[inv.selectedIndex];
    if (!o || !o.value) return;
    var cid = o.getAttribute('data-contract');
    if (cid) { con.value = cid; if (window.bkRefreshSelect) window.bkRefreshSelect(con); }
  }

  deb.addEventListener('change', refresh);
  cred.addEventListener('change', refresh);
  inv.addEventListener('change', pickContract);
  if (!con.disabled) refresh();
})();
</script>
"""


def h_journal_new(c):
    r = need(c.user, "journal")
    if r:
        return r
    body = '<h1>ثبت ردیف روزنامه</h1><div class="card">%s</div>' % journal_form()
    return ("html", layout(c.user, "روزنامه جدید", body + JOURNAL_JS, "/journal"))


def h_journal_edit(c, jid):
    r = need(c.user, "journal")
    if r:
        return r
    row = q("SELECT * FROM journal WHERE id=?", (int(jid),), one=True)
    if not row:
        return msg_ok(c, "/journal", "این ردیف روزنامه پیدا نشد.")
    body = ('<h1>ویرایش ردیف روزنامه</h1>'
            '<p class="mut">اگر فاکتور را عوض کنید، قرارداد هم از فاکتور گرفته می‌شود.</p>'
            '<div class="card">%s</div>' % journal_form(dict(row)))
    return ("html", layout(c.user, "ویرایش روزنامه", body + JOURNAL_JS, "/journal",
                           crumbs=[("روزنامه", "/journal"), ("ویرایش", None)]))


def h_journal_delete(c):
    r = need(c.user, "journal")
    if r:
        return r
    jid = c.gi("id")
    back = c.g("back") or "/journal"
    if not back.startswith("/") or back.startswith("//"):
        back = "/journal"
    row = q("SELECT * FROM journal WHERE id=?", (jid,), one=True)
    if not row:
        return msg_ok(c, back, "ردیف پیدا نشد.")
    ex("DELETE FROM journal WHERE id=?", (jid,))
    return msg_ok(c, back, "ردیف روزنامه حذف شد.")


def h_api_journal_opts(c):
    if not c.user:
        return ("json", {"contracts": [], "invoices": []})
    deb, cred = c.gi("debit"), c.gi("credit")
    con_pairs, inv_pairs = journal_related(deb, cred)
    return ("json", {"contracts": [[i, n] for i, n in con_pairs],
                     "invoices": [[i, n, cid] for i, n, cid in inv_pairs]})


def h_journal_save(c):
    r = need(c.user, "journal")
    if r:
        return r
    d = J.fmt(c.gj("date"))
    if period_locked(d):
        return lock_error(c, d, "/journal")
    if not c.gi("debit_account_id") or not c.gi("credit_account_id"):
        return msg_ok(c, "/journal/new", "حساب بدهکار و بستانکار را انتخاب کنید؛ ثبت نشد.")
    if c.gi("debit_account_id") == c.gi("credit_account_id"):
        return ("html", layout(c.user, "خطا", '<div class="err">حساب بدهکار و بستانکار نباید یکی باشد.</div>'))
    inv_id = c.gi("invoice_id") or None
    con_id = c.gi("contract_id") or None
    if inv_id:      # قرارداد همیشه از فاکتور گرفته می‌شود (فاکتور زیرمجموعه قرارداد است)
        inv_row = q("SELECT contract_id FROM invoices WHERE id=?", (inv_id,), one=True)
        if inv_row and inv_row["contract_id"]:
            con_id = inv_row["contract_id"]
    if c.gi("id"):
        if not q("SELECT id FROM journal WHERE id=?", (c.gi("id"),), one=True):
            return msg_ok(c, "/journal", "این ردیف پیدا نشد؛ تغییری ذخیره نشد.")
        ex("""UPDATE journal SET date=?,note=?,debit_account_id=?,credit_account_id=?,amount_afn=?,
              amount_usd=?,contract_id=?,invoice_id=? WHERE id=?""",
           (d, c.g("note"), c.gi("debit_account_id"), c.gi("credit_account_id"),
            c.gf("amount_afn"), c.gf("amount_usd"), con_id, inv_id, c.gi("id")))
        return msg_ok(c, "/journal", "ردیف روزنامه ویرایش شد.")
    ex("""INSERT INTO journal(date,note,debit_account_id,credit_account_id,amount_afn,amount_usd,
          contract_id,invoice_id,created_by) VALUES(?,?,?,?,?,?,?,?,?)""",
       (d, c.g("note"), c.gi("debit_account_id"), c.gi("credit_account_id"),
        c.gf("amount_afn"), c.gf("amount_usd"), con_id, inv_id, c.user["id"]))
    return msg_ok(c, "/journal", "ردیف روزنامه ثبت شد.")


# ---------------- رسیدات جنسی ----------------
def h_oil(c):
    u = c.user
    if not u:
        return ("redirect", "/login")
    g = guard_read(u, "oil", "رسیدات جنسی")
    if g:
        return g
    rows = [dict(date=r["date"], note=esc(r["note"] or ""), dr=esc(acc_name(r["debit_account_id"])),
                 cr=esc(acc_name(r["credit_account_id"])), kg=money(r["qty_kg"]),
                 con=esc(contract_name(r["contract_id"])))
            for r in q("SELECT * FROM oil_receipts ORDER BY date DESC, id DESC LIMIT 300")]
    body = ('<h1>رسیدات فیصدی مواد نفت (جنسی)</h1><p class="mut">بستانکار = حسابی که جنس می‌دهد '
            '(مشتری)؛ بدهکار = حسابی که جنس می‌گیرد.</p>'
            + rows_to_table(rows, [("date", "تاریخ"), ("note", "شرح"), ("dr", "بدهکار"), ("cr", "بستانکار"),
                                   ("kg", "مقدار تحویل‌شده (کیلو)", "num"), ("con", "قرارداد")])
            + ('<div class="card"><h2>ثبت رسید جنسی</h2>' + frm("/oil/save", [
                datef("date", "تاریخ"), txt("note", "شرح"),
                sel("debit_account_id", "حساب بدهکار (گیرنده جنس)", account_options(), req=True),
                sel("credit_account_id", "حساب بستانکار (دهنده جنس)", account_options(), req=True),
                num("qty_kg", "مقدار تحویل‌شده (کیلو)"),
                sel("contract_id", "قرارداد", [("", "—")] + [(x["id"], x["name"]) for x in
                                                             q("SELECT id,name FROM contracts ORDER BY name")]),
                sel("invoice_id", "فاکتور", [("", "—")] + [(x["id"], x["number"]) for x in
                                                           q("SELECT id,number FROM invoices ORDER BY id DESC LIMIT 200")]),
            ], "ثبت رسید") + "</div>" if can(u, "oil") else ""))
    return ("html", layout(u, "رسیدات جنسی", body, "/oil", c.query.get("msg")))


def h_oil_save(c):
    r = need(c.user, "oil")
    if r:
        return r
    ex("""INSERT INTO oil_receipts(date,note,debit_account_id,credit_account_id,qty_kg,contract_id,invoice_id,created_by)
          VALUES(?,?,?,?,?,?,?,?)""",
       (J.fmt(c.gj("date")), c.g("note"), c.gi("debit_account_id"), c.gi("credit_account_id"),
        c.gf("qty_kg"), c.gi("contract_id") or None, c.gi("invoice_id") or None, c.user["id"]))
    return msg_ok(c, "/oil", "رسید جنسی ثبت شد.")


# ---------------- نرخ ارز ----------------
def h_rates(c):
    u = c.user
    if not u:
        return ("redirect", "/login")
    rows = [dict(date=r["date"], rate=money(r["usd_afn"])) for r in
            q("SELECT * FROM exchange_rates ORDER BY date DESC LIMIT 100")]
    body = ('<h1>نرخ ارز روز</h1>' + rows_to_table(rows, [("date", "تاریخ"), ("rate", "افغانی به ازای 1 دالر", "num")])
            + ('<div class="card"><h2>ثبت/ویرایش نرخ</h2>'
               + frm("/rates/save", [datef("date", "تاریخ"), num("usd_afn", "نرخ (افغانی)")], "ثبت نرخ") + "</div>"
               if can(u, "invoice") else ""))
    return ("html", layout(u, "نرخ ارز", body, "/rates", c.query.get("msg")))


def h_rates_save(c):
    r = need(c.user, "invoice")
    if r:
        return r
    ex("INSERT OR REPLACE INTO exchange_rates(date,usd_afn) VALUES(?,?)",
       (J.fmt(c.gj("date")), c.gf("usd_afn")))
    return msg_ok(c, "/rates", "نرخ ثبت شد.")


# ---------------- گزارش‌ها ----------------
def h_reports(c):
    u = c.user
    if not u:
        return ("redirect", "/login")
    g = guard_read(u, "report", "گزارش‌ها")
    if g:
        return g
    cards = [
        ("/reports/contract", "گزارش مالی هر قرارداد", "فاکتورها به عنوان بدهی + دریافتی‌ها، با مانده"),
        ("/reports/account", "گزارش مالی هر حساب", "گردش حساب مشتری/صرافی/محصول‌کننده"),
        ("/reports/oil", "بدهی جنسی (فیصدی مواد نفت)", "جنسی بدهکار منهای رسیدات"),
        ("/reports/oil/statement", "صورت‌حساب جنسی هر مشتری", "بدهی هر فاکتور + رسیدهای جنسی، با مانده"),
        ("/reports/balances", "مانده همه حساب‌ها", "به تفکیک مشتری، صرافی، اشخاص"),
        ("/reports/profit", "مفاد و ضرر ماهانه / سال مالی", "درآمد مشتری منهای هزینه محصول‌کننده"),
        ("/reports/bilanse", "بیلانس (دارایی و بدهی)", "مانده حساب‌ها در دو طرف + مفاد دوره"),
        ("/reports/compare", "مقایسه دو دوره", "دو ماه یا دو سال مالی کنار هم با تفاوت و درصد"),
    ]
    body = '<h1>گزارش‌ها</h1><div class="grid">' + "".join(
        '<a class="kpi" href="%s" style="text-decoration:none;color:inherit"><b style="font-size:15px">%s</b>'
        '<span class="mut">%s</span></a>' % (p, esc(t), esc(d)) for p, t, d in cards) + "</div>"
    return ("html", layout(u, "گزارش‌ها", body, "/reports"))


def invoice_desc(rid):
    """شرح فاکتور برای گزارش‌ها: شماره + تعداد تانکر + تناژ + نوع جنس."""
    inv = q("SELECT * FROM invoices WHERE id=?", (rid,), one=True)
    if not inv:
        return "—"
    agg = q("""SELECT COUNT(*) c, COALESCE(SUM(product_weight),0) k FROM items
               WHERE invoice_id=? AND COALESCE(deleted_at,'')=''""", (rid,), one=True)
    prods = [r["name"] for r in q(
        """SELECT DISTINCT p.name FROM items i JOIN products p ON p.id=i.product_id
           WHERE i.invoice_id=? AND COALESCE(i.deleted_at,'')=''""", (rid,))]
    return ('فاکتور %s <span class="mut" style="font-size:11.5px">— %s تانکر، %s کیلو%s</span>'
            % (esc(inv["number"]), money(agg["c"]), money(agg["k"]),
               ("، " + "، ".join(esc(p) for p in prods)) if prods else ""))


def rep_date_window(c):
    """بازه تاریخ گزارش‌ها: (از، تا، متن فیلتر)."""
    fr = (c.query.get("from") or "").strip()
    to = (c.query.get("to") or "").strip()
    try:
        fr = J.fmt(J.parse(fr)) if fr else ""
    except Exception:
        fr = ""
    try:
        to = J.fmt(J.parse(to)) if to else ""
    except Exception:
        to = ""
    return fr, to, (fr or to)


def rep_date_bar(c, extra_hidden=""):
    fr = (c.query.get("from") or "").strip()
    to = (c.query.get("to") or "").strip()
    keep = "".join('<input type="hidden" name="%s" value="%s">'
                   % (k, esc(v)) for k, v in c.query.items() if k not in ("from", "to", "msg", "xlsx", "print"))
    return ('<form method="get" class="actions" style="margin:0 0 8px">%s%s'
            '<span class="mut">از تاریخ</span>'
            '<input name="from" value="%s" placeholder="1405/01/01" style="width:115px" inputmode="numeric" autocomplete="off">'
            '<span class="mut">تا تاریخ</span>'
            '<input name="to" value="%s" placeholder="1405/12/29" style="width:115px" inputmode="numeric" autocomplete="off">'
            '<button class="btn sm">اعمال تاریخ</button>'
            '<span class="mut" style="font-size:11.5px">خالی = بدون محدودیت تاریخ</span></form>'
            % (keep, extra_hidden, esc(fr), esc(to)))


def h_rep_contract(c):
    u = c.user
    if not u:
        return ("redirect", "/login")
    g = guard_read(u, "report", "گزارش‌ها")
    if g:
        return g
    opts = [(r["id"], r["name"]) for r in q("SELECT id,name FROM contracts ORDER BY name")]
    cid = c.gi("contract_id") or (opts[0][0] if opts else 0)
    con = q("SELECT * FROM contracts WHERE id=?", (cid,), one=True)
    if not con:
        return ("html", layout(u, "گزارش قرارداد", '<div class="err">قراردادی موجود نیست.</div>'))
    party = con["party_account_id"]
    r_from, r_to, has_win = rep_date_window(c)
    rows = []
    for r in q("SELECT * FROM invoices WHERE contract_id=? ORDER BY date", (cid,)):
        if has_win and not (r_from <= r["date"] <= r_to if r_from and r_to else
                           (r["date"] >= r_from if r_from else r["date"] <= r_to)):
            continue
        rows.append((J.key(J.parse(r["date"])), r["date"],
                     invoice_desc(r["id"]), acc_name(party),
                     r["total_afn_customer"], r["total_usd_customer"], 0, 0))
    for r in q("SELECT * FROM journal WHERE contract_id=?", (cid,)):
        if has_win and not (r_from <= r["date"] <= r_to if r_from and r_to else
                           (r["date"] >= r_from if r_from else r["date"] <= r_to)):
            continue
        if r["credit_account_id"] == party:
            rows.append((J.key(J.parse(r["date"])), r["date"], 'دریافتی: %s' % esc(r["note"] or ""),
                         acc_name(r["debit_account_id"]), 0, 0, r["amount_afn"], r["amount_usd"]))
    rows.sort(key=lambda x: x[0])
    out, bal_a, bal_u, tot_d_a, tot_d_u, tot_c_a, tot_c_u = [], 0, 0, 0, 0, 0, 0
    for _, d, t, party_name, da, du, ca, cu in rows:
        bal_a += da - ca
        bal_u += du - cu
        tot_d_a += da
        tot_d_u += du
        tot_c_a += ca
        tot_c_u += cu
        out.append(dict(date=d, t=t, p=esc(party_name), da=money(da), du=money(du), ca=money(ca), cu=money(cu),
                        bal="%s / %s" % (money(bal_a), money(bal_u))))
    body = ('<h1>گزارش مالی قرارداد «%s»</h1>'
            '<div class="card"><form method="get" class="actions">'
            '<select name="contract_id" style="width:auto">%s</select>'
            '<button class="btn">نمایش</button>'
            '<a class="btn gray" href="/invoices/new">فاکتور جدید</a></form></div>'
            % (esc(con["name"]),
               "".join('<option value="%d"%s>%s</option>' % (i, " selected" if i == cid else "", esc(n))
                       for i, n in opts))
            + rep_date_bar(c)
            + rows_to_table(out, [("date", "تاریخ"), ("t", "شرح", "", True), ("p", "طرف حساب"),
                                  ("da", "بدهکار افغانی", "num"), ("du", "بدهکار دالری", "num"),
                                  ("ca", "بستانکار افغانی", "num"), ("cu", "بستانکار دالری", "num"),
                                  ("bal", "مانده", "num")])
            + '<div class="grid" style="margin-top:14px">'
              '<div class="kpi"><span class="mut">مجموع بدهی افغانی</span><b>%s</b></div>'
              '<div class="kpi"><span class="mut">مجموع دریافتی افغانی</span><b>%s</b></div>'
              '<div class="kpi"><span class="mut">مجموع بدهی دالری</span><b>%s</b></div>'
              '<div class="kpi"><span class="mut">مجموع دریافتی دالری</span><b>%s</b></div>'
              '<div class="kpi" style="border-color:#0d6b7a"><span class="mut">مانده نهایی افغانی</span><b>%s</b></div>'
              '<div class="kpi" style="border-color:#0d6b7a"><span class="mut">مانده نهایی دالری</span><b>%s</b></div>'
              '</div>' % (money(tot_d_a), money(tot_c_a), money(tot_d_u), money(tot_c_u),
                          money(bal_a), money(bal_u)))
    return ("html", layout(u, "گزارش قرارداد", body, "/reports", p=bool(c.query.get("print"))))


def h_rep_account(c):
    u = c.user
    if not u:
        return ("redirect", "/login")
    g = guard_read(u, "report", "گزارش‌ها")
    if g:
        return g
    opts = [(r["id"], r["name"]) for r in q("SELECT id,name FROM accounts ORDER BY type,name")]
    aid = c.gi("account_id") or (opts[0][0] if opts else 0)
    acc = q("SELECT * FROM accounts WHERE id=?", (aid,), one=True)
    if not acc:
        return ("html", layout(u, "گزارش حساب", '<div class="err">حسابی موجود نیست.</div>'))
    r_from, r_to, has_win = rep_date_window(c)

    def in_win(d):
        if not has_win:
            return True
        if r_from and r_to:
            return r_from <= d <= r_to
        return d >= r_from if r_from else d <= r_to

    # هر رویداد: (کلید تاریخ، تاریخ، شرح، بدهکار افغانی، بدهکار دالری، بستانکار افغانی، بستانکار دالری)
    ev = []
    for r in q("""SELECT i.* FROM invoices i JOIN contracts ct ON ct.id=i.contract_id
                  WHERE ct.party_account_id=? ORDER BY i.date""", (aid,)):
        if not in_win(r["date"]):
            continue
        ev.append((J.key(J.parse(r["date"])), r["date"], invoice_desc(r["id"]),
                   float(r["total_afn_customer"] or 0), float(r["total_usd_customer"] or 0), 0.0, 0.0))
    for r in q("SELECT * FROM invoices WHERE producer_account_id=? ORDER BY date", (aid,)):
        if not in_win(r["date"]):
            continue
        ev.append((J.key(J.parse(r["date"])), r["date"],
                   invoice_desc(r["id"]) + ' <span class="pill">محصول‌کننده</span>',
                   0.0, 0.0, float(r["total_afn_producer"] or 0), float(r["total_usd_producer"] or 0)))
    for r in q("SELECT * FROM journal WHERE debit_account_id=? OR credit_account_id=?", (aid, aid)):
        if not in_win(r["date"]):
            continue
        d = r["debit_account_id"] == aid
        note = esc(r["note"] or "")
        if r["invoice_id"]:
            note = "%s — %s" % (note, invoice_desc(r["invoice_id"]))
        a, usd = float(r["amount_afn"] or 0), float(r["amount_usd"] or 0)
        ev.append((J.key(J.parse(r["date"])), r["date"],
                   "%s: %s" % ("بدهکار" if d else "بستانکار", note),
                   a if d else 0.0, usd if d else 0.0, 0.0 if d else a, 0.0 if d else usd))
    ev.sort(key=lambda x: x[0])
    out, bal_a, bal_u = [], 0.0, 0.0
    t_da = t_du = t_ca = t_cu = 0.0
    for _, d, t, da, du, ca, cu in ev:
        bal_a += da - ca
        bal_u += du - cu
        t_da += da; t_du += du; t_ca += ca; t_cu += cu
        out.append(dict(date=d, t=t,
                        da=money(da) if da else "—", du=money(du) if du else "—",
                        ca=money(ca) if ca else "—", cu=money(cu) if cu else "—",
                        bal="%s / %s" % (money(bal_a), money(bal_u))))
    body = (('<h1>گزارش حساب «%s» <span class="pill">%s</span></h1>'
            '<div class="card"><form method="get" class="actions">'
            '<select name="account_id" style="width:auto" onchange="this.form.submit()">%s</select>'
            '<noscript><button class="btn">نمایش</button></noscript>'
            '<span class="mut" style="font-size:11.5px">با انتخاب حساب، گزارش همان لحظه نمایش داده می‌شود.</span>'
            '</form></div>'
            % (esc(acc["name"]), esc(ACC_TYPE.get(acc["type"], acc["type"])),
               "".join('<option value="%d"%s>%s</option>' % (i, " selected" if i == aid else "", esc(n))
                       for i, n in opts)))
            + rep_date_bar(c)
            + rows_to_table(out, [("date", "تاریخ"), ("t", "شرح", "", True),
                                  ("da", "بدهکار افغانی", "num"), ("du", "بدهکار دالری", "num"),
                                  ("ca", "بستانکار افغانی", "num"), ("cu", "بستانکار دالری", "num"),
                                  ("bal", "مانده", "num")],
                            empty="در این بازه گردشی نیست.")
            + '<div class="grid" style="margin-top:14px">'
              '<div class="kpi"><span class="mut">مجموع بدهی افغانی</span><b>%s</b></div>'
              '<div class="kpi"><span class="mut">مجموع دریافتی افغانی</span><b>%s</b></div>'
              '<div class="kpi"><span class="mut">مجموع بدهی دالری</span><b>%s</b></div>'
              '<div class="kpi"><span class="mut">مجموع دریافتی دالری</span><b>%s</b></div>'
              '<div class="kpi" style="border-color:#0d6b7a"><span class="mut">مانده نهایی افغانی</span><b>%s</b></div>'
              '<div class="kpi" style="border-color:#0d6b7a"><span class="mut">مانده نهایی دالری</span><b>%s</b></div>'
              '</div>' % (money(t_da), money(t_ca), money(t_du), money(t_cu), money(bal_a), money(bal_u)))
    return ("html", layout(u, "گزارش حساب", body, "/reports", p=bool(c.query.get("print"))))


def h_rep_oil(c):
    u = c.user
    if not u:
        return ("redirect", "/login")
    g = guard_read(u, "report", "گزارش‌ها")
    if g:
        return g
    rows = []
    for a in q("SELECT * FROM accounts ORDER BY type,name"):
        debit = q("""SELECT COALESCE(SUM(i.total_phys_kg),0) k FROM invoices i
                     JOIN contracts ct ON ct.id=i.contract_id WHERE ct.party_account_id=?""", (a["id"],), one=True)["k"]
        credit = q("""SELECT COALESCE(SUM(qty_kg),0) k FROM oil_receipts WHERE credit_account_id=?""",
                   (a["id"],), one=True)["k"]
        debit2 = q("SELECT COALESCE(SUM(qty_kg),0) k FROM oil_receipts WHERE debit_account_id=?", (a["id"],), one=True)["k"]
        if debit or credit or debit2:
            rows.append(dict(name='<a href="/reports/oil/statement?account_id=%d">%s</a>'
                                  % (a["id"], esc(a["name"])),
                             type=esc(ACC_TYPE.get(a["type"], a["type"])),
                             d=money(debit), c=money(credit), r=money(debit2),
                             bal=money(debit - credit)))
    body = ('<h1>گزارش بدهی جنسی (فیصدی مواد نفت)</h1>'
            '<p class="mut">بدهی جنسی از فاکتورها (وزن × ضریب 60 پول) ساخته می‌شود؛ رسیدات جنسی آن را '
            'کم می‌کند. حساب = مشتری که باید جنس بدهد. برای دیدن ریز هر حساب روی نامش کلیک کنید '
            '(صورت‌حساب جنسی).</p>'
            + rows_to_table(rows, [("name", "حساب"), ("type", "نوع"), ("d", "جنسی بدهکار (کیلو)", "num"),
                                   ("c", "رسید جنسی (کیلو)", "num"), ("r", "جنس گرفته‌شده (کیلو)", "num"),
                                   ("bal", "مانده جنسی (کیلو)", "num")]))
    return ("html", layout(u, "بدهی جنسی", body, "/reports", p=bool(c.query.get("print"))))


def h_rep_oil_statement(c):
    """صورت‌حساب جنسی یک مشتری: بدهی هر فاکتور + رسیدهای جنسی، با مانده."""
    u = c.user
    if not u:
        return ("redirect", "/login")
    g = guard_read(u, "report", "گزارش‌ها")
    if g:
        return g
    opts = [(r["id"], r["name"]) for r in q("SELECT id,name FROM accounts ORDER BY type,name")]
    aid = c.gi("account_id") or (opts[0][0] if opts else 0)
    acc = q("SELECT * FROM accounts WHERE id=?", (aid,), one=True)
    if not acc:
        return ("html", layout(u, "صورت‌حساب جنسی", '<div class="err">حسابی موجود نیست.</div>'))
    sc_from = (c.query.get("from") or "").strip()
    sc_to = (c.query.get("to") or "").strip()
    d_from = J.fmt(J.parse(sc_from)) if sc_from else ""
    d_to = J.fmt(J.parse(sc_to)) if sc_to else ""
    ev = []
    sql = """SELECT i.* FROM invoices i JOIN contracts ct ON ct.id=i.contract_id
             WHERE ct.party_account_id=?"""
    args = [aid]
    if d_from:
        sql += " AND i.date>=?"
        args.append(d_from)
    if d_to:
        sql += " AND i.date<=?"
        args.append(d_to)
    for r in q(sql + " ORDER BY i.date", tuple(args)):
        kg = float(r["total_phys_kg"] or 0)
        if abs(kg) < 0.0001:
            continue
        ev.append((J.key(J.parse(r["date"])), r["date"], "فاکتور", r["number"], "بدهی جنسی", kg))
    sql2 = "SELECT * FROM oil_receipts WHERE (credit_account_id=? OR debit_account_id=?)"
    args2 = [aid, aid]
    if d_from:
        sql2 += " AND date>=?"
        args2.append(d_from)
    if d_to:
        sql2 += " AND date<=?"
        args2.append(d_to)
    for r in q(sql2 + " ORDER BY date", tuple(args2)):
        kg = float(r["qty_kg"] or 0)
        if r["credit_account_id"] == aid:      # جنس داده است ⇒ بستانکار
            ev.append((J.key(J.parse(r["date"])), r["date"], "رسید جنسی", r["note"] or "—",
                       "بستانکار", -kg))
        else:                                  # جنس گرفته است ⇒ بدهکار
            ev.append((J.key(J.parse(r["date"])), r["date"], "جنس گرفته‌شده", r["note"] or "—",
                       "بدهکار", kg))
    ev.sort(key=lambda x: x[0])
    out, bal = [], 0.0
    for _, d, kind, ref, side, kg in ev:
        bal += kg
        out.append(dict(date=d, kind=kind, ref=esc(str(ref)), side=side,
                        d=money(kg) if kg > 0 else "—",
                        c=money(-kg) if kg < 0 else "—",
                        bal=money(bal)))
    body = ('<h1>صورت‌حساب جنسی «%s» <span class="pill">%s</span></h1>'
            '<p class="mut">همه بدهی‌های جنسی بابت فاکتورها و همه رسیدهای جنسی همین حساب، یک‌جا با مانده.</p>'
            '<div class="card"><form method="get" class="actions">'
            '<select name="account_id" style="width:auto" onchange="this.form.submit()">%s</select>'
            '<input name="from" value="%s" placeholder="از 1405/01/01" style="width:130px" autocomplete="off">'
            '<input name="to" value="%s" placeholder="تا 1405/12/29" style="width:130px" autocomplete="off">'
            '<button class="btn">نمایش</button>'
            '<a class="btn gray" href="?account_id=%d">حذف فیلتر تاریخ</a>'
            '<a class="btn gray" href="/reports/oil">فهرست همه حساب‌ها</a>'
            '<a class="btn gray" href="/reports/oil/statement?account_id=%d&print=1">چاپ</a></form></div>'
            % (esc(acc["name"]), esc(ACC_TYPE.get(acc["type"], acc["type"])),
               "".join('<option value="%d"%s>%s</option>' % (i, " selected" if i == aid else "", esc(n))
                       for i, n in opts), esc(sc_from), esc(sc_to), aid, aid)
            + rows_to_table(out, [("date", "تاریخ"), ("kind", "سند"), ("ref", "شماره/شرح"),
                                  ("side", "نوع"), ("d", "بدهی جنسی (کیلو)", "num"),
                                  ("c", "رسید جنسی (کیلو)", "num"), ("bal", "مانده (کیلو)", "num")],
                            empty="برای این حساب گردش جنسی ثبت نشده است.")
            + '<div class="grid" style="margin-top:14px"><div class="kpi"><span class="mut">مانده جنسی</span>'
              '<b>%s کیلو</b></div><div class="kpi"><span class="mut">تعداد اسناد</span><b>%d</b></div></div>'
              % (money(bal), len(out)))
    return ("html", layout(u, "صورت‌حساب جنسی", body, "/reports", p=bool(c.query.get("print"))))


def h_rep_balances(c):
    u = c.user
    if not u:
        return ("redirect", "/login")
    g = guard_read(u, "report", "گزارش‌ها")
    if g:
        return g
    sections = []
    for typ in ["customer", "sarrafi", "producer", "person", "other"]:
        accs = q("SELECT * FROM accounts WHERE type=? ORDER BY name", (typ,))
        if not accs:
            continue
        rows = []
        ta = tu = 0
        for a in accs:
            bal = account_full_balance(a["id"])
            ta += bal["afn"]
            tu += bal["usd"]
            rows.append(dict(name='<a href="/reports/account?account_id=%d">%s</a>' % (a["id"], esc(a["name"])),
                             afn=money(bal["afn"]), usd=money(bal["usd"]),
                             st="بسته" if a["closed"] else ""))
        sections.append('<div class="card"><h2>%s</h2>%s<div class="actions"><b>مجموع: %s افغانی / %s دالری</b>'
                        '</div></div>' % (esc(ACC_TYPE.get(typ, typ)),
                                          rows_to_table(rows, [("name", "حساب", "", True), ("afn", "مانده افغانی", "num"),
                                                               ("usd", "مانده دالری", "num"), ("st", "وضعیت")]),
                                          money(ta), money(tu)))
    return ("html", layout(u, "مانده حساب‌ها", '<h1>مانده همه حساب‌ها</h1>' + "".join(sections), "/reports", p=bool(c.query.get("print"))))


def account_full_balance(aid, d0=None, d1=None):
    """مانده حساب؛ اگر d0/d1 داده شود فقط اسناد همان بازه (جلالی، رشته‌ای) حساب می‌شود."""
    rng_i = rng_j = ""
    pi, pj = [aid], [aid]
    if d0 and d1:
        rng_i = " AND i.date BETWEEN ? AND ?"
        rng_j = " AND date BETWEEN ? AND ?"
    inv_d = q("""SELECT COALESCE(SUM(i.total_afn_customer),0) a, COALESCE(SUM(i.total_usd_customer),0) u
                 FROM invoices i JOIN contracts ct ON ct.id=i.contract_id WHERE ct.party_account_id=?"""
              + rng_i, tuple(pi + ([d0, d1] if rng_i else [])), one=True)
    inv_c = q("""SELECT COALESCE(SUM(total_afn_producer),0) a, COALESCE(SUM(total_usd_producer),0) u
                 FROM invoices i WHERE producer_account_id=?""" + rng_i,
              tuple(pi + ([d0, d1] if rng_i else [])), one=True)
    dr = q("""SELECT COALESCE(SUM(amount_afn),0) a, COALESCE(SUM(amount_usd),0) u FROM journal
              WHERE debit_account_id=?""" + rng_j,
           tuple(pj + ([d0, d1] if rng_j else [])), one=True)
    cr = q("""SELECT COALESCE(SUM(amount_afn),0) a, COALESCE(SUM(amount_usd),0) u FROM journal
              WHERE credit_account_id=?""" + rng_j,
           tuple(pj + ([d0, d1] if rng_j else [])), one=True)
    return {"afn": inv_d["a"] + dr["a"] - inv_c["a"] - cr["a"],
            "usd": inv_d["u"] + dr["u"] - inv_c["u"] - cr["u"]}


def h_rep_bilanse(c):
    u = c.user
    if not u:
        return ("redirect", "/login")
    g = guard_read(u, "report", "گزارش‌ها")
    if g:
        return g
    fy = c.gi("fy")
    fy_now = J.fiscal_year(J.today_j())
    d0 = d1 = None
    if fy:
        d0, d1 = J.fy_range(fy)
    assets, liabs = [], []
    ta = tl = tau = tlu = 0.0
    for a in q("SELECT * FROM accounts ORDER BY type,name"):
        bal = account_full_balance(a["id"], d0, d1)
        if abs(bal["afn"]) < 0.01 and abs(bal["usd"]) < 0.01:
            continue
        row = dict(name='<a href="/reports/account?account_id=%d">%s</a>' % (a["id"], esc(a["name"])),
                   type=esc(ACC_TYPE.get(a["type"], a["type"])),
                   afn=money(abs(bal["afn"])), usd=money(abs(bal["usd"])), st="بسته" if a["closed"] else "")
        if bal["afn"] >= 0:
            assets.append(row); ta += bal["afn"]; tau += bal["usd"]
        else:
            liabs.append(row); tl += -bal["afn"]; tlu += -bal["usd"]
    # مفاد دوره از فاکتورها
    cond, args = "", []
    if d0:
        cond, args = " WHERE date BETWEEN ? AND ?", [d0, d1]
    inv = q("""SELECT COALESCE(SUM(total_afn_customer),0) ra, COALESCE(SUM(total_usd_customer),0) ru,
                      COALESCE(SUM(total_afn_producer),0) ca, COALESCE(SUM(total_usd_producer),0) cu
               FROM invoices""" + cond, tuple(args), one=True)
    prof_a = inv["ra"] - inv["ca"]
    prof_u = inv["ru"] - inv["cu"]
    diff = ta - tl - prof_a
    cols = [("name", "حساب", "", True), ("type", "نوع"), ("afn", "افغانی", "num"),
            ("usd", "دالری", "num"), ("st", "")]
    years = [r["y"] for r in q("SELECT DISTINCT substr(date,1,4) y FROM invoices ORDER BY y DESC") if r["y"]]
    years = sorted(set([str(fy_now)] + [str(y) for y in years]), reverse=True)
    opts = "".join('<option value="%s"%s>سال مالی %s</option>'
                   % (y, " selected" if str(y) == str(fy) else "", y) for y in years)
    if abs(diff) > 1:
        check = '<div class="err">تفاوت کنترل: %s افغانی (باید صفر باشد)</div>' % money(diff)
    else:
        check = '<div class="ok">کنترل شد: دارایی‌ها = بدهی‌ها + مفاد دوره ✅</div>'
    body = (
        '<h1>بیلانس — دارایی و بدهی</h1>'
        '<div class="card"><form method="get" class="actions">'
        '<select name="fy" style="width:auto"><option value="0">همه دوره‌ها (تا امروز)</option>'
        + opts +
        '</select><button class="btn">نمایش</button></form>'
        '<p class="mut">در این کار حساب‌ها همان اشخاص‌اند: مانده مثبت = دارایی (طلب ما از مشتری/صرافی) و '
        'مانده منفی = بدهی (طلب محصول‌کننده و دیگران از ما). مفاد دوره هم به عنوان سرمایه آورده شده '
        'تا دو طرف برابر شوند.</p></div>'
        '<div class="grid">'
        '<div class="kpi"><span class="mut">مجموع دارایی (افغانی)</span><b>' + money(ta) + '</b></div>'
        '<div class="kpi"><span class="mut">مجموع بدهی (افغانی)</span><b>' + money(tl) + '</b></div>'
        '<div class="kpi" style="border-color:#0d6b7a"><span class="mut">مفاد دوره (افغانی)</span><b>'
        + money(prof_a) + '</b></div>'
        '<div class="kpi"><span class="mut">مجموع دالری (دارایی / بدهی)</span><b>'
        + money(tau) + ' / ' + money(tlu) + '</b></div>'
        '</div>'
        '<div class="card"><h2>دارایی‌ها — مانده بدهکار</h2>' + rows_to_table(assets, cols)
        + '<div class="actions"><b>مجموع دارایی: ' + money(ta) + ' افغانی / ' + money(tau) + ' دالری</b></div></div>'
        '<div class="card"><h2>بدهی‌ها — مانده بستانکار</h2>' + rows_to_table(liabs, cols)
        + '<div class="actions"><b>مجموع بدهی: ' + money(tl) + ' افغانی / ' + money(tlu) + ' دالری</b></div></div>'
        + check)
    return ("html", layout(u, "بیلانس", body, "/reports", p=bool(c.query.get("print"))))


def period_range(spec):
    """مشخصه دوره را به بازه تاریخ جلالی تبدیل می‌کند: fy:1405 یا m:1405/03"""
    spec = (spec or "").strip()
    try:
        if spec.startswith("fy:"):
            return J.fy_range(int(spec[3:]))
        if spec.startswith("m:"):
            y, m = spec[2:].split("/")
            y, m = int(y), int(m)
            return ("%04d/%02d/01" % (y, m), "%04d/%02d/%02d" % (y, m, J.month_len(y, m)))
    except Exception:
        return None
    return None


def period_stats(d0, d1):
    inv = q("""SELECT COUNT(*) n, COALESCE(SUM(total_kg),0) kg, COALESCE(SUM(total_phys_kg),0) phys,
                      COALESCE(SUM(total_afn_customer),0) ra, COALESCE(SUM(total_usd_customer),0) ru,
                      COALESCE(SUM(total_afn_producer),0) ca, COALESCE(SUM(total_usd_producer),0) cu
               FROM invoices WHERE date BETWEEN ? AND ?""", (d0, d1), one=True)
    items = q("SELECT COUNT(*) n FROM items WHERE date BETWEEN ? AND ?", (d0, d1), one=True)["n"]
    jr = q("""SELECT COUNT(*) n, COALESCE(SUM(amount_afn),0) a, COALESCE(SUM(amount_usd),0) u
              FROM journal WHERE date BETWEEN ? AND ?""", (d0, d1), one=True)
    return dict(inv_n=inv["n"], items_n=items, kg=inv["kg"], phys=inv["phys"],
                ra=inv["ra"], ru=inv["ru"], ca=inv["ca"], cu=inv["cu"],
                prof_a=inv["ra"] - inv["ca"], prof_u=inv["ru"] - inv["cu"],
                jr_n=jr["n"], jr_a=jr["a"], jr_u=jr["u"])


def h_rep_compare(c):
    u = c.user
    if not u:
        return ("redirect", "/login")
    g = guard_read(u, "report", "گزارش‌ها")
    if g:
        return g
    fy_now = J.fiscal_year(J.today_j())
    ty, tm, _ = J.today_j()[0], J.today_j()[1], J.today_j()[2]
    py, pm = (ty, tm - 1) if tm > 1 else (ty - 1, 12)
    years = [r["y"] for r in q("SELECT DISTINCT substr(date,1,4) y FROM invoices ORDER BY y DESC") if r["y"]]
    years = sorted(set([str(fy_now)] + [str(y) for y in years]), reverse=True)
    opts = []
    for y in years:
        opts.append(("fy:%s" % y, "سال مالی %s" % y))
    for y in years[:2]:
        for m in range(12, 0, -1):
            opts.append(("m:%s/%02d" % (y, m), "%s %s" % (J.month_name(m), y)))

    def period_box(label, name, default):
        sel = ""
        for val, lbl in opts:
            sel += '<option value="%s"%s>%s</option>' % (val, " selected" if val == default else "", esc(lbl))
        return '<div class="f"><label>%s</label><select name="%s">%s</select></div>' % (esc(label), name, sel)

    p1 = c.g("p1") or "m:%d/%02d" % (ty, tm)
    p2 = c.g("p2") or "m:%d/%02d" % (py, pm)
    r1, r2 = period_range(p1), period_range(p2)
    if not r1 or not r2:
        p1, p2 = "m:%d/%02d" % (ty, tm), "m:%d/%02d" % (py, pm)
        r1, r2 = period_range(p1), period_range(p2)
    s1, s2 = period_stats(*r1), period_stats(*r2)

    def pct(a, b):
        if not b:
            return "—"
        return "%+.1f%%" % ((a - b) / abs(b) * 100.0)

    metrics = [
        ("تعداد فاکتور", "inv_n", False), ("تعداد تانکر", "items_n", False),
        ("وزن محصولی (کیلو)", "kg", False), ("بدهی جنسی (کیلو)", "phys", False),
        ("درآمد مشتری (افغانی)", "ra", False), ("درآمد مشتری (دالری)", "ru", False),
        ("هزینه محصول‌کننده (افغانی)", "ca", False), ("هزینه محصول‌کننده (دالری)", "cu", False),
        ("مفاد (افغانی)", "prof_a", False), ("مفاد (دالری)", "prof_u", False),
        ("اسناد روزنامه (تعداد)", "jr_n", False), ("گردش روزنامه (افغانی)", "jr_a", False),
    ]
    rows = []
    for label, key, _ in metrics:
        a, b = s1[key], s2[key]
        diff = a - b
        rows.append(dict(name=esc(label), p1=money(a), p2=money(b),
                         diff=('<span style="color:%s">%s</span>'
                               % ("#15803d" if diff >= 0 else "#b91c1c", money(diff))),
                         pct=pct(a, b)))
    body = ('<h1>مقایسه دو دوره</h1>'
            '<div class="card"><form method="get" class="form-grid">'
            + period_box("دوره 1 (پایه)", "p1", p1)
            + period_box("دوره 2 (مقایسه)", "p2", p2)
            + '<div class="actions"><button class="btn">مقایسه</button>'
              '<span class="mut">دوره 1: %s تا %s &nbsp;|&nbsp; دوره 2: %s تا %s</span>'
              '</div></form></div>'
            % (esc(r1[0]), esc(r1[1]), esc(r2[0]), esc(r2[1]))
            + rows_to_table(rows, [("name", "شاخص"), ("p1", "دوره 1 (پایه)", "num"),
                                   ("p2", "دوره 2", "num"), ("diff", "تفاوت (1 − 2)", "num", True),
                                   ("pct", "درصد تغییر", "num")])
            + '<p class="mut">درصد تغییر نسبت به دوره 1 (پایه) حساب می‌شود. رنگ سبز = افزایش، قرمز = کاهش.</p>')
    return ("html", layout(u, "مقایسه دو دوره", body, "/reports", p=bool(c.query.get("print"))))


def h_rep_profit(c):
    u = c.user
    if not u:
        return ("redirect", "/login")
    g = guard_read(u, "report", "گزارش‌ها")
    if g:
        return g
    fy = c.gi("fy") or J.fiscal_year(J.today_j())
    years = [r["y"] for r in q("SELECT DISTINCT substr(date,1,4) y FROM invoices ORDER BY y DESC")] or [str(fy)]
    f0, f1 = J.fy_range(fy)
    rows, tot = [], [0, 0, 0, 0, 0, 0]
    for m in range(1, 13):
        m0 = "%04d/%02d/01" % (fy, m)
        m1 = "%04d/%02d/%02d" % (fy, m, J.month_len(fy, m))
        r = q("""SELECT COUNT(*) n, COALESCE(SUM(total_afn_customer),0) ra, COALESCE(SUM(total_usd_customer),0) ru,
                 COALESCE(SUM(total_afn_producer),0) ca, COALESCE(SUM(total_usd_producer),0) cu,
                 COALESCE(SUM(total_kg),0) kg FROM invoices WHERE date BETWEEN ? AND ?""",
              (m0, m1), one=True)
        if not r["n"]:
            continue
        prof_a, prof_u = r["ra"] - r["ca"], r["ru"] - r["cu"]
        tot = [tot[0] + r["n"], tot[1] + r["ra"], tot[2] + r["ru"], tot[3] + r["ca"], tot[4] + r["cu"], tot[5] + r["kg"]]
        rows.append(dict(m="%s %d" % (J.month_name(m), fy), n=r["n"], kg=money(r["kg"]),
                         ra=money(r["ra"]), ru=money(r["ru"]), ca=money(r["ca"]), cu=money(r["cu"]),
                         pa=money(prof_a), pu=money(prof_u),
                         rate=money(round(prof_u and prof_a / prof_u or 0))))
    body = ('<h1>مفاد و ضرر — سال مالی %d</h1>'
            '<div class="card"><form method="get" class="actions">'
            '<select name="fy" style="width:auto">%s</select><button class="btn">نمایش</button></form>'
            '<p class="mut">دوره مالی: از اول حمل تا آخر حوت. مفاد هر ماه = هزینه مشتری منهای هزینه '
            'محصول‌کننده.</p></div>'
            % (fy, "".join('<option value="%s"%s>%s</option>' % (y, " selected" if str(y) == str(fy) else "", y)
                           for y in sorted(set(years), reverse=True)))
            + rows_to_table(rows, [("m", "ماه"), ("n", "تعداد فاکتور"), ("kg", "وزن (کیلو)", "num"),
                                   ("ra", "درآمد مشتری افغانی", "num"), ("ru", "دالری", "num"),
                                   ("ca", "هزینه محصول‌کننده افغانی", "num"), ("cu", "دالری", "num"),
                                   ("pa", "مفاد افغانی", "num"), ("pu", "مفاد دالری", "num")])
            + '<div class="grid" style="margin-top:14px">'
              '<div class="kpi"><span class="mut">فاکتورها</span><b>%s</b></div>'
              '<div class="kpi"><span class="mut">درآمد افغانی</span><b>%s</b></div>'
              '<div class="kpi"><span class="mut">هزینه افغانی</span><b>%s</b></div>'
              '<div class="kpi" style="border-color:#0d6b7a"><span class="mut">مفاد افغانی سال</span><b>%s</b></div>'
              '<div class="kpi" style="border-color:#0d6b7a"><span class="mut">مفاد دالری سال</span><b>%s</b></div>'
              '</div>' % (money(tot[0]), money(tot[1]), money(tot[3]), money(tot[1] - tot[3]), money(tot[2] - tot[4])))
    return ("html", layout(u, "مفاد و ضرر", body, "/reports", p=bool(c.query.get("print"))))


# ---------------- ورود گروهی از اکسل/CSV ----------------
CSV_COLS = ["تاریخ", "شماره_بارنامه", "راننده", "شماره_تماس", "ترانزیت", "نوع_بار",
            "وزن_بارنامه", "وزن_محصولی", "بندر", "مالک_بار", "فاکتور", "مبدا"]


def sheet_rows(raw, filename=""):
    """سطرهای جدول را از CSV یا XLSX برمی‌گرداند (raw: bytes یا str)."""
    if isinstance(raw, str):
        return [row for row in csv.reader(io.StringIO(raw.lstrip("\ufeff")))]
    name = (filename or "").lower()
    if name.endswith((".xlsx", ".xlsm", ".xltx")) or raw[:2] == b"PK":
        try:
            import openpyxl
        except ImportError:
            raise RuntimeError("برای خواندن مستقیم فایل اکسل، کتابخانه openpyxl روی سرور نصب نیست. "
                               "یا `pip install openpyxl` را اجرا کنید یا فایل را CSV ذخیره کنید.")
        wb = openpyxl.load_workbook(io.BytesIO(raw), data_only=True, read_only=True)
        ws = wb[wb.sheetnames[0]]
        out = []
        for row in ws.iter_rows(values_only=True):
            cells = []
            for v in row:
                if v is None:
                    cells.append("")
                elif isinstance(v, float) and v.is_integer():
                    cells.append(str(int(v)))
                else:
                    cells.append(str(v))
            if any(c.strip() for c in cells):
                out.append(cells)
        return out
    return [row for row in csv.reader(io.StringIO(raw.decode("utf-8-sig", "replace")))]


def xlsx_rows(header, rows, widths=None, title="Sheet1"):
    """اکسل با سربرگ رنگی و چند سطر داده."""
    wb = Workbook()
    ws = wb.active
    ws.title = title[:30]
    ws.sheet_view.rightToLeft = True
    ws.append(list(header))
    for r in rows:
        ws.append(list(r))
    fill = PatternFill("solid", start_color="0D6B7A", end_color="0D6B7A")
    for i, cell in enumerate(ws[1], start=1):
        cell.font = Font(bold=True, color="FFFFFF", size=10)
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(i)].width = (widths[i - 1] if widths and i <= len(widths) else 16)
    ws.row_dimensions[1].height = 28
    ws.freeze_panes = "A2"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def xlsx_bytes(header, sample, widths=None, title="Sheet1"):
    """ساخت فایل اکسل با سربرگ رنگی و راست‌به‌چپ."""
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = title
    ws.sheet_view.rightToLeft = True
    ws.append(header)
    ws.append(sample)
    fill = PatternFill("solid", start_color="0D6B7A", end_color="0D6B7A")
    for i, cell in enumerate(ws[1], start=1):
        cell.font = Font(bold=True, color="FFFFFF", size=10)
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(i)].width = (widths[i - 1] if widths and i <= len(widths) else 16)
    ws.row_dimensions[1].height = 28
    for row in ws.iter_rows(min_row=1, max_row=2):
        for cell in row:
            cell.alignment = Alignment(horizontal="right", vertical="center", wrap_text=False)
    ws.freeze_panes = "A2"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ---------------- ورود گروهی فاکتورها و روزنامه ----------------
INV_IMPORT_COLS = ["تاریخ", "شماره", "قرارداد", "محصول‌کننده", "ترانشیپ", "شرح"]
JRN_IMPORT_COLS = ["تاریخ", "شرح", "حساب_بدهکار", "حساب_بستانکار", "مبلغ_افغانی", "مبلغ_دالری", "قرارداد", "فاکتور"]


def import_form(c, title, desc, cols, action, tpl_xlsx, tpl_csv, sample, back):
    body = ('<h1>%s</h1><div class="card"><p class="mut">%s</p>'
            '<p class="mut">ستون‌ها: %s</p>'
            '<div class="actions"><a class="btn gray" href="%s">دانلود قالب اکسل</a>'
            '<a class="btn gray" href="%s">قالب CSV</a></div>'
            '<form method="post" action="%s" enctype="multipart/form-data">'
            '<div class="f"><label>فایل اکسل (xlsx) یا CSV</label>'
            '<input type="file" name="file" accept=".xlsx,.xlsm,.csv,.txt" style="width:auto"></div>'
            '<div class="actions"><button class="btn">بارگذاری</button></div></form>'
            '<p class="mut" style="margin-top:10px">یا محتوای CSV را اینجا بچسبانید:</p>'
            '<form method="post" action="%s"><div class="f"><textarea name="csv" rows="8" placeholder="%s">'
            '</textarea></div><div class="actions"><button class="btn">پردازش متن</button></div></form>'
            '</div>' % (esc(title), desc, "، ".join(esc(x) for x in cols), tpl_xlsx, tpl_csv,
                        action, action, esc(sample)))
    return ("html", layout(c.user, title, body, back, c.query.get("msg")))


def h_invoices_import(c):
    r = need(c.user, "invoice")
    if r:
        return r
    return import_form(c, "ورود گروهی فاکتورها",
                       "هر سطر یک فاکتور. «قرارداد» و «محصول‌کننده» با نام ثبت‌شده در سیستم نوشته شوند؛ "
                       "اگر «شماره» خالی باشد سیستم خودکار شماره می‌دهد. تانکرها بعداً از صفحه تانکرها "
                       "به فاکتور وصل می‌شوند (یا ستون فاکتور را در ورود تانکرها پر کنید).",
                       INV_IMPORT_COLS, "/invoices/import", "/invoices/template.xlsx",
                       "/invoices/template.csv", "1405/04/01,SM-1405-04,قرارداد محمدی,کارمند تورغندی,خیر,فاکتور حمل",
                       "/invoices")


def h_invoices_import_post(c):
    r = need(c.user, "invoice")
    if r:
        return r
    raw = c.form.get("__file", b"") or c.form.get("csv", "")
    if not (raw.strip() if isinstance(raw, str) else raw.strip()):
        return msg_ok(c, "/invoices/import", "محتوایی برای پردازش نبود.")
    try:
        rows = sheet_rows(raw, "file.xlsx" if raw[:2] == b"PK" else "")
    except RuntimeError as e:
        return msg_ok(c, "/invoices/import", str(e))
    n_ok = n_err = 0
    errs = []
    for i, row in enumerate(rows[1:], start=2):
        row = [(str(x) if x is not None else "").strip() for x in row] + [""] * 6
        if not any(row):
            continue
        try:
            d = J.fmt(J.parse(row[0]))
            if not row[2]:
                raise ValueError("قرارداد خالی")
            con = q("SELECT id FROM contracts WHERE name=?", (row[2],), one=True)
            if not con:
                raise ValueError("قرارداد پیدا نشد: %s" % row[2])
            prod = q("SELECT id FROM accounts WHERE name=?", (row[3],), one=True) if row[3] else None
            if period_locked(d):
                raise ValueError("دوره قفل است")
            number = row[1] or calc.next_invoice_number(d)
            ex("""INSERT INTO invoices(number,date,contract_id,producer_account_id,tranship,note,created_by)
                  VALUES(?,?,?,?,?,?,?)""",
               (number, d, con["id"], prod["id"] if prod else None,
                1 if row[4].strip().lower() in ("1", "بله", "yes", "true", "درست") else 0,
                row[5], c.user["id"]))
            n_ok += 1
        except Exception as e:
            n_err += 1
            errs.append("سطر %d: %s" % (i, e))
    txt = "%d فاکتور وارد شد، %d سطر خطا داشت." % (n_ok, n_err)
    if errs:
        txt += " (" + "؛ ".join(errs[:3]) + (")" if len(errs) <= 3 else " …)")
    return msg_ok(c, "/invoices", txt)


def h_invoices_template(c, ext="xlsx"):
    r = need(c.user, "invoice")
    if r:
        return r
    sample = ["1405/04/01", "", "قرارداد محمدی", "کارمند تورغندی", "خیر", "فاکتور حمل"]
    if ext == "csv":
        buf = io.StringIO()
        w = csv.writer(buf)
        w.writerow(INV_IMPORT_COLS)
        w.writerow(sample)
        return ("raw", ("text/csv; charset=utf-8", ("\ufeff" + buf.getvalue()).encode("utf-8"),
                        "attachment; filename=invoices-template.csv"))
    data = xlsx_bytes(list(INV_IMPORT_COLS), sample, widths=[13, 16, 22, 20, 10, 26], title="فاکتورها")
    return ("raw", ("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", data,
                    "attachment; filename=invoices-template.xlsx"))


def h_journal_import(c):
    r = need(c.user, "journal")
    if r:
        return r
    return import_form(c, "ورود گروهی روزنامه",
                       "هر سطر یک سند. نام حساب‌ها باید دقیقاً همان نام ثبت‌شده در سیستم باشد. "
                       "«قرارداد» و «فاکتور» اختیاری‌اند (برای گزارش مالی قرارداد).",
                       JRN_IMPORT_COLS, "/journal/import", "/journal/template.xlsx",
                       "/journal/template.csv", "1405/04/01,دریافتی از مشتری,صرافی محمدی,شرکت محمدی,150000,,",
                       "/journal")


def h_journal_import_post(c):
    r = need(c.user, "journal")
    if r:
        return r
    raw = c.form.get("__file", b"") or c.form.get("csv", "")
    if not (raw.strip() if isinstance(raw, str) else raw.strip()):
        return msg_ok(c, "/journal/import", "محتوایی برای پردازش نبود.")
    try:
        rows = sheet_rows(raw, "file.xlsx" if raw[:2] == b"PK" else "")
    except RuntimeError as e:
        return msg_ok(c, "/journal/import", str(e))
    n_ok = n_err = 0
    errs = []
    for i, row in enumerate(rows[1:], start=2):
        row = [(str(x) if x is not None else "").strip() for x in row] + [""] * 8
        if not any(row):
            continue
        try:
            d = J.fmt(J.parse(row[0]))
            if period_locked(d):
                raise ValueError("دوره قفل است")
            dr = q("SELECT id FROM accounts WHERE name=?", (row[2],), one=True)
            cr = q("SELECT id FROM accounts WHERE name=?", (row[3],), one=True)
            if not dr or not cr:
                raise ValueError("حساب پیدا نشد (%s / %s)" % (row[2], row[3]))
            if dr["id"] == cr["id"]:
                raise ValueError("حساب بدهکار و بستانکار یکی است")
            con = q("SELECT id FROM contracts WHERE name=?", (row[6],), one=True) if row[6] else None
            inv = q("SELECT id FROM invoices WHERE number=?", (row[7],), one=True) if row[7] else None
            ex("""INSERT INTO journal(date,note,debit_account_id,credit_account_id,amount_afn,amount_usd,
                  contract_id,invoice_id,created_by) VALUES(?,?,?,?,?,?,?,?,?)""",
               (d, row[1], dr["id"], cr["id"], c_num(row[4]), c_num(row[5]),
                con["id"] if con else None, inv["id"] if inv else None, c.user["id"]))
            n_ok += 1
        except Exception as e:
            n_err += 1
            errs.append("سطر %d: %s" % (i, e))
    txt = "%d سند روزنامه وارد شد، %d سطر خطا داشت." % (n_ok, n_err)
    if errs:
        txt += " (" + "؛ ".join(errs[:3]) + (")" if len(errs) <= 3 else " …)")
    return msg_ok(c, "/journal", txt)


def h_journal_template(c, ext="xlsx"):
    r = need(c.user, "journal")
    if r:
        return r
    sample = ["1405/04/01", "دریافتی از مشتری", "صرافی محمدی", "شرکت محمدی", "150000", "", "", ""]
    if ext == "csv":
        buf = io.StringIO()
        w = csv.writer(buf)
        w.writerow(JRN_IMPORT_COLS)
        w.writerow(sample)
        return ("raw", ("text/csv; charset=utf-8", ("\ufeff" + buf.getvalue()).encode("utf-8"),
                        "attachment; filename=journal-template.csv"))
    data = xlsx_bytes(list(JRN_IMPORT_COLS), sample,
                      widths=[13, 26, 20, 20, 14, 12, 20, 16], title="روزنامه")
    return ("raw", ("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", data,
                    "attachment; filename=journal-template.xlsx"))


def c_num(v):
    """عدد از خانه اکسل/CSV (با کاما و ارقام فارسی)."""
    t = str(v or "").replace(",", "").replace("٬", "").replace("٫", ".").strip()
    if not t:
        return 0.0
    fa = "۰۱۲۳۴۵۶۷۸۹"
    for i, ch in enumerate(fa):
        t = t.replace(ch, str(i))
    return float(t)


ITEM_HDR_ALIASES = {
    "تاریخ": "date", "date": "date", "تاریخ بار": "date",
    "شماره بارنامه": "waybill_no", "شماره بارنامه": "waybill_no", "بارنامه": "waybill_no",
    "شماره بارنامه تانکر": "waybill_no", "waybill_no": "waybill_no",
    "راننده": "driver_name", "نام راننده": "driver_name", "driver": "driver_name",
    "شماره تماس": "driver_phone", "تماس": "driver_phone", "تلیفون": "driver_phone",
    "phone": "driver_phone",
    "ترانزیت": "plate", "پلاک": "plate", "نمبر پلیت": "plate", "plate": "plate",
    "نوع بار": "product", "محصول": "product", "product": "product",
    "وزن بارنامه": "waybill_weight", "waybill_weight": "waybill_weight",
    "وزن محصولی": "product_weight", "product_weight": "product_weight",
    "بندر": "port", "port": "port",
    "مالک بار": "cargo_owner", "مالک": "cargo_owner", "cargo_owner": "cargo_owner",
    "فاکتور": "invoice", "شماره فاکتور": "invoice", "invoice": "invoice",
    "مبدا": "origin", "origin": "origin",
    "لیتر": "liters", "liters": "liters",
    "یادداشت": "note", "ملاحظات": "note", "note": "note",
}


def norm_key(x):
    """نام ستون را برای تطبیق یکسان می‌کند (فاصله/نیم‌فاصله/کشیده/حروف عربی)."""
    x = str(x or "")
    for ch in ("\u200c", "\u200f", "\u200e", "_", "-", ":", "(", ")"):
        x = x.replace(ch, " ")
    x = x.replace("ي", "ی").replace("ك", "ک").replace("ۀ", "ه").replace("ة", "ه")
    return " ".join(x.split())


def fnum(x, default=0.0):
    t = str(x or "").replace(",", "").replace("٬", "").replace(" ", "").strip()
    t = t.translate(str.maketrans("۰۱۲۳۴۵۶۷۸۹", "0123456789"))
    try:
        return float(t)
    except ValueError:
        return default


def import_cost_map():
    """نگاشت نام‌های ستون هزینه (مشتری/محصول‌کننده) → (نوع هزینه، سمت)."""
    m = {}
    for name, ct, side in cost_columns():
        m[norm_key(name)] = (ct, side)
        base = norm_key(ct["name"])
        if side == "producer":
            for suf in ("محصول‌کننده", "سمت محصول‌کننده", "محصول کننده"):
                m[base + " " + norm_key(suf)] = (ct, side)
        else:
            m[base] = (ct, side)
            # ستون «X (محصول‌کننده)» حتی برای هزینه‌هایی که ذاتاً سمت مشتری‌اند
            # (مثل ف.م.ن ۶۰ پول و ۲۰ پول) اگر در فایل باشد، سمت محصول‌کننده ثبت می‌شود
            for suf in ("محصول‌کننده", "سمت محصول‌کننده", "محصول کننده"):
                m.setdefault(base + " " + norm_key(suf), (ct, "producer"))
    return m


ITEM_ORDER = ["date", "waybill_no", "driver_name", "driver_phone", "plate", "product",
              "waybill_weight", "product_weight", "port", "cargo_owner", "invoice", "origin"]


def import_field_map():
    """نگاشت نام فیلدهای کاتالوگ مشخصات تانکر → شناسه فیلد."""
    return {norm_key(d["name"]): d["id"] for d in item_field_defs(active_only=False)}


# نام‌های دیگری که در فایل‌های اکسل برای همان اقلام هزینه به کار می‌رود
COST_HEADER_ALIASES = {
    "فیصدی مواد نفت": "physical", "فیصد مواد نفت": "physical", "درصد مواد نفت": "physical",
    "فیصدی جنسی": "physical", "فیصدی جنس": "physical", "جنسی": "physical",
    "فواید عامه": "fawaed", "فایده عامه": "fawaed", "فواید عام": "fawaed",
    "فمن 60 پول": "fnm60cash", "ف م ن 60 پول": "fnm60cash", "فمن60": "fnm60cash",
    "فمن 20 پول": "fnm20", "ف م ن 20 پول": "fnm20", "فمن20": "fnm20",
    "کنترل کیفیت": "qc", "کنترول کیفیت": "qc", "کنترول": "qc",
    "دوزبلاغ": "dozbolagh", "دوز بلاغ": "dozbolagh", "دزبلاغ": "dozbolagh",
    "ترانسپورت": "transport", "ترانسپرت": "transport", "ترانسپور": "transport",
    "کرایه افغانی": "freight_afn", "کرایه دالری": "freight_usd",
    "کمیسیون جواز": "license_kg", "کمیشن جواز": "license_kg", "کمیسیون جواز فی کیلو": "license_kg",
    "کمیسیون بارچالان": "contract_afn", "کمیشن بارچالان": "contract_afn",
    "بارچالان": "contract_afn",
    "متفرقه افغانی": "contract_afn_misc", "متفرقه دالری": "contract_usd",
    "کمیسیون صراف": "sarraf", "صراف": "sarraf", "کمیشن صراف": "sarraf",
    "هزینه فی تن دالری": "per_ton_usd", "فی تن دالری": "per_ton_usd", "فی تن دالر": "per_ton_usd",
    "هزینه فی تن افغانی": "per_ton_afn", "فی تن افغانی": "per_ton_afn",
    "اسکورت": "contract_escort", "باسکول": "contract_bascule", "باسکل": "contract_bascule",
    "محصولی": "product_value", "قیمت محصولی": "product_value", "مبلغ محصولی": "product_value",
}
_ALIAS_N = {}


def _alias_map():
    """نسخه نرمال‌شده جدول نام‌های جایگزین (یک‌بار ساخته می‌شود)."""
    if not _ALIAS_N:
        for k, v in COST_HEADER_ALIASES.items():
            _ALIAS_N[norm_key(k)] = v
    return _ALIAS_N


PRODUCER_SUFFIX_N = ["سمت محصول‌کننده", "محصول‌کننده", "محصول کننده"]


def match_cost_header(header):
    """ستون فایل را به (نوع هزینه، سمت) وصل می‌کند؛ None = نشناخت.

    تحمل تفاوت‌ها: کمیشن/کمیسیون، دالری/دلاری، پرانتز، «(محصول‌کننده)»،
    نام‌های مترادف و تطبیق واژه‌ای (مثلاً «کمیسیون جواز» با «کمیسیون جواز (فی کیلو)»).
    """
    nk = norm_key(header)
    if not nk:
        return None
    side = None
    for suf in PRODUCER_SUFFIX_N:
        sn = norm_key(suf)
        if nk == sn:
            return None
        if nk.endswith(" " + sn):
            side, nk = "producer", nk[: -(len(sn) + 1)].strip()
            break
    m = import_cost_map()
    t = m.get(nk)
    if t:
        return (t[0], side) if side else t
    rules = {r["rule"]: r for r in q("SELECT * FROM cost_types WHERE active=1") if r["rule"]}
    rule = _alias_map().get(nk)
    if rule and rule in rules:
        ct = rules[rule]
        sd = side or ("customer" if ct["side"] in ("customer", "both") else ct["side"])
        return ct, sd
    # تطبیق واژه‌ای: همه واژه‌های نام کوتاه‌تر داخل نام دیگر باشد
    if len(nk) < 5:
        return None
    toks = set(nk.split())
    best = None
    for ct in q("SELECT * FROM cost_types WHERE active=1"):
        base = norm_key(ct["name"])
        bt = set(base.split())
        if not bt or len(base) < 5:
            continue
        if bt <= toks or toks <= bt:
            if best is None or len(bt) > len(best[0]):
                best = (bt, ct)
    if best:
        ct = best[1]
        sd = side or ("customer" if ct["side"] in ("customer", "both") else ct["side"])
        return ct, sd
    return None


def detect_roles(header):
    """برای هر ستون مشخص می‌کند فیلد مشخصات تانکر است، فیلد کاتالوگ یا ستون هزینه."""
    fmap = import_field_map()
    roles = []
    for h in header:
        nk = norm_key(h)
        if nk in ITEM_HDR_ALIASES:
            roles.append(("f", ITEM_HDR_ALIASES[nk]))
        elif nk in fmap:
            roles.append(("v", fmap[nk]))
        else:
            cm = match_cost_header(h)
            roles.append(("c", cm) if cm else None)
    return roles


def set_cost_cell(iid, ct, side, num):
    """یک خانه هزینه را ثبت می‌کند (دستی) — بر اساس واحد پول نوع هزینه.

    برای اقلام «فی تن» عددِ فایل مبلغ کل است نه ضریب؛ پس ضریب از آن حساب می‌شود
    (= مبلغ ÷ تناژ) تا جمع تانکر همان عدد فایل بماند.
    """
    cur = q("SELECT * FROM item_costs WHERE item_id=? AND cost_type_id=? AND side=?",
            (iid, ct["id"], side), one=True)
    afn = (cur["amount_afn"] if cur else 0) or 0
    usd = (cur["amount_usd"] if cur else 0) or 0
    kg = (cur["qty_kg"] if cur else 0) or 0
    coef = float(cur["coef"] or 0) if cur else 0.0
    if ct["currency"] == "USD":
        usd = num
    elif ct["currency"] == "KG":
        kg = num
    else:
        afn = num
    if ct["rule"] in calc.PT_RULES:
        it = q("SELECT * FROM items WHERE id=?", (iid,), one=True)
        w = calc.base_weight(it) if it else 0
        coef = round(num / (w / calc.TON), 6) if w else 0.0
    if cur:
        ex("""UPDATE item_costs SET amount_afn=?, amount_usd=?, qty_kg=?, coef=?, manual=1,
              placeholder=0, in_total=1 WHERE id=?""", (afn, usd, kg, coef, cur["id"]))
    else:
        ex("""INSERT INTO item_costs(item_id,cost_type_id,side,amount_afn,amount_usd,qty_kg,coef,
              manual,in_total,placeholder) VALUES(?,?,?,?,?,?,?,1,1,0)""",
           (iid, ct["id"], side, afn, usd, kg, coef))


def h_items_import(c):
    r = need(c.user, "item")
    if r:
        return r
    n_cost = len(cost_columns())
    body = ('<h1>ورود گروهی تانکرها (مشخصات + هزینه‌ها)</h1><div class="card">'
            '<p class="mut">همه‌چیز در یک فایل: مشخصات تانکر و هزینه‌ها. ستون‌ها با نامشان شناخته '
            'می‌شوند، پس ترتیب ستون‌ها مهم نیست. ستون‌ها: <b>' + "، ".join(esc(x) for x in CSV_COLS) +
            '</b> و بعد از آن هر تعداد ستون هزینه (در قالب اکسل، ' + str(n_cost) +
            ' ستون هزینه آماده است؛ ستون‌هایی که آخرشان «(محصول‌کننده)» دارد به سمت محصول‌کننده می‌رود).</p>'
            '<p class="mut">ستون‌های «کاتالوگ مشخصات تانکر» (مثل پلیت ترانشیپ) هم اگر با همان نام در '
            'سربرگ باشند شناسایی و در مشخصات تانکر ثبت می‌شوند.</p>'
            '<p class="mut">اگر فایل ستون هزینه داشته باشد، <b>همان مقادیر فایل</b> ثبت می‌شود و خانه خالی '
            '<b>صفر</b> می‌شود (نه محاسبه خودکار). فقط اقلامی که در قرارداد توافق شده‌اند — کرایه افغانی/دالری، '
            'کمیسیون جواز، کمیسیون بارچالان، کمیسیون صراف، متفرقه افغانی/دالری، هزینه فی تن دالری/افغانی، '
            'اسکورت و باسکول — از قرارداد گرفته می‌شوند. ستون‌هایی که نامشان شناخته نشود در صفحه پیش‌نمایش '
            'نشان داده می‌شوند و خودتان می‌گویید هر کدام کدام قلم هزینه است. اگر «شماره_بارنامه» از قبل موجود '
            'باشد، همان تانکر <b>به‌روزرسانی</b> می‌شود (تانکر تکراری ساخته نمی‌شود).</p>'
            '<div class="actions"><a class="btn" href="/items/import/sample.xlsx">فایل نمونه (با داده)</a>'
            '<a class="btn gray" href="/items/template.xlsx">قالب اکسل (با هزینه‌ها)</a>'
            '<a class="btn gray" href="/items/template.csv">قالب CSV</a></div>'
            '<form method="post" action="/items/import" enctype="multipart/form-data">'
            '<div class="f"><label>فایل اکسل (xlsx) یا CSV</label>'
            '<input type="file" name="file" accept=".xlsx,.xlsm,.csv,.txt" style="width:auto"></div>'
            '<div class="actions"><button class="btn">بارگذاری</button></div></form>'
            '<p class="mut" style="margin-top:10px">اگر آپلود فایل کار نکرد، محتوای CSV را اینجا بچسبانید:</p>'
            '<form method="post" action="/items/import"><div class="f"><textarea name="csv" rows="8" '
            'placeholder="تاریخ,شماره_بارنامه,راننده,شماره_تماس,ترانزیت,نوع_بار,وزن_بارنامه,وزن_محصولی,بندر,مالک_بار,فاکتور,مبدا,فواید عامه,محصولی">'
            '1405/03/11,10225,علی رضا,0799252525,42AB253,گاز مایع,25000,25050,تورغندی,شرکت محمدی,,کابل,1200,25050'
            '</textarea></div><div class="actions"><button class="btn">پردازش متن</button></div></form>'
            '</div>')
    return ("html", layout(c.user, "ورود گروهی", body, "/items"))


def template_cols():
    extras = [d["name"] for d in item_field_defs()]
    cols = list(CSV_COLS) + extras + [name for name, _, _ in cost_columns()]
    sample = ["1405/03/11", "10225", "علی رضا", "0799252525", "42AB253", "گاز مایع",
              "25000", "25050", "تورغندی", "شرکت محمدی", "", "کابل"] + \
             ["" for _ in extras] + ["" for _ in cost_columns()]
    return cols, sample


def h_template(c):
    cols, sample = template_cols()
    buf = io.StringIO()
    w = csv.writer(buf)
    w.writerow(cols)
    w.writerow(sample)
    data = ("\ufeff" + buf.getvalue()).encode("utf-8")
    return ("raw", ("text/csv; charset=utf-8", data, "attachment; filename=items-template.csv"))


def parse_import_rows(rows):
    """سطرهای فایل را می‌خواند و برای هر سطر مشخصات + هزینه + خطاها را برمی‌گرداند."""
    header = [str(x) for x in rows[0]]
    roles = detect_roles(header)
    if sum(1 for x in roles if x) >= 2:
        data, start_line = rows[1:], 2
    else:
        roles = [("f", f) for f in ITEM_ORDER]
        data, start_line = rows, 1
    cost_mode = any(r and r[0] == "c" for r in roles)   # فایل ستون هزینه دارد؟
    file_costs = [(r[1][0]["id"], r[1][1]) for r in roles if r and r[0] == "c"]  # ستون‌های هزینه موجود در فایل
    out = []
    for n, row in enumerate(data, start=start_line):
        if not row or not any(str(x).strip() for x in row):
            continue
        vals, cells, fvals, extra = {}, [], {}, {}
        for i, role in enumerate(roles):
            if i >= len(row):
                continue
            txt = str(row[i]).strip()
            if not txt:
                continue
            if role is None:
                extra[str(i)] = txt          # ستون ناشناخته: برای نقشه‌کردن دستی
                continue
            if role[0] == "f":
                vals[role[1]] = txt
            elif role[0] == "v":
                fvals[str(role[1])] = txt
            else:
                try:
                    cells.append([role[1][0]["id"], role[1][1],
                                  float(txt.replace(",", "").replace("٬", ""))])
                except ValueError:
                    pass
        rec = {"line": n, "vals": vals, "fvals": fvals, "cells": cells, "errors": [],
               "cost_mode": cost_mode, "file_costs": file_costs, "extra": extra}
        try:
            rec["date"] = J.fmt(J.parse(vals.get("date", "")))
        except Exception:
            rec["date"] = ""
            rec["errors"].append("تاریخ ندارد یا نادرست است")
        rec["plate"] = (vals.get("plate") or "").strip()
        rec["waybill_no"] = (vals.get("waybill_no") or "").strip()
        rec["driver"] = vals.get("driver_name", "")
        rec["owner"] = vals.get("cargo_owner", "")
        rec["wbw"] = fnum(vals.get("waybill_weight", "0"))
        rec["pw"] = fnum(vals.get("product_weight", "0"))
        if not rec["plate"]:
            rec["errors"].append("شماره ترانزیت (پلاک) ندارد")
        if rec["wbw"] <= 0 and rec["pw"] <= 0:
            rec["errors"].append("وزن (بارنامه/محصولی) ندارد")
        if rec["waybill_no"]:
            rec["exists"] = q("SELECT id FROM items WHERE waybill_no=?", (rec["waybill_no"],), one=True) is not None
        else:
            rec["exists"] = False
        rec["n_cells"] = len(cells)
        out.append(rec)
    return out


def item_contract(iid):
    """قراردادِ تانکر (از فاکتورِ آن) و ردیف تانکر."""
    it = q("SELECT * FROM items WHERE id=?", (iid,), one=True)
    if not it or not it["invoice_id"]:
        return None, it
    inv = q("SELECT contract_id FROM invoices WHERE id=?", (it["invoice_id"],), one=True)
    con = q("SELECT * FROM contracts WHERE id=?", (inv["contract_id"],), one=True) \
        if inv and inv["contract_id"] else None
    return con, it


def is_contract_row(rule, side, contract):
    """آیا قیمت این ردیف باید از قرارداد گرفته شود؟"""
    if not contract:
        return False
    if rule in calc.CONTRACT_RULES:
        return True
    if rule in calc.CONTRACT_RULES_CUSTOMER_ONLY and side == "customer":
        return True
    return False


def zero_cost_row(rid):
    ex("UPDATE item_costs SET amount_afn=0, amount_usd=0, qty_kg=0, coef=0, manual=1, "
       "placeholder=0, in_total=1 WHERE id=?", (rid,))


def apply_import_costs(iid, rec, autofill=False):
    """هزینه‌های یک تانکر را از فایل اکسل ثبت می‌کند.

    قاعده (خواسته کاربر):
    • هر قلمی که ستونش در فایل هست، **دقیقاً همان عدد فایل** ثبت می‌شود (خالی = صفر).
    • اقلامی که در قرارداد توافق شده‌اند (کرایه افغانی/دالری، کمیسیون جواز، کمیسیون بارچالان،
      کمیسیون صراف، متفرقه افغانی/دالری، هزینه فی تن دالری/افغانی، اسکورت، باسکول)
      **همیشه از قرارداد** گرفته می‌شوند، مگر اینکه کاربر بعد از ثبت دستی عوض کند.
    • autofill=True: اقلامی که نه در فایل و نه در قرارداد هستند، خودکار محاسبه شوند.
    """
    contract, _it = item_contract(iid)
    cells = {}
    for c3 in (rec.get("cells") or []):
        try:
            cells[(int(c3[0]), c3[1])] = float(c3[2])
        except (TypeError, ValueError, IndexError):
            continue
    file_cols = set()
    for fc in (rec.get("file_costs") or []):
        try:
            file_cols.add((int(fc[0]), fc[1]))
        except (TypeError, ValueError, IndexError):
            continue
    rows = q("""SELECT ic.id, ic.cost_type_id, ic.side, COALESCE(ct.rule,'') rule
                FROM item_costs ic LEFT JOIN cost_types ct ON ct.id=ic.cost_type_id
                WHERE ic.item_id=?""", (iid,))
    seen = set()
    for r in rows:
        key = (int(r["cost_type_id"]), r["side"])
        seen.add(key)
        if is_contract_row(r["rule"], r["side"], contract):
            # از قرارداد پر شده است؛ عدد فایل روی آن نوشته نمی‌شود
            ex("UPDATE item_costs SET manual=0, placeholder=0, in_total=1 WHERE id=?", (r["id"],))
            continue
        if key in cells:
            ct = q("SELECT * FROM cost_types WHERE id=?", (r["cost_type_id"],), one=True)
            if ct:
                set_cost_cell(iid, ct, r["side"], cells[key])
        elif not autofill:
            zero_cost_row(r["id"])
    for (ct_id, side), num in cells.items():
        if (ct_id, side) in seen:
            continue
        ct = q("SELECT * FROM cost_types WHERE id=?", (ct_id,), one=True)
        if ct:
            set_cost_cell(iid, ct, side, num)


def import_one_row(rec, user_id):
    """یک سطر تأییدشده را ثبت (یا به‌روزرسانی) می‌کند."""
    vals = rec["vals"]
    fvals = {int(k): v for k, v in rec["fvals"].items()}
    date = rec["date"]
    prod = q("SELECT id FROM products WHERE name=?", (vals.get("product", ""),), one=True)
    port = q("SELECT id FROM ports WHERE name=?", (vals.get("port", ""),), one=True)
    owner = q("SELECT id FROM accounts WHERE name=?", (vals.get("cargo_owner", ""),), one=True)
    inv = q("SELECT id,producer_account_id FROM invoices WHERE number=?",
            (vals.get("invoice", ""),), one=True) if vals.get("invoice") else None
    wb = rec["waybill_no"]
    wbw = rec["wbw"]
    pw = rec["pw"] or wbw
    liters = fnum(vals.get("liters", "0")) or pw
    item = q("SELECT * FROM items WHERE waybill_no=? AND waybill_no<>''", (wb,), one=True) if wb else None
    if item:
        iid = item["id"]
        ex("""UPDATE items SET invoice_id=?, date=?, driver_name=?, driver_phone=?, plate=?,
              product_id=?, port_id=?, cargo_owner_id=?, producer_account_id=?,
              waybill_weight=?, product_weight=?, liters=?, origin=?, note=? WHERE id=?""",
           (inv["id"] if inv else item["invoice_id"], date,
            vals.get("driver_name", item["driver_name"] or ""),
            vals.get("driver_phone", item["driver_phone"] or ""),
            vals.get("plate", item["plate"] or ""),
            prod["id"] if prod else item["product_id"],
            port["id"] if port else item["port_id"],
            owner["id"] if owner else item["cargo_owner_id"],
            inv["producer_account_id"] if inv else item["producer_account_id"],
            wbw, pw, liters,
            vals.get("origin", item["origin"] or ""),
            vals.get("note", item["note"] or ""), iid))
        is_new = False
    else:
        iid = ex("""INSERT INTO items(invoice_id,date,waybill_no,driver_name,driver_phone,plate,
                    product_id,port_id,cargo_owner_id,producer_account_id,waybill_weight,
                    product_weight,liters,origin,note,created_by)
                    VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                 (inv["id"] if inv else None, date, wb, vals.get("driver_name", ""),
                  vals.get("driver_phone", ""), vals.get("plate", ""),
                  prod["id"] if prod else None, port["id"] if port else None,
                  owner["id"] if owner else None,
                  inv["producer_account_id"] if inv else None,
                  wbw, pw, liters, vals.get("origin", ""), vals.get("note", ""), user_id))
        is_new = True
    # ردیف‌های خودکار همیشه از نو ساخته می‌شوند (ردیف‌های دستی دست‌نخورده می‌مانند)
    calc.apply_costs(iid)
    if rec.get("cost_mode"):
        apply_import_costs(iid, rec, autofill=bool(rec.get("autofill")))
    for fid, fval in fvals.items():
        cur = q("SELECT id FROM item_field_values WHERE item_id=? AND field_id=?", (iid, fid), one=True)
        if cur:
            ex("UPDATE item_field_values SET value=? WHERE id=?", (fval, cur["id"]))
        else:
            ex("INSERT INTO item_field_values(item_id,field_id,value) VALUES(?,?,?)", (iid, fid, fval))
    row = q("SELECT invoice_id FROM items WHERE id=?", (iid,), one=True)
    return iid, (row["invoice_id"] if row else None), is_new


def h_items_import_post(c):
    """مرحله 1: فایل خوانده می‌شود و «پیش‌نمایش» نشان داده می‌شود (بدون ثبت)."""
    r = need(c.user, "item")
    if r:
        return r
    raw = c.form.get("__file", b"") or c.form.get("csv", "")
    if not (raw.strip() if isinstance(raw, str) else raw.strip()):
        return msg_ok(c, "/items/import", "محتوایی برای پردازش نبود.")
    try:
        rows = sheet_rows(raw, "file.xlsx" if raw[:2] == b"PK" else "")
    except RuntimeError as e:
        return msg_ok(c, "/items/import", str(e))
    if not rows:
        return msg_ok(c, "/items/import", "فایل خالی بود.")
    parsed = parse_import_rows(rows)
    if not parsed:
        return msg_ok(c, "/items/import", "هیچ سطری در فایل پیدا نشد.")
    ex("DELETE FROM import_batches WHERE created_at < datetime('now','-1 day')")
    token = secrets.token_hex(10)
    pin = c.gi("pin_invoice") or None      # ورود داخل یک فاکتور مشخص
    payload = {"rows": parsed, "pin": pin, "unknown": unknown_cost_columns(rows)}
    ex("INSERT INTO import_batches(token,kind,payload) VALUES(?,?,?)",
       (token, "items", json.dumps(payload, ensure_ascii=False)))
    return ("redirect", "/items/import/preview?t=" + token)


def _looks_number(txt):
    try:
        float(db_text_number(txt).replace("٫", "."))
        return True
    except ValueError:
        return False


def unknown_cost_columns(rows):
    """ستون‌هایی که نه مشخصات تانکرند و نه قلم هزینه شناخته‌شده، ولی عدد دارند.

    این‌ها در پیش‌نمایش نشان داده می‌شوند تا کاربر خودش بگوید هر ستون کدام قلم هزینه است
    (دلیل اصلی «قیمت‌های فایل ثبت نمی‌شد» همین ستون‌های ناشناخته بود).
    """
    header = [str(x) for x in rows[0]]
    roles = detect_roles(header)
    start = 1 if sum(1 for x in roles if x) >= 2 else 0
    if not start:
        return []
    out = []
    for i, h in enumerate(header):
        if i < len(roles) and roles[i]:
            continue
        vals = []
        for r in rows[start:start + 40]:
            if i < len(r) and str(r[i]).strip():
                vals.append(str(r[i]).strip())
        if not vals:
            continue
        if not any(_looks_number(v) for v in vals):
            continue
        out.append({"i": i, "h": header[i] or ("ستون %d" % (i + 1)), "v": "، ".join(vals[:3])})
    return out


def unknown_cols_panel(pay):
    """پنل «این ستون‌های فایل را به کدام قلم هزینه وصل کنم؟»"""
    unk = (pay.get("unknown") if isinstance(pay, dict) else None) or []
    if not unk:
        return ""
    opts = ['<option value="">— نادیده بگیر —</option>']
    for t in q("SELECT * FROM cost_types WHERE active=1 ORDER BY sort,id"):
        sides = ["customer", "producer"] if t["side"] == "both" else [t["side"]]
        for sd in sides:
            opts.append('<option value="%d|%s">%s — سمت %s (واحد %s)</option>'
                        % (t["id"], sd, esc(t["name"]),
                           "مشتری" if sd == "customer" else "محصول‌کننده",
                           {"AFN": "افغانی", "USD": "دالری", "KG": "کیلو"}.get(t["currency"], t["currency"])))
    opt_html = "".join(opts)
    rows = "".join(
        '<tr><td>%s</td><td class="mut" style="direction:ltr;text-align:left">%s</td>'
        '<td><select name="map_%d" style="width:auto;max-width:100%%">%s</select></td></tr>'
        % (esc(u["h"]), esc(u["v"]), int(u["i"]), opt_html) for u in unk)
    return ('<div class="card"><h2>ستون‌هایی که خودکار شناخته نشدند (%d)</h2>'
            '<p class="mut">این ستون‌ها در فایل عدد دارند ولی نامشان با هیچ قلم هزینه‌ای جور نشد. '
            'قلم هزینه‌اش را انتخاب کنید تا مقدار فایل روی همان قلم بنشیند؛ اگر «نادیده بگیر» بماند، '
            'هیچ چیزی از این ستون ثبت نمی‌شود.</p>'
            '<table class="tbl"><tr><th>نام ستون در فایل</th><th>نمونه مقدار</th><th>کدام قلم هزینه؟</th></tr>'
            '%s</table></div>' % (len(unk), rows))


def h_items_import_preview(c):
    """مرحله 2: پیش‌نمایش، انتخاب/رد کردن سطرها و تأیید نهایی."""
    r = need(c.user, "item")
    if r:
        return r
    token = c.query.get("t", "")
    b = q("SELECT * FROM import_batches WHERE token=?", (token,), one=True)
    if not b:
        return ("html", layout(c.user, "پیش‌نمایش",
                              '<div class="err">این فایل منقضی شده یا پیدا نشد؛ لطفاً دوباره بارگذاری کنید.</div>'
                              '<div class="actions"><a class="btn" href="/items/import">بارگذاری دوباره</a></div>'))
    pay = json.loads(b["payload"])
    rows = pay["rows"] if isinstance(pay, dict) else pay
    pin = (pay.get("pin") if isinstance(pay, dict) else None) or 0
    back_url = "/invoices/%d" % pin if pin else "/items"
    n_ok = sum(1 for x in rows if not x["errors"])
    n_bad = len(rows) - n_ok
    n_upd = sum(1 for x in rows if not x["errors"] and x["exists"])
    tbl = []
    for i, x in enumerate(rows):
        good = not x["errors"]
        st = ("<span class='pill g'>آماده</span>" if good else
              "<span class='pill r'>رد شد</span>")
        if good and x["exists"]:
            st = "<span class='pill y'>به‌روزرسانی</span>"
        tbl.append(dict(
            chk='<input type="checkbox" name="sel" form="imp" value="%d" data-amt="0"%s%s>'
                % (i, " checked" if good else "", "" if good else " disabled"),
            line=x["line"], date=esc(x["date"] or "—"), wb=esc(x["waybill_no"] or "—"),
            pl=esc(x["plate"] or "—"), drv=esc(x["driver"] or "—"),
            own=esc(x.get("owner") or "—"),
            w=money(x["wbw"]), pw=money(x["pw"]), cells=x["n_cells"],
            st=st + ("" if good else '<div class="mut" style="font-size:11.5px">%s</div>'
                     % esc("، ".join(x["errors"])))))
    head = ('<div class="%s">%s تانکر در فایل شناسایی شد: %d سطر آماده ورود%s%s.</div>'
            % ("ok" if n_ok else "err", money(len(rows)), n_ok,
               ("، %d سطر برای تانکرهای موجود (به‌روزرسانی می‌شوند)" % n_upd) if n_upd else "",
               ("، %d سطر رد شد (بدون پلاک/وزن یا تاریخ نادرست)" % n_bad) if n_bad else ""))
    if pin:
        head += ('<div class="ok">این سطرها در فاکتور %s ثبت می‌شوند.</div>'
                 % esc((q("SELECT number FROM invoices WHERE id=?", (pin,), one=True) or
                        {"number": str(pin)})["number"]))
    body = ('<h1>پیش‌نمایش ورود گروهی تانکرها</h1><div class="card">' + head +
            '<p class="mut">هیچ چیزی هنوز ثبت نشده است. سطرهایی را که نمی‌خواهید وارد کنید، تیک‌شان را بردارید '
            'و بعد «ورود» را بزنید. سطرهای ناقص (بدون پلاک یا وزن یا با تاریخ نادرست) خودکار غیرفعال‌اند.</p>'
            '<p class="mut"><b>قاعده ثبت:</b> هر قلمی که ستونش در فایل باشد دقیقاً با <b>همان عدد فایل</b> ثبت '
            'می‌شود (خانه خالی = صفر). اقلامی که در قرارداد توافق شده‌اند — کرایه افغانی/دالری، کمیسیون جواز، '
            'کمیسیون بارچالان، کمیسیون صراف، متفرقه افغانی/دالری، هزینه فی تن دالری/افغانی، اسکورت و باسکول — '
            '<b>همیشه از قرارداد</b> گرفته می‌شوند (بعد از ثبت می‌توانید دستی عوض کنید). اگر می‌خواهید '
            'ستون‌های خالی با محاسبه خودکار پر شوند نه صفر، تیک «ستون‌های خالی خودکار محاسبه شوند» را بزنید.</p>'
            '<form id="imp" method="post" action="/items/import/commit" class="actions bulkbar">'
            '<input type="hidden" name="token" value="%s">'
            '<input type="hidden" name="back" value="%s">'
            '<button type="button" class="btn gray sm" onclick="return bkCheckAll(\'imp\', true)">انتخاب همه</button>'
            '<button type="button" class="btn gray sm" onclick="return bkCheckAll(\'imp\', false)">هیچ‌کدام</button>'
            '<span class="pill" data-count="imp" data-count-form="imp">…</span>'
            '<label class="chk-inline" title="پیش‌فرض: خالی = صفر">'
            '<input type="checkbox" name="autofill" value="1" style="width:auto"> '
            'ستون‌های خالی خودکار محاسبه شوند</label>'
            '<button class="btn">ورود تانکرهای انتخاب‌شده</button>'
            '<a class="btn gray" href="/items/import">فایل دیگر</a>'
            '<a class="btn gray" href="%s">انصراف</a></form>'
            % (esc(token), esc(back_url), esc(back_url)) + unknown_cols_panel(pay) +
            rows_to_table(tbl, [("chk", "", "", True), ("line", "سطر", "", True),
                                       ("date", "تاریخ"), ("wb", "بارنامه"), ("pl", "ترانزیت"),
                                       ("drv", "راننده"), ("own", "مالک بار"), ("w", "وزن بارنامه", "num"),
                                       ("pw", "وزن محصولی", "num"), ("cells", "خانه هزینه", "num"),
                                       ("st", "وضعیت", "", True)]) + "</div>")
    return ("html", layout(c.user, "پیش‌نمایش ورود گروهی", body, "/items",
                           crumbs=[("تانکرها", "/items"), ("ورود گروهی", "/items/import"),
                                   ("پیش‌نمایش", None)]))


def apply_column_mapping(rec, mapping):
    """ستون‌های ناشناخته‌ای که کاربر در پیش‌نمایش به یک قلم هزینه وصل کرده است."""
    extra = rec.get("extra") or {}
    cells = [list(x) for x in (rec.get("cells") or [])]
    file_costs = [list(x) for x in (rec.get("file_costs") or [])]
    for i_str, (ct_id, side) in mapping.items():
        val = extra.get(str(i_str))
        if val is None or str(val).strip() == "":
            continue
        try:
            num = float(db_text_number(val).replace("٫", "."))
        except ValueError:
            continue
        cells = [c for c in cells if not (int(c[0]) == ct_id and c[1] == side)]
        cells.append([ct_id, side, num])
        if [ct_id, side] not in [[int(a), b] for a, b in file_costs]:
            file_costs.append([ct_id, side])
        rec["cost_mode"] = True
    rec["cells"], rec["file_costs"] = cells, file_costs


def h_items_import_commit(c):
    """مرحله 3: ثبت سطرهای انتخاب‌شده."""
    r = need(c.user, "item")
    if r:
        return r
    token = c.g("token")
    b = q("SELECT * FROM import_batches WHERE token=?", (token,), one=True)
    if not b:
        return msg_ok(c, "/items/import", "این فایل منقضی شد؛ دوباره بارگذاری کنید.")
    pay = json.loads(b["payload"])
    pin = (pay.get("pin") if isinstance(pay, dict) else None) or 0
    rows = pay["rows"] if isinstance(pay, dict) else pay
    pin_number = ""
    if pin:
        _pi = q("SELECT number FROM invoices WHERE id=?", (pin,), one=True)
        pin_number = _pi["number"] if _pi else ""
    sel = [int(x) for x in c.form.get("sel", "").split(",") if x.strip().isdigit()]
    if not sel:
        return msg_ok(c, "/items/import/preview?t=" + token, "هیچ سطری انتخاب نشده بود.")
    autofill = c.g("autofill") == "1"     # پیش‌فرض: خالی = صفر
    mapping = {}
    for k in list(c.form.keys()):
        if not k.startswith("map_"):
            continue
        v = c.form.get(k) or ""
        if "|" not in v:
            continue
        ct_s, sd = v.split("|", 1)
        if ct_s.isdigit() and sd in ("customer", "producer"):
            mapping[k[4:]] = (int(ct_s), sd)
    n_new = n_upd = n_cells = n_err = 0
    touched = set()
    for idx in sel:
        if idx < 0 or idx >= len(rows):
            continue
        rec = dict(rows[idx])
        if pin_number:                     # همه سطرها به همین فاکتور وصل می‌شوند
            rec["vals"] = dict(rec["vals"])
            rec["vals"]["invoice"] = pin_number
        rec["autofill"] = autofill            # ستون‌های خالی خودکار محاسبه شوند؟
        if mapping:
            apply_column_mapping(rec, mapping)
        if rec["errors"]:
            n_err += 1
            continue
        try:
            iid, inv_id, is_new = import_one_row(rec, c.user["id"])
            n_cells += len(rec["cells"]) + len(rec["fvals"])
            if is_new:
                n_new += 1
            else:
                n_upd += 1
            if inv_id:
                touched.add(inv_id)
        except Exception:
            n_err += 1
    for inv_id in touched:
        calc.recalc_invoice(inv_id)
    ex("DELETE FROM import_batches WHERE token=?", (token,))
    if pin:
        calc.recalc_invoice(pin)
        return msg_ok(c, "/invoices/%d" % pin,
                      "ورود انجام شد: %d تانکر جدید، %d به‌روزرسانی، %d خانه هزینه/مشخصات در فاکتور %s ثبت شد%s."
                      % (n_new, n_upd, n_cells, pin_number, ("، %d سطر رد شد" % n_err) if n_err else ""))
    return msg_ok(c, "/items", "ورود انجام شد: %d تانکر جدید، %d به‌روزرسانی، %d خانه هزینه/مشخصات ثبت شد%s. "
                             "ستون‌های خالی: %s."
                  % (n_new, n_upd, n_cells, ("، %d سطر رد شد" % n_err) if n_err else "",
                     "محاسبه خودکار" if autofill else "صفر"))


# ---------------- تنظیمات فاکتور و سربرگ ----------------
COMPANY_KEYS = [("company_name", "نام شرکت"), ("company_phone", "شماره تماس"),
                ("company_email", "ایمیل"), ("company_address", "آدرس"),
                ("invoice_title", "عنوان فاکتور"), ("footer_text", "متن فوتر")]


def get_lock_date():
    """تاریخی که اسناد تا آن قفل شده‌اند (جلالی) یا رشته خالی."""
    r = q("SELECT value FROM settings WHERE key='lock_date'", one=True)
    return ((r["value"] if r else "") or "").strip()


def period_locked(d):
    """آیا تاریخ داده‌شده در دوره بسته‌شده است؟"""
    lk = get_lock_date()
    if not lk:
        return False
    try:
        return J.key(J.parse(d)) <= J.key(J.parse(lk))
    except Exception:
        return False


def lock_error(c, d, back="/"):
    return ("html", layout(c.user, "دوره قفل است",
                           '<div class="err">دوره مالی تا تاریخ %s بسته شده و ثبت/تغییر سند در آن مجاز نیست. '
                           'اگر لازم است، از «تنظیمات فاکتور» تاریخ قفل را عقب ببرید.</div>'
                           '<div class="actions"><a class="btn gray" href="%s">بازگشت</a></div>'
                           % (esc(get_lock_date()), esc(back))))


def settings_dict():
    return {r["key"]: (r["value"] or "") for r in q("SELECT * FROM settings")}


def set_setting(k, v):
    ex("INSERT OR REPLACE INTO settings(key,value) VALUES(?,?)", (k, v))


def h_backup_download(c):
    """دانلود یک نسخه سالم از دیتابیس (فقط مدیر) — با sqlite backup API."""
    r = need(c.user, "settings")
    if r:
        return r
    import sqlite3 as _s
    import tempfile
    from db import DB_PATH
    tmp = os.path.join(tempfile.gettempdir(), "barchalani-backup-%d.db" % os.getpid())
    src = _s.connect(DB_PATH)
    dst = _s.connect(tmp)
    with dst:
        src.backup(dst)
    dst.close()
    src.close()
    with open(tmp, "rb") as f:
        data = f.read()
    try:
        os.remove(tmp)
    except OSError:
        pass
    stamp = J.fmt(J.today_j()).replace("/", "-")
    return ("raw", ("application/x-sqlite3", data, "attachment; filename=barchalani-%s.db" % stamp))


def h_settings(c):
    r = need(c.user, "settings")
    if r:
        return r
    st = settings_dict()
    logo = st.get("logo", "")
    prev = ""
    if logo:
        prev = ('<div class="f"><label>لوگوی فعلی</label>'
                '<img src="%s" style="max-height:80px;background:#fff;border:1px solid #e2e8f0;'
                'border-radius:8px;padding:6px"><br>'
                '<label style="margin-top:8px;color:#b91c1c"><input type="checkbox" name="remove_logo" '
                'value="1" style="width:auto"> حذف لوگو</label></div>' % logo)
    else:
        prev = '<p class="mut">لوگویی ثبت نشده است.</p>'
    body = ('<h1>تنظیمات سربرگ و فوتر فاکتور</h1><div class="card">'
            '<form method="post" action="/settings/save" enctype="multipart/form-data">'
            '<div class="form-grid">'
            + txt("app_name", "نام برنامه (روی نوار بالا)", st.get("app_name", DEFAULT_APP_NAME),
                  hint="مثلاً «حسابداری ریشه» — این نام با لوگوی شرکت در فاکتور فرق دارد.")
            + "".join(txt(k, lbl, st.get(k, "")) for k, lbl in COMPANY_KEYS)
            + ('<div class="f"><label>مدت نگهداری تاریخچه فعالیت‌ها</label><select name="activity_keep">'
               + "".join('<option value="%s"%s>%s</option>' % (
                   m, " selected" if activity_keep_months() == m else "", esc(lbl))
                   for m, lbl in ACTIVITY_KEEP_OPTIONS)
               + '</select><div class="mut">ردیف‌های قدیمی‌تر از این مدت روزی یک بار خودکار پاک می‌شوند؛ '
                 '«نگه‌داشتن همه» پاک‌سازی خودکار را خاموش می‌کند.</div></div>')
            + txt("lock_date", "قفل اسناد تا تاریخ (جلالی)", st.get("lock_date", ""),
                  hint="مثلاً 1405/06/31 — ثبت و تغییر فاکتور، تانکر و روزنامه تا این تاریخ بسته می‌شود. خالی = بدون قفل")
            + '</div><div class="f"><label>لوگوی شرکت (PNG، JPG یا SVG)</label>'
              '<input type="file" name="logo" accept="image/png,image/jpeg,image/svg+xml" style="width:auto"></div>'
            + prev +
            '<div class="actions"><button class="btn">ذخیره تنظیمات</button>'
            '<a class="btn gray" href="/invoices">فاکتورها</a>'
            '<a class="btn gray" href="/settings/backup.db">دانلود بکاپ دیتابیس</a></div></form></div>'
            '<div class="card"><h2>بکاپ خودکار</h2><p class="mut">روی سرور یک بار این را در crontab بگذارید تا هر شب '
            'بکاپ گرفته و 30 نسخه آخر نگه داشته شود:</p>'
            '<pre style="background:#0f172a;color:#e2e8f0;padding:10px;border-radius:8px;overflow:auto;direction:ltr">'
            '0 2 * * *  /path/to/barchalani/backup.sh >> /var/log/barchalani-backup.log 2>&1</pre>'
            '<p class="mut">بازگردانی: فایل بکاپ را به جای data/barchalani.db بگذارید و سرور را دوباره اجرا کنید.</p></div>')
    return ("html", layout(c.user, "تنظیمات فاکتور", body, "/settings", c.query.get("msg")))


def h_settings_save(c):
    r = need(c.user, "settings")
    if r:
        return r
    for k, _ in COMPANY_KEYS:
        set_setting(k, c.g(k))
    set_setting("app_name", (c.g("app_name") or "").strip() or DEFAULT_APP_NAME)
    keep = (c.g("activity_keep") or "0").strip()
    set_setting("activity_keep", keep if keep in ("0", "1", "3", "6", "12") else "0")
    lk = c.g("lock_date").strip()
    if lk:
        try:
            lk = J.fmt(J.parse(lk))
        except Exception:
            return msg_ok(c, "/settings", "تاریخ قفل معتبر نیست (نمونه: 1405/06/31).")
    set_setting("lock_date", lk)
    if c.g("remove_logo"):
        set_setting("logo", "")
    raw = c.form.get("__logo") or b""
    if raw:
        if len(raw) > 900_000:
            return msg_ok(c, "/settings", "لوگو بزرگ است (بیشتر از 900 کیلوبایت) — کوچک‌تر کنید.")
        import base64
        head = raw[:16]
        mime = "image/png"
        if head[:2] == b"\xff\xd8":
            mime = "image/jpeg"
        elif head[:3] == b"GIF":
            mime = "image/gif"
        elif b"<svg" in raw[:400].lower():
            mime = "image/svg+xml"
        set_setting("logo", "data:%s;base64,%s" % (mime, base64.b64encode(raw).decode()))
    return msg_ok(c, "/settings", "تنظیمات ذخیره شد.")


# ---------------- سمت محصول‌کننده ----------------
def h_producer_zero(c, iid):
    r = need(c.user, "cost")
    if r:
        return r
    ex("UPDATE item_costs SET amount_afn=0, amount_usd=0, manual=1 WHERE item_id=? AND side='producer'",
       (int(iid),))
    inv = q("SELECT invoice_id FROM items WHERE id=?", (int(iid),), one=True)
    calc.recalc_invoice(inv["invoice_id"] if inv else None)
    return msg_ok(c, "/items/%s" % iid, "همه اقلام سمت محصول‌کننده صفر شد.")


def h_customer_zero(c, iid):
    r = need(c.user, "cost")
    if r:
        return r
    iid = int(iid)
    ex("UPDATE item_costs SET amount_afn=0, amount_usd=0, qty_kg=0, manual=1 "
       "WHERE item_id=? AND side='customer'", (iid,))
    inv = q("SELECT invoice_id FROM items WHERE id=?", (iid,), one=True)
    calc.recalc_invoice(inv["invoice_id"] if inv else None)
    return msg_ok(c, "/items/%s" % iid, "همه اقلام سمت مشتری صفر شد.")


def h_producer_copy(c, iid):
    r = need(c.user, "cost")
    if r:
        return r
    iid = int(iid)
    for row in q("""SELECT * FROM item_costs WHERE item_id=? AND side='customer'""", (iid,)):
        p = q("""SELECT * FROM item_costs WHERE item_id=? AND cost_type_id=? AND side='producer'""",
              (iid, row["cost_type_id"]), one=True)
        if p:
            ex("UPDATE item_costs SET amount_afn=?, amount_usd=?, manual=1 WHERE id=?",
               (row["amount_afn"], row["amount_usd"], p["id"]))
        else:
            ex("""INSERT INTO item_costs(item_id,cost_type_id,side,amount_afn,amount_usd,qty_kg,manual)
                  VALUES(?,?,'producer',?,?,0,1)""",
               (iid, row["cost_type_id"], row["amount_afn"], row["amount_usd"]))
    inv = q("SELECT invoice_id FROM items WHERE id=?", (iid,), one=True)
    calc.recalc_invoice(inv["invoice_id"] if inv else None)
    return msg_ok(c, "/items/%d" % iid, "هزینه‌های مشتری به سمت محصول‌کننده کپی شد.")


# ---------------- ورود گروهی هزینه‌ها از اکسل ----------------
PRODUCER_SUFFIX = " (محصول‌کننده)"


def cost_columns():
    cols = []
    for t in q("SELECT * FROM cost_types WHERE active=1 ORDER BY sort,id"):
        if t["side"] in ("customer", "both"):
            cols.append((t["name"], t, "customer"))
        if t["side"] in ("producer", "both"):
            cols.append((t["name"] + PRODUCER_SUFFIX, t, "producer"))
    return cols


def h_costs_import(c):
    """صفحه قدیمی «ورود گروهی هزینه‌ها» — به داخل فاکتور منتقل شده است."""
    r = need(c.user, "cost")
    if r:
        return r
    return msg_ok(c, "/invoices",
                  "«ورود گروهی هزینه‌ها» به داخل فاکتور منتقل شد: فاکتور را باز کنید و از دکمه "
                  "«ورود گروهی هزینه‌ها (اکسل)» استفاده کنید؛ آنجا تانکرها با تاریخ + شماره بارنامه "
                  "+ شماره ترانزیت شناخته می‌شوند.")


def h_template_xlsx(c):
    r = need(c.user, "item")
    if r:
        return r
    cols, sample = template_cols()
    n_extra = len(item_field_defs())
    widths = [13, 12, 16, 14, 12, 14, 13, 13, 14, 18, 18, 14] + \
             [max(13, 16) for _ in range(n_extra)] + \
             [max(11, min(26, len(n) + 4)) for n in cols[12 + n_extra:]]
    data = xlsx_bytes(cols, sample, widths=widths, title="تانکرها و هزینه‌ها")
    return ("raw", ("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", data,
                    "attachment; filename=items-template.xlsx"))


def h_costs_template_xlsx(c):
    r = need(c.user, "cost")
    if r:
        return r
    cols = cost_columns()
    widths = [14] + [max(12, min(26, len(n) + 4)) for n, _, _ in cols]
    data = xlsx_bytes(["شماره_بارنامه"] + [n for n, _, _ in cols],
                      ["10225"] + ["" for _ in cols], widths=widths, title="هزینه‌ها")
    return ("raw", ("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", data,
                    "attachment; filename=costs-template.xlsx"))


def h_costs_template(c):
    r = need(c.user, "cost")
    if r:
        return r
    buf = io.StringIO()
    w = csv.writer(buf)
    cols = cost_columns()
    w.writerow(["شماره_بارنامه"] + [name for name, _, _ in cols])
    sample_item = q("SELECT waybill_no FROM items WHERE waybill_no IS NOT NULL ORDER BY id DESC LIMIT 1", one=True)
    w.writerow([sample_item["waybill_no"] if sample_item else "10225"] + ["" for _ in cols])
    data = ("\ufeff" + buf.getvalue()).encode("utf-8")
    return ("raw", ("text/csv; charset=utf-8", data, "attachment; filename=costs-template.csv"))


COST_KEY_COLS = ["تاریخ", "شماره_بارنامه", "ترانزیت"]
# ستون‌های اطلاعاتی که همراه فایل می‌آیند و اگر عوض شوند روی تانکر اعمال می‌شوند
COST_EXTRA_COLS = ["وزن_بارنامه", "وزن_محصولی"]


def item_transit(it):
    """شماره ترانزیت تانکر — در این سیستم همان پلاک (پلیت موتر) است؛ اگر نبود، شماره استعلام."""
    return (it["plate"] or "") if ("plate" in it.keys() and it["plate"]) else ((it["inquiry_no"] or "")
                                                                              if "inquiry_no" in it.keys() else "")


def item_transit(it):
    """شماره ترانزیت تانکر — در این سیستم همان پلاک (پلیت موتر) است؛ اگر نبود شماره استعلام."""
    keys = it.keys() if hasattr(it, "keys") else {}
    if "plate" in keys and it["plate"]:
        return it["plate"]
    if "inquiry_no" in keys and it["inquiry_no"]:
        return it["inquiry_no"]
    return ""


def inv_costs_export(inv):
    """فایل اکسل هزینه‌های یک فاکتور — همان فایلی که بعد از ویرایش دوباره وارد می‌شود."""
    ids = [r["id"] for r in q("SELECT id FROM items WHERE invoice_id=? AND COALESCE(deleted_at,'')='' "
                              "ORDER BY date, id", (inv["id"],))]
    cols = cost_columns()
    header = COST_KEY_COLS + list(COST_EXTRA_COLS) + [n for n, _, _ in cols]
    rows = []
    for iid in ids:
        it = q("SELECT * FROM items WHERE id=?", (iid,), one=True)
        cells = q("SELECT * FROM item_costs WHERE item_id=?", (iid,))
        by = {(c["cost_type_id"], c["side"]): c for c in cells}
        row = [it["date"] or "", it["waybill_no"] or "", item_transit(it),
               float(it["waybill_weight"] or 0), float(it["product_weight"] or 0)]
        for _n, ct, side in cols:
            c = by.get((ct["id"], side))
            if not c:
                row.append("")
            elif ct["currency"] == "USD":
                row.append(float(c["amount_usd"] or 0))
            elif ct["currency"] == "KG":
                row.append(float(c["qty_kg"] or 0))
            else:
                row.append(float(c["amount_afn"] or 0))
        rows.append(row)
    widths = [13, 15, 14, 14, 14] + [max(12, min(26, len(n) + 4)) for n, _, _ in cols]
    wb = Workbook()
    ws = wb.active
    ws.title = ("هزینه‌های " + str(inv["number"]))[:30]
    ws.sheet_view.rightToLeft = True
    ws.append(header)
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="0D6B7A")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for r in rows:
        ws.append(r)
    for i, w_ in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w_
    ws.freeze_panes = "A2"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def h_invoice_costs(c, iid):
    """ورود گروهی هزینه‌های تانکرهای یک فاکتور (اکسل) — با کلید سه‌گانه."""
    u = c.user
    if not u:
        return ("redirect", "/login")
    if not (can(u, "cost") or can(u, "invoice")):
        return need(u, "cost")
    inv = q("SELECT * FROM invoices WHERE id=?", (int(iid),), one=True)
    if not inv:
        return ("html", layout(u, "یافت نشد", '<div class="err">فاکتور وجود ندارد.</div>'))
    items = q("SELECT * FROM items WHERE invoice_id=? AND COALESCE(deleted_at,'')='' ORDER BY date, id",
              (inv["id"],))
    key_rows = [dict(d=esc(it["date"] or ""), wb=esc(it["waybill_no"] or "—"),
                     tr=esc(item_transit(it) or "—"))
                for it in items]
    locked = "" if not inv["closed"] else (
        '<div class="err">این فاکتور بسته است؛ برای تغییر هزینه‌ها اول آن را باز کنید.</div>')
    form_upload = "" if inv["closed"] else (
        '<form method="post" action="/invoices/%d/costs/import" enctype="multipart/form-data">'
        '<div class="f"><label>فایل اکسل (xlsx) یا CSV</label>'
        '<input type="file" name="file" accept=".xlsx,.xlsm,.csv,.txt" style="width:auto"></div>'
        '<div class="actions"><button class="btn">بارگذاری و اعمال هزینه‌ها</button></div></form>'
        '<p class="mut" style="margin-top:10px">یا محتوای CSV را اینجا بچسبانید:</p>'
        '<form method="post" action="/invoices/%d/costs/import">'
        '<div class="f"><textarea name="csv" rows="8" placeholder="تاریخ,شماره_بارنامه,ترانزیت,فواید عامه,'
        'محصولی (محصول‌کننده)"></textarea></div>'
        '<div class="actions"><button class="btn gray">پردازش متن</button></div></form>'
        % (inv["id"], inv["id"]))
    body = ('<h1>ورود گروهی هزینه‌های فاکتور %s</h1>' % esc(inv["number"])
            + locked +
            '<div class="card"><h2>چطور کار می‌کند؟</h2>'
            '<p class="mut">۱) فایل اکسل هزینه‌های <b>همین فاکتور</b> را بگیرید (ستون‌ها با مقادیر فعلی پر است). '
            '۲) در اکسل اصلاح کنید. ۳) همان فایل را همین‌جا بارگذاری کنید. '
            'هر تانکر با <b>تاریخ + شماره بارنامه + شماره ترانزیت</b> شناخته می‌شود — اگر این سه با هم '
            'هم‌خوانی نداشته باشند یا در این فاکتور نباشند، آن سطر <b>رد می‌شود</b> (شماره بارنامه تنها کافی نیست). '
            'خانه خالی یعنی «این هزینه را دست نزن». هزینه‌هایی که وارد می‌کنید «دستی» ثبت می‌شوند و بازمحاسبه '
            'بعدی آن‌ها را تغییر نمی‌دهد. ستون «ترانزیت» همان <b>پلاک</b> تانکر است — ستون جداگانه‌ای برای پلاک '
            'وجود ندارد. ستون‌های <b>وزن_بارنامه</b> و <b>وزن_محصولی</b> هم اگر عوض شوند، روی خود تانکر اصلاح '
            'می‌شوند.</p>'
            '<div class="actions">'
            '<a class="btn" href="/invoices/%d/costs.xlsx">دانلود اکسل هزینه‌های این فاکتور</a>'
            '<a class="btn gray" href="/invoices/%d/xlsx">اکسل کامل فاکتور (تانکرها و هزینه‌ها)</a>'
            '<a class="btn gray" href="/invoices/%d">بازگشت به فاکتور</a></div></div>'
            '<div class="card"><h2>کلیدهای تانکرهای این فاکتور (%d تانکر)</h2>'
            '<p class="mut">این‌ها همان مقدارهایی هستند که باید در سه ستون اول فایل باشند.</p>'
            % (inv["id"], inv["id"], inv["id"], len(items))
            + rows_to_table(key_rows, [("d", "تاریخ"), ("wb", "شماره بارنامه"),
                                       ("tr", "ترانزیت (پلاک)")], empty="این فاکتور تانکر ندارد.")
            + '</div>'
            '<div class="card"><h2>بارگذاری فایل اصلاح‌شده</h2>' + (form_upload or '<p class="mut">—</p>')
            + '</div>')
    crumbs = [("فاکتورها", "/invoices"), (inv["number"], "/invoices/%d" % inv["id"]), ("ورود گروهی هزینه‌ها", None)]
    return ("html", layout(u, "ورود گروهی هزینه‌ها", body, "/invoices",
                           c.query.get("msg"), crumbs=crumbs))


def h_invoice_costs_xlsx(c, iid):
    """دانلود اکسل هزینه‌های فاکتور (برای ویرایش در اکسل)."""
    u = c.user
    if not u:
        return ("redirect", "/login")
    if not (can(u, "cost") or can(u, "invoice")):
        return need(u, "cost")
    inv = q("SELECT * FROM invoices WHERE id=?", (int(iid),), one=True)
    if not inv:
        return ("html", layout(u, "یافت نشد", '<div class="err">فاکتور وجود ندارد.</div>'))
    data = inv_costs_export(inv)
    fname = ("costs-%s.xlsx" % (inv["number"] or inv["id"])).replace("/", "-")
    return ("raw", (XLSX_CT, data, "attachment; filename=%s" % fname))


def _key_text(v):
    """متن کلید: ارقام فارسی→لاتین، حذف فاصله اضافه و نیم‌فاصله."""
    return str(v or "").replace("\u200c", " ").replace(" ", "").strip().lower()


def _key_date(v):
    """تاریخ شمسی به شکل استاندارد 1405/03/11 (اگر نشد، خودِ متن)."""
    txt = str(v or "").strip()
    if not txt:
        return ""
    try:
        return J.fmt(J.parse(txt))
    except Exception:
        return _key_text(txt)


def match_invoice_item(inv_id, date_val, waybill, transit):
    """تانکر این فاکتور را با کلید سه‌گانه (تاریخ + بارنامه + ترانزیت) پیدا می‌کند."""
    rows = q("SELECT * FROM items WHERE invoice_id=? AND COALESCE(deleted_at,'')=''", (int(inv_id),))
    d = _key_date(date_val)
    wb = _key_text(waybill)
    tr = _key_text(transit)
    hits = []
    for r in rows:
        if _key_date(r["date"]) != d or _key_text(r["waybill_no"]) != wb:
            continue
        if tr in (_key_text(r["plate"]), _key_text(r["inquiry_no"])):
            hits.append(r)
    return hits


def h_invoice_costs_import(c, iid):
    """اعمال فایل هزینه‌ها روی تانکرهای یک فاکتور، با تطبیق سه‌گانه."""
    u = c.user
    if not u:
        return ("redirect", "/login")
    if not (can(u, "cost") or can(u, "invoice")):
        return need(u, "cost")
    inv = q("SELECT * FROM invoices WHERE id=?", (int(iid),), one=True)
    if not inv:
        return ("html", layout(u, "یافت نشد", '<div class="err">فاکتور وجود ندارد.</div>'))
    back = "/invoices/%d/costs" % inv["id"]
    if inv["closed"]:
        return msg_ok(c, back, "این فاکتور بسته است؛ اول آن را باز کنید.")
    raw = c.form.get("__file", b"") or c.form.get("csv", "")
    if not (raw.strip() if isinstance(raw, str) else raw.strip()):
        return msg_ok(c, back, "فایلی انتخاب نشد.")
    try:
        rows = sheet_rows(raw, "file.xlsx" if raw[:2] == b"PK" else "")
    except RuntimeError as e:
        return msg_ok(c, back, str(e))
    if not rows:
        return msg_ok(c, back, "فایل خالی بود.")

    header = [_key_text(h) for h in rows[0]]
    # نام‌های جایگزین برای کلیدها
    aliases = {"تاریخ": ("تاریخ",),
               "شماره_بارنامه": ("شماره_بارنامه", "شماره‌بارنامه", "شماره بارنامه", "بارنامه"),
               "ترانزیت": ("ترانزیت", "شماره_ترانزیت", "شماره ترانزیت", "پلاک", "پلیت",
                           "شماره_استعلام", "استعلام"),
               "وزن_بارنامه": ("وزن_بارنامه", "وزن بارنامه", "وزنبارنامه"),
               "وزن_محصولی": ("وزن_محصولی", "وزن محصولی", "وزنمحصولی")}
    pos = {}
    for key, names in aliases.items():
        for i, h in enumerate(header):
            if h in [_key_text(n) for n in names]:
                pos[key] = i
                break
    missing = [k for k in COST_KEY_COLS if k not in pos]
    wpos = {k: pos[k] for k in COST_EXTRA_COLS if k in pos}
    if missing:
        return msg_ok(c, back, "ستون‌های کلیدی در سطر اول پیدا نشد: %s. از فایل اکسل خود فاکتور استفاده کنید."
                      % "، ".join(missing))
    plan, unknown = [], []
    for i, h in enumerate(header):
        if not h or h in [(_key_text(k)) for k in COST_KEY_COLS] or \
                h in [(_key_text(n)) for names in aliases.values() for n in names]:
            continue
        m = match_cost_header(h)
        if m:
            plan.append((i, m[0], m[1]))
        else:
            sample = [db_text_number(r[i]) for r in rows[1:6] if i < len(r) and db_text_number(r[i])]
            if sample:
                unknown.append((h, "، ".join(sample[:3])))
    if not plan:
        return msg_ok(c, back, "هیچ ستون هزینه‌ای در سطر اول شناخته نشد%s."
                      % (("، ستون‌های ناشناخته: " + "، ".join(u[0] for u in unknown)) if unknown else ""))

    n_ok = n_cells = n_weight = 0
    bad = []
    for li, row in enumerate(rows[1:], start=2):
        if not row or not any(str(x).strip() for x in row):
            continue
        def cell(k):
            i = pos[k]
            return row[i] if i < len(row) else ""
        d_raw, wb_raw, tr_raw = cell("تاریخ"), cell("شماره_بارنامه"), cell("ترانزیت")
        if not (_key_text(d_raw) and _key_text(wb_raw)):
            bad.append("سطر %d: تاریخ و شماره بارنامه باید پر باشند" % li)
            continue
        hits = match_invoice_item(inv["id"], d_raw, wb_raw, tr_raw)
        if not hits:
            bad.append("سطر %d: تانکر با این سه کلید در این فاکتور نیست (%s | %s | %s)"
                       % (li, str(d_raw).strip(), str(wb_raw).strip(), str(tr_raw).strip()))
            continue
        if len(hits) > 1:
            bad.append("سطر %d: %d تانکر با همین سه کلید هست — مبهم است، رد شد" % (li, len(hits)))
            continue
        item = hits[0]
        n_ok += 1
        # وزن‌های بارنامه/محصولی (اگر در فایل باشند و عوض شده باشند)
        for wcol, wkey in (("وزن_بارنامه", "waybill_weight"), ("وزن_محصولی", "product_weight")):
            if wcol not in wpos:
                continue
            wi = wpos[wcol]
            if wi >= len(row):
                continue
            wval = db_text_number(row[wi])
            if wval == "":
                continue
            try:
                wnum = float(wval)
            except ValueError:
                bad.append("سطر %d: وزن «%s» عدد نیست" % (li, row[wi]))
                continue
            if abs(float(item[wkey] or 0) - wnum) < 0.0001:
                continue
            ex("UPDATE items SET %s=? WHERE id=?" % wkey, (wnum, item["id"]))
            item = dict(item)
            item[wkey] = wnum
            n_weight += 1
        contract, _it = item_contract(item["id"])
        for idx, ct, side in plan:
            if idx >= len(row):
                continue
            # اقلام توافق‌شده در قرارداد: قیمت از قرارداد، عدد فایل روی آن نوشته نمی‌شود
            if is_contract_row(ct["rule"], side, contract):
                continue
            val = db_text_number(row[idx])
            if val == "":
                continue
            try:
                numv = float(val)
            except ValueError:
                bad.append("سطر %d: مقدار «%s» در ستون %s عدد نیست" % (li, row[idx], ct["name"]))
                continue
            existing = q("SELECT * FROM item_costs WHERE item_id=? AND cost_type_id=? AND side=?",
                         (item["id"], ct["id"], side), one=True)
            cur_val = (existing[{"AFN": "amount_afn", "USD": "amount_usd", "KG": "qty_kg"}.get(
                ct["currency"], "amount_afn")] if existing else 0) or 0
            if existing and abs(float(cur_val) - float(numv)) < 0.0001:
                continue                      # مقدار عوض نشده؛ دست نمی‌زنیم
            set_cost_cell(item["id"], ct, side, numv)
            n_cells += 1
    calc.recalc_invoice(inv["id"])
    msg = "%d تانکر بررسی شد و %d خانه هزینه در فاکتور %s تغییر کرد." % (n_ok, n_cells, inv["number"])
    if n_weight:
        msg += " وزن %d تانکر هم اصلاح شد." % n_weight
    if unknown:
        msg += (" %d ستون شناخته نشد و نادیده گرفته شد (%s) — اگر باید ثبت شوند، نام ستون را با "
                "نام قلم کاتالوگ هزینه یکی کنید یا از «ورود گروهی تانکرها» استفاده کنید."
                % (len(unknown), "، ".join(u[0] for u in unknown[:5])))
    if bad:
        msg += " %d سطر رد شد: %s" % (len(bad), "؛ ".join(bad[:4]) + (" …" if len(bad) > 4 else ""))
    return msg_ok(c, back, msg)


def db_text_number(v):
    """مقدار خانه اکسل → متن عددی (حذف کاما، ارقام فارسی، علامت درصد/واحد)."""
    txt = latinize_digits(str(v or "")).replace(",", "").replace("٬", "").strip()
    for junk in ("افغانی", "دالر", "$", "؋", "کیلو", "kg", "٪", "%"):
        txt = txt.replace(junk, "")
    return txt.strip()


def h_costs_import_post(c):
    r = need(c.user, "cost")
    if r:
        return r
    raw = c.form.get("__file", b"") or c.form.get("csv", "")
    if not (raw.strip() if isinstance(raw, str) else raw.strip()):
        return msg_ok(c, "/items/costs/import", "محتوایی برای پردازش نبود.")
    cols = cost_columns()
    by_header = {name: (t, side) for name, t, side in cols}
    try:
        rows = sheet_rows(raw, "file.xlsx" if raw[:2] == b"PK" else "")
    except RuntimeError as e:
        return msg_ok(c, "/items/costs/import", str(e))
    if not rows:
        return msg_ok(c, "/items/costs/import", "فایل خالی بود.")
    header = [str(x).strip() for x in rows[0]]
    header = [h.strip() for h in header]
    plan = []
    for i, h in enumerate(header[1:], start=1):
        if h in by_header:
            plan.append((i, by_header[h][0], by_header[h][1]))
    if not plan:
        return msg_ok(c, "/items/costs/import", "هیچ ستون هزینه‌ای در سطر اول شناخته نشد.")
    n_rows = n_cells = n_err = 0
    touched = set()
    for row in rows[1:]:
        if not row or not any(str(x).strip() for x in row):
            continue
        key = str(row[0]).strip()
        if not key:
            continue
        item = q("SELECT * FROM items WHERE waybill_no=?", (key,), one=True)
        if not item and key.isdigit():
            item = q("SELECT * FROM items WHERE id=?", (int(key),), one=True)
        if not item:
            n_err += 1
            continue
        n_rows += 1
        for idx, ct, side in plan:
            if idx >= len(row):
                continue
            val = str(row[idx]).replace(",", "").strip()
            if val == "":
                continue
            try:
                num = float(val)
            except ValueError:
                continue
            existing = q("""SELECT * FROM item_costs WHERE item_id=? AND cost_type_id=? AND side=?""",
                         (item["id"], ct["id"], side), one=True)
            if ct["currency"] == "USD":
                afn, usd, kg = (existing["amount_afn"] if existing else 0), num, (existing["qty_kg"] if existing else 0)
            elif ct["currency"] == "KG":
                afn, usd, kg = (existing["amount_afn"] if existing else 0), (existing["amount_usd"] if existing else 0), num
            else:
                afn, usd, kg = num, (existing["amount_usd"] if existing else 0), (existing["qty_kg"] if existing else 0)
            if existing:
                ex("UPDATE item_costs SET amount_afn=?, amount_usd=?, qty_kg=?, manual=1 WHERE id=?",
                   (afn, usd, kg, existing["id"]))
            else:
                ex("""INSERT INTO item_costs(item_id,cost_type_id,side,amount_afn,amount_usd,qty_kg,manual)
                      VALUES(?,?,?,?,?,?,1)""", (item["id"], ct["id"], side, afn, usd, kg))
            n_cells += 1
        touched.add(item["invoice_id"])
    for inv_id in touched:
        if inv_id:
            calc.recalc_invoice(inv_id)
    return msg_ok(c, "/items", "%d تانکر و %d خانه هزینه وارد شد؛ %d سطر پیدا نشد."
                  % (n_rows, n_cells, n_err))


# ---------------- فاکتور چاپی / PDF ----------------
PRINT_CSS = FONT_CSS + """
@page{size:A4;margin:12mm 10mm 16mm}
/* ارقام لاتین (خاموش کردن فرم فارسی ارقام در فونت) */
*{font-feature-settings:"ss01" 0,"ss02" 0;font-variant-numeric:normal}
*{box-sizing:border-box}
body{font-family:Vazirmatn,Tahoma,sans-serif;direction:rtl;color:#111827;margin:0;background:#e5e7eb;font-size:11px}
.tools{position:sticky;top:0;background:#0d6b7a;padding:9px;text-align:center;z-index:9}
.ptn{margin:6px 0 0;padding:6px 8px;background:#fffbeb;border:1px solid #fcd34d;border-radius:6px;
  font-size:10px;color:#7c2d12;line-height:1.7}
.tools button{background:#fff;color:#0d6b7a;border:0;border-radius:8px;padding:7px 22px;font-size:13px;
  font-family:inherit;cursor:pointer;font-weight:700}
.tools .hint{color:#c7ece7;font-size:11px;margin-inline-start:10px}
.sheet{background:#fff;width:210mm;margin:14px auto;padding:12mm 10mm 16mm;box-shadow:0 2px 14px #0002}
.sheet.paged{background:transparent;box-shadow:none;padding:0;width:auto}
/* صفحه‌های چاپی ساخته‌شده توسط جاوااسکریپت */
.page{background:#fff;width:210mm;height:297mm;padding:12mm 10mm 20mm;position:relative;overflow:hidden;
  margin:0 auto 12px;box-shadow:0 2px 14px #0002}
.pcont{font-size:8.6px;color:#0d6b7a;border-bottom:1px solid #0d6b7a44;padding-bottom:3px;
  margin-bottom:5px;display:flex;justify-content:space-between}
.pf{position:absolute;left:10mm;right:10mm;bottom:6mm;border-top:1px solid #cbd5e1;padding-top:3px;
  font-size:8.4px;color:#6b7280;display:flex;justify-content:space-between;gap:10px}
/* سربرگ */
.head{display:flex;flex-wrap:nowrap;justify-content:space-between;align-items:center;gap:10px;
  border-bottom:3px solid #0d6b7a;padding-bottom:8px;margin-bottom:9px;overflow:hidden}
.head .co{display:flex;align-items:center;gap:9px;min-width:0;flex:1 1 0;overflow:hidden}
.head .lg{border:1px solid #cbd5e1;border-radius:9px;padding:4px 6px;background:#f8fafc;flex:0 0 auto}
.head .lg img{display:block;max-height:14mm;max-width:27mm;object-fit:contain}
.head .lg .mono{width:28mm;height:14mm;display:flex;align-items:center;justify-content:center;
  font-weight:700;color:#0d6b7a;font-size:17px}
.head h1{margin:0;font-size:15px;color:#0d6b7a;line-height:1.35;white-space:nowrap;
  overflow:hidden;text-overflow:ellipsis}
.head .c{font-size:9.2px;color:#4b5563;line-height:1.65;margin-top:2px}
.head .ttl{text-align:left;flex:0 1 auto;max-width:56mm;min-width:0}
.head .ttl .band{background:#0d6b7a;color:#fff;font-size:12.5px;font-weight:700;padding:4px 13px;
  border-radius:7px;display:inline-block}
.head .ttl table{margin-top:4px;border-collapse:collapse;margin-inline-start:auto}
.head .ttl td{font-size:9.8px;padding:.5px 0;color:#374151;white-space:nowrap}
.head .ttl td.k{color:#6b7280;padding-inline-end:7px}
.head .ttl td.v{font-weight:700}
.head .ttl .tflag td{color:#b45309;font-size:9px;font-weight:700}
.boxes{display:grid;grid-template-columns:1.25fr 1fr 1.05fr;gap:6px;margin-bottom:8px}
.box{border:1px solid #d1d5db;border-radius:7px;padding:5px 8px;font-size:10px;line-height:1.65}
.box b{display:block;font-size:9.2px;color:#0d6b7a;margin-bottom:2px;
  border-bottom:1px dashed #d1d5db;padding-bottom:2px;font-weight:700}
.sm2{color:#6b7280;font-size:9.2px}
/* جدول اصلی فاکتور */
.inv{overflow:hidden}
.inv table{width:100%;border-collapse:collapse;table-layout:auto;font-size:8.2px}
.inv th,.inv td{border:1px solid #d5dde3;padding:1.6px 2.4px;font-size:1em;text-align:right;vertical-align:middle}
.inv thead th{background:#f0fdfa;color:#0f766e;font-weight:700;text-align:center;font-size:.97em}
.inv th.rot{writing-mode:vertical-rl;transform:rotate(180deg);height:27mm;white-space:nowrap;
  font-size:.93em;padding:2px 1px;vertical-align:bottom;letter-spacing:-.1px}
.inv th.grp.afn{background:#e3f6f3;color:#0f766e}
.inv th.grp.usd{background:#eef2ff;color:#3730a3}
.inv th.grp.kg{background:#fdf6e3;color:#92400e}
.inv th.grp.totc{background:#dff2f0;color:#0d6b7a;font-size:.93em;line-height:1.3}
.inv td.n{font-variant-numeric:tabular-nums;direction:ltr;text-align:right;white-space:nowrap;font-size:.96em}
.inv td.ix{text-align:center;color:#6b7280;font-size:.93em}
.inv td.d{white-space:nowrap;font-size:.96em}
.inv td.rt{background:#f7fdfc}
.inv tfoot td{background:#eef8f7;font-weight:700;font-size:.97em}
.inv tbody tr:nth-child(even){background:#fbfdfd}
/* جدول‌های کمکی */
h3.sec{font-size:10.5px;color:#0d6b7a;margin:10px 0 4px;padding-bottom:2px;
  border-bottom:1.5px solid #0d6b7a55;font-weight:700}
.det table{width:100%;border-collapse:collapse}
.det th,.det td{border:1px solid #dbe3e8;padding:2.5px 4px;font-size:8.3px;text-align:right}
.det th{background:#f0fdfa;color:#0f766e;font-size:8px;font-weight:700}
.det td.n{font-variant-numeric:tabular-nums;direction:ltr;text-align:right;white-space:nowrap;font-size:8.2px}
.det td.d{white-space:nowrap}
.det tfoot td{background:#f0fdfa;font-weight:700}
.det tbody tr:nth-child(even){background:#fafcfd}
/* جمع نهایی */
.sumgrid{display:flex;gap:7px;margin-top:6px;page-break-inside:avoid}
.sbox{flex:1;border:1px solid #0d6b7a66;border-radius:8px;padding:7px 9px;background:#f7fdfc}
.sbox span{display:block;font-size:9px;color:#4b5563}
.sbox b{display:block;font-size:14px;color:#0d6b7a;font-variant-numeric:tabular-nums;margin-top:2px}
.brk{font-size:8.4px;color:#6b7280;margin-top:3px}
/* امضا */
.sign{margin-top:13px;display:grid;grid-template-columns:1fr 1fr 1fr;gap:8px;page-break-inside:avoid}
.sign .s{border:1px solid #cbd5e1;border-radius:8px;padding:5px 8px;min-height:21mm;
  display:flex;flex-direction:column;justify-content:space-between;font-size:9.4px;color:#374151}
.sign .s b{color:#0d6b7a;font-size:9.2px;font-weight:700}
.sign .s .nm{font-size:9.8px;color:#111827;margin-top:2px}
.sign .s .ln{border-top:1px dashed #9ca3af;margin-top:7mm;padding-top:3px;color:#9ca3af;
  font-size:8.2px;text-align:center}
.sign .note{grid-column:1/-1;font-size:8.2px;color:#6b7280;text-align:center}
/* فوتر انتهای فاکتور */
.foot{border-top:2px solid #0d6b7a;margin-top:10px;padding-top:6px;font-size:9.2px;color:#4b5563;
  display:flex;justify-content:space-between;gap:10px}
.foot .f2{text-align:left}
@media print{.tools{display:none}
  body{background:#fff}
  .sheet{margin:0;box-shadow:none;padding:0;width:auto;background:transparent}
  .page{margin:0;box-shadow:none;page-break-after:always}
  .page:last-child{page-break-after:auto}
  .inv table,.det table{page-break-inside:auto}
  thead{display:table-header-group}
  tr,td,th{page-break-inside:avoid}}
"""


PRINT_JS = """
(function(){
  var MM = 3.7795275591;
  var sheet = document.querySelector('.sheet');
  if (!sheet) return;
  var content = sheet.querySelector('.content');
  if (!content) return;
  var CO = sheet.getAttribute('data-co') || '';
  var NUM = sheet.getAttribute('data-num') || '';
  var DT = sheet.getAttribute('data-date') || '';
  var LIMIT = (297 - 12 - 20) * MM - 4 * MM;

  function css(txt){ var s = document.createElement('style'); s.textContent = txt; document.head.appendChild(s); }

  /* جدول‌های عریض: فونت را پله‌پله کم می‌کنیم تا در عرض صفحه جا شوند (بدون zoom) */
  function fitTables(){
    Array.prototype.forEach.call(content.querySelectorAll('table'), function (t) {
      var host = t.parentNode;
      var avail = content.clientWidth || 718;
      var fs = parseFloat(window.getComputedStyle(t).fontSize) || 8.2;
      t.style.fontSize = fs + 'px';
      var guard = 0;
      while (t.scrollWidth > avail + 1 && fs > 5 && guard < 60) {
        fs -= 0.15;
        t.style.fontSize = (Math.round(fs * 100) / 100) + 'px';
        guard++;
      }
      if (host) host.setAttribute('data-fit', t.style.fontSize);
    });
  }
  fitTables();

  var pages = [], cur = null;
  function mkPage(cont){
    var el = document.createElement('div'); el.className = 'page';
    var body = document.createElement('div'); body.className = 'pbody';
    if (cont) {
      var d = document.createElement('div'); d.className = 'pcont';
      d.innerHTML = '<span>ادامه فاکتور شماره ' + NUM + '</span><span>تاریخ ' + DT + '</span>';
      body.appendChild(d);
    }
    el.appendChild(body);
    var f = document.createElement('div'); f.className = 'pf';
    el.appendChild(f);
    sheet.appendChild(el);
    cur = { el: el, body: body, foot: f };
    pages.push(cur);
    return cur;
  }
  mkPage(false);
  function over(){ return cur.body.scrollHeight > LIMIT; }

  function placeBlock(node){
    cur.body.appendChild(node);
    if (over() && cur.body.children.length > 1) {
      cur.body.removeChild(node);
      mkPage(true);
      cur.body.appendChild(node);
    }
  }

  function placeTable(node){
    cur.body.appendChild(node);
    if (!over()) return;
    cur.body.removeChild(node);
    var tbl = node.querySelector('table');
    var tb = tbl && tbl.tBodies[0];
    if (!tb || tb.rows.length < 2) { placeBlock(node); return; }
    var thead = tbl.tHead ? tbl.tHead.cloneNode(true) : null;
    var tfoot = tbl.tFoot ? tbl.tFoot.cloneNode(true) : null;
    var colg = tbl.querySelector('colgroup');
    var rows = Array.prototype.slice.call(tb.rows);
    var cls = node.className;
    var i = 0;
    while (i < rows.length) {
      var wrap = document.createElement('div'); wrap.className = cls;
      var t = document.createElement('table');
      if (colg) t.appendChild(colg.cloneNode(true));
      if (thead) t.appendChild(thead.cloneNode(true));
      var newBody = document.createElement('tbody'); t.appendChild(newBody);
      wrap.appendChild(t);
      cur.body.appendChild(wrap);
      var placed = 0;
      while (i < rows.length) {
        newBody.appendChild(rows[i]);
        placed++;
        if (over() && placed > 1) { newBody.removeChild(rows[i]); placed--; break; }
        i++;
      }
      if (i >= rows.length && tfoot) t.appendChild(tfoot.cloneNode(true));
      else if (i < rows.length) mkPage(true);
    }
  }

  Array.prototype.slice.call(content.children).forEach(function (n) {
    var hasTable = n.querySelector && n.querySelector('table');
    if (hasTable && (n.classList.contains('inv') || n.classList.contains('det'))) placeTable(n);
    else placeBlock(n);
  });

  var total = pages.length;
  pages.forEach(function (p, idx) {
    p.foot.innerHTML = '<span>' + CO + ' — فاکتور شماره ' + NUM + '</span>' +
                       '<span>صفحه ' + (idx + 1) + ' از ' + total + '</span>';
  });
  if (content.parentNode) content.parentNode.removeChild(content);
  sheet.classList.add('paged');
  css('@page{size:A4;margin:0}');
})();
"""


def h_invoice_print(c, iid):
    u = c.user
    if not u:
        return ("redirect", "/login")
    if u["role"] == "producer":
        return ("html", layout(u, "دسترسی", '<div class="err">دسترسی ندارید.</div>'))
    inv = q("SELECT * FROM invoices WHERE id=?", (int(iid),), one=True)
    if not inv:
        return ("html", layout(u, "یافت نشد", '<div class="err">فاکتور وجود ندارد.</div>'))
    st = settings_dict()
    con = q("SELECT * FROM contracts WHERE id=?", (inv["contract_id"],), one=True)
    customer = acc_name(con["party_account_id"]) if con else "—"
    producer = acc_name(inv["producer_account_id"])
    items = q("SELECT * FROM items WHERE invoice_id=? AND COALESCE(deleted_at,'')='' ORDER BY date, id", (inv["id"],))
    ids = [it["id"] for it in items]

    costs = []
    if ids:
        ph = ",".join("?" * len(ids))
        costs = q("""SELECT ic.*, ct.name, ct.currency, ct.sort, ct.rule, ct.id cid FROM item_costs ic
                     JOIN cost_types ct ON ct.id=ic.cost_type_id
                     WHERE ic.side='customer' AND ic.item_id IN (%s)
                     ORDER BY ct.sort, ct.id""" % ph, tuple(ids))
    cell = {}
    for r in costs:
        cell[(r["item_id"], r["cid"])] = r

    # ردیف‌های «فی تن»: عددِ ردیف ضریب است؛ مبلغ = ضریب × وزن ÷ 1000
    _bw = {it["id"]: calc.base_weight(it) for it in items}
    pt_map, pt_coefs = {}, {}
    for r in costs:
        if r["rule"] in calc.PT_RULES:
            _amt, _cf = calc.per_ton_amount(r, _bw.get(r["item_id"], 0))
            pt_map[(r["item_id"], r["cid"])] = _amt
            pt_coefs[(r["item_id"], r["cid"])] = (_cf, "USD" if r["rule"] == "per_ton_usd" else "AFN")

    def amount(row, cur):
        if row is None:
            return 0.0
        if (row["item_id"], row["cid"]) in pt_map:
            _v = pt_map[(row["item_id"], row["cid"])]
            return _v if (cur == "USD" if row["currency"] == "USD" else cur == "AFN") else 0.0
        if cur == "USD":
            return float(row["amount_usd"] or 0)
        if cur == "KG":
            return float(row["qty_kg"] or 0)
        return float(row["amount_afn"] or 0)

    names = {}
    for r in costs:
        names.setdefault((r["sort"], r["cid"]), (r["name"], r["currency"]))

    # ستون‌های «کاتالوگ مشخصات» که باید در فاکتور چاپی بیایند
    pdefs = [d for d in item_field_defs() if d["print_inv"]]
    pvals = {}
    if ids and pdefs:
        fids = [d["id"] for d in pdefs]
        for r in q("""SELECT item_id,field_id,value FROM item_field_values
                      WHERE field_id IN (%s)""" % ",".join("?" * len(fids)), tuple(fids)):
            pvals[(r["item_id"], r["field_id"])] = r["value"]
    pdefs = [d for d in pdefs if any(pvals.get((i, d["id"])) for i in ids)]

    eff = {}
    for (_s, cid), (name, cur2) in names.items():
        has_afn = any(abs(amount(cell.get((i, cid)), "AFN")) > 0.0001 for i in ids)
        has_usd = any(abs(amount(cell.get((i, cid)), "USD")) > 0.0001 for i in ids)
        if cur2 == "KG":
            eff[cid] = "KG"
        elif cur2 == "USD" or (has_usd and not has_afn):
            eff[cid] = "USD"
        else:
            eff[cid] = "AFN"

    def cols_for(cur):
        out = []
        for (_s, cid), (name, cur2) in sorted(names.items()):
            if eff.get(cid, cur2) != cur:
                continue
            if any(abs(amount(cell.get((i, cid)), cur)) > 0.0001 for i in ids):
                out.append((cid, name))
        return out

    c_afn, c_usd, c_kg = cols_for("AFN"), cols_for("USD"), cols_for("KG")
    # ستون‌های شفافیت «نرخ ارز / معادل دالری»: هر وقت سمت مشتری مبلغ افغانی داشته باشد
    # (تبدیل به دالر، یا فی تن افغانی/ردیف‌های دستی)
    pt_afn_ids = {r["cid"] for r in costs if r["name"] == "هزینه فی تن (افغانی)"}
    any_afn = any(abs(float(r["amount_afn"] or 0)) > 0.0001 for r in costs)
    usd_mode = bool(con and con["calc_type"] in calc.CUSTOMER_USD_MODES and any_afn)
    usd_bill = bool(con and con["calc_type"] == "convert_usd")
    has_row_total = bool(c_afn)
    rate_of = {it["id"]: calc.usd_rate_for(it) for it in items}

    # سرصفحه دوطبقه: گروه‌ها + نام اقلام (عمودی)
    h1 = ("<th rowspan='2' class='ix'>#</th><th rowspan='2'>تاریخ</th><th rowspan='2'>بارنامه</th>"
          "<th rowspan='2'>ترانزیت</th>"
          + "".join("<th rowspan='2'>%s</th>" % esc(d["name"]) for d in pdefs)
          + "<th rowspan='2'>وزن<br>بارنامه</th>"
          "<th rowspan='2'>وزن<br>سیمیر</th>"
          + ("<th rowspan='2'>ضریب<br>فی تن</th>" if pt_coefs else ""))
    h2 = ""
    if c_afn:
        h1 += "<th colspan='%d' class='grp afn'>هزینه‌های افغانی</th>" % len(c_afn)
        h2 += "".join("<th class='rot'>%s</th>" % esc(nm) for _cid, nm in c_afn)
    if c_usd:
        h1 += "<th colspan='%d' class='grp usd'>هزینه‌های دالری</th>" % len(c_usd)
        h2 += "".join("<th class='rot'>%s</th>" % esc(nm) for _cid, nm in c_usd)
    if c_kg:
        h1 += "<th colspan='%d' class='grp kg'>جنسی</th>" % len(c_kg)
        h2 += "".join("<th class='rot'>%s</th>" % esc(nm) for _cid, nm in c_kg)
    if has_row_total:
        h1 += "<th rowspan='2' class='grp totc'>مجموع<br>افغانی</th>"
    if usd_mode:
        h1 += ("<th rowspan='2' class='grp'>نرخ<br>ارز</th>"
               "<th rowspan='2' class='grp usd'>معادل<br>دالری</th>")

    body_rows, foot_cells = [], []
    t_afn = t_usd = t_kg = 0.0
    t_eq = []
    for idx, it in enumerate(items, start=1):
        tds = ("<td class='ix'>%d</td><td class='d'>%s</td><td>%s</td><td>%s</td>"
               % (idx, esc(it["date"]), esc(it["waybill_no"] or ""), esc(it["plate"] or "—")))
        for d in pdefs:
            tds += "<td>%s</td>" % esc(pvals.get((it["id"], d["id"])) or "—")
        tds += ("<td class='n'>%s</td><td class='n'>%s</td>"
                % (money(it["waybill_weight"]), money(it["product_weight"])))
        if pt_coefs:
            _cp = []
            for (iid2, _cid2), (cf, cu2) in pt_coefs.items():
                if iid2 == it["id"] and cf:
                    _cp.append("%s %s" % (money(cf), "$" if cu2 == "USD" else "؋"))
            tds += "<td class='n'>%s</td>" % (" / ".join(_cp) if _cp else "—")
        row_a = 0.0
        row_pt = 0.0
        for cid, _nm in c_afn:
            v = amount(cell.get((it["id"], cid)), "AFN")
            row_a += v
            if cid in pt_afn_ids:
                row_pt += v
            tds += "<td class='n'>%s</td>" % (money(v) if abs(v) > 0.0001 else "")
        for cid, _nm in c_usd:
            v = amount(cell.get((it["id"], cid)), "USD")
            tds += "<td class='n'>%s</td>" % (money(v) if abs(v) > 0.0001 else "")
        for cid, _nm in c_kg:
            v = amount(cell.get((it["id"], cid)), "KG")
            tds += "<td class='n'>%s</td>" % (money(v) if abs(v) > 0.0001 else "")
        t_afn += row_a - (row_pt if (con and con["calc_type"] == "per_ton" and con["pt_afn_to_usd"]) else 0)
        t_usd += sum(amount(cell.get((it["id"], cid)), "USD") for cid, _ in c_usd)
        t_kg += sum(amount(cell.get((it["id"], cid)), "KG") for cid, _ in c_kg)
        _conv = bool(con and con["calc_type"] == "per_ton" and con["pt_afn_to_usd"])
        if has_row_total:
            # فی تن افغانیِ تبدیل‌شده جزء بدهی افغانی نیست
            tds += "<td class='n rt'><b>%s</b></td>" % money(row_a - (row_pt if _conv else 0))
        row_eq = 0.0
        if usd_mode:
            rt = rate_of.get(it["id"]) or 0
            row_eq = round((row_a if _conv else (row_a - row_pt)) / rt, 2) if rt else 0.0
            tds += "<td class='n'>%s</td><td class='n'><b>%s</b></td>" % (
                money(rt) if rt else "—", money(row_eq))
            t_eq.append(row_eq)
        body_rows.append("<tr>%s</tr>" % tds)

    foot_cells.append("<td class='ix'></td><td colspan='%d'>مجموع</td>" % (3 + len(pdefs)))
    foot_cells.append("<td class='n'>%s</td>" % money(sum(float(it["waybill_weight"] or 0) for it in items)))
    foot_cells.append("<td class='n'>%s</td>" % money(sum(float(it["product_weight"] or 0) for it in items)))
    if pt_coefs:
        foot_cells.append("<td class='n'>—</td>")
    foot_cells.append("".join("<td class='n'>%s</td>" % money(sum(amount(cell.get((i, cid)), "AFN") for i in ids))
                              for cid, _ in c_afn))
    foot_cells.append("".join("<td class='n'>%s</td>" % money(sum(amount(cell.get((i, cid)), "USD") for i in ids))
                              for cid, _ in c_usd))
    foot_cells.append("".join("<td class='n'>%s</td>" % money(sum(amount(cell.get((i, cid)), "KG") for i in ids))
                              for cid, _ in c_kg))
    if has_row_total:
        foot_cells.append("<td class='n rt'>%s</td>" % money(t_afn))
    if usd_mode:
        foot_cells.append("<td class='n'>—</td><td class='n'>%s</td>" % money(sum(t_eq)))

    # مصارف خارج فاکتور (فقط غیرصفر)
    misc_rows, misc_afn, misc_usd = [], 0.0, 0.0
    for r in q("""SELECT ie.*, ct.name FROM invoice_expenses ie
                  LEFT JOIN cost_types ct ON ct.id=ie.cost_type_id
                  WHERE ie.invoice_id=? ORDER BY ie.id""", (inv["id"],)):
        a, d = float(r["amount_afn"] or 0), float(r["amount_usd"] or 0)
        if abs(a) < 0.0001 and abs(d) < 0.0001:
            continue
        if r["side"] == "customer":
            misc_afn += a
            misc_usd += d
        misc_rows.append("<tr><td class='d'>%s</td><td>%s</td><td>%s</td><td class='n'>%s</td><td class='n'>%s</td></tr>"
                         % (esc(r["date"] or ""), esc(r["name"] or "متفرقه"),
                            "مشتری" if r["side"] == "customer" else "محصول‌کننده",
                            money(a) if a else "—", money(d) if d else "—"))
    misc = ""
    if misc_rows:
        misc = ('<h3 class="sec">هزینه‌های خارج از فاکتور</h3><div class="det"><table>'
                '<thead><tr><th>تاریخ</th><th>شرح</th><th>سمت</th><th>افغانی</th><th>دالری</th></tr></thead>'
                '<tbody>%s</tbody></table></div>' % "".join(misc_rows))

    # ترانشیپ
    trs = q("SELECT * FROM tranships WHERE invoice_id=? ORDER BY id", (inv["id"],))
    tr_afn = tr_usd = tr_kg = 0.0
    tranship = ""
    if trs:
        tr_rows = []
        for idx, t in enumerate(trs, start=1):
            ca = q("SELECT COALESCE(SUM(amount_afn),0) a, COALESCE(SUM(amount_usd),0) u "
                   "FROM tranship_costs WHERE tranship_id=?", (t["id"],), one=True)
            tr_afn += ca["a"]; tr_usd += ca["u"]
            tr_rows.append("<tr><td class='ix'>%d</td><td class='d'>%s</td><td>%s</td><td>%s</td><td>%s</td>"
                           "<td class='n'>%s</td><td class='n'>%s</td><td class='n'>%s</td></tr>"
                           % (idx, esc(t["date"]), esc(t["plate"] or ""), esc(t["driver_name"] or ""),
                              esc(t["driver_phone"] or ""), money(t["weight"]),
                              money(ca["a"]) if ca["a"] else "—", money(ca["u"]) if ca["u"] else "—"))
        tranship = ('<h3 class="sec">تانکرهای ترانشیپ‌شده</h3><div class="det"><table><thead><tr>'
                    '<th>#</th><th>تاریخ</th><th>پلاک</th><th>راننده</th><th>تماس</th><th>وزن</th>'
                    '<th>افغانی</th><th>دالری</th></tr></thead><tbody>%s</tbody>'
                    '<tfoot><tr><td colspan="5">مجموع ترانشیپ</td><td class="n">%s</td>'
                    '<td class="n">%s</td><td class="n">%s</td></tr></tfoot></table></div>'
                    % ("".join(tr_rows), money(sum(float(t["weight"] or 0) for t in trs)),
                       money(tr_afn), money(tr_usd)))

    # جمع نهایی
    lines_a = [("هزینه تانکرها", t_afn)]
    if misc_afn:
        lines_a.append(("هزینه‌های خارج از فاکتور", misc_afn))
    if tr_afn:
        lines_a.append(("ترانشیپ", tr_afn))
    small = ""
    if len(lines_a) > 1:
        small = "<div class='brk'>" + " + ".join("%s: %s" % (esc(a), money(v)) for a, v in lines_a) + "</div>"
    pt_note = ""
    if con and con["calc_type"] == "per_ton" and usd_mode:
        if con["pt_afn_to_usd"]:
            pt_note = ('<p class="ptn">توجه: این قرارداد «فی تن» است؛ عدد ستون فی تن یک '
                       '<b>ضریب</b> است و مبلغ هر تانکر = ضریب × وزن ÷ 1000. '
                       'هزینه فی تن افغانی طبق تنظیم قرارداد به نرخ ارز همان روز به دالر '
                       'تبدیل شده و در بدهی دالری مشتری حساب است.</p>')
        else:
            pt_note = ('<p class="ptn">توجه: از مجموع هزینه‌های افغانی، مبلغ <b>%s</b> افغانی '
                       '(ضریب فی تن افغانی × وزن ÷ 1000) بدهی افغانی مشتری است و بقیه هزینه‌های '
                       'افغانی با نرخ ارز هر تانکر به دالر تبدیل شده است.</p>'
                       % money(sum(float(r["amount_afn"] or 0) for r in costs if r["cid"] in pt_afn_ids)))
    if True:
        boxes = ""
        if not usd_bill and abs(float(inv["total_afn_customer"] or 0)) > 0.0001:
            boxes += '<div class="sbox"><span>مجموع هزینه افغانی</span><b>%s</b>%s</div>' % (
                money(inv["total_afn_customer"]), small)
        boxes += '<div class="sbox"><span>مجموع دالری (بدهی مشتری)</span><b>%s</b></div>' % (
            money(inv["total_usd_customer"]))
        boxes += '<div class="sbox"><span>مجموع بدهی جنسی (کیلو)</span><b>%s</b></div>' % (
            money(inv["total_phys_kg"]))
        sums = '<div class="sumgrid">' + boxes + '</div>'
    if st.get("logo"):
        logo = '<div class="lg"><img src="%s" alt="logo"></div>' % st.get("logo")
    else:
        logo = '<div class="lg"><div class="mono">%s</div></div>' % esc((st.get("company_name") or "بارچالانی")[:2])

    tr_flag = ('<tr class="tflag"><td class="k">وضعیت</td><td class="v">ترانشیپ دارد</td></tr>'
               if inv["tranship"] else "")
    html = """<!doctype html><html lang="fa" dir="rtl"><head><meta charset="utf-8">
<title>%(num)s</title><style>%(css)s</style></head><body>
<div class="tools"><button type="button" onclick="window.print()">چاپ / ذخیره PDF</button>
<span class="hint">شماره صفحه‌ها خودکار است؛ کادر «Headers and footers» مرورگر لازم نیست</span></div>
<div class="sheet" data-co="%(co)s" data-num="%(num)s" data-date="%(date)s">
  <div class="content">
    <div class="head">
      <div class="co">%(logo)s
        <div><h1>%(co)s</h1>
          <div class="c">%(addr)s<br>تل: %(phone)s &nbsp;|&nbsp; ایمیل: %(email)s</div></div>
      </div>
      <div class="ttl">
        <div class="band">%(title)s</div>
        <table>
          <tr><td class="k">شماره</td><td class="v">%(num)s</td></tr>
          <tr><td class="k">تاریخ</td><td class="v">%(date)s</td></tr>
          %(tr)s
        </table>
      </div>
    </div>
    <div class="boxes">
      <div class="box"><b>طرف قرارداد (مشتری)</b>%(customer)s
        <br><span class="sm2">قرارداد: %(conname)s</span>
        <br><span class="sm2">%(calcmode)s</span></div>
      <div class="box"><b>محصول‌کننده</b>%(producer)s</div>
      <div class="box"><b>خلاصه</b>تعداد تانکر: %(n)s &nbsp;|&nbsp; وزن محصولی: %(kg)s کیلو</div>
    </div>
    <div class="inv"><table>
      <thead><tr>%(h1)s</tr><tr>%(h2)s</tr></thead>
      <tbody>%(rows)s</tbody>
      <tfoot><tr>%(foot)s</tr></tfoot>
    </table></div>
    %(misc)s
    %(tranship)s
    %(pt_note)s
    <h3 class="sec">مجموع فاکتور</h3>
    %(sums)s
    <div class="sign">
      <div class="s"><b>مُهر و امضای شرکت</b><div class="nm">%(co)s</div><div class="ln">امضا و تاریخ</div></div>
      <div class="s"><b>امضای مشتری</b><div class="nm">%(customer)s</div><div class="ln">امضا و تاریخ</div></div>
      <div class="s"><b>امضای محصول‌کننده</b><div class="nm">%(producer)s</div><div class="ln">امضا و تاریخ</div></div>
      <div class="note">این فاکتور پس از مهر و امضای طرفین معتبر است.</div>
    </div>
    <div class="foot"><div>%(foot_txt)s</div>
      <div class="f2">%(co)s — %(phone)s<br>%(addr)s</div></div>
  </div>
</div>
<script>%(js)s</script>
</body></html>""" % {
        "css": PRINT_CSS, "js": PRINT_JS, "logo": logo, "co": esc(st.get("company_name", "")),
        "addr": esc(st.get("company_address", "")), "phone": esc(st.get("company_phone", "")),
        "email": esc(st.get("company_email", "")), "title": esc(st.get("invoice_title", "فاکتور")),
        "num": esc(inv["number"]), "date": esc(inv["date"]), "tr": tr_flag,
        "customer": esc(customer), "conname": esc(con["name"] if con else "—"),
        "calcmode": esc(calc_mode_note(con)),
        "producer": esc(producer), "n": len(items), "kg": money(inv["total_kg"]),
        "h1": h1, "h2": h2, "rows": "".join(body_rows), "foot": "".join(foot_cells),
        "misc": misc, "tranship": tranship, "sums": sums, "pt_note": pt_note,
        "foot_txt": esc(st.get("footer_text", "")),
    }
    return ("html", html)


# ---------------- مسیرها ----------------
ROUTES = [
    ("GET", r"^/login$", h_login_form), ("POST", r"^/login$", h_login),
    ("GET", r"^/logout$", h_logout), ("GET", r"^/$", h_dash),
    ("GET", r"^/accounts$", h_accounts), ("GET", r"^/accounts/new$", h_account_new),
    ("GET", r"^/accounts/edit/(\d+)$", h_account_edit), ("POST", r"^/accounts/save$", h_account_save),
    ("POST", r"^/accounts/delete$", h_account_delete), ("POST", r"^/accounts/open$", h_account_open),
    ("GET", r"^/products$", h_products), ("GET", r"^/products/new$", h_product_new),
    ("GET", r"^/products/edit/(\d+)$", h_product_edit), ("POST", r"^/products/save$", h_product_save),
    ("GET", r"^/ports$", h_ports), ("GET", r"^/ports/new$", h_port_new),
    ("GET", r"^/ports/edit/(\d+)$", h_port_edit), ("POST", r"^/ports/save$", h_port_save),
    ("GET", r"^/licenses/new$", h_license_new), ("GET", r"^/licenses/edit/(\d+)$", h_license_edit),
    ("POST", r"^/licenses/save$", h_license_save),
    ("GET", r"^/items/fields$", h_item_fields), ("GET", r"^/items/fields/new$", h_item_field_new),
    ("GET", r"^/items/fields/edit/(\d+)$", h_item_field_edit),
    ("POST", r"^/items/fields/save$", h_item_field_save),
    ("POST", r"^/items/fields/delete$", h_item_field_delete),
    ("POST", r"^/items/fields/toggle$", h_item_field_toggle),
    ("GET", r"^/cost-types$", h_cost_types), ("GET", r"^/cost-types/new$", h_cost_type_new),
    ("GET", r"^/cost-types/test$", h_cost_type_test),
    ("GET", r"^/cost-types/recalc$", h_cost_types_recalc),
    ("GET", r"^/cost-types/edit/(\d+)$", h_cost_type_edit), ("POST", r"^/cost-types/save$", h_cost_type_save),
    ("GET", r"^/users$", h_users), ("GET", r"^/users/new$", h_user_new),
    ("GET", r"^/users/edit/(\d+)$", h_user_edit), ("POST", r"^/users/save$", h_user_save),
    ("GET", r"^/contracts$", h_contracts), ("GET", r"^/contracts/new$", h_contract_new),
    ("GET", r"^/contracts/edit/(\d+)$", h_contract_edit), ("POST", r"^/contracts/save$", h_contract_save),
    ("POST", r"^/contracts/close$", h_contract_close),
    ("GET", r"^/contracts/(\d+)/recalc$", h_contract_recalc),
    ("POST", r"^/contracts/delete$", h_contract_delete), ("POST", r"^/contracts/open$", h_contract_open),
    ("GET", r"^/invoices$", h_invoices), ("GET", r"^/invoices/new$", h_invoice_new),
    ("GET", r"^/invoices/import$", h_invoices_import), ("POST", r"^/invoices/import$", h_invoices_import_post),
    ("GET", r"^/invoices/template\.xlsx$", lambda c: h_invoices_template(c, "xlsx")),
    ("GET", r"^/invoices/template\.csv$", lambda c: h_invoices_template(c, "csv")),
    ("GET", r"^/journal/import$", h_journal_import), ("POST", r"^/journal/import$", h_journal_import_post),
    ("GET", r"^/journal/template\.xlsx$", lambda c: h_journal_template(c, "xlsx")),
    ("GET", r"^/journal/template\.csv$", lambda c: h_journal_template(c, "csv")),
    ("GET", r"^/invoices/edit/(\d+)$", h_invoice_edit), ("POST", r"^/invoices/save$", h_invoice_save),
    ("POST", r"^/invoices/expense/save$", h_invoice_expense_save),
    ("POST", r"^/invoices/expense/delete$", h_invoice_expense_delete),
    ("POST", r"^/invoices/tranship/save$", h_tranship_save),
    ("GET", r"^/invoices/recalc-all$", h_invoices_recalc),
    ("POST", r"^/invoices/note/save$", h_invoice_note_save),
    ("POST", r"^/invoices/close$", h_invoice_closed),
    ("POST", r"^/invoices/open$", h_invoice_opened),
    ("GET", r"^/invoices/(\d+)$", h_invoice_view),
    ("GET", r"^/items$", h_items), ("GET", r"^/items/new$", h_item_new),
    ("GET", r"^/items/import$", h_items_import), ("POST", r"^/items/import$", h_items_import_post),
    ("GET", r"^/items/import/preview$", h_items_import_preview),
    ("POST", r"^/items/import/commit$", h_items_import_commit),
    ("GET", r"^/items/costs/import$", h_costs_import), ("POST", r"^/items/costs/import$", h_costs_import_post),
    ("GET", r"^/items/costs/template\.csv$", h_costs_template),
    ("GET", r"^/items/costs/template\.xlsx$", h_costs_template_xlsx),
    ("GET", r"^/items/template\.xlsx$", h_template_xlsx),
    ("GET", r"^/items/(\d+)/customer/zero$", h_customer_zero),
    ("GET", r"^/items/(\d+)/producer/zero$", h_producer_zero),
    ("GET", r"^/items/(\d+)/producer/copy$", h_producer_copy),
    ("GET", r"^/invoices/(\d+)/print$", h_invoice_print),
    ("GET", r"^/invoices/(\d+)/costs$", h_invoice_costs),
    ("GET", r"^/invoices/(\d+)/costs\.xlsx$", h_invoice_costs_xlsx),
    ("POST", r"^/invoices/(\d+)/costs/import$", h_invoice_costs_import),
    ("GET", r"^/activity$", h_activity), ("POST", r"^/activity/purge$", h_activity_purge),
         ("GET", r"^/settings$", h_settings), ("POST", r"^/settings/save$", h_settings_save),
    ("GET", r"^/settings/backup\.db$", h_backup_download),
    ("GET", r"^/items/template\.csv$", h_template),
    ("POST", r"^/items/bulk$", h_items_bulk),
    ("POST", r"^/items/new-invoice$", h_items_new_invoice), ("POST", r"^/items/costs/save$", h_item_costs_save),
    ("POST", r"^/items/costs/action$", h_item_costs_action),
    ("GET", r"^/items/edit/(\d+)$", h_item_edit), ("POST", r"^/items/save$", h_item_save),
    ("GET", r"^/items/(\d+)/recalc$", h_item_recalc), ("GET", r"^/items/(\d+)$", h_item_view),
    ("GET", r"^/journal$", h_journal), ("GET", r"^/journal/new$", h_journal_new),
    ("GET", r"^/api/journal/opts$", h_api_journal_opts),
    ("POST", r"^/invoices/delete$", h_invoice_delete),
    ("POST", r"^/journal/save$", h_journal_save),
    ("GET", r"^/journal/xlsx$", h_journal_xlsx),
    ("GET", r"^/avatars/(\d+)$", h_avatar),
    ("GET", r"^/api/online$", h_api_online),
    ("GET", r"^/online$", h_online),
    ("GET", r"^/profile$", h_profile),
    ("POST", r"^/profile/avatar$", h_profile_avatar),
    ("POST", r"^/profile/password$", h_profile_password),
    ("GET", r"^/items/search$", h_items_search),
    ("GET", r"^/items/xlsx$", h_items_xlsx),
    ("POST", r"^/items/xlsx$", h_items_xlsx),
    ("GET", r"^/items/import/sample\.xlsx$", h_items_import_sample),
    ("GET", r"^/invoices/(\d+)/xlsx$", h_invoice_xlsx),
    ("GET", r"^/invoices/(\d+)/import$", h_invoice_import_page),
    ("POST", r"^/invoices/(\d+)/import$", h_invoice_import_post),
    ("GET", r"^/invoices/(\d+)/import/sample\.xlsx$", h_invoice_import_sample_file),
    ("GET", r"^/invoices/(\d+)/import/template\.xlsx$", h_invoice_import_template_file),
    ("GET", r"^/journal/edit/(\d+)$", h_journal_edit),
    ("POST", r"^/journal/delete$", h_journal_delete),
    ("GET", r"^/oil$", h_oil), ("POST", r"^/oil/save$", h_oil_save),
    ("GET", r"^/rates$", h_rates), ("POST", r"^/rates/save$", h_rates_save),
    ("GET", r"^/reports$", h_reports), ("GET", r"^/reports/contract$", h_rep_contract),
    ("GET", r"^/reports/account$", h_rep_account), ("GET", r"^/reports/oil$", h_rep_oil), ("GET", r"^/reports/oil/statement$", h_rep_oil_statement),
    ("GET", r"^/reports/balances$", h_rep_balances), ("GET", r"^/reports/profit$", h_rep_profit),
    ("GET", r"^/reports/bilanse$", h_rep_bilanse),
    ("GET", r"^/reports/compare$", h_rep_compare),
]


def parse_multipart(body, ctype):
    """پارس ساده multipart — مقدار هر فیلد به صورت بایت برمی‌گردد (برای آپلود لوگو)."""
    m = re.search(r"boundary=([^;]+)", ctype or "")
    if not m:
        return {}
    boundary = ("--" + m.group(1).strip('"')).encode()
    out = {}
    for part in body.split(boundary):
        if b"Content-Disposition" not in part:
            continue
        head, _, val = part.partition(b"\r\n\r\n")
        name = re.search(rb'name="([^"]+)"', head)
        if not name:
            continue
        out[name.group(1).decode()] = val.rstrip(b"\r\n-")
    return out


class App(BaseHTTPRequestHandler):
    server_version = "Barchalani/1.0"

    def log_message(self, fmt, *args):
        pass

    def session_user(self):
        raw = self.headers.get("Cookie", "")
        for part in raw.split(";"):
            k, _, v = part.strip().partition("=")
            if k == "sid" and v in SESSIONS:
                return SESSIONS[v]
        return None

    def dispatch(self, method):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path.rstrip("/") or "/"
        query = {k: v[0] for k, v in urllib.parse.parse_qs(parsed.query).items()}
        form = {}
        body = b""
        try:
            length = int(self.headers.get("Content-Length") or 0)
            if length:
                body = self.rfile.read(length)
        except (ValueError, OSError):
            body = b""
        ctype = self.headers.get("Content-Type", "")
        if method == "POST":
            if "multipart/form-data" in ctype:
                parts = parse_multipart(body, ctype)
                for k, v in parts.items():
                    if k in ("logo", "file", "avatar"):
                        form["__" + k] = v
                        form[k] = v.decode("utf-8", "replace")
                    else:
                        form[k] = v.decode("utf-8", "replace")
            else:
                _pv = urllib.parse.parse_qs(body.decode("utf-8", "replace"), keep_blank_values=True)
                form = {k: (v[0] if len(v) == 1 else ",".join(v)) for k, v in _pv.items()}
        user = self.session_user()
        if user and not path.startswith(("/static/", "/avatars/", "/api/online")):
            touch_presence(user, path)
        if method == "GET" and path.startswith("/static/"):
            got = static_file(path[len("/static/"):])
            if got:
                self.send(("static", got))
                return
            self.send(("html404", layout(None, "یافت نشد", '<div class="err">فایل پیدا نشد.</div>')))
            return
        for m, rx, fn in ROUTES:
            if m != method:
                continue
            mt = re.match(rx, path)
            if not mt:
                continue
            _ip = (self.headers.get("X-Forwarded-For", "").split(",")[0].strip()
                   or self.client_address[0])
            ctx = Ctx(method, path, query, form, user, mt.groups(), _ip)
            try:
                res = fn(ctx, *mt.groups())
                # ثبت در تاریخچه فعالیت‌ها (فقط کارهای انجام‌شده)
                try:
                    log_request(user, method, path, form, res, _ip)
                except Exception:
                    import traceback as _tb
                    _tb.print_exc()
                # خروجی اکسل گزارش‌ها: هر گزارش + ?xlsx=1
                if (method == "GET" and query.get("xlsx") and path.startswith("/reports")
                        and res and res[0] == "html"):
                    try:
                        data = xlsx_from_html(res[1], "گزارش")
                        name = path.strip("/").replace("/", "-") + ".xlsx"
                        res = ("raw", ("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                       data, "attachment; filename=%s" % name))
                    except Exception as xexc:
                        res = ("html", layout(user, "خروجی اکسل",
                                              '<div class="err">خروجی اکسل ساخته نشد: %s</div>' % esc(xexc)))
            except Exception as exc:  # خطای غیرمنتظره
                import traceback
                traceback.print_exc()
                res = ("html", layout(user, "خطا", '<div class="err">خطا: %s</div>'
                                      '<p class="mut"><a href="/">بازگشت به داشبورد</a></p>' % esc(exc)))
            self.send(res)
            return
        self.send(("html404", layout(user, "یافت نشد",
                                     '<div class="err">صفحه پیدا نشد.</div>'
                                     '<p><a href="/">بازگشت به داشبورد</a></p>')))

    def send(self, res):
        kind = res[0]
        headers = res[2] if len(res) > 2 else []
        if kind == "redirect":
            self.send_response(303)
            self.send_header("Location", res[1])
            for k, v in headers:
                self.send_header(k, v)
            self.send_header("Content-Length", "0")
            self.end_headers()
            return
        if kind == "static":
            ctype, data = res[1]
            self.send_response(200)
            self.send_header("Content-Type", ctype)
            self.send_header("Content-Length", str(len(data)))
            self.send_header("Cache-Control", "public, max-age=604800")
            self.end_headers()
            self.wfile.write(data)
            return
        if kind == "json":
            import json as _json
            data = _json.dumps(res[1], ensure_ascii=False).encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(data)))
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(data)
            return
        if kind == "raw":
            ctype, data, extra = res[1]
            self.send_response(200)
            self.send_header("Content-Type", ctype)
            self.send_header("Content-Length", str(len(data)))
            if extra:
                self.send_header("Content-Disposition", extra)
            self.end_headers()
            self.wfile.write(data)
            return
        html = res[1].encode("utf-8")
        self.send_response(404 if kind == "html404" else 200)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(html)))
        self.send_header("Cache-Control", "no-store, no-cache, must-revalidate, max-age=0")
        self.send_header("Pragma", "no-cache")
        self.send_header("Expires", "0")
        for k, v in headers:
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(html)

    def do_GET(self):
        self.dispatch("GET")

    def do_POST(self):
        self.dispatch("POST")


def main():
    init_db()
    try:
        auto_purge_activity()      # پاک‌سازی خودکار تاریخچه بر اساس تنظیمات (روزی یک بار)
    except Exception:
        pass
    srv = ThreadingHTTPServer((HOST, PORT), App)
    print("Barchalani accounting running on http://%s:%d" % (HOST, PORT), flush=True)
    srv.serve_forever()


if __name__ == "__main__":
    main()
