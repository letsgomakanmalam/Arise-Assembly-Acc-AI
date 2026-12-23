# -*- coding: utf-8 -*-
"""
教会账目
========
给兴起教会（Arise Assembly）财政用的记账程序。格式跟教会原来的 Excel 一样：
固定收入、额外收入、固定支出、维修、牧师楼、福音车、事工、活动、额外支出，还有每一本 Petty Cash。

打开方法：双击这个文件。
          第一次读收据的时候，会问要不要安装组件。请连接网络，按「现在安装」。
资料位置：「文档」（Documents）里的「教会账目」资料夹。
备份方法：把整个「教会账目」资料夹复制到 U 盘。
电脑需要：Python 3.10 至 3.14，64 位。

收据、说话的声音和 AI，全部在这台电脑里面跑。不用钱，不用钥匙，也不会把账目传到网络上。
"""
# VS Code 会猜每个变量是什么类型，猜错了就用红色标出来。程序没有错，所以请它不要猜。
# pyright: reportMissingImports=false, reportMissingModuleSource=false, reportArgumentType=false, reportCallIssue=false, reportAttributeAccessIssue=false, reportOptionalMemberAccess=false, reportOptionalSubscript=false, reportOptionalOperand=false, reportOptionalIterable=false, reportOptionalCall=false, reportOperatorIssue=false, reportIndexIssue=false, reportGeneralTypeIssues=false, reportPossiblyUnboundVariable=false, reportIncompatibleMethodOverride=false, reportIncompatibleVariableOverride=false, reportReturnType=false, reportAssignmentType=false
import base64
import datetime as dt
import difflib
import gc
import hashlib
import http.client
import importlib
import importlib.util
import io
import json
import math
import os
import platform
import queue
import re
import secrets
import shutil
import site
import socket
import sqlite3
import ssl
import statistics
import struct
import subprocess
import sys
import tarfile
import tempfile
import threading
import time
import traceback
import unicodedata
import urllib.error
import urllib.parse
import urllib.request
import wave
import zipfile
import zlib
from decimal import Decimal, InvalidOperation
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any

try:
    import tkinter as tk
    from tkinter import filedialog, font, messagebox, ttk
except ImportError:
    sys.exit("这个 Python 没有 tkinter（窗口组件）。请从 python.org 安装 Python 3.14。")

# ════════════════════════════════════════════════════════════════
# 一、固定内容：账本和类别，照教会原来的 Excel
# ════════════════════════════════════════════════════════════════
APP = "教会账目"
CHURCH = "兴起教会"
MAIN, FD = "教会账", "定期存款 FD"
BOOKS = [MAIN, "教会 Petty Cash", "牧师 Petty Cash", "青少年 Petty Cash", "闪亮星 Petty Cash", FD]
SEE_IN = ("教会 Petty Cash", "牧师 Petty Cash")     # 这两本用的是教会自己的钱；算「钱用在哪里」时，看里面真正买了什么
MOVE = "存进银行（不算收入和支出）"              # 教会自己的钱换个地方
LOW = "写在 Total 下面"                          # 不算进这个月的收入和支出，但会改变剩下的钱
LOAN_OUT, LOAN_IN = "预支（以后会还）", "还回来的预支"

# （收入或支出，大标题，小标题，[(类别, 报告里印的字, 每一笔要不要自己一行)]）
SECT = [
    ("in", "固定收入", "", [("什一奉献", "", 0), ("普通奉献（现金）", "普通奉献（Cash）", 0), ("普通奉献（网上）", "", 0), ("上个月的主日奉献", "", 1)]),
    ("in", "额外收入", "", [("感恩奉献", "", 0), ("爱心奉献", "", 1), ("信心奉献", "", 0), ("建堂基金", "", 1), ("MADANI 汽油津贴", "汽油津贴（MADANI）", 1), ("活动和手工收入", "", 1),
                           ("退回来的钱", "", 1), (LOAN_IN, "", 1), ("其他收入", "", 1)]),
    ("out", "固定支出", "员工", [("牧师薪资", "", 1), ("师母薪资", "", 1), ("EPF", "", 0), ("SOCSO", "", 0), ("PCB Tax", "", 0), ("牧师 Bonus", "", 0), ("师母 Bonus", "", 0)]),
    ("out", "固定支出", "教会", [("教会租金", "租金", 1), ("教会电费", "电费", 0), ("教会水费", "水费", 0), ("教会网络费", "网络费", 0), ("教会 Indah Water", "Indah Water", 0)]),
    ("out", "维修", "", [("空气过滤机", "", 0), ("复印机", "", 0), ("冷气 Service", "", 0)]),
    ("out", "牧师楼", "房屋", [("牧师楼管理费", "Maintenance fees", 0), ("牧师楼电费", "电费", 0), ("牧师楼水费", "水费", 0), ("牧师楼网络费", "网络费", 0), ("牧师楼 Indah Water", "Indah Water", 0), ("牧师楼门牌税", "Cukai Taksiran", 0)]),
    ("out", "牧师楼", "交通", [("牧师车维修", "Service", 1), ("牧师车保险和路税", "Insurance & Road Tax", 0)]),
    ("out", "员工医疗", "", [("身体检查", "Medical Checkup", 1), ("医药费", "", 1)]),
    ("out", "福音车", "", [("福音车汽油", "汽油", 0), ("Touch n Go", "", 0), ("停车费", "", 0), ("福音车维修", "Service", 1), ("福音车保险和路税", "Insurance & Road Tax", 0)]),
    ("out", "事工支出", "", [("闪亮星", "", 1), ("青少年", "", 1), ("宣教", "", 1)]),
    ("out", "活动", "", [("新年", "", 1), ("复活节", "", 1), ("双亲节", "", 1), ("中秋节", "", 1), ("圣诞节", "", 1), ("周年庆", "", 1), ("建堂筹款", "", 1), ("其他活动", "", 1)]),
    ("out", "额外支出", "", [("日用品和清洁", "", 1), ("生日蛋糕和礼物", "", 1), ("食物和饮料", "", 1), ("帛金和花圈", "", 1), ("爱心奉献和红包", "", 1), ("文具和印刷", "", 1), ("圣餐", "", 1), ("装饰和花草", "", 1),
                             ("主日学用品", "", 1), ("敬拜团用品", "", 1), ("家具和电器", "", 1), ("教会小维修", "", 1), ("灭白蚁", "", 0), ("账目审核", "", 1), ("年费和执照", "", 1), ("税", "", 1),
                             ("银行收费", "Bank Service Charge", 0), (LOAN_OUT, "", 1), ("其他支出", "", 1)]),
    ("in", LOW, "", [("FD 拿回来", "FD 拿回来", 1), ("更正数目", "", 1)]),
    ("out", LOW, "", [("放进 FD", "存放进 FD", 1)]),
]
OTHER = {"in": "其他收入", "out": "其他支出"}
OFFERINGS = ["什一奉献", "普通奉献（现金）", "普通奉献（网上）", "感恩奉献", "爱心奉献", "建堂基金"]
USUAL = ["牧师薪资", "师母薪资", "EPF", "SOCSO", "PCB Tax", "教会租金", "教会电费", "教会水费", "教会网络费", "教会 Indah Water", "空气过滤机", "复印机"]
SAME = ("牧师薪资", "师母薪资", "EPF", "SOCSO", "PCB Tax", "教会租金", "空气过滤机")      # 每个月差不多一样的，先帮她填好
PAYS = ["", "现金", "网上转账", "电子钱包", "支票", "银行卡", "还没付钱"]
PHOTOS, REPORTS, VOUCHERS, BACKUPS, UNREAD = "收据照片", "Excel报表", "付款单", "备份", "还没读的照片"

# 以前的版本用的名称 → 现在的名称
RENEW = {"主日奉献": "普通奉献（现金）", "十一奉献": "什一奉献", "感恩与特别奉献": "感恩奉献", "建堂奉献": "建堂基金", "宣教奉献": "爱心奉献", "捐款": "爱心奉献", "活动收入": "活动和手工收入", "场地租金收入": "其他收入", "银行利息": "其他收入",
         "收到贷款": "其他收入", "牧师与同工薪金": "牧师薪资", "EPF、SOCSO、EIS": "EPF", "讲员费与爱心礼金": "爱心奉献和红包", "租金": "教会租金", "水电与网络": "教会电费", "宣教与布道": "宣教", "慈惠与关怀": "爱心奉献和红包",
         "主日学与青少年": "闪亮星", "敬拜与音乐": "敬拜团用品", "活动与聚餐": "食物和饮料", "文具与印刷": "文具和印刷", "清洁与日用品": "日用品和清洁", "设备与家具": "家具和电器", "维修与保养": "教会小维修", "交通与汽油": "福音车汽油",
         "保险": "福音车保险和路税", "税、执照与审计费": "年费和执照", "银行手续费": "银行收费", "上缴总会": "年费和执照", "偿还贷款": "其他支出", "存入银行或互转（不计）": MOVE,
         "经常费": MAIN, "银行转账": "网上转账", "电子钱包或二维码": "电子钱包", "还没付款": "还没付钱"}

# 看到这些字，就先猜这个类别（检查时可以改）
GUESS = [
    (MOVE, r"CASH DEPOSIT|DEPOSIT SLIP|CDM\b|存款单|存款單"),
    ("EPF", r"KWSP|\bEPF\b"),
    ("SOCSO", r"PERKESO|SOCSO"),
    ("PCB Tax", r"\bPCB\b|POTONGAN CUKAI"),
    ("教会 Indah Water", r"INDAH WATER"),
    ("教会电费", r"TENAGA NASIONAL|\bTNB\b|\bSESB\b|SARAWAK ENERGY|电费|電費"),
    ("教会水费", r"SYABAS|AIR SELANGOR|BEKALAN AIR|RANHILL|水费|水費"),
    ("教会网络费", r"UNIFI|TELEKOM|MAXIS|CELCOM|\bDIGI\b|U MOBILE|TIME ?DOTCOM|网络费"),
    ("福音车保险和路税", r"ROAD ?TAX|CUKAI JALAN|LESEN KENDERAAN|MOTOR (INSUR|TAKAFUL)|INSURAN|TAKAFUL|ALLIANZ|ETIQA|保险|保險"),
    ("银行收费", r"BANK (SERVICE )?CHARGE|手续费|手續費"),
    ("教会租金", r"RENTAL|\bSEWA\b|租金"),
    ("账目审核", r"\bAUDIT|审核|審計"),
    ("税", r"CUKAI (PINTU|TAKSIRAN|TANAH|HARTA|PENDAPATAN)|ASSESSMENT TAX|QUIT RENT|LEMBAGA HASIL|门牌税|門牌稅"),
    ("Touch n Go", r"TOUCH ?'?N ?GO (CARD )?(RELOAD|TOP)|TNG RELOAD|\bTOLL?\b|PLUS MALAYSIA"),
    ("停车费", r"PARKING|停车|停車"),
    ("福音车汽油", r"PETRONAS|PETRON\b|SHELL|CALTEX|BHPETROL|PETROL|汽油"),
    ("空气过滤机", r"AIR (FILTER|PURIFIER)|COWAY|CUCKOO|空气过滤"),
    ("复印机", r"COPIER|PHOTOSTAT MACHINE|RICOH|FUJI ?XEROX|FUJIFILM BUSINESS|KONICA|复印机"),
    ("冷气 Service", r"AIR ?COND|冷气|冷氣"),
    ("敬拜团用品", r"MUSIC|YAMAHA|PIANO|GUITAR|AUDIO|SOUND SYSTEM|乐器|樂器|琴行|音响|音響"),
    ("文具和印刷", r"STATIONER|ALAT TULIS|BOOKSTORE|BOOK CENTRE|POPULAR|PRINTING|PHOTOCOPY|TONER|文具|印刷|书局|書局|影印"),
    ("福音车维修", r"WORKSHOP|BENGKEL|TAYAR|TYRE|AUTO (PARTS|SERVICE|CARE)|汽车维修|轮胎"),
    ("教会小维修", r"HARDWARE|PERKAKASAN|PLUMB|ELECTRICAL|PAINT|REPAIR|LOCKSMITH|五金|维修|維修|油漆"),
    ("家具和电器", r"FURNITURE|PERABOT|IKEA|SENHENG|COMPUTER|PROJECTOR|LAPTOP|家具|傢俬|电脑|電腦"),
    ("医药费", r"HOSPITAL|KLINIK|CLINIC|FARMASI|PHARMACY|药房|藥房|医院|醫院|诊所|診所"),
    ("帛金和花圈", r"FLORIST|WREATH|花店|花圈|帛金"),
    ("生日蛋糕和礼物", r"\bKEK\b|BAKER|\bCAKE|SECRET RECIPE|蛋糕|饼家|餅家"),
    ("食物和饮料", r"RESTORAN|RESTAURANT|CAFE|KOPITIAM|CATERING|SEAFOOD|FOOD|\bKFC\b|MCDONALD|PIZZA|餐|茶室|饮食|飲食|酒楼|酒樓|海鲜|海鮮"),
    ("日用品和清洁", r"SPEEDMART|LOTUS|TESCO|\bAEON\b|MYDIN|ECONSAVE|JAYA GROCER|KK (SUPER)?MART|MR\.? ?D\.?I\.?Y|CLEANING|DETERGENT|TOILET (ROLL|TISSUE|PAPER)|WATSON|GUARDIAN|ECO-?SHOP|PASAR ?RAYA|SUPERMARKET|HYPERMARKET|清洁|清潔|超市"),
]

# ════════════════════════════════════════════════════════════════
# 二、小工具：金额一律用「仙」的整数来算，不会有小数误差
# ════════════════════════════════════════════════════════════════
def rm(sen, plus=False):
    """12345 → 123.45"""
    s = f"{abs(sen) // 100:,}.{abs(sen) % 100:02d}"
    return ("-" if sen < 0 else "+" if plus and sen > 0 else "") + s


def to_sen(text):
    """把输入的金额变成仙。可以写 25.9、RM 1,088.10，也可以写 10+20+50。空白是 None，写错会报错。"""
    t = unicodedata.normalize("NFKC", str(text or "")).upper()
    t = re.sub(r"RM|MYR|[,\s]", "", t)
    if not t:
        return None
    total = 0
    for part in t.split("+"):
        if not re.fullmatch(r"-?\d+(\.\d{1,2})?", part):
            raise ValueError(text)
        try:
            total += int(Decimal(part) * 100)
        except InvalidOperation:
            raise ValueError(text)
    return total


def show_date(iso):
    return "/".join(reversed(iso.split("-"))) if iso else ""


def to_date(text, today=None):
    """22/12/2026、22-12-26、2026-12-22、22/12 都可以。写错会报错。"""
    today = today or dt.date.today()
    n = [int(x) for x in re.findall(r"\d+", unicodedata.normalize("NFKC", str(text or "")))]
    if len(n) == 1 and len(str(text).strip()) == 8:
        s = str(text).strip()
        n = [int(s[:2]), int(s[2:4]), int(s[4:])]
    if len(n) == 2:                                     # 没写年份：一月时写 28/12，是指去年
        n.append(today.year)
        if (n[1], n[0]) > ((today + dt.timedelta(days=31)).month, 31) and today.month < 12:
            n[2] -= 1
    if len(n) != 3:
        raise ValueError(text)
    y, m, d = n if n[0] > 31 else (n[2], n[1], n[0])
    x = dt.date(y + 2000 if y < 100 else y, m, d)
    if not 2000 <= x.year <= 2100:
        raise ValueError(text)
    return x.isoformat()


def last_sunday(today=None):
    today = today or dt.date.today()
    return (today - dt.timedelta(days=(today.weekday() + 1) % 7)).isoformat()


def ym_name(ym):
    return f"{int(ym[:4])}年{int(ym[5:7])}月"


def ym_move(ym, n):
    k = int(ym[:4]) * 12 + int(ym[5:7]) - 1 + n
    return f"{k // 12}-{k % 12 + 1:02d}"


def month_end(ym):
    return (dt.date.fromisoformat(ym_move(ym, 1) + "-01") - dt.timedelta(days=1)).isoformat()


def key_of(name):
    return re.sub(r"[^A-Z0-9\u4e00-\u9fff]", "", unicodedata.normalize("NFKC", name or "").upper())


def now_text():
    return dt.datetime.now().isoformat(timespec="seconds")


def ago(at):
    """2026-12-23T10:35:00 → 今天 10:35"""
    try:
        t = dt.datetime.fromisoformat(at)
    except (TypeError, ValueError):
        return ""
    d = (dt.date.today() - t.date()).days
    return {0: "今天", 1: "昨天"}.get(d, f"{t.day}/{t.month}" + ("" if t.year == dt.date.today().year else f"/{t.year}")) + t.strftime(" %H:%M")


def open_path(p):
    if os.name == "nt":
        getattr(os, "startfile")(str(p))
    else:
        subprocess.Popen(["open" if sys.platform == "darwin" else "xdg-open", str(p)], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)


def cn_number(n, digits="零一二三四五六七八九", units=("", "十", "百", "千"), big=("", "万", "亿")):
    """12503 → 一万二千五百零三。换一套字，就可以写付款单上的大写"""
    if n == 0:
        return digits[0]
    out, parts = "", []
    while n:
        parts.append(n % 10000)
        n //= 10000
    for i in range(len(parts) - 1, -1, -1):
        p, s, zero = parts[i], "", False
        for j in range(3, -1, -1):
            d = p // 10 ** j % 10
            if d:
                s += (digits[0] if zero and s else "") + digits[d] + units[j]
                zero = False
            else:
                zero = True
        if p:
            if out and (p < 1000 or (i + 1 < len(parts) and parts[i + 1] % 10 == 0 and p < 1000)):
                out += digits[0]
            out += s + big[i]
    return out


def cn_amount(sen):
    """付款单上的大写：7550 → 柒拾伍令吉伍拾仙正"""
    big = lambda n: cn_number(n, "零壹贰叁肆伍陆柒捌玖", ("", "拾", "佰", "仟"), ("", "萬", "億"))
    a, b = divmod(abs(sen), 100)
    return big(a) + "令吉" + (big(b) + "仙" if b else "") + "正"


def en_amount(sen):
    """付款单上的英文：7550 → SEVENTY FIVE AND CENTS FIFTY ONLY"""
    small = "ZERO ONE TWO THREE FOUR FIVE SIX SEVEN EIGHT NINE TEN ELEVEN TWELVE THIRTEEN FOURTEEN FIFTEEN SIXTEEN SEVENTEEN EIGHTEEN NINETEEN".split()
    tens = "TWENTY THIRTY FORTY FIFTY SIXTY SEVENTY EIGHTY NINETY".split()

    def three(n):
        w = [small[n // 100], "HUNDRED"] if n >= 100 else []
        n %= 100
        return w + ([small[n]] if 0 < n < 20 else [tens[n // 10 - 2]] + ([small[n % 10]] if n % 10 else []) if n else [])

    def words(n):
        out = []
        for k, name in ((10 ** 6, "MILLION"), (1000, "THOUSAND"), (1, "")):
            if n >= k:
                out += three(n // k) + ([name] if name else [])
                n %= k
        return " ".join(out) or "ZERO"
    a, b = divmod(abs(sen), 100)
    return words(a) + (f" AND CENTS {words(b)}" if b else "") + " ONLY"


# ════════════════════════════════════════════════════════════════
# 三、账本：所有资料存在一个 SQLite 文件里
# ════════════════════════════════════════════════════════════════
FIELDS = ["status", "type", "date", "party", "what", "amount", "tax", "cat", "fund", "pay", "ref", "note", "photo", "box", "warn", "raw", "sha", "created", "text", "place", "src"]
BLANK = {"status": "new", "type": "out", "date": "", "party": "", "what": "", "amount": None, "tax": None, "cat": "", "fund": "", "pay": "", "ref": "",
         "note": "", "photo": "", "box": "", "warn": "", "raw": "", "sha": "", "created": "", "text": "", "place": "", "src": ""}
NAMES = {"type": "收入还是支出", "date": "日期", "amount": "多少钱", "cat": "做什么用的", "what": "写清楚", "fund": "哪一本账", "party": "名字", "pay": "怎样付钱", "ref": "号码", "note": "备注"}


def show_value(k, v):
    """把一格的内容写成看得懂的字"""
    if v is None or v == "":
        return "（空）"
    if k == "amount":
        return "RM " + rm(v)
    if k == "date":
        return show_date(v)
    return ("收入" if v == "in" else "支出") if k == "type" else str(v)


def changes(old, new):
    """两个版本有什么不同"""
    return "；".join(f"{n}：{show_value(k, old.get(k))} → {show_value(k, new.get(k))}" for k, n in NAMES.items() if (old.get(k) or "") != (new.get(k) or ""))


def show_day(r):
    """旧账有些只知道月份"""
    d = r.get("date") or ""
    return ym_name(d[:7]) if d and r.get("src") == "month" else show_date(d)


def title_of(r):
    return f"{show_day(r) or '没有日期'}  {r.get('what') or r.get('party') or r.get('cat') or '还没写'}  RM {rm(r['amount']) if r.get('amount') is not None else '？'}"


# 教会的标志，原来的图，没有改过
LOGO = """\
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
"""
# 教会以前的账（2024 至 2026 年），第一次打开时放进账本。这一份没有放，因为它是公开的。
OLD = """"""


def old_rows():
    """放在程序里的旧账（从教会原来的 Excel 读出来的）"""
    if not OLD:
        return {}
    return json.loads(zlib.decompress(base64.b64decode("".join(OLD.split()))).decode("utf-8"))


class Book:
    """status：review = 等检查，ok = 存好了，deleted = 已删除（还留在文件里，可以救回来）"""

    def __init__(self, folder):
        self.folder = Path(folder)
        for n in (PHOTOS, REPORTS, BACKUPS, UNREAD):
            (self.folder / n).mkdir(parents=True, exist_ok=True)
        self.path = self.folder / "账目.db"
        old = self.path.exists()
        self.db = sqlite3.connect(str(self.path))
        self.db.row_factory = sqlite3.Row
        self.db.execute("PRAGMA journal_mode=TRUNCATE")  # 存的时候不用一直建立和删除小文件，快很多
        self._seen, self._set, self._all, self._top = -1, {}, {}, None
        cols = ", ".join(f"{f} {'INTEGER' if f in ('amount', 'tax') else 'TEXT'}" for f in FIELDS)
        self.db.execute(f"CREATE TABLE IF NOT EXISTS records (id INTEGER PRIMARY KEY AUTOINCREMENT, {cols})")
        self.db.execute("CREATE TABLE IF NOT EXISTS settings (k TEXT PRIMARY KEY, v TEXT)")
        less = [f for f in FIELDS if f not in {r[1] for r in self.db.execute("PRAGMA table_info(records)")}]
        if less:                                        # 旧版本的账本：先留一份，再加新的格子
            self.backup("升级前 " + dt.date.today().isoformat())
            for f in less:
                self.db.execute(f"ALTER TABLE records ADD COLUMN {f} TEXT DEFAULT ''")
        fresh = not self.db.execute("SELECT 1 FROM sqlite_master WHERE name='log'").fetchone()
        self.db.execute("CREATE TABLE IF NOT EXISTS log (id INTEGER PRIMARY KEY AUTOINCREMENT, at TEXT, act TEXT, rid INTEGER, title TEXT, what TEXT, old TEXT, new TEXT)")
        self.db.execute("CREATE TABLE IF NOT EXISTS drafts (id TEXT PRIMARY KEY, kind TEXT, rid INTEGER, v TEXT, at TEXT)")
        self.db.execute("CREATE TABLE IF NOT EXISTS unread (sha TEXT PRIMARY KEY, name TEXT, file TEXT, split INTEGER, at TEXT)")
        if fresh:                                       # 以前记的账，也放进「记录」
            for r in self.db.execute("SELECT * FROM records ORDER BY id").fetchall():
                for act in ["读收据" if r["photo"] else "新增"] + ["删除"] * (r["status"] == "deleted"):
                    self.db.execute("INSERT INTO log (at, act, rid, title, what) VALUES (?,?,?,?,?)", (r["created"], act, r["id"], title_of(dict(r)), "以前的版本记的"))
        self.db.execute("CREATE INDEX IF NOT EXISTS by_amount ON records (amount)")
        self.db.commit()
        self._map = None
        if old:
            self.backup()
        if self.get("format") != 3:
            if old:
                self.renew()
            self.put("format", 3)

    def backup(self, tag="", again=False):
        """每天第一次打开和关掉时备份，一天一份，保留最近 60 份。"""
        to = self.folder / BACKUPS / f"账目 {tag or dt.date.today().isoformat()}.db"
        if to.exists() and not again:
            return
        try:
            new = to.with_suffix(".tmp")                # 先写好再换上去，写到一半停电也不会弄坏旧的
            new.unlink(missing_ok=True)
            out = sqlite3.connect(str(new))
            with out:
                self.db.backup(out)
            out.close()
            os.replace(new, to)
            for f in sorted((self.folder / BACKUPS).glob("账目 2*.db"))[:-60]:
                f.unlink(missing_ok=True)
        except (OSError, sqlite3.Error):
            if tag:                                     # 升级前的备份一定要成功
                raise
            traceback.print_exc()

    # ---- 从以前的版本搬过来 ----
    def renew(self):
        """类别、账本和付款方式，换成现在用的名称"""
        funds = self.get("funds") or [[n, 0] for n in ("经常费", "建堂基金", "宣教基金")]
        first, used = funds[0][0], {r[0] for r in self.db.execute("SELECT DISTINCT fund FROM records WHERE status<>'deleted'")}
        own = set(self.get("cats_in", []) + self.get("cats_out", []))
        name = lambda k, v: MAIN if k == "fund" and v in ("", first) else v if k == "cat" and v in own else RENEW.get(v, v) if k != "fund" else v
        with self.db:
            for r in self.db.execute("SELECT id, cat, fund, pay FROM records").fetchall():
                self.db.execute("UPDATE records SET cat=?, fund=?, pay=? WHERE id=?", (name("cat", r["cat"]), name("fund", r["fund"]), name("pay", r["pay"]), r["id"]))
            for d in self.db.execute("SELECT id, v FROM drafts").fetchall():
                v = json.loads(d["v"])
                for k in ("cat", "fund", "pay"):
                    if k in v:
                        v[k] = name(k, v[k])
                if isinstance(v.get("a"), dict):
                    v["a"] = {name("cat", k): x for k, x in v["a"].items()}
                self.db.execute("UPDATE drafts SET v=? WHERE id=?", (json.dumps(v, ensure_ascii=False), d["id"]))
        self.put("books", [[b, funds[0][1] if b == MAIN else 0] for b in BOOKS] + [[n, o] for n, o in funds[1:] if (n in used or o) and n not in BOOKS])

    def empty(self):
        """还没有记过任何账"""
        return not self.db.execute("SELECT 1 FROM records").fetchone() and not any(o for _, o in self.books())

    def load_old(self):
        """把教会原来 Excel 里的账放进来，只放一次。返回笔数。"""
        x = old_rows()
        if not x or self.get("old_in"):
            return 0
        at, n = now_text(), 0
        with self.db:
            for b, d, t, c, a, w, note, place in x["rows"]:
                r = dict(BLANK, status="ok", type="in" if t else "out", date=d if len(d) > 7 else month_end(d), what=w, amount=a, cat=x["cats"][c], fund=x["books"][b], note=note, place=place,
                         src="old" if len(d) > 7 else "month", created=at)
                self.db.execute(f"INSERT INTO records ({', '.join(FIELDS)}) VALUES ({', '.join('?' * len(FIELDS))})", [r[f] for f in FIELDS])
                n += 1
        opened = dict(x["open"])
        self.put("books", [[b, opened.pop(b, o)] for b, o in self.books()] + [[b, o] for b, o in opened.items()])
        self.put("month_notes", dict(x.get("notes", {}), **self.get("month_notes", {})))
        self.put("old_in", n)
        self.log("放进旧账", what=f"{x['from']}至{x['to']}，共 {n} 笔，从教会原来的 Excel 放进来")
        return n

    # ---- 设置 ----
    def fresh(self):
        """账本改过了没有？改过才重新读，没有改就用记着的，窗口才会快"""
        if self._seen != self.db.total_changes:
            self._seen, self._all, self._top = self.db.total_changes, {}, None
            self._set = {r["k"]: r["v"] for r in self.db.execute("SELECT k, v FROM settings")}

    def get(self, k, default: Any = None) -> Any:
        self.fresh()
        v = self._set.get(k)
        return json.loads(v) if v is not None else default

    def put(self, k, v):
        self._map = None
        with self.db:
            self.db.execute("INSERT INTO settings VALUES (?,?) ON CONFLICT(k) DO UPDATE SET v=excluded.v", (k, json.dumps(v, ensure_ascii=False)))

    @property
    def name(self):
        return self.get("name", "") or CHURCH

    # ---- 账本和类别 ----
    def books(self):
        """[[名称, 一开始有多少（仙）], ...]"""
        return self.get("books") or [[b, 0] for b in BOOKS]

    def topups(self):
        """类别 → 钱放进哪一本账。例如「给教会 Petty Cash」会放进「教会 Petty Cash」"""
        self.fresh()
        if self._top is None:
            self._top = dict({"给" + b: b for b, _ in self.books() if b not in (MAIN, FD)}, **{"放进 FD": FD})
        return self._top

    def layout(self):
        """整份类别表：SECT，加上每本 Petty Cash 和自己加的类别"""
        out = []
        for t, head, sub, items in SECT:
            items = list(items)
            if head in ("额外收入", "额外支出"):
                items[-1:-1] = [(c, "", 1) for c in self.get("cats_" + t, [])]
            if t == "out" and head in ("事工支出", "额外支出"):
                mine = [(c, b, 0) for c, b in self.topups().items() if b != FD and (b.startswith(("青少年", "闪亮星")) == (head == "事工支出"))]
                items[len(items) - (head == "额外支出"):len(items) - (head == "额外支出")] = mine
            out.append((t, head, sub, items))
        return out

    def info(self, cat, typ="out"):
        """一个类别放在报告的哪里：（收入或支出，大标题，小标题，印的字，自己一行，次序）"""
        if self._map is None:
            self._map, i = {}, 0
            for t, head, sub, items in self.layout():
                for c, label, own in items:
                    self._map[c] = (t, head, sub, label or c, own, i)
                    i += 1
        return self._map.get(cat) or (typ, "额外收入" if typ == "in" else "额外支出", "", cat, 1, 999)

    def cats(self, typ, fund=MAIN):
        """这个类型可以选的类别。Petty Cash 里没有薪资、FD 这些"""
        out = [c for t, head, sub, items in self.layout() for c, _, _ in items if t == typ]
        if fund != MAIN:
            out = [c for c in out if self.info(c)[1] != LOW and c not in self.topups()]
        return out + [MOVE] * (fund == MAIN)

    def label(self, r):
        """报告里那一行印什么字"""
        t, head, sub, label, own, _ = self.info(r["cat"], r["type"])
        if r["cat"] == "上个月的主日奉献" and not r["what"]:
            return f"{int(ym_move(r['date'][:7], -1)[5:])}月份主日奉献"
        return r["what"] if own and r["what"] else label

    def rename_books(self, ren):
        """账本改了名：旧的账和写到一半的也一起改（先换成临时名称，两本对调名称也不会混在一起）"""
        if not ren:
            return
        new = dict(ren)
        with self.db:
            for i, (a, _) in enumerate(ren):
                self.db.execute("UPDATE records SET fund=? WHERE fund=?", (f"\x00{i}", a))
                self.db.execute("UPDATE records SET cat=? WHERE cat=?", (f"\x01{i}", "给" + a))
            for i, (_, b) in enumerate(ren):
                self.db.execute("UPDATE records SET fund=? WHERE fund=?", (b, f"\x00{i}"))
                self.db.execute("UPDATE records SET cat=? WHERE cat=?", ("给" + b, f"\x01{i}"))
            for d in self.db.execute("SELECT id, v FROM drafts").fetchall():
                v = json.loads(d["v"])
                if v.get("fund") in new:
                    self.db.execute("UPDATE drafts SET v=? WHERE id=?", (json.dumps(dict(v, fund=new[v["fund"]]), ensure_ascii=False), d["id"]))
        name = lambda k: "fund:" + new[k[5:]] if k.startswith("fund:") and k[5:] in new else k
        self.put("charts", [dict(c, items=[name(k) for k in c["items"]]) for c in self.get("charts", [])])

    # ---- 账目 ----
    def save(self, r, act=""):
        """新账目写进去，旧账目更新。act 是写进「记录」的动作。返回编号。"""
        v = [r.get(f, BLANK[f]) for f in FIELDS]
        with self.db:
            if r.get("id"):
                rid, old = r["id"], self.one(r["id"])
                v[FIELDS.index("created")] = old["created"]
                self.db.execute(f"UPDATE records SET {', '.join(f + '=?' for f in FIELDS)} WHERE id=?", v + [rid])
            else:
                old = None
                v[FIELDS.index("created")] = now_text()
                rid = self.db.execute(f"INSERT INTO records ({', '.join(FIELDS)}) VALUES ({', '.join('?' * len(FIELDS))})", v).lastrowid
            if act:
                self.log(act, rid, r, changes(old, r) if old else "，".join(x for x in (show_value("type", r["type"]), r["cat"], r["fund"], r["party"]) if x), old)
        return rid

    def status(self, rid, s, act):
        with self.db:
            r = self.one(rid)
            self.db.execute("UPDATE records SET status=? WHERE id=?", (s, rid))
            self.log(act, rid, r, "", r)

    # ---- 记录：每一次改动都写下来，只加不删 ----
    def log(self, act, rid=None, r=None, what="", old=None):
        keep = lambda x: json.dumps({k: x.get(k) for k in ["status", *NAMES]}, ensure_ascii=False) if x else None
        with self.db:
            self.db.execute("INSERT INTO log (at, act, rid, title, what, old, new) VALUES (?,?,?,?,?,?,?)", (now_text(), act, rid, title_of(r) if r else "", what, keep(old), keep(r)))

    def history(self, limit=3000):
        return [dict(r) for r in self.db.execute("SELECT log.*, records.status AS now FROM log LEFT JOIN records ON records.id = log.rid ORDER BY log.id DESC LIMIT ?", (limit,))]

    # ---- 写到一半的内容 ----
    def draft_put(self, did, kind, rid, v):
        with self.db:
            self.db.execute("INSERT INTO drafts VALUES (?,?,?,?,?) ON CONFLICT(id) DO UPDATE SET v=excluded.v, at=excluded.at", (did, kind, rid, json.dumps(v, ensure_ascii=False), now_text()))

    def draft_get(self, did):
        r = self.db.execute("SELECT * FROM drafts WHERE id=?", (did,)).fetchone()
        return dict(r, v=json.loads(r["v"])) if r else None

    def draft_del(self, did):
        with self.db:
            self.db.execute("DELETE FROM drafts WHERE id=?", (did,))

    def drafts(self):
        """写到一半的；账目已经删除的就不算"""
        rows = self.db.execute("SELECT drafts.* FROM drafts LEFT JOIN records ON records.id = drafts.rid WHERE drafts.rid IS NULL OR records.status IN ('ok','review') ORDER BY drafts.at DESC")
        return [dict(r, v=json.loads(r["v"])) for r in rows]

    # ---- 还没读的照片：先复制一份，关掉程序也不会忘记 ----
    def unread_add(self, path, name, sha, split):
        to = self.folder / UNREAD / (sha[:10] + Path(name).suffix.lower())
        to.write_bytes(Path(path).read_bytes())
        with self.db:
            self.db.execute("INSERT OR REPLACE INTO unread VALUES (?,?,?,?,?)", (sha, name, to.name, int(split), now_text()))
        return to

    def unread(self):
        return [dict(r) for r in self.db.execute("SELECT * FROM unread ORDER BY at, rowid")]

    def unread_del(self, sha):
        r = self.db.execute("SELECT file FROM unread WHERE sha=?", (sha,)).fetchone()
        if r:
            with self.db:
                self.db.execute("DELETE FROM unread WHERE sha=?", (sha,))
            try:
                (self.folder / UNREAD / r["file"]).unlink()
            except OSError:
                pass

    def one(self, rid):
        r = self.db.execute("SELECT * FROM records WHERE id=?", (rid,)).fetchone()
        return dict(r) if r else None

    def all(self, status="ok"):
        self.fresh()
        if status not in self._all:
            self._all[status] = [dict(r) for r in self.db.execute("SELECT * FROM records WHERE status=? ORDER BY date, id", (status,))]
        return [dict(r) for r in self._all[status]]

    def months(self):
        return [r[0] for r in self.db.execute("SELECT DISTINCT substr(date,1,7) FROM records WHERE status='ok' ORDER BY 1 DESC")]

    def parties(self):
        return [r[0] for r in self.db.execute("SELECT party FROM records WHERE status='ok' AND party<>'' GROUP BY party ORDER BY max(id) DESC LIMIT 200")]

    def often(self, typ, n=8):
        """最近最常用的类别"""
        rows = self.db.execute("SELECT cat, count(*) FROM (SELECT cat FROM records WHERE status='ok' AND type=? AND src='' ORDER BY id DESC LIMIT 200) GROUP BY cat ORDER BY 2 DESC", (typ,))
        have = self.cats(typ)
        return [r[0] for r in rows if r[0] in have and r[0] != MOVE][:n]

    def last_of(self, cat, before):
        """上一次这个类别付了多少（按「每月固定开销」时，用来帮她先填好）"""
        rows = self.db.execute("SELECT date, amount, what FROM records WHERE status='ok' AND fund=? AND cat=? AND date<? ORDER BY date DESC, id DESC LIMIT 6", (MAIN, cat, before)).fetchall()
        if not rows:
            return None
        ym = rows[0]["date"][:7]
        return ym, [r["amount"] for r in rows if r["date"][:7] == ym]

    def seen(self, sha):
        return bool(self.db.execute("SELECT 1 FROM records WHERE sha=? AND status<>'deleted'", (sha,)).fetchone())

    def learn(self, raw):
        """同一家店以前检查过，就用上次的名称、类别和账本。"""
        k = key_of(raw)
        if len(k) < 4:
            return None
        best, hit = 0.86, None
        for r in self.db.execute("SELECT raw, party, cat, fund, type FROM records WHERE status='ok' AND raw<>'' ORDER BY id DESC LIMIT 3000"):
            k2 = key_of(r["raw"])
            s = 1.0 if k2 == k else difflib.SequenceMatcher(None, k, k2).ratio() if abs(len(k) - len(k2)) < 6 else 0
            if s > best:
                best, hit = s, dict(r)
                if s == 1:
                    break
        return hit

    def twin(self, r):
        """找可能重复的一笔：同类型、同数目，而且同一天或同一个号码。"""
        if r["amount"] is None or not r["date"]:
            return None
        for o in self.db.execute("SELECT * FROM records WHERE status IN ('ok','review') AND type=? AND amount=? AND id<>?", (r["type"], r["amount"], r.get("id") or 0)):
            a, b = key_of(o["ref"]), key_of(r["ref"])
            if (a and a == b) or (o["date"] == r["date"] and not (a and b) and not (o["cat"] != r["cat"] and r["cat"] in OFFERINGS + USUAL)):
                return dict(o)
        return None

    def issues(self, r):
        """这一笔有什么要留意"""
        w = [x for x in (r["warn"] or "").split("\n") if x]
        if r["amount"] is None:
            w.append("看不清是多少钱，请照着照片写。")
        if not r["date"]:
            w.append("看不清日期，请照着照片写。")
        elif r["date"] > dt.date.today().isoformat() and r["src"] != "month":
            w.append("日期在今天之后。")
        elif r["status"] == "review" and r["date"] < (dt.date.today() - dt.timedelta(days=300)).isoformat():
            w.append("日期是很久以前，请看看有没有读错。")
        o = self.twin(r) if r["status"] == "review" else None
        if o:
            w.append(f"可能记过了：{title_of(o)}。")
        return w

    # ---- 统计 ----
    def flow(self, r):
        """这一笔会动到哪几本账：[(账本, 收入或支出)]。给 Petty Cash 的钱，两本账都会写"""
        if r["cat"] == MOVE:
            return []
        out = [(r["fund"] or MAIN, r["type"])]
        if out[0][0] == MAIN:
            to = self.topups().get(r["cat"]) if r["type"] == "out" else FD if r["cat"] == "FD 拿回来" else None
            if to:
                out.append((to, "in" if r["type"] == "out" else "out"))
        return out

    def pockets(self, recs):
        """每一本账：[名称, 一开始, 收入, 支出, 剩下]"""
        rows = {n: [n, o, 0, 0, 0] for n, o in self.books()}
        for r in recs:
            for b, t in self.flow(r):
                x = rows.setdefault(b, [b, 0, 0, 0, 0])
                x[2 if t == "in" else 3] += r["amount"]
        for x in rows.values():
            x[4] = x[1] + x[2] - x[3]
        return list(rows.values())

    def ledger(self, name, a="", b="9999", recs=None):
        """一本 Petty Cash 从 a 到 b 之前的每一笔，跟教会原来的格式一样。返回（之前剩下，[(日期, 项目, 收入, 支出, 剩下, 账目)]）"""
        left, rows = dict(self.books()).get(name, 0), []
        for r in recs if recs is not None else self.all():
            for x, t in self.flow(r):
                if x != name or r["date"] >= b:
                    continue
                v = r["amount"]
                if r["date"] < a:
                    left += v if t == "in" else -v
                    continue
                mirror = (r["fund"] or MAIN) != name
                rows.append([r, ("Petty Cash" if name != FD else r["what"] or r["cat"]) if mirror else r["what"] or self.label(r), v if t == "in" else None, v if t == "out" else None, 0])
        now = left
        for x in rows:
            now += (x[2] or 0) - (x[3] or 0)
            x[4] = now
        return left, rows

    def sheet(self, ym, recs=None):
        """一个月的收入和支出，照教会原来的格式：每个大标题一段，最后是 Total、Balance、Last Month Balance、Grand Total"""
        main = [r for r in (recs if recs is not None else self.all()) if (r["fund"] or MAIN) == MAIN and r["cat"] != MOVE]
        sign = lambda r: r["amount"] if r["type"] == "in" else -r["amount"]
        last = dict(self.books()).get(MAIN, 0) + sum(sign(r) for r in main if r["date"][:7] < ym)
        parts, low, tot = {}, [], {"in": 0, "out": 0}
        for r in main:
            if r["date"][:7] != ym:
                continue
            t, head, sub, _, _, at = self.info(r["cat"], r["type"])
            if head == LOW or r["place"] == "low":
                low.append([self.label(r), sign(r), r["id"]])
                continue
            tot[r["type"]] += r["amount"]
            p = parts.setdefault((r["type"], head, sub), {})
            x = p.setdefault((at, self.label(r)), [self.label(r), 0, r["cat"], [], r["type"]])
            x[1] += r["amount"]
            x[3].append(r["id"])
        order = {(t, h, s): i for i, (t, h, s, _) in enumerate(self.layout())}
        out = []
        for k in sorted(parts, key=lambda k: order.get(k, 99)):
            lines = [parts[k][q] for q in sorted(parts[k], key=lambda q: q[0])]
            out.append({"type": k[0], "head": k[1], "sub": k[2], "lines": lines, "sum": sum(x[1] for x in lines)})
        bal = tot["in"] - tot["out"]
        return {"ym": ym, "parts": out, "in": tot["in"], "out": tot["out"], "bal": bal, "last": last, "low": low, "grand": last + bal + sum(x[1] for x in low)}

    def real(self, recs=None):
        """真正收到和用掉的钱（看「钱用在哪里」）：Petty Cash 看里面买了什么，不看拿了多少；预支和还款不算"""
        skip = {"给" + b for b in SEE_IN} | {LOAN_IN, LOAN_OUT, MOVE}
        for r in recs if recs is not None else self.all():
            if (r["fund"] or MAIN) not in (MAIN, *SEE_IN) or r["cat"] in skip or self.info(r["cat"])[1] == LOW:
                continue
            yield r

    def group(self, r):
        """「钱用在哪里」的一大类"""
        t, head, sub, *_ = self.info(r["cat"], r["type"])
        if r["type"] == "in":
            return "什一奉献" if r["cat"] == "什一奉献" else "普通奉献" if head == "固定收入" else "感恩奉献" if r["cat"] == "感恩奉献" else "额外收入"
        return "福音车" if sub == "交通" or head == "福音车" else "事工支出" if head in ("事工支出", "活动") else "额外支出" if head == "额外支出" else "营运支出"

    def share(self, a, b, recs=None):
        """从 a 到 b 之前，钱从哪里来、用在哪里：{大类: [数目, {类别: 数目}]}"""
        out: dict = {"in": {k: [0, {}] for k in ("什一奉献", "普通奉献", "额外收入", "感恩奉献")}, "out": {k: [0, {}] for k in ("营运支出", "福音车", "事工支出", "额外支出")}}
        for r in self.real(recs):
            if a <= r["date"] < b:
                x = out[r["type"]][self.group(r)]
                x[0] += r["amount"]
                x[1][r["cat"]] = x[1].get(r["cat"], 0) + r["amount"]
        return out


# ════════════════════════════════════════════════════════════════
# 四、读收据、电子钱包和转账的图：先认字，再从文字里找日期、数目和名字
# ════════════════════════════════════════════════════════════════
_engine = None
_engine_lock = threading.Lock()
_run_lock = threading.Lock()


def engine():
    global _engine
    with _engine_lock:
        if _engine is None:
            importlib.import_module("onnxruntime")      # 先试这个：Windows 少了组件时，才看得到真正的原因
            from rapidocr import RapidOCR
            half = max(1, min(4, (os.cpu_count() or 2) // 2))    # 只用一半的力气，电脑才不会慢下来
            _engine = RapidOCR(params={"Global.log_level": "error", "EngineConfig.onnxruntime.intra_op_num_threads": half, "EngineConfig.onnxruntime.inter_op_num_threads": 1})
        return _engine


def _ocr(img, top=0):
    import numpy as np
    e = engine()
    with _run_lock:
        r = e(np.asarray(img)[:, :, ::-1], use_det=True, use_cls=False, use_rec=True, text_score=0.3)
    if r is None or getattr(r, "boxes", None) is None or not getattr(r, "txts", None):
        return []
    return [(t, float(s), [(float(x), float(y) + top) for x, y in b])
            for b, t, s in zip(r.boxes, r.txts, r.scores) if t and t.strip()]


def ocr_lines(img):
    """照片 → [(文字, 可信度, 四个角)]。很长的收据分段读，字才不会太小。"""
    w, h = img.size
    if h <= 2.2 * w or h < 1500:
        return _ocr(img)
    n = max(2, round(h / (1.7 * w)))
    step, lap, out = h / n, 0.12 * w, []
    for i in range(n):
        a, b = max(0, int(i * step - lap)), min(h, int((i + 1) * step + lap))
        for t, s, q in _ocr(img.crop((0, a, w, b)), a):
            cy = sum(p[1] for p in q) / 4
            if i * step <= cy < (i + 1) * step or (i == n - 1 and cy >= h):
                out.append((t, s, q))
    return out


def _quality(lines):
    n = sum(len(t) for t, _, _ in lines)
    return sum(s * len(t) for t, s, _ in lines) / n if n else 0


def _sideways(lines):
    tall = wide = 0
    for t, _, q in lines:
        if len(t) >= 4:
            dx, dy = q[1][0] - q[0][0], q[1][1] - q[0][1]
            ex, ey = q[3][0] - q[0][0], q[3][1] - q[0][1]
            hgt, wid = abs(ey) + abs(dy), abs(dx) + abs(ex)
            tall += hgt > 1.5 * wid
            wide += hgt <= 1.5 * wid
    return tall > wide


def read_photo(img):
    """读一张照片；横放或倒放的会自动转正。返回（文字行，转正后的照片）。"""
    from PIL import ImageOps
    img = ImageOps.exif_transpose(img).convert("RGB")
    if max(img.size) > 6000:
        img.thumbnail((6000, 6000))
    lines = ocr_lines(img)
    turns = [90, 270] if _sideways(lines) else [180] if lines and _quality(lines) < 0.8 else []
    best = (0 if len(turns) == 2 else _quality(lines), lines, img)
    for a in turns:
        im2 = img.rotate(a, expand=True)
        l2 = ocr_lines(im2)
        if _quality(l2) > best[0]:
            best = (_quality(l2), l2, im2)
    return best[1], best[2]


def spots(lines, img, total, date):
    """文字范围、总额、日期在照片里的位置（0 至 1），核对时用来放大和画框"""
    w, h = img.size

    def frac(pts, pad):
        xs, ys = [p[0] for p in pts], [p[1] for p in pts]
        return [round(min(1, max(0, v)), 4) for v in ((min(xs) - pad) / w, (min(ys) - pad) / h, (max(xs) + pad) / w, (max(ys) + pad) / h)]
    good = [(t, q) for t, s, q in lines if s >= 0.5]
    out = {}
    if good:
        out["all"] = frac([p for _, q in good for p in q], 0.03 * w)
        out["line"] = round(statistics.median(abs(q[3][1] - q[0][1]) for _, q in good) / h, 5)     # 一行字有多高
    a = [q for t, q in good if total and total in amounts(t)]
    if a:
        out["amount"] = frac(max(a, key=lambda q: ("TOTAL" in flat(near_text(good, q))) * 2 + sum(p[1] for p in q) / 4 / h), 0.006 * w)
    d = [q for t, q in good if date and any(x.isoformat() == date for x in dates(t, dt.date.today()))]
    if d:
        out["date"] = frac(d[0], 0.006 * w)
    return json.dumps(out)


def near_text(good, q):
    """跟这个框同一行的字"""
    y, hgt = sum(p[1] for p in q) / 4, abs(q[3][1] - q[0][1])
    return " ".join(t for t, k in good if abs(sum(p[1] for p in k) / 4 - y) < 0.7 * hgt)

_MON = {}
for _i, _m in enumerate(("JAN JANUARY JANUARI", "FEB FEBRUARY FEBRUARI", "MAR MARCH MAC", "APR APRIL", "MAY MEI", "JUN JUNE",
                         "JUL JULY JULAI", "AUG AUGUST OGOS OGO", "SEP SEPT SEPTEMBER", "OCT OCTOBER OKT OKTOBER",
                         "NOV NOVEMBER", "DEC DECEMBER DIS DISEMBER"), 1):
    for _w in _m.split():
        _MON[_w] = _i
_MW = "(" + "|".join(sorted(_MON, key=len, reverse=True)) + ")"


def half(t):
    """全角字转半角，并修正数字里常见的误读。"""
    t = unicodedata.normalize("NFKC", str(t))
    t = re.sub(r"(?<=\d)[oO](?=[\d.,/\-]|\b)", "0", t)
    t = re.sub(r"(?<=RM)[Il|](?=\d)", "1", t)
    t = re.sub(r"(?<=[\d][.,])[oO](?=[\doO]\b)", "0", t)
    return re.sub(r"(?<=\d\.\d)[oO]\b", "0", t)


def flat(t):
    return re.sub(r"[\s:.\-_*=~'`,;()\[\]/\\|]+", "", half(t)).upper()


# ---- 金额 ----
_AMT = re.compile(r"(?<![\d.,/:])(-?)\s?((?:\d{1,3}(?:,\d{3})+|\d{1,7})\.\d{2})(?![\d%])(?!\s*%)(?![.,/:]\d)")


def amounts(t):
    """一行文字里的所有金额，单位是仙。"""
    t = half(t)
    t = re.sub(r"(?<=\d)\s?\.\s(?=\d{2}\b)|(?<=\d)\s\.(?=\d{2}\b)", ".", t)
    out = [(-1 if m[1] else 1) * int(m[2].replace(",", "").replace(".", "")) for m in _AMT.finditer(t)]
    if not out:
        out = [int(m[1] + m[2]) for m in re.finditer(r"(?<![\d.,])(\d{1,5}),(\d{2})(?![\d,.])", t)]
    return out


def whole(t):
    """没有小数的金额，例如手写单的 RM50 或 150元。"""
    t = half(t).upper()
    m = re.findall(r"(?:RM|MYR|¥|\$)\s*(\d{1,3}(?:,\d{3})+|\d{1,6})(?![\d.,%])", t) or re.findall(r"(?<![\d.,])(\d{1,3}(?:,\d{3})+|\d{1,6})\s*(?:元|块|令吉|/-)", t)
    return [int(x.replace(",", "")) * 100 for x in m]


# ---- 日期 ----
def dates(t, today):
    t, out = half(t).upper().replace("~", "-"), []

    def add(y, m, d):
        y, m, d = int(y), int(m), int(d)
        y += 2000 if y < 100 else 0
        if m > 12 >= d:
            m, d = d, m
        try:
            x = dt.date(y, m, d)
        except ValueError:
            return
        if dt.date(2000, 1, 1) <= x <= today + dt.timedelta(days=1):
            out.append(x)
    for m in re.finditer(r"(20\d{2})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})(?!\d{3})", t):
        add(m[1], m[2], m[3])
    for m in re.finditer(r"(?<!\d)(\d{1,2})(?:ST|ND|RD|TH)?[\s\-/.,']*" + _MW + r"[\s\-/.,']*(20\d{2}|\d{2})(?!\d)", t):
        add(m[3], _MON[m[2]], m[1])
    for m in re.finditer(_MW + r"[\s\-/.,']*(\d{1,2})(?:ST|ND|RD|TH)?[\s\-/.,']+(20\d{2})", t):
        add(m[3], _MON[m[1]], m[2])
    for m in re.finditer(r"(?<!\d)(\d{1,2})\s*[-/.]+\s*(\d{1,2})\s*[-/.]+\s*(20\d{2})", t):
        add(m[3], m[2], m[1])
    if not out:
        for m in re.finditer(r"(?<![\dA-Z.\-/])(\d{1,2})([-/.])(\d{1,2})\2(\d{2})(?=$|[^\d.\-/]|\d{1,2}:\d)", t):
            add(m[4], m[3], m[1])
    if not out:
        m = re.search(r"(?<!\d)(\d{2})(\d{2})(20\d{2})\s+\d{1,2}:\d{2}", t) or re.search(r"(?<![\dA-Z])(\d{2})-(\d{2})-(\d{2})\d?\s+\d{1,2}:\d{2}", t)
        if m:
            add(m[3], m[2], m[1])
    if not out:                                        # 分隔号没认出来：27032018、2703/2018、20180327
        for m in re.finditer(r"(?<![\dA-Z])([0-3]\d)/?([01]\d)/?(20[1-4]\d)(?!\d)", t):
            add(m[3], m[2], m[1])
        for m in re.finditer(r"(?<![\dA-Z])(20[1-4]\d)([01]\d)([0-3]\d)(?!\d)", t):
            add(m[1], m[2], m[3])
    return out


# ---- 把文字排成一行一行 ----
def make_rows(lines):
    ang = [math.atan2(q[1][1] - q[0][1], q[1][0] - q[0][0]) for t, _, q in lines if len(t) >= 6]
    a = -statistics.median(ang) if len(ang) >= 4 else 0
    c, s, boxes = math.cos(a), math.sin(a), []
    for t, _, q in lines:
        p = [(x * c - y * s, x * s + y * c) for x, y in q]
        xs, ys = [v[0] for v in p], [v[1] for v in p]
        boxes.append((t, min(xs), max(xs), min(ys), max(ys)))
    boxes.sort(key=lambda b: b[3] + b[4])
    rows = []
    for b in boxes:
        best, home = 0.45, None
        for r in rows[-8:]:
            n = min(r, key=lambda o: max(o[1] - b[2], b[1] - o[2], 0))
            if min(n[2], b[2]) - max(n[1], b[1]) > 0.3 * min(n[2] - n[1], b[2] - b[1]):
                continue
            ov = (min(n[4], b[4]) - max(n[3], b[3])) / max(1, min(n[4] - n[3], b[4] - b[3]))
            if ov > best:
                best, home = ov, r
        if home is None:
            rows.append([b])
        else:
            home.append(b)
    for r in rows:
        r.sort(key=lambda b: b[1])
    rows.sort(key=lambda r: sum(b[3] + b[4] for b in r) / len(r))
    return rows


# ---- 总额 ----
_T_NO = re.compile(r"SUB-?T|小计|小計|TOT(AL)?(QTY|QUANT|ITEM|NO|DISC|SAV|TAX|GST|SST|EXC|POINT|BEFORE|WEIGHT|LINE|PCS|UNIT|\d+%?SUPP)|(TAX|GS[TI1]|SST)(TOTAL|PAYABLE|AMOUNT)|TAXABLE|EXCL|INCLUDEDIN|SAVING|POINTS?|ITEMCOUNT|不含税")
_T_HI = re.compile(r"GRANDT|NETT?TOTAL|NETT?AM(OUN)?T|^NETT?$|PAYABLE|AMOUNTDUE|TOTALDUE|BALANCEDUE|^DUE$|JUMLAHBESAR|JUMLAHBAYAR|PERLUDIBAYAR|AFTERROUND|ROUND\w*TOTAL|TOTALROUNDED|TOTAL\w*INC|TOTALAMOUNT|TOBEPAID|A[MN]OUNTINC|TOTALSALES|BILLTOTAL|应付|應付|实付|實付|总计|總計|总额|總額|合计|合計|总金额|總金額|共计|共計|总共|總共")
_T_LO = re.compile(r"T[O0]TA?[L1I]|JUMLAH|AMAUN|总数|總數")
_PAID = re.compile(r"^(CASH|TUNAI|ACCEPTED|PAID|PAY|PAYMENT|RECEIVED|TOTALPAID|AMOUNTPAID|TENDER|AMOUNTTENDER|CASHTENDER|CASHPAID|CASHRECE|现金|現金|收现|實收|实收)(?!IER|BILL|SALE|RECEIPT|INV|TYPE|MODE|CHANGE)")
_CHANGE = re.compile(r"CHANGE|^BAKI|找零|找回|找赎|找贖|CHGDUE")
_CARD = re.compile(r"VISA|MASTER|DEBIT|CREDIT|CARDPAY|KADKREDIT|EWALLET|TOUCHNGO|TNG|DUITNOW|GRABPAY|BOOST")
_TAXWORD = re.compile(r"GS[TI1]|SST|TAX|CUKAI|税|稅")
_SUMMARY = re.compile(r"(GST|SST|TAX)(SUMMARY|ANALYSIS|SUM)|税务摘要")


def label_of(t):
    """去掉金额，只留下说明的字"""
    return re.sub(r"RM|MYR", "", flat(_AMT.sub(" ", half(t))))


def find_total(texts):
    """返回（总额，把握）。把每一行里「说明 金额」分段，看哪个最像总额，再用「付款减找零」核对。"""
    seg, after = [], False
    for i, t in enumerate(texts):
        after = after or bool(_SUMMARY.search(flat(t)))
        for s in re.split(r"(?<=\d\.\d\d)\)?\s+(?=[A-Za-z\u4e00-\u9fff]{3})", half(t)):
            seg.append((label_of(s), amounts(s), s, i, after))
    count = {}
    for _, v, *_ in seg:
        for x in v:
            count[x] = count.get(x, 0) + 1
    paid = [x for f, v, *_ in seg if _PAID.search(f) for x in v if x > 0]
    change = [x for f, v, *_ in seg if _CHANGE.search(f) for x in v if x >= 0]
    exact = {p - c for p in paid for c in change if count.get(p - c) and p - c > 0}
    card = {x for f, v, *_ in seg if _CARD.search(f) for x in v if x > 0}
    big = max([x for f, v, *_ in seg if not (_PAID.search(f) or _CHANGE.search(f)) for x in v] or [0])
    cand, weak = {}, []

    def put(x, w, i, tax=False):
        if x and x > 0:
            w += 0.8 * (count.get(x, 0) > 1) + 3 * (x in exact) + 0.8 * (x in card) + 0.4 * i / max(1, len(texts))
            w -= 2.5 * (tax and x < 0.12 * big)
            cand[x] = max(cand.get(x, -9), w)
    for n, (f, v, s, i, late) in enumerate(seg):
        inc = "TOTAL" in f and "INC" in f and "EXC" not in f and "INCLUDEDIN" not in f and "SUPP" not in f
        if _T_NO.search(f) and not inc:
            if re.search(r"SUB-?T|小计|小計", f) and v:
                weak.append(max(v))
            continue
        w = 3 if inc or _T_HI.search(f) else 2 if _T_LO.search(f) else 0
        if not w or _CHANGE.search(f) or (change and _PAID.search(f)):
            continue
        w, tax = w - 2 * late, bool(_TAXWORD.search(f))
        if not v:                                      # 28-90、28:90 其实是 28.90
            v = [int(a + b) for a, b in re.findall(r"(?<![\d.,:/\-])(\d{1,5})[-:](\d{2})(?![\d:/\-])", s)]
        v = [x for x in v if x > 0] or [-x for x in v if x < 0 and w >= 3]
        if v:
            put(max(v), w - 0.4 * (len(v) > 2), i, tax)
            continue
        near = [j for j in (n + 1, n - 1) if 0 <= j < len(seg) and seg[j][1] and not re.search(r"[A-Z\u4e00-\u9fff]", seg[j][0])]
        if near:                                       # 金额有时写在下一行
            put(max(seg[near[0]][1]), w - 0.7, i, tax)
            continue
        ints = whole(s) or [int(x) * 100 for x in re.findall(r"(?<![\d.])(\d{1,6})(?![\d.%])", s.split(":")[-1])]
        if ints:
            put(max(ints), w - 1.2, i, tax)
    for x in exact | card:
        put(x, 1.0, 0)
    if not change:                                     # 没有找零，付多少就是多少
        for x in paid:
            put(x, 1.2, 0)
    if not cand:
        for x in weak:
            put(x, 0.5, 0)
    if cand:
        x = max(cand, key=lambda k: (cand[k], k))
        if x % 5:                                      # 现金要凑到 5 仙：有凑整后的总额就用那个
            near = [y for y in count if y % 5 == 0 and abs(y - x) <= 4 and y > 0]
            if near:
                y = max(near, key=lambda k: cand.get(k, 0))
                return y, max(cand[x], cand.get(y, 0))
        return x, cand[x]
    every = [x for f, v, *_ in seg if not (_PAID.search(f) or _CHANGE.search(f)) for x in v if x > 0] or [x for t in texts for x in whole(t)]
    return (max(every), 0) if every else (None, 0)


# ---- 商家 ----
_CO = re.compile(r"SDN|BHD|BERHAD|ENTERPRISE|TRADING|RESTORAN|RESTAURANT|KEDAI|PASAR|MARKET|PERNIAGAAN|SYARIKAT|\bPLT\b|HARDWARE|STATIONER|PHARMACY|FARMASI|BAKERY|CAFE|KOPITIAM|STORE|MART|有限公司|公司|企业|貿易|贸易|商店|餐馆|餐馆|餐厅|餐廳|酒家|酒楼|酒樓|饭店|海鲜|海鮮|茶室|超市|书局|書局|文具|印刷|五金|花店|琴行|药房|藥房|中心|教会|教會")
_NOTCO = re.compile(r"^(TAX)?INVOICE|RECEIPT|RESIT|WELCOME|THANKYOU|TERIMAKASIH|CASHBILL|CASHSALE|CASHIER|^DATE|^TARIKH|^TEL|^FAX|GSTREG|GSTID|SSTREG|SSTNO|GSTNO|^NO\d|^LOT\d|JALAN|^JLN|TAMAN|COREG|REGNO|ROCNO|COMPANYREG|HTTP|WWW|@|^收据|^收據|^发票|欢迎|多谢|谢谢|电话|地址|日期|^单号|DUPLICATE|REPRINT|CUSTOMERCOPY|TABLE|SHOPPING|^\d+$")


_ADDR = re.compile(r"\bJ(ALAN|LN|L)\b|\b\d{5}\b\s*[A-Z]|^\W*(JOHOR|SELANGOR|PERAK|PENANG|PULAU PINANG|KUALA LUMPUR|MELAKA|KEDAH|PAHANG|SABAH|SARAWAK|MALAYSIA)[\W]*$")


def find_party(rows, texts, flats):
    pool = []
    for i, (t, f) in enumerate(zip(texts[:9], flats[:9])):
        n = len(re.findall(r"[A-Za-z]", t)) + 2 * len(re.findall(r"[\u4e00-\u9fff]", t))
        firm = re.search(r"SDN|BHD|BERHAD|ENTERPRISE|有限公司", f) or re.search(r"\bS/B\b", t)
        if n < 5 or amounts(t) or (not firm and re.match(r"\W*\d{6}", t)) or sum(ch.isdigit() for ch in t) > n or (not firm and (_NOTCO.search(f) or _ADDR.search(half(t).upper()))):
            continue
        cn = len(re.findall(r"[\u4e00-\u9fff]", t)) >= 3        # 有中文店名就用中文
        pool.append((bool(_CO.search(half(t).upper())) * 2 + cn - i * 0.35, -i, t))
    if not pool:
        return ""
    t = half(max(pool)[2])
    t = re.sub(r"\(?\s*(CO\.?\s*(REG)?\.?\s*(NO)?\.?\s*:?)?\s*\(?\d{5,12}\s*[-–]?\s*[A-Z]?\s*\)?\s*$", "", t, flags=re.I)
    return re.sub(r"\s+", " ", t).strip(" -:.,*(")[:80]


# ---- 收据号码、SST、付款方式、类别 ----
_REF = re.compile(r"(?:RECEIPT|RCPT|INVOICE|INV|BILL|RESIT|DOC(?:UMENT)?|SLIP|CHECK|TRANS(?:ACTION)?|TRX|(?:收据|收據|发票|發票|单据|單據|账单|单|單)\s*(?=号|號|编|編))\s*(?:NUMBER|NUM|NO|ID|号码|號碼|编号|編號|号|號)?\s*[.#:]*\s*[:#]?\s*([A-Z]{0,6}[-/]?\d[A-Z0-9\-/]{1,20})")


def find_ref(texts, today):
    for t in texts:
        u = half(t).upper()
        if re.search(r"(GST|SST|CO\.?|COMPANY|ROC|BRN)\s*\.?\s*(REG|ID|NO)", u) and "INV" not in u and "RECEIPT" not in u:
            continue
        m = _REF.search(u)
        if m and not dates(m[1], today) and not re.fullmatch(r"\d{1,2}", m[1]):
            return m[1].strip("-/")
    return ""


def find_tax(texts, flats, total):
    got = []
    for i, f in enumerate(flats):
        if re.search(r"SST|GST|SERVICETAX|SALESTAX|SVCTAX|服务税|服務稅|销售税|銷售稅|CUKAI", f) and not re.search(r"(GST|SST)(REG|ID|NO)|EXC|SUPPL|INCLUSIVE|INCL?GST|INCL?SST|TOTALSALE|TAXINV|TAXABLE", f):
            v = [x for x in amounts(texts[i]) if x > 0]
            if v and (total is None or min(v) < total * 0.12):
                got.append(min(v))
    return max(set(got), key=got.count) if got else None


def find_pay(flats):
    s = " ".join(flats)
    for word, pat in (("支票", r"CHEQUE|\bCEK\b|支票"), ("电子钱包", r"TOUCHNGO|TNG|DUITNOW|GRABPAY|BOOST|EWALLET|SHOPEEPAY|QRPAY|扫码"),
                      ("银行卡", r"VISA|MASTERCARD|MASTER\b|DEBITCARD|CREDITCARD|KADKREDIT|KADDEBIT|信用卡|刷卡"),
                      ("网上转账", r"ONLINETRANSFER|BANKTRANSFER|INSTANTTRANSFER|IBG|银行转账|轉賬|转账")):
        if re.search(pat, s):
            return word
    return "现金" if any(_PAID.search(f) for f in flats) or any(_CHANGE.search(f) for f in flats) or "现金" in s else ""


# ---- 电子钱包和银行转账的截图 ----
_SEND_OK = re.compile(r"SUCCESS|COMPLETED|BERJAYA|成功|已完成|ACCEPTED|APPROVED")
_SEND_BAD = re.compile(r"UNSUCCESSFUL|NOTSUCCESSFUL|FAILED|REJECTED|DECLINED|PENDING|SCHEDULED|TIDAKBERJAYA|GAGAL|失败|失敗|不成功|处理中|未完成|已取消|CANCELLED")
_WALLET = re.compile(r"TOUCHNGO|TNG|GRABPAY|\bGRAB|BOOST|SHOPEEPAY|SPAY|SETEL|BIGPAY|EWALLET|电子钱包|電子錢包")
_BANK = re.compile(r"DUITNOW|INTERBANK|IBG\b|INSTANTTRANSFER|FUNDTRANSFER|ONLINETRANSFER|OWNACCOUNT|3RDPARTY|THIRDPARTY|MAYBANK|M2U|\bMAE\b|CIMB|OCTO|PUBLICBANK|PBE\b|MYPB|RHB|HONGLEONG|HLB|AMBANK|AMONLINE|\bBSN\b|BANKISLAM|BANKRAKYAT|MUAMALAT|AFFIN|ALLIANCEBANK|ALLIANCEONLINE|\bUOB\b|OCBC|HSBC|STANDARDCHARTERED|GXBANK|AEONBANK|RYTBANK|JOMPAY|转账|轉賬|轉帳|转帐|银行")
_SHOP = re.compile(r"TAXINVOICE|CASHIER|SUBTOTAL|SUB-TOTAL|CHANGE\b|\bQTY\b|CASHBILL|TENDER|GSTREG|SSTREG|ROUNDING|小计|找零")
# 次序很重要：「Recipient's reference」要比「Recipient」先认
_SEND_KEYS = [(k, re.compile(p)) for k, p in (
    ("say", r"(RECIPIENT'?S?|BENEFICIARY'?S?|YOUR|OTHER|PAYMENT) ?REF(ERENCE)?\b(?! ?(ID|NO|NUM))|(OTHER )?PAYMENT (DETAILS?|DESCRIPTION|PURPOSE)|OTHER DETAILS?|REMARKS?\b|NOTES?\b(?! TO)|DESCRIPTION\b|MESSAGE\b|PURPOSE( OF TRANSFER)?\b|RUJUKAN PENERIMA|BUTIRAN( LAIN)?( PEMBAYARAN)?|CATATAN|KETERANGAN|(收款人|付款|转账|轉賬)?(参考|備註|备注|附言|留言|说明|說明|详情|用途)(?!号|编|ID)"),
    ("acc", r"(RECIPIENT'?S?|BENEFICIARY'?S?|FROM|TO|RECEIVER'?S?|SENDER'?S?|MERCHANT|BANK|CREDITING|DEBITING)? ?(ACCOUNT|ACC?T?)\b ?(NO|NUM|TYPE|TO|FROM)?|NO\.? AKAUN|DARI AKAUN|KE AKAUN|(收款|付款|转出|转入)?(户口|戶口|账户|帳戶|账号|帳號|卡号)"),
    ("bank", r"(RECEIVING|BENEFICIARY'?S?|RECIPIENT'?S?|TO|RECEIVER'?S?|SENDER'?S?|ISSUING) ?BANK\b( NAME)?|BANK\b( NAME)? ?(?=:|$)|BANK PENERIMA|(收款|付款)?银行(名称)?(?=\W|$)"),
    ("type", r"(TRANSACTION|TRANSFER|PAYMENT|TXN) ?(TYPE|MODE|METHOD|CATEGORY|CHANNEL|OPTION)|PAY(MENT)? (WITH|USING|FROM|VIA)|TRANSFER VIA|JENIS( TRANSAKSI| PEMINDAHAN)?|KAEDAH|(交易|转账|付款|支付)(类型|方式|类别)"),
    ("fee", r"(SERVICE|TRANSACTION|PROCESSING|TRANSFER) (CHARGE|FEE)S?|FEES?\b|SST\b|CAJ\b|DISCOUNT|CASHBACK|手续费|服务费|优惠|折扣"),
    ("left", r"(AVAILABLE|WALLET|ACCOUNT|EWALLET|REMAINING|CURRENT|NEW)? ?BALANCE|BAKI|(可用|钱包|剩余)?(余额|餘額)"),
    ("ref", r"([A-Z'&]+ ){0,2}(REFERENCE|REF)\b\.? ?(ID|NO|NUMBER|NUM|CODE)?|(TRANSACTION|TRANS|TXN|ORDER|RECEIPT|PAYMENT|BOOKING) ?(ID|NO|NUMBER|CODE)\b|NO\.? ?(RUJUKAN|TRANSAKSI|RESIT)|ID TRANSAKSI|(交易|参考|參考|订单|流水|转账|收据)(编号|編號|号码|单号|单|号|號|ID)"),
    ("amount", r"(TRANSFER|PAYMENT|TOTAL|TRANSACTION|PAID|SENT|RECEIVED|NET) ?AMOUNT|AMOUNT( (PAID|SENT|TRANSFERRED|RECEIVED|PAYABLE))?\b|TOTAL( PAID| PAYMENT)?\b|JUMLAH( BAYARAN)?|AMAUN|(转账|轉賬|付款|支付|交易|收款|实付|总)?(金额|金額|总额|總額)"),
    ("date", r"(TRANSACTION|TRANSFER|PAYMENT|EFFECTIVE|VALUE)? ?DATE( ?[&/]| AND)? ?(TIME)?|TIME\b|TARIKH( ?(&|DAN|/) ?MASA)?|MASA\b|(交易|转账|付款|支付|创建)?(日期|时间|時間)"),
    ("from", r"(RECEIVED|TRANSFER(RED)?|PAYMENT|SENT|MONEY)? ?FROM\b|SENDER('?S)?( NAME)?\b|PAYER('?S)?( NAME)?\b|PAID BY|SENT BY|DARIPADA|DARI\b|(NAMA )?PENGIRIM|(付款|汇款|转账|发送)(人|方)(姓名|名称)?|来自|來自"),
    ("to", r"(TRANSFER(RED)?|PAID|PAYMENT|PAY|SENT|SEND|MONEY SENT|YOU PAID|YOU SENT)? ?TO\b|(RECIPIENT|BENEFICIARY|RECEIVER|MERCHANT|BILLER|PAYEE|SHOP|STORE)('?S)?( NAME)?\b|(NAMA )?PENERIMA|KEPADA|KE\b|PENIAGA|(收款|接收)(人|方|商户|商家)(姓名|名称)?|转账给|轉賬給|转给|付款给|支付给|商户(名称)?|商家(名称)?|对方"),
)]


def church_like(name, mine):
    """这个名字是不是教会自己（银行常常会把名字截短）"""
    k = key_of(name)
    for m in mine:
        m = key_of(m)
        if len(m) >= 4 and len(k) >= 4 and (m in k or k in m or (len(k) >= 8 and m.startswith(k[:10])) or difflib.SequenceMatcher(None, k[:len(m) + 3], m).ratio() > 0.86):
            return True
    return False


def read_send(rows, texts, flats, mine, today):
    """看得出是转账或电子钱包的截图，就把里面的东西找出来；不是就返回 None"""
    all_ = " ".join(flats)
    got, used = {}, set()
    up = [re.sub(r"\s+", " ", half(t).upper().replace("’", "'").replace("‘", "'").replace("`", "'")).strip(" •·*-") for t in texts]

    def key(i):
        for k, p in _SEND_KEYS:
            m = p.match(up[i])
            if m and (m.end() == len(up[i]) or re.search(r"[A-Z0-9]", up[i][m.end() - 1]) is None or not up[i][m.end()].isalnum()):
                return k, m.end()
        return None, 0
    keys = [key(i) for i in range(len(up))]
    for i, (k, n) in enumerate(keys):
        if not k:
            continue
        raw = half(texts[i]).strip(" •·*-")
        v = re.sub(r"^[\s:.\-–|]+", "", raw[len(raw) - len(up[i]) + n:] if len(raw) >= len(up[i]) else up[i][n:]).strip()
        near = i
        if not re.search(r"[0-9A-Za-z\u4e00-\u9fff]", v):
            near = next((j for j in (i + 1,) if j < len(up) and not keys[j][0]), None)     # 写在下一行
            v = half(texts[near]).strip(" :-") if near is not None else ""
        if v:
            got.setdefault(k, []).append((v, i, near))
            used |= {i, near}
    wallet, bank = _WALLET.search(all_), _BANK.search(all_)
    n = len({k for k in got if k in ("to", "from", "ref", "say", "type", "bank", "acc")})
    score = min(4, n) + bool(wallet or bank) + 2 * bool(_SEND_OK.search(all_)) - 2 * len(set(re.findall(_SHOP, all_)))
    if score < 4 or not (wallet or bank or _SEND_OK.search(all_)):
        return None
    # 多少钱：先看写着「Amount」的，再看最大的字
    sign, big = "", []
    for i, r in enumerate(rows):
        if keys[i][0] in ("fee", "left", "ref", "acc", "date", "bank") or re.search(r"BALANCE|余额|BAKI|FEE|LIMIT", up[i]):
            continue
        v = [abs(x) for x in amounts(texts[i])] or whole(texts[i])
        if v and max(v):
            tall = max(b[4] - b[3] for b in r)
            big.append(((keys[i][0] == "amount" or (i and keys[i - 1][0] == "amount")) * 2 + bool(re.search(r"RM|MYR", up[i])) + min(3, tall / max(1, statistics.median(b[4] - b[3] for x in rows for b in x))), -i, max(v)))
            m = re.search(r"([+\-–−])\s*(?:RM|MYR)|(?:RM|MYR)\s*([+\-–−])\s*\d", up[i])
            if m and not sign:
                sign = "+" if "+" in m[0] else "-"
    amount = max(big)[2] if big else None

    def pick(k, bad=r"^\W*$"):
        for v, _, _ in got.get(k, []):
            v = re.sub(r"\s+", " ", v).strip(" :-|>›")
            if not re.search(bad, v):
                return v
        return ""
    noname = r"^[\d\s\-*xX•.]+$|^\W*$|^(SAVINGS?|CURRENT)\b|ACCOUNT|^(MAE|M2U)\b.*\d{4}"
    to, frm = pick("to", noname), pick("from", noname)
    ref = next((m[0] for v, _, _ in got.get("ref", []) for m in [re.search(r"[A-Z0-9][A-Z0-9\-/]{5,}", half(v).upper().replace(" ", ""))] if m and re.search(r"\d", m[0]) and not dates(m[0], today)), "")
    say = pick("say")
    if re.fullmatch(r"(FUND ?TRANSFER|TRANSFER|DUITNOW( TRANSFER| QR)?|PAYMENT|NIL|NA|N/A|-|QR PAYMENT)", say.upper()):
        say = ""
    if church_like(to, mine):
        way, why = "in", "to"
    elif church_like(frm, mine):
        way, why = "out", "from"
    elif sign == "+" or re.search(r"RECEIVEDFROM|MONEYRECEIVED|YOU(HA)?(VE)?RECEIVED|PAYMENTRECEIVED|TRANSFERRECEIVED|FUNDSRECEIVED|CREDITED|DITERIMA|收到|收款成功|已到账|到账", all_):
        way, why = "in", "word"
    else:
        way, why = "out", "word" if (to and (sign == "-" or re.search(r"PAIDTO|TRANSFERTO|MERCHANT|BILLER|PAYMENTTO|SENTTO|付款成功|支付成功|商户", all_))) else ""
    head = " ".join(f for f, (k, _) in zip(flats, keys) if k not in ("bank", "to", "from", "acc"))
    when = [(bool(re.search(r"\d{1,2}[:.]\d{2}", up[i])) + 2 * (keys[i][0] == "date" or (i > 0 and keys[i - 1][0] == "date")), -i, x) for i in range(len(up)) for x in dates(texts[i], today)]
    return {"kind": "send", "way": way, "why": why, "to": to, "from": frm, "say": say, "amount": amount, "ref": ref, "date": max(when)[2].isoformat() if when else "",
            "pay": "电子钱包" if _WALLET.search(head) or (wallet and not bank) else "网上转账", "bad": bool(_SEND_BAD.search(all_)),
            "many": sum(bool(re.search(r"[+\-–−]\s*(RM|MYR)?\s*[\d,]+\.\d{2}", u)) for u in up) >= 3}


def parse(lines, today=None, mine=()):
    """文字行 → 一笔账的草稿。看不清的留空。mine 是教会在银行户口用的名字"""
    today = today or dt.date.today()
    lines = [l for l in lines if l[1] >= 0.5]
    rows = make_rows(lines)
    texts = [" ".join(b[0] for b in r) for r in rows]
    flats = [flat(t) for t in texts]
    s = read_send(rows, texts, flats, mine, today)
    if s:
        return {"date": s["date"], "party": s["from" if s["way"] == "in" else "to"], "amount": s["amount"], "sure": 9, "tax": None, "ref": s["ref"], "pay": s["pay"], "text": "\n".join(texts), "send": s}
    total, sure = find_total(texts)
    found = []
    for i, (t, f) in enumerate(zip(texts, flats)):
        for x in dates(t, today):
            w = bool(re.search(r"DATE|TARIKH|日期|年", f)) + 0.6 * bool(re.search(r"\d{1,2}[:.]\d{2}", t)) + 0.7 * ((today - x).days < 400)
            found.append((w - 2 * bool(re.search(r"EXPIR|DUEDATE|SINCE|VALID|ESTD", f)), -i, x))
    date = max(found)[2] if found else None
    return {"date": date.isoformat() if date else "", "party": find_party(rows, texts, flats), "amount": total, "sure": sure,
            "tax": find_tax(texts, flats, total), "ref": find_ref(texts, today), "pay": find_pay(flats), "text": "\n".join(texts)}


SURE = 2.6      # 数目的把握低过这个分数，就提醒要仔细看


def guess_cat(text):
    t = half(text).upper()
    for cat, pat in GUESS:
        if re.search(pat, t):
            return cat
    return OTHER["out"]


def give_cat(text):
    """会友转账时写的字 → 哪一种奉献"""
    t = half(text).upper()
    for cat, pat in (("什一奉献", r"TITH?E|PERPULUHAN|什一|十一奉献|\b1/?10\b"), ("建堂基金", r"BUILDING|建堂|礼盒|GIFT ?BOX"), ("感恩奉献", r"THANKS|感恩|SYUKUR"), ("MADANI 汽油津贴", r"MADANI"),
                     ("信心奉献", r"FAITH|信心"), ("爱心奉献", r"LOVE|爱心|DONAT|DERMA|捐"), ("活动和手工收入", r"T-?SHIRT|KEY ?CHAIN|CRAFT|手工|SPORT|CAMP|营|TRIP"), ("退回来的钱", r"REFUND|退款|退回|DEPOSIT")):
        if re.search(pat, t):
            return cat
    return "普通奉献（网上）"


def bank_names(book):
    """教会在银行户口和电子钱包用的名字：看得出钱是转进来还是转出去"""
    return [x for x in [*re.split(r"[\n,，;；]+", book.get("bank_name", "ARISE ASSEMBLY")), book.name, CHURCH] if len(key_of(x)) >= 4]


def draft(book, p):
    """读出来的资料 → 一笔等检查的账"""
    r = dict(BLANK, status="review", date=p["date"], party=p["party"], raw=p["party"], amount=p["amount"], tax=p["tax"], ref=p["ref"], pay=p["pay"], box=p.get("box", ""), text=p["text"][:4000])
    warn, s = [], p.get("send")
    if s:                                               # 电子钱包或银行转账
        r.update(type=s["way"], what=s["say"], fund=MAIN)
        r["cat"] = give_cat(s["say"]) if s["way"] == "in" else guess_cat(s["to"] + " " + s["say"])
        if r["cat"] == OTHER["out"]:                    # 看他写的字，例如 sunday lunch
            have = set(book.cats("out"))
            r["cat"] = next((c for v, c, _ in match_cat(chinese(s["say"] or s["to"])) if v >= 2 and c in have and c != MOVE), r["cat"])
        if s["bad"]:
            warn.append("这张图好像写着「没有成功」或「还在处理」。钱真的过了才存。")
        elif s["many"] and not s["ref"]:
            warn.append("这张好像是很多笔的清单。请在手机点进每一笔，一笔截一张图。")
        elif not s["why"]:
            warn.append("看不出是收到的钱，还是付出去的钱。请选上面的「收入」或「支出」。")
    else:
        top = key_of("".join(p["text"].split("\n")[:4]))
        r["cat"] = guess_cat(p["text"])
        r["fund"] = book.get("receipt_book", BOOKS[1])  # 店里的收据，多数是用 Petty Cash 买的；会记住上次选的
        if any(key_of(m) in top for m in bank_names(book)):
            r.update(type="in", cat=OTHER["in"], party="", fund=MAIN)
            warn.append("看起来是教会自己开出的收据，先当作收入。")
    known = book.learn(p["party"])
    if known and known["type"] == r["type"] and not (s and s["way"] == "in"):
        r.update(party=known["party"], cat=known["cat"], fund=known["fund"])
    if r["fund"] not in [b for b, _ in book.books()]:
        r["fund"] = MAIN
    if r["cat"] == MOVE or r["cat"] in USUAL:
        r["fund"] = MAIN
    if not p["text"].strip():
        warn.append("照片里读不到字，请照着照片写。")
    elif p["amount"] is not None and p["sure"] < SURE:
        warn.append("数目不太确定，请仔细看一看照片。")
    if r["cat"] == MOVE:
        warn.append("看起来是存款单。奉献已经写过的话，这一张只是把钱存进银行，不算收入。")
    r["warn"] = "\n".join(warn)
    return r


PDF_MAX = 40


def open_images(path, split=True):
    """打开照片或 PDF，返回照片列表。split=False 时把整份 PDF 接成一张长图。"""
    from PIL import Image
    Image.MAX_IMAGE_PIXELS = 300_000_000                # 新手机的照片可以很大
    if str(path).lower().endswith(".pdf"):
        import pypdfium2
        doc = pypdfium2.PdfDocument(Path(path).read_bytes())
        out = []
        for i in range(min(len(doc), PDF_MAX)):
            page = doc[i]
            out.append(page.render(scale=min(4, 1600 / max(1, page.get_width()))).to_pil().convert("RGB"))
        if split or len(out) == 1:
            return out
        im = Image.new("RGB", (max(p.width for p in out), sum(p.height for p in out)), "white")
        y = 0
        for p in out:
            im.paste(p, (0, y))
            y += p.height
        return [im]
    if str(path).lower().endswith((".heic", ".heif")):
        import pillow_heif
        pillow_heif.register_heif_opener()
    im = Image.open(path)
    if im.format == "JPEG":
        im.draft("RGB", (3000, 3000))                   # 很大的照片先缩小，省时间和记忆体
    im.load()
    return [im]


def small_photo(img, to):
    """照片缩小后存起来"""
    k = min(1, 1500 / img.width if img.height > 2 * img.width else 2200 / max(img.size))
    if k < 1:
        img = img.resize((max(1, round(img.width * k)), max(1, round(img.height * k))))
    img.convert("RGB").save(to, quality=84)


def read_job(job):
    """读一个文件：认字、整理，照片缩小存好。返回 [[资料, 照片], ...]"""
    if "path" not in job:                               # 只是先准备好
        engine()
        return []
    out = []
    for im in open_images(Path(job["path"]), job["split"]):
        lines, up = read_photo(im)
        d = parse(lines, mine=job["mine"])
        to = Path(job["to"]) / f"~{secrets.token_hex(6)}.jpg"
        small_photo(up, to)
        out.append([dict(d, box=spots(lines, up, d["amount"], d["date"])), str(to)])
    return out


def job_why(e):
    """读不到的原因，说成人话"""
    if isinstance(e, ImportError):
        return "DLL" if "DLL" in str(e) or "libGL" in str(e) else f"少了组件：{e.name or e}"
    if type(e).__name__ in ("UnidentifiedImageError", "PdfiumError", "DecompressionBombError"):
        return "这张照片打不开，请存成 JPG 或 PNG 再试。"
    return f"读不到（{type(e).__name__}）。请换一张清楚的照片再试。"


class Worker:
    """重的工作，交给另一个小程序慢慢做：窗口不会卡，电脑也不会慢。
    一阵子没有用就关掉它，把用掉的记忆体还给电脑"""

    def __init__(self, kind):
        self.kind = kind
        self.p: Any = None

    def ask(self, job):
        """送一个工作过去，等它做好。它开不了或坏了，就是 OSError"""
        if self.p is None or self.p.poll() is not None:
            low = {"creationflags": 0x08000000 | 0x00004000} if os.name == "nt" else {}      # 没有黑色窗口、低优先
            self.p = subprocess.Popen([sys.executable, "-X", "utf8", os.path.abspath(__file__), "--work", self.kind], stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, **low)
        try:
            self.p.stdin.write((json.dumps(job, ensure_ascii=False) + "\n").encode("utf-8"))
            self.p.stdin.flush()
            line = self.p.stdout.readline()
        except (OSError, ValueError) as e:
            raise OSError(str(e)) from e
        if not line:
            raise OSError("小程序停了")
        return json.loads(line)

    def close(self):
        p, self.p = self.p, None
        if p is not None:
            if self.kind != "llm":
                p.kill()
            for f in (p.stdin, p.stdout):               # llm 听到没有工作了，会先关掉引擎，再关自己
                try:
                    f.close()
                except OSError:
                    pass


def work(kind):
    """小程序：一行一个工作，做好就回一行。主程序关了，它也跟着关"""
    out = os.fdopen(os.dup(1), "wb")
    os.dup2(2, 1)                                       # 组件自己印出来的字，不要混进来
    if os.name != "nt":
        os.nice(8)
    for line in sys.stdin.buffer:
        job = json.loads(line)
        try:
            ans = {"ok": {"read": read_job, "voice": voice_job, "llm": llm_job}[kind](job)}
        except Exception as e:
            traceback.print_exc()
            ans = {"why": job_why(e)}
        out.write(json.dumps(ans).encode() + b"\n")
        out.flush()
    for p in CHILD:
        p.kill()


# ════════════════════════════════════════════════════════════════
# 五、Excel 报告：照教会原来的格式，字放大，年纪大的人也看得清楚
# ════════════════════════════════════════════════════════════════
PLUM, PLUM2, GOLD2, INK2, SOFT2, RED2 = "#5B3E86", "#EFE9F6", "#FFF3D1", "#231F20", "#5F5A63", "#B3261E"
COLS = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"


def logo_bytes():
    """教会的标志，原来的图，一点都没有改"""
    return base64.b64decode("".join(LOGO.split())) if LOGO else b""


class Paper:
    """写 Excel 的帮手：字体、颜色、标志"""

    def __init__(self, wb, name):
        self.wb, self.name, self.made = wb, name, {}

    def F(self, size=14, **k):
        key = (size, *sorted(k.items()))
        if key not in self.made:
            self.made[key] = self.wb.add_format(dict({"font_name": "Microsoft YaHei", "font_size": size, "valign": "vcenter", "font_color": INK2}, **k))
        return self.made[key]

    def cash(self, size=14, **k):
        """RM 靠左，数目靠右，跟原来的一样；负数是红色"""
        return self.F(size, num_format='_("RM"* #,##0.00_);[Red]_(-"RM"* #,##0.00_);_("RM"* 0.00_)', **k)

    def head(self, ws, text, sub, cols, size=20):
        """最上面：教会标志和标题"""
        img = logo_bytes()
        ws.set_row(0, 104)
        ws.set_row(1, 30)
        if img:                                         # 标志四边有白边，放大一点，看起来才刚好
            ws.insert_image(0, 0, "logo.png", {"image_data": io.BytesIO(img), "x_scale": 0.38, "y_scale": 0.38, "object_position": 2, "description": self.name})
        for r, t, f in ((0, text, self.F(size, bold=True, font_color=PLUM, text_wrap=True, align="right")), (1, sub, self.F(12, font_color=SOFT2, align="right"))):
            if cols > 2:
                ws.merge_range(r, 1, r, cols - 1, t, f)
            else:
                ws.write_string(r, 1, t, f)

    def page(self, ws, tall=0, land=False):
        ws.set_paper(9)
        if land:
            ws.set_landscape()
        ws.set_margins(0.5, 0.5, 0.5, 0.6)
        ws.fit_to_pages(1, tall)
        ws.center_horizontally()
        ws.hide_gridlines(2)
        ws.set_footer("&C&\"Microsoft YaHei\"&11第 &P 页，共 &N 页")


def month_sheet(P, ws, book, S, prev):
    """一个月一页：固定收入、额外收入、固定支出……跟教会原来的 Excel 一样"""
    y, m = int(S["ym"][:4]), int(S["ym"][5:7])
    ws.set_column(0, 0, 38)
    ws.set_column(1, 3, 17)
    high = {}

    def tall(row, h):
        high[row] = h
        ws.set_row(row, h)
    P.head(ws, f"{y}年教会收入和支出 - {m}月份", f"{P.name}   单位：马币（RM）", 4)
    for c, h in enumerate(("项目", "小计", "支出", "收入")):
        ws.write(2, c, h, P.F(14, bold=True, font_color="#FFFFFF", bg_color=PLUM, align="left" if c == 0 else "right"))
    tall(2, 27)
    r, last, cells, cuts = 3, "", {"in": [], "out": []}, []
    for p in S["parts"]:
        if p["head"] != last:
            if r > 3:
                r += 1
                tall(r - 1, 9)
            cuts.append(r)
            for c in range(4):
                ws.write_blank(r, c, None, P.F(15, bg_color=PLUM2))
            ws.write_string(r, 0, p["head"], P.F(15, bold=True, bg_color=PLUM2, font_color=PLUM))
            tall(r, 27)
            r, last = r + 1, p["head"]
        if p["sub"]:
            if r > cuts[-1] + 1:
                cuts.append(r)
            ws.write_string(r, 0, "*" + p["sub"], P.F(14, bold=True))
            tall(r, 24)
            r += 1
        top = r
        col = 3 if p["type"] == "in" else 2
        for label, sen, *_ in p["lines"]:
            ws.write_string(r, 0, label, P.F(14, indent=1, text_wrap=len(label) > 26))
            ws.write_number(r, col, sen / 100, P.cash())
            tall(r, 24 if len(label) <= 26 else 44)
            r += 1
        ws.write_formula(r, 1, f"=SUM({COLS[col]}{top + 1}:{COLS[col]}{r})", P.cash(bold=True), p["sum"] / 100)
        tall(r, 24)
        cells[p["type"]].append((top + 1, r))
        r += 1
    tall(r, 9)
    r += 1
    add = lambda t: "=" + ("+".join(f"SUM({'D' if t == 'in' else 'C'}{a}:{'D' if t == 'in' else 'C'}{b})" for a, b in cells[t]) or "0")
    big = dict(bold=True, top=1, bg_color=GOLD2)

    def line(text, sen=None, formula="", col=3, **k):
        nonlocal r
        for c in range(4):
            ws.write_blank(r, c, None, P.F(15, **k))
        ws.write_string(r, 0, text, P.F(15, **k))
        if formula:
            ws.write_formula(r, col, formula, P.cash(15, **k), sen / 100)
        elif sen is not None:
            ws.write_number(r, col, sen / 100, P.cash(15, **k))
        tall(r, 28)
        r += 1
    line("Total", S["out"], add("out"), 2, **big)
    ws.write_formula(r - 1, 3, add("in"), P.cash(15, **big), S["in"] / 100)
    tot = r
    line("Balance" if S["bal"] >= 0 else "*不敷（用掉的比收到的多）", S["bal"], f"=D{tot}-C{tot}", 3, bold=True)
    line("Last Month Balance（上个月剩下）", S["last"], prev or "", 3, bold=True)
    for label, sen, _ in S["low"]:
        ws.write_string(r, 0, label, P.F(14, indent=1))
        ws.write_number(r, 3 if sen >= 0 else 2, abs(sen) / 100, P.cash())
        tall(r, 24)
        r += 1
    a, b = tot + 1, r
    minus = f"-SUM(C{tot + 3}:C{b})" if any(x[1] < 0 for x in S["low"]) else ""
    line("Grand Total（现在剩下）", S["grand"], f"=SUM(D{a}:D{b}){minus}", 3, **dict(big, bottom=6, font_color=PLUM))
    grand = r
    r += 1
    sign = r
    for who in ("Submitted By (Treasurer)", "Verified By", "Checked By (Auditor)"):
        tall(r, 38)
        ws.write_string(r, 0, who + "：", P.F(13, bottom=1, valign="bottom"))
        ws.write_blank(r, 1, None, P.F(13, bottom=1))
        ws.write_string(r, 2, "Date：", P.F(13, bottom=1, valign="bottom", align="right"))
        ws.write_blank(r, 3, None, P.F(13, bottom=1))
        r += 1
    up = lambda c: 134 + sum(h for i, h in high.items() if i < c)
    whole_, room = up(r), 745                           # 一张 A4 放得下的高度
    if whole_ * 0.79 <= room or not cuts[1:]:
        P.page(ws, 1)
    else:                                               # 太长就印两张，字才不会变小；从一个标题开始换页，两张差不多长
        need, cut = min((max(up(c), whole_ - up(c) + 27), c) for c in cuts[1:])
        P.page(ws, 0)
        ws.set_print_scale(max(55, min(84, int(room / need * 100))))
        ws.set_h_pagebreaks([cut])
    ws.repeat_rows(2)
    ws.print_area(0, 0, sign + 2, 3)
    return grand


def pastor_sheet(P, ws, book, S, recs):
    """一页看懂：字最大，给牧师看"""
    y, m = int(S["ym"][:4]), int(S["ym"][5:7])
    ws.set_column(0, 0, 40)
    ws.set_column(1, 1, 34)
    P.head(ws, f"{y}年{m}月\n教会的钱", P.name, 2, 26)
    r = 2
    for text, sen, k in (("上个月剩下", S["last"], {}), ("这个月收到", S["in"], {}), ("这个月用掉", -S["out"], {}), *((x[0], x[1], {}) for x in S["low"]), ("现在还有", S["grand"], {"bg_color": GOLD2, "bold": True, "bottom": 2, "top": 2})):
        z = 26 if k else 22
        ws.set_row(r, 50 if k else 42)
        ws.write_string(r, 0, text, P.F(z, **k))
        ws.write_number(r, 1, sen / 100, P.F(z, num_format='"RM "#,##0.00;[Red]"- RM "#,##0.00', align="right", **dict({"bold": True}, **k)))
        r += 1
    ws.write_string(r, 0, "这个月用掉的比收到的多。" if S["bal"] < 0 else "这个月收到的够用。", P.F(18, font_color=RED2 if S["bal"] < 0 else PLUM, bold=True))
    if S["bal"]:
        ws.write_number(r, 1, abs(S["bal"]) / 100, P.F(18, num_format=('"多用了 RM "' if S["bal"] < 0 else '"多出 RM "') + "#,##0.00", align="right", bold=True, font_color=RED2 if S["bal"] < 0 else PLUM))
    ws.set_row(r, 36)
    r += 1
    for t, title in (("in", "钱从哪里来"), ("out", "钱用在哪里")):
        rows = {}
        for p in S["parts"]:
            if p["type"] == t:
                if t == "in" and p["head"] == "固定收入":
                    for label, sen, *_ in p["lines"]:
                        rows[label] = rows.get(label, 0) + sen
                else:
                    n = part_name(p["head"], p["sub"])
                    rows[n] = rows.get(n, 0) + p["sum"]
        ws.write_string(r, 0, title, P.F(20, bold=True, font_color="#FFFFFF", bg_color=PLUM))
        ws.write_blank(r, 1, None, P.F(20, bg_color=PLUM))
        ws.set_row(r, 36)
        r += 1
        many = sorted(rows.items(), key=lambda x: -x[1])
        if len(many) > 9:
            many = many[:8] + [("其他", sum(v for _, v in many[8:]))]
        for name, sen in many or [("没有", 0)]:
            ws.set_row(r, 32)
            ws.write_string(r, 0, name, P.F(18, indent=1))
            ws.write_number(r, 1, sen / 100, P.F(18, num_format='#,##0.00', align="right"))
            r += 1
    other = [x for x in book.pockets([q for q in recs if q["date"][:7] <= S["ym"]]) if x[0] != MAIN and (x[4] or x[2])]
    if other:
        ws.write_string(r, 0, "另外还有", P.F(20, bold=True, font_color="#FFFFFF", bg_color=PLUM))
        ws.write_blank(r, 1, None, P.F(20, bg_color=PLUM))
        ws.set_row(r, 36)
        r += 1
        for x in other:
            ws.set_row(r, 32)
            ws.write_string(r, 0, x[0], P.F(18, indent=1))
            ws.write_number(r, 1, x[4] / 100, P.F(18, num_format='#,##0.00;[Red]-#,##0.00', align="right"))
            r += 1
    P.page(ws, 1)
    ws.print_area(0, 0, r - 1, 1)


def year_sheet(P, wb, ws, book, year, sheets, names, recs):
    """全年每个月的收入和支出，跟 2025 年的财务报告一样，旁边有图"""
    ws.set_column(0, 0, 30)
    ws.set_column(1, 3, 21)
    ws.set_column(4, 4, 44)
    P.head(ws, f"{year}教会每个月收入与支出报告", f"{P.name}   单位：马币（RM）", 5)
    for c, h in enumerate(("月份", "收入", "支出", "Balance", "备注")):
        ws.write(2, c, h, P.F(14, bold=True, font_color="#FFFFFF", bg_color=PLUM, align="right" if 0 < c < 4 else "left", indent=int(c == 4)))
    ws.set_row(2, 27)
    r, notes = 3, book.get("month_notes", {})
    for S in sheets:
        q = "'" + names[S["ym"]][0] + "'"
        tot = names[S["ym"]][1]
        ws.write_string(r, 0, f"{int(S['ym'][5:])}月", P.F(14))
        ws.write_formula(r, 1, f"={q}!D{tot}", P.cash(), S["in"] / 100)
        ws.write_formula(r, 2, f"={q}!C{tot}", P.cash(), S["out"] / 100)
        ws.write_formula(r, 3, f"=B{r + 1}-C{r + 1}", P.cash(bold=True), S["bal"] / 100)
        ws.write_string(r, 4, notes.get(S["ym"], ""), P.F(13, text_wrap=True, indent=1))
        ws.set_row(r, 26)
        r += 1
    end = r
    low = {}
    for S in sheets:
        for label, sen, _ in S["low"]:
            low[label] = low.get(label, 0) + sen
    for label, sen in low.items():
        ws.write_string(r, 0, label, P.F(14))
        ws.write_number(r, 1 if sen >= 0 else 2, abs(sen) / 100, P.cash())
        ws.set_row(r, 26)
        r += 1
    first = sheets[0]["last"]
    ws.write_string(r, 0, "去年剩下" if sheets[0]["ym"][5:] == "01" else "之前剩下", P.F(14, bold=True, font_color=RED2))
    ws.write_number(r, 1, first / 100, P.cash(bold=True, font_color=RED2))
    ws.set_row(r, 26)
    r += 1
    a = first + sum(S["in"] for S in sheets) + sum(v for v in low.values() if v > 0)
    b = sum(S["out"] for S in sheets) - sum(v for v in low.values() if v < 0)
    k = dict(bold=True, top=1, bottom=6, bg_color=GOLD2)
    for c in range(5):
        ws.write_blank(r, c, None, P.F(15, **k))
    ws.write_string(r, 0, "Total", P.F(15, **k))
    ws.write_formula(r, 1, f"=SUM(B4:B{r})", P.cash(15, **k), a / 100)
    ws.write_formula(r, 2, f"=SUM(C4:C{r})", P.cash(15, **k), b / 100)
    ws.write_formula(r, 3, f"=B{r + 1}-C{r + 1}", P.cash(15, **k), (a - b) / 100)
    ws.set_row(r, 30)
    r += 2
    ws.write_string(r, 0, "手上资金", P.F(14, bold=True, font_color=PLUM))
    ws.set_row(r, 26)
    r += 1
    upto = [x for x in recs if x["date"][:7] <= sheets[-1]["ym"]]
    for x in book.pockets(upto):
        if x[0] != MAIN and (x[4] or x[2]):
            ws.write_string(r, 0, f"{x[0]} 剩下", P.F(14, indent=1))
            ws.write_number(r, 1, x[4] / 100, P.cash())
            ws.set_row(r, 26)
            r += 1
    ch = wb.add_chart({"type": "column"})
    f = {"name": "Microsoft YaHei", "size": 13, "color": INK2}
    n = ws.get_name()
    for c, h in ((1, IN_HUE), (2, OUT_HUE)):
        ch.add_series({"name": [n, 2, c], "categories": [n, 3, 0, end - 1, 0], "values": [n, 3, c, end - 1, c], "fill": {"color": h}, "border": {"none": True}, "gap": 60, "overlap": -6})
    ch.set_title({"name": f"{year} 年收入和支出", "name_font": dict(f, size=18, bold=True, color=PLUM), "overlay": False})
    ch.set_legend({"position": "bottom", "font": dict(f, size=14)})
    ch.set_x_axis({"num_font": f, "major_tick_mark": "none", "line": {"color": "#C2C2C2"}})
    ch.set_y_axis({"num_font": f, "num_format": "#,##0", "line": {"none": True}, "major_gridlines": {"visible": True, "line": {"color": "#E3E0E7", "width": 0.75}}})
    ch.set_chartarea({"border": {"none": True}})
    ch.set_size({"width": 1060, "height": 470})
    ws.insert_chart(r + 1, 0, ch, {"object_position": 2})
    P.page(ws, 1)


def share_sheet(P, wb, ws, book, year, last, recs):
    """钱从哪里来、用在哪里，占多少巴仙，旁边有圆饼图"""
    ws.set_column(0, 0, 60)
    ws.set_column(1, 2, 22)
    ws.set_column(3, 3, 13)
    P.head(ws, f"{year}教会收入与财务分配", f"{P.name}   1月至{last}月，单位：马币（RM）", 4)
    for c, h in enumerate(("项目", "收入", "支出", "百分比")):
        ws.write(2, c, h, P.F(14, bold=True, font_color="#FFFFFF", bg_color=PLUM, align="right" if c else "left"))
    ws.set_row(2, 27)
    X = book.share(f"{year}-01-01", f"{year}-{last:02d}-99", recs)
    r, at, end = 3, {}, {}
    n_in, n_out = (sum(1 for v in X[t].values() if v[0]) for t in ("in", "out"))
    first_out = 3 + n_in * 2 + 1
    tot = first_out + n_out * 2
    for t in ("in", "out"):
        c = 1 if t == "in" else 2
        whole_ = sum(v[0] for v in X[t].values())
        for k, (sen, by) in X[t].items():
            if not sen:
                continue
            at[k] = r
            ws.write_string(r, 0, k, P.F(16, bold=True))
            ws.write_number(r, c, sen / 100, P.cash(15, bold=True))
            ws.write_formula(r, 3, f"=IF({COLS[c]}{tot + 1}=0,0,{COLS[c]}{r + 1}/{COLS[c]}{tot + 1})", P.F(15, num_format="0%", font_color=RED2, bold=True), sen / whole_ if whole_ else 0)
            ws.set_row(r, 28)
            top = sorted(by.items(), key=lambda x: -x[1])
            ws.write_string(r + 1, 0, "，".join(x[0][1:] if x[0].startswith("给") else x[0] for x in top[:7]) + ("……" if len(top) > 7 else ""), P.F(12, font_color=SOFT2, text_wrap=True, valign="top", indent=1))
            ws.set_row(r + 1, 36 if len(top) > 4 else 21)
            r += 2
        if t == "in":
            ws.set_row(r, 9)
            r += 1
        end[t] = whole_
    k = dict(bold=True, top=1, bg_color=GOLD2)
    for c in range(4):
        ws.write_blank(r, c, None, P.F(15, **k))
    ws.write_string(r, 0, "Total", P.F(15, **k))
    ws.write_formula(r, 1, f"=SUM(B4:B{r})", P.cash(15, **k), end["in"] / 100)
    ws.write_formula(r, 2, f"=SUM(C4:C{r})", P.cash(15, **k), end["out"] / 100)
    ws.set_row(r, 30)
    r += 1
    d = end["in"] - end["out"]
    ws.write_string(r, 0, "*不敷" if d < 0 else "剩下", P.F(16, bold=True, font_color=RED2 if d < 0 else PLUM))
    ws.write_formula(r, 1, f"=B{r}-C{r}", P.cash(15, bold=True), d / 100)
    ws.set_row(r, 30)
    r += 1
    ws.write_string(r, 0, "教会和牧师的 Petty Cash 是看里面买了什么来算；预支和还款没有算在里面。", P.F(11, font_color=SOFT2, text_wrap=True))
    ws.set_row(r, 22)
    outs = [k for k in X["out"] if k in at]
    if outs:
        ch = wb.add_chart({"type": "pie"})
        n = ws.get_name()
        ch.add_series({"categories": "=(" + ",".join(f"'{n}'!$A${at[k] + 1}" for k in outs) + ")", "values": "=(" + ",".join(f"'{n}'!$C${at[k] + 1}" for k in outs) + ")",
                       "categories_data": outs, "values_data": [X["out"][k][0] / 100 for k in outs],
                       "points": [{"fill": {"color": HUES[i]}, "border": {"color": "#FFFFFF", "width": 2}} for i in range(len(outs))],
                       "data_labels": {"category": True, "percentage": True, "separator": "\n", "position": "outside_end", "leader_lines": True, "font": {"name": "Microsoft YaHei", "size": 14, "bold": True, "color": INK2}}})
        ch.set_title({"name": f"{year} 年支出分配", "name_font": {"name": "Microsoft YaHei", "size": 18, "bold": True, "color": PLUM}, "overlay": False})
        ch.set_legend({"none": True})
        ch.set_chartarea({"border": {"none": True}})
        ch.set_size({"width": 860, "height": 470})
        ws.insert_chart(r + 2, 0, ch, {"object_position": 2})
    P.page(ws, 1)


def petty_sheet(P, ws, book, name, year, recs, upto):
    """一本 Petty Cash 的全年记录：日期、项目、收入、支出、Balance"""
    left, rows = book.ledger(name, f"{year}-01-01", upto, recs)
    for c, w in enumerate((17, 58, 19, 19, 20)):
        ws.set_column(c, c, w)
    P.head(ws, f"{year}年{name}", f"{P.name}   单位：马币（RM）", 5)
    for c, h in enumerate(("日期", "项目", "收入", "支出", "Balance")):
        ws.write(2, c, h, P.F(14, bold=True, font_color="#FFFFFF", bg_color=PLUM, align="right" if c > 1 else "left"))
    ws.set_row(2, 27)
    r = 3
    ws.write_string(r, 0, f"01/01/{year}", P.F(13))
    ws.write_string(r, 1, f"{year - 1}年剩下的", P.F(13, bold=True))
    ws.write_number(r, 4, left / 100, P.cash(13, bold=True))
    ws.set_row(r, 24)
    for x in rows:
        r += 1
        rec, label, i, o, bal = x
        ws.write_string(r, 0, show_day(rec), P.F(13))
        ws.write_string(r, 1, label, P.F(13, text_wrap=len(label) > 34))
        for c, v in ((2, i), (3, o)):
            if v is not None:
                ws.write_number(r, c, v / 100, P.cash(13))
        ws.write_formula(r, 4, f"=E{r}+C{r + 1}-D{r + 1}", P.cash(13), bal / 100)
        ws.set_row(r, 24 if len(label) <= 34 else 42)
    r += 1
    k = dict(bold=True, top=1, bottom=6, bg_color=GOLD2)
    ws.write_blank(r, 0, None, P.F(14, **k))
    ws.write_string(r, 1, "TOTAL", P.F(14, **k))
    ws.write_formula(r, 2, f"=SUM(C4:C{r})", P.cash(14, **k), sum(x[2] or 0 for x in rows) / 100)
    ws.write_formula(r, 3, f"=SUM(D4:D{r})", P.cash(14, **k), sum(x[3] or 0 for x in rows) / 100)
    ws.write_formula(r, 4, f"=E{r}", P.cash(14, **k), (rows[-1][4] if rows else left) / 100)
    ws.set_row(r, 28)
    P.page(ws, 0)
    ws.repeat_rows(2)
    ws.freeze_panes(3, 0)


def list_sheet(P, ws, book, recs):
    """全部的账，一笔一行，可以筛选"""
    cols = [("日期", 15), ("哪一本账", 22), ("大标题", 14), ("做什么用的", 24), ("写清楚", 44), ("名字", 26), ("收入", 17), ("支出", 17), ("怎样付钱", 13), ("号码", 20), ("照片", 14), ("备注", 34)]
    for c, (h, w) in enumerate(cols):
        ws.set_column(c, c, w)
        ws.write(0, c, h, P.F(12, bold=True, font_color="#FFFFFF", bg_color=PLUM, align="right" if c in (6, 7) else "left"))
    ws.set_row(0, 26)
    for i, r in enumerate(recs, 1):
        t, head, sub, *_ = book.info(r["cat"], r["type"])
        if r["src"] == "month":
            ws.write_string(i, 0, show_day(r), P.F(12))
        else:
            ws.write_datetime(i, 0, dt.datetime.strptime(r["date"], "%Y-%m-%d"), P.F(12, num_format="dd/mm/yyyy", align="left"))
        for c, v in ((1, r["fund"] or MAIN), (2, "" if r["cat"] == MOVE else head), (3, r["cat"]), (4, r["what"]), (5, r["party"]), (8, r["pay"]), (9, r["ref"]), (10, r["photo"]), (11, r["note"])):
            ws.write_string(i, c, v or "", P.F(12))
        ws.write_number(i, 6 if r["type"] == "in" else 7, r["amount"] / 100, P.F(12, num_format="#,##0.00;[Red]-#,##0.00"))
        ws.set_row(i, 21)
    ws.freeze_panes(1, 0)
    ws.autofilter(0, 0, max(1, len(recs)), len(cols) - 1)
    P.page(ws, 0, True)
    ws.repeat_rows(0)


def make_excel(book, ym, path):
    """一年一本：给牧师看、每个月一页、全年、分配、每本 Petty Cash、图表、全部明细"""
    import xlsxwriter
    year, recs = int(ym[:4]), book.all()
    wb = xlsxwriter.Workbook(str(path), {"default_format_properties": {"font_name": "Microsoft YaHei", "font_size": 12}, "default_row_height": 24, "default_column_width": 72, "strings_to_formulas": False, "strings_to_urls": False})
    wb.set_calc_mode("auto")
    P = Paper(wb, book.name)
    have = sorted({r["date"][:7] for r in recs if r["date"][:4] == ym[:4] and r["date"][:7] < ym} | {ym})
    have = [f"{year}-{m:02d}" for m in range(int(have[0][5:]), int(ym[5:]) + 1)]
    sheets = [book.sheet(m, recs) for m in have]
    plans = chart_plans(book, ym)[0]
    names, prev = {}, ""
    first = wb.add_worksheet("给牧师看")
    pastor_sheet(P, first, book, sheets[-1], recs)
    if plans:
        show = wb.add_worksheet("图表")
    pages = [(S, wb.add_worksheet(f"{int(S['ym'][5:])}月份")) for S in sheets]
    for S, ws in pages:
        grand = month_sheet(P, ws, book, S, prev)
        n = ws.get_name()
        tot = grand - 3 - len(S["low"])                 # Total 在 Grand Total 上面第几行
        names[S["ym"]] = (n, tot)
        prev = f"='{n}'!D{grand}"
    Y = wb.add_worksheet("全年收支")
    year_sheet(P, wb, Y, book, year, sheets, names, recs)
    share_sheet(P, wb, wb.add_worksheet("钱用在哪里"), book, year, int(ym[5:]), recs)
    for name, _ in book.books():
        if name != MAIN:
            left, rows = book.ledger(name, f"{year}-01-01", ym_move(ym, 1), recs)
            if rows or left:
                petty_sheet(P, wb.add_worksheet(re.sub(r"[\[\]:*?/\\]", " ", name)[:31]), book, name, year, recs, ym_move(ym, 1))
    list_sheet(P, wb.add_worksheet("全部明细"), book, [r for r in recs if r["date"][:4] == ym[:4] and r["date"][:7] <= ym])
    if plans:
        excel_charts(wb, show, wb.add_worksheet("图表资料"), plans, book.name, ym, P)
    pages[-1][1].activate()
    first.set_first_sheet()
    wb.set_properties({"title": f"{year}年教会账目 {ym}", "author": book.name})
    wb.close()


def export(book, ym):
    """存进「Excel报表」。如果同名文件正在 Excel 里打开，就另存一份。"""
    for i in range(1, 50):
        p = book.folder / REPORTS / f"{ym[:4]}年教会账目 {int(ym[5:])}月{'' if i == 1 else '_' + str(i)}.xlsx"
        try:
            if p.exists():
                with open(p, "r+b"):
                    pass
            make_excel(book, ym, p)
            return p
        except OSError:
            continue
        except Exception as e:
            if type(e).__name__ != "FileCreateError":
                raise
    raise OSError("Excel 文件存不进去。")


# ════════════════════════════════════════════════════════════════
# 五之三、付款单（Payment Voucher）：照教会原来的 Word 格式，已经填好，打开就可以打印
# ════════════════════════════════════════════════════════════════
def make_voucher(recs, path, church="ARISE ASSEMBLY"):
    """一张付款单写一个收款人；一页纸放两张。Word 文件其实是一包 XML，自己写就不用再装别的东西"""
    esc = lambda t: str(t).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    W = 10000                                           # 整个表格的宽度（1/20 点）

    def run(t, size=24, bold=False, color=""):
        look = '<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="Microsoft YaHei"/>' + "<w:b/>" * bold + ('<w:color w:val="%s"/>' % color if color else "") + '<w:sz w:val="%d"/>' % size
        return f'<w:r><w:rPr>{look}</w:rPr><w:t xml:space="preserve">{esc(t)}</w:t></w:r>'

    def para(runs, align="left", after=60, tabs="", keep=True, before=0):
        head = "<w:keepNext/>" * keep + (f"<w:tabs>{tabs}</w:tabs>" if tabs else "")
        return f'<w:p><w:pPr>{head}<w:spacing w:before="{before}" w:after="{after}"/><w:jc w:val="{align}"/></w:pPr>{runs}</w:p>'

    def cell(w, runs, align="left", span=1):
        wide = '<w:gridSpan w:val="%d"/>' % span if span > 1 else ""
        return f'<w:tc><w:tcPr><w:tcW w:w="{w}" w:type="dxa"/>{wide}<w:vAlign w:val="center"/></w:tcPr>{para(runs, align, 0)}</w:tc>'

    def row(cells, tall=400):
        return f'<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="{tall}" w:hRule="atLeast"/></w:trPr>{cells}</w:tr>'
    tab = lambda at, kind="left": f'<w:tab w:val="{kind}" w:pos="{at}"/>'
    go = '<w:r><w:tab/></w:r>'
    logo, body = logo_bytes(), []
    pic = lambda k: (f'<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="1181100" cy="1107000"/><wp:docPr id="{k}" name="logo{k}"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
                     f'<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="{k}" name="logo.png"/><pic:cNvPicPr/></pic:nvPicPr>'
                     f'<pic:blipFill><a:blip r:embed="rId9"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1181100" cy="1107000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>') if logo else ""
    none = "".join(f'<w:{s} w:val="nil"/>' for s in ("top", "left", "bottom", "right", "insideH", "insideV"))
    line = "".join(f'<w:{s} w:val="single" w:sz="6" w:space="0" w:color="231F20"/>' for s in ("top", "left", "bottom", "right", "insideH", "insideV"))
    for i, r in enumerate(recs, 1):
        sen, cash = r["amount"], r["pay"] in ("", "现金")
        what = r["what"] or r["cat"]
        body.append(f'<w:tbl><w:tblPr><w:tblW w:w="{W}" w:type="dxa"/><w:tblBorders>{none}</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="2200"/><w:gridCol w:w="7800"/></w:tblGrid>'
                    + row(cell(2200, pic(i)) + f'<w:tc><w:tcPr><w:tcW w:w="7800" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>{para(run(church, 40, True), "center", 40)}{para(run("PAYMENT VOUCHER 付款单", 30, True, "5B3E86"), "center", 0)}</w:tc>') + "</w:tbl>")
        body.append(para(run("Pay To 付给：", 26, True) + run(r["party"] or "______________________", 28) + go + run("日期 Date：", 26, True) + run(show_date(r["date"]), 28), tabs=tab(6400), after=80, before=40))
        lines = [(what, sen)] + ([(f"单号：{r['ref']}", None)] if r["ref"] else [])
        lines += [("", None)] * (5 - len(lines))
        t = row(cell(7000, run("摘要 Description", 24, True), "center", 2) + cell(3000, run("数额 Amount", 24, True), "center"))
        for a, v in lines:
            t += row(cell(7000, run(a, 26), "left", 2) + cell(3000, run(f"RM {rm(v)}" if v is not None else "", 26), "right"))
        t += row(cell(3500, run("账户 A/C" if cash else "√ 账户 A/C", 24, not cash)) + cell(3500, run("√ 现金 Cash" if cash else "现金 Cash", 24, cash)) + cell(3000, run(f"RM {rm(sen)}", 28, True), "right"))
        t += row(cell(W, run("共银 The Sum Of RM：", 22, True) + run(cn_amount(sen) + "   " + en_amount(sen), 22), "left", 3), 520)
        body.append(f'<w:tbl><w:tblPr><w:tblW w:w="{W}" w:type="dxa"/><w:tblBorders>{line}</w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="120" w:type="dxa"/><w:right w:w="120" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="3500"/><w:gridCol w:w="3500"/><w:gridCol w:w="3000"/></w:tblGrid>{t}</w:tbl>')
        body.append(para(run("经手批准人 Payment Approved By：", 22) + go + run("收银人 Received By：", 22), tabs=tab(5600), after=420, before=140))
        end = i % 2 == 0 and i < len(recs)
        body.append(para(run("______________________________", 22) + go + run("______________________________", 22) + ('<w:r><w:br w:type="page"/></w:r>' if end else ""), tabs=tab(5600), after=0 if end else 320, keep=False))
    ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"'
    doc = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {ns}><w:body>{"".join(body)}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="567" w:right="950" w:bottom="454" w:left="950" w:header="300" w:footer="300" w:gutter="0"/></w:sectPr></w:body></w:document>'
    types = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'
    rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    rels = lambda x: f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{x}</Relationships>'
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", types)
        z.writestr("_rels/.rels", rels(f'<Relationship Id="rId1" Type="{rel}/officeDocument" Target="word/document.xml"/>'))
        z.writestr("word/document.xml", doc)
        z.writestr("word/_rels/document.xml.rels", rels(f'<Relationship Id="rId9" Type="{rel}/image" Target="media/logo.png"/>' if logo else ""))
        if logo:
            z.writestr("word/media/logo.png", logo)


def voucher(book, recs):
    """做好付款单，存进「付款单」资料夹"""
    to = book.folder / VOUCHERS
    to.mkdir(parents=True, exist_ok=True)
    r = recs[0]
    who = re.sub(r"[^\w\u4e00-\u9fff -]", "", r["party"] or r["what"] or r["cat"]).strip()[:20]
    for i in range(1, 100):
        p = to / f"{r['date']} {who or '付款单'}{'' if i == 1 else '_' + str(i)}.docx"
        try:
            if p.exists():
                with open(p, "r+b"):
                    pass
            make_voucher(recs, p, (book.get("bank_name", "") or "ARISE ASSEMBLY").split("\n")[0].upper())
            return p
        except OSError:
            continue
    raise OSError("付款单存不进去。")


# ════════════════════════════════════════════════════════════════
# 五之二、图表：看什么、看哪段时间、用什么图，都由她选
# ════════════════════════════════════════════════════════════════
# 颜色从教会的标志来：紫色是收入，金色是支出。次序是固定的，色弱的人也分得出
HUES = ["#6F4FA8", "#F2A600", "#0E9C8A", "#EC4647", "#3B8DE0", "#7C8B00", "#E873A6", "#9A5B1E"]
IN_HUE, OUT_HUE, LOSS_HUE, REST_HUE = HUES[0], HUES[1], "#D93A3A", "#A9A4AF"
WHAT = {"sum": "收入和支出的总数", "net": "收入减支出，剩多少", "bal": "教会账还有多少钱", "out": "钱用在哪里", "in": "钱从哪里来", "offer": "各种奉献", "fund": "每一本账还有多少钱", "pick": "自己选"}
WHEN = {"last12": "最近十二个月", "year": "今年每个月", "weeks": "这个月每个星期", "month": "这个月", "total": "今年加起来"}
LOOK = {"col": "直条图", "bar": "横条图", "line": "线图", "pie": "圆饼图"}
ALONG = ("last12", "year", "weeks")                     # 看变化的；其余两个是看加起来的
CAN = {"net": ALONG, "bal": ALONG, "fund": ("month", "last12", "year")}
ITEMS = {"in": "收入", "out": "支出", "net": "收入减支出", "bal": "教会账还有多少钱"}
MOST = {"along": 8, "bar": 12, "col": 12, "pie": 6}     # 太多就看不清楚，小的合成「其余」
CHART_SET = [                                           # 给她看图片来选的
    ({"what": "sum", "when": "last12", "look": "col"}, "每个月的收入和支出", "看哪一个月收得多、用得多"),
    ({"what": "out", "when": "month", "look": "bar"}, "这个月钱用在哪里", "从最多排到最少"),
    ({"what": "offer", "when": "last12", "look": "col"}, "每个月的奉献", "什一、普通、感恩奉献"),
    ({"what": "bal", "when": "last12", "look": "line"}, "教会账还有多少钱", "每个月底还剩多少"),
    ({"what": "net", "when": "last12", "look": "col"}, "每个月剩多少", "收入减支出，不够的月份是红色"),
    ({"what": "out", "when": "total", "look": "pie"}, "今年钱用在哪里", "每一样占全部的几成"),
    ({"what": "in", "when": "total", "look": "pie"}, "今年钱从哪里来", "每一样占全部的几成"),
    ({"what": "fund", "when": "month", "look": "bar"}, "每一本账还有多少钱", "教会账、Petty Cash、定期存款"),
]
PARTS = {"员工": "员工薪资", "教会": "教会租金水电", "房屋": "牧师楼", "交通": "牧师车"}


def part_name(head, sub):
    """报告的大标题，换成一看就懂的说法"""
    return PARTS.get(sub, head)


def item_name(key):
    k, _, n = key.partition(":")
    return ITEMS[k] if not n else n + "还有多少" if k == "fund" else {"in": "其余收入", "out": "其余支出"}[n] if k == "rest" else n


def one_kind(keys):
    """全部是收入，或全部是支出，加起来才有意义"""
    kinds = {{"grp": "out"}.get(k.split(":")[0], k.split(":")[0]) if not k.startswith("rest:") else k[5:] for k in keys if ":" in k} | {"?" for k in keys if ":" not in k}
    return len(keys) > 1 and kinds in ({"in"}, {"out"}, {"fund"})


def chart_looks(c):
    """这个内容可以用哪几种图"""
    if c["when"] in ALONG:
        return ["col", "line"]
    return ["bar", "col"] + (["pie"] if c["what"] in ("in", "out", "offer") or (c["what"] == "pick" and one_kind(c["items"])) else [])


def chart_list(book):
    """她选好的图。从来没有选过，就先放两个给她看"""
    cs = book.get("charts")
    return [chart_fix(c) for c in cs] if cs is not None else [chart_fix(CHART_SET[i][0]) for i in (0, 1)]


def chart_fix(c):
    """不合适的搭配，自动换成合适的"""
    c = dict({"what": "sum", "items": [], "when": "last12", "look": "col", "name": "", "fine": False}, **c)
    c["what"] = c["what"] if c["what"] in WHAT else "sum"
    can = CAN.get(c["what"], tuple(WHEN))
    c["when"] = c["when"] if c["when"] in can else can[0]
    can = chart_looks(c)
    c["look"] = c["look"] if c["look"] in can else can[0]
    return c


def chart_name(c):
    """没有自己写标题，就照内容起一个"""
    over = {"weeks": "每个星期", "month": "", "total": ""}.get(c["when"], "每个月")
    if c["what"] == "pick":
        names = [item_name(k) for k in c["items"]]
        text = "、".join(names[:3]) + (f"等 {len(names)} 样" if len(names) > 3 else "") or "自己选的"
        return f"{over}的{text}" if over else text
    if not over:
        return {"sum": "收入和支出", "out": "钱用在哪里", "in": "钱从哪里来", "offer": "各种奉献", "fund": "每一本账还有多少钱"}[c["what"]]
    return over + {"sum": "的收入和支出", "net": "剩多少（收入减支出）", "bal": "底，教会账还有多少钱", "out": "的钱用在哪里", "in": "的钱从哪里来", "offer": "的奉献", "fund": "底，每一本账还有多少钱"}[c["what"]]


class Tally:
    """先把账目列好，图表要的数目很快就加得出来。收入和支出的总数跟「每月报告」一样；分开看的时候，Petty Cash 看里面买了什么"""

    def __init__(self, book):
        recs, self.open = book.all(), dict(book.books())
        far = lambda r: r["src"] == "month"             # 旧账只知道月份的，看「每个星期」时不算
        self.main = [(r["date"], r["type"], r["amount"], book.info(r["cat"], r["type"])[1] == LOW or r["place"] == "low", far(r)) for r in recs if (r["fund"] or MAIN) == MAIN and r["cat"] != MOVE]
        self.rows = [(r["date"], r["type"], r["cat"], part_name(*book.info(r["cat"], r["type"])[1:3]), r["amount"], far(r), r["type"] == "out" and (r["fund"] or MAIN) != MAIN) for r in book.real(recs)]
        self.flow = [(r["date"], b, r["amount"] if t == "in" else -r["amount"]) for r in recs for b, t in book.flow(r)]
        self.begin = min((r[0][:7] for r in self.main), default="")
        self.parts = list(dict.fromkeys(part_name(h, s) for t, h, s, _ in book.layout() if t == "out" and h != LOW))
        self.hue = {}                                   # 同一份报告里，同一样东西用同一个颜色

    def get(self, key, a, b):
        """一个项目从 a 那天到 b 前一天的数目；「还有多少钱」是到 b 前一天为止"""
        k, _, n = key.partition(":")
        if k == "fund":
            return self.open.get(n, 0) + sum(v for d, f, v in self.flow if f == n and d < b)
        if k == "bal":
            return self.open.get(MAIN, 0) + sum(v if t == "in" else -v for d, t, v, low, far in self.main if d < b)
        week = b[8:] != "01" or a[8:] != "01"
        if not n:
            return sum((v if t == "in" else -v) if k == "net" else v for d, t, v, low, far in self.main if a <= d < b and not low and k in ("net", t) and not (week and far))
        return sum(v for d, t, c, g, v, far, pet in self.rows if a <= d < b and (g == n and t == "out" if k == "grp" else c == n and t == k) and not (week and far))


def chart_spans(T, when, ym):
    """把时间分成几段：[(图上的字, 第一天, 最后一天的隔天), ...]"""
    y, end = int(ym[:4]), ym_move(ym, 1) + "-01"
    if when in ("month", "total"):
        return [("", f"{ym}-01" if when == "month" else f"{y}-01-01", end)]
    out = []
    if when == "weeks":                                 # 星期日是一个星期的第一天
        a, stop = dt.date.fromisoformat(ym + "-01"), dt.date.fromisoformat(end)
        while a < stop:
            b = min(stop, a + dt.timedelta(days=(6 - a.weekday()) % 7 or 7))
            last = (b - dt.timedelta(days=1)).day
            out.append((f"{a.day}–{last}日" if last > a.day else f"{last}日", a.isoformat(), b.isoformat()))
            a = b
        return out
    a = f"{y}-01" if when == "year" else ym_move(ym, -11)
    a = min(ym, max(a, T.begin or ym))                  # 还没开始记账的月份不用画
    two = a[:4] != ym[:4]
    while a <= ym:
        out.append((f"{int(a[5:7])}月" + (f"\n{a[:4]}年" if two and (not out or a[5:7] == "01") else ""), a + "-01", ym_move(a, 1) + "-01"))
        a = ym_move(a, 1)
    return out


def chart_keys(book, c, T, a, b):
    """要画哪些项目"""
    w, along = c["what"], c["when"] in ALONG
    most = MOST["along" if along else c["look"]]
    if w == "sum":
        return ["in", "out"]
    if w in ("net", "bal"):
        return [w]
    if w == "fund":
        return ["fund:" + f for f, _ in book.books() if T.get("fund:" + f, a, b)][:most]
    if w == "pick":
        return c["items"][:8 if along else 16]
    if w == "offer":
        used = {r[2] for r in T.rows if r[1] == "in"}
        return ["in:" + x for x in OFFERINGS if x in used]
    if w == "out" and not c["fine"]:
        keys = [f"grp:{x}" for x in T.parts if T.get(f"grp:{x}", a, b)]
    else:
        cats = [x for x in book.cats(w) if x != MOVE]
        cats += sorted({r[2] for r in T.rows if r[1] == w} - set(cats))
        keys = [f"{w}:{x}" for x in cats if T.get(f"{w}:{x}", a, b)]
    size = {k: T.get(k, a, b) for k in keys}
    if len(keys) > most:
        most -= 1
    big = sorted(keys, key=lambda k: -size[k])[:most]
    if c["look"] == "pie" and not along:                # 圆饼图里太小的几块合起来，字才不会叠在一起
        big = [k for k in big if size[k] * 25 >= sum(size.values())]
    if len(keys) - len(big) > 1:
        keys = [k for k in keys if k in big] + ["rest:" + w]
    return keys


def chart_hues(keys, T):
    """每个项目的颜色"""
    if len(keys) == 1:                                  # 只有一样：支出用金色，其他用紫色
        return {keys[0]: OUT_HUE if keys[0].split(":")[0] in ("out", "grp") else IN_HUE}
    out = {k: h for k, h in (("in", IN_HUE), ("out", OUT_HUE)) if k in keys}
    out.update({k: REST_HUE for k in keys if k.startswith("rest:")})
    for k in keys:                                      # 前面的图表用过的颜色，继续用
        if k not in out and T.hue.get(k) not in [None, *out.values()]:
            out[k] = T.hue[k]
    for k in keys:
        if k not in out:
            out[k] = next((h for h in HUES if h not in out.values()), REST_HUE)
            if out[k] != REST_HUE:
                T.hue.setdefault(k, out[k])
    return out


def chart_plan(book, c, ym, T=None):
    """一个图表的设定 → 可以画的内容。每个数目都带着（项目, 第一天, 隔天），写 Excel 公式时要用。"""
    T, c = T or Tally(book), chart_fix(c)
    spans = chart_spans(T, c["when"], ym)
    keys = chart_keys(book, c, T, spans[0][1], spans[-1][2])

    def worth(k, a, b):
        if k.startswith("rest:"):
            return sum(r[4] for r in T.rows if r[1] == k[5:] and a <= r[0] < b) - sum(T.get(x, a, b) for x in keys if x != k)
        return T.get(k, a, b)

    look, along = c["look"], c["when"] in ALONG
    hue = chart_hues(keys, T) if along or c["what"] == "sum" else {}
    names = {k: {"in": "收入", "out": "支出"}[k] if c["what"] == "sum" else k[5:] if c["what"] == "fund" else item_name(k) for k in keys}
    if along:
        keys = sorted(keys, key=lambda k: HUES.index(hue[k]) if hue[k] in HUES else 9)
        series = [{"name": names[k], "hue": hue[k], "cells": [(worth(k, a, b), k, a, b) for _, a, b in spans]} for k in keys]
        labels, hues = [s[0] for s in spans], None
    else:
        _, a, b = spans[0]
        cells = [(worth(k, a, b), k, a, b) for k in keys]
        if c["what"] not in ("sum", "fund", "offer"):   # 大的排前面，「其余」放最后
            cells.sort(key=lambda x: (x[1].startswith("rest:"), -x[0]))
        if look == "pie" and any(x[0] < 0 for x in cells):
            look = "bar"
        labels = [names[x[1]] for x in cells]
        kinds = {x[1][5:] if x[1].startswith("rest:") else x[1].split(":")[0].replace("grp", "out") for x in cells}
        plain = OUT_HUE if kinds == {"out"} else IN_HUE
        hues = [hue.get(x[1], plain) for x in cells]
        if look == "pie":                               # 照次序用颜色，相邻的两块才容易分
            hues = [REST_HUE if x[1].startswith("rest:") else HUES[i % 8] for i, x in enumerate(cells)]
        series = [{"name": "金额", "hue": plain, "cells": cells}] if cells else []
    ym0, ym1 = spans[0][1][:7], ym
    when = ym_name(ym1) if ym0 == ym1 else f"{ym_name(ym0)}至" + (ym_name(ym1)[5:] if ym0[:4] == ym1[:4] else ym_name(ym1))
    more = "Petty Cash 买的东西也算在里面。" if any(k.startswith(("grp:", "out:", "rest:out")) for k in keys) and any(r[6] for r in T.rows if spans[0][1] <= r[0] < spans[-1][2]) else ""
    return {"more": more, "title": (c["name"].strip() or chart_name(c)) + f"（{when}{'底' if c['what'] == 'fund' and not along else ''}，RM）", "look": look, "labels": labels, "series": series, "hues": hues,
            "stack": along and look == "col" and len(keys) > 2 and one_kind(keys) and not keys[0].startswith("fund"), "sign": keys == ["net"], "along": along, "unit": when,
            "none": not any(x[0] for s in series for x in s["cells"])}


def chart_plans(book, ym):
    """她选好的全部图表。返回（可以画的, 这段时间没有数目的）"""
    T = Tally(book)
    ps = [chart_plan(book, c, ym, T) for c in chart_list(book)]
    return [p for p in ps if not p["none"]], [p for p in ps if p["none"]]


def chart_words(p):
    """这个图在讲什么，用一句话说"""
    if p["none"]:
        return "这段时间没有数目。"
    ss, cash = p["series"], lambda v: ("负 " if v < 0 else "") + f"RM {rm(abs(v))}"
    first, last = ss[0]["cells"][0], ss[0]["cells"][-1]
    two = first[2][:4] != last[2][:4]
    when = lambda i: (ym_name(ss[0]["cells"][i][2][:7]) if two else p["labels"][i].split("\n")[0])
    keys = [s["cells"][0][1] for s in ss] if p["along"] else [x[1] for x in ss[0]["cells"]]
    if set(keys) == {"in", "out"}:
        a, b = [sum(x[0] for s in ss for x in s["cells"] if x[1] == k) for k in ("in", "out")]
        return f"收入一共 {cash(a)}，支出一共 {cash(b)}。" + (f"剩下 {cash(a - b)}。" if a >= b else f"用掉的比收到的多 {cash(b - a)}。")
    if p["along"]:
        n, size = len(p["labels"]), {s["name"]: sum(x[0] for x in s["cells"]) for s in ss}
        if keys == ["net"]:
            bad = [when(i) for i, x in enumerate(ss[0]["cells"]) if x[0] < 0]
            unit = "个星期" if first[3][8:] != "01" else "个月"
            return f"有 {len(bad)} {unit}用掉的比收到的多" + (f"：{'、'.join(bad)}。" if len(bad) <= 4 else "。") if bad else f"这 {n} {unit}，收到的都比用掉的多。"
        if keys[0] == "bal" and len(keys) == 1:
            a, b = first[0], last[0]
            return f"从 {cash(a)} 变成 {cash(b)}，" + ("没有变。" if a == b else f"{'多' if b > a else '少'}了 {cash(abs(b - a))}。")
        if all(k.startswith("fund:") for k in keys):
            return f"最后全部加起来是 {cash(sum(s['cells'][-1][0] for s in ss))}。"
        if len(ss) == 1:
            i = max(range(n), key=lambda i: ss[0]["cells"][i][0])
            return f"一共 {cash(size[ss[0]['name']])}，最多的是{when(i)}：{cash(ss[0]['cells'][i][0])}。"
        top = max((s for s in ss if not s["cells"][0][1].startswith("rest:")), key=lambda s: size[s["name"]], default=ss[0])["name"]
        return f"最多的是{top}，一共 {cash(size[top])}。" + p.get("more", "")
    cells, whole = ss[0]["cells"], one_kind(keys)
    all_ = sum(x[0] for x in cells)
    if all(k.startswith("fund:") for k in keys):
        return f"全部加起来是 {cash(all_)}。"
    i = max(range(len(cells)), key=lambda i: (not cells[i][1].startswith("rest:"), cells[i][0]))
    v = cells[i][0]
    if len(cells) == 1:
        return f"{p['labels'][i]}一共 {cash(v)}。"
    return f"最多的是{p['labels'][i]}：{cash(v)}" + (f"，占全部的 {round(v * 100 / all_)}%。" if whole and all_ > 0 else "。") + p.get("more", "")


def chart_tell(p):
    """只有一组条子，而且写得下，就在每一条上面写数目，不用再看左边的刻度"""
    if len(p["series"]) != 1 or p["look"] not in ("bar", "col"):
        return False
    top = max(abs(x[0]) for x in p["series"][0]["cells"])
    return p["look"] == "bar" or len(p["labels"]) <= (12 if top < 10_000_000 else 6)


def line_ends(p):
    """线图只在最后一点写数目：写在上面还是下面，才不会压到线或叠在一起"""
    ss = p["series"]
    if len(ss) > 4:
        return {}
    if len(ss) == 1:
        v = [x[0] for x in ss[0]["cells"][-2:]]
        return {0: "below" if v[-1] < v[0] else "above"}
    all_ = [x[0] for s in ss for x in s["cells"]]
    near, out, last = (max(0, *all_) - min(0, *all_)) * 0.09, {}, None
    for i in sorted(range(len(ss)), key=lambda i: -ss[i]["cells"][-1][0]):
        v = ss[i]["cells"][-1][0]
        if last is None or last[0] - v > near * (2 if last[1] == "below" else 1):
            out[i] = "above"
        elif last[1] == "above":
            out[i] = "below"
        else:
            continue
        last = (v, out[i])
    return out


def excel_chart(wb, p, sheet, top, size):
    """用「图表资料」里的数字，做一个 Excel 自己的图表。top 是标题那一行"""
    n, font = len(p["labels"]), {"name": "Microsoft YaHei", "size": 15, "color": "#231F20"}
    ch = wb.add_chart(dict({"type": {"col": "column"}.get(p["look"], p["look"])}, **({"subtype": "stacked"} if p["stack"] else {})))
    one, tell, bars = len(p["series"]) == 1, chart_tell(p), 1 if p["stack"] else len(p["series"])
    ends = line_ends(p)
    room = (size[1] - 110 if p["look"] == "bar" else size[0] - 120) / n        # 一格有多宽；条子不要太粗
    gap = max(40, min(500, round((room / min(34, room / bars * 0.7) - bars) * 100)))
    for j, s in enumerate(p["series"], 1):
        x = {"name": [sheet, top + 1, j], "categories": [sheet, top + 2, 0, top + 1 + n, 0], "values": [sheet, top + 2, j, top + 1 + n, j]}
        if p["look"] == "pie":
            x["points"] = [{"fill": {"color": h}, "border": {"color": "#FFFFFF", "width": 1.5}} for h in p["hues"]]
            x["data_labels"] = {"category": True, "percentage": True, "separator": "\n", "position": "outside_end", "leader_lines": True, "num_format": "0%", "font": font}
        elif p["look"] == "line":
            x["line"] = {"color": s["hue"], "width": 2.25}
            x["marker"] = {"type": "circle", "size": 7, "fill": {"color": s["hue"]}, "border": {"color": "#FFFFFF"}}
            if j - 1 in ends:
                x["data_labels"] = {"value": True, "position": ends[j - 1], "num_format": "#,##0", "font": font, "custom": [{"delete": True}] * (n - 1)}
        else:
            x.update(gap=gap, fill={"color": s["hue"]}, border={"color": "#FFFFFF", "width": 0.75} if p["stack"] else {"none": True})
            if not p["stack"] and not one:
                x["overlap"] = -8
            low = one and any(c[0] < 0 for c in s["cells"])                    # 不够的用红色
            if low or (p["hues"] and len(set(p["hues"])) > 1):
                x["points"] = [{"fill": {"color": LOSS_HUE if low and c[0] < 0 else p["hues"][i] if p["hues"] else s["hue"]}} for i, c in enumerate(s["cells"])]
            if tell:
                x["data_labels"] = {"value": True, "position": "outside_end", "num_format": "#,##0.00" if p["look"] == "bar" else "#,##0", "font": font}
        ch.add_series(x)
    ch.set_title({"name": p["title"], "name_font": {"name": "Microsoft YaHei", "size": 19, "bold": True, "color": PLUM}, "overlay": False})
    ch.set_legend({"none": True} if one else {"position": "right" if p["stack"] else "bottom", "font": font})
    if p["look"] != "pie":
        axis = {"num_font": font, "major_tick_mark": "none", "minor_tick_mark": "none", "line": {"color": "#C2C2C2", "width": 0.75}, "label_position": "low"}
        size_ = dict(axis, num_format="#,##0", line={"none": True}, visible=not tell, major_gridlines={"visible": not tell, "line": {"color": "#E7E7E7", "width": 0.75}})
        name_ = dict(axis, reverse=p["look"] == "bar", major_gridlines={"visible": False})     # 横条图：大的排在上面
        ch.set_x_axis(size_ if p["look"] == "bar" else name_)
        ch.set_y_axis(name_ if p["look"] == "bar" else size_)
    ch.set_chartarea({"border": {"color": "#D9D2E3"}, "fill": {"color": "#FFFFFF"}})
    ch.set_size({"width": size[0], "height": size[1]})
    return ch


def excel_charts(wb, show, data, plans, church, ym, P):
    """「图表」那一页放图，「图表资料」那一页放图用到的数字"""
    size, rows = (960, 640), 29                         # 一张 A4 直放，刚好两个大图
    show.set_column(0, 13, 8.38)
    show.set_default_row(18)
    P.head(show, "图表", f"{church}   {ym_name(ym)}", 13)
    data.set_column(0, 0, 30)
    data.set_column(1, 20, 20)
    data.write(0, 0, "「图表」那一页用到的数字，单位 RM。", P.F(12, font_color=SOFT2))
    r, breaks = 2, []
    for i, p in enumerate(plans):
        n = len(p["labels"])
        data.write_string(r, 0, p["title"], P.F(13, bold=True))
        data.write(r + 1, 0, "时间" if p["along"] else "项目", P.F(12, bold=True, font_color="#FFFFFF", bg_color=PLUM))
        for j, s in enumerate(p["series"], 1):
            data.write_string(r + 1, j, s["name"], P.F(12, bold=True, font_color="#FFFFFF", bg_color=PLUM, align="right"))       # 图例就是用这一行的名称
        for k, label in enumerate(p["labels"]):
            data.write_string(r + 2 + k, 0, label.replace("\n", " "), P.F(12))
            for j, s in enumerate(p["series"], 1):
                data.write_number(r + 2 + k, j, s["cells"][k][0] / 100, P.F(12, num_format="#,##0.00;[Red]-#,##0.00"))
        at = 3 + i * rows
        show.set_row(at - 1, 27)
        show.merge_range(at - 1, 0, at - 1, 13, chart_words(p), P.F(15, font_color=DEEP, valign="vcenter"))
        if i and i % 2 == 0:
            breaks.append(at - 1)
        show.insert_chart(at, 0, excel_chart(wb, p, "图表资料", r, size), {"object_position": 2})
        r += n + 4
    P.page(data, 0, True)
    show.hide_gridlines(2)
    show.set_paper(9)
    show.set_margins(0.4, 0.4, 0.5, 0.5)
    show.set_print_scale(62)
    show.print_area(0, 0, 2 + len(plans) * rows, 13)
    show.center_horizontally()
    show.set_h_pagebreaks(breaks)


# ════════════════════════════════════════════════════════════════
# 六、小帮手：内置的说明，没有网络也能回答
# ════════════════════════════════════════════════════════════════
# 类别 →（什么时候用，「写清楚」可以怎样写，提到哪些字就想到它）
# 前面有 ! 的字说的是「用途」，比「买了什么东西」更重要；!! 更重要。
GUIDE = {
    "什一奉献": ("弟兄姐妹把收入的十分之一奉献，通常用信封。", "", "!什一 !什一奉献 !十一奉献 !十一 !十分之一 !tithe !tithes 月捐"),
    "普通奉献（现金）": ("主日收到的奉献袋、奉献箱里的现金。", "", "!主日奉献 !奉献箱 !收奉献 !崇拜奉献 !奉献袋里 奉献 !奉献盘 !主日的奉献 !崇拜收到 !普通奉献 !一般奉献 !现金奉献"),
    "普通奉献（网上）": ("弟兄姐妹用转账、扫码或电子钱包给的奉献。", "", "!!网上奉献 !!转账奉献 !!扫码奉献 !!线上奉献 !!奉献转账"),
    "上个月的主日奉献": ("上个月最后几个主日的奉献，这个月才存进银行。", "11月份主日奉献", "!!上个月的主日奉献 !!上个月的奉献 !!上个月奉献 !!上月奉献 !!这个月才存"),
    "感恩奉献": ("感恩、生日、满月、结婚这些感谢神的奉献。", "", "!感恩奉献 !感恩 !感谢奉献 !生日奉献 !满月奉献 !丧家奉献 !生日感恩 !结婚感恩 !新居感恩 !康复感恩 !毕业感恩 !感恩礼 !新年奉献"),
    "爱心奉献": ("别人用爱心给教会的钱，包括别的教会、公司和政府的捐款。", "某某教会爱心奉献", "!捐款 !捐钱 !捐给教会 !公司捐 !拨款 !赞助 !donation !议员 !基金会 !善款 !特别奉献 !圣诞奉献 !宣教奉献 !差传奉献 !无名氏"),
    "信心奉献": ("凭信心认献的钱。", "", "!信心奉献 !认献 !信心认献 !faithpromise"),
    "建堂基金": ("为了建堂给的钱，包括礼盒筹款。", "礼盒筹款", "!建堂奉献 !建堂 !建堂基金 !指定建堂 !扩堂 !礼盒 !礼盒筹款"),
    "MADANI 汽油津贴": ("政府 MADANI 给的汽油津贴。", "MADANI 一月至六月", "!!madani !!汽油津贴 !!汽油回扣 !!政府津贴 !!油津贴"),
    "活动和手工收入": ("卖手工、T-shirt，收报名费、场地费，活动里收到的钱。", "双亲节手工", "!报名费 !义卖 !餐券 !卖票 !卖餐 !收营费 !收报名 !筹款 !筹钱 !义跑 !摊位 !卖东西 !卖糕 !团费 !参加费 !卖手工 !手工收入 !卖衣服 !tshirt !keychain !运动日收 !收场地费"),
    "退回来的钱": ("多付了退回来的钱，拿回来的押金。", "场地押金退回", "!!退款 !!退回 !!退还 !!refund !!拿回押金 !!押金退 !退钱"),
    "还回来的预支": ("以前先借出去，现在还回来的钱。", "牧师还预支", "!!还预支 !!还回来的预支 !!repayment !!还回来"),
    "其他收入": ("都不合适才选，请在「写清楚」写是什么钱。", "银行利息", "!!旧报纸 !!卖旧 !!卖废 !!废铁 !!保险赔 !!赔偿 !!退税 !!利息 !股息 !红利 !dividend !interest !租给 !别人租 !外人租 !人家租 !租用教会 !租我们 !借用礼堂 !租金收入 !收租"),
    "牧师薪资": ("每个月付给牧师的薪水。", "", "!薪水 !薪金 !薪资 !工资 !人工 !月薪 !生活津贴 !gaji !salary !净薪 !牧师薪资 !牧师薪水"),
    "师母薪资": ("每个月付给师母和同工的薪水。", "", "!师母薪资 !师母薪水 !师母薪金 !员工薪资 !员工薪水 !同工薪水 !同工薪金 !同工薪资 !兼职 !临时工 !工钱 !日薪 !钟点工"),
    "EPF": ("交给 KWSP 的公积金，教会和员工两份一起写。", "", "!公积金 !epf !kwsp"),
    "SOCSO": ("交给 PERKESO 的 SOCSO 和 EIS。", "", "!socso !perkeso !社险 !社会保险 !eis !就业保险"),
    "PCB Tax": ("每个月帮员工交给税务局的税。", "", "!pcb !pcbtax !薪水税"),
    "牧师 Bonus": ("给牧师的花红。", "", "!花红 !奖金 !bonus !牧师bonus !牧师花红"),
    "师母 Bonus": ("给师母和同工的花红。", "", "!师母bonus !师母花红 !员工bonus !员工花红 !同工花红"),
    "教会租金": ("教会的店租。", "", "!租金 !店租 !房租 !租礼堂 !租场地 !租店 !sewa !rental 租 !礼堂租金"),
    "教会电费": ("教会的 TNB 电费。", "", "!电费 !电单 !电费单 !tnb !水电 !水电费"),
    "教会水费": ("教会的水费。", "", "!水费 !水单 !水费单"),
    "教会网络费": ("教会的 Unifi、上网费、电话费。", "", "!上网费 !网费 !网络费 !unifi !wifi !光纤 !域名 !zoom !电话费 !reload !topup 手机 网络 上网 配套 网站 astro maxis celcom digi !电话卡 !软件 !订阅 google microsoft canva youtube !教会网站"),
    "教会 Indah Water": ("教会的排污费。", "", "!indah !indahwater !排污 !排污费"),
    "空气过滤机": ("每个月空气过滤机的钱。", "", "!空气过滤 !空气过滤机 !过滤机 !空气清新机 !coway !cuckoo"),
    "复印机": ("复印机每个月的钱。", "", "!复印机 !影印机 !photostat机"),
    "冷气 Service": ("教会洗冷气、修冷气。", "", "!!洗冷气 !!修冷气 !!服务冷气 !!冷气服务 !!冷气保养 !!冷气service 冷气"),
    "牧师楼管理费": ("牧师家的 Maintenance fees。", "", "!!管理费 !!maintenancefee !!牧师楼管理费 !!牧师家管理费"),
    "牧师楼电费": ("牧师家的电费。", "", "!!牧师家电费 !!牧师楼电费 !!牧师家的电费"),
    "牧师楼水费": ("牧师家的水费。", "", "!!牧师家水费 !!牧师楼水费 !!牧师家的水费"),
    "牧师楼网络费": ("牧师家的 Wifi。", "", "!!牧师家wifi !!牧师楼网络费 !!牧师家网络费 !!牧师家的wifi !!牧师家上网"),
    "牧师楼 Indah Water": ("牧师家的排污费。", "", "!!牧师家indah !!牧师家排污"),
    "牧师楼门牌税": ("牧师家的 Cukai Taksiran。", "", "!!牧师家门牌税 !!牧师楼门牌税 !!牧师家cukai !!cukaitaksiran !门牌税 !!门牌 !!地税单 !地税"),
    "牧师车维修": ("修牧师的车、换电池、Service。", "Service", "!!牧师车 !!牧师的车 !!牧师汽车 !!牧师的汽车"),
    "牧师车保险和路税": ("牧师车的保险和 Road Tax。", "", "!!牧师车保险 !!牧师车路税 !!牧师的车保险 !!牧师的车路税"),
    "身体检查": ("牧师、师母、员工的 Medical Checkup。", "牧师 Medical Checkup", "!!身体检查 !!健康检查 !!checkup !!体检"),
    "医药费": ("牧师、师母、员工看医生和买药。", "师母医药费", "!医药费 !医疗费 !看医生 !看病 !诊所 !药费 药"),
    "福音车汽油": ("福音车和事工用的汽油。", "", "!汽油 !打油 !油钱 !车油 !petrol !油费 !添油"),
    "Touch n Go": ("Touch n Go 卡充值、过路费。", "", "!过路费 !toll !touchngo !tng !tng卡 !过路"),
    "停车费": ("停车费、Parking 充值。", "", "!停车 !停车费 !泊车 !parking"),
    "福音车维修": ("修福音车、换轮胎、换电池、Service。", "换轮胎", "!!福音车 !!教会车 !!教会的车 !!面包车 !van !换轮胎 !轮胎 !验车 !换机油 !喷漆 !汽车service"),
    "福音车保险和路税": ("福音车的保险和 Road Tax。", "", "!路税 !车险 !roadtax !汽车保险 !福音车保险 !福音车路税 !保险 !保单 !保费 !insurance !takaful"),
    "闪亮星": ("闪亮星（儿童）用的：手工课材料、茶点、积分礼物。", "手工课材料", "!!闪亮星 !!儿童 !!儿童营 !孩子 !小孩 !小朋友 !手工课 !积分礼物 贴纸 玩具 颜色笔 彩色笔 黏土 !!幼儿园 !!假期圣经班 !烹饪班"),
    "青少年": ("青少年用的：运动日场地费、零食、Board game。", "运动日场地费", "!!青少年 !!青年 !!青年团 !!青年营 !!少年 !!运动日 !!sportday !!alpha !boardgame !桌游 !球场 !!大专"),
    "宣教": ("Orang Asli 宣教、支持宣教士、布道。", "Orang Asli 宣教", "!!宣教 !!宣教士 !!差传 !!短宣 !!短宣队 !!orangasli !!原住民 !布道 !布道会 !福音单张 !植堂 !单张 !mission !missions !工场 !内陆 !神学院 !神学生"),
    "新年": ("农历新年特会、装饰、红包。", "新年装饰", "!!新年 !!过年 !!农历"),
    "复活节": ("复活节特会用的。", "复活节午餐", "!!复活节 !!easter"),
    "双亲节": ("双亲节、母亲节、父亲节特会和手工。", "双亲节手工材料", "!!双亲节 !!母亲节 !!父亲节 !!编制爱索"),
    "中秋节": ("中秋节特会的食物、灯笼、装饰。", "中秋节特会食物", "!!中秋 !!中秋节 !!月饼 !!灯笼"),
    "圣诞节": ("圣诞节的装饰、礼物、餐具、晚会。", "圣诞节装饰", "!!圣诞 !!圣诞节 !!圣诞树 !!报佳音"),
    "周年庆": ("教会周年庆的食物、装饰、纪念品。", "周年庆蛋糕", "!!周年 !!周年庆 !!堂庆"),
    "建堂筹款": ("建堂筹款用掉的钱，例如礼盒的材料。", "礼盒材料", "!!筹款礼盒 !!礼盒材料 !!建堂筹款 !!做礼盒"),
    "其他活动": ("退修营、洗礼、郊游、讲座这些活动。", "退修营", "!营会 !退修营 !退修会 !郊游 !讲座 !洗礼 !晚会 !联欢 !旅行 !一日游 !野餐 !出游 !门票 !比赛 !运动会 !抽奖 !从星出发 !特会 !讲员 !讲员费 !讲道费 !车马费 !活动"),
    "日用品和清洁": ("厕纸、纸巾、垃圾袋、电池、清洁用品、杂货。", "厕纸", "!清洁 !清洁剂 !打扫 !洗洁精 !洗碗 !纸巾 !厕纸 !厕所纸 !卫生纸 !垃圾袋 !扫把 !拖把 !洗手液 !消毒 !日用品 !漂白水 !海绵 !清新剂 !扫地 !抹地 口罩 纸杯 纸盘 纸碟 抹布 肥皂 杀虫剂 洗衣粉 !电池 杂货 杯 !洗地 !拖地 !芳香剂 !手套 !水桶 !毛巾 !碗碟 !一次性 碗 碟 汤匙 筷子 餐具 保鲜膜 grocery 收纳盒 工具 厕所"),
    "生日蛋糕和礼物": ("每个月的生日蛋糕、生日礼物、毕业礼物。", "十二月份 Birthday Cake", "!!生日 !!生日蛋糕 !!birthday !蛋糕 礼物 !毕业 花 鲜花 !结婚 !满月 !新人 !送礼"),
    "食物和饮料": ("主日午餐、饮料、水果、聚餐。", "主日午餐饮料", "!聚餐 !爱宴 !茶点 吃饭 食物 饮料 饮食 饼干 点心 矿泉水 烧烤 bbq catering !伙食 餐厅 餐馆 早餐 !午餐 !晚餐 下午茶 咖啡 茶 糖果 便当 汽水 饭 水果 冰块 雪糕 果汁 鸡饭 炒米粉 椰浆饭 nasilemak 糕点 kuih 面包 !夜宵 西瓜 ribena !执委 !开会 !会议 !团契"),
    "帛金和花圈": ("丧事的帛金和花圈。", "某某先生帛金", "!!帛金 !!白金 !!花圈 !!丧事 !!丧礼 !!白事 !!去世 !!过世 !!安息 !!追思 !!奠仪 !!殡仪 !丧"),
    "爱心奉献和红包": ("教会给别人的爱心奉献、红包、讲员礼金，帮助有需要的人。", "某某牧师爱心奉献", "!!给爱心奉献 !!送爱心奉献 !红包 !礼金 !爱心礼 !honorarium !!探访 !!探病 !!生病 !!病人 !!住院 !!慰问 !慰劳 !贫穷 !贫困 !困难 !救济 !援助 !关怀 !慈惠 !孤儿院 !老人院 !水灾 !灾民 !有需要 !接济 !救助 !帮助 !独居 !老人家 !长者 !!探望 !!看望 !司琴费 !外请 !爱心奉献给"),
    "文具和印刷": ("纸、笔、墨水、影印、横幅、信封。", "A4 纸", "!文具 !影印 !复印 !印刷 !周报 !打印 !墨水 !墨盒 !碳粉 !a4 !横幅 !banner !海报 !奉献信封 !邮费 !邮票 !寄信 !快递 !证书 !奖状 !请帖 !邀请卡 纸 笔 文件夹 信封 奉献袋 书 圣经 手册 名片 胶带 胶水 订书机 ink toner photostat 节目单 !相片 !冲洗 !月历 !卡片 !册子 !白板笔 相框 标签 剪刀 file 招牌"),
    "圣餐": ("圣餐用的饼和葡萄汁。", "饼和 Ribena", "!!圣餐 !!葡萄汁 !!圣餐杯 !!圣餐饼 !!饼和杯 !!主餐"),
    "装饰和花草": ("教会的装饰、植物、Gardening。", "教会植物", "!装饰 !植物 !盆栽 !gardening !园艺 !布置 !插花 !讲台花 !割草 !!剪草 !!除草 气球 彩带 国旗 州旗 泥土 花盆 鱼饲料"),
    "主日学用品": ("主日学的教材、白板、文具。", "主日学教材", "!!主日学 !!主日学教材 !教材 !!儿童主日学"),
    "敬拜团用品": ("敬拜团的吉他线、麦克风、音响、乐器维修。", "吉他线", "!敬拜 !敬拜团 !诗班 !音响 !麦克风 !麦克 !咪 !乐器 !吉他 !吉他弦 !吉他线 !钢琴 !电子琴 !琴 !鼓 !歌本 !诗歌 !调音 !歌谱 !扬声器 !喇叭 混音器 mixer 琴弦 !音箱 !音控 !录音 !直播 !谱架 !耳机 !麦 !后台 mic dibox usb线"),
    "家具和电器": ("电脑、打印机、桌椅、风扇、吸尘机这些用很多年的东西。", "打印机一台", "!投影机 !电脑 !桌椅 !家具 !冰箱 !电视 !打印机 !摄影机 !相机 !饮水机 !书架 !橱 !冷气机 !买冷气 !新冷气 !装冷气 !闭路电视 !cctv !projector !laptop !printer !平板 !洗衣机 !热水炉 !吸尘机 !吸尘器 风扇 桌子 椅子 桌 椅 屏幕 投影幕 router 硬碟 发电机 微波炉 !窗帘 !地毯 !白板 !时钟 !沙发 !柜 !保险箱 !热水壶 !电饭锅 !帐篷 !梯子 !鞋架 !折椅 键盘 鼠标 显示器 桌球 pc"),
    "教会小维修": ("修水管、换灯、换锁、配钥匙、油漆。", "换厕所的灯", "!!维修 !!修理 !!修 !保养 !!漏水 !!塞住 !!坏掉 !!坏了 !整修 !水管 !油漆 !灯泡 !灯管 !换灯 !电线 !门锁 !锁匠 !五金 !屋顶 !通水 !灭火器 !!电工 !!水喉匠 !!水电工 !水塔 !水龙头 !装修 !翻新 插座 开关 钥匙 灯 水喉 !补漏 !玻璃 !配钥匙 !水泵 !马桶 !跳电 !天花板 !地砖 !水泥 !木工 !木板 !!师傅 !承包商 !工程 !水沟"),
    "灭白蚁": ("灭白蚁的钱。", "", "!!白蚁 !!灭虫 !杀虫 !老鼠"),
    "账目审核": ("请人审核教会账目的钱。", "教会账目审核", "!!审核 !!审计 !!查账 !!audit !会计师 !!审计师"),
    "年费和执照": ("给总会的年费、教会执照、牧师执照、会议费。", "给总会的年费", "!总会 !年费 !年议会 !会费 !执照 !执照费 !准证 !社团 !注册局 !注册费 !会议费 !permit !license !licence !ag !课程 !分担 !年捐"),
    "税": ("教会交的税。", "", "!交税 !税单 !cukai !tax 税 !所得税 罚单"),
    "银行收费": ("银行扣的 Service Charge。", "", "!!手续费 !!servicecharge !支票簿 !银行收费 !银行扣 !转账费 !bankcharge"),
    "预支（以后会还）": ("先借给牧师或同工，以后会还的钱。", "牧师预支", "!!预支 !!先借 !!借给 !!advance !借钱"),
    "其他支出": ("都不合适才选，请在「写清楚」写付了什么钱。", "写清楚付了什么钱", ""),
    "FD 拿回来": ("定期存款到期，把钱拿回来。", "FD 到期", "!!fd到期 !!定期到期 !!fd拿回 !!拿回fd !!定期拿回"),
    "更正数目": ("以前写少了或写多了，现在改正。写多了就写负数，例如 -5。", "上次少算", "!!少算 !!算错 !!更正 !!多算"),
    "放进 FD": ("把教会账的钱放进定期存款。不算支出，但教会账会减少。", "存放进 FD（3个月）", "!!放进fd !!放fd !!定期存款 !!存定期 !!定期 !fd !fixeddeposit"),
    MOVE: ("教会自己的钱换个地方，例如把现金奉献存进银行。奉献已经写过收入，这里不会再算。", "主日奉献存进银行", "!存进银行 !存入银行 !存银行 !银行存 !bankin !存款单 !存款机 !互转 !户口之间 存钱 存款 !!存进户口 !!存钱进 !!转去银行"),
}


def guide_of(book, cat):
    """（什么时候用，写清楚的例子，关键字）。Petty Cash 和自己加的也有"""
    to = book.topups().get(cat)
    if to and cat not in GUIDE:
        return f"从教会账拿钱给「{to}」。写一次就好，两本账都会写。", "", ""
    return GUIDE.get(cat, ("这是你自己加的。", "", ""))


# 每一格要写什么（按「？」就看到）
FIELD_HELP = {
    "type": ("收入还是支出", "教会收到钱，选「收入」，例如奉献、津贴、卖手工。\n教会付钱出去，选「支出」，例如买东西、付电费、付薪资。\n从店里拿回来的收据，差不多都是「支出」。"),
    "date": ("哪一天", "写付钱或收钱的那一天，通常就是收据上印的日期，不是今天。\n只写 22/12 也可以，年份会自动补上。\n收据没有日期，就问买的人是哪一天付的。"),
    "amount": ("多少钱", "写最后真正付的钱，在「Total」「Jumlah」「总计」旁边。\n不要写「Cash」或「Tunai」，那是给了多少现金。\n不要写「Change」或「Baki」，那是找回的钱。\n转账的图，就写最大的那个 RM 数目。"),
    "party": ("付给谁", "写店名，或收钱的人，例如「新发五金」「陈牧师」「TNB」。\n收据最上面通常就是店名。可以不写；要做付款单的话，就要写。"),
    "party_in": ("从谁收到", "写是谁给的。不想写名字，可以写「无名氏」，或者留空。"),
    "what": ("写清楚", "写买了什么、为什么买，让别人一看就懂。\n例如「圣诞节装饰」「十二月份 Birthday Cake」「换厕所的灯」。\n报告里会照你写的字印出来，不必把收据上每一样都写。"),
    "cat": ("做什么用的", "想一想：这笔钱是为了什么事？看用途，不是看买了什么东西。\n例如买蛋糕：庆祝生日，选「生日蛋糕和礼物」；圣诞晚会吃的，选「圣诞节」。\n不知道的话，在下面告诉我：买了什么，用来做什么。"),
    "fund": ("哪一本账", "看这笔钱是从哪里拿出来的。\n用银行里的钱付，选「教会账」。\n用小笔现金付，选那一本 Petty Cash，例如「教会 Petty Cash」。\n牧师先付、用牧师 Petty Cash 还的，选「牧师 Petty Cash」。"),
    "pay": ("怎样付钱", "给现钱选「现金」；银行转账选「网上转账」；Touch 'n Go、GrabPay 这些选「电子钱包」。\n不知道可以不选，不影响报告。"),
    "ref": ("号码", "收据上「Receipt No」「Invoice No」「Bill No」后面的号码；转账的图是「Reference No」。\n以后要找回这一张，用号码最快。没有就留空。"),
    "note": ("备注", "写给自己看的提醒，例如「李弟兄先付，已还」。没有就留空。"),
}

# 常见的问题：(题目，会怎样问，回答，可以帮忙填的格子，要打开哪一页)
FAQ = [
    ("没有收据怎么办", "没有收据怎么办|收据不见了|收据丢了|店家没有给收据|没有单据可以记吗|收据不见了还能报账吗", "可以写。按「自己写一笔」，照实写日期、多少钱和做什么用的，在「备注」写「没有收据」和买的人的名字。\n最好再做一张「付款单」，请批准的人和收钱的人签名，跟其他收据放在一起。", {}, ""),
    ("别人先帮教会付钱", "弟兄先垫钱怎么记|同工先付钱后来还给他|报销怎样记|有人帮教会先买东西|姐妹先付了怎么办|还钱给帮忙买东西的人|claim 怎么记|代付", "教会把钱还给他的那一天，写一笔支出，只写一次。\n付给谁：写收据上的店名。\n做什么用的：看买的东西是为了什么事。\n备注：写「某某先付，已还」。\n用 Petty Cash 还的，就选那一本 Petty Cash。", {"type": "out"}, ""),
    ("给 Petty Cash 的钱", "给 petty cash 的钱怎样写|petty cash 不够了要加钱|从教会账拿钱去 petty cash|petty cash 怎样写|petty cash 是什么|零用钱怎么记|备用金怎么记|从银行拿现金出来怎么记|提款出来用怎样记", "从教会账拿钱给 Petty Cash：按「自己写一笔」，选「支出」，做什么用的选「给教会 Petty Cash」（或牧师、青少年、闪亮星），账本选「教会账」。\n写一次就好，那本 Petty Cash 会自动多一笔收入。\n以后用 Petty Cash 买东西，账本就选那一本 Petty Cash。", {"type": "out", "fund": MAIN}, ""),
    ("把钱存进银行", "把奉献存进银行怎么记|bank in 怎样写|存钱进户口要记吗|存款单放哪里|现金拿去银行存要怎样写|存进银行算收入吗", "奉献已经写过收入，存进银行就不用再写，不然会算两次。\n想留一个记录的话，选「" + MOVE + "」，它不会算进去。", {"cat": MOVE}, ""),
    ("放定期存款 FD", "定期存款怎么记|放 fd 怎样写|定期到期了怎么记|把钱放进定期|fd 是什么", "把钱放进 FD：选「支出」，做什么用的选「放进 FD」。它会印在 Total 下面，不算支出，但教会账会减少，「定期存款 FD」那本会增加。\n到期拿回来：选「收入」，再选「FD 拿回来」。\n银行多给的利息，选「其他收入」，写清楚「FD 利息」。", {}, ""),
    ("一张收据有几种东西", "一张收据有几种东西怎么办|一张单有两个用途|同一张收据买了文具又买食物|可以分开记吗|收据里面有不同的东西怎样分", "大部分是同一种的话，选钱最多的那一种，在「写清楚」写明白就好。\n要分开的话：先把这一张的数目改成第一种的钱，存起来；再按「自己写一笔」写另外一种。两笔加起来要等于收据的总数。", {}, ""),
    ("收据里有私人的东西", "收据里有私人的东西|有自己的东西混在一起|有一样不是教会买的|有一样是我自己要的怎么办", "只写教会的部分。把「多少钱」改成教会那一部分。\n在「备注」写「收据共 RM 多少，教会占 RM 多少」。", {}, ""),
    ("付订金", "付订金怎么记|先付 deposit 怎样写|订了餐厅付定金|分两次付钱怎么记|付了头期还有余款", "付订金那一天，照订金的数目写一笔支出，写清楚「某某订金」。\n付余款那一天再写一笔，只写余款的数目。两笔选一样的用途。", {"type": "out"}, ""),
    ("还没付钱的账单", "还没付钱的单要记吗|账单来了还没付|欠着的账单怎么记|invoice 还没付|下个月才付的单", "等付钱那一天才写。这个程序只算真正付出去的钱。\n怕忘记的话，先读进来，按「以后再看」留着。付了钱才存，日期写付钱那一天。", {}, ""),
    ("退钱", "退钱怎么记|退货退款怎样写|店家还钱给我们|多付的钱退回来|refund 怎么记|退还押金", "写一笔收入，选「退回来的钱」，写清楚是什么退回来的，例如「场地押金退回」。", {"type": "in", "cat": "退回来的钱"}, ""),
    ("外币", "外币怎么记|新币收据怎么办|美金的单怎样写|不是马币的收据|用美元付的|泰铢", "写马币。看银行月结单真正扣了多少 RM，就写那个数目。\n在「备注」写外币的数目，例如「USD 20」。", {}, ""),
    ("支票退票", "支票跳票怎么办|支票不过|支票退回来了怎么记|支票兑不到", "写一笔收入，数目写负数，例如 -500，用途跟原来那笔奉献一样，写清楚「支票退票」。\n银行罚的钱另外写支出，选「银行收费」。", {"type": "in"}, ""),
    ("写错了怎样改", "记错了怎么改|写错金额怎么办|怎样修改以前的账|存了才发现错|日期写错了要怎样改|改账", "按左边的「账本」，找到那一笔，点两下打开，改好再按「存起来」。\n改之前和改之后的内容，都会留在「记录」里。", {}, "账本"),
    ("删错了怎样救回", "删错了怎么办|不小心删除了|怎样救回来|找回删掉的账|恢复删除的", "按左边的「记录」，点一下「删除」的那一行，再按「拿回这一笔」。", {}, "记录"),
    ("做到一半要休息", "做到一半要休息怎么办|还没写完可以关吗|明天再继续可以吗|怎样保存进度|关掉会不会不见|写到一半要去煮饭", "可以放心休息，写到一半的会自动存起来。\n按右上角的「先休息」，再按「关掉程序」。下次打开，在「首页」按「继续写」。", {}, ""),
    ("月底要做什么", "月底要做什么|怎样做每月报告|每个月的报告怎样出|月结怎么做|怎样出报告给教会", "1.  把「等你检查」的都看完。\n2.  按「每月固定开销」，把薪资、租金、水电写好。\n3.  按「每月报告」，看看「现在剩下」跟银行的钱一样不一样。\n4.  按「做成 Excel」，打印出来，请人签名。", {}, "每月报告"),
    ("剩下的钱跟银行不一样", "剩下的钱跟银行不一样怎么办|对不上|数目不对|少了钱|账不平|余额不对怎么找|跟月结单差很多", "「现在剩下」应该等于教会银行户口里的钱。不一样的话，看一看：\n1.  有没有漏写，例如银行收费、转账的奉献。\n2.  有没有写了两次。\n3.  有没有收入和支出选错了。\n4.  奉献的现金存进银行了没有。\n把差的数目除以 2，看看有没有刚好那么多的一笔，可能是收入和支出选反了。", {}, "账本"),
    ("以前的账在哪里", "以前的账在哪里|去年的账怎样看|2025 年的账|旧账放在哪里|以前 excel 的账|原来有多少钱怎样填", "2024 年到 2026 年 10 月的账，已经从你原来的 Excel 放进来了。按「账本」，用箭头选月份，或者按「看全部月份」。\n每月报告也可以看以前的月份。", {}, "账本"),
    ("不知道奉献者是谁", "不知道是谁奉献的|奉献者不想写名字|匿名奉献怎么写|没有写名字的奉献", "名字那一格写「无名氏」，或者留空就可以。", {"type": "in", "party": "无名氏"}, ""),
    ("指定用途的奉献", "指定奉献怎么记|有人说这笔钱要给建堂|指定给宣教的钱|指定用途的奉献", "给建堂的，选「建堂基金」。\n给别的用途的，选「爱心奉献」，在「写清楚」写明白是给什么用的，例如「某某教会爱心奉献，给 Van 喷漆」。\n指定的钱，只可以用在那个用途。", {"type": "in"}, ""),
    ("可以动用指定的钱吗", "可以用建堂的钱付电费吗|可以先借用建堂的钱吗|建堂基金可以拿来用吗", "指定给建堂的钱，只可以用在建堂，不可以拿去付平常的开销。\n真的要先借用的话，要由执事会决定并写下来，以后也要还回去。", {}, ""),
    ("薪资和 EPF 怎样写", "牧师薪水怎么记|薪金写扣除之前还是之后|扣了 epf 的薪水怎样写|牧师的薪金要分开记吗|净薪还是总薪", "写真正付出去的钱：\n1.  转给牧师和师母的薪资，分开写。\n2.  交给 KWSP 的总数，写「EPF」。\n3.  交给 PERKESO 的，写「SOCSO」。\n4.  交给税务局的，写「PCB Tax」。\n按首页的「每月固定开销」，可以一次写完。", {"type": "out"}, ""),
    ("牧师预支", "牧师先拿薪水怎么记|预支怎样写|先借钱给牧师|牧师还钱怎么记|借钱给会友怎么记|教会借钱给人|会友还钱给教会", "先借出去：写支出，选「预支（以后会还）」。\n还回来：写收入，选「还回来的预支」。\n看「钱用在哪里」的时候，这两样不会算进去。\n借钱给人，最好先有执事会的同意和记录。", {}, ""),
    ("照片看不清或读错", "照片看不清|读错了怎么办|读不到字|字很模糊|手写的收据怎么办|程序读的数目不对|红框框错了", "看不清的地方，拿真正的收据来看，自己写。\n照片太暗或太斜，就重新拍一张：压平、光线亮、四个角都拍到。\n手写的收据常常读错，要自己写。", {}, ""),
    ("读转账的图", "转账的图怎样读|电子钱包的截图可以读吗|tng 的截图怎样放进来|duitnow 的图|银行转账的收据|会友传给我的转账图", "可以。按「电脑里的照片」，选那张截图。Touch 'n Go、GrabPay、Boost、ShopeePay、MAE、CIMB、Public Bank 这些都可以。\n程序会看是收到的钱还是付出去的钱，再把数目、日期、名字和号码填好。你看过没有错，才存起来。\n要截「成功」的那一页，一张图只有一笔。", {}, ""),
    ("手机照片怎样传到电脑", "手机照片怎样放进电脑|怎样传照片到电脑|whatsapp 的照片怎样拿|照片在手机里怎么办", "在电脑的浏览器打开 web.whatsapp.com，用手机扫码登入。\n在手机把照片发给自己，再在电脑按下载。\n然后在首页按「电脑里的照片」，到「下载」（Downloads）选照片。", {}, ""),
    ("怎样打印报告", "怎样打印报告|打印不到|报告怎样印出来|print 报告", "按「每月报告」，再按「做成 Excel」。\nExcel 打开以后，按住 Ctrl 再按 P，就可以打印。\n「给牧师看」那一页字最大，一张 A4 就看懂。", {}, "每月报告"),
    ("付款单怎样做", "付款单怎样做|payment voucher 怎样做|voucher 在哪里|要打印付款单", "在首页按「付款单」，写付给谁、多少钱，再按「做好付款单」。格式跟教会原来的一样，大写的数目也会写好。\n已经写进账本的，在「账本」点那一笔，再按「付款单」。", {}, ""),
    ("怎样备份", "怎样备份|电脑坏了怎么办|电脑坏了账会不见吗|资料会不会不见|怎样放进 usb|复制到 u 盘", "按「设置」，再按「打开资料夹」，把整个「教会账目」资料夹复制到 U 盘。每个月做一次。\n程序每天也会在「备份」里自动留一份，不过电脑坏了，就要靠 U 盘。", {}, "设置"),
    ("换电脑", "换电脑怎么办|搬去另一台电脑|新电脑怎样用|在两台电脑用", "1.  把「教会账目」资料夹复制到新电脑的「文档」里。\n2.  把「教会账目.py」也复制过去。\n3.  在新电脑安装 Python 3.14，再打开程序。\n两台电脑的账不会自动合在一起，所以只用一台来写。", {}, ""),
    ("有人送东西给教会", "有人送东西给教会要记吗|捐了一台冷气怎么记|实物奉献怎么写|送礼物给教会", "不是钱，就不用写在账里。\n可以另外写一张清单：谁送的、什么东西、哪一天。", {}, ""),
    ("迟来的收据", "上个月的收据现在才拿来|去年的收据怎么办|迟交的收据|报告已经交了才发现漏记|过期的收据", "上个月的报告还没交：照收据的日期写，再做一次报告。\n报告已经交了：日期写还钱给他的那一天，算在这个月，「备注」写收据上的日期。", {}, ""),
    ("会不会记两次", "会不会记两次|同一张收据读了两次|重复了怎么办|说可能写过了是什么意思", "同一张照片再选一次，程序会自动跳过。\n同一天、同一个数目，程序会提醒「可能写过了」。真的是同一张，就按「删除」；如果是两张不同的收据，再按一次就会存。", {}, ""),
    ("开收据给奉献者", "要不要开收据给奉献者|免税收据怎样开|奉献可以扣税吗|official receipt", "这个程序不会开收据。\n免税收据有政府的规定，要先得到税务局批准。请问总会或审核账目的人。", {}, ""),
    ("怎样点算奉献", "怎样点算奉献|数奉献要注意什么|点奉献要几个人", "最好两个人一起点，两个人都签名。\n按首页的「写奉献」，下面有「帮我数现金」：写每一种钞票有几张，程序会加起来。", {}, ""),
    ("谁看得到这些账", "奉献者的名字会不会给人看到|谁看得到这些账|资料保密吗|可以把 excel 传给别人吗", "账只存在这台电脑里，用得到这台电脑的人都能打开。\nExcel 里的「全部明细」有名字。把 Excel 传给别人之前，请先想一想。", {}, ""),
    ("没有适合的项目", "没有适合的项目怎么办|可以自己加类别吗|加新的项目|项目不够用", "可以自己加。按「设置」，在「自己加的项目」一行写一个，再按「存起来」。\n只用一次的话，选「其他支出」，写清楚就好。", {}, "设置"),
    ("从哪里开始", "从哪里开始|这个程序怎么用|第一步做什么|怎样读收据|不会用|教我怎么用", "1.  主日收到奉献，按「写奉献」。\n2.  有收据或转账的图，按「电脑里的照片」，再一张一张检查。\n3.  薪资、租金、水电，按「每月固定开销」。\n4.  月底按「每月报告」。\n不会填的格子，按它旁边的「？」。", {}, ""),
    ("每个星期的奉献怎样写", "每个星期的奉献怎么记|怎样记主日奉献|奉献有现金也有转账怎么办|一个星期有两场聚会", "按首页的「写奉献」，把数目写进每一种，再按「存起来」。\n现金写在「普通奉献（现金）」，转账和扫码写在「普通奉献（网上）」。\n报告会自动把整个月加起来。", {}, ""),
    ("奉献直接转进银行", "奉献直接转进银行怎么记|扫码奉献怎样写|duitnow 奉献|会友网上转账奉献", "写在「普通奉献（网上）」。是什一奉献的话，写在「什一奉献」。\n有转账的截图，直接读进来最快。\n钱已经在银行里，不用再写存款。", {"type": "in", "cat": "普通奉献（网上）", "pay": "网上转账"}, ""),
    ("现在还有多少钱", "现在还有多少钱|petty cash 剩多少钱|怎样看剩下多少|教会有多少钱", "在「首页」下面就看得到：教会账现在还有多少，每一本 Petty Cash 还有多少。红色表示已经用过头了，要加钱。", {}, "首页"),
    ("找以前的账", "怎样找以前的账|找一笔账|搜索|上个月买的东西在哪里看", "按「账本」，先选哪一本，再用箭头选月份。\n在「找」那一格打店名、数目或写过的字，全部月份都会找。", {}, "账本"),
    ("一个活动用了多少钱", "周年庆用了多少钱|圣诞节总共用了多少|一个活动的收入和支出|活动报告怎样做", "写每一笔的时候，在「写清楚」写活动的名字，例如「圣诞节装饰」。\n以后在「账本」的「找」打「圣诞」，下面就会加好收入和支出。", {}, "账本"),
    ("红色的数目", "红色的数目是什么意思|为什么是负数|不敷是什么意思|petty cash 是红色的", "红色是负数。\n「*不敷」表示这个月用掉的比收到的多，用了以前存下来的钱。\n账本剩下的是红色，表示有人先付了钱，还没有拿钱给那本 Petty Cash。", {}, ""),
    ("说话和 AI", "怎样跟你说话|ai 怎么用|怎样用说的|麦克风怎样用|可以讲话吗|要不要钱|声音怎样开|怎样不要念出来", "按上面的「跟我说话」，慢慢说就可以。第一次要先下载声音和 AI，全部免费，不用钥匙。\n装好以后不用网络，说的话也不会传出去。\n不想听我念，按小帮手右上角的「会念出来」就会停。", {}, "设置"),
    ("收据要留多久", "收据要留多久|收据可以丢掉吗|旧的收据怎么处理", "一般要留七年。总会或审核账目的人可能有自己的规定，请问一问。\n把真正的收据按月份放进信封，写上月份。收据的字会褪色，程序里存的照片可以帮忙看。", {}, ""),
    ("今年用了多少", "怎样做预算|明年预算|今年用了多少|全年的报告", "按「每月报告」，再按「做成 Excel」。\n「全年收支」是每个月的收入和支出，「钱用在哪里」是每一大类占多少。", {}, "每月报告"),
]
FIELD_ASK = {
    "type": "收入还是支出|怎样分收入和支出|支出是什么意思|收入是什么意思", "date": "日期写哪一天|写今天的日期还是收据的日期|没有日期怎么办|日期要怎样写",
    "amount": "多少钱写哪个数目|cash 和 total 写哪一个|要写找钱吗|rounding 是什么|金额写哪一个|jumlah 是什么", "party": "付给谁写什么|写店名吗|店名在哪里|收款人写谁",
    "what": "写清楚写什么|内容要怎样写|要把每一样都写出来吗", "cat": "怎样选做什么用的|放哪个类别|不知道选哪一个|选哪一个用途", "fund": "哪一本账选哪个|账本选哪个|教会账和 petty cash 有什么不同|用哪一本",
    "pay": "怎样付钱选哪个|付款方式是什么|tng 是哪一种", "ref": "收据号码在哪里|收据号码是哪一个|没有收据号码怎么办", "note": "备注写什么|备注要填吗",
}

# 繁体字也看得懂
_TRAD = str.maketrans("丟並乾佈佔併來侷俬個們傘備傢傳債償兌兒內兩冊凈別刪剋剛劑動務區厠員問喪喫單嗎噹嚮園圖團執報場塗墊墻壓壞夠夥夾奬婦學實審寫寶對層師帶幣幫幹幾廁廚廠廢廳張彆彔後從復愛慶憶應懷戶捨掃換撥擊擔據擴攝敎數於昇時"
                       "曏書會東査條業榦構樂樓樣樹機橫檔檢檯櫥欄歡歸殺氣汙沒淨減湊準滅滌滿漿潔濟瀏災為無煙燈燒營燭爐爲牆獎獻現環產産當發皁盃盤眞眾睏確碼磚礦禮稅種稱積窮筆箇節簡簽簾籃籠籤糧糰約紅紙級細絃組結絡給統經綫維網綵線"
                       "編縫縮縴總織繩繳繼續纔纖罰羣義翫聖聯脩腦膠臺與舊舘菸葉葯蒐蓋藥蘋蘭號蝦蟲蟻蠟衆衕衛裏補裝裡製複褲襪覈見規視覽訂計記訪設訴註証詩話該認誕誤說説誰課調請講謝證議讀變讓讚豬貝負財貧貨責買貸費貼資賣賬購贊車載"
                       "輸轉辦迴這連週進遊過遞適遲選遺還邊郵醣醫醬釘針釦鈅銀銅銖銷鋁鋼錄錘錢錯録錶鍋鍼鎖鎚鏈鐵鑰長門閉開間閤闇關陞陳隊險隻雙雜雞難雲電鞦響頁頂項預頭題額顏顔類風颱飛飯飲飾餅養餘館餬馬驟體髮魚鮮鴨鵝鷄鹽麥麪麫麵"
                       "麼麽黃點齣龍係儀劇勞厤參噴國塊壺嬰專屬帳戲揚摺攤曆曉標櫃權歷殘殯氈決沖湯溝溼濕熱狀獨畢畫畵療癥禱籌綿縣繫纍羅習聞聲職腎腳臨舉蔘薦處衝親覺詞詳誌譜譯貴賀賓賠賽軍軟較輛輪運遙釐鈡鍵鍾鐘閱閲闆陸隨隱靈領顯驗齡",
                       "丢并干布占并来局私个们伞备家传债偿兑儿内两册净别删克刚剂动务区厕员问丧吃单吗当向园图团执报场涂垫墙压坏够伙夹奖妇学实审写宝对层师带币帮干几厕厨厂废厅张别录后从复爱庆忆应怀户舍扫换拨击担据扩摄教数于升时"
                       "向书会东查条业干构乐楼样树机横档检台橱栏欢归杀气污没净减凑准灭涤满浆洁济浏灾为无烟灯烧营烛炉为墙奖献现环产产当发皂杯盘真众困确码砖矿礼税种称积穷笔个节简签帘篮笼签粮团约红纸级细弦组结络给统经线维网彩线"
                       "编缝缩纤总织绳缴继续才纤罚群义玩圣联修脑胶台与旧馆烟叶药搜盖药苹兰号虾虫蚁蜡众同卫里补装里制复裤袜核见规视览订计记访设诉注证诗话该认诞误说说谁课调请讲谢证议读变让赞猪贝负财贫货责买贷费贴资卖账购赞车载"
                       "输转办回这连周进游过递适迟选遗还边邮糖医酱钉针扣钥银铜铢销铝钢录锤钱错录表锅针锁锤链铁钥长门闭开间合暗关升陈队险只双杂鸡难云电秋响页顶项预头题额颜颜类风台飞饭饮饰饼养余馆糊马骤体发鱼鲜鸭鹅鸡盐麦面面面"
                       "么么黄点出龙系仪剧劳历参喷国块壶婴专属帐戏扬折摊历晓标柜权历残殡毡决冲汤沟湿湿热状独毕画画疗症祷筹绵县系累罗习闻声职肾脚临举参荐处冲亲觉词详志谱译贵贺宾赔赛军软较辆轮运遥厘钟键钟钟阅阅板陆随隐灵领显验龄")
_SAME = [(r"怎么样|怎么|怎样|怎麽|如何|要怎|点样", "怎"), (r"什么|甚么|啥|哪些", "何"), (r"丢了|遗失|弄丢|丢掉|找不到", "不见"), (r"修改|更改|改正|更正|改回", "改"), (r"删除|删掉|删了", "删"),
         (r"找回|恢复|救回|还原|拿回", "救回"), (r"月尾|月末", "月底"), (r"单子|单据|账单|发票|invoice|receipt|resit|bill", "收据"), (r"电邮|email", "电邮"), (r"弟兄姐妹|弟兄|姐妹|姊妹|会友|同工", "会友"),
         (r"归类|分类|类型|种类", "类别"), (r"哪里|哪儿|那里|哪一个|哪个|哪一种|哪种", "哪"), (r"bank in", "bankin"), (r"petty cash", "pettycash"), (r"fixed deposit", "fixeddeposit"), (r"touch n go|touch 'n go", "touchngo"), (r"bank charges?", "bankcharge"), (r"faith promise", "faithpromise"), (r"road tax", "roadtax")]
_DROP = set("的了吗呢啊吧嘛我你您他她它们要是有在和跟与也都就还请问一下这那个笔张想把会可以能呀哦啦")


# 看到这种说法，就知道是在问哪一题（由上到下，先对到的先算）
_SAY = [(r"^(怎|如何).{0,3}(写|记|填|送|收|算)(主日|每个星期|星期)?的?奉献$|^(主日|每个星期|星期)?的?奉献.{0,3}怎.{0,3}(写|记|填)$", "每个星期的奉献怎样写"),
        (r"(收据|单).{0,8}(留|保留|保存|收).{0,4}(多久|几年)|(收据|单).{0,4}(可以|能).{0,3}丢|(可以|能).{0,3}丢.{0,4}(收据|单)", "收据要留多久"),
        (r"(商家|店名|收款人).{0,10}(没有|看不懂|写|填|是)|写店名", "party"),
        (r"(选|哪|什么|不知道).{0,6}(账本|本账|本帐)|(账本|哪一?本).{0,6}(选|哪|什么|意思|不同)", "fund"),
        (r"(付款单|voucher|付款凭单)", "付款单怎样做"),
        (r"(转账|电子钱包|tng|duitnow|grab|boost|shopee|网上银行).{0,8}(图|截图|照片|screenshot|收据)|截图", "读转账的图"),
        (r"(给|加|放|拿|补|进).{0,8}petty ?cash|petty ?cash.{0,8}(怎|不够|没钱|没有钱|加|拿|补|是什么|完了)|零用钱|备用金", "给 Petty Cash 的钱"),
        (r"预支|先借.{0,4}(钱|给)|借钱给|牧师.{0,4}(借|还钱|还了)", "牧师预支"),
        (r"(周年庆|圣诞|活动|特会|营会).{0,10}(用了多少|总共多少|花了多少|赚了多少)", "一个活动用了多少钱"),
        (r"(没有|找不到).{0,4}(适合|合适|我要).{0,3}(类别|项目)|(加|增加|自己|加多).{0,6}(类别|项目)|(类别|项目)(不够|太少)", "没有适合的项目"),
        (r"^(tunai|jumlah|total|cash|change|baki|rounding|subtotal|grand total).{0,6}(是|什么|哪)", "amount"),
        (r"(invoice|receipt|bill|resit|inv) ?(no|number|号码)", "ref"),
        (r"(基金|建堂|宣教).{0,8}(可以|能).{0,6}(拿|用|借)", "可以动用指定的钱吗"),
        (r"(ai|人工智能).{0,8}(怎|钥匙|连接|用|钱)|连接.{0,3}ai|(用说的|说话|讲话|麦克风|声音|喇叭).{0,6}(怎|吗|开|关|用)|怎.{0,3}(说话|讲话)", "说话和 AI"),
        (r"(收据|单).{0,6}(没有|没写|看不到).{0,3}(日期|哪一天)|没有日期", "date"),
        (r"(弄丢|丢了|遗失|不见了).{0,12}(收据|单|resit)|(没有|不见|找不到|忘记拿|没给|不给|没拿).{0,5}(收据|resit|receipt|单)(?!.{0,3}(号码|日期))|(收据|resit|单).{0,4}(不见|丢|遗失|弄湿|没有了|没拿)", "没有收据怎么办"),
        (r"(收据|单|resit).{0,14}(也有|又有|又买|还有|几种|不同的|两种|两个类别|三种)|不同的(东西|类别)", "一张收据有几种东西"),
        (r"(收据|单|里面).{0,12}(家里|自己|私人|我|别人).{0,3}(用的|要的|买的|的东西)|不是教会(的|买)", "收据里有私人的东西"),
        (r"从.{0,3}(银行|户口|atm).{0,10}(拿|提|领|出来)", "给 Petty Cash 的钱"),
        (r"(存|放).{0,4}(进|去|入)?.{0,3}(银行|户口|cimb|maybank|public bank|rhb|hlb|hong leong|ambank|bsn)|(银行|cimb|maybank|public bank|rhb|hlb|hong leong|ambank|bsn).{0,3}(存|bank)", "把钱存进银行"),
        (r"写买了(什么|哪些)|每一样都(写|要)|写多详细", "what"),
        (r"收据号码|单号|两个号码|哪个号码", "ref"),
        (r"找回的钱|找回多少|找钱|找零|给了一百|付了.{1,3}找|\bchange\b|\bbaki\b|\brounding\b", "amount"),
        (r"(可以|能|能不能).{0,4}(拿|用|动|借).{0,8}(基金|建堂|宣教).{0,8}(付|买|给|还|用)", "可以动用指定的钱吗"),
        (r"定期|\bfd\b|fixed ?deposit", "放定期存款 FD"),
        (r"(先垫|垫钱|垫了|代付|报销|claim|先帮.{0,5}(付|买)|自己先付|(用|拿).{0,3}自己的钱|先付了?.{0,8}(还|教会))", "别人先帮教会付钱"),
        (r"退(钱|款|货|回.{0,6}(钱|块|元)|押金)|refund|(多付|多收|收多|买贵|算错|收错).{0,14}(还|退)|还回来", "退钱"),
        (r"订金|定金|deposit(?! slip)|头期|先付一半|先给一半|余款", "付订金"),
        (r"(月底|下个月|下星期|迟点|以后).{0,3}(才|再)(付|给|还)|(还没|还未|未|没有).{0,2}(付|给|还)(钱|款|清|的)|欠.{0,3}(店|账|钱)", "还没付钱的账单"),
        (r"外币|美金|美元|新币|新加坡(币|元)|泰铢|人民币|港币|印尼盾|外国钱|外国的钱|\busd\b|\bsgd\b", "外币"),
        (r"跳票|退票|支票.{0,4}(不过|退)", "支票退票"),
        (r"(不小心|错).{0,5}删|删.{0,6}(错|拿回|找回|救回|回来|怎|如何)", "删错了怎样救回"),
        (r"(写|记|打|按|选|填)错|改(金额|日期|类别|账|数目|名)|怎.{0,3}(改|修改)", "写错了怎样改"),
        (r"(程序|电脑|它|你)?读(错|不到|不对)|看不清|模糊|手写", "照片看不清或读错"),
        (r"休息|明天(再|才|继续)|等下(再|回来|才)|迟(点|些)(再|才)|改天再|做到一半|写到一半|还没(写|做|填)完|去(煮饭|睡觉|忙)|累了|上次.{0,6}(写|没写完|没做完|做到)", "做到一半要休息"),
        (r"对不上|对不到|账不平|不(一样|平|对).{0,6}(银行|月结单)|银行.{0,10}(不一样|不同|少|多|不对)|少了.{0,3}钱|差了|(现金|钱|数目).{0,6}(多了|少了|不够|不对)", "剩下的钱跟银行不一样"),
        (r"开始结存|旧账|原有的钱|(以前|去年|2024|2025).{0,3}的账|原本.{0,3}有.{0,3}钱", "以前的账在哪里"),
        (r"(没有|没|不想|不要|忘记).{0,3}(写|留)?.{0,2}名字|不知道.{0,3}谁|匿名|无名", "不知道奉献者是谁"),
        (r"(指定|说明|说|写明).{0,8}(给|用|为|是).{0,4}(建堂|宣教|差传|某)|指定(用途|奉献)", "指定用途的奉献"),
        (r"(还|借出|借了|借钱).{0,3}(教会的钱|给(会友|弟兄|姐妹|别人|人))|(会友|弟兄|姐妹|别人).{0,3}(借了?教会|向教会借)", "牧师预支"),
        (r"(送|捐)(了|来|给)?.{0,3}(一|两|三|四|五|几|十)?(台|架|个|张|套|部|辆|箱|把|本|包)|实物|(有人|会友|弟兄|姐妹|公司).{0,3}送(?!去).{0,8}(教会|来)", "有人送东西给教会"),
        (r"(去年|上个月|前几个月|两个月前|几个月前|旧|迟|过期).{0,8}(收据|单|账).{0,10}(现在|今年|才|怎|如何|可以|吗)|漏记", "迟来的收据"),
        (r"重复|记两次|记了两次|两次一样", "会不会记两次"),
        (r"免税|扣税|报税|开收据|给.{0,3}收据.{0,3}(吗|给)?$", "开收据给奉献者"),
        (r"(手机|whatsapp|电话).{0,12}(照片|拍|传|放进|图)", "手机照片怎样传到电脑"),
        (r"(怎|如何|不会|要|不到).{0,4}(打印|列印|印|print)(?!机)|(打印|print).{0,4}(报告|不到|出来)", "怎样打印报告"),
        (r"备份|usb|u ?盘|电脑.{0,5}(坏|中毒|不见|死机|重装)", "怎样备份"),
        (r"换.{0,2}电脑|新电脑.{0,4}(怎|用)|两台电脑|另一台电脑", "换电脑"),
        (r"(点|数|算)(算)?奉献|数钱", "怎样点算奉献"),
        (r"(谁|别人|人家|其他人).{0,6}(看到|看得到|知道)|保密|隐私|传给别人", "谁看得到这些账"),
        (r"不会用|第一次用|从哪里开始|怎么开始|教我用|怎么用|怎样用", "从哪里开始"),
        (r"(直接|网上|扫码|duitnow|qr).{0,8}(奉献|进户口|进银行|到.{0,4}户口)|转账(的)?奉献", "奉献直接转进银行"),
        (r"(还有|剩下?|现在有|户口有|户口里有|总共有).{0,3}多少钱|剩(下)?多少", "现在还有多少钱"),
        (r"(看|找|查).{0,6}(以前|上个月|月份|之前|去年).{0,8}(账|买|记|东西)|(以前|上个月|去年).{0,8}(哪里|找|看)", "找以前的账"),
        (r"红色|负数|红字", "红色的数目"),
        (r"(报告|月结|月底|月尾).{0,8}(怎|做|交|给|出)|(怎|做|交).{0,6}(报告|月结)|月底|月尾", "月底要做什么"),
        (r"付款方式", "pay"), (r"备注", "note"), (r"店名|商家|收款人", "party")]
_OTHER = r"天气|下雨|几点|股票|新闻|怎.{0,3}煮|食谱|笑话|头痛|头疼|脚痛|脚很痛|生病怎么|吃药|看医生好|唱歌|(帮|替)我.{0,3}写.{0,6}(信|诗|文章|讲章|祷告|报告)|翻译|好吃|推荐|电视剧|选举|足球"


# 整句用英文或马来文问的时候，先换成中文的说法（长的先换）
_WORDS = """没有收据=no receipt|lost receipt|receipt lost|lost the receipt|lost my receipt|without receipt|tiada resit|hilang resit
收据号码=receipt no|receipt number|invoice no|invoice number|bill no
存进银行=bank in|deposit to bank|deposit into bank|put in bank|put into bank|masuk bank
手续费=bank charges?|bank fees?|service charge
每月报告=monthly report|month end|report|reports|laporan
门牌税=assessment tax|assessment|cukai pintu
路税=road tax|cukai jalan
特约讲员=guest speaker|preacher|speaker
音响=sound system|speakers|amplifier|audio
主日学=sunday school
主日奉献=sunday offering|offerings?|collection|persembahan
什一奉献=tithes?|persepuluhan
水费=water bill|bil air
电费=electricity bill|electric bill|electricity|electric|bil elektrik|elektrik
电话费=phone bill|telephone bill|telephone|phone
上网费=internet bill|internet|broadband
付款方式=payment method|how paid
店名=shop name|vendor|supplier|store name
不知道怎样填=what (should|do|to) (i )?(put|write|fill)|how to fill|dont know what to put
做到一半要休息=save halfway|continue later|continue tomorrow|rest first|take a break|rest
写错了怎样改=wrong|mistakes?|correct|edit|change|amend|salah
删错了怎样救回=deleted?|undelete|restore|undo|recover|padam
怎样打印报告=print report|printing the report
先垫钱=paid first|reimburse|reimbursement|claims?
退钱=refunds?|returned money
备份=back ?up
垃圾袋=garbage bags?|rubbish bags?|trash bags?
冷气=air ?cond(itioner|itioning)?|aircon
洗冷气=service air ?con(d|ditioner)?|aircon service
圣诞=christmas|xmas|krismas
复活节=easter
宣教士=missionary|missionaries
宣教=missions?|misi
牧师=pastor|reverend
薪金=salary|salaries|wages?|gaji|allowance
租金=rents?|rental|sewa
汽油=petrol|fuel|gas|minyak
停车费=parking
过路费=tolls?|tol
机票=flight|air ticket|airfare
酒店=hotel
保险=insurance|insurans|takaful
审计费=audit(or)?
律师=lawyer|legal
社团注册=registrar|ros
花=flowers?|bouquet|bunga
丧事=funeral|wreath|condolences?|jenazah
医院=hospital
探访=visit(ing|s)?|lawat|melawat
生病=sick|ill|sakit
困难=needy|poor|orphanage|welfare|miskin
蛋糕=cakes?|kek
面包=bread|buns?|roti
聚餐=lunch|dinner|breakfast|catering|buffet|potluck|jamuan|makan
食物=foods?|meals?|makanan|groceries
饮料=drinks?|beverages?|minuman|coffee|tea
点心=snacks?|refreshments?|kuih
水果=fruits?|buah
饼干=biscuits?|cookies?
文具=stationer(y|ies)|alat tulis
影印=photocop(y|ies|ying)|photostat
印刷=printing|brochures?|flyers?|bulletins?
墨水=(toner|ink|cartridge) for printer|printer (toner|ink|cartridge)|ink|toner|cartridge
打印机=printer
横幅=banners?|bunting
纸=papers?|kertas
笔=pens?|markers?
邮费=postage|stamps?|courier
圣经=bibles?|alkitab
书=books?|buku
电脑=computers?|laptops?|komputer
投影机=projectors?
桌椅=chairs?|tables?|kerusi|meja|furniture
风扇=fans?|kipas
麦克风=mic|mics|microphones?
吉他=guitars?|gitar
钢琴=piano|keyboard
圣餐=communion
修理=repairs?|repaired|repairing|fix|fixed|fixing|baiki|maintenance
灯泡=bulbs?|lamps?|lights?|lampu
水管=pipes?|plumb(er|ing)|paip|leak(ing)?
油漆=paint(ing)?
清洁=clean(ing|er)?|detergent|cuci
纸巾=tissues?|toilet paper|tisu
儿童=child(ren)?|kids?|kanak|budak
青年=youths?|teen(ager)?s?|belia
奖品=prizes?
礼物=gifts?|presents?|hadiah
捐款=donations?|donated|derma
利息=interest|dividend|faedah
贷款=loans?|pinjaman
圣诞营=camp
做什么用的=categor(y|ies)|kategori|which type
账本=funds?|tabung|which book
日期=dates?|tarikh
多少钱=amounts?|total|jumlah
写清楚=description|details?
备注=remarks?|notes?|catatan
收据=receipts?|resit|invoice|bill
奉献者=donors?|giver
打印=print|cetak
怎样=how to|how do i|how|macam mana|bagaimana
什么=what|apa
哪里=where|mana|which
买=buy|bought|buying|purchased?|beli
付=pay|paid|paying|payment|bayar
收到=receive|received|terima
给=gave|give|for|to|untuk|kepada"""
_words = []


def chinese(q):
    """用英文或马来文问的问题 → 中文的说法；有中文字的就不改"""
    if re.search(r"[\u4e00-\u9fff]", q) or not re.search(r"[a-zA-Z]{2}", q):
        return q
    if not _words:
        for line in _WORDS.split("\n"):
            zh, en = line.split("=")
            _words.extend((x, zh) for x in re.split(r"\|(?![^(]*\))", en))
        _words.sort(key=lambda x: -len(re.sub(r"\(.*?\)|\?", "", x[0])))
    t = re.sub(r"['’]", "", q.lower())
    for en, zh in _words:
        t = re.sub(r"\b(?:" + en + r")\b", f" {zh} ", t)
    zh = re.findall(r"[\u4e00-\u9fff]+|\b(?:tnb|unifi|astro|maxis|celcom|digi|kwsp|epf|socso|perkeso|eis|pcb|sst|tng|cctv|wifi|grab|ai|fd|usb|excel|whatsapp)\b", t)
    return "".join(zh) if re.search(r"[\u4e00-\u9fff]", t) else q


def simple(t):
    """小写、半角、繁体变简体"""
    return unicodedata.normalize("NFKC", str(t or "")).translate(_TRAD).lower()


def _grams(t):
    t = simple(t)
    for a, b in _SAME:
        t = re.sub(a, b, t)
    w = re.findall(r"[a-z0-9]+|[\u4e00-\u9fff]", "".join(c for c in t if c not in _DROP))
    return w + [a + b for a, b in zip(w, w[1:])]


_index = []


def _load_index():
    """把常见问题变成可以比较的字词表（只做一次）"""
    if not _index:
        docs = [(("faq", i), q) for i, f in enumerate(FAQ) for q in f[1].split("|") + [f[0]]] + [(("field", k), q) for k, v in FIELD_ASK.items() for q in v.split("|")]
        rows = [(key, q, set(_grams(q))) for key, q in docs]
        n = {}
        for _, _, g in rows:
            for x in g:
                n[x] = n.get(x, 0) + 1
        idf = {x: math.log(1 + len(rows) / c) for x, c in n.items()}
        _index.extend([rows, idf])
    return _index


def match_faq(q):
    """跟常见问题比一比，返回 [(像不像 0 至 1, 编号), ...]，最像的在前面"""
    rows, idf = _load_index()
    g = set(_grams(q))
    top = math.log(1 + len(rows))
    size = lambda s: math.sqrt(sum(idf.get(x, top) ** 2 for x in s)) or 1
    a, best = size(g), {}
    for key, _, h in rows:
        s = sum(idf[x] ** 2 for x in g & h) / (a * size(h))
        best[key] = max(best.get(key, 0), s)
    return sorted(((s, k) for k, s in best.items()), key=lambda x: -x[0])


def match_cat(q, own=()):
    """从买了什么、做什么用，猜类别。返回 [(分数, 类别, 看到的字), ...]"""
    t = simple(q)
    for a, b in _SAME[12:]:
        t = re.sub(a, b, t)
    t0, words = t, []
    for c, (_, _, ws) in GUIDE.items():
        for w in ws.split():
            strong = len(w) - len(w.lstrip("!"))
            w = w.lstrip("!")
            words.append((len(w), (1, 2.5, 4)[strong] * (0.6 + 0.4 * min(len(w), 5)), w, c))
    words += [(len(c) + 9, 9, simple(c), c) for c in own]        # 自己加的
    words += [(len(c) + 9, 9, simple(c), c) for c in GUIDE if len(c) > 2]
    score, seen, last, hits = {}, {}, t.rfind("的"), []
    for n, s, w, c in sorted(words, key=lambda x: (-x[0], -x[1])):
        at = [m.start() for m in re.finditer(r"(?<![a-z])" + re.escape(w) + r"(?![a-z])", t)] if w.isascii() else [t.find(w)] if w in t else []
        if at:
            t = t.replace(w, " " * len(w))                       # 长的词先配对，「水果」就不会当成「水」
            hits.append((at[0], s, w, c))
    front = any(x[0] < last for x in hits) and not re.search(r"[给为帮].{1,10}的", t0)
    for at, s, w, c in hits:                                     # 「打印机的墨水」是在问墨水：「的」后面的比较重要
        score[c] = score.get(c, 0) + s * (1.5 if front and at > last > 0 else 1)
        seen.setdefault(c, []).append(w)
    into = bool(re.search(r"收到|收了|收.{1,6}(费|钱)|卖|筹|奉献(来|给|的钱|收)|(有人|会友|弟兄|姐妹).{0,6}(奉献|捐)|给教会(的)?钱|进来的钱|退回来|还回来", t0))
    away = bool(re.search(r"买|付|交|花了|请|修|换|寄|送|订", t0)) and not into
    both = {"FD 拿回来", MOVE, "更正数目"}
    give = {c for t_, _, _, items in SECT for c, _, _ in items if t_ == "in"}
    for c in list(score):
        inc = c in give
        score[c] *= 1.6 if (inc and into) or (not inc and away) else 0.5 if (inc and away) or (not inc and into and c not in both) else 1

    def swap(a, b, n=0.0):
        """同一件事，换成更合适的类别"""
        if a in score or n:
            score[b], seen[b] = score.pop(a, 0) + score.get(b, 0) + n, seen.pop(a, []) + seen.get(b, [])
    home, wife = re.search(r"牧师(家|楼|屋|的家)|宿舍", t0), re.search(r"师母|员工|同工|干事", t0)
    if home:                                                     # 牧师家的水电
        for k in ("电费", "水费", "网络费", " Indah Water"):
            swap("教会" + k, "牧师楼" + k, 4) if "教会" + k in score else None
    if wife:
        for a, b in (("牧师薪资", "师母薪资"), ("牧师 Bonus", "师母 Bonus")):
            swap(a, b, 1) if a in score else None
    if re.search(r"牧师.{0,3}车", t0):                           # 牧师的车，还是福音车
        for a, b in (("福音车维修", "牧师车维修"), ("福音车保险和路税", "牧师车保险和路税")):
            swap(a, b, 3) if a in score else None
        if re.search(r"路税|保险|roadtax", t0):
            swap("牧师车维修", "牧师车保险和路税", 3)
    if re.search(r"福音车|教会的?车|面包车|牧师.{0,3}车|\bvan\b", t0):       # 说了是哪一辆车，还要看是做什么
        for look, goal in ((r"打油|汽油|油钱|添油|加油|petrol", "福音车汽油"), (r"停车|泊车|parking", "停车费"), (r"过路|toll|touch|tng", "Touch n Go")):
            if re.search(look, t0):
                for k in ("福音车维修", "牧师车维修"):
                    swap(k, goal, 6) if k in score else None
    if re.search(r"奉献", t0) and not away:
        if re.search(r"转账|网上|扫码|线上|duitnow|tng|电子钱包", t0) and "普通奉献（现金）" in score:
            swap("普通奉献（现金）", "普通奉献（网上）", 4)
        for look, goal in ((r"建堂|扩建|买地", "建堂基金"), (r"宣教|差传|短宣|爱心", "爱心奉献"), (r"感恩|感谢|生日|满月", "感恩奉献")):
            if re.search(look, t0):
                score[goal], seen[goal] = score.get(goal, 0) + 9, ["奉献"]
    if re.search(r"(给|送|付).{0,10}(爱心奉献|礼金|红包)|爱心奉献.{0,3}给(?!教会)", t0) and not re.search(r"给(我们)?教会", t0):
        score["爱心奉献和红包"], seen["爱心奉献和红包"] = score.get("爱心奉献和红包", 0) + 9, ["爱心奉献"]
    if re.search(r"银行.{0,8}(收|扣).{0,8}(费|块|元|钱)|银行.{0,6}服务费", t0):
        score["银行收费"], seen["银行收费"] = score.get("银行收费", 0) + 6, ["银行扣钱"]
    if re.search(r"(外面|外人|别人|人家|其他教会|别的教会|有人|公司).{0,6}(借|租).{0,8}(礼堂|课室|教会|场地|厨房)", t0):
        score["其他收入"], seen["其他收入"] = score.get("其他收入", 0) + 8, ["别人租用"]
    m = re.search(r"(给|加|补).{0,6}(教会|牧师|青少年|闪亮星)?.{0,3}pettycash", t0)
    if m:
        c = f"给{m[2] or '教会'} Petty Cash"
        score[c], seen[c] = score.get(c, 0) + 12, ["petty cash"]
    return sorted(((s, c, seen[c]) for c, s in score.items()), key=lambda x: -x[0])


def cat_type(book, cat):
    return "in" if book.info(cat)[0] == "in" and cat != MOVE else "out"


def say_cat(book, cat, why=""):
    """说明一个类别，并给出可以填的格子"""
    when, what, _ = guide_of(book, cat)
    t, head = cat_type(book, cat), book.info(cat)[1]
    fill = {"cat": cat}
    if cat != MOVE:
        fill["type"] = t
    if cat in book.topups() or cat in USUAL or head == LOW:
        fill["fund"] = MAIN
    text = f"选「{cat}」。\n{when}"
    if cat != MOVE:
        text += f"\n上面选「{'收入' if t == 'in' else '支出'}」。" + (f"「写清楚」例如写「{what}」。" if what else "")
    return text, fill


def walk(book, r):
    """看着这一笔，一格一格地说要怎样填"""
    L, fill = [], {}
    inc = r["type"] == "in"
    L.append("收到的钱，选「收入」。" if inc else "教会付钱出去，选「支出」。")
    L.append(f"多少钱：{rm(r['amount'])}，看是不是「Total」那个数目。" if r["amount"] is not None else "多少钱：写「Total」或「总计」旁边的数目，不是给了多少现金。")
    L.append(f"哪一天：{show_date(r['date'])}，跟照片对一对。" if r["date"] else "哪一天：照收据写，例如 22/12/2026。")
    known = " ".join([r["what"], r["note"], r["party"], "" if inc else (r.get("text") or "")])
    got = [x for x in match_cat(known, book.get("cats_" + r["type"], [])) if x[1] in book.cats(r["type"], r["fund"] or MAIN)]
    now = r["cat"]
    if got and got[0][0] >= 1.8 and got[0][1] != now and (not now or now.startswith("其他") or got[0][0] >= 4):
        c = got[0][1]
        fill = {"cat": c}
        L.append(f"做什么用的：我看到「{'、'.join(got[0][2][:2])}」，建议选「{c}」。{guide_of(book, c)[0]}")
        now = c
    elif not now or now.startswith("其他"):
        L.append("做什么用的：我还不知道，要看这笔钱用来做什么。请在下面告诉我，例如「" + ("弟兄姐妹转账给的感恩奉献" if inc else "买蛋糕，庆祝生日") + "」。")
    else:
        L.append(f"做什么用的：现在是「{now}」。{guide_of(book, now)[0]}")
    if not r["what"]:
        eg = guide_of(book, now)[1] if now and not now.startswith("其他") else "FD 利息" if inc else "圣诞节装饰"
        L.append(f"写清楚：写是什么，例如「{eg}」。" if eg else "写清楚：可以不写。")
    L.append(f"哪一本账：从银行付的选「{MAIN}」，用小笔现金付的选那一本 Petty Cash。" if not inc else f"哪一本账：通常是「{MAIN}」。")
    L.append("名字、怎样付钱、号码和备注，不知道就留空。")
    return {"text": "\n".join(L), "fill": fill}


def field_answer(book, key, r=None):
    k = "party_in" if key == "party" and r and r["type"] == "in" else key
    title, text = FIELD_HELP[k]
    out = {"text": text, "fill": {}}
    if key == "cat" and r:
        now = r["cat"]
        if now:
            out["text"] += f"\n现在选的是「{now}」：{guide_of(book, now)[0]}"
        w = walk(book, r)
        if w["fill"]:
            c = w["fill"]["cat"]
            out["text"] += f"\n我看这一笔，比较像「{c}」：{guide_of(book, c)[0]}"
            out["fill"] = w["fill"]
    return out


_ASK_WORDS = r"怎|哪|吗|呢|什么|几时|如何|要不要|可以|可不可以|能不能|对不对|是不是|算不算"
_PAY_WORDS = [("现金", r"付?现金|付现|\bcash\b"), ("网上转账", r"网上转账|银行转账|转账|\b(online )?transfer\b"), ("支票", r"开?支票|\bcheque\b"),
         ("电子钱包", r"扫码|二维码|电子钱包|\btng\b|duitnow|touch ?n ?go( ewallet)?"), ("银行卡", r"刷卡|信用卡|银行卡|\b(debit|credit) card\b")]


def cn_digits(t):
    """三百五十块 → 350块，昨天说的数目才读得到"""
    def one(m):
        n = part = 0
        for c in m[0]:
            if c in "十百千":
                part += (n or 1) * {"十": 10, "百": 100, "千": 1000}[c]
                n = 0
            elif c == "万":
                part, n = (part + n) * 10000, 0
            else:
                n = "零一二三四五六七八九".find(c.replace("两", "二"))
        if n and re.search(r"[百千万][一二两三四五六七八九]$", m[0]):       # 两百五 = 250
            n *= {"百": 10, "千": 100, "万": 1000}[m[0][-2]]
        return str(part + n)
    return re.sub(r"[零一二两三四五六七八九十百千万]+(?=\s*(?:块|元|令吉|马币))", one, t)


def pick_up(q, cat="", today=None):
    """从一句话里找出日期、金额、付款方式和内容，例如「昨天在新发五金买灯泡 35.90，付现金」"""
    raw, today, out = cn_digits(unicodedata.normalize("NFKC", q)), today or dt.date.today(), {}
    full = t = raw.translate(_TRAD)
    back = lambda s: raw[full.find(s):][:len(s)] if s in full else s         # 她写繁体，就照样写繁体
    cut = lambda pat, s: re.sub(pat, " ", s, count=1, flags=re.I)
    for w, n in (("大前天", 3), ("前天", 2), ("昨天", 1), ("昨晚", 1), ("今天", 0), ("今早", 0)):
        if w in t:
            out["date"], t = (today - dt.timedelta(days=n)).isoformat(), cut(w, t)
            break
    else:
        m = re.search(r"(?<![\d.])(\d{1,2})月(\d{1,2})[日号]?|(?<![\d.])(\d{1,2})/(\d{1,2})(/\d{2,4})?(?![\d/])", t)
        if m:
            try:
                out["date"], t = to_date(f"{m[2]}/{m[1]}" if m[1] else m[0], today), t.replace(m[0], " ")
            except ValueError:
                pass
    pays, num = "|".join(p for _, p in _PAY_WORDS), r"\d{1,3}(?:,\d{3})+(?:\.\d{1,2})?|\d+(?:\.\d{1,2})?"
    m = (re.search(rf"\brm\s*({num})", t, re.I) or re.search(rf"({num})\s*(?:块钱|块|元|马币|令吉|零吉|rm\b|ringgit)\s*(半|[一二两三四五六七八九]|\d(?!\d))?(?:毛|角)?", t, re.I)
         or re.search(r"(?<![\d.])(\d[\d,]*\.\d{2})(?![\d.])", t) or re.search(rf"\s(\d{{2,6}})(?=\s*(?:$|[，,。？?！!]|{pays}))", t, re.I))
    if m:
        out["amount"] = to_sen(m[1]) + (50 if m.re.groups > 1 and m[2] == "半" else "零一二三四五六七八九".find(m[2].replace("两", "二")) * 10 if m.re.groups > 1 and m[2] and m[2] in "一二两三四五六七八九" else int(m[2]) * 10 if m.re.groups > 1 and m[2] and m[2].isdigit() else 0)
        t = t.replace(m[0], " ")
        for name, pat in _PAY_WORDS:
            if re.search(pat, t, re.I):
                out["pay"], t = name, cut(pat, t)
                break
    m = re.search(r"(?:在|去|到|跟|向)([\u4e00-\u9fffA-Za-z&' ]{2,14}?)(?=买|订|换|修理|打油|印|付)", t)
    if m and not re.search(r"教会|礼堂|外面|网上|这里|那里|家里|附近|去|给|帮|替|了|的", m[1]):
        out["party"], t = back(m[1].strip()), t.replace(m[0], " ")
    who = r"(?:牧师|传道|弟兄|姐妹|师傅|老师|干事|执事|长老|先生|小姐|太太|夫妇|公司)"
    m = re.search(rf"[\u4e00-\u9fff]{{1,3}}{who}", t) if cat in ("牧师薪资", "师母薪资", "爱心奉献和红包", "其他活动") else re.search(rf"收到?了?([\u4e00-\u9fff]{{1,6}}?{who})(?=的|给)", t)
    if m:
        out["party"] = back(re.sub(r"^.*(给|付|交|请|是|的|讲员|收到|收)(?=.)", "", m[0]))
    for part in re.split(r"[，,。；;！!？?\n]+", t):         # 剩下的话当作「写清楚」，问问题的那一句不要
        part = re.sub(r"(应该|要|该|是|这笔|这个)*(放|记|写|算|归|选|属于|填)?(在|进|去|到)?(哪|怎|什么|如何|可以|吗).*$", "", part)
        part = re.sub(r"^\s*(我们|我|教会|请问|就|然后|一共|总共|共|花了|用了|付了?|用)+(?=\s|$|买|付|给|订|修|换|印|请)", "", part)
        part = re.sub(r"\s*(一共|总共|共|花了|用了|付了|付|用)+$", "", re.sub(r"\s+", " ", part).strip()).strip()
        part = re.sub(r"^(买|付|给|交|订|修|换|印|请)了", r"\1", back(part))
        if 2 <= len(part) <= 30 and re.search(r"[\u4e00-\u9fff]{2}", part) and not re.search(_ASK_WORDS, part):
            out["what"] = part
            break
    if out.get("what") and out.get("what") == out.get("party"):
        out.pop("what")
    return out


def ask_local(book, q, r=None):
    """内置的回答。返回 {"text", "fill", "go", "more", "sure"}"""
    said, q = q, chinese(q)
    s = simple(q).strip(" 。？?！!，,.")
    if not s:
        return {"text": "请打字问我，例如：买了花去探访住院的会友，放哪里？", "fill": {}, "sure": True}
    if re.fullmatch(r"(谢谢|多谢|感谢|感恩|terima kasih|thanks?|thank you|tq|好的?|ok|明白了?|知道了)[你您啊啦了!！ ]*", s):
        return {"text": "不客气。还有不会填的，随时问我。", "fill": {}, "sure": True}
    if re.fullmatch(r"(你好|您好|hi|hello|早安?|午安|晚安|平安)[啊!！ ]*", s):
        return {"text": "你好。告诉我买了什么、用来做什么，我告诉你放哪里。", "fill": {}, "sure": True}
    lost = re.fullmatch(r"(我)?(不会|不懂|不知道|不晓得|不清楚)(要)?(怎样|怎么|怎|如何)?(填|写|记|做)?(什么)?(啊|了|呀)?|(这|那)(一)?(张|笔|个)?(收据|单|账)?.{0,2}(怎|如何|要).{0,3}(填|写|记)", s)
    if r and lost:
        return dict(walk(book, r), sure=True)
    if lost:
        return {"text": "没关系，慢慢来。先告诉我：买了什么，用来做什么？\n例如「买了蛋糕，给主日学庆祝生日」。收到钱的话，就说是谁给的，例如「会友给的感恩奉献」。", "fill": {}, "sure": True, "more": ["从哪里开始", "怎样选做什么用的", "月底要做什么"]}
    if r and re.search(r"(这|這)?(一)?(张|張|笔|筆|个|個)?(收据|單|单|账|帳)?.{0,3}(怎|如何|要).{0,3}(填|写|寫|记|記)$", s) and not match_cat(s):
        return dict(walk(book, r), sure=True)
    faq, cats = match_faq(q), match_cat(q, book.get("cats_in", []) + book.get("cats_out", []))
    c = cats[0][0] if cats else 0
    if re.search(_OTHER, s) and c < 5:
        return {"text": "我只会帮忙记教会的账，这一题我帮不上忙。", "fill": {}, "sure": False, "more": ["从哪里开始", "怎样选做什么用的", "月底要做什么"]}
    names = {x[0]: i for i, x in enumerate(FAQ)}
    for pat, goal in _SAY:
        if re.search(pat, s):
            faq.insert(0, (0.9, ("field", goal) if goal in FIELD_HELP else ("faq", names[goal])))
            break
    f, (fk, fi) = faq[0]
    asks = bool(re.search(r"放哪|放在哪|哪个类|哪一类|哪类|什么类|何类|类别|归类|算什么|算哪|属于|记在|写在哪|选哪|选什么|怎.{0,2}(记|写|放|选|算)|哪里", s))
    spent = bool(re.search(r"买|付|交|花了|给|收到|请|送|修|换|租|印|订|捐|\d ?(块|元|rm)|rm ?\d", s))

    def facts(cat):
        got = pick_up(said, cat)                        # 照片上读到的、自己写好的，不去改
        return {k: x for k, x in got.items() if not (r and r.get(k) and (k == "what" or r.get("photo")))}

    # 问类别：看到明显的用途字，而且不是在问别的事
    if c >= 1.4 and (f < 0.5 or (c >= 5 and f < 0.72)) and (asks or spent or f < 0.3 or c >= 3.5 or len(s) <= 8):
        text, fill = say_cat(book, cats[0][1])
        fill.update(facts(cats[0][1]))
        if fill.get("what"):
            text = text.replace(f"「写清楚」例如写「{guide_of(book, cats[0][1])[1]}」。", "")
        two = [x for x in cats[1:3] if x[0] >= 0.55 * c and x[1] != cats[0][1]]
        if two:
            text += "\n\n" + "\n".join(f"如果是「{x[1]}」的事（{guide_of(book, x[1])[0].rstrip('。')}），就选那个。" for x in two[:1])
        return {"text": text, "fill": fill, "sure": True}
    if f >= 0.3:
        if fk == "field":
            return dict(field_answer(book, fi, r), sure=True)
        x = FAQ[fi]
        fill = dict(x[3])
        if fill.get("cat"):
            fill["fund"] = MAIN
        return {"text": x[2], "fill": fill, "go": x[4], "sure": True}
    if asks or spent or len(s) <= 6:
        if c >= 1:
            text, fill = say_cat(book, cats[0][1])
            fill.update(facts(cats[0][1]))
            return {"text": "我不太确定，可能是这样：\n" + text, "fill": fill, "sure": False, "more": _more(faq)}
        if not (asks or spent):
            return {"text": "这一题我不会回答。看看是不是想问下面这些？", "fill": {}, "sure": False, "more": _more(faq)}
        return {"text": "我还不知道是什么用途。请告诉我：买了什么，用来做什么？\n例如：买了蛋糕，给主日学庆祝生日。", "fill": {}, "sure": False, "more": _more(faq)}
    return {"text": "这一题我不会回答。看看是不是想问下面这些？", "fill": {}, "sure": False, "more": _more(faq)}


def _more(faq):
    """不确定的时候，列出几个比较像的问题"""
    out = [FAQ[k[1]][0] if k[0] == "faq" else FIELD_ASK[k[1]].split("|")[0] for s, k in faq[:3] if s > 0.08]
    return out or ["从哪里开始", "怎样选做什么用的", "月底要做什么"]


# ════════════════════════════════════════════════════════════════
# 七、会聊天的 AI：在这台电脑里面跑，不用钱、不用钥匙，装好以后也不用网络
# ════════════════════════════════════════════════════════════════
GIT = "https://github.com/ggml-org/llama.cpp/releases/download/b12328/llama-b12328-bin-"
ENGINES = {"win": (GIT + "win-cpu-x64.zip", "6a9cfb6f06f9638c7d74a3f35af8c7b27f96f8c1393e6a5874731b208b21244f"),
           "mac": (GIT + "macos-arm64.tar.gz", "9bc8f7e445057667662dcff3a58744527e8f9126154f78b11a21c6ebb160fc66"),
           "linux": (GIT + "ubuntu-x64.tar.gz", "96cbced54f9adc53e11b5165bcc05717c9185155953aee7eeece2af981f74255")}
HUB = "https://huggingface.co/unsloth/{0}-GGUF/resolve/main/{0}-Q4_K_M.gguf"
HUB2 = "https://modelscope.cn/models/unsloth/{0}-GGUF/resolve/master/{0}-Q4_K_M.gguf"      # 第一个下载不到，就去这里拿；内容要一样才会用
BRAINS = {"big": ("Qwen3.5-2B", "aaf42c8b7c3cab2bf3d69c355048d4a0ee9973d48f16c731c0520ee914699223", 1280),          # 聪明一点，记忆体要够
          "small": ("Qwen3.5-0.8B", "bd258782e35f7f458f8aced1adc053e6e92e89bc735ba3be89d38a06121dc517", 533)}      # 旧一点的电脑用


def big_dir():
    """AI 和声音的大文件放这里，不跟账本放在一起，备份的时候不用复制"""
    if os.name == "nt":
        for k in ("LOCALAPPDATA", "ProgramData", "PUBLIC"):                 # 路径有中文的话，有些组件会打不开
            d = os.environ.get(k, "")
            if d and d.isascii():
                return Path(d) / "church_accounts"
    return Path.home() / ".church_accounts"


def memory():
    """（全部, 还空着的）记忆体，单位 MB"""
    try:
        if os.name == "nt":
            import ctypes

            class M(ctypes.Structure):
                _fields_ = [("a", ctypes.c_ulong), ("b", ctypes.c_ulong), *((c, ctypes.c_ulonglong) for c in "cdefghi")]
            m = M()
            m.a = ctypes.sizeof(m)
            ctypes.windll.kernel32.GlobalMemoryStatusEx(ctypes.byref(m))
            return m.c >> 20, m.d >> 20
        page = os.sysconf("SC_PAGE_SIZE")
        all_ = os.sysconf("SC_PHYS_PAGES") * page >> 20
        try:
            return all_, next(int(x.split()[1]) >> 10 for x in open("/proc/meminfo") if x.startswith("MemAvailable"))
        except (OSError, StopIteration):
            return all_, all_ // 2
    except Exception:
        return 8000, 4000


def my_kind():
    """这台电脑可以用哪一种引擎；不行就是空白"""
    m = platform.machine().lower()
    if os.name == "nt" and m in ("amd64", "x86_64") and struct.calcsize("P") == 8:
        return "win"
    return "mac" if sys.platform == "darwin" and m == "arm64" else "linux" if sys.platform.startswith("linux") and m == "x86_64" else ""


def brain():
    """用大的还是小的 AI，看电脑有多少记忆体。不够就不用"""
    a = memory()[0]
    return "big" if a >= 7000 else "small" if a >= 3500 else ""


def brain_file(k=None):
    k = k or next((x for x in ("big", "small") if (big_dir() / (BRAINS[x][0] + ".gguf")).exists()), brain() or "small")
    return big_dir() / (BRAINS[k][0] + ".gguf")


def engine_file():
    d = big_dir() / "engine"
    n = "llama-server.exe" if os.name == "nt" else "llama-server"
    return next((p for p in d.rglob(n)), d / n) if d.is_dir() else d / n


def brain_ready():
    return engine_file().exists() and brain_file().exists()


class Halt(Exception):
    """她按了停"""


def safe_net():
    """下载用的安全设定。有些电脑的 Python 找不到证书，就用 certifi 那一份"""
    out: list = [ssl.create_default_context()]
    try:
        import certifi
        out.append(ssl.create_default_context(cafile=certifi.where()))
    except Exception:
        pass
    return out


def fetch(urls, to, sha, tell, halted):
    """下载一个大文件。断了会接着下载；下载完要跟原本的指纹一样，才算数"""
    to = Path(to)
    if to.exists():
        return
    to.parent.mkdir(parents=True, exist_ok=True)
    part, why, nets = to.with_name(to.name + ".part"), "", safe_net()
    for url in [*urls, *urls, *urls]:
        for net in nets:
            have = part.stat().st_size if part.exists() else 0
            req = urllib.request.Request(url, headers={"User-Agent": "church-accounts", **({"Range": f"bytes={have}-"} if have else {})})
            try:
                with urllib.request.urlopen(req, timeout=40, context=net if url.startswith("https") else None) as r:
                    if have and r.status != 206:        # 不能接着下载，就从头来
                        have = 0
                    total = have + int(r.headers.get("Content-Length") or 0)
                    with open(part, "ab" if have else "wb") as f:
                        while True:
                            if halted():
                                raise Halt
                            b = r.read(1 << 18)
                            if not b:
                                break
                            f.write(b)
                            have += len(b)
                            tell(have, total)
                if have < total:
                    raise OSError("网络断了")
            except urllib.error.HTTPError as e:
                if e.code != 416:                       # 416：其实已经下载完了
                    why = f"网站说 {e.code}"
                    break
            except urllib.error.URLError as e:
                why = str(e.reason)
                if isinstance(e.reason, ssl.SSLCertVerificationError):
                    continue                            # 换另一份证书再试
                time.sleep(2)
                break
            except (OSError, TimeoutError) as e:
                if getattr(e, "errno", None) == 28:
                    raise OSError("电脑的空间不够") from None
                why = str(e) or "网络断了"
                time.sleep(2)
                break
            h = hashlib.sha256()
            with open(part, "rb") as f:
                while True:
                    b = f.read(1 << 22)
                    if not b:
                        break
                    h.update(b)
            if h.hexdigest() == sha:
                os.replace(part, to)
                return
            part.unlink()
            why = "下载的文件不完整"
            break
    raise OSError(why or "下载不到")


def unpack(p, to, want=None):
    """打开下载的压缩包。want：只要这几个文件（其余的不放进去）"""
    to = Path(to)
    to.mkdir(parents=True, exist_ok=True)

    def put(name, f, mode=0):
        q = to / Path(name).name                        # 只用文件名，不会放到别的地方去
        with open(q, "wb") as g:
            shutil.copyfileobj(f, g, 1 << 20)
        if mode & 0o111 and os.name != "nt":
            q.chmod(0o755)
    if str(p).endswith(".zip"):
        with zipfile.ZipFile(p) as z:
            for n in z.namelist():
                if not n.endswith("/") and (want is None or Path(n).name in want):
                    with z.open(n) as f:
                        put(n, f)
        return
    with tarfile.open(p) as t:
        links = []
        for m in t:
            if m.issym() and want is None:
                links.append((Path(m.name).name, Path(m.linkname).name))
            elif m.isfile() and (want is None or Path(m.name).name in want):
                f = t.extractfile(m)
                if f is not None:
                    put(m.name, f, m.mode)
        for a, b in links:
            if not (to / a).exists():
                os.symlink(b, to / a)


def get_brain(tell, halted):
    """下载 AI：先引擎，再大脑"""
    if not engine_file().exists():
        url, sha = ENGINES[my_kind()]
        p = big_dir() / url.rsplit("/", 1)[1]
        fetch([url], p, sha, lambda a, b: tell("AI 的引擎", a, b), halted)
        d = big_dir() / "engine"
        shutil.rmtree(d, ignore_errors=True)
        unpack(p, d.with_name("engine.new"))
        os.replace(d.with_name("engine.new"), d)
        p.unlink()
    n, sha, _ = BRAINS[brain()]
    fetch([HUB.format(n), HUB2.format(n)], brain_file(brain()), sha, lambda a, b: tell("聊天的 AI", a, b), halted)


CHILD: list = []                                        # 小程序里开着的 AI 引擎


def llm_job(job):
    """小程序：打开 AI 引擎，等它准备好。返回 [号码, 钥匙]"""
    if "model" not in job:
        return []
    with socket.socket() as s:
        s.bind(("127.0.0.1", 0))
        port = s.getsockname()[1]
    key, n = secrets.token_hex(16), max(1, min(6, (os.cpu_count() or 2) // 2))
    p = subprocess.Popen([job["engine"], "-m", job["model"], "--host", "127.0.0.1", "--port", str(port), "--api-key", key, "-c", "4096", "-np", "1", "-t", str(n), "-tb", str(n), "--poll", "0", "--cache-ram", "0",
                          "--no-ui", "--offline", "--reasoning", "off"], stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, cwd=os.path.dirname(job["engine"]), **quiet())
    CHILD.append(p)
    net = urllib.request.build_opener(urllib.request.ProxyHandler({}))
    for _ in range(600):
        if p.poll() is not None:
            raise OSError(f"引擎打不开（{p.returncode}）")
        try:
            with net.open(f"http://127.0.0.1:{port}/health", timeout=3) as r:
                if r.status == 200:
                    return [port, key]
        except (OSError, http.client.HTTPException):
            pass
        time.sleep(0.15)
    raise OSError("引擎太久没有准备好")


def llm_talk(port, key, messages, heard, halted):
    """问 AI，它一个字一个字回答。heard(到现在为止的全部字)；halted() 是真的就停"""
    c = http.client.HTTPConnection("127.0.0.1", port, timeout=120)
    try:
        c.request("POST", "/v1/chat/completions", json.dumps({"messages": messages, "stream": True, "temperature": 0.4, "top_p": 0.9, "top_k": 20, "repeat_penalty": 1.08, "max_tokens": 220, "chat_template_kwargs": {"enable_thinking": False}}).encode("utf-8"),
                  {"Content-Type": "application/json", "Authorization": "Bearer " + key})
        r = c.getresponse()
        if r.status != 200:
            raise OSError(f"AI 说 {r.status}")
        text = ""
        for line in r:
            if halted():
                break
            if line.startswith(b"data: ") and line.strip() != b"data: [DONE]":
                try:
                    d = json.loads(line[6:])["choices"][0]["delta"].get("content") or ""
                except (ValueError, LookupError):
                    continue
                if d:
                    text += d
                    heard(text)
        return text
    finally:
        c.close()


BRAIN_RULES = """你是「小帮手」，在一个教会的记账程序里面，帮一位管教会账目的妈妈。她没有读过会计。
怎样说话：
- 用简单、亲切的华语，像家人聊天。一次最多三句，短短的。
- 不用专业的字，不用英文句子，不用符号、不列点。
- 跟记账有关的，只照「资料」说。资料没有写的，就说你不确定，请她问家人或教会执事。不要自己编数目、规定或按钮的名称。
- 你不能改账、存账或付钱，要她自己按。
- 她只是聊天、心情不好或累了，就亲切地回答，不用提记账。
程序左边有：首页、账本、每月报告、图表、记录、设置、使用说明。首页有：用手机拍照、电脑里的照片、写奉献、每月固定开销、自己写一笔、付款单。"""


def llm_messages(book, q, r=None, before=()):
    """要给 AI 看的：规矩、比较像的说明、现在的账、刚才聊过的、这一次的问题"""
    seen, info = set(), []
    for _, k in match_faq(chinese(q))[:4]:
        if k[0] == "faq" and k[1] not in seen:
            seen.add(k[1])
            info.append(f"问：{FAQ[k[1]][0]}\n答：{FAQ[k[1]][2]}")
    cats = [c for _, c, *_ in match_cat(chinese(q), book.get("cats_in", []) + book.get("cats_out", []))[:3]]
    if cats:
        info.append("可能有关的用途：" + "；".join(f"「{c}」{guide_of(book, c)[0]}" for c in cats))
    if r:
        info.append("她现在打开的这一笔：" + "，".join(f"{NAMES[k]}：{show_value(k, r.get(k))}" for k in NAMES if r.get(k) not in (None, "")))
    today = dt.date.today()
    info.append(f"今天是{today.year}年{today.month}月{today.day}日。" + "；".join(f"{x[0]}还有 RM {rm(x[4])}" for x in book.pockets(book.all()) if x[4]) + "。")
    out = [{"role": "system", "content": BRAIN_RULES}]
    for a, b in list(before)[-2:]:
        out += [{"role": "user", "content": a}, {"role": "assistant", "content": b}]
    return out + [{"role": "user", "content": "资料：\n" + "\n\n".join(info)[:1500] + "\n\n她说：" + q}]


def llm_clean(t):
    """AI 有时会加符号，念出来很奇怪，拿掉"""
    t = re.sub(r"<think>.*?(</think>|$)", "", t, flags=re.S)
    t = re.sub(r"[*#`_~]+|^\s*[-•]\s*", "", t, flags=re.M)
    t = re.sub(r"[\U0001F000-\U0001FFFF\u2600-\u27BF\uFE0F]", "", t)
    return re.sub(r"\n{2,}", "\n", t).strip()


def book_answer(book, q):
    """问「多少钱」的，直接看账本回答，不用猜。不是问数目就返回 None"""
    s = simple(chinese(q)).replace(" ", "")
    s = re.sub(r"pettycash", "petty cash", s)
    if re.search(r"\d ?(块|元|令吉)|[十百千万]块", s) or not re.search(r"多少|几多|几钱|几块|还剩|剩下|够不够|还有钱", s) or re.search(r"怎样|怎么|如何|写哪|放哪|选哪|写多少|填多少|选什么", s):
        return None
    today, pockets = dt.date.today(), book.pockets(book.all())
    cash = lambda v: ("负 " if v < 0 else "") + f"RM {rm(abs(v))}"
    # 哪一段时间
    y = re.search(r"(20\d\d)年", s)
    year = int(y[1]) if y else today.year - ("去年" in s)
    m = re.search(r"(?<!\d)(1[0-2]|[1-9])月|(十[一二]?|[一二三四五六七八九])月", s)
    if m:
        k = int(m[1]) if m[1] else {"十": 10, "十一": 11, "十二": 12}.get(m[2]) or "一二三四五六七八九".index(m[2]) + 1
        if not y and "去年" not in s and k > today.month:
            year -= 1                                   # 还没到的月份，应该是问去年的
        a, b, when = f"{year}-{k:02d}", f"{year}-{k:02d}", f"{year}年{k}月"
    elif re.search(r"上个?月", s):
        a = b = ym_move(today.isoformat()[:7], -1)
        when = ym_name(a)
    elif re.search(r"(这|今|本)个?月", s):
        a = b = today.isoformat()[:7]
        when = ym_name(a)
    elif y or re.search(r"今年|去年|全年", s):
        a, b, when = f"{year}-01", f"{year}-12", f"{year}年"
    else:
        a, b, when = "", "9999", ""
    recs = [r for r in book.all() if a <= r["date"][:7] <= b]
    # 哪一样东西
    cats = [c for w, c, *_ in match_cat(s, book.get("cats_in", []) + book.get("cats_out", [])) if w >= 1.4][:1]
    name = next((x for x in pockets if x[0] != MAIN and x[0].split()[0].replace("定期存款", "定期") in s and ("petty" in s or x[0] == FD)), None)
    if name is None and re.search(r"\bfd\b|定期", s):
        name = next((x for x in pockets if x[0] == FD), None)
    if name is not None and re.search(r"还有|剩|够", s):
        return f"「{name[0]}」现在还有 {cash(name[4])}。" + ("红色的，表示已经用过头了，要加钱进去。" if name[4] < 0 else "")
    if "petty cash" in s and re.search(r"还有|剩|够|多少", s) and not cats:
        return "现在还有：\n" + "\n".join(f"{x[0]}：{cash(x[4])}" for x in pockets if x[0] not in (MAIN, FD))
    if cats:
        hit = [r for r in book.real(recs) if r["cat"] == cats[0]]
        if not hit:
            near = [r for r in book.real(book.all()) if r["cat"] == cats[0]]
            x = max(near, key=lambda r: r["date"], default=None)
            return f"{when or '账本里'}没有写过「{cats[0]}」。" + (f"最近一次是{ym_name(x['date'][:7])}：{cash(x['amount'])}。" if x else "")
        if not when:                                    # 没有说哪个月，就说最近一次
            ym = max(r["date"][:7] for r in hit)
            hit, when = [r for r in hit if r["date"][:7] == ym], "最近一次是" + ym_name(ym)
            return f"「{cats[0]}」{when}：{cash(sum(r['amount'] for r in hit))}。"
        return f"{when}的「{cats[0]}」一共 {cash(sum(r['amount'] for r in hit))}" + (f"，有 {len(hit)} 笔。" if len(hit) > 1 else "。")
    got, used = re.search(r"收入|收到|收了|进来|奉献", s), re.search(r"支出|用了|用掉|花了|花掉|付了|开销", s)
    if when and (got or used or re.search(r"剩|多少", s)):
        months = [ym for ym in book.months() if a <= ym <= b]
        if not months:
            x = (book.months() or [""])[0]
            return f"{when}还没有写账。" + (f"最近有账的是{ym_name(x)}。" if x else "")
        S = [book.sheet(ym) for ym in months]
        i, o = sum(x["in"] for x in S), sum(x["out"] for x in S)
        if got and not used:
            return f"{when}一共收到 {cash(i)}。"
        if used and not got:
            return f"{when}一共用掉 {cash(o)}。"
        return f"{when}收到 {cash(i)}，用掉 {cash(o)}，" + (f"剩下 {cash(i - o)}。" if i >= o else f"用掉的比收到的多 {cash(o - i)}。")
    if re.search(r"还有|剩|够", s):
        rest = [x for x in pockets if x[0] != MAIN and x[4]]
        return f"教会账现在还有 {cash(next(x[4] for x in pockets if x[0] == MAIN))}。" + ("\n另外：" + "，".join(f"{x[0]} {cash(x[4])}" for x in rest) + "。" if rest else "")
    return None


class Brain:
    """聊天的 AI：要用的时候才打开，几分钟没有用就关掉，把记忆体还给电脑"""

    def __init__(self, done):
        self.done, self.turn, self.jobs = done, 0, queue.Queue()
        self.w, self.at = Worker("llm"), None
        threading.Thread(target=self.run, daemon=True).start()

    def tell(self, f, *a):
        self.done.put((lambda *x: f(*a), None, None, ""))

    def ask(self, messages, heard, end):
        """heard(到现在为止的字)；end(全部的字, 原因)"""
        self.turn += 1
        self.jobs.put((self.turn, messages, heard, end))

    def warm(self):
        """先打开，等一下回答才会快"""
        if self.at is None:
            self.jobs.put((self.turn, None, None, None))

    def stop(self):
        self.turn += 1

    def shut(self):
        self.w.close()
        self.at = None

    def open(self):
        if self.at is None:
            if memory()[1] < (brain_file().stat().st_size >> 20) + 500:
                raise MemoryError("电脑的记忆体不够，先关掉别的程序，再问一次")
            r = self.w.ask({"engine": str(engine_file()), "model": str(brain_file())})
            if "why" in r:
                raise OSError(r["why"])
            self.at = r["ok"]
        return self.at

    def run(self):
        while True:
            try:
                turn, messages, heard, end = self.jobs.get(timeout=300 if self.at else None)
            except queue.Empty:
                self.shut()
                continue
            try:
                at = self.open()
                if messages is None:
                    continue
                last = [0.0]

                def got(t):
                    if time.monotonic() - last[0] > 0.12:       # 不用每个字都画一次
                        last[0] = time.monotonic()
                        self.tell(heard, llm_clean(t))
                t = llm_talk(*at, messages, got, lambda: turn != self.turn)
                if turn == self.turn:
                    self.tell(end, llm_clean(t), "" if t.strip() else "没有回答")
            except Exception as e:
                traceback.print_exc()
                self.shut()
                if end and turn == self.turn:
                    self.tell(end, "", str(e))


# ════════════════════════════════════════════════════════════════
# 八、说话和听话：全部在这台电脑里做，不用钱，声音不会上传
# ════════════════════════════════════════════════════════════════
VOICE_NEED = {"sherpa_onnx": "sherpa-onnx>=2.0.4,<3", "sounddevice": "sounddevice>=0.5", "numpy": "numpy"}
SNPA = "https://github.com/k2-fsa/sherpa-onnx/releases/download/"
VOICE_FILES = [                                         # （在哪里下载, 指纹, 放哪个资料夹, 要哪几个文件, 大约几 MB）
    (SNPA + "tts-models/matcha-icefall-zh-en.tar.bz2", "271b804af570400d3bcdcb53bf6e53cc9f75180ee763b9f13eb5eaf2b0d086ef", "say", ("model-steps-3.onnx", "lexicon.txt", "tokens.txt", "phone-zh.fst", "date-zh.fst", "number-zh.fst"), 79),
    (SNPA + "vocoder-models/vocos-16khz-univ.onnx", "b599142a1fb8ff03de3e84ac35ff537c619e56f4267a6fe894851a42844acf9e", "say", None, 54),
    (SNPA + "asr-models/sherpa-onnx-sense-voice-zh-en-ja-ko-yue-int8-2024-07-17.tar.bz2", "7d1efa2138a65b0b488df37f8b89e3d91a60676e416f515b952358d83dfd347e", "hear", ("model.int8.onnx", "tokens.txt"), 163),
]
# 中文的声音不会念英文，常用的字教它怎样念
SOUNDS = {"petty": "p ˈ ɛ T i", "cash": "k ˈ æ ʃ", "touch": "t ˈ ʌ ʧ", "and": "ˈ æ n d", "go": "ɡ ˈ O", "service": "s ˈ ɜ ɹ v ə s", "bonus": "b ˈ O n ə s", "tax": "t ˈ æ k s", "balance": "b ˈ æ l ə n s", "total": "t ˈ O T ᵊ l", "wifi": "w ˈ I f ˌ I",
          "excel": "ɛ k s ˈ ɛ l", "boost": "b ˈ u s t", "grab": "ɡ ɹ ˈ æ b", "pay": "p ˈ A", "maybank": "m ˈ A b ˌ æ ŋ k", "shopee": "ʃ ˈ O p i", "madani": "m ə d ˈ ɑ n i", "indah": "ˈ ɪ n d ə", "water": "w ˈ ɔ T ə ɹ", "ok": "ˌ O k ˈ A",
          "socso": "s ˈ O k s ˌ O", "voucher": "v ˈ W ʧ ə ɹ", "payment": "p ˈ A m ə n t", "allow": "ə l ˈ W", "python": "p ˈ I θ ˌ ɑ n", "hotspot": "h ˈ ɑ t s p ˌ ɑ t", "data": "d ˈ A T ə", "iphone": "ˈ I f ˌ O n", "android": "ˈ æ n d ɹ ˌ Y d", "whatsapp": "w ˈ ʌ t s ˌ æ p",
          "claude": "k l ˈ ɔ d", "windows": "w ˈ ɪ n d ˌ O z", "unifi": "j ˈ u n ɪ f ˌ I", "duitnow": "d ˈ u ɪ t n ˌ W", "tnb": "t ˈ i ˈ ɛ n b ˈ i", "shirt": "ʃ ˈ ɜ ɹ t", "road": "ɹ ˈ O d", "medical": "m ˈ ɛ d ɪ k ᵊ l", "checkup": "ʧ ˈ ɛ k ˌ ʌ p", "arise": "ə ɹ ˈ I z",
          "assembly": "ə s ˈ ɛ m b l i", "cheque": "ʧ ˈ ɛ k", "transfer": "t ɹ ˈ æ n s f ə ɹ", "pdf": "p ˈ i d ˈ i ˈ ɛ f", "photo": "f ˈ O T O", "word": "w ˈ ɜ ɹ d"}
LETTERS = dict(zip("abcdefghijklmnopqrstuvwxyz", ["ˈ A", "b ˈ i", "s ˈ i", "d ˈ i", "ˈ i", "ˈ ɛ f", "ʤ ˈ i", "ˈ A ʧ", "ˈ I", "ʤ ˈ A", "k ˈ A", "ˈ ɛ l", "ˈ ɛ m", "ˈ ɛ n", "ˈ O", "p ˈ i", "k j ˈ u", "ˈ ɑ ɹ", "ˈ ɛ s", "t ˈ i", "j ˈ u", "v ˈ i",
                                                  "d ˈ ʌ b ᵊ l j ˌ u", "ˈ ɛ k s", "w ˈ I", "z ˈ i"]))
SPELL = set("EPF KWSP PCB EIS FD QR USB AI IC ID TV LED GST SST ATM HR VIP CD DVD UV IOU OT".split())      # 一个一个字母念
_SPELL = [("tion", "ʃ ə n"), ("sh", "ʃ"), ("sy", "ʃ"), ("ch", "ʧ"), ("th", "θ"), ("ph", "f"), ("ng", "ŋ"), ("ny", "n j"), ("ck", "k"), ("qu", "k w"), ("ee", "i"), ("ea", "i"), ("oo", "u"), ("ai", "A"), ("ay", "A"), ("ei", "A"), ("oi", "Y"), ("oy", "Y"), ("au", "W"), ("ou", "W"),
          ("ow", "W"), ("ar", "ɑ ɹ"), ("er", "ə ɹ"), ("or", "ɔ ɹ"), ("kh", "k"), ("gh", "ɡ"), ("ll", "l"), ("ss", "s"), ("tt", "t"), ("pp", "p"), ("nn", "n"), ("mm", "m"), ("rr", "ɹ"), ("ff", "f"), ("ce", "s ɛ"), ("ci", "s ɪ"), ("cy", "s i"), ("a", "ɑ"), ("b", "b"), ("c", "k"), ("d", "d"), ("e", "ɛ"),
          ("f", "f"), ("g", "ɡ"), ("h", "h"), ("i", "i"), ("j", "ʤ"), ("k", "k"), ("l", "l"), ("m", "m"), ("n", "n"), ("o", "O"), ("p", "p"), ("q", "k"), ("r", "ɹ"), ("s", "s"), ("t", "t"), ("u", "u"), ("v", "v"), ("w", "w"), ("x", "k s"), ("y", "i"), ("z", "z")]


def word_sound(w):
    """没有教过的英文字和马来文，照拼法念（店名、人名）"""
    out, i, hit = [], 0, False
    while i < len(w):
        a, s = next(((a, s) for a, s in _SPELL if w.startswith(a, i)), (w[i], ""))
        if s and not hit and s[0] in "iuɑɛOAWYəɔɪ":
            s, hit = "ˈ " + s, True
        out.append(s)
        i += len(a)
    return " ".join(x for x in out if x)


def voice_ready():
    d = big_dir()
    return not lacking(VOICE_NEED) and all((d / box / n).exists() for url, _, box, want, _ in VOICE_FILES for n in (want or (url.rsplit("/", 1)[1],)))


def get_voice(tell, halted):
    """下载声音的文件"""
    for i, (url, sha, box, want, _) in enumerate(VOICE_FILES):
        d, name = big_dir() / box, url.rsplit("/", 1)[1]
        if all((d / n).exists() for n in (want or (name,))):
            continue
        text = "小帮手的声音" if box == "say" else "听懂华语的部分"
        if want is None:
            fetch([url], d / name, sha, lambda a, b: tell(text, a, b), halted)
            continue
        p = big_dir() / name
        fetch([url], p, sha, lambda a, b: tell(text, a, b), halted)
        tell("正在打开" + text, 1, 1)
        unpack(p, d.with_name(box + ".new"), want)
        d.mkdir(parents=True, exist_ok=True)
        for q in d.with_name(box + ".new").iterdir():
            os.replace(q, d / q.name)
        d.with_name(box + ".new").rmdir()
        p.unlink()


# ---- 写的字 → 念的话 ----
def say_number(n):
    """12 → 十二，不是一十二"""
    t = cn_number(abs(n))
    return ("负" if n < 0 else "") + (t[1:] if t.startswith("一十") else t)


def say_money(sen):
    """7356.51 → 七千三百五十六块五毛一"""
    a, b = divmod(abs(sen), 100)
    t = say_number(a) + "块" if a or not b else ""
    if b:
        t += ("零" if a and b < 10 else "") + (cn_number(b // 10) + "毛" if b >= 10 else "") + (cn_number(b % 10) + ("仙" if b < 10 or not a else "") if b % 10 else "")
    return ("负" if sen < 0 else "") + t.replace("二毛", "两毛").replace("二千", "两千").replace("二万", "两万").replace("二块", "二块" if a != 2 else "两块")


def spoken(text):
    """给人看的字，换成念出来自然的话"""
    t = unicodedata.normalize("NFKC", text).replace("Touch 'n Go", "touch and go").replace("Touch n Go", "touch and go")
    t = re.sub(r"[「」『』\"“”‘’'*•●■#<>\[\]{}|]", "", t)
    t = re.sub(r"Wi-?Fi", "wifi", t, flags=re.I)
    t = re.sub(r"(?m)^\s*(\d{1,2})\.\s+", lambda m: f"第{say_number(int(m[1]))}，", t)
    t = re.sub(r"https?://\S+|\S+\.(com|my|py|xlsx|docx|db)\b\S*", "", t)
    t = re.sub(r"(\d{1,2})/(\d{1,2})/(20\d\d)", lambda m: f"{say_number(int(m[2]))}月{say_number(int(m[1]))}日", t)
    t = re.sub(r"(?<![\d/])(\d{1,2})/(1[0-2]|0?[1-9])(?![\d/])", lambda m: f"{say_number(int(m[2]))}月{say_number(int(m[1]))}日", t)
    num = r"(\d{1,3}(?:,\d{3})+|\d+)"
    sen = lambda a, b: int(a.replace(",", "")) * 100 + int((b or "0").ljust(2, "0")[:2])
    t = re.sub(r"(负 ?|- ?)?RM ?(负 ?|- ?)?" + num + r"(?:\.(\d{1,2}))?(?!\d)", lambda m: ("负" if m[1] or m[2] else "") + say_money(sen(m[3], m[4])), t)
    t = re.sub(r"(?<![\d.])(- ?)?" + num + r"(?:\.(\d{1,2}))? ?块(钱)?", lambda m: ("负" if m[1] else "") + say_money(sen(m[2], m[3])) + (m[4] or ""), t)
    t = re.sub(r"(?<![\d.])(-)?" + num + r"\.(\d\d)(?!\d)", lambda m: ("负" if m[1] else "") + say_money(sen(m[2], m[3])), t)
    t = re.sub(r"(20\d\d) ?年", lambda m: "".join("零一二三四五六七八九"[int(c)] for c in m[1]) + "年", t)
    t = re.sub(r"(\d+(?:\.\d+)?) ?%", lambda m: "百分之" + say_number(round(float(m[1]))), t)
    t = re.sub(r"(?<![\dA-Za-z])(\d{1,2})[:：](\d\d)(?!\d)", lambda m: f"{say_number(int(m[1]))}点{say_number(int(m[2])) + '分' if int(m[2]) else ''}", t)
    t = re.sub(r"\d{7,}", lambda m: "".join("零一二三四五六七八九"[int(c)] for c in m[0]), t)
    t = re.sub(num, lambda m: "两" if m[0] == "2" and re.match(r" ?[个张笔本种次样页行]", m.string[m.end():]) else say_number(int(m[0].replace(",", ""))), t)
    t = re.sub(r"[A-Za-z]+", lambda m: " " + (" ".join(m[0].lower()) if m[0].lower() not in SOUNDS and (m[0].upper() in SPELL or not re.search(r"[aeiouy]", m[0], re.I)) else m[0].lower()) + " ", t)
    t = t.replace("&", "和").replace("/", "，").replace("+", "加").replace("=", "等于").replace("@", "").replace("_", " ").replace("(", "，").replace(")", "，").replace("...", "。").replace("…", "。").replace("~", "")
    t = re.sub(r"[;]", "，", t).replace(":", "，").replace(",", "，").replace("!", "！").replace("?", "？")
    t = re.sub(r"(?<=[\u4e00-\u9fff，。])\.|\.(?=\s|$)", "。", t)
    t = re.sub(r"(?<=[\u4e00-\u9fff，。！？]) +| +(?=[\u4e00-\u9fff，。！？])", "", re.sub(r"[ \t]+", " ", t))
    return re.sub(r"，(?=[。！？\n]|$)|(?<=[。！？\n])，|^，", "", re.sub(r"，{2,}", "，", t)).strip()


def pieces(text):
    """分成一句一句。太长的句子在逗号分开，第一句才会很快念出来"""
    out = []
    for s in re.findall(r"[^。！？\n]+[。！？]?", spoken(text)):
        s = s.strip()
        while len(s) > 60:
            i = s.rfind("，", 15, 60)
            if i < 0:
                break
            out.append(s[:i + 1])
            s = s[i + 1:]
        if re.search(r"[\u4e00-\u9fffA-Za-z]", s):
            out.append(s)
    return out


def heard_fix(t):
    """听错的常用字改回来"""
    t = re.sub(r"(?<![a-z])p[a-z]{1,6} ?(cash[a-z]*|cast|cache|catch|kash|卡a?|开)|[拍派佩配]y? ?ca[a-z]+|\b(party|patty|petit|pretty|betty|potty) ?(cash[a-z]*|cache|catch|cut|kash)\b", "petty cash", t, flags=re.I)
    for a, b in ((r"上个夜店费", "上个月电费"), (r"会有(?=给|奉献|的|送|帮|说|转)|惠普(?=给|庆|奉)", "会友"), (r"增日", "生日"), (r"[前言烟]色[笔比]|颜色比", "颜色笔"), (r"吃[返犯范]", "吃饭"), (r"主日[写学]满", "主日学买"), (r"厕所只", "厕所纸"), ("帐", "账"), (r"[一伊][萨塞克][尔赛]尔?", "excel"), (r"[凖准隼]要?[解写样鞋]", "怎样写"), (r"卖(?=了?(厕所|灯泡|花|文具|纸|电池|垃圾袋|饮料))", "买")):
        t = re.sub(a, b, t)
    return t.strip(" 。，,.")


# 教会常用的词。听到读音一样或很像的，就当作是这个词
EAR = """什一奉献 普通奉献 感恩奉献 爱心奉献 信心奉献 网上奉献 现金奉献 主日奉献 写奉献 奉献箱 奉献袋 奉献 建堂基金 建堂 福音车 牧师楼 牧师车 牧师 师母 青少年 闪亮星 主日学 主日 电费 水费 租金 网络费 薪资 薪水 讲员 宣教 复活节 双亲节 中秋节 圣诞节 周年庆 付款单 收据 账本
每月报告 每月固定开销 图表 设置 定期存款 教会 修冷气 冷气 打油 汽油 停车费 过路费 厕所纸 颜色笔 蛋糕 看医生 医药费 空气过滤机 复印机 做给我看 怎样写 怎样改 怎样做 怎样用 怎样备份 电子钱包 转账 截图 花圈 帛金 圣餐 文具 贴纸""".split()
_NEAR = [{"sh", "s"}, {"zh", "z"}, {"ch", "c"}, {"n", "l"}, {"f", "h"}, {"j", "x"}, {"zh", "j"}, {"q", "x"}, {"l", "r"}, {"in", "ing"}, {"en", "eng"}, {"an", "ang"}, {"un", "ong"}, {"uan", "an"}, {"ue", "ie"}, {"e", "ei"}, {"ian", "ie"}, {"i", "u"}]


def ear_fix(t, say):
    """照读音改。say：每个字怎样读（从声音的字典来）"""
    def far(a, b):
        if a == b:
            return 0.0
        (a0, a1), (b0, b1) = (re.fullmatch(r"([zcs]h|[bpmfdtnlgkhjqxrzcsyw]?)(.*)", x).groups() for x in (a, b))
        near = lambda x, y: x == y or {x, y} in _NEAR
        return 0.5 if near(a0, b0) and near(a1, b1) else 1.0
    own = {"什": "shi", "单": "dan", "少": "shao", "薪": "xin", "账": "zhang", "会": "hui", "长": "zhang", "转": "zhuan", "车": "che", "还": "huan", "看": "kan", "做": "zuo", "给": "gei"}
    read = lambda s: [own.get(c) or say.get(c, "?") for c in s]
    sounds = " ".join(f"{i}:{p}" for i, p in enumerate(read(t)))      # petty cash 常常听成「佩利卡」这一类
    for m in reversed(list(re.finditer(r"(\d+):(?:pei|pai|pi|pa|pan|pian) \d+:(?:di|ti|li|ni|ji|qi|yi|de|te) (\d+):(?:ka|kai|ke|ga|ta|qia|kang|cha)(?: (\d+):(?:xu|shi|xi|si|she))?(?= |$)", sounds))):
        if not re.search(r"[A-Za-z]", t[int(m[1]):int(m[2]) + 1]):
            t = t[:int(m[1])] + "petty cash" + t[int(m[3] or m[2]) + 1:]
    p, done = read(t), [False] * len(t)
    for w in EAR:                                       # 本来就写对的，先圈起来，不要去动
        for m in re.finditer(re.escape(w), t):
            done[m.start():m.end()] = [True] * len(w)
    out = list(t)
    for w in sorted(EAR, key=len, reverse=True):
        q, n = read(w), len(w)
        for i in range(len(t) - n + 1):
            if any(d and c != x for d, c, x in zip(done[i:i + n], t[i:i + n], w)) or all(done[i:i + n]):
                continue
            ds = [far(a, b) for a, b in zip(p[i:i + n], q)]
            if any(d and c in "月年日天个的多少我你他她这那上下今明昨有没不是了吗几第" for d, c in zip(ds, t[i:i + n])):
                continue
            if sum(ds) <= (0 if n == 2 else 0.5 if n == 3 else 1.0):
                out[i:i + n], done[i:i + n] = list(w), [True] * n
    return "".join(out)


# ---- 小程序里做的事 ----
KEEP: dict = {}


def voice_job(job):
    """小程序：{"say": 一句话, "to": 存在哪里} → 有多少秒；{"hear": 录音} → 听到的字"""
    import numpy as np
    import sherpa_onnx
    d = big_dir()
    if job.get("hear"):
        if "hear" not in KEEP:
            KEEP["hear"] = sherpa_onnx.OfflineRecognizer.from_sense_voice(model=str(d / "hear" / "model.int8.onnx"), tokens=str(d / "hear" / "tokens.txt"), use_itn=True, num_threads=2)
        with wave.open(job["hear"], "rb") as w:
            rate, x = w.getframerate(), np.frombuffer(w.readframes(w.getnframes()), dtype=np.int16).astype(np.float32) / 32768
        s = KEEP["hear"].create_stream()
        s.accept_waveform(rate, x)
        KEEP["hear"].decode_stream(s)
        if "read" not in KEEP:
            KEEP["read"] = {}
            with open(d / "say" / "lexicon.txt", encoding="utf-8") as f:
                for line in f:
                    if line[1:2] == " " and line[0] not in KEEP["read"]:
                        KEEP["read"][line[0]] = line[2:].strip().rstrip("12345")
        return ear_fix(s.result.text, KEEP["read"])
    m, words = d / "say", KEEP.setdefault("words", dict(SOUNDS))
    new = {w for w in re.findall(r"[a-z]+", job.get("say", "")) if len(w) > 1 and w not in words}
    if new or "say" not in KEEP:                        # 有新的英文字，先教它怎样念
        words.update({w: word_sound(w) for w in new})
        with open(m / "lexicon.txt", encoding="utf-8") as f:
            base = f.read().rstrip("\n")
        (m / "lexicon2.txt").write_text(base + "\n" + "".join(f"{k} {v}\n" for k, v in {**LETTERS, **words}.items()), encoding="utf-8")
        T = sherpa_onnx.OfflineTtsConfig(model=sherpa_onnx.OfflineTtsModelConfig(matcha=sherpa_onnx.OfflineTtsMatchaModelConfig(
            acoustic_model=str(m / "model-steps-3.onnx"), vocoder=str(m / "vocos-16khz-univ.onnx"), lexicon=str(m / "lexicon2.txt"), tokens=str(m / "tokens.txt")), num_threads=1),
            rule_fsts=",".join(str(m / x) for x in ("phone-zh.fst", "date-zh.fst", "number-zh.fst")), max_num_sentences=1)
        KEEP["say"] = sherpa_onnx.OfflineTts(T)
    if not job.get("say"):
        return 0
    a = KEEP["say"].generate(job["say"], sid=0, speed=1.0)
    y = np.asarray(a.samples, dtype=np.float32)
    y = y / max(0.05, float(np.abs(y).max(initial=0))) * 0.92      # 大声一点，老人家才听得到
    y = np.concatenate([y, np.zeros(int(a.sample_rate * job.get("rest", 0.32)), dtype=np.float32)])
    with wave.open(job["to"], "wb") as w:
        w.setnchannels(1)
        w.setsampwidth(2)
        w.setframerate(a.sample_rate)
        w.writeframes((y * 32767).astype(np.int16).tobytes())
    return len(y) / a.sample_rate


# ---- 喇叭 ----
SOUND: list = []


def sound_on(path):
    """播放一个声音文件，不用等它播完"""
    if os.name == "nt":
        import winsound
        winsound.PlaySound(str(path), winsound.SND_FILENAME | winsound.SND_ASYNC | winsound.SND_NODEFAULT)
    else:
        cmd = next((c for c in ("afplay", "paplay", "aplay") if shutil.which(c)), None)
        if cmd is None:
            raise OSError("这台电脑没有播放声音的程序")
        SOUND.append(subprocess.Popen([cmd, str(path)], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL))


def sound_off():
    if os.name == "nt":
        import winsound
        try:
            winsound.PlaySound(None, winsound.SND_PURGE)
        except RuntimeError:
            pass
    while SOUND:
        p = SOUND.pop()
        if p.poll() is None:
            p.kill()


class Voice:
    """嘴巴和耳朵。声音由另一个小程序慢慢做，窗口不会卡"""

    def __init__(self, done):
        self.done, self.turn, self.jobs, self.mouth, self.busy = done, 0, queue.Queue(), queue.Queue(), 0
        self.w = Worker("voice")
        self.box = Path(tempfile.gettempdir()) / f"church_voice_{os.getpid()}"
        self.box.mkdir(exist_ok=True)
        for f in (self.make, self.play):
            threading.Thread(target=f, daemon=True).start()

    def tell(self, f, *a):
        """请主线程做一件事"""
        self.done.put((lambda *x: f(*a), None, None, ""))

    def say(self, text, then=None, bad=None):
        """从头念。then：念完以后做什么（中间被叫停就不做）"""
        self.hush()
        self.more(text, then, bad)
        return self.turn

    def more(self, text, then=None, bad=None):
        """接着刚才的话再念"""
        self.busy += 1
        self.jobs.put(("say", self.turn, pieces(text), then, bad))

    def hush(self):
        """不要念了"""
        self.turn += 1
        self.busy = 0
        sound_off()

    def hear(self, path, back):
        """听一段录音。back(听到的字, 原因)"""
        self.jobs.put(("hear", self.turn, str(path), back, None))

    def warm(self):
        self.jobs.put(("warm", self.turn, "", None, None))

    def ask(self, job):
        for again in (1, 0):
            try:
                r = self.w.ask(job)
                break
            except (OSError, ValueError):
                self.w.close()
                if not again:
                    raise
        if "why" in r:
            raise OSError(r["why"])
        return r["ok"]

    def make(self):
        """后台：一句一句做成声音"""
        n = 0
        while True:
            try:
                kind, turn, x, then, bad = self.jobs.get(timeout=240 if self.w.p else None)
            except queue.Empty:
                self.w.close()                          # 几分钟没有说话，就把记忆体还给电脑
                continue
            try:
                if kind == "warm":
                    self.ask({})
                elif kind == "hear":
                    t = self.ask({"hear": x})
                    self.tell(then, heard_fix(t), "")
                else:
                    for i, s in enumerate(x):
                        if turn != self.turn:
                            break
                        n += 1
                        p = self.box / f"{n % 40}.wav"
                        long_ = self.ask({"say": s, "to": str(p)})
                        self.mouth.put((turn, p, long_, None))
                    self.mouth.put((turn, None, 0, then))
            except Exception as e:
                traceback.print_exc()
                if kind == "hear":
                    self.tell(then, "", str(e))
                elif kind == "say":
                    self.mouth.put((turn, None, 0, (lambda e=e: bad(str(e))) if bad else then))

    def play(self):
        """后台：做好的声音，照次序播出来"""
        while True:
            turn, p, long_, then = self.mouth.get()
            if turn != self.turn:
                continue
            if p is None:
                self.busy = max(0, self.busy - 1)
                if then:
                    self.tell(lambda t=turn, f=then: f() if t == self.turn else None)
                continue
            try:
                sound_on(p)
            except Exception:
                traceback.print_exc()
                continue
            end = time.monotonic() + long_
            while time.monotonic() < end and turn == self.turn:
                time.sleep(0.03)


class Mic:
    """麦克风：听到不说话了，就自己停。声音只存在记忆体，听完就丢掉"""

    def __init__(self, wait=8.0):
        """wait：这么久没有人说话，就算了"""
        import sounddevice as sd
        self.data, self.level, self.over, self.spoke, self.quiet, self.why = bytearray(), 0.0, False, 0.0, 0.0, ""
        self.low, self.wait, self.long, self.zero = 400.0, wait, 0.0, True
        info = sd.query_devices(kind="input")
        self.rate = 16000
        for rate in (16000, int(info["default_samplerate"])):
            try:
                self.s = sd.RawInputStream(samplerate=rate, channels=1, dtype="int16", blocksize=rate // 20, callback=self.got)
                self.rate = rate
                break
            except sd.PortAudioError:
                if rate != 16000:
                    raise
        self.s.start()

    def got(self, data, frames, when, status):
        """每 0.05 秒来一段声音。听有没有人在说话"""
        b = bytes(data)
        if self.over:
            return
        self.data += b
        x = memoryview(b).cast("h")
        loud = math.sqrt(sum(v * v for v in x[::4]) / max(1, len(x[::4])))
        self.zero = self.zero and loud < 1
        t = frames / self.rate
        self.long += t
        self.low = min(self.low * 1.01 + 0.5, max(20.0, loud)) if loud < self.low * 2.2 else self.low * 1.002       # 房间平时有多吵
        talk = loud > self.low * 2.6 + 90
        self.level = min(1.0, loud / 3500)
        if talk:
            self.spoke, self.quiet = self.spoke + t, 0.0
        else:
            self.quiet += t
        if (self.spoke >= 0.25 and self.quiet > 1.3) or (self.spoke < 0.25 and self.long > self.wait) or self.long > 25:
            self.over = True

    def stop(self):
        """停，关掉麦克风"""
        self.over = True
        try:
            self.s.stop()
            self.s.close()
        except Exception:
            pass

    def save(self, path):
        with wave.open(str(path), "wb") as w:
            w.setnchannels(1)
            w.setsampwidth(2)
            w.setframerate(self.rate)
            w.writeframes(bytes(self.data))


# ════════════════════════════════════════════════════════════════
# 八、手机拍照：手机和电脑在同一个 Wi-Fi，拍好直接传到电脑，不经过别的地方
# ════════════════════════════════════════════════════════════════
def qr_code(text):
    """做一个二维码，返回一行一行的 True / False（黑 / 白）。字不要超过 106 个"""
    data = text.encode("utf-8")
    ver = next(v for v, room in ((1, 17), (2, 32), (3, 53), (4, 78), (5, 106)) if len(data) <= room)
    total, ecc = {1: (26, 7), 2: (44, 10), 3: (70, 15), 4: (100, 20), 5: (134, 26)}[ver]
    bits = "0100" + f"{len(data):08b}" + "".join(f"{b:08b}" for b in data)
    room = (total - ecc) * 8
    bits = (bits + "0000")[:room]
    bits += "0" * (-len(bits) % 8)
    words = [int(bits[i:i + 8], 2) for i in range(0, len(bits), 8)]
    words += [(0xEC, 0x11)[i % 2] for i in range(total - ecc - len(words))]
    exp, log = [1] * 512, [0] * 256                     # 检查码：读不清楚的时候可以补回来
    for i in range(1, 512):
        exp[i] = exp[i - 1] << 1
        if exp[i] > 255:
            exp[i] ^= 0x11D
    for i in range(255):
        log[exp[i]] = i
    gen = [1]
    for i in range(ecc):
        gen = [(gen[j] if j < len(gen) else 0) ^ (exp[log[gen[j - 1]] + i] if j and gen[j - 1] else 0) for j in range(len(gen) + 1)]
    rest = words + [0] * ecc
    for i in range(len(words)):
        k = rest[i]
        if k:
            for j, g in enumerate(gen):
                if g:
                    rest[i + j] ^= exp[log[g] + log[k]]
    stream = "".join(f"{b:08b}" for b in words + rest[len(words):])
    n = 17 + 4 * ver
    base: list = [[None] * n for _ in range(n)]

    def block(r0, c0, rows):
        for r, row in enumerate(rows):
            for c, v in enumerate(row):
                if 0 <= r0 + r < n and 0 <= c0 + c < n:
                    base[r0 + r][c0 + c] = v
    eye = [[max(abs(r - 4), abs(c - 4)) in (0, 1, 3) for c in range(9)] for r in range(9)]
    for r, c in ((-1, -1), (-1, n - 8), (n - 8, -1)):
        block(r, c, eye)
    if ver > 1:
        block(n - 9, n - 9, [[max(abs(r - 2), abs(c - 2)) != 1 for c in range(5)] for r in range(5)])
    for i in range(8, n - 8):
        base[6][i] = base[i][6] = i % 2 == 0
    base[n - 8][8] = True
    spots_ = [(8, i) for i in (0, 1, 2, 3, 4, 5, 7, 8)] + [(i, 8) for i in (7, 5, 4, 3, 2, 1, 0)]     # 记着用哪一种花纹
    more = [(n - 1 - i, 8) for i in range(7)] + [(8, n - 8 + i) for i in range(8)]
    for r, c in spots_ + more:
        if base[r][c] is None:
            base[r][c] = False
    free, c, up = [], n - 1, True
    while c > 0:
        c -= c == 6
        for r in (range(n - 1, -1, -1) if up else range(n)):
            free += [(r, x) for x in (c, c - 1) if base[r][x] is None]
        c, up = c - 2, not up
    masks = [lambda r, c: (r + c) % 2, lambda r, c: r % 2, lambda r, c: c % 3, lambda r, c: (r + c) % 3, lambda r, c: (r // 2 + c // 3) % 2, lambda r, c: r * c % 2 + r * c % 3, lambda r, c: (r * c % 2 + r * c % 3) % 2, lambda r, c: ((r + c) % 2 + r * c % 3) % 2]

    def cost(m):
        """越小越容易扫"""
        s = 0
        for rows in (m, list(zip(*m))):
            for row in rows:
                line = "".join("1" if v else "0" for v in row)
                s += sum(len(x) - 2 for x in re.findall(r"1{5,}|0{5,}", line)) + 40 * len(re.findall(r"(?=10111010000|00001011101)", line))
        s += 3 * sum(m[r][c] == m[r][c + 1] == m[r + 1][c] == m[r + 1][c + 1] for r in range(n - 1) for c in range(n - 1))
        return s + 10 * int(abs(sum(map(sum, m)) * 20 / n / n - 10))
    best = None
    for k, f in enumerate(masks):
        m = [list(row) for row in base]
        for i, (r, c) in enumerate(free):
            m[r][c] = (i < len(stream) and stream[i] == "1") != (f(r, c) == 0)
        code = v = (1 << 3 | k) << 10                    # 1 = 最低的检查程度，放在电脑屏幕上够用了
        for i in range(4, -1, -1):
            if v >> (i + 10) & 1:
                v ^= 0x537 << i
        code = (code | v) ^ 0x5412
        for i, ((r, c), (r2, c2)) in enumerate(zip(spots_, more)):
            m[r][c] = m[r2][c2] = bool(code >> (14 - i) & 1)
        p = cost(m)
        if best is None or p < best[0]:
            best = (p, m)
    assert best is not None
    return best[1]


def qr_png(text, size):
    """二维码的图，四边留白"""
    m = qr_code(text)
    n = len(m) + 8
    k = max(2, size // n)
    rows = []
    for r in range(n):
        line = b"".join((b"\x23\x1f\x20" if 4 <= r < n - 4 and 4 <= c < n - 4 and m[r - 4][c - 4] else b"\xff\xff\xff") * k for c in range(n))
        rows.append(line * k)
    return png(n * k, n * k, b"".join(rows), 3)


def my_addresses():
    """这台电脑在 Wi-Fi 里的地址，最可能的排前面"""
    out = []
    try:
        with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as s:     # 不会真的传东西，只是问要从哪里出去
            s.connect(("10.255.255.255", 1))
            out.append(s.getsockname()[0])
    except OSError:
        pass
    try:
        out += socket.gethostbyname_ex(socket.gethostname())[2]
    except OSError:
        pass
    out = [x for x in dict.fromkeys(out) if not x.startswith(("127.", "169.254.", "0."))]
    home = lambda x: x.startswith(("192.168.", "10.")) or bool(re.match(r"172\.(1[6-9]|2\d|3[01])\.", x))
    return sorted(out, key=lambda x: (not home(x), x != out[0], not x.startswith("192.168.")))      # 真正上网用的那一个排最前面


PHONE_PAGE = """<!DOCTYPE html><html lang="zh-Hans"><head><meta charset="utf-8"><title>教会账目 拍照</title>
<meta name="viewport" content="width=device-width,initial-scale=1,viewport-fit=cover"><meta name="apple-mobile-web-app-title" content="拍收据"><meta name="mobile-web-app-capable" content="yes"><meta name="theme-color" content="#5B3E86">
<link rel="apple-touch-icon" href="@/logo.png"><link rel="icon" href="@/logo.png"><link rel="manifest" href="@/m.json">
<style>*{box-sizing:border-box}body{margin:0;background:#F6F3FA;color:#231F20;font:20px/1.5 -apple-system,"PingFang SC","Noto Sans SC","Microsoft YaHei",sans-serif;padding:0 16px calc(24px + env(safe-area-inset-bottom))}
header{background:#fff;margin:0 -16px;padding:calc(10px + env(safe-area-inset-top)) 16px 10px;border-bottom:4px solid #FFC11E;display:flex;align-items:center;gap:12px}header img{height:84px;margin:-8px 0 -8px -14px}h1{font-size:26px;margin:0;color:#4A3170}
label{display:flex;align-items:center;justify-content:center;gap:16px;border-radius:24px;font-weight:700;cursor:pointer;-webkit-tap-highlight-color:transparent}label:active{transform:scale(.98)}label:focus-within{outline:4px solid #9E81BB;outline-offset:3px}input{position:absolute;opacity:0;width:1px;height:1px}
.big{background:#FFC11E;font-size:40px;min-height:210px;margin-top:18px;flex-direction:column;gap:6px}.big svg{width:84px;height:84px}.big small{font-size:19px;font-weight:400}.two{background:#5B3E86;color:#fff;font-size:24px;min-height:76px;margin-top:14px}
ul{list-style:none;margin:18px 0 0;padding:0}li{background:#fff;border:1px solid #DCD4E7;border-radius:18px;padding:14px;margin-top:10px;display:flex;gap:14px;align-items:center}li img{width:72px;height:72px;object-fit:cover;border-radius:10px;background:#EDE6F5;flex:none}li b{display:block;font-size:21px}li span{color:#5F5A63;font-size:18px}.bad b{color:#B3261E}.ok b{color:#1D7347}
p{color:#5F5A63;font-size:18px;margin:16px 2px}</style></head><body>
<header><img src="@/logo.png" alt="兴起教会"><h1>拍收据</h1></header>
<label class="big"><input type="file" accept="image/*" capture="environment" id="cam"><svg viewBox="0 0 24 24" fill="none" stroke="#231F20" stroke-width="1.8" stroke-linejoin="round"><path d="M3 8h4l1.8-3h6.4L17 8h4v11H3z"/><circle cx="12" cy="13.2" r="3.6"/></svg>拍照<small>拍好会自己传到电脑</small></label>
<label class="two"><input type="file" accept="image/*,application/pdf" multiple id="old">选手机里的图</label>
<p>转账和电子钱包的截图，按「选手机里的图」。一张图只放一张收据，四个角都要拍到。</p><ul id="list" aria-live="polite"></ul>
<script>
const T="@",list=document.getElementById("list");
function row(f){const li=document.createElement("li"),im=document.createElement("img"),d=document.createElement("div"),b=document.createElement("b"),s=document.createElement("span");im.alt="";b.textContent="正在传到电脑……";if(f.type.startsWith("image"))im.src=URL.createObjectURL(f);d.append(b,s);li.append(im,d);list.prepend(li);return(c,t,m)=>{li.className=c;b.textContent=t;s.textContent=m||""}}
async function small(f){if(!f.type.startsWith("image"))return f;try{const im=new Image();im.src=URL.createObjectURL(f);await im.decode();const k=Math.min(1,3000/Math.max(im.naturalWidth,im.naturalHeight));if(k==1&&f.size<3e6&&/jpe?g|png/.test(f.type))return f;const c=document.createElement("canvas");c.width=im.naturalWidth*k;c.height=im.naturalHeight*k;c.getContext("2d").drawImage(im,0,0,c.width,c.height);return await new Promise(r=>c.toBlob(b=>r(b||f),"image/jpeg",.9))}catch(e){return f}}
async function send(f){const say=row(f);try{const b=await small(f);const r=await fetch(T+"/up?name="+encodeURIComponent(f.name||"手机.jpg"),{method:"POST",body:b});if(!r.ok)throw 0;const j=await r.json();if(j.bad)return say("bad","电脑不能读这个",j.bad);say("","传到了，电脑正在读……");for(let i=0;i<150;i++){await new Promise(r=>setTimeout(r,1500));const s=await(await fetch(T+"/see?id="+j.id)).json();if(s.done)return say(s.bad?"bad":"ok",s.title,s.text)}say("ok","传到了","请在电脑看一看。")}catch(e){say("bad","连不到电脑","请看看：电脑的「教会账目」有没有打开？手机和电脑是不是同一个 Wi-Fi？")}}
for(const id of["cam","old"])document.getElementById(id).onchange=async e=>{const fs=[...e.target.files];e.target.value="";for(const f of fs)await send(f)};
</script></body></html>"""


class PhoneLink:
    """在这台电脑开一个小小的网页，只有扫过 QR 的手机知道地址。只收照片，不能看账目"""

    def __init__(self, token, port, got):
        """got(文件, 名称, 编号)：照片传到了；在后台线程里叫，不可以碰窗口和账本"""
        self.token, self.got, self.jobs, self.n, self.seen, self.lock = token, got, {}, 0, 0.0, threading.Lock()
        me = self

        class Page(BaseHTTPRequestHandler):
            timeout = 60

            def log_message(self, format, *args):
                pass

            def out(self, code, body=b"", kind="text/plain; charset=utf-8"):
                if not isinstance(body, bytes):
                    body = json.dumps(body, ensure_ascii=False).encode("utf-8")
                    kind = "application/json; charset=utf-8"
                self.send_response(code)
                for k, v in (("Content-Type", kind), ("Content-Length", str(len(body))), ("Cache-Control", "no-store"), ("X-Content-Type-Options", "nosniff"), ("Referrer-Policy", "no-referrer")):
                    self.send_header(k, v)
                self.end_headers()
                if self.command != "HEAD":
                    self.wfile.write(body)

            def where(self):
                """地址对了才理他。返回后面的部分，不对就是 None"""
                u = urllib.parse.urlsplit(self.path)
                a = u.path.split("/")
                ok = len(a) >= 2 and secrets.compare_digest(a[1].encode("utf-8", "replace"), me.token.encode())
                return ("/".join(a[2:]), urllib.parse.parse_qs(u.query)) if ok else (None, {})

            def do_GET(self):
                at, q = self.where()
                if at is None:
                    return self.out(404)
                me.seen = time.time()
                if at == "":
                    return self.out(200, PHONE_PAGE.replace("@", "/" + me.token).encode("utf-8"), "text/html; charset=utf-8")
                if at == "logo.png":
                    return self.out(200, logo_bytes(), "image/png")
                if at == "m.json":
                    return self.out(200, {"name": "教会账目 拍收据", "short_name": "拍收据", "start_url": "/" + me.token, "display": "standalone", "background_color": "#F6F3FA", "theme_color": "#5B3E86", "icons": [{"src": f"/{me.token}/logo.png", "sizes": "478x448", "type": "image/png"}]})
                if at == "see":
                    return self.out(200, me.jobs.get((q.get("id") or [""])[0], {"done": True, "title": "传到了", "text": "请在电脑看一看。"}))
                self.out(404)

            do_HEAD = do_GET

            def do_POST(self):
                at, q = self.where()
                if at != "up":
                    return self.out(404)
                try:
                    n = int(self.headers.get("Content-Length") or 0)
                except ValueError:
                    n = 0
                if not 0 < n <= 40_000_000:
                    self.close_connection = True
                    return self.out(413)
                me.seen = time.time()
                data = b""
                while len(data) < n:
                    part = self.rfile.read(min(1 << 18, n - len(data)))
                    if not part:
                        return
                    data += part
                kind = what_file(data)
                if not kind:
                    return self.out(200, {"bad": "请传照片或 PDF。"})
                name = re.sub(r"[\x00-\x1f\\/:*?\"<>|]", "", (q.get("name") or ["手机"])[0])[:60] or "手机"
                with me.lock:
                    me.n += 1
                    job = f"{int(time.time())}-{me.n}"
                    for old in list(me.jobs)[:-200]:
                        me.jobs.pop(old, None)
                    me.jobs[job] = {"done": False}
                me.got(data, Path(name).stem + kind, job)
                self.out(200, {"id": job})
        last = None
        for p in (port, 8765, 8766, 8767, 18765, 0):    # 平常用同一个号码，手机存的网址才不会变
            try:
                self.http = ThreadingHTTPServer(("0.0.0.0", p), Page)
                break
            except OSError as e:
                last = e
        else:
            raise last or OSError("打不开")
        self.http.daemon_threads = True
        self.port = self.http.server_address[1]
        threading.Thread(target=self.http.serve_forever, daemon=True).start()

    def url(self, ip):
        return f"http://{ip}:{self.port}/{self.token}"

    def tell(self, job, title, text="", bad=False):
        """让手机看到读得怎样"""
        self.jobs[job] = {"done": True, "title": title, "text": text, "bad": bad}

    def close(self):
        threading.Thread(target=self.http.shutdown, daemon=True).start()


def what_file(b):
    """看开头几个字节，就知道是不是照片（不相信文件的名字）"""
    if b[:3] == b"\xff\xd8\xff":
        return ".jpg"
    if b[:8] == b"\x89PNG\r\n\x1a\n":
        return ".png"
    if b[:5] == b"%PDF-":
        return ".pdf"
    if b[:4] == b"RIFF" and b[8:12] == b"WEBP":
        return ".webp"
    if b[4:8] == b"ftyp" and b[8:12] in (b"heic", b"heix", b"mif1", b"msf1", b"hevc", b"heim", b"heis"):
        return ".heic"
    return ""


# ════════════════════════════════════════════════════════════════
# 九、外观：颜色从教会的标志来。图案都是程序自己画的，不用另外的图片
# ════════════════════════════════════════════════════════════════
BG, PLANE, LINE = "#FFFFFF", "#F6F3FA", "#DCD4E7"       # 白纸、淡紫色的底、细线
INK, SOFT, BAD, GOOD = "#231F20", "#5F5A63", "#B3261E", "#1D7347"     # 字、说明的字、提醒的字、没问题的字
DEEP, LILAC, TINT = "#4A3170", "#9E81BB", "#EDE6F5"     # 深紫、标志的紫、淡紫
GOLD, CREAM = "#FFC11E", "#FFF3D1"                      # 标志的金色、淡金
#            底色、边线、字、滑鼠经过、按下去
SKINS = {
    "main": (PLUM, PLUM, "#FFFFFF", "#6D4C9E", DEEP),
    "gold": (GOLD, GOLD, INK, "#FFD056", "#EFAF00"),
    "plain": (BG, "#BFB3D0", INK, TINT, "#DDD1EC"),
    "soft": (TINT, TINT, DEEP, "#E1D6EE", "#D3C4E6"),
    "bad": (BG, "#E3B7B3", BAD, "#FBECEA", "#F6D9D6"),
    "on": (PLUM, PLUM, "#FFFFFF", PLUM, PLUM),
    "nav": (DEEP, DEEP, "#EFE8F8", "#614690", "#3C2660"),
    "navon": (BG, BG, DEEP, BG, BG),
}


def rgb(h):
    return int(h[1:3], 16), int(h[3:5], 16), int(h[5:7], 16)


def mix(a, b, t):
    """两个颜色混合，t 是第二个颜色占多少"""
    return "#" + "".join(f"{round(x + (y - x) * t):02X}" for x, y in zip(rgb(a), rgb(b)))


def on(c):
    """在这个底色上，用白字还是深色字"""
    r, g, b = rgb(c)
    return "#FFFFFF" if r * 0.3 + g * 0.59 + b * 0.11 < 150 else INK


def png(w, h, data, deep=4):
    """像素 → PNG 图片"""
    row = w * deep
    raw = b"".join(b"\0" + data[i:i + row] for i in range(0, row * h, row))
    part = lambda k, d: struct.pack(">I", len(d)) + k + d + struct.pack(">I", zlib.crc32(k + d))
    return b"\x89PNG\r\n\x1a\n" + part(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 6 if deep == 4 else 2, 0, 0, 0)) + part(b"IDAT", zlib.compress(raw, 1)) + part(b"IEND", b"")


def round_png(w, h, r, fill, line=None, thick=0.0, back="#FFFFFF"):
    """圆角的长方形，边缘平滑。只有四个角要一点一点算，中间每一行都一样。
    角落直接填上后面的底色，不用半透明，Windows 画起来快很多"""
    f, g, u = rgb(fill), rgb(line or fill), rgb(back)

    def dot(x, y):
        dx, dy = max(r - x - 0.5, x + 0.5 - w + r, 0), max(r - y - 0.5, y + 0.5 - h + r, 0)
        d = r - math.hypot(dx, dy) if dx and dy else min(x + 0.5, w - x - 0.5, y + 0.5, h - y - 0.5)
        a, b = min(1, max(0, d + 0.5)), min(1, max(0, d - thick + 0.5)) if thick else 1
        return bytes(round(v + (q + (p - q) * b - v) * a) for p, q, v in zip(f, g, u))
    e = min(w // 2, math.ceil(max(r, thick)) + 1)

    def row(y):
        left = b"".join(dot(x, y) for x in range(e))
        right = b"".join(dot(x, y) for x in range(w - e, w))
        return left + dot(w // 2, y) * (w - 2 * e) + right
    k = min(h // 2, math.ceil(max(r, thick)) + 1)
    return png(w, h, b"".join(row(y) for y in range(k)) + row(h // 2) * (h - 2 * k) + b"".join(row(y) for y in range(h - k, h)), 3)


# 图示：24 × 24 的格子，每一笔是一串点；"o" 是圆（圆心、半径、从几度到几度）
ICONS = {
    "pen": [(4, 20, 5, 15.6, 16, 4.6, 19.4, 8, 8.4, 19, 4, 20), (13.6, 7, 17, 10.4)],
    "book": [(12, 6.6, 9.5, 5.2, 6.4, 4.6, 3, 4.6, 3, 18.4, 6.4, 18.4, 9.5, 19, 12, 20.4, 14.5, 19, 17.6, 18.4, 21, 18.4, 21, 4.6, 17.6, 4.6, 14.5, 5.2, 12, 6.6, 12, 20.4)],
    "report": [(5.5, 3, 14, 3, 18.5, 7.5, 18.5, 21, 5.5, 21, 5.5, 3), (13.8, 3.2, 13.8, 7.7, 18.3, 7.7), (9, 17, 9, 14.6), (12, 17, 12, 11.4), (15, 17, 15, 13.2)],
    "chart": [(4, 4, 4, 20, 20, 20), (8.4, 16, 8.4, 12.4), (12.8, 16, 12.8, 7.6), (17.2, 16, 17.2, 10.4)],
    "clock": [("o", 12, 12, 8.8, 0, 360), (12, 7.2, 12, 12, 15.2, 14)],
    "slide": [(4, 6, 12.4, 6), (17.6, 6, 20, 6), ("o", 15, 6, 2.4, 0, 360), (4, 12, 6.4, 12), (11.6, 12, 20, 12), ("o", 9, 12, 2.4, 0, 360), (4, 18, 12.4, 18), (17.6, 18, 20, 18), ("o", 15, 18, 2.4, 0, 360)],
    "help": [("o", 12, 12, 9, 0, 360), (9.3, 9.4, 9.8, 8, 11, 7.1, 12.5, 7, 13.9, 7.7, 14.5, 9, 14.2, 10.3, 13, 11.4, 12.1, 12.3, 12, 13.6), (12, 16.7, 12, 16.7)],
    "receipt": [(6, 3, 6, 21, 8, 19.6, 10, 21, 12, 19.6, 14, 21, 16, 19.6, 18, 21, 18, 3, 16, 4.4, 14, 3, 12, 4.4, 10, 3, 8, 4.4, 6, 3), (9.2, 9, 14.8, 9), (9.2, 13, 14.8, 13)],
    "letter": [(3, 5.6, 21, 5.6, 21, 18.8, 3, 18.8, 3, 5.6), (3.4, 6.4, 12, 13, 20.6, 6.4)],
    "chat": [(5.2, 4.6, 18.8, 4.6, 20.6, 6.4, 20.6, 14.6, 18.8, 16.4, 11.4, 16.4, 7, 20.6, 7, 16.4, 5.2, 16.4, 3.4, 14.6, 3.4, 6.4, 5.2, 4.6), (8.4, 10.5, 8.4, 10.5), (12, 10.5, 12, 10.5), (15.6, 10.5, 15.6, 10.5)],
    "cup": [(5, 9, 5, 15.6, 6.8, 18.8, 14.2, 18.8, 16, 15.6, 16, 9, 5, 9), (16, 10.6, 18.4, 10.6, 20, 12, 20, 13.2, 18.4, 14.6, 16, 14.6), (8.6, 6, 8.6, 3.6), (12.4, 6, 12.4, 3.6)],
    "folder": [(3.4, 19, 3.4, 5.4, 9.4, 5.4, 11.6, 8, 20.6, 8, 20.6, 19, 3.4, 19)],
    "plus": [(12, 5, 12, 19), (5, 12, 19, 12)], "minus": [(5, 12, 19, 12)], "check": [(4.8, 12.6, 9.8, 17.6, 19.4, 7)],
    "left": [(14.6, 5.4, 8, 12, 14.6, 18.6)], "right": [(9.4, 5.4, 16, 12, 9.4, 18.6)], "down": [(6, 9.4, 12, 15.4, 18, 9.4)], "up": [(12, 19, 12, 5.4), (6.4, 11, 12, 5.4, 17.6, 11)],
    "bin": [(4.4, 6.4, 19.6, 6.4), (9, 6.2, 9, 3.8, 15, 3.8, 15, 6.2), (6.4, 6.6, 7.2, 20.2, 16.8, 20.2, 17.6, 6.6), (10.2, 10.4, 10.4, 16.4), (13.8, 10.4, 13.6, 16.4)],
    "back": [(8, 5, 4, 9, 8, 13), (4, 9, 14.6, 9, 18, 10.4, 19.6, 13.8, 18, 17.4, 14.6, 18.8, 10, 18.8)],
    "turn": [("o", 12, 12.6, 7.6, -50, 230), (12.4, 3, 16.8, 6.4, 12.8, 10)],
    "again": [("o", 12, 12, 8, 20, 170), ("o", 12, 12, 8, 200, 350), (20.4, 4.8, 19.8, 9.4, 15.4, 8.8), (3.6, 19.2, 4.2, 14.6, 8.6, 15.2)],
    "find": [("o", 10.4, 10.4, 6.6, 0, 360), (15.4, 15.4, 20.4, 20.4)],
    "in": [("o", 10.4, 10.4, 6.6, 0, 360), (15.4, 15.4, 20.4, 20.4), (7.6, 10.4, 13.2, 10.4), (10.4, 7.6, 10.4, 13.2)],
    "out": [("o", 10.4, 10.4, 6.6, 0, 360), (15.4, 15.4, 20.4, 20.4), (7.6, 10.4, 13.2, 10.4)],
    "key": [("o", 8, 15.6, 4.2, 0, 360), (11, 12.6, 19.6, 4), (15.6, 8, 18.8, 11.2)],
    "sheet": [(4, 4, 20, 4, 20, 20, 4, 20, 4, 4), (4, 9.4, 20, 9.4), (4, 14.8, 20, 14.8), (10, 4, 10, 20)],
    "off": [("o", 12, 12.6, 8, -55, 235), (12, 3.4, 12, 11.6)],
    "camera": [(3, 8, 7, 8, 8.8, 5, 15.2, 5, 17, 8, 21, 8, 21, 19, 3, 19, 3, 8), ("o", 12, 13.2, 3.6, 0, 360)],
    "photo": [(3.4, 4.6, 20.6, 4.6, 20.6, 19.4, 3.4, 19.4, 3.4, 4.6), (3.8, 16.4, 9, 11, 13, 15, 15.6, 12.8, 20.2, 17), ("o", 15.4, 8.8, 1.3, 0, 360)],
    "phone": [(7, 2.8, 17, 2.8, 17, 21.2, 7, 21.2, 7, 2.8), (11, 18.2, 13, 18.2)],
    "mic": [(9.4, 6, 9.4, 11.6), (14.6, 6, 14.6, 11.6), ("o", 12, 6, 2.6, 180, 360), ("o", 12, 11.6, 2.6, 0, 180), ("o", 12, 11.4, 5.8, 10, 170), (12, 17.4, 12, 20.8), (8.6, 20.8, 15.4, 20.8)],
    "sound": [(3.6, 9.4, 7, 9.4, 11.4, 5.4, 11.4, 18.6, 7, 14.6, 3.6, 14.6, 3.6, 9.4), ("o", 12.6, 12, 3.4, -50, 50), ("o", 12.6, 12, 7, -50, 50)],
    "stop": [(6.4, 6.4, 17.6, 6.4, 17.6, 17.6, 6.4, 17.6, 6.4, 6.4)],
    "give": [(3.4, 12.4, 7.4, 12.4, 10.6, 15, 14, 15), (14, 15, 19.8, 11.6, 20.8, 13, 13.6, 19.6, 3.4, 18.4), (12, 9.6, 8.6, 6.2, 8.8, 4.2, 10.6, 3.6, 12, 5.2, 13.4, 3.6, 15.2, 4.2, 15.4, 6.2, 12, 9.6)],
    "month": [(4, 5.4, 20, 5.4, 20, 20, 4, 20, 4, 5.4), (4, 10, 20, 10), (8.4, 3.2, 8.4, 7), (15.6, 3.2, 15.6, 7), (8.4, 14.8, 11, 17.2, 15.8, 12.6)],
    "wallet": [(3.6, 7, 18.4, 7, 18.4, 4.6, 5.6, 4.6, 3.6, 7), (3.6, 7, 3.6, 19.4, 20.4, 19.4, 20.4, 9, 18.4, 7), (20.4, 12, 15.4, 12, 15.4, 16, 20.4, 16)],
    "home": [(3.4, 11.6, 12, 4, 20.6, 11.6), (6, 9.6, 6, 20, 18, 20, 18, 9.6), (10, 20, 10, 14.4, 14, 14.4, 14, 20)],
    "print": [(7, 9, 7, 3.4, 17, 3.4, 17, 9), (7, 17, 3.6, 17, 3.6, 9, 20.4, 9, 20.4, 17, 17, 17), (7, 14, 17, 14, 17, 20.6, 7, 20.6, 7, 14)],
}


def icon_png(name, size, color):
    """把图示画成平滑的线条"""
    k, hw, mask = size / 24, max(0.75, size / 24 * 0.95), bytearray(size * size)
    for s in ICONS[name]:
        if s[0] == "o":
            _, cx, cy, r, a0, a1 = s
            n = max(8, round(r * k * abs(a1 - a0) / 90))
            s = [v for i in range(n + 1) for v in (cx + r * math.cos(math.radians(a0 + (a1 - a0) * i / n)), cy + r * math.sin(math.radians(a0 + (a1 - a0) * i / n)))]
        p = [(s[i] * k, s[i + 1] * k) for i in range(0, len(s), 2)]
        for (x0, y0), (x1, y1) in zip(p, p[1:]):
            dx, dy = x1 - x0, y1 - y0
            q = dx * dx + dy * dy
            for y in range(max(0, int(min(y0, y1) - hw - 1)), min(size, int(max(y0, y1) + hw + 2))):
                for x in range(max(0, int(min(x0, x1) - hw - 1)), min(size, int(max(x0, x1) + hw + 2))):
                    t = min(1, max(0, ((x + 0.5 - x0) * dx + (y + 0.5 - y0) * dy) / q)) if q else 0
                    a = hw + 0.5 - math.hypot(x + 0.5 - x0 - t * dx, y + 0.5 - y0 - t * dy)
                    if a > 0:
                        i = y * size + x
                        mask[i] = max(mask[i], 255 if a >= 1 else int(a * 255))
    c = bytes(rgb(color))
    return png(size, size, b"".join(c + mask[i:i + 1] for i in range(size * size)))


def logo_png(high):
    """教会标志缩小到这个高度（只是缩小，不改样子）。原图四边的白边不占位置。返回（图，宽，高）"""
    raw = logo_bytes()
    if not raw:
        return None
    w, h, rows = png_rows(raw)
    x0, y0, x1, y1 = 48, 78, 432, 334                   # 有图案的地方
    k = (y1 - y0) / high
    W, out = max(1, round((x1 - x0) / k)), bytearray()
    for y in range(high):                               # 把每一小格里的点平均，边缘才会平滑
        a, b = y0 + y * k, y0 + (y + 1) * k
        ys = [(j, min(b, j + 1) - max(a, j)) for j in range(int(a), min(h, math.ceil(b)))]
        for x in range(W):
            c, d = x0 + x * k, x0 + (x + 1) * k
            r = g = u = s = 0.0
            for j, p in ys:
                row = rows[j]
                for i in range(int(c), min(w, math.ceil(d))):
                    q = p * (min(d, i + 1) - max(c, i))
                    r, g, u, s = r + row[i * 3] * q, g + row[i * 3 + 1] * q, u + row[i * 3 + 2] * q, s + q
            out += bytes((min(255, round(r / s)), min(255, round(g / s)), min(255, round(u / s))))
    return png(W, high, bytes(out), 3), W, high


def png_rows(raw):
    """打开标志的 PNG（只处理这一张用到的格式），返回宽、高和每一行的 RGB"""
    at, dat, w, h, kind = 8, b"", 0, 0, 2
    while at < len(raw):
        n, k = struct.unpack(">I4s", raw[at:at + 8])
        body = raw[at + 8:at + 8 + n]
        if k == b"IHDR":
            w, h, _, kind = struct.unpack(">IIBB", body[:10])
        elif k == b"IDAT":
            dat += body
        at += 12 + n
    deep = {2: 3, 6: 4}[kind]
    data, rows, last = zlib.decompress(dat), [], bytearray(w * deep)
    for y in range(h):
        i = y * (w * deep + 1)
        f, row = data[i], bytearray(data[i + 1:i + 1 + w * deep])
        for x in range(w * deep):
            a = row[x - deep] if x >= deep else 0
            b = last[x]
            if f == 1:
                row[x] = (row[x] + a) & 255
            elif f == 2:
                row[x] = (row[x] + b) & 255
            elif f == 3:
                row[x] = (row[x] + (a + b) // 2) & 255
            elif f == 4:
                c = last[x - deep] if x >= deep else 0
                p = a + b - c
                pa, pb, pc = abs(p - a), abs(p - b), abs(p - c)
                row[x] = (row[x] + (a if pa <= pb and pa <= pc else b if pb <= pc else c)) & 255
        last = row
        rows.append(row if deep == 3 else bytes(v for i in range(0, len(row), 4) for v in row[i:i + 3]))
    return w, h, rows


# ════════════════════════════════════════════════════════════════
# 十、安装组件（第一次使用时）
# ════════════════════════════════════════════════════════════════
NEED = {"PIL": "pillow>=10", "xlsxwriter": "XlsxWriter>=3.1,<4", "rapidocr": "rapidocr>=3.10,<4", "onnxruntime": "onnxruntime>=1.20,<2", "pypdfium2": "pypdfium2>=4.30,<6"}
NICE = {"pillow_heif": "pillow-heif>=0.18"}       # 读 iPhone 的 HEIC 照片，装不到也没关系


def lacking(names=NEED):
    return [n for n in names if importlib.util.find_spec(n) is None]


def quiet() -> Any:
    """Windows：在后面运行，不要跳出黑色的窗口"""
    return {"creationflags": 0x08000000} if os.name == "nt" else {}


def pip_install(specs, tell):
    """用 pip 安装。tell(文字) 用来显示进度。成功返回空字串，失败返回原因。"""
    if importlib.util.find_spec("pip") is None:
        subprocess.run([sys.executable, "-m", "ensurepip", "--default-pip"], capture_output=True, **quiet())
    cmd = [sys.executable, "-m", "pip", "install", "--no-input", "--disable-pip-version-check", "--prefer-binary"]
    log = []
    for more in ([], ["--user", "--break-system-packages"]):
        log = []
        p = subprocess.Popen(cmd + more + specs, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, encoding="utf-8", errors="replace", **quiet())
        for line in p.stdout or ():
            log.append(line.rstrip())
            if line.startswith(("Collecting", "Downloading", "Installing", "  Downloading")):
                tell(line.strip()[:70])
        if p.wait() == 0:
            u = site.getusersitepackages()
            if os.path.isdir(u) and u not in sys.path:
                site.addsitedir(u)
            importlib.invalidate_caches()
            return ""
        if "externally-managed" not in "\n".join(log):
            break
    return "\n".join(log[-8:]) or "没有原因"


def why_not(log):
    """把安装失败的原因说成人话"""
    v = sys.version_info
    if re.search(r"getaddrinfo|Temporary failure|timed out|NewConnection|Max retries|ConnectionError|Connection (broken|reset|refused)", log):
        return "连不上网络。请检查网络，然后再试一次。"
    if struct.calcsize("P") == 4:
        return "这台电脑装的是 32 位的 Python。请从 python.org 安装 64 位的 Python 3.14。"
    if v >= (3, 15):
        return f"这台电脑的 Python 是 {v[0]}.{v[1]}，太新了，读收据的组件可能还不支持。请从 python.org 安装 Python 3.14，再用它打开这个程序。"
    if v < (3, 10):
        return f"这台电脑的 Python 是 {v[0]}.{v[1]}，太旧了。请从 python.org 安装 Python 3.14。"
    if "No space left" in log:
        return "电脑的空间不够，请清出至少 1 GB。"
    return "安装没有成功。请把下面这段文字拍给家人看。"


# ════════════════════════════════════════════════════════════════
# 十一、窗口
# ════════════════════════════════════════════════════════════════
HELP = """每个主日
1.  按「写奉献」，把点好的数目写进去。下面可以帮你数现金。
2.  有收据、转账或电子钱包的图，按「电脑里的照片」。可以一次选很多张。
3.  按「开始检查」。左边是照片，右边是读出来的内容。对了就按「没有错」，会自动跳到下一张。
没有检查过的，不会算进报告里。

用说的，不用打字
•  按上面的「跟我说话」，慢慢说。例如「昨天买圣诞节的装饰，六十八块，付现金」，或者「上个月电费多少」。
•  小帮手会用华语回答。它问「要我做给你看吗」，你说「好」，它就在画面上指给你看。
•  第一次要下载声音和 AI，全部免费，不用钥匙，以后不用网络。
•  在「每月报告」按「读给我听」，它会把这个月的账念给你听。

不会写的时候
•  每一格旁边都有「？」，按一下就告诉你那一格写什么。
•  按「问小帮手」，用自己的话写一句，例如「昨天买圣诞节的装饰，68 块，付现金」。
•  小帮手会说要选什么。按「照这样填」，它就帮你填，你看过没有错才存起来。

累了想休息的时候
•  写到一半的会自动存起来，关掉程序也不会不见。
•  按右上角的「先休息」，再按「关掉程序」。
•  下次打开，在「首页」按「继续写」或「开始检查」。

Petty Cash
•  从教会账拿钱给 Petty Cash：按「自己写一笔」，选「给教会 Petty Cash」。写一次，两本账都会写好。
•  用 Petty Cash 买东西：账本选那一本 Petty Cash。
•  「首页」下面看得到每一本还有多少钱。红色就是用过头了。

每个月底
1.  把「等你检查」的都看完。
2.  按「每月固定开销」，把薪资、租金、水电写好。
3.  按「每月报告」，看「现在剩下」跟银行的钱一样不一样。
4.  按「做成 Excel」，打印出来，请人签名。「给牧师看」那一页字最大。

写错或删错的时候
•  按「账本」，点两下那一笔，就可以改。
•  按「记录」，看得到哪一天做了什么。删错的可以拿回来，改错的可以改回去。

付款单（Payment Voucher）
•  按「付款单」，写付给谁、多少钱，就做成跟教会原来一样的付款单。
•  已经写进账本的，在「账本」点那一笔，再按「付款单」。

怎样拍照读得最准
•  一张照片只拍一张收据，四个角都要拍到。
•  把收据压平，光线要亮，不要有影子和反光。
•  转账和电子钱包：在手机打开「成功」的那一页，截图最清楚。
•  手写的收据和褪色的收据常常读错，请自己写。

小窍门
•  同一家店检查过一次，下次会自动填上你用过的名称和用途。
•  数目可以写成 10+20+50，程序会帮你加。
•  日期写 22/12 就可以，年份会自动补上。

资料放在哪里
在「文档」里的「教会账目」资料夹。按「设置」，再按「打开资料夹」就看到。
照片、声音和 AI 都在这台电脑里面跑，不会把账目传到网络上。
每个月请把整个「教会账目」资料夹复制到 U 盘一次。
程序每天也会在「备份」里自动留一份。
"""


def bind_wheel(widget, target):
    """滑鼠滚轮 / 触控板"""
    def go(e):
        d = -1 if getattr(e, "num", 0) == 4 else 1 if getattr(e, "num", 0) == 5 else -e.delta / (3 if sys.platform == "darwin" else 120)
        glide(target, d * widget.winfo_fpixels("1i"))
        return "break"
    for ev in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
        widget.bind(ev, go)


def glide(cv, d):
    """滑过去，不是一格一格跳。电脑慢的话就直接到，不会拖"""
    box = cv.bbox("all")
    high, most = (box[3], box[3] - cv.winfo_height()) if box else (1, 0)
    if most <= 0:
        return
    now, busy = cv.canvasy(0), getattr(cv, "to", None) is not None
    cv.to = min(most, max(0, (cv.to if busy else now) + d))

    def step():
        if not cv.winfo_exists() or cv.to is None:
            return
        y = cv.canvasy(0)
        left, t = cv.to - y, time.perf_counter()
        near = abs(left) < 3
        cv.yview_moveto((cv.to if near else y + left * 0.34) / high)
        cv.update_idletasks()
        if near:
            cv.to = None
        elif time.perf_counter() - t > 0.03:
            cv.yview_moveto(cv.to / high)
            cv.to = None
        else:
            cv.after(9, step)
    if not busy:
        step()


class Words(tk.Label):
    """会自己换行的文字：句号、逗号不会跑到一行的开头，英文字和数字不会被切开"""
    size: dict = {}

    def __init__(self, parent, room=0, text="", **k):
        super().__init__(parent, **k)
        self.room = room
        self.configure(text=text)

    def configure(self, cnf=None, **k) -> Any:
        if k.get("text") and self.room:
            k.update(text=self.fold(str(k["text"])), wraplength=round(self.room * 1.08))
        return super().configure(cnf, **k)

    def wide(self, s):
        key = (str(self["font"]), s)
        if key not in self.size:
            self.size[key] = int(self.tk.call("font", "measure", self["font"], s))
        return self.size[key]

    def fold(self, text):
        out = []
        for para in text.split("\n"):
            m = re.match(r"(•|\d+\.)\s+", para)           # 有编号的，第二行跟第一行的字对齐
            pad = " " * round(self.wide(m[0]) / max(1, self.wide(" "))) if m else ""
            row, used = [], 0
            for t in re.findall(r"[^\s\u2e80-\uffff]+|\s+|[\u2e80-\uffff]", para):
                row.append(t)
                used += self.wide(t)
                if used > self.room and len(row) > 2 and not t.isspace():
                    i = len(row) - 1
                    while i > 1 and (row[i] in "。，、；：！？」』）》" or row[i - 1] in "「『（《"):
                        i -= 1                          # 带一个字到下一行，标点就不会在行首
                    out.append("".join(row[:i]).rstrip())
                    row = [pad] * bool(pad) + row[i:]
                    used = sum(self.wide(x) for x in row)
            out.append("".join(row))
        return "\n".join(out)


class Scroll(ttk.Frame):
    """内容太长时可以上下滚动的框；内容放在 .body 里"""

    def __init__(self, parent, bg=BG):
        super().__init__(parent)
        self.cv: Any = tk.Canvas(self, bg=bg, highlightthickness=0, yscrollincrement=1)
        self.bar = ttk.Scrollbar(self, command=self.cv.yview)
        self.body = tk.Frame(self.cv, bg=bg)
        self.win = self.cv.create_window(0, 0, window=self.body, anchor="nw")
        self.cv.configure(yscrollcommand=self._show)
        self.cv.pack(side="left", fill="both", expand=True)
        self.body.bind("<Configure>", self._size)
        self.cv.bind("<Configure>", lambda e: self.cv.itemconfigure(self.win, width=e.width))

    def _size(self, e):
        self.cv.configure(scrollregion=self.cv.bbox("all"), height=min(self.body.winfo_reqheight(), 4000))
        if self.cv.canvasy(0) + self.cv.winfo_height() > e.height:          # 内容变短了，不要停在空白的地方
            self.cv.yview_moveto(max(0, e.height - self.cv.winfo_height()) / max(1, e.height))

    def _show(self, a, b):
        self.bar.set(a, b)
        if float(a) > 0 or float(b) < 1:
            if not self.bar.winfo_manager():
                self.bar.pack(side="right", fill="y", before=self.cv)
        elif self.bar.winfo_manager() and self.body.winfo_reqheight() + 90 < self.cv.winfo_height():
            self.bar.pack_forget()                      # 差很多才收起来，不然文字换行会让它一直出现又不见

    def wheel(self):
        def walk(w):
            if not isinstance(w, (tk.Text, ttk.Treeview)):
                bind_wheel(w, self.cv)
            if isinstance(w, (ttk.Entry, tk.Text)):
                w.bind("<FocusIn>", lambda e: self.see(e.widget))
            for c in w.winfo_children():
                walk(c)
        walk(self)

    def see(self, w):
        """用 Tab 跳到看不见的格子时，自动滚过去"""
        all_, view = self.body.winfo_height(), self.cv.winfo_height()
        y = w.winfo_rooty() - self.body.winfo_rooty()
        top = self.cv.canvasy(0)
        if all_ > view and (y < top or y + w.winfo_height() > top + view):
            self.cv.yview_moveto(max(0, y - view / 3) / all_)


class Lines(tk.Canvas):
    """只给看的表格：直接画上去，换页和滚动才会顺。
    每一行：（格子, 字大一点, 粗体, 颜色, 底色, 上下留多少, 上面的线）"""

    def __init__(self, app, parent, rows, col):
        super().__init__(parent, bg=parent["bg"], highlightthickness=0, bd=0, height=10)
        self.app, self.rows, self.col, self.w = app, rows, col, 0
        self.bind("<Configure>", lambda e: self.draw(e.width) if abs(e.width - self.w) > 1 and e.width > col * 3 else None)

    def draw(self, w):
        S, y, self.w = self.app.S, 0, w
        self.delete("all")
        for cells, add, bold, fg, bg, pad, top in self.rows:
            ft = self.app.font(add, bold)
            room = w - self.col * (len(cells) - 1) - S(16)
            n = max(1, math.ceil(ft.measure(cells[0]) / max(1, room)))
            h = ft.metrics("linespace") * n + 2 * S(pad)
            if top:
                self.create_rectangle(0, y, w, y + S(2), fill=top, width=0)
                y += S(2)
            if bg != self["bg"]:
                self.create_rectangle(0, y, w, y + h, fill=bg, width=0)
            for i, v in enumerate(cells):
                if v != "" and v is not None:
                    red = isinstance(v, int) and v < 0
                    x = S(8) if i == 0 else w - self.col * (len(cells) - 1 - i) - S(8)
                    self.create_text(x, y + h / 2, text=rm(v) if isinstance(v, int) else v, font=ft, fill=BAD if red else fg, anchor="w" if i == 0 else "e", width=room if i == 0 and n > 1 else 0)
            y += h
        self.configure(height=y)


class Chips(tk.Frame):
    """一排按钮，选一个（代替下拉选单，一看就看到有什么可以选）"""

    def __init__(self, app, parent, var, values, room, size="s", command=None, names=None):
        super().__init__(parent, bg=parent["bg"])
        self.app, self.var, self.room, self.size_, self.command, self.names = app, var, room, size, command, names or {}
        self.b: dict = {}
        self.fill(values)
        var.trace_add("write", lambda *a: self.show() if self.winfo_exists() else None)

    def fill(self, values):
        self.values = list(values)
        for c in self.winfo_children():
            c.destroy()
        self.b = {}
        f, used, S = None, 0, self.app.S
        ft = self.app.font(0, False)
        for v in self.values:
            text = self.names.get(v, v)
            w = ft.measure(text) + S(32)
            if f is None or used + w > self.room:
                f, used = tk.Frame(self, bg=self["bg"]), 0
                f.pack(anchor="w", pady=S(2))
            used += w + S(6)
            b = self.b[v] = self.app.btn(f, text, lambda v=v: self.pick(v), "soft", size=self.size_)
            b.pack(side="left", padx=(0, S(6)))
        self.show()

    def pick(self, v):
        self.var.set(v)
        if self.command:
            self.command()

    def show(self):
        now = self.var.get()
        for v, b in self.b.items():
            b.configure(style=self.app.skin("on" if v == now else "soft", self["bg"], self.size_))


class Tile(ttk.Frame):
    """首页的大按钮：图示、一句话、一行说明"""

    def __init__(self, app, parent, kind, icon, title, text, command, big=False):
        self.app, self.kind, self.bg0, self.command = app, kind, parent["bg"], command
        super().__init__(parent, style=app.card(SKINS[kind][0], SKINS[kind][1], self.bg0), padding=(app.S(16), app.S(12)), takefocus=1, cursor="hand2")
        fill, _, fg, _, _ = SKINS[kind]
        fg2 = "#EFE8F8" if fg == "#FFFFFF" else mix(fg, fill, 0.18)
        i = tk.Label(self, image=app.icon(icon, 38 if big else 32, fg), bg=fill)
        i.grid(row=0, column=0, rowspan=2, padx=(0, app.S(14)), sticky="n", pady=(app.S(3), 0))
        a = app.label(self, title, 4 if big else 3, True, fg=fg, bg=fill)
        a.grid(row=0, column=1, sticky="w")
        b = self.b = app.label(self, text, 0, fg=fg2, bg=fill)
        b.grid(row=1, column=1, sticky="nw")
        self.columnconfigure(1, weight=1)
        self.kids = [i, a, b]
        for w in (self, *self.kids):
            w.bind("<Button-1>", lambda e: self.invoke())
            w.bind("<Enter>", lambda e: self.paint(3))
            w.bind("<Leave>", lambda e: self.paint(0))
        self.bind("<Return>", lambda e: self.invoke())
        self.bind("<space>", lambda e: self.invoke())
        self.bind("<FocusIn>", lambda e: self.paint(3))
        self.bind("<FocusOut>", lambda e: self.paint(0))
        self.bind("<Configure>", self.fit)
        self.text, self.last = text, 0

    def fit(self, e):
        w = e.width - self.app.S(90)
        if abs(w - self.last) > 24 and w > 60:
            self.last = w
            self.b.room = w
            self.b.configure(text=self.text)

    def paint(self, n):
        c = SKINS[self.kind][n]
        self.configure(style=self.app.card(c, SKINS[self.kind][1], self.bg0))
        for k in self.kids:
            k.configure(bg=c)

    def invoke(self):
        self.command()


class App(tk.Tk):
    def __init__(self, folder):
        super().__init__()
        self.withdraw()
        self.book = Book(folder)
        self.today_ym = dt.date.today().isoformat()[:7]
        dpi = 1 if sys.platform == "darwin" else max(1, self.winfo_fpixels("1i") / 96)
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        room = min(sw / dpi / 1240, sh / dpi / 760)     # 屏幕有多大，字就可以放多大
        self.zoom = {"标准": 1.0, "大": 1.15, "特大": 1.3}.get(self.book.get("size", "")) or (1.15 if room >= 1.03 else 1.0)
        self.k = dpi * self.zoom
        self.pics: dict = {}
        self.fonts: dict = {}
        self.skins: set = set()
        self.style()
        self.title(APP)
        self.configure(bg=PLANE)
        w, h = min(self.S(1210), int(sw * 0.97)), min(self.S(800), int(sh * 0.9))
        self.geometry(f"{w}x{h}+{max(0, (sw - w) // 2)}+{max(0, (sh - h) // 3)}")
        self.minsize(min(w, self.S(900)), min(h, self.S(520)))
        self.w0, self.h0 = w, h
        self.todo, self.done = queue.Queue(), queue.Queue()
        self.total = self.count = 0
        self.notes, self.stop, self.lined, self.at = [], False, set(), ""
        gc.disable()             # 窗口的东西只能由主线程清理，所以改成在 poll 里定时清理
        self.swept = time.monotonic()
        self.mine = bank_names(self.book)
        if self.book.empty() and OLD:
            self.book.load_old()
        self.build()
        self.go("首页")
        self.protocol("WM_DELETE_WINDOW", self.leave)
        self.face()
        self.deiconify()
        threading.Thread(target=self.reader, daemon=True).start()
        self.tick = self.after(150, self.poll)
        if self.book.get("phone_ok") and not lacking():
            try:                                        # 以前连过手机：自动打开，手机一按就能传
                self.phone_start()
            except OSError:
                traceback.print_exc()
        if OLD and not self.book.get("old_in") and not self.book.get("old_no"):
            self.after(600, self.ask_old)

    # ---- 外观 ----
    def S(self, n):
        return round(n * self.k)

    def F(self, add=0, bold=False):
        return (self.family, self.base + add, "bold" if bold else "normal")

    def font(self, add=0, bold=False):
        k = (add, bold)
        if k not in self.fonts:
            self.fonts[k] = font.Font(self, font=self.F(add, bold))
        return self.fonts[k]

    def pic(self, key, make):
        """画好的小图留着，用过的不用再画"""
        if key not in self.pics:
            self.pics[key] = tk.PhotoImage(master=self, data=make())
        return self.pics[key]

    def icon(self, name, size=22, color=INK):
        return self.pic((name, size, color), lambda: icon_png(name, self.S(size), color))

    def skin(self, kind, bg, size=""):
        """圆角按钮的样子。size：空白是平常，s 是小的，b 是大的，n 是左边的选单"""
        name = f"{kind}{bg[1:]}{size}.TButton"
        if name not in self.skins:
            self.skins.add(name)
            fill, line, fg, over, down = SKINS[kind]
            S, r, st, thick = self.S, self.S(10), ttk.Style(self), max(1.0, self.k)
            box = lambda f, l, t=thick: self.pic(("box", f, l, bg, t), lambda: round_png(2 * r + 90, 2 * r + 30, r, f, l, t if l != f else 0, bg))
            ring = GOLD if kind in ("main", "on", "nav") else PLUM
            st.element_create(name + ".box", "image", box(fill, line), ("disabled", box(mix(fill, bg, 0.6), mix(line, bg, 0.6))), ("pressed", box(down, line if line != fill else down)),
                              ("active", box(over, line if line != fill else over)), ("focus", box(fill, ring, thick * 2)), border=r, padding=0, sticky="nsew", width=2 * r, height=2 * r)
            st.layout(name, [(name + ".box", {"sticky": "nsew", "children": [("Button.padding", {"sticky": "nsew", "children": [("Button.label", {"sticky": "nsew"})]})]})])
            pad = {"": (S(16), S(9)), "s": (S(12), S(6)), "b": (S(22), S(13)), "n": (S(12), S(11)), "q": (S(9), S(5))}[size]
            st.configure(name, background=bg, foreground=fg, width=0, padding=pad, anchor="w" if size == "n" else "center", font=self.F({"b": 2, "n": 1, "q": -1}.get(size, 0), kind in ("main", "gold", "on", "navon") or size == "b"), borderwidth=0)
            st.map(name, background=[("active", bg)], foreground=[("disabled", mix(fg, bg, 0.5))])
        return name

    def card(self, fill=BG, line=LINE, bg=PLANE):
        """圆角的卡片"""
        name = f"c{fill[1:]}{line[1:]}{bg[1:]}.TFrame"
        if name not in self.skins:
            self.skins.add(name)
            r, st = self.S(14), ttk.Style(self)
            im = self.pic(("card", fill, line, bg), lambda: round_png(2 * r + 320, 2 * r + 160, r, fill, line, max(1.0, self.k) if line != fill else 0, bg))
            st.element_create(name + ".box", "image", im, border=r, padding=0, sticky="nsew", width=2 * r, height=2 * r)
            st.layout(name, [(name + ".box", {"sticky": "nsew"})])
            st.configure(name, background=bg, borderwidth=0)
        return name

    def btn(self, parent, text, command=None, kind="plain", icon="", size="", **k):
        fg, n = SKINS[kind][2], 26 if size in ("b", "n") else 18 if size in ("s", "q") else 20
        more = {"image": self.icon(icon, n, fg), "compound": "left"} if icon else {}
        return ttk.Button(parent, text=(" " + text) if icon and text else text, command=command or (lambda: None), style=self.skin(kind, parent["bg"], size), **more, **k)

    def box(self, parent, pad=16, fill=BG, line=LINE):
        """一张卡片。返回（外框，里面放东西的地方）"""
        c = ttk.Frame(parent, style=self.card(fill, line, parent["bg"]), padding=self.S(pad))
        f = tk.Frame(c, bg=fill)
        f.pack(fill="both", expand=True)
        return c, f

    def style(self):
        have = set(font.families(self))
        self.family = next((n for n in ("Microsoft YaHei UI", "Microsoft YaHei", "PingFang SC", "Hiragino Sans GB", "Noto Sans CJK SC", "Noto Sans SC", "WenQuanYi Micro Hei") if n in have), "TkDefaultFont")
        self.base = round((15 if sys.platform == "darwin" else 12) * self.zoom)
        S, st = self.S, ttk.Style(self)
        st.theme_use("clam")
        st.configure(".", font=self.F(), background=BG, foreground=INK, bordercolor=LINE, lightcolor=BG, darkcolor=BG, troughcolor=PLANE, focuscolor=PLUM)
        r = S(9)
        for bg in (BG, PLANE, TINT, CREAM):
            n = f"f{bg[1:]}"
            box = lambda l, t: self.pic(("field", l, bg, t), lambda: round_png(2 * r + 200, 2 * r + 24, r, "#FFFFFF", l, t, bg))
            st.element_create(n + ".field", "image", box("#A99BBD", max(1.0, self.k)), ("disabled", box(LINE, 1)), ("focus", box(PLUM, self.k * 2.2)), border=r, padding=0, sticky="nsew", width=2 * r, height=2 * r)
            st.layout(n + ".TEntry", [(n + ".field", {"sticky": "nsew", "children": [("Entry.padding", {"sticky": "nsew", "children": [("Entry.textarea", {"sticky": "nsew"})]})]})])
            st.configure(n + ".TEntry", padding=(S(11), S(8)), background=bg, fieldbackground="#FFFFFF", insertcolor=INK, insertwidth=S(2), borderwidth=0)
            st.element_create(n + ".pick", "image", box("#A99BBD", max(1.0, self.k)), ("disabled", box(LINE, 1)), ("focus", box(PLUM, self.k * 2.2)), border=r, padding=(S(3), S(3), S(10), S(3)), sticky="nsew", width=2 * r, height=2 * r)
            st.layout(n + ".TCombobox", [(n + ".pick", {"sticky": "nsew", "children": [("Combobox.downarrow", {"side": "right", "sticky": "ns"}), ("Combobox.padding", {"expand": "1", "sticky": "nsew", "children": [("Combobox.textarea", {"sticky": "nsew"})]})]})])
            st.configure(n + ".TCombobox", padding=(S(8), S(6)), background="#FFFFFF", fieldbackground="#FFFFFF", bordercolor="#FFFFFF", lightcolor="#FFFFFF", darkcolor="#FFFFFF", insertcolor=INK, arrowsize=S(18), arrowcolor=PLUM, borderwidth=0)
            st.map(n + ".TCombobox", fieldbackground=[("readonly", "#FFFFFF")], selectbackground=[("readonly", "#FFFFFF")], selectforeground=[("readonly", INK)], background=[("active", "#FFFFFF")])
        st.configure("Treeview", rowheight=S(40), fieldbackground=BG, background=BG, borderwidth=0)
        st.map("Treeview", background=[("selected", TINT)], foreground=[("selected", INK)])
        st.configure("Treeview.Heading", font=self.F(0, True), background=TINT, foreground=DEEP, relief="flat", padding=(S(4), S(9)))
        st.map("Treeview.Heading", background=[("active", TINT)])
        st.layout("Treeview", [("Treeview.treearea", {"sticky": "nsew"})])
        st.configure("Vertical.TScrollbar", background="#C9BCDB", troughcolor=PLANE, bordercolor=PLANE, lightcolor="#C9BCDB", darkcolor="#C9BCDB", arrowcolor=DEEP, arrowsize=S(15), width=S(15))
        st.map("Vertical.TScrollbar", background=[("active", LILAC), ("disabled", PLANE)])
        st.configure("TProgressbar", background=GOLD, troughcolor=TINT, borderwidth=0, thickness=S(12))
        for k, v in (("font", self.F()), ("background", "#FFFFFF"), ("foreground", INK), ("selectBackground", PLUM), ("selectForeground", "#FFFFFF")):
            self.option_add("*TCombobox*Listbox." + k, v)
        for ev in ("<MouseWheel>", "<Button-4>", "<Button-5>", "<TouchpadScroll>"):   # 滚动时不要误改下拉选单
            try:
                self.unbind_class("TCombobox", ev)
            except tk.TclError:
                pass

    def face(self):
        """窗口左上角和工作列的小图：教会标志；Windows 11 的标题列用紫色"""
        try:
            b = logo_png(self.S(48))
            if b:
                self.iconphoto(True, self.pic("face", lambda: b[0]))
        except (tk.TclError, zlib.error, struct.error, KeyError):
            pass

    def entry(self, parent, var, add=0, bold=False, **k):
        return ttk.Entry(parent, textvariable=var, font=self.F(add, bold), style=f"f{parent['bg'][1:]}.TEntry" if parent["bg"] in (BG, PLANE, TINT, CREAM) else "fFFFFFF.TEntry", **k)

    def combo(self, parent, var=None, **k):
        if var is not None:
            k["textvariable"] = var
        return ttk.Combobox(parent, font=self.F(), style=f"f{parent['bg'][1:]}.TCombobox" if parent["bg"] in (BG, PLANE, TINT, CREAM) else "fFFFFFF.TCombobox", **k)

    def label(self, parent, text="", add=0, bold=False, fg=INK, **k):
        bg = k.pop("bg", None) or (parent["bg"] if isinstance(parent, (tk.Frame, tk.Toplevel, tk.Canvas, tk.Label, tk.Tk)) else BG)
        return Words(parent, k.pop("wraplength", 0), text, font=self.F(add, bold), fg=fg, bg=bg, anchor=k.pop("anchor", "w"), justify=k.pop("justify", "left"), **k)

    def leave(self):
        """写到一半的、还没读的照片都已经存好，可以直接关"""
        for w in self.winfo_children():
            if isinstance(w, (EditWin, SheetWin)):
                w.keep()
        if self.set_done():
            self.after_cancel(self.tick)
            self.destroy()

    def rest(self):
        if self.set_done():
            RestWin(self)

    def open(self, path):
        try:
            open_path(path)
        except OSError:
            self.say(f"这台电脑打不开这个文件：\n{path}", True)

    # ---- 对话框 ----
    def say(self, text, bad=False, parent=None):
        (messagebox.showerror if bad else messagebox.showinfo)(APP, text, parent=parent or self)

    def ask(self, text, parent=None):
        return messagebox.askyesno(APP, text, parent=parent or self)

    def report_callback_exception(self, *a):
        t = "".join(traceback.format_exception(*a))
        with open(self.book.folder / "出错记录.txt", "a", encoding="utf-8") as fh:
            fh.write(f"{dt.datetime.now()}\n{t}\n")
        self.say("刚才那一步出了问题，但已经存好的账都还在。\n\n请关掉程序再打开。如果还是一样，请把「教会账目」资料夹里的「出错记录」给家人看。\n\n" + t.strip().split("\n")[-1], True)

    def ask_old(self):
        """以前的版本已经记了账：要不要把教会原来 Excel 的账也放进来"""
        x = old_rows()
        if self.ask(f"程序里有教会以前的账（{x['from']}至{x['to']}，共 {len(x['rows'])} 笔）。\n\n要放进来吗？\n放进来以后，每本账「一开始有多少」会换成旧账的数目。你已经写的账都会留着。"):
            self.book.backup("放旧账前 " + dt.date.today().isoformat())
            n = self.book.load_old()
            self.refresh()
            self.note(f"以前的账放进来了，一共 {n} 笔。按「账本」就看得到。")
        else:
            self.book.put("old_no", 1)

    # ---- 主框架 ----
    def build(self):
        S = self.S
        top = tk.Frame(self, bg=BG)
        top.pack(fill="x")
        in_ = tk.Frame(top, bg=BG)
        in_.pack(fill="x", padx=S(20), pady=(S(8), S(6)))
        b = logo_png(S(74))
        if b:
            tk.Label(in_, image=self.pic("logo", lambda: b[0]), bg=BG, bd=0).pack(side="left", padx=(0, S(18)))
        t = tk.Frame(in_, bg=BG)
        t.pack(side="left")
        self.head = self.label(t, "", 9, True, fg=DEEP)
        self.head.pack(anchor="w")
        d = dt.date.today()
        self.label(t, f"{d.year}年{d.month}月{d.day}日  星期{'一二三四五六日'[d.weekday()]}", fg=SOFT).pack(anchor="w")
        self.btn(in_, "先休息", self.rest, "plain", "cup").pack(side="right")
        self.btn(in_, "不会？问小帮手", lambda: HelperWin(self), "soft", "chat").pack(side="right", padx=S(10))
        self.btn(in_, "跟我说话", self.talk, "gold", "mic").pack(side="right")
        tk.Frame(self, bg=GOLD, height=max(2, S(3))).pack(fill="x")
        mid = tk.Frame(self, bg=PLANE)
        mid.pack(fill="both", expand=True)
        rail = tk.Frame(mid, bg=DEEP)
        rail.pack(side="left", fill="y")
        self.right = tk.Frame(mid, bg=PLANE)
        self.right.pack(side="left", fill="both", expand=True)
        self.shown, self.wide_, self.late = {}, 0, None
        self.right.bind("<Configure>", self.resized)
        self.bar = tk.Frame(self.right, bg=CREAM)
        self.barT = self.label(self.bar, "", bold=True)
        self.barT.pack(side="left", padx=S(22), pady=S(10))
        self.barX = self.btn(self.bar, "知道了", lambda: self.note(), "gold", size="s")
        self.barB = self.btn(self.bar, "", kind="main", size="s")
        self.area = tk.Frame(self.right, bg=PLANE)
        self.area.pack(fill="both", expand=True)
        self.nav, self.pages, self.icons_ = {}, {}, {}
        tk.Frame(rail, bg=DEEP, height=S(10)).pack()
        for n, ic, make in (("首页", "home", self.page_add), ("账本", "book", self.page_book), ("每月报告", "report", self.page_month), *((("图表", "chart", self.page_chart),) if hasattr(self, "page_chart") else ()),
                            ("记录", "clock", self.page_log), ("设置", "slide", self.page_set), ("使用说明", "help", self.page_help)):
            b = self.btn(rail, n, lambda n=n: self.go(n), "nav", ic, "n", width=7)
            b.pack(fill="x", padx=S(10), pady=S(3))
            p = tk.Frame(self.area, bg=PLANE)
            self.nav[n], self.pages[n], self.icons_[n] = b, p, ic
            make(p)

    def go(self, name):
        if name != "设置" and not self.set_done():
            return
        self.at = name
        self.note()
        for n, p in self.pages.items():
            on_ = n == name
            p.place_forget()
            self.nav[n].configure(style=self.skin("navon" if on_ else "nav", DEEP, "n"), image=self.icon(self.icons_[n], 26, SKINS["navon" if on_ else "nav"][2]))
        self.pages[name].place(relx=0, rely=0, relwidth=1, relheight=1)
        if name == "设置":
            self.set_load()
        self.refresh(False)

    def note(self, text="", button=None, command=None):
        """上方的提示条"""
        if not text:
            self.bar.pack_forget()
            return
        self.barT.configure(text=text)
        for b in (self.barB, self.barX):
            b.pack_forget()
        self.barX.pack(side="right", padx=self.S(20), pady=self.S(6))
        if button:
            self.barB.configure(text=button, command=command or (lambda: None))
            self.barB.pack(side="right", pady=self.S(6))
        self.bar.pack(fill="x", before=self.area)

    def refresh(self, must=True):
        """must=False：没有改过就不用重画，换页才会快"""
        now = lambda: (self.book.db.total_changes, self.ym, self.right.winfo_width() // 40, self.count, self.total, dt.date.today())
        if not must and self.shown.get(self.at) == now():
            return
        self.head.configure(text=self.book.name + "  账目")
        {"首页": self.show_add, "账本": self.show_book, "每月报告": self.show_month, "图表": getattr(self, "show_chart", None), "记录": self.show_log}.get(self.at, lambda: None)()
        self.shown[self.at] = now()

    def resized(self, e):
        """窗口拉大拉小以后，等停下来才重画"""
        if e.width // 40 != self.wide_:
            self.wide_ = e.width // 40
            if self.late:
                self.after_cancel(self.late)
            self.late = self.after(250, self.redraw)

    def redraw(self):
        self.late = None
        if self.at == "图表" and self.shown.get("图表", (0, 0, 0))[2] != self.wide_:
            self.refresh()

    def tree(self, parent, cols, height=8):
        """cols：[(名称, 宽度, 对齐, 会不会伸长)]"""
        box = tk.Frame(parent, bg=BG)
        t = ttk.Treeview(box, columns=[c[0] for c in cols], show="headings", height=height, selectmode="browse")
        for n, w, a, s in cols:
            t.heading(n, text=n, anchor=a)
            t.column(n, width=self.S(w), minwidth=self.S(min(w, 60)), anchor=a, stretch=s)
        sb = ttk.Scrollbar(box, command=t.yview)
        t.configure(yscrollcommand=lambda a, b: (sb.set(a, b), sb.pack_forget() if float(a) <= 0 and float(b) >= 1 else sb.pack(side="right", fill="y", before=t)))
        t.pack(side="left", fill="both", expand=True)
        t.tag_configure("bad", foreground=BAD)
        t.tag_configure("soft", foreground="#8B8591")
        t.tag_configure("in", foreground=DEEP)
        t.tag_configure("line", background="#FBF9FD")
        return box, t

    # ════ 首页 ════
    def page_add(self, p):
        S = self.S
        self.sc1 = Scroll(p, PLANE)
        self.sc1.pack(fill="both", expand=True)
        b = self.sc1.body
        self.label(b, "今天要做什么？", 7, True, fg=DEEP).pack(anchor="w", padx=S(24), pady=(S(14), S(8)))
        g = tk.Frame(b, bg=PLANE)
        g.pack(fill="x", padx=S(20))
        self.tiles = {}
        jobs = [("phone", "gold", "camera", "用手机拍照", "收据、转账、电子钱包", self.use_phone)] if hasattr(self, "use_phone") else []
        jobs += [("pick", "main" if jobs else "gold", "photo", "电脑里的照片", "收据、转账、电子钱包的图", self.pick), ("offer", "main" if not jobs else "plain", "give", "写奉献", "什一、普通、感恩奉献", lambda: OfferWin(self)),
                 ("usual", "plain", "month", "每月固定开销", "薪资、租金、水电费", lambda: UsualWin(self)), ("new", "plain", "pen", "自己写一笔", "收入或支出，一笔一笔写", self.new),
                 ("voucher", "plain", "print", "付款单", "Payment Voucher，可以打印", lambda: VoucherWin(self))]
        for i, (k, kind, ic, a, t, c) in enumerate(jobs):
            g.columnconfigure(i % 3, weight=1, uniform="t")
            x = self.tiles[k] = Tile(self, g, kind, ic, a, t, c)
            x.grid(row=i // 3, column=i % 3, sticky="nsew", padx=S(5), pady=S(5))
        self.run, r = self.box(b, 14, CREAM, GOLD)
        self.runT = self.label(r, "", bold=True)
        self.runT.pack(side="left")
        self.btn(r, "停", self.halt, "plain", size="s").pack(side="right", padx=(S(14), 0))
        self.runP = ttk.Progressbar(r, length=S(220))
        self.runP.pack(side="right")
        self.wait = tk.Frame(b, bg=PLANE)
        self.wait.pack(fill="x", padx=S(24), pady=(S(12), 0))
        self.cash = tk.Frame(b, bg=PLANE)
        self.cash.pack(fill="x", padx=S(24), pady=(S(12), S(20)))

    def show_add(self):
        S = self.S
        for c in (*self.wait.winfo_children(), *self.cash.winfo_children()):
            c.destroy()
        rs = sorted(self.book.all("review"), key=lambda r: r["id"])
        begun = {d["rid"] for d in self.book.drafts() if d["kind"] == "review"}
        if rs:
            c, f = self.box(self.wait, 14)
            c.pack(fill="x", pady=(0, S(10)))
            h = tk.Frame(f, bg=BG)
            h.pack(fill="x", pady=(0, S(6)))
            self.label(h, f"有 {len(rs)} 张等你检查", 3, True, fg=DEEP).pack(side="left")
            self.waitB = self.btn(h, "开始检查", self.check_first, "main", "check")
            self.waitB.pack(side="right")
            for r in rs[:5]:
                w = self.book.issues(r)
                x = tk.Frame(f, bg=BG, cursor="hand2")
                x.pack(fill="x")
                tk.Frame(x, bg=LINE, height=1).pack(fill="x")
                tag = self.label(x, "收入" if r["type"] == "in" else "支出", -1, True, fg=PLUM if r["type"] == "in" else "#8A5A00")
                tag.pack(side="left", padx=(0, S(12)), pady=S(7))
                a = self.label(x, f"{show_date(r['date']) or '？'}   {r['party'] or r['what'] or '？'}   {r['cat']}")
                a.pack(side="left")
                m = self.label(x, "RM " + rm(r["amount"]) if r["amount"] is not None else "RM ？", 0, True)
                m.pack(side="right")
                n = self.label(x, ("检查到一半" if r["id"] in begun else "要看清楚" if w else "看起来没问题"), -1, fg=BAD if w else GOOD)
                n.pack(side="right", padx=S(16))
                for q in (x, tag, a, m, n):
                    q.bind("<Button-1>", lambda e, i=r["id"]: EditWin(self, self.book.one(i)))
            if len(rs) > 5:
                self.label(f, f"还有 {len(rs) - 5} 张。", fg=SOFT).pack(anchor="w", pady=(S(4), 0))
        self.show_half()
        self.show_cash()
        self.sc1.wheel()

    def show_cash(self):
        """这个月的钱：上个月剩下 ＋ 收到 − 用掉 ＝ 现在还有，下面是每一本 Petty Cash"""
        S, recs = self.S, self.book.all()
        X = self.book.sheet(self.today_ym, recs)
        c, f = self.box(self.cash, 16)
        c.pack(fill="x")
        h = tk.Frame(f, bg=BG)
        h.pack(fill="x")
        self.label(h, f"{int(self.today_ym[5:])}月份的教会账", 3, True, fg=DEEP).pack(side="left")
        self.btn(h, "看每月报告", lambda: self.go_month(self.today_ym), "soft", size="s").pack(side="right")
        g = tk.Frame(f, bg=BG)
        g.pack(fill="x", pady=(S(10), S(4)))
        low = sum(x[1] for x in X["low"])
        cells = [("上个月剩下", X["last"], INK, ""), ("收到", X["in"], PLUM, "＋"), ("用掉", X["out"], "#8A5A00", "−")] + ([("其他", low, INK, "＋" if low > 0 else "−")] if low else []) + [("现在还有", X["grand"], BAD if X["grand"] < 0 else INK, "＝")]
        for i, (t, v, fg, op) in enumerate(cells):
            if op:
                self.label(g, op, 8, True, fg=LILAC).grid(row=0, column=i * 2 - 1, padx=S(4))
            g.columnconfigure(i * 2, weight=1)
            end = i == len(cells) - 1
            x = tk.Frame(g, bg=CREAM if end else BG, padx=S(12) if end else 0, pady=S(6))
            x.grid(row=0, column=i * 2, sticky="ew")
            self.label(x, t, fg=SOFT).pack(anchor="w")
            self.label(x, rm(abs(v) if op == "−" and t == "其他" else v), 7 if self.w0 >= S(1080) else 5, True, fg=fg).pack(anchor="w")
        rest = [x for x in self.book.pockets(recs) if x[0] != MAIN and (x[4] or x[2])]
        if rest:
            tk.Frame(f, bg=LINE, height=1).pack(fill="x", pady=S(8))
            g = tk.Frame(f, bg=BG)
            g.pack(fill="x")
            for i, x in enumerate(rest):
                g.columnconfigure(i % 5, weight=1, uniform="p")
                q = tk.Frame(g, bg=BG, cursor="hand2")
                q.grid(row=i // 5, column=i % 5, sticky="w", pady=S(3))
                a = self.label(q, x[0], -1, fg=SOFT)
                a.pack(anchor="w")
                b = self.label(q, rm(x[4]), 2, True, fg=BAD if x[4] < 0 else INK)
                b.pack(anchor="w")
                for w in (q, a, b):
                    w.bind("<Button-1>", lambda e, n=x[0]: self.go_book(n))

    def go_month(self, ym):
        self.ym = ym
        self.go("每月报告")

    def go_book(self, name):
        self.bB.set(name)
        self.bAll = True
        self.go("账本")

    def show_half(self):
        """上次做到一半的事，一按就可以接着做"""
        S, rows, n = self.S, [], len(self.book.unread()) if self.count >= self.total else 0
        if n:
            rows.append((f"还有 {n} 张照片没有读", "", "继续读", self.resume, "不要读了", self.drop_unread))
        for d in self.book.drafts():
            v = d["v"]
            if d["kind"] in ("offer", "usual"):
                t = 0
                for x in v["a"].values():
                    try:
                        t += to_sen(x) or 0
                    except ValueError:
                        pass
                text = f"{'奉献' if d['kind'] == 'offer' else '每月固定开销'}  {v['date']}，写到 RM {rm(t)}"
            elif d["kind"] == "new":
                text = f"自己写的一笔  {v['what'].strip() or v['cat'] or '还没写'}  RM {v['amount'].strip() or '？'}"
            elif d["kind"] == "ok":
                text = "正在修改  " + title_of(self.book.one(d["rid"]))
            else:
                continue
            rows.append((text, ago(d["at"]) + " 自动存好", "继续写", lambda d=d: self.carry_on(d), "不要了", lambda d=d: self.forget(d)))
        if not rows:
            return
        c, f = self.box(self.wait, 14)
        c.pack(fill="x", pady=(0, S(10)))
        self.label(f, "做到一半的", 3, True, fg=DEEP).pack(anchor="w", pady=(0, S(4)))
        for text, at, a, go, b, no in rows[:4]:
            x = tk.Frame(f, bg=BG)
            x.pack(fill="x", pady=S(2))
            self.btn(x, b, no, "plain", size="s").pack(side="right")
            self.btn(x, a, go, "main", size="s").pack(side="right", padx=S(8))
            self.label(x, text).pack(side="left")
            self.label(x, at, -1, fg=SOFT).pack(side="left", padx=S(12))
        if len(rows) > 4:
            self.label(f, f"还有 {len(rows) - 4} 样，做完上面的就会出现。", fg=SOFT).pack(anchor="w")

    def carry_on(self, d):
        if d["kind"] == "offer":
            OfferWin(self)
        elif d["kind"] == "usual":
            UsualWin(self)
        elif d["kind"] == "new":
            self.new(d["id"])
        else:
            EditWin(self, self.book.one(d["rid"]))

    def forget(self, d):
        if self.ask("真的不要了吗？写到一半的内容会丢掉。"):
            self.book.draft_del(d["id"])
            self.refresh()

    def open_row(self, tree, e=None):
        i = tree.identify_row(e.y) if e else tree.focus()
        r = self.book.one(int(i)) if i and i.isdigit() else None
        if r:
            EditWin(self, r)

    def check_first(self):
        rs = sorted(self.book.all("review"), key=lambda r: r["id"])
        if rs:
            EditWin(self, rs[0])

    def new(self, did=None, fill=None):
        EditWin(self, dict(BLANK, date=dt.date.today().isoformat(), fund=MAIN), did, fill)

    # ---- 读照片（在后台读，窗口不会卡住） ----
    def ready(self):
        """读照片的组件装好了没有；没有就问要不要装。"""
        if not lacking():
            return True
        InstallWin(self)
        return False

    def pick(self):
        if not self.ready():
            return
        self.warm()
        start = self.book.get("from") or str(Path.home() / "Downloads")
        ps = filedialog.askopenfilenames(parent=self, title="选收据、转账或电子钱包的图，可以一次选很多张", initialdir=start if os.path.isdir(start) else str(Path.home()),
                                         filetypes=[("照片和 PDF", "*.jpg *.jpeg *.png *.webp *.bmp *.tif *.tiff *.heic *.heif *.pdf *.JPG *.JPEG *.PNG *.HEIC *.PDF"), ("所有文件", "*.*")])
        if ps:
            self.book.put("from", str(Path(ps[0]).parent))
            self.add_files(ps)

    def begin(self):
        if self.count >= self.total:
            self.total = self.count = 0
            self.notes = []
        self.stop = False

    def resume(self):
        """接着读上次没读完的照片"""
        if self.ready():
            self.begin()
            for u in self.book.unread():
                self.line_up(self.book.folder / UNREAD / u["file"], u["name"], u["sha"], bool(u["split"]))
            self.refresh()
            self.progress()

    def line_up(self, p, name, sha, split):
        if sha not in self.lined:
            self.lined.add(sha)
            self.total += 1
            self.todo.put((p, name, sha, split))

    def drop_unread(self):
        if self.ask("这些照片不要读了吗？手机或电脑里原来的照片不会删掉。"):
            for u in self.book.unread():
                self.book.unread_del(u["sha"])
            self.refresh()

    def add_files(self, paths):
        self.note()
        self.begin()
        old = {u["sha"]: u for u in self.book.unread()}
        for p in paths:
            name = Path(p).name
            try:
                sha = hashlib.sha1(Path(p).read_bytes()).hexdigest()
            except OSError:
                self.notes.append(f"{name}：文件打不开。")
                continue
            if self.book.seen(sha) or sha in self.lined:
                self.notes.append(f"{name}：{'已经在等着读了' if sha in self.lined else '以前读过了'}，所以跳过。")
                continue
            if sha in old:                              # 上次选了还没读的，直接接着读
                self.line_up(self.book.folder / UNREAD / old[sha]["file"], name, sha, bool(old[sha]["split"]))
                continue
            split = True
            if name.lower().endswith(".pdf"):
                try:
                    import pypdfium2
                    n = len(pypdfium2.PdfDocument(Path(p).read_bytes()))
                except Exception:
                    self.notes.append(f"{name}：PDF 打不开，可能有密码。")
                    continue
                if n > PDF_MAX:
                    self.notes.append(f"{name}：有 {n} 页，只读了前 {PDF_MAX} 页。")
                if n > 1:
                    split = self.ask(f"{name} 有 {n} 页。\n\n每一页是不是一张不同的收据？\n\n是：每一页写一笔。\n否：整份是同一张单，只写一笔。")
            try:
                p = self.book.unread_add(p, name, sha, split)
            except OSError:                             # 复制不到就直接读原来的
                pass
            self.line_up(p, name, sha, split)
        self.progress()

    def warm(self):
        """等一下就要读照片了，先让小程序准备好"""
        if not lacking():
            self.todo.put((None, "", "", False))

    def reader(self):
        """后台线程：把照片交给小程序读，自己只是等，不碰账本"""
        w, able = Worker("read"), None
        self.work = w
        while True:
            try:
                p, name, sha, split = self.todo.get(timeout=150 if w.p else None)
            except queue.Empty:
                w.close()                               # 两分多钟没有照片，就让它休息
                continue
            if p is not None and self.stop:
                self.done.put((name, sha, None, "停止"))
                continue
            job = {"path": str(p), "split": split, "mine": self.mine, "to": str(self.book.folder / UNREAD)} if p is not None else {}
            try:
                if able is None or w.p is None:
                    ans = w.ask({})
                    able = True
                if p is None:
                    continue
                ans = w.ask(job)
            except (OSError, ValueError) as e:
                traceback.print_exc()
                w.close()
                if able:                                # 平时都可以，就是这一张有问题
                    ans = {"why": job_why(e)}
                elif p is None:
                    continue
                else:                                   # 这台电脑开不了小程序，就在这里读
                    try:
                        ans = {"ok": read_job(job)}
                    except Exception as e2:
                        ans = {"why": job_why(e2)}
            self.done.put((name, sha, ans.get("ok"), ans.get("why", "")))

    def poll(self):
        try:
            while True:
                p, sha, out, why = self.done.get_nowait()
                if callable(p):
                    p(out, why)
                    continue
                self.count += 1
                self.keep(p, sha, out, why)
                self.progress()
                if self.at == "首页":
                    self.show_add()
        except queue.Empty:
            pass
        finally:
            if time.monotonic() - self.swept > 20:
                gc.collect()
                self.swept = time.monotonic()
            self.tick = self.after(150, self.poll)

    def keep(self, name, sha, out, why):
        """把读好的存成「等检查」"""
        self.lined.discard(sha)
        if out is None:
            if why == "停止":
                return                                  # 留在「还没读的照片」，以后可以接着读
            self.phone_back(sha, "" if why == "DLL" else why)
            if why != "DLL" and "组件" not in why:
                self.book.unread_del(sha)
            if why == "DLL":
                why = "这台 Windows 少了一个微软的组件。请到 https://aka.ms/vs/17/release/vc_redist.x64.exe 下载安装，再重开程序。"
            self.notes.append(f"{name}：{why}")
            return
        for data, pic in out:
            r = dict(draft(self.book, data), sha=sha)
            r["id"] = self.book.save(r, "读照片")
            try:
                r["photo"] = f"{r['id']:06d}.jpg"
                os.replace(pic, self.book.folder / PHOTOS / r["photo"])
                self.book.save(r)
            except OSError:
                self.notes.append(f"{name}：资料读好了，但照片存不进去。电脑的空间可能不够。")
        self.book.unread_del(sha)
        self.phone_back(sha)

    def progress(self):
        if self.count < self.total:
            self.runT.configure(text=f"正在读第 {self.count + 1} 张，共 {self.total} 张。可以先检查读好的。")
            self.runP.configure(maximum=self.total, value=self.count)
            self.run.pack(fill="x", padx=self.S(24), pady=(self.S(12), 0), before=self.wait)
            return
        self.run.pack_forget()
        if self.notes:
            self.note(f"有 {len(self.notes)} 个文件要留意。", "看原因", lambda: self.say("\n".join(self.notes[:20])))
        elif self.stop:
            self.note("停下来了。没读的照片还在，想读的时候再按「继续读」。")
        elif self.total:
            self.note("读好了。请看一看对不对。", "开始检查", self.check_first)

    def halt(self):
        self.stop = True
        self.runT.configure(text="正在停……")

    # ---- 删除可以马上救回来 ----
    def deleted(self, r):
        def back():
            self.book.status(r["id"], r["status"], "救回")
            self.note()
            self.refresh()
        self.note(f"已删除：{title_of(r)}", "不要删，拿回来", back)

    # ════ 账本 ════
    def page_book(self, p):
        S = self.S
        self.label(p, "账本", 7, True, fg=DEEP).pack(anchor="w", padx=S(24), pady=(S(14), S(4)))
        self.bB, self.bT, self.bQ, self.bAll, self.bY = tk.StringVar(value=MAIN), tk.StringVar(value="全部"), tk.StringVar(), False, (self.book.months() or [self.today_ym])[0]
        room = self.w0 - S(230)
        self.bC = Chips(self, p, self.bB, [b for b, _ in self.book.books()], room, command=self.show_book)
        self.bC.pack(anchor="w", padx=S(24))
        t = tk.Frame(p, bg=PLANE)
        t.pack(fill="x", padx=S(24), pady=S(8))
        self.btn(t, "", lambda: self.book_step(-1), "plain", "left", "s").pack(side="left")
        self.bM = self.label(t, "", 2, True, width=10, anchor="center")
        self.bM.pack(side="left")
        self.btn(t, "", lambda: self.book_step(1), "plain", "right", "s").pack(side="left")
        self.bA = self.btn(t, "看全部月份", self.book_all, "soft", size="s")
        self.bA.pack(side="left", padx=S(10))
        self.label(t, "找：").pack(side="left", padx=(S(8), 0))
        self.entry(t, self.bQ, width=16).pack(side="left", fill="x", expand=True)
        self.bQ.trace_add("write", lambda *a: self.show_book() if self.at == "账本" else None)
        f = tk.Frame(p, bg=PLANE)
        f.pack(side="bottom", fill="x", padx=S(24), pady=S(10))
        self.bS = self.label(f, "", 1, True)
        self.bS.pack(side="left")
        self.btn(f, "删除", self.book_del, "bad", "bin").pack(side="right")
        self.btn(f, "付款单", self.book_voucher, "plain", "print").pack(side="right", padx=S(8))
        self.btn(f, "打开这一笔", lambda: self.open_row(self.bL), "main", "pen").pack(side="right")
        c, q = self.box(p, 8)
        c.pack(fill="both", expand=True, padx=S(24))
        b, self.bL = self.tree(q, [("日期", 108, "w", False), ("写什么", 230, "w", True), ("做什么用的", 160, "w", False), ("名字", 110, "w", True), ("收入", 102, "e", False), ("支出", 102, "e", False), ("剩下", 112, "e", False)])
        b.pack(fill="both", expand=True)
        self.bL.bind("<Double-1>", lambda e: self.open_row(self.bL, e))
        self.bL.bind("<Return>", lambda e: self.open_row(self.bL))
        self.bL.bind("<Delete>", lambda e: self.book_del())

    def book_step(self, n):
        self.bAll = False
        self.bY = ym_move(self.bY, n)
        self.show_book()

    def book_all(self):
        self.bAll = not self.bAll
        self.show_book()

    def show_book(self):
        names = [b for b, _ in self.book.books()]
        if names != self.bC.values:
            self.bC.fill(names)
        if self.bB.get() not in names:
            self.bB.set(MAIN)
        name, q = self.bB.get(), self.bQ.get().strip().lower()
        whole_ = self.bAll or bool(q)
        a, b = ("", "9999") if whole_ else (self.bY + "-01", ym_move(self.bY, 1) + "-01")
        left, rows = self.book.ledger(name, a, b)
        self.bM.configure(text="全部月份" if whole_ else ym_name(self.bY))
        self.bA.configure(text="只看一个月" if self.bAll else "看全部月份")
        if q:
            rows = [x for x in rows if q in " ".join([x[1], x[0]["party"], x[0]["cat"], x[0]["ref"], x[0]["note"], x[0]["pay"], show_day(x[0]), rm(x[0]["amount"]), str(x[0]["amount"] / 100)]).lower()]
        self.bL.delete(*self.bL.get_children())
        for i, (r, label, x, y, now) in enumerate(reversed(rows)):
            self.bL.insert("", "end", iid=str(r["id"]), tags=("line",) if i % 2 else (), values=(show_day(r), label, r["cat"], r["party"], rm(x) if x is not None else "", rm(y) if y is not None else "", rm(now) if not q else ""))
        i, o = sum(x[2] or 0 for x in rows), sum(x[3] or 0 for x in rows)
        end = f"    剩下 {rm(rows[-1][4] if rows else left)}" if not q else f"    收入减支出 {rm(i - o)}"
        self.bS.configure(text=f"{len(rows)} 笔    收入 {rm(i)}    支出 {rm(o)}{end}")

    def book_row(self):
        i = self.bL.focus()
        r = self.book.one(int(i)) if i and self.bL.exists(i) else None
        if not r:
            self.say("请先点一下其中一笔。")
        return r

    def book_del(self):
        r = self.book_row()
        if r and self.ask(f"要删除这一笔吗？\n\n{title_of(r)}"):
            self.book.status(r["id"], "deleted", "删除")
            self.deleted(r)
            self.refresh()

    def book_voucher(self):
        r = self.book_row()
        if r:
            if r["type"] == "in":
                self.say("付款单是付钱给别人的时候用的。这一笔是收入。")
            else:
                VoucherWin(self, r)

    # ════ 每月报告 ════
    def page_month(self, p):
        S = self.S
        t = tk.Frame(p, bg=PLANE)
        t.pack(fill="x", padx=S(24), pady=S(12))
        self.btn(t, "", lambda: self.month_step(-1), "plain", "left").pack(side="left")
        self.mT = self.label(t, "", 7, True, fg=DEEP, width=11, anchor="center")
        self.mT.pack(side="left")
        self.btn(t, "", lambda: self.month_step(1), "plain", "right").pack(side="left")
        self.btn(t, "做成 Excel", self.make_report, "gold", "sheet").pack(side="right")
        if hasattr(self, "speak"):
            self.btn(t, "读给我听", self.read_month, "plain", "sound").pack(side="right", padx=S(8))
        self.mW = self.label(p, "", fg=BAD, bold=True)
        self.mS = Scroll(p, PLANE)
        self.mS.pack(fill="both", expand=True)
        self.ym = (self.book.months() or [self.today_ym])[0]

    def month_step(self, n):
        self.note_keep()
        self.ym = ym_move(self.ym, n)
        self.mS.cv.yview_moveto(0)
        self.show_month()

    def note_keep(self):
        """这个月的备注，写了就存"""
        v = getattr(self, "mN", None)
        if v is not None:
            n = self.book.get("month_notes", {})
            if n.get(self.mNy, "") != v.get().strip():
                n[self.mNy] = v.get().strip()
                self.book.put("month_notes", {k: x for k, x in n.items() if x})

    def show_month(self):
        S, R = self.S, self.book.sheet(self.ym)
        self.note_keep()
        self.mT.configure(text=ym_name(self.ym))
        n = len(self.book.all("review"))
        self.mW.pack_forget()
        if n:
            self.mW.configure(text=f"还有 {n} 张没有检查，没有算进这份报告。")
            self.mW.pack(anchor="w", padx=S(28), pady=(0, S(6)), before=self.mS)
        b = self.mS.body
        for c in b.winfo_children():
            c.destroy()
        c, f = self.box(b, 22)
        c.pack(fill="x", padx=S(24), pady=(0, S(10)))
        self.label(f, f"{int(self.ym[:4])}年教会收入和支出 - {int(self.ym[5:])}月份", 5, True, fg=DEEP).pack(anchor="w", pady=(0, S(8)))
        rows = []

        def line(cells, add=0, bold=False, fg=INK, bg=BG, pad=5, top=None):
            rows.append((cells, add, bold, fg, bg, pad, top))
        line(["项目", "小计", "支出", "收入"], 0, True, "#FFFFFF", PLUM)
        last = ""
        for q in R["parts"]:
            if q["head"] != last:
                line([q["head"], "", "", ""], 1, True, DEEP, TINT)
                last = q["head"]
            if q["sub"]:
                line(["*" + q["sub"], "", "", ""], 0, True, pad=3)
            for label, sen, *_ in q["lines"]:
                line(["    " + label, "", sen if q["type"] == "out" else "", sen if q["type"] == "in" else ""], pad=3)
            line(["", q["sum"], "", ""], 0, True, pad=3)
        if not R["parts"]:
            line(["    这个月还没有写任何一笔。", "", "", ""], fg=SOFT)
        line(["Total", "", R["out"], R["in"]], 1, True, bg=CREAM, top=INK)
        line(["Balance" if R["bal"] >= 0 else "*不敷（用掉的比收到的多）", "", "", R["bal"]], 0, True)
        line(["Last Month Balance（上个月剩下）", "", "", R["last"]], 0, True)
        for label, sen, _ in R["low"]:
            line(["    " + label, "", -sen if sen < 0 else "", sen if sen >= 0 else ""], pad=3)
        line(["Grand Total（现在剩下）", "", "", R["grand"]], 3, True, DEEP, CREAM, 8, top=INK)
        Lines(self, f, rows, S(150)).pack(fill="x")
        h = tk.Frame(f, bg=BG)
        h.pack(fill="x", pady=(S(14), 0))
        self.label(h, "备注（会印在全年报告里）：", fg=SOFT).pack(side="left")
        self.mN, self.mNy = tk.StringVar(value=self.book.get("month_notes", {}).get(self.ym, "")), self.ym
        e = self.entry(h, self.mN)
        e.pack(side="left", fill="x", expand=True)
        e.bind("<FocusOut>", lambda e: self.note_keep())
        e.bind("<Return>", lambda e: (self.note_keep(), self.note("备注存好了。")))
        rest = [x for x in self.book.pockets([x for x in self.book.all() if x["date"][:7] <= self.ym]) if x[0] != MAIN and (x[4] or x[2])]
        if rest:
            c, f = self.box(b, 18)
            c.pack(fill="x", padx=S(24), pady=(0, S(20)))
            self.label(f, f"{int(self.ym[5:])}月底，另外还有", 3, True, fg=DEEP).pack(anchor="w", pady=(0, S(6)))
            for x in rest:
                q = tk.Frame(f, bg=BG)
                q.pack(fill="x", pady=S(3))
                self.label(q, x[0]).pack(side="left")
                self.label(q, "RM " + rm(x[4]), 0, True, fg=BAD if x[4] < 0 else INK).pack(side="right")
        self.mS.wheel()

    def make_report(self):
        if lacking(["xlsxwriter"]) and not self.ready():
            return
        self.note_keep()
        try:
            p = export(self.book, self.ym)
        except OSError:
            self.say("Excel 文件存不进去。请先关掉打开着的 Excel 报告，再试一次。", True)
            return
        self.book.log("做报告", what=p.name)
        self.note(f"报告做好了：{p.name}。第一页字最大，可以给牧师看。", "打开 Excel", lambda: self.open(p))
        self.open(p)

    # ════ 记录 ════
    def page_log(self, p):
        S = self.S
        self.label(p, "记录：每一天做了什么", 7, True, fg=DEEP).pack(anchor="w", padx=S(24), pady=(S(14), S(4)))
        t = tk.Frame(p, bg=PLANE)
        t.pack(fill="x", padx=S(24), pady=S(4))
        self.gK, self.gQ = tk.StringVar(value="全部"), tk.StringVar()
        Chips(self, t, self.gK, ["全部", "今天", "新写的", "改过的", "删掉的", "其他"], S(620), command=self.show_log).pack(side="left")
        self.label(t, "找：").pack(side="left", padx=(S(10), 0))
        self.entry(t, self.gQ, width=12).pack(side="left", fill="x", expand=True)
        self.gQ.trace_add("write", lambda *a: self.show_log() if self.at == "记录" else None)
        c, f = self.box(p, 14, CREAM, GOLD)
        c.pack(side="bottom", fill="x", padx=S(24), pady=S(12))
        b = tk.Frame(f, bg=CREAM)
        b.pack(side="right")
        self.gB = self.btn(b, "", kind="main")
        self.gO = self.btn(b, "打开这一笔")
        self.gD = self.label(f, "", wraplength=self.w0 - S(600))
        self.gD.pack(side="left", fill="x", expand=True)
        c, q = self.box(p, 8)
        c.pack(fill="both", expand=True, padx=S(24), pady=(S(6), 0))
        b, self.gL = self.tree(q, [("时间", 130, "w", False), ("做了什么", 110, "w", False), ("哪一笔", 330, "w", True), ("改了什么", 400, "w", True)])
        b.pack(fill="both", expand=True)
        self.gL.bind("<<TreeviewSelect>>", lambda e: self.log_pick())
        self.gR = {}

    def show_log(self):
        k, q = self.gK.get(), self.gQ.get().strip().lower()
        want = {"新写的": ("新增", "确认", "读收据", "读照片"), "改过的": ("修改", "改回"), "删掉的": ("删除", "救回"), "其他": ("生成报告", "改设置", "做报告", "付款单", "放进旧账")}.get(k)
        day = dt.date.today().isoformat()
        rows = [x for x in self.book.history() if (want is None or x["act"] in want) and (k != "今天" or x["at"][:10] == day) and (not q or q in f"{x['act']} {x['title']} {x['what']} {ago(x['at'])}".lower())]
        self.gR = {str(x["id"]): x for x in rows}
        self.gL.delete(*self.gL.get_children())
        for i, x in enumerate(rows):
            self.gL.insert("", "end", iid=str(x["id"]), tags=("bad",) if x["act"] == "删除" else ("line",) if i % 2 else (), values=(ago(x["at"]) or "以前", {"确认": "检查好了"}.get(x["act"], x["act"]), x["title"], x["what"]))
        self.log_pick()

    def log_pick(self):
        """点一行，下面就写清楚，并看可不可以救回或改回"""
        i = self.gL.selection()
        x = self.gR.get(i[0]) if i else None
        self.gB.pack_forget()
        self.gO.pack_forget()
        if not x:
            self.gD.configure(text="每一次新写、修改和删除，都会留在这里。点一行，就看到详细。" if self.gR else "还没有记录。")
            return
        self.gD.configure(text="  ".join(s for s in (ago(x["at"]) or "以前", x["act"], x["title"]) if s) + ("\n" + x["what"] if x["what"] else ""))
        if x["act"] == "删除" and x["now"] == "deleted":
            self.gB.configure(text="拿回这一笔", command=lambda: self.log_back(x))
            self.gB.pack(side="left")
        elif x["now"] in ("ok", "review"):
            if x["act"] == "修改" and x["old"]:
                self.gB.configure(text="改回原来的", command=lambda: self.log_undo(x))
                self.gB.pack(side="left", padx=(0, self.S(10)))
            self.gO.configure(command=lambda: EditWin(self, self.book.one(x["rid"])))
            self.gO.pack(side="left")

    def log_back(self, x):
        r = self.book.one(x["rid"])
        was = json.loads(x["old"])["status"] if x["old"] else "review" if r["photo"] else "ok"
        self.book.status(x["rid"], "review" if was == "review" or r["amount"] is None or not r["date"] else "ok", "救回")
        self.show_log()
        self.note("拿回来了：" + x["title"])

    def log_undo(self, x):
        old = json.loads(x["old"])
        for k in ("cat", "fund", "pay"):                # 以前的版本用的名称
            old[k] = RENEW.get(old.get(k), old.get(k))
        r = self.book.one(x["rid"])
        new = dict(r, **{k: old[k] for k in NAMES if k in old})
        if new["fund"] not in [f[0] for f in self.book.books()]:
            new["fund"] = r["fund"]
        diff = changes(r, new)
        if not diff:
            self.say("现在的内容已经跟那时候一样了。")
        elif self.ask("要改回这样吗？\n\n" + diff.replace("；", "\n")):
            self.book.save(new, "改回")
            self.book.draft_del(f"rec-{r['id']}")
            self.show_log()
            self.note("改回去了：" + title_of(new))

    # ════ 图表 ════
    def page_chart(self, p):
        S = self.S
        t = tk.Frame(p, bg=PLANE)
        t.pack(fill="x", padx=S(24), pady=S(12))
        self.btn(t, "", lambda: self.chart_step(-1), "plain", "left").pack(side="left")
        self.cT = self.label(t, "", 7, True, fg=DEEP, width=11, anchor="center")
        self.cT.pack(side="left")
        self.btn(t, "", lambda: self.chart_step(1), "plain", "right").pack(side="left")
        self.btn(t, "加一个图表", lambda: GalleryWin(self), "gold", "plus").pack(side="right")
        self.btn(t, "做成 Excel", self.make_report, "plain", "sheet").pack(side="right", padx=S(8))
        self.cS = Scroll(p, PLANE)
        self.cS.pack(fill="both", expand=True)

    def chart_step(self, n):
        self.ym = ym_move(self.ym, n)
        self.show_chart()

    def show_chart(self):
        S, b = self.S, self.cS.body
        self.cT.configure(text=ym_name(self.ym))
        for c in b.winfo_children():
            c.destroy()
        cs, T = chart_list(self.book), Tally(self.book)
        self.label(b, "下面的图表，会放在 Excel 报告的「图表」那一页。鼠标放在图上，就看到数目。" if cs else "还没有图表。请按右上角的「加一个图表」。", fg=SOFT).pack(anchor="w", padx=S(28), pady=(0, S(6)))
        g = tk.Frame(b, bg=PLANE)
        g.pack(fill="x", padx=S(18), pady=(0, S(20)))
        full = max(S(640), self.right.winfo_width() if self.right.winfo_width() > 10 else self.w0 - S(230)) - S(36) - S(24)
        two = full >= S(900)
        w = full // 2 if two else full
        for i, c in enumerate(cs):
            g.columnconfigure(i % 2 if two else 0, weight=1, uniform="c")
            o, f = self.box(g, 14)
            o.grid(row=i // 2 if two else i, column=i % 2 if two else 0, sticky="nsew", padx=S(6), pady=S(6))
            q = chart_plan(self.book, c, self.ym, T)
            h = tk.Frame(f, bg=BG)
            h.pack(fill="x")
            for text, go, kind in (("拿掉", self.chart_drop, "bad"), ("改", self.chart_edit, "soft"), *((("往前放", self.chart_up, "soft"),) if i else ())):
                self.btn(h, text, lambda go=go, i=i: go(i), kind, size="q").pack(side="right", padx=(S(5), 0))
            self.label(h, q["title"].split("（")[0], 1, True, fg=DEEP, wraplength=w - S(250)).pack(side="left", anchor="w")
            v = sketch(self, f, q, w - S(44), S(300))
            v.pack(anchor="w", pady=(S(6), S(4)))
            v.bind("<Button-1>", lambda e, i=i: self.chart_edit(i))
            self.label(f, chart_words(q), fg=INK if not q["none"] else BAD, wraplength=w - S(48)).pack(anchor="w")
        self.cS.wheel()

    def chart_put(self, cs, text):
        self.book.put("charts", cs)
        if self.at == "图表":
            self.show_chart()
        self.note(text)

    def chart_drop(self, i):
        cs = chart_list(self.book)
        old, c = list(cs), cs.pop(i)
        self.chart_put(cs, "拿掉了。")
        self.note(f"拿掉了：{c['name'] or chart_name(c)}", "不要拿掉，放回来", lambda: self.chart_put(old, "放回来了。"))

    def chart_up(self, i):
        cs = chart_list(self.book)
        cs[i - 1], cs[i] = cs[i], cs[i - 1]
        self.chart_put(cs, "换好了。Excel 里也是照这个次序。")

    def chart_edit(self, i):
        ChartWin(self, chart_list(self.book)[i], i)

    # ════ 手机拍照 ════
    link: Any = None

    def phone_start(self):
        """打开跟手机的连接。第一次按「用手机拍照」以后，每次开程序都会自动打开"""
        if self.link is None:
            token = self.book.get("phone_token")
            if not token:
                token = secrets.token_hex(5)
                self.book.put("phone_token", token)
            self.jobs = {}
            self.link = PhoneLink(token, self.book.get("phone_port", 8765), lambda data, name, job: self.done.put((lambda *a: self.phone_got(data, name, job), None, None, "")))
            self.book.put("phone_port", self.link.port)
        return self.link

    def use_phone(self):
        if not self.ready():
            return
        try:
            self.phone_start()
        except OSError:
            return self.say("开不到跟手机的连接。请关掉程序，再打开一次。", True)
        self.warm()
        PhoneWin(self)

    def phone_got(self, data, name, job):
        """手机传来一张：先存好，再排队读"""
        sha = hashlib.sha1(data).hexdigest()
        if self.book.seen(sha) or sha in self.lined:
            return self.link.tell(job, "这一张传过了", "电脑里已经有了。")
        if lacking():
            return self.link.tell(job, "电脑还不能读照片", "请在电脑按「现在安装」。", True)
        self.begin()
        try:
            with tempfile.TemporaryDirectory() as d:
                p = Path(d) / ("a" + Path(name).suffix)
                p.write_bytes(data)
                p = self.book.unread_add(p, "手机 " + name, sha, True)
        except OSError:
            return self.link.tell(job, "电脑存不到", "电脑的空间可能不够。", True)
        self.jobs[sha] = job
        self.book.put("phone_ok", 1)
        self.line_up(p, "手机 " + name, sha, True)
        self.progress()

    def phone_back(self, sha, why=""):
        """读好了，告诉手机"""
        job = getattr(self, "jobs", {}).pop(sha, None)
        if not job or self.link is None:
            return
        rs = [r for r in self.book.all("review") if r["sha"] == sha]
        if why or not rs:
            self.link.tell(job, "电脑读不到这一张", (why or "") + "请再拍一次，或者在电脑自己写。", True)
            return
        r = rs[0]
        money = f"RM {rm(r['amount'])}" if r["amount"] is not None else "看不清多少钱"
        self.link.tell(job, f"读好了：{money}", "  ".join(x for x in (show_date(r["date"]), r["party"] or r["what"], r["cat"]) if x) + "。请在电脑看一看，没有错再存。")

    def set_phone(self, card, parent, wide):
        f = card(parent, "手机拍照", "手机和电脑要在同一个 Wi-Fi。照片只在你家的网络里传，不会上传到别的地方。")
        self.btn(f, "看 QR 码", self.use_phone, "soft", "phone").pack(side="left")
        self.btn(f, "换一个新的 QR 码", self.phone_new, "plain", size="s").pack(side="left", padx=self.S(8))

    def phone_new(self):
        """旧的手机就传不进来了"""
        if self.ask("换了以后，以前扫过的手机要再扫一次。要换吗？"):
            if self.link is not None:
                self.link.close()
                self.link = None
            self.book.put("phone_token", None)
            self.book.put("phone_ok", 0)
            self.use_phone()

    # ════ 说话、AI、示范 ════
    voice_: Any = None
    brain_: Any = None
    getter: Any = None
    showing: Any = None

    @property
    def voice(self):
        """嘴巴和耳朵。没有装好就是 None"""
        if self.voice_ is None and voice_ready():
            self.voice_ = Voice(self.done)
        return self.voice_

    @property
    def brain(self):
        """聊天的 AI。没有装，或者她关掉了，就是 None"""
        if self.book.get("no_brain") or not brain_ready():
            return None
        if self.brain_ is None:
            self.brain_ = Brain(self.done)
        return self.brain_

    def speak(self, text, win=None, then=None):
        """念出来，念完了做 then"""
        if self.voice is not None and not self.book.get("no_say"):
            self.voice.say(text, then, lambda why: then() if then else None)
        elif then:
            self.after(200, then)

    def hush(self):
        if self.voice_ is not None:
            self.voice_.hush()

    def talk(self):
        """按一下就可以说话"""
        if not voice_ready():
            return TalkWin(self)
        w = next((w for w in self.winfo_children() if isinstance(w, HelperWin) and w.over is None), None) or HelperWin(self)
        w.lift()
        self.after(150, lambda: w.winfo_exists() and w.mic_go())

    def read_month(self):
        """把这个月的报告念出来"""
        if self.voice is None:
            return TalkWin(self)
        if self.voice.busy:
            return self.voice.hush()
        self.voice.say(month_story(self.book, self.ym))

    def set_voice(self, card, parent, wide):
        S = self.S
        f = card(parent, "说话和 AI（免费）", "全部在这台电脑里面跑，不用钱，不用钥匙，也不会把账目传到网络上。")
        self.vT = self.label(f, "", wraplength=wide)
        self.vT.pack(anchor="w", pady=(0, S(8)))
        self.vF = tk.Frame(f, bg=BG)
        self.vF.pack(anchor="w")

    def show_talk(self):
        """设置里，按现在的情形写"""
        S = self.S
        for c in self.vF.winfo_children():
            c.destroy()
        v, b = voice_ready(), brain_ready()
        self.vT.configure(text="•  说话和听话：" + ("装好了" if v else "还没有装") + "\n•  会聊天的 AI：" + ("装好了" if b else "还没有装" if brain() and my_kind() else "这台电脑不够力，不能装。记账的问题还是会回答"))
        if self.getter is not None and self.getter.state == "run":
            self.btn(self.vF, "正在下载，看一看", lambda: TalkWin(self), "gold").pack(side="left")
            return
        if not v or (not b and brain() and my_kind()):
            self.btn(self.vF, "现在装", lambda: TalkWin(self), "gold").pack(side="left", padx=(0, S(8)))
        if v:
            on_ = not self.book.get("no_say")
            self.btn(self.vF, "不要念出来" if on_ else "要念出来", lambda: self.flip("no_say"), "soft", "sound").pack(side="left", padx=(0, S(8)))
            self.btn(self.vF, "听听看", lambda: self.voice.say("你好，我是小帮手。不会写的时候，按一下麦克风，慢慢告诉我。"), "soft").pack(side="left", padx=(0, S(8)))
        if b:
            self.btn(self.vF, "关掉 AI" if not self.book.get("no_brain") else "打开 AI", lambda: self.flip("no_brain"), "soft").pack(side="left")

    def flip(self, k):
        self.book.put(k, 0 if self.book.get(k) else 1)
        if k == "no_brain" and self.brain_ is not None:
            self.brain_.shut()
        self.hush()
        self.show_talk()

    def show_me(self, key):
        """做给她看"""
        if self.showing is not None:
            self.showing.end()
        self.showing = Demo(self, key)

    # ════ 设置 ════
    def page_set(self, p):
        S = self.S
        self.label(p, "设置", 7, True, fg=DEEP).pack(anchor="w", padx=S(24), pady=(S(14), S(4)))
        f = tk.Frame(p, bg=PLANE)
        f.pack(side="bottom", fill="x", padx=S(24), pady=S(10))
        self.btn(f, "存起来", lambda: self.set_save(True), "main", "check").pack(side="left")
        self.btn(f, "打开资料夹", lambda: self.open(self.book.folder), "plain", "folder").pack(side="right")
        self.sS = Scroll(p, PLANE)
        self.sS.pack(fill="both", expand=True)
        b = tk.Frame(self.sS.body, bg=PLANE)
        b.pack(fill="x", padx=S(24), pady=S(4))
        b.columnconfigure((0, 1), weight=1, uniform="s")
        wide = (self.w0 - S(300)) // 2
        L, R = tk.Frame(b, bg=PLANE), tk.Frame(b, bg=PLANE)
        L.grid(row=0, column=0, sticky="new", padx=(0, S(8)))
        R.grid(row=0, column=1, sticky="new", padx=(S(8), 0))

        def card(parent, title, text=""):
            c, f = self.box(parent, 16)
            c.pack(fill="x", pady=(0, S(12)))
            self.label(f, title, 2, True, fg=DEEP).pack(anchor="w")
            if text:
                self.label(f, text, fg=SOFT, wraplength=wide).pack(anchor="w", pady=(S(2), S(8)))
            return f
        f = card(L, "字的大小", "选了以后，关掉程序再打开，就会变。")
        self.sZ = tk.StringVar(value={1.0: "标准", 1.15: "大", 1.3: "特大"}[self.zoom])
        Chips(self, f, self.sZ, ["标准", "大", "特大"], wide, "").pack(anchor="w")
        f = card(L, "教会的名字")
        self.sN, self.sK = tk.StringVar(), tk.StringVar()
        self.entry(f, self.sN).pack(fill="x", pady=(S(6), S(10)))
        self.label(f, "教会在银行户口的名字", 0, True).pack(anchor="w")
        self.label(f, "读转账的图时，看到这个名字收钱，就知道是收入。有两个名字，中间用逗号分开。", fg=SOFT, wraplength=wide).pack(anchor="w", pady=(S(2), S(4)))
        self.entry(f, self.sK).pack(fill="x")
        f = card(L, "每一本账，一开始有多少钱", "用这个程序写第一笔以前，那本账原来的钱。放了旧账的话，这里已经填好，不用改。")
        self.sF = tk.Frame(f, bg=BG)
        self.sF.pack(fill="x")
        self.btn(f, "加一本账", lambda: self.book_add("", 0, None), "soft", "plus", "s").pack(anchor="w", pady=(S(8), 0))
        self.setR = R
        f = card(R, "自己加的项目", "报告里会多出这一行。一行写一个。程序本来就有的不用再写。")
        self.sC = {}
        for t, h in (("in", "收入"), ("out", "支出")):
            self.label(f, h, 0, True).pack(anchor="w")
            x = tk.Text(f, height=3, font=self.F(), relief="solid", borderwidth=1, highlightthickness=0, padx=S(8), pady=S(6), bg="#FFFFFF", fg=INK, insertbackground=INK)
            x.pack(fill="x", pady=(S(4), S(10)))
            self.sC[t] = x
        for more in ("set_phone", "set_voice"):
            if hasattr(self, more):
                getattr(self, more)(card, R, wide)
        self.rows = []

    def book_add(self, name, sen, old):
        """设置里的一行：账本的名称，和一开始有多少钱"""
        S, f = self.S, tk.Frame(self.sF, bg=BG)
        f.pack(fill="x", pady=S(3))
        n, a = tk.StringVar(value=name), tk.StringVar(value=rm(sen))
        row = {"n": n, "a": a, "old": old, "f": f}
        if old not in BOOKS:
            self.btn(f, "拿掉", lambda: self.book_drop(row), "plain", size="s").pack(side="right")
        self.entry(f, a, width=12, justify="right").pack(side="right", padx=(S(8), S(8)))
        self.label(f, "RM").pack(side="right")
        if old in BOOKS:
            self.label(f, name).pack(side="left")
        else:
            e = self.entry(f, n)
            e.pack(side="left", fill="x", expand=True, padx=(0, S(8)))
            if old is None:
                e.focus_set()
        self.rows.append(row)

    def book_drop(self, row):
        if row["old"] and self.book.db.execute("SELECT 1 FROM records WHERE status<>'deleted' AND fund=?", (row["old"],)).fetchone():
            self.say(f"「{row['old']}」已经有写账，不能拿掉。可以改名字。")
        else:
            row["f"].destroy()
            self.rows.remove(row)

    def set_load(self):
        self.sN.set(self.book.get("name", "") or CHURCH)
        self.sK.set(self.book.get("bank_name", "ARISE ASSEMBLY"))
        for r in self.rows:
            r["f"].destroy()
        self.rows = []
        for n, o in self.book.books():
            self.book_add(n, o, n)
        for t, x in self.sC.items():
            x.delete("1.0", "end")
            x.insert("1.0", "\n".join(self.book.get("cats_" + t, [])))
        self.sS.wheel()
        self.show_talk()
        self.was = self.set_now()

    def set_now(self):
        return [self.sN.get(), self.sK.get(), self.sZ.get(), [(r["n"].get(), r["a"].get()) for r in self.rows], [x.get("1.0", "end").strip() for x in self.sC.values()]]

    def set_done(self):
        """离开设置之前：改了没存就先问。返回可不可以离开"""
        self.note_keep()
        if self.at == "设置" and self.set_now() != self.was:
            if self.ask("设置改了还没有存。要存起来吗？"):
                return self.set_save()
            self.set_load()
        return True

    def set_save(self, tell=False):
        bad = lambda s: re.search(r'[*?~<>=":\[\]/\\]', s)      # 这些符号会弄乱 Excel
        books, seen = [], set()
        for r in self.rows:
            n = r["n"].get().strip()
            if not n:
                self.say("有一本账还没有名字。")
                return False
            if bad(n) or n.lower() in seen or len(n) > 28:
                self.say(f"账本的名字「{n}」重复了、太长，或有不能用的符号。")
                return False
            try:
                books.append([n, to_sen(r["a"].get()) or 0])
            except ValueError:
                self.say(f"「{n}」一开始有多少钱，请写数目，例如 5000。")
                return False
            seen.add(n.lower())
        cats: dict = {}
        have = {c.lower() for t in ("in", "out") for _, _, _, items in SECT for c, _, _ in items} | {MOVE}
        for t, x in self.sC.items():
            cats[t] = []
            for c in x.get("1.0", "end").split("\n"):
                c = c.strip()[:30]
                if c and bad(c):
                    self.say(f"「{c}」有不能用的符号。")
                    return False
                if c and c.lower() not in have:
                    have.add(c.lower())
                    cats[t].append(c)
        ren = [(r["old"], b[0]) for r, b in zip(self.rows, books) if r["old"] and r["old"] != b[0]]
        what, had, name = [], dict(self.book.books()), self.sN.get().strip()
        for k, new, label, old in (("name", name, "教会的名字", self.book.get("name", "") or CHURCH), ("bank_name", self.sK.get().strip(), "银行户口的名字", self.book.get("bank_name", "ARISE ASSEMBLY"))):
            if new != old:
                what.append(f"{label}：{old or '（空）'} → {new or '（空）'}")
                self.book.put(k, new)
        if self.sZ.get() != {1.0: "标准", 1.15: "大", 1.3: "特大"}[self.zoom] or self.book.get("size"):
            self.book.put("size", self.sZ.get())
        what += [f"账本改名：{a} → {b}" for a, b in ren]
        for r, (n, o) in zip(self.rows, books):
            if r["old"] is None:
                what.append(f"新的账本：{n}，一开始 {rm(o)}")
            elif had.get(r["old"], 0) != o:
                what.append(f"{n}一开始的钱：{rm(had.get(r['old'], 0))} → {rm(o)}")
        what += [f"拿掉账本：{n}" for n in had if n not in [r["old"] for r in self.rows]]
        for t, h in (("in", "收入"), ("out", "支出")):
            if cats[t] != self.book.get("cats_" + t, []):
                what.append(f"自己加的{h}项目：{'、'.join(cats[t]) or '（空）'}")
                self.book.put("cats_" + t, cats[t])
        self.book.rename_books(ren)
        self.book.put("books", books)
        if what:
            self.book.log("改设置", what="；".join(what))
        self.mine = bank_names(self.book)
        self.set_load()
        self.head.configure(text=self.book.name + "  账目")
        if tell:
            self.note("存好了。" + ("字的大小，下次打开程序就会变。" if self.sZ.get() != {1.0: "标准", 1.15: "大", 1.3: "特大"}[self.zoom] else ""))
        return True

    # ════ 使用说明 ════
    def page_help(self, p):
        S = self.S
        self.label(p, "使用说明", 7, True, fg=DEEP).pack(anchor="w", padx=S(24), pady=(S(14), S(4)))
        c, f = self.box(p, 14)
        c.pack(fill="both", expand=True, padx=S(24), pady=(0, S(16)))
        t = tk.Text(f, font=self.F(1), bg=BG, fg=INK, relief="flat", highlightthickness=0, wrap="word", padx=S(12), pady=S(4), spacing1=S(4), spacing3=S(4), cursor="arrow")
        sb = ttk.Scrollbar(f, command=t.yview)
        t.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        t.pack(fill="both", expand=True)
        t.tag_configure("h", font=self.F(4, True), foreground=DEEP, spacing1=S(12), spacing3=S(6))
        t.tag_configure("b", lmargin1=S(6), lmargin2=S(34))
        prev = ""
        for line in HELP.split("\n"):
            t.insert("end", line + "\n", "h" if line and not prev else "b")
            prev = line
        t.configure(state="disabled")


class Win(tk.Toplevel):
    """小窗口的共同部分"""
    demo = False                                        # 示范用的窗口：什么都不会存
    helper: Any = None
    tip: Any = None
    err: Any = None
    sc: Any = None
    im: Any = None

    def __init__(self, app, title, w, h, over=None):
        super().__init__(over or app)
        self.withdraw()
        self.over, self.had = over, None                # over：从哪一个小窗口打开的，关掉后要回到那里
        self.app, self.book, self.S = app, app.book, app.S
        self.title(title)
        self.configure(bg=BG)
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        w, h = min(self.S(w), int(sw * 0.97)), min(self.S(h), int(sh * 0.9))
        self.wide, self.tall = w, h
        self.geometry(f"{w}x{h}+{max(0, (sw - w) // 2)}+{max(0, (sh - h) // 4)}")
        self.transient(over or app)
        self.protocol("WM_DELETE_WINDOW", self.close)
        self.bind("<Escape>", lambda e: self.close())

    def band(self, text, color=PLUM, icon=""):
        """窗口最上面的一条颜色，看到就知道在做什么"""
        S, fg = self.S, "#FFFFFF" if color != GOLD else INK
        f = tk.Frame(self, bg=color)
        f.pack(side="top", fill="x")
        if icon:
            tk.Label(f, image=self.app.icon(icon, 28, fg), bg=color).pack(side="left", padx=(S(20), 0))
        self.app.label(f, text, 5, True, fg=fg).pack(side="left", padx=S(12), pady=S(9))
        return f

    def show(self, hold=True):
        """hold：先处理这个窗口，后面的窗口暂时按不到"""
        self.deiconify()
        self.lift()
        self.wait_visibility()
        if hold:
            try:
                self.had = self.grab_current()
            except KeyError:                            # 下拉选单之类，不是这里开的窗口
                self.had = None
            self.grab_set()
        self.focus_set()

    def close(self):
        self.destroy()
        if self.had is not None and self.had.winfo_exists():
            self.had.grab_set()
        if self.over is not None and self.over.winfo_exists():
            self.over.focus_set()

    def help(self, key=None):
        """打开小帮手，放在旁边；已经打开的话，就在同一个窗口回答"""
        if self.helper is None or not self.helper.winfo_exists():
            self.helper = HelperWin(self.app, self)
        self.helper.about(key)

    def say_tip(self, text):
        """窗口最上面的提示"""
        self.tip.configure(text=text)
        self.tip.pack(side="top", fill="x", before=self.sc)

    def oops(self, text):
        """按钮上方的红字"""
        self.err.configure(text=text)
        if text:
            self.err.pack(side="bottom", fill="x", padx=self.S(22), before=self.sc)
        else:
            self.err.pack_forget()


class PickWin(Win):
    """这笔钱是做什么用的？照报告的大标题分好，按一下就选好"""

    def __init__(self, app, over, typ, fund, now, back):
        super().__init__(app, "做什么用的？", 1080, 760, over=over)
        S = self.S
        self.typ, self.fund, self.back = typ, fund, back
        self.band("这笔钱是从哪里来的？" if typ == "in" else "这笔钱是做什么用的？", GOLD if typ == "out" else PLUM, "find")
        t = tk.Frame(self, bg=BG)
        t.pack(fill="x", padx=S(20), pady=(S(12), S(4)))
        app.label(t, "找不到？写几个字：").pack(side="left")
        self.q = tk.StringVar()
        e = app.entry(t, self.q, 1)
        e.pack(side="left", fill="x", expand=True)
        app.btn(t, "不改了", self.close, "plain", size="s").pack(side="right", padx=(S(10), 0))
        self.sc = Scroll(self)
        self.sc.pack(fill="both", expand=True, padx=S(8), pady=S(6))
        self.now = now
        self.fill()
        self.q.trace_add("write", lambda *a: self.fill())
        self.bind("<Return>", lambda e: self.first and self.choose(self.first))
        self.show()
        e.focus_set()

    def fill(self):
        S, app, q = self.S, self.app, self.q.get().strip()
        b = self.sc.body
        for c in b.winfo_children():
            c.destroy()
        cats = self.book.cats(self.typ, self.fund)
        self.first = ""
        if q:                                           # 写了字：把最合适的排前面
            hit = [c for c in cats if q.lower() in c.lower()]
            hit += [c for _, c, _ in match_cat(q, self.book.get("cats_" + self.typ, []))[:12] if c in cats and c not in hit]
            groups = [("最像的", hit[:10])] if hit else [("没有很像的。可以选「" + OTHER[self.typ] + "」，再写清楚是什么。", [OTHER[self.typ]])]
            self.first = hit[0] if hit else ""
        else:
            often = [c for c in self.book.often(self.typ) if c in cats]
            groups = [("最近常用的", often)] if len(often) >= 3 else []
            for t, head, sub, items in self.book.layout():
                if t == self.typ:
                    got = [c for c, _, _ in items if c in cats]
                    if got:
                        groups.append((head + (f"：{sub}" if sub else ""), got))
            if MOVE in cats:
                groups.append(("不算收入和支出", [MOVE]))
        room = self.wide - S(60)
        for title, xs in groups:
            app.label(b, title, 1, True, fg=DEEP).pack(anchor="w", padx=S(14), pady=(S(8), S(1)))
            f, used = None, 0
            for c in xs:
                w = app.font(1).measure(c) + S(40)
                if f is None or used + w > room:
                    f, used = tk.Frame(b, bg=BG), 0
                    f.pack(anchor="w", padx=S(14), pady=S(2))
                used += w + S(8)
                app.btn(f, c, lambda c=c: self.choose(c), "on" if c == self.now else "soft").pack(side="left", padx=(0, S(8)))
        self.sc.wheel()
        self.sc.cv.yview_moveto(0)

    def choose(self, c):
        self.close()
        self.back(c)


class EditWin(Win):
    """检查、修改、自己写一笔，都是这个窗口。写到一半会自动存起来。"""

    def __init__(self, app, r, did=None, fill=None):
        pic = bool(r["photo"]) and (app.book.folder / PHOTOS / r["photo"]).exists()
        super().__init__(app, {"review": "检查", "ok": "修改这一笔"}.get(r["status"], "写一笔"), 1200 if pic else 720, 800)
        self.r, self.dup_ok, self.late_ok, self.im = dict(r), False, False, None
        self.did = did or (f"rec-{r['id']}" if r.get("id") else f"new-{time.time_ns()}")
        self.timer, self.kept, self.quiet, self.first = None, None, True, {}
        S = self.S
        body = tk.Frame(self, bg=BG)
        body.pack(fill="both", expand=True)
        body.rowconfigure(0, weight=1)
        body.columnconfigure(1, weight=1, uniform="e" if pic else "")
        self.holder = body
        if pic:
            body.columnconfigure(0, weight=1, uniform="e")
            self.photo()
        right = self.right = tk.Frame(body, bg=BG)
        right.grid(row=0, column=1, sticky="nsew")
        inner = self.inner = (self.wide // 2 if pic else self.wide) - S(64)
        bar = tk.Frame(right, bg=BG)
        bar.pack(side="bottom", fill="x", padx=S(20), pady=S(12))
        many = r["status"] == "review" and len(app.book.all("review")) > 1
        self.ok = app.btn(bar, "没有错，看下一张" if many else "没有错，存起来" if r["status"] == "review" else "存起来", self.save, "main", "check")
        self.ok.pack(side="left")
        app.btn(bar, {"review": "以后再看", "new": "以后再写"}.get(r["status"], "不改了"), self.close if r["status"] != "ok" else self.leave_it).pack(side="left", padx=S(8))
        app.btn(bar, "删除" if r.get("id") else "不要了", self.drop if r.get("id") else self.throw, "bad").pack(side="right")
        self.saved = app.label(bar, "", -2, fg=SOFT)
        self.saved.pack(side="left")
        self.err = app.label(right, "", 0, True, fg=BAD, wraplength=inner)
        self.sc = Scroll(right)
        self.sc.pack(fill="both", expand=True)
        self.err.pack(side="bottom", fill="x", padx=S(20), before=self.sc)
        self.err.pack_forget()
        f = self.f = tk.Frame(self.sc.body, bg=BG)
        f.pack(fill="x", padx=S(20), pady=(S(10), 0))
        f.columnconfigure((0, 1), weight=1, uniform="f")
        self.warn = app.label(f, "", 0, True, fg=BAD, wraplength=inner)
        self.tip = app.label(right, "", 0, True, bg=CREAM, wraplength=inner, padx=S(20), pady=S(9))
        self.v = {k: tk.StringVar() for k in ("type", "date", "party", "what", "amount", "cat", "fund", "pay", "ref", "note")}
        t = tk.Frame(f, bg=BG)
        t.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(0, S(4)))
        app.btn(t, "问小帮手", self.help, "gold", "chat", "s").pack(side="right")
        self.type_ = Chips(app, t, self.v["type"], ["in", "out"], inner, "", self.retype, {"in": "收入（收到的钱）", "out": "支出（用掉的钱）"})
        self.type_.pack(side="left")
        self.w = {}
        self.put(2, 0, "多少钱（RM）", "amount", app.entry(f, self.v["amount"], 5, True))
        d = tk.Frame(f, bg=BG)
        e = app.entry(d, self.v["date"], 1)
        e.pack(fill="x")
        q = tk.Frame(d, bg=BG)
        q.pack(anchor="w", pady=(S(4), 0))
        today = dt.date.today()
        for text, day in (("今天", today.isoformat()), ("昨天", (today - dt.timedelta(days=1)).isoformat()), ("上个主日", last_sunday())):
            app.btn(q, text, lambda day=day: self.v["date"].set(show_date(day)), "soft", size="q").pack(side="left", padx=(0, S(5)))
        self.put(2, 1, "哪一天（日/月/年）", "date", d, focus=e)
        c = tk.Frame(f, bg=BG)
        self.cb = app.btn(c, "", self.pick_cat, "soft", "", "", width=1)
        self.cb.pack(side="left", fill="x", expand=True)
        app.btn(c, "选别的", self.pick_cat, "gold", "find").pack(side="right", padx=(S(8), 0))
        self.lc = self.put(3, 0, "做什么用的", "cat", c, 2, focus=self.cb)
        self.lw = self.put(4, 0, "写清楚", "what", app.entry(f, self.v["what"], 1), 2)
        self.fund = Chips(app, f, self.v["fund"], self.funds(), inner, "s", self.refund)
        self.put(5, 0, "哪一本账", "fund", self.fund, 2, focus=self.fund)
        self.lp = self.put(6, 0, "付给谁", "party", app.combo(f, self.v["party"], values=app.book.parties()), 2)
        self.pay = Chips(app, f, self.v["pay"], PAYS[1:], inner, "s")
        self.put(7, 0, "怎样付钱", "pay", self.pay, 2, focus=self.pay)
        self.put(8, 0, "收据号码", "ref", app.entry(f, self.v["ref"]))
        self.put(8, 1, "备注", "note", app.entry(f, self.v["note"]))
        self.fill(self.r)
        self.begun(fill)
        self.sc.wheel()
        for v in self.v.values():
            v.trace_add("write", self.touch)
        self.quiet = False
        self.keep()
        self.bind("<Return>", lambda e: self.save() if not isinstance(e.widget, ttk.Button) else None)
        self.show()
        self.w[next((k for k in ("amount", "date") if not self.v[k].get().strip()), "what")].focus_set()

    def funds(self):
        return [b for b, _ in self.book.books() if b != FD]

    def put(self, row, col, text, key, widget, span=1, focus=None):
        S, b = self.S, tk.Frame(self.f, bg=BG)
        t = tk.Frame(b, bg=BG)
        t.pack(anchor="w")
        l = self.app.label(t, text, 0, True, fg=DEEP)
        l.pack(side="left")
        q = tk.Label(t, text="？", font=self.app.F(-1, True), bg=TINT, fg=DEEP, padx=S(7), pady=0, cursor="hand2")   # 按了就说明那一格写什么
        q.pack(side="left", padx=S(6))
        q.bind("<Button-1>", lambda e: self.help(key))
        widget.pack(in_=b, fill="x", pady=(S(2), 0))
        widget.lift()
        b.grid(row=row, column=col, columnspan=span, sticky="new", padx=(0, S(8)) if col == 0 and span == 1 else (S(8), 0) if col else 0, pady=S(4))
        self.w[key] = focus or widget
        return l

    # ---- 做什么用的 ----
    def pick_cat(self):
        PickWin(self.app, self, self.v["type"].get(), self.v["fund"].get() or MAIN, self.v["cat"].get(), self.chose)

    def chose(self, c):
        self.v["cat"].set(c)
        if c == MOVE or self.book.info(c)[1] == LOW or c in self.book.topups() or c in USUAL:
            self.v["fund"].set(MAIN)
        if self.v["type"].get() == "in" and not self.v["pay"].get():
            self.v["pay"].set({"普通奉献（现金）": "现金", "普通奉献（网上）": "网上转账"}.get(c, ""))
        self.show_cat()

    def show_cat(self):
        c = self.v["cat"].get()
        t, head, sub, label, own, _ = self.book.info(c, self.v["type"].get())
        self.cb.configure(text=(f"{c}" + (f"   （{head}{'：' + sub if sub else ''}）" if c != MOVE else "")) if c else "还没有选，按这里", style=self.app.skin("soft" if c else "gold", BG))
        hint = GUIDE.get(c, ("", ""))[1] if "GUIDE" in globals() else ""
        self.lw.configure(text="写清楚" + (f"（例如：{hint}）" if hint else "（买了什么、为什么）" if self.v["type"].get() == "out" else ""))

    def refund(self):
        """换了账本：Petty Cash 里没有薪资、FD 这些"""
        c = self.v["cat"].get()
        if c and c not in self.book.cats(self.v["type"].get(), self.v["fund"].get()):
            self.v["cat"].set("")
        self.show_cat()

    # ---- 自动存，随时可以休息 ----
    def begun(self, fill):
        """有上次写到一半的，就接着写"""
        d = self.book.draft_get(self.did)
        if d:
            for k, x in d["v"].items():
                if k in self.v:
                    self.v[k].set(x)
            self.retype(False)
            self.say_tip(f"接着上次写到一半的（{ago(d['at'])} 存的）。")
        if fill:
            self.apply(fill)

    def touch(self, *a):
        if not self.quiet:
            if self.timer:
                self.after_cancel(self.timer)
            self.timer = self.after(500, self.keep)

    def keep(self):
        """把写到一半的存起来；关掉程序、停电都不会不见"""
        if self.demo:
            return
        if self.timer:
            self.after_cancel(self.timer)
            self.timer = None
        n = self.now()
        if n == self.first:
            if self.kept is not None or self.book.draft_get(self.did):
                self.book.draft_del(self.did)
            self.kept = None
            self.saved.configure(text="")
        elif n != self.kept:
            self.book.draft_put(self.did, self.r["status"], self.r.get("id"), n)
            self.kept = n
            self.saved.configure(text="自动存好 " + dt.datetime.now().strftime("%H:%M"))

    def apply(self, fill):
        """照小帮手的建议填进去"""
        done = []
        if fill.get("type") and fill["type"] != self.v["type"].get():
            self.v["type"].set(fill["type"])
            self.retype()
            done.append(NAMES["type"])
        fill = {k: x for k, x in fill.items() if k in self.v and (k != "cat" or x in self.book.cats(self.v["type"].get()))}
        for k, x in fill.items():
            t = show_date(x) if k == "date" else rm(x) if k == "amount" else x
            if k != "type" and self.v[k].get() != t:
                self.v[k].set(t)
                done.append(NAMES[k])
        self.retype(False)
        if done:
            self.say_tip("照小帮手说的填了：" + "、".join(done) + "。请看一看，没有错才存起来。")

    def record(self):
        """现在格子里写的内容（给小帮手看）"""
        r = dict(self.r, **{k: x.strip() for k, x in self.now().items() if k not in ("date", "amount")})
        for k, f in (("date", to_date), ("amount", to_sen)):
            try:
                r[k] = f(self.v[k].get())
            except ValueError:
                r[k] = "" if k == "date" else None
        return r

    def fill(self, r):
        self.r = dict(r)
        for k in ("type", "party", "what", "cat", "fund", "pay", "ref", "note"):
            self.v[k].set(r[k] or "")
        self.v["date"].set(show_date(r["date"]))
        self.v["amount"].set(rm(r["amount"]) if r["amount"] is not None else "")
        self.retype(False)
        w = self.book.issues(r) if r["status"] != "new" else []
        self.warn.configure(text="\n".join("•  " + x for x in w))
        self.warn.grid_forget()
        if w:
            self.warn.grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, self.S(8)))
        self.first = self.now()

    def retype(self, reset=True):
        t = self.v["type"].get()
        fs = self.funds()
        now = self.v["fund"].get()
        if now and now not in fs:
            fs.append(now)
        if fs != self.fund.values:
            self.fund.fill(fs)
        if not now:
            self.v["fund"].set(fs[0])
        if reset and self.v["cat"].get() not in self.book.cats(t):
            self.v["cat"].set("")
        self.lp.configure(text="从谁收到（可以不写）" if t == "in" else "付给谁（店名或人名，可以不写）")
        self.lc.configure(text="这是什么钱" if t == "in" else "做什么用的")
        self.show_cat()

    def now(self):
        return {k: v.get() for k, v in self.v.items()}

    # ---- 照片 ----
    def photo(self):
        S, app, dark = self.S, self.app, "#2B2433"
        L = tk.Frame(self.holder, bg=dark)
        L.grid(row=0, column=0, sticky="nsew")
        b = tk.Frame(L, bg=dark)
        b.pack(side="bottom", fill="x", padx=S(10), pady=S(10))
        for ic, t, c in (("in", "放大", lambda: self.zoom(1.3)), ("out", "缩小", lambda: self.zoom(1 / 1.3)), ("turn", "转", self.turn)):
            app.btn(b, t, c, "plain", ic, "s").pack(side="left", padx=(0, S(6)))
        self.again = app.btn(b, "再读一次", self.reread, "plain", "again", "s")
        self.again.pack(side="left")
        self.strip = tk.Frame(L, bg=dark)
        self.strip.pack(side="top", fill="x")
        self.cv = tk.Canvas(L, bg=dark, highlightthickness=0, xscrollincrement=1, yscrollincrement=1, cursor="fleur")
        self.cv.pack(fill="both", expand=True)
        self.cv.bind("<ButtonPress-1>", lambda e: self.cv.scan_mark(e.x, e.y))
        self.cv.bind("<B1-Motion>", lambda e: self.cv.scan_dragto(e.x, e.y, gain=1))
        bind_wheel(self.cv, self.cv)
        self.z, self.broad, self.fresh = 1.0, 0, True
        self.marks = json.loads(self.r["box"] or "{}")
        try:
            from PIL import Image
            self.im = Image.open(self.book.folder / PHOTOS / self.r["photo"]).convert("RGB")
        except Exception:
            self.cv.create_text(S(30), S(30), anchor="nw", fill="#FFFFFF", font=app.F(), text="照片打不开。")
        self.closeup()
        self.cv.bind("<Configure>", lambda e: self.draw() if e.width != self.broad else None)

    def closeup(self):
        """照片上方：把读到的日期和数目剪出来放大，方便对照"""
        for c in self.strip.winfo_children():
            c.destroy()
        self.bits = []
        if self.im is None:
            return
        from PIL import ImageTk
        for k, t in (("date", "日期"), ("amount", "多少钱")):
            if k in self.marks:
                x0, y0, x1, y1 = self.marks[k]
                w, h = self.im.size
                c = self.im.crop((int(x0 * w), int(y0 * h), int(x1 * w) + 1, int(y1 * h) + 1))
                z = min(self.S(36) / c.height, self.S(200) / c.width)
                self.bits.append(ImageTk.PhotoImage(c.resize((max(1, round(c.width * z)), max(1, round(c.height * z)))), master=self))
                self.app.label(self.strip, t, fg="#FFFFFF").pack(side="left", padx=(self.S(12), self.S(6)), pady=self.S(8))
                tk.Label(self.strip, image=self.bits[-1], bd=0).pack(side="left")

    def draw(self):
        if self.im is None:
            return
        from PIL import Image, ImageTk
        self.broad = self.cv.winfo_width()
        at = self.marks.get("all") if self.fresh else None
        if at:                                          # 先放到刚好看得见整张；字会太小的话，就放大一点
            full = self.broad * self.im.height / self.im.width
            small = self.S(14) / max(1, self.marks.get("line", 0.02) * full)
            self.z = min(3.0, 1 / (at[2] - at[0]), max(small, self.cv.winfo_height() / full / (at[3] - at[1])))
        w = max(50, round(self.broad * self.z))
        h = max(1, round(self.im.height * w / self.im.width))
        self.tkim = ImageTk.PhotoImage(self.im.resize((w, h), Image.Resampling.LANCZOS if w < self.im.width else Image.Resampling.BICUBIC), master=self)
        self.cv.delete("all")
        self.cv.create_image(0, 0, image=self.tkim, anchor="nw")
        side = max(0, (self.broad - w) // 2)            # 照片比框窄时放中间
        self.cv.configure(scrollregion=(-side, 0, max(w + side, self.broad - side), max(h, self.cv.winfo_height())))
        for k in ("amount", "date"):                    # 把读到的数目和日期框出来
            if k in self.marks:
                x0, y0, x1, y1 = self.marks[k]
                self.cv.create_rectangle(x0 * w, y0 * h, x1 * w, y1 * h, outline="#E0301E", width=self.S(2))
        if at:
            self.cv.xview_moveto(max(0, at[0] - max(0, self.broad / w - (at[2] - at[0])) / 2) if not side else 0)
            self.cv.yview_moveto(at[1])
        self.fresh = False

    def zoom(self, k):
        self.z = min(4, max(0.3, self.z * k))
        self.draw()

    def turn(self):
        if self.im is not None:
            self.im, self.z, self.r["box"], self.marks = self.im.rotate(-90, expand=True), 1, "", {}
            self.book.save(dict(self.book.one(self.r["id"]), box=""))
            self.closeup()
            self.im.save(self.book.folder / PHOTOS / self.r["photo"], quality=88)
            self.draw()

    def reread(self):
        if self.im is None or not self.app.ready():
            return
        self.again.configure(text=" 正在读……", state="disabled")
        im, mine = self.im.copy(), self.app.mine

        def back(p, why):
            if not self.winfo_exists():
                return
            self.again.configure(text=" 再读一次", state="normal")
            if p is None:
                self.oops("读不到：" + why)
                return
            self.im, self.fresh = p["up"], True
            self.im.save(self.book.folder / PHOTOS / self.r["photo"], quality=88)
            d = draft(self.book, p)
            new = {k: d[k] for k in ("type", "date", "party", "amount", "cat", "fund", "pay", "ref")}
            base = dict(self.book.one(self.r["id"]), **{k: d[k] for k in ("raw", "box", "text")})
            if base["status"] == "review":              # 还没检查的，直接换成新读到的
                base.update(new, warn=d["warn"], what=d["what"] or base["what"])
            self.book.save(base)
            wrote = self.now()
            self.quiet = True
            self.fill(base)
            for k in ("what", "note"):                  # 自己写的字不要丢掉
                if wrote[k].strip():
                    self.v[k].set(wrote[k])
            self.quiet = False
            if base["status"] != "review":
                self.apply({k: x for k, x in new.items() if x})
                self.tip.configure(text="这是重新读到的内容，请跟照片对一对。")
            self.keep()
            self.marks = json.loads(d["box"] or "{}")
            self.closeup()
            self.draw()

        def work():
            try:
                lines, up = read_photo(im)
                d = parse(lines, mine=mine)
                self.app.done.put((back, None, dict(d, box=spots(lines, up, d["amount"], d["date"]), up=up), ""))
            except Exception as e:
                self.app.done.put((back, None, None, str(e)))
        threading.Thread(target=work, daemon=True).start()

    # ---- 存 ----
    def save(self):
        if self.demo:
            return
        n = self.now()

        def bad(k, t):
            self.oops(t)
            self.w[k].focus_set()
        self.oops("")
        try:
            amount = to_sen(n["amount"])
        except ValueError:
            amount = None
        if not amount:
            return bad("amount", "多少钱？请写数目，例如 25.90。")
        try:
            date = to_date(n["date"])
        except ValueError:
            return bad("date", "日期请写成 日/月/年，例如 22/12/2026。")
        if not n["cat"]:
            return bad("cat", "还没有选这是什么钱。" if n["type"] == "in" else "还没有选这笔钱是做什么用的。")
        if n["cat"] in OTHER.values() and not n["what"].strip():
            return bad("what", "选了「" + n["cat"] + "」，请在「写清楚」写是什么钱。")
        if date > (dt.date.today() + dt.timedelta(days=1)).isoformat() and not self.late_ok:
            self.late_ok = True
            return bad("date", f"{show_date(date)} 还没到。如果没有写错，再按一次就会存。")
        r = dict(self.r, type=n["type"], date=date, party=n["party"].strip(), what=n["what"].strip(), amount=amount, cat=n["cat"], fund=n["fund"] or MAIN, pay=n["pay"], ref=n["ref"].strip(), note=n["note"].strip(), warn="", status="ok")
        if r["src"] and (date != self.r["date"]):
            r["src"] = "old"
        o = self.book.twin(r)
        if o and not self.dup_ok and self.r["status"] != "ok":
            self.dup_ok = True
            return bad("ref", f"这一笔可能写过了：{title_of(o)}。如果真的是两笔，再按一次就会存。")
        was = self.r["status"]
        if was == "review" and r["type"] == "out" and r["pay"] in ("", "现金"):
            self.book.put("receipt_book", r["fund"])    # 下一张收据，先猜同一本账
        self.book.save(r, {"new": "新增", "review": "确认"}.get(was) or ("修改" if changes(self.r, r) else ""))
        self.book.draft_del(self.did)
        nxt = sorted((x for x in self.book.all("review") if x["id"] != r.get("id")), key=lambda x: x["id"]) if was == "review" else []
        after = [x for x in nxt if x["id"] > r["id"]] or nxt
        self.quit_win()
        to = self.book.topups().get(r["cat"]) if r["type"] == "out" else None
        if was == "new":
            self.app.note(f"写好了：{title_of(r)}" + (f"。「{to}」那本账也写好了。" if to else ""))
        elif was == "review" and not after:
            self.app.note("全部检查好了。")
        if after:
            EditWin(self.app, after[0])

    def drop(self):
        if self.app.ask("要删除这一笔吗？", self):
            r = self.book.one(self.r["id"])
            self.book.status(r["id"], "deleted", "删除")
            self.book.draft_del(self.did)
            self.quit_win()
            self.app.deleted(r)

    def quit_win(self):
        self.quiet = True
        if self.timer:
            self.after_cancel(self.timer)
        super().close()
        self.app.refresh()

    def leave_it(self):
        """不改了：丢掉改到一半的，账目照旧"""
        self.book.draft_del(self.did)
        self.quit_win()

    def throw(self):
        """新的一笔不要了"""
        if self.now() == self.first or self.app.ask("真的不要了吗？写的内容会丢掉。", self):
            self.leave_it()

    def close(self):
        """关掉窗口也不会丢掉写到一半的"""
        self.keep()
        half_, r, did = self.kept is not None, self.r, self.did
        self.quit_win()
        if half_:
            self.app.note("写到一半的已经存好了，随时可以接着做。", None if self.app.at == "首页" else "继续写", lambda: EditWin(self.app, self.book.one(r["id"]) if r.get("id") else r, did))


class SheetWin(Win):
    """一张表，一次写完很多样：奉献、每月固定开销。写到一半会自动存起来。"""
    kind, title_, icon_, color = "", "", "", PLUM

    def __init__(self, app):
        super().__init__(app, self.title_, 760, 780)
        S = self.S
        self.band(self.title_, self.color, self.icon_)
        bar = tk.Frame(self, bg=BG)
        bar.pack(side="bottom", fill="x", padx=S(24), pady=S(12))
        app.btn(bar, "存起来", self.save, "main", "check").pack(side="left")
        app.btn(bar, "以后再写", self.close).pack(side="left", padx=S(8))
        app.btn(bar, "不要了", self.throw, "bad").pack(side="right")
        self.saved = app.label(bar, "", -2, fg=SOFT)
        self.saved.pack(side="left")
        self.timer, self.kept, self.quiet, self.dup_ok = None, None, True, False
        row = tk.Frame(self, bg=CREAM)
        row.pack(side="bottom", fill="x")
        self.sum = app.label(row, "", 5, True, fg=DEEP)
        self.sum.pack(side="right", padx=S(24), pady=S(8))
        app.btn(row, "问小帮手", self.help, "gold", "chat", "s").pack(side="left", padx=S(24), pady=S(8))
        self.err = app.label(self, "", 0, True, fg=BAD, wraplength=self.wide - S(60))
        self.tip = app.label(self, "", 0, True, bg=CREAM, wraplength=self.wide - S(60), padx=S(24), pady=S(9))
        self.sc = Scroll(self)
        self.sc.pack(fill="both", expand=True)
        f = self.f = tk.Frame(self.sc.body, bg=BG)
        f.pack(fill="x", padx=S(24), pady=S(12))
        f.columnconfigure(1, weight=1)
        self.date, self.a, self.e = tk.StringVar(), {}, {}
        app.label(f, "哪一天", 1, True, fg=DEEP).grid(row=0, column=0, sticky="w", pady=S(6), padx=(0, S(16)))
        d = tk.Frame(f, bg=BG)
        d.grid(row=0, column=1, sticky="ew", pady=S(6))
        app.entry(d, self.date, 1, width=13).pack(side="left")
        for text, day in self.days():
            app.btn(d, text, lambda day=day: self.date.set(show_date(day)), "soft", size="q").pack(side="left", padx=(S(6), 0))
        tk.Frame(f, bg=LINE, height=S(2)).grid(row=1, column=0, columnspan=3, sticky="ew", pady=S(8))
        self.first_ = None
        self.build()
        x = self.book.draft_get(self.kind)
        if x:
            self.put(x["v"])
            self.say_tip(f"接着上次写到一半的（{ago(x['at'])} 存的）。要从头写，请按「不要了」，再打开一次。")
        for v in [self.date, *self.a.values()]:
            v.trace_add("write", self.touch)
        self.start = self.now()
        self.quiet = False
        self.total()
        self.sc.wheel()
        self.bind("<Return>", lambda e: self.save() if not isinstance(e.widget, ttk.Button) else None)
        self.show()
        if self.first_ is not None:
            self.first_.focus_set()

    def days(self) -> list:
        return []

    def build(self) -> Any:
        pass

    def line(self, i, cat, hint="", value=""):
        """一样东西一行：名称、上次的数目、写数目的格子"""
        S, app, f = self.S, self.app, self.f
        x = tk.Frame(f, bg=BG)
        x.grid(row=i, column=0, sticky="w", pady=S(4), padx=(0, S(16)))
        app.label(x, cat, 1, True).pack(anchor="w")
        if hint:
            app.label(x, hint, -2, fg=SOFT).pack(anchor="w")
        v = self.a[cat] = tk.StringVar(value=value)
        v.trace_add("write", lambda *x: self.total())
        e = app.entry(f, v, 3, True, justify="right")
        e.grid(row=i, column=1, sticky="ew", pady=S(4))
        self.e[cat] = e
        if self.first_ is None:
            self.first_ = e
        return e

    touch = EditWin.touch

    def now(self):
        return {"date": self.date.get(), "a": {k: v.get() for k, v in self.a.items()}}

    def put(self, v):
        self.date.set(v["date"])
        for k, x in v["a"].items():
            if k in self.a:
                self.a[k].set(x)

    def empty(self, n):
        return not any(x.strip() for x in n["a"].values())

    def keep(self):
        """写到一半的存起来"""
        if self.demo:
            return
        if self.timer:
            self.after_cancel(self.timer)
            self.timer = None
        n = self.now()
        if self.empty(n):
            self.book.draft_del(self.kind)
            self.kept = None
            self.saved.configure(text="")
        elif n != self.kept and n != getattr(self, "start", None):
            self.book.draft_put(self.kind, self.kind, None, n)
            self.kept = n
            self.saved.configure(text="自动存好 " + dt.datetime.now().strftime("%H:%M"))

    def quit_win(self):
        self.quiet = True
        if self.timer:
            self.after_cancel(self.timer)
        super().close()
        self.app.refresh()

    def throw(self):
        if self.now() == self.start or self.empty(self.now()) or self.app.ask("真的不要了吗？写的数目会丢掉。", self):
            self.book.draft_del(self.kind)
            self.quit_win()

    def close(self):
        self.keep()
        half_ = self.kept is not None
        self.quit_win()
        if half_:
            self.app.note("写到一半，已经存好了，随时可以接着写。", None if self.app.at == "首页" else "继续写", lambda: type(self)(self.app))

    def total(self):
        t = 0
        for v in self.a.values():
            try:
                t += to_sen(v.get()) or 0
            except ValueError:
                pass
        self.sum.configure(text=f"总共 RM {rm(t)}")
        self.oops("")

    def make(self, cat, sen, date):
        return dict(BLANK, status="ok", type="in", date=date, amount=sen, cat=cat, fund=MAIN)

    def save(self):
        if self.demo:
            return
        try:
            date = to_date(self.date.get())
        except ValueError:
            return self.oops("日期请写成 日/月/年。")
        out = []
        for c, v in self.a.items():
            try:
                x = to_sen(v.get())
            except ValueError:
                x = -1
            if x is not None and x < 0:
                return self.oops(f"「{c}」请写数目，例如 850 或 100+50。")
            if x:
                out.append(self.make(c, x, date))
        if not out:
            return self.oops("还没有写数目。")
        old = self.had_it(out, date)
        if old and not self.dup_ok:
            self.dup_ok = True
            return self.oops(f"{old}已经写过了。如果真的要再加，再按一次「存起来」。")
        for r in out:
            self.book.save(r, "新增")
        self.book.draft_del(self.kind)
        self.quit_win()
        self.app.ym = date[:7]
        self.app.note(f"写好了：{show_date(date)}，{len(out)} 样，总共 RM {rm(sum(r['amount'] for r in out))}")
        self.app.refresh()

    def had_it(self, out, date):
        """同一天写过同样的，就提醒"""
        have = {r["cat"] for r in self.book.all() if r["date"] == date and r["src"] == "" and r["fund"] == MAIN}
        same = [x["cat"] for x in out if x["cat"] in have]
        return f"{show_date(date)} 的{'、'.join(same)}" if same else ""


class OfferWin(SheetWin):
    """写奉献：把点好的数目一次写完，也可以帮忙数钱"""
    kind, title_, icon_, color = "offer", "写奉献", "give", PLUM

    def days(self):
        s = last_sunday()
        return [("这个主日" if s == dt.date.today().isoformat() else "上个主日", s), ("今天", dt.date.today().isoformat())]

    def build(self):
        S, app, f = self.S, self.app, self.f
        self.date.set(show_date(last_sunday()))
        for i, c in enumerate(OFFERINGS, 2):
            self.line(i, c, {"普通奉献（现金）": "奉献袋、奉献箱里的钱", "普通奉献（网上）": "转账、扫码的奉献"}.get(c, ""))
        app.label(f, "没有的就留空。可以写 100+50+20，程序会加。", fg=SOFT).grid(row=9, column=0, columnspan=2, sticky="w", pady=S(6))
        c, g = app.box(f, 14, PLANE)
        c.grid(row=10, column=0, columnspan=2, sticky="ew", pady=S(8))
        self.cBox = c
        app.label(g, "帮我数现金", 2, True, fg=DEEP).grid(row=0, column=0, columnspan=6, sticky="w")
        app.label(g, "每一种有几张，写在格子里。", fg=SOFT).grid(row=1, column=0, columnspan=8, sticky="w", pady=(0, S(6)))
        self.n = {}
        for i, sen in enumerate((10000, 5000, 2000, 1000, 500, 100, 50, 20, 10, 5)):
            v = self.n[sen] = tk.StringVar()
            v.trace_add("write", lambda *a: self.counted())
            x = tk.Frame(g, bg=PLANE)
            x.grid(row=2 + i // 5, column=i % 5, sticky="w", padx=(0, S(12)), pady=S(3))
            app.label(x, f"RM {sen // 100}" if sen >= 100 else f"{sen} 仙", width=6).pack(side="left")
            app.entry(x, v, width=4, justify="right").pack(side="left")
        self.cT = app.label(g, "现金总共 RM 0.00", 1, True, fg=DEEP)
        self.cT.grid(row=4, column=0, columnspan=3, sticky="w", pady=(S(6), 0))
        app.btn(g, "放进「普通奉献（现金）」", self.use_count, "gold", size="s").grid(row=4, column=3, columnspan=3, sticky="e", pady=(S(6), 0))

    def counted(self):
        t = 0
        for sen, v in self.n.items():
            m = re.fullmatch(r"\s*(\d{1,5})\s*", unicodedata.normalize("NFKC", v.get()))
            t += sen * int(m[1]) if m else 0
        self.cT.configure(text=f"现金总共 RM {rm(t)}")
        return t

    def use_count(self):
        if self.counted():
            self.a["普通奉献（现金）"].set(rm(self.counted()))

    def make(self, cat, sen, date):
        return dict(super().make(cat, sen, date), pay={"普通奉献（现金）": "现金", "普通奉献（网上）": "网上转账"}.get(cat, ""))


class UsualWin(SheetWin):
    """每月固定开销：薪资、租金、水电。跟上个月一样的先填好，只要改不一样的"""
    kind, title_, icon_, color = "usual", "每月固定开销", "month", DEEP

    def days(self):
        t = dt.date.today()
        return [("今天", t.isoformat()), ("上个月底", month_end(ym_move(t.isoformat()[:7], -1)))]

    def build(self):
        S, app = self.S, self.app
        day = dt.date.today().isoformat()
        self.date.set(show_date(day))
        now = {r["cat"] for r in self.book.all() if r["date"][:7] == day[:7] and r["type"] == "out" and r["fund"] == MAIN}
        for i, c in enumerate(USUAL, 2):
            x = self.book.last_of(c, day[:7] + "-01")
            hint = ""
            if c in now:
                hint = "这个月写过了"
            elif x:
                hint = f"{int(x[0][5:])}月是 " + "、".join(rm(v) for v in x[1][:3])
            self.line(i, c, hint, rm(x[1][0]) if x and c in SAME and c not in now else "")
        app.label(self.f, "薪资、租金这些每个月一样的，已经照上次的填好。请看一看，不一样就改；没有付的，把数目删掉。", fg=SOFT, wraplength=self.wide - S(60)).grid(row=20, column=0, columnspan=2, sticky="w", pady=S(8))

    def empty(self, n):
        return super().empty(n) or n == getattr(self, "start", None)

    def make(self, cat, sen, date):
        return dict(super().make(cat, sen, date), type="out")

    def had_it(self, out, date):
        """这个月写过同样的，就提醒"""
        have = {r["cat"] for r in self.book.all() if r["date"][:7] == date[:7] and r["type"] == "out" and r["fund"] == MAIN}
        same = [x["cat"] for x in out if x["cat"] in have]
        return f"{int(date[5:7])}月的{'、'.join(same)}" if same else ""


class VoucherWin(Win):
    """付款单：写好付给谁、多少钱，做成 Word，打开就能打印"""

    def __init__(self, app, r=None):
        super().__init__(app, "付款单", 720, 640)
        S = self.S
        self.band("付款单（Payment Voucher）", PLUM, "print")
        bar = tk.Frame(self, bg=BG)
        bar.pack(side="bottom", fill="x", padx=S(24), pady=S(12))
        app.btn(bar, "做好付款单，打开来打印", self.go, "main", "print").pack(side="left")
        app.btn(bar, "关掉", self.close).pack(side="right")
        self.err = app.label(self, "", 0, True, fg=BAD, wraplength=self.wide - S(50))
        self.sc = Scroll(self)
        self.sc.pack(fill="both", expand=True)
        f = tk.Frame(self.sc.body, bg=BG)
        f.pack(fill="x", padx=S(24), pady=S(12))
        f.columnconfigure(1, weight=1)
        self.r = r
        r = r or dict(BLANK, date=dt.date.today().isoformat(), pay="现金")
        self.v = {"party": tk.StringVar(value=r["party"]), "date": tk.StringVar(value=show_date(r["date"])), "what": tk.StringVar(value=r["what"] or r["cat"]), "amount": tk.StringVar(value=rm(r["amount"]) if r["amount"] else ""), "pay": tk.StringVar(value=r["pay"] or "现金")}
        for i, (k, t) in enumerate((("party", "付给谁"), ("date", "日期"), ("what", "做什么用的"), ("amount", "多少钱（RM）"))):
            app.label(f, t, 1, True, fg=DEEP).grid(row=i, column=0, sticky="w", padx=(0, S(16)), pady=S(6))
            e = app.combo(f, self.v[k], values=self.book.parties()) if k == "party" else app.entry(f, self.v[k], 1)
            e.grid(row=i, column=1, sticky="ew", pady=S(6))
            if k == "party":
                e.focus_set()
        app.label(f, "怎样付钱", 1, True, fg=DEEP).grid(row=5, column=0, sticky="nw", padx=(0, S(16)), pady=S(6))
        Chips(app, f, self.v["pay"], PAYS[1:6], self.wide - S(230)).grid(row=5, column=1, sticky="w", pady=S(6))
        self.also = tk.BooleanVar(value=False)
        if self.r is None:
            tk.Checkbutton(f, text=" 做好以后，也把这一笔写进账本", variable=self.also, font=app.F(1), bg=BG, fg=INK, activebackground=BG, selectcolor="#FFFFFF", anchor="w").grid(row=6, column=0, columnspan=2, sticky="w", pady=S(8))
        app.label(f, "跟教会原来的格式一样，有教会的标志，大写的数目也会写好。打印出来，再请批准的人和收钱的人签名。", fg=SOFT, wraplength=self.wide - S(60)).grid(row=7, column=0, columnspan=2, sticky="w", pady=S(6))
        self.sc.wheel()
        self.show()

    def go(self):
        if self.demo:
            return
        try:
            date, amount = to_date(self.v["date"].get()), to_sen(self.v["amount"].get())
        except ValueError:
            return self.oops("日期请写成 日/月/年，多少钱请写数目。")
        if not amount or not self.v["what"].get().strip():
            return self.oops("请写做什么用的，和多少钱。")
        r = dict(self.r or BLANK, type="out", date=date, amount=amount, **{k: self.v[k].get().strip() for k in ("party", "what", "pay")})
        try:
            p = voucher(self.book, [r])
        except OSError:
            return self.oops("付款单存不进去。请先关掉打开着的付款单，再试一次。")
        self.book.log("付款单", (self.r or {}).get("id"), None, p.name)
        app, also = self.app, self.also.get()
        self.close()
        app.note(f"付款单做好了：{p.name}", "打开付款单", lambda: app.open(p))
        app.open(p)
        if also:
            app.new(None, {k: r[k] for k in ("type", "date", "party", "what", "amount", "pay")})


class InstallWin(Win):
    """第一次使用：安装读收据的组件"""

    def __init__(self, app):
        super().__init__(app, "安装组件", 680, 430)
        S = self.S
        self.band("要先安装组件", GOLD, "folder")
        self.t = app.label(self, "只需要装一次，大约下载 120 MB。请先连接网络。\n装好以后，没有网络也可以读收据。\n\n不装的话，可以自己写账，但不能读照片，也不能做 Excel。", 1, wraplength=self.wide - S(50))
        self.t.pack(anchor="w", padx=S(24), pady=(S(14), 0))
        self.p = ttk.Progressbar(self, mode="indeterminate")
        self.s = app.label(self, "", -2, fg=SOFT, wraplength=self.wide - S(50))
        self.s.pack(anchor="w", padx=S(24), pady=S(8))
        b = tk.Frame(self, bg=BG)
        b.pack(side="bottom", fill="x", padx=S(24), pady=S(16))
        self.y = app.btn(b, "现在安装", self.go, "main")
        self.y.pack(side="left")
        self.n = app.btn(b, "以后再装", self.close)
        self.n.pack(side="left", padx=S(10))
        self.busy = False
        self.show()

    def close(self):
        if not self.busy:
            super().close()

    def go(self):
        self.busy = True
        self.y.configure(state="disabled")
        self.n.configure(state="disabled")
        self.t.configure(text="正在安装，大约需要 3 至 10 分钟，看网速而定。\n请不要关掉窗口。")
        self.p.pack(fill="x", padx=self.S(24), pady=self.S(8), before=self.s)
        self.p.start(15)

        def work():
            def tell(s):
                self.app.done.put((lambda *a: self.s.configure(text=s) if self.winfo_exists() else None, None, None, ""))
            why = pip_install([NEED[n] for n in lacking()], tell)
            if not why and lacking(NICE):
                pip_install(list(NICE.values()), tell)
            self.app.done.put((self.end, None, None, why))
        threading.Thread(target=work, daemon=True).start()

    def end(self, _, why):
        self.busy = False
        self.p.stop()
        self.p.pack_forget()
        if not why and not lacking():
            self.close()
            self.app.note("组件装好了。现在可以选照片。")
            return
        self.t.configure(text=why_not(why))
        self.s.configure(text=why[-600:])
        self.y.configure(state="normal", text="再试一次")
        self.n.configure(state="normal")


class RestWin(Win):
    """先休息：告诉她都存好了，还剩什么没有做"""

    def __init__(self, app):
        super().__init__(app, "先休息", 640, 430)
        S, book, day = self.S, app.book, dt.date.today().isoformat()
        self.band("都存好了，放心去休息", PLUM, "cup")
        b = tk.Frame(self, bg=BG)
        b.pack(side="bottom", fill="x", padx=S(24), pady=S(16))
        app.btn(b, "关掉程序", lambda: (self.close(), app.leave()), "main", "off").pack(side="left")
        app.btn(b, "继续做", self.close).pack(side="left", padx=S(10))
        n = sum(x["at"][:10] == day and x["act"] in ("新增", "确认") for x in book.history())
        if n:
            app.label(self, f"今天已经写好 {n} 笔。", 1).pack(anchor="w", padx=S(24), pady=(S(14), 0))
        half_ = [d for d in book.drafts() if d["kind"] != "review"]
        left = [(len(book.all("review")), "张等你检查"), (len(half_), "样写到一半"), (len(book.unread()), "张照片还没有读")]
        text = "\n".join(f"•  {n} {t}" for n, t in left if n)
        app.label(self, "还没做完的：\n" + text if text else "没有做到一半的事。", 1, wraplength=self.wide - S(50)).pack(anchor="w", padx=S(24), pady=S(10))
        app.label(self, "下次打开程序，在「首页」接着做。", fg=SOFT, wraplength=self.wide - S(50)).pack(anchor="w", padx=S(24), pady=S(4))
        self.show()


class HelperWin(Win):
    """小帮手：告诉她每一格要填什么。连接了 AI 就问 AI，没有就用内置的说明。"""

    def __init__(self, app, over=None):
        super().__init__(app, "小帮手", 700, 780, over=over)
        S = self.S
        self.edit = over if isinstance(over, EditWin) else None
        self.busy, self.chat, self.last = False, [], None
        self.outs: dict = {}
        self.mic: Any = None
        self.live = False                               # 正在用说的聊天
        self.yes: Any = None                            # 等她说「好」要做的事
        self.room = (self.beside() if over is not None else self.wide) - S(50)
        top = self.band("小帮手", PLUM, "chat")
        self.sayB = app.btn(top, "", self.flip, "plain", "sound", "s")
        self.sayB.pack(side="right", padx=S(14))
        self.foot = app.label(self, "", -1, fg=SOFT, wraplength=self.room)
        self.foot.pack(side="bottom", fill="x", padx=S(20), pady=(0, S(10)))
        row = tk.Frame(self, bg=BG)
        row.pack(side="bottom", fill="x", padx=S(20), pady=(0, S(8)))
        self.go = app.btn(row, "问", self.ask, "main")
        self.go.pack(side="right")
        self.q = tk.StringVar()
        e = self.box = app.entry(row, self.q, 1, width=10)
        e.pack(side="left", fill="x", expand=True, padx=(0, S(8)))
        m = tk.Frame(self, bg=BG)
        m.pack(side="bottom", fill="x", padx=S(20), pady=S(8))
        self.micB = app.btn(m, "", self.mic_go, "gold", "mic", "b")
        self.micB.pack(side="left")
        self.bar = tk.Canvas(m, height=S(30), bg=BG, highlightthickness=0, width=S(60))
        self.bar.pack(side="left", fill="x", expand=True, padx=S(12))
        self.chips = tk.Frame(self, bg=BG)
        self.chips.pack(side="bottom", fill="x", padx=S(20))
        self.sc = Scroll(self)
        self.sc.pack(fill="both", expand=True, pady=(S(4), S(8)))
        self.show_state()
        self.bind("<Return>", lambda e: self.ask() if not isinstance(e.widget, ttk.Button) else None)
        if over is None:
            self.bubble("告诉我买了什么、用来做什么，我告诉你选哪一个。\n例如：昨天买圣诞节的装饰，68 块，付现金。\n别的也可以问，例如：上个月电费多少？怎样写奉献？")
        self.show(over is None)                         # 旁边有表格的话，两边都可以按
        e.focus_set()
        if app.voice is not None:
            app.voice.warm()                            # 先准备好，等一下回答才会快
        if app.brain is not None and memory()[1] > 3500:
            app.brain.warm()

    def beside(self):
        """放在表格的左边。放不下就盖住照片，格子还是看得见。返回窗口的宽度"""
        S, form, gap, sw = self.S, self.over, self.S(8), self.winfo_screenwidth()
        assert form is not None
        form.update_idletasks()
        w, y = form.winfo_width(), form.winfo_y()
        if form.im is None or S(640) + w + 3 * gap <= sw:
            left = max(form.winfo_x(), min(sw - w - gap, S(640) + 2 * gap))
            form.geometry(f"+{left}+{y}")
        else:
            left = form.right.winfo_rootx()
        me = max(S(400), min(S(640), left - 2 * gap))
        self.geometry(f"{me}x{form.winfo_height()}+{max(0, left - gap - me)}+{y}")
        return me

    def about(self, key=None):
        """说明一格要写什么；没有指定哪一格，就看着这一笔从头说"""
        r = self.edit.record() if self.edit is not None else None
        if key and r:
            self.last = self.bubble(FIELD_HELP["party_in" if key == "party" and r["type"] == "in" else key][0], True)
            self.reply(field_answer(self.book, key, r))
        elif r:
            self.last = self.bubble("这一笔要怎样写？", True)
            self.reply(walk(self.book, r))
        elif isinstance(self.over, UsualWin):
            self.last = self.bubble("每月固定开销怎样写？", True)
            self.reply({"text": "把这个月付了的薪资、租金、水电写进格子，一次存好。\n每个月一样的，已经照上个月填好，请看一看。水费、电费照这个月的单子写。\n还没有付的，把数目删掉，付了再写。\n每一格下面的小字，是上个月付了多少，可以比一比。"})
        else:
            self.last = self.bubble("奉献要怎样写？", True)
            self.reply({"text": "把点好的数目，写进每一种奉献的格子，没有的就留空。\n现金写在「普通奉献（现金）」，转账和扫码写在「普通奉献（网上）」。什一奉献不分现金或转账，都写在一起。\n下面有「帮我数现金」：写每一种钞票有几张，程序会加。\n看一看「总共」对不对，才按「存起来」。"})
        self.lift()

    def show_state(self):
        """按钮上写什么，看装好了没有"""
        v, ai = voice_ready(), self.app.brain is not None
        self.mic_face()
        self.sayB.configure(text=" 会念出来" if not self.book.get("no_say") else " 不念出来")
        if not v:
            self.sayB.pack_forget()
        self.foot.configure(text=("全部在这台电脑里面跑，不用钱，也不会传到网络上。" if v or ai else "用内置的说明回答，不用网络，也不用钱。") + ("AI 也会说错，数目和规定请自己再看一看。" if ai else ""))
        for c in self.chips.winfo_children():
            c.destroy()
        if self.edit is not None:
            xs = ["选哪一个用途？", "哪一本账？", "写清楚要写什么？", "多少钱写哪个数目？"]
        elif self.over is not None:
            xs = ["什一奉献是什么？", "转账的奉献怎样写？", "怎样点算奉献？"] if isinstance(self.over, OfferWin) else ["薪资和 EPF 怎样写？", "还没付的要写吗？"]
        else:
            xs = ["怎样写奉献？", "上个月电费多少？", "写错了怎样改？", "月底要做什么？"]
        self.chip_row(self.chips, xs)

    def chip_row(self, parent, xs):
        """一排小按钮；放不下就换到下一行"""
        S, f, room, used = self.S, None, self.room - (0 if parent is self.chips else self.S(24)), 0
        ft = self.app.font()
        for x in xs:
            w = ft.measure(x) + S(34)
            if f is not None and used + w > room and parent is self.chips:
                break                                   # 下面的小按钮只排一行，留位置给回答
            if f is None or used + w > room:
                f, used = tk.Frame(parent, bg=parent["bg"]), 0
                f.pack(anchor="w", pady=S(2))
            used += w
            self.app.btn(f, x, lambda x=x: self.ask(x), "plain", size="s").pack(side="left", padx=(0, S(6)))

    def bubble(self, text, me=False):
        S, bg = self.S, CREAM if me else TINT
        c = ttk.Frame(self.sc.body, style=self.app.card(bg, bg, BG), padding=(S(14), S(9)))
        c.pack(anchor="e" if me else "w", padx=S(18), pady=S(5))
        f = tk.Frame(c, bg=bg)
        f.pack()
        x = self.app.label(f, text, 1, me, wraplength=self.room - S(50))
        x.pack(anchor="w")
        self.outs[f] = (c, x)
        return f

    def look(self):
        """滚到最新的问题，回答从头看起"""
        if not self.winfo_exists():
            return
        self.sc.wheel()
        self.update_idletasks()
        all_ = max(1, self.sc.body.winfo_reqheight())
        self.sc.cv.yview_moveto((self.outs[self.last][0].winfo_y() - self.S(6)) / all_ if self.last is not None else 0)

    def reply(self, ans, q=""):
        S, f = self.S, self.bubble(ans["text"])
        fill, b = ans.get("fill") or {}, []

        def table(x):
            self.app.label(f, "\n".join(f"{NAMES[k]}：{show_value(k, v)}" for k, v in x.items()), 0, True, bg=BG, wraplength=self.room - S(70), padx=S(12), pady=S(8)).pack(fill="x", pady=(S(8), S(6)))
        new: dict = {}
        if self.edit is not None:
            now = self.edit.record()
            new = {k: fill[k] for k in NAMES if k in fill and (now.get(k) or "") != fill[k]}
            if new:
                table(new)
                b.append(("照这样填", "main", lambda: self.use(new)))
        elif self.over is None and fill.get("cat"):
            if any(k in fill for k in ("date", "amount", "party", "pay", "what")):
                table({k: fill[k] for k in NAMES if fill.get(k)})
            b.append(("照这样写一笔", "main", lambda: self.use(fill)))
        if ans.get("go") and self.over is None:
            b.append((f"打开「{ans['go']}」", "plain", lambda: (self.close(), self.app.go(ans["go"]))))
        demo = ans.get("demo") or (demo_of(q) if q and self.over is None and not fill.get("amount") else "")
        if demo:
            b.insert(0, ("做给我看", "gold", lambda: self.app.show_me(demo)))
        if b:
            g = tk.Frame(f, bg=TINT)
            g.pack(anchor="w", pady=(S(4), S(2)))
            for t, kind, c in b:
                x = self.app.btn(g, t, c, kind)
                x.pack(side="left", padx=(0, S(8)))
                if t == "照这样填":
                    x.configure(command=lambda x=x: (self.use(new), x.configure(text="填好了", state="disabled")))
        if ans.get("more"):
            g = tk.Frame(f, bg=TINT)
            g.pack(anchor="w", pady=(S(4), 0))
            self.chip_row(g, ans["more"])
        self.app.after(40, self.look)
        # 念出来。用说的聊天，念完就接着听
        say, self.yes = ans.get("say") or ans["text"], None
        if self.live:
            if q and not ans.get("sure", True):         # 可能听错了，让她知道听成什么
                say = f"我听到的是，{q}。这个我不太明白。请换一个说法，再说一次。"
            if fill.get("amount"):                      # 数目最容易听错，念一次给她听
                say += f"\n我听到的是 RM {rm(fill['amount'])}。"
            if new:
                say, self.yes = say + "\n要我帮你填进去吗？", lambda: self.use(new)
            elif self.over is None and fill.get("cat") and len(fill) > 3:
                say, self.yes = say + "\n要我帮你写好这一笔吗？你看过再存。", lambda: self.use(fill)
            elif demo:
                say, self.yes = say + "\n要我做给你看吗？", lambda: self.app.show_me(demo)
        if not ans.get("told"):
            self.app.speak(say, self, self.listen_on if self.live else None)
        elif self.live:
            self.listen_on()

    def use(self, fill):
        """照建议填进格子；还是要她自己看过才存"""
        if self.edit is not None:
            self.edit.apply(fill)
            self.edit.focus_set()
        else:
            self.close()
            self.app.new(None, fill)

    def ask(self, q=None):
        q = (self.q.get() if q is None else q).strip()
        if not q or self.busy:
            return
        self.q.set("")
        self.last = self.bubble(q, True)
        r = self.edit.record() if self.edit is not None else None
        num = book_answer(self.book, q) if r is None else None
        if num:
            return self.reply({"text": num, "sure": True}, q)
        own = ask_local(self.book, q, r)
        if own["sure"] or self.app.brain is None:
            return self.reply(own, q)
        self.think(q, r, own)

    def think(self, q, r, own):
        """内置的说明不会回答，就问电脑里的 AI。它说一句，就念一句"""
        self.busy = True
        self.go.configure(state="disabled")
        f = self.bubble("让我想一想……")
        self.app.after(40, self.look)
        x, said, loud = self.outs[f][1], [0], self.app.voice is not None and not self.book.get("no_say")
        if loud:
            self.app.voice.say("让我想一想。")

        def heard(t):
            if self.winfo_exists() and t:
                x.configure(text=t)
                self.look()
                for m in re.finditer(r"[^。！？\n]+[。！？\n]", t[said[0]:]) if loud else ():
                    self.app.voice.more(m[0])
                    said[0] += len(m[0])

        def end(t, why):
            if not self.winfo_exists():
                return
            self.busy = False
            self.go.configure(state="normal")
            self.outs.pop(f)[0].destroy()
            if not t:
                return self.reply(dict(own, text=(f"AI 现在没有办法回答（{why}）。\n\n" if why else "") + own["text"]), q)
            self.chat.append((q, t))
            rest = t[said[0]:].strip()
            if loud:
                self.app.voice.more(rest, self.listen_on if self.live else None)
            self.reply({"text": t, "sure": True, "told": loud, "more": own.get("more", [])[:2] if not self.live else []}, q)
        self.app.brain.ask(llm_messages(self.book, q, r, self.chat), heard, end)

    # ---- 用说的 ----
    def flip(self):
        """要不要念出来"""
        self.app.book.put("no_say", 0 if self.book.get("no_say") else 1)
        self.app.hush()
        self.show_state()

    def mic_face(self, state=""):
        """麦克风按钮的样子"""
        if self.mic is not None:
            t, k, i = "说完了", "bad", "stop"
        elif state == "read":
            t, k, i = "正在听懂……", "soft", "mic"
        elif not voice_ready():
            t, k, i = "用说的（先装，免费）", "soft", "mic"
        else:
            t, k, i = "按这里，用说的", "gold", "mic"
        self.micB.configure(text=" " + t, style=self.app.skin(k, BG, "b"), image=self.app.icon(i, 26, SKINS[k][2]))
        self.bar.delete("all")

    def mic_go(self):
        """按一下开始听；再按一下就是说完了"""
        if self.mic is not None:
            self.mic.over = True
            return
        if not voice_ready():
            return TalkWin(self.app, self)
        self.app.hush()
        if self.app.brain is not None:
            self.app.brain.stop()
        self.live = True
        self.listen()

    def listen_on(self):
        """回答完了，接着听她说"""
        if self.winfo_exists() and self.live and self.mic is None and self.app.showing is None:
            self.listen(7.0)

    def listen(self, wait=9.0):
        """先「嘟」一声，再打开麦克风，才不会把嘟声也听进去"""
        beep(True)
        self.after(220, lambda: self.mic is None and self.winfo_exists() and self.live and self.open_mic(wait))

    def open_mic(self, wait):
        try:
            self.mic = Mic(wait)
        except Exception as e:
            traceback.print_exc()
            self.mic = None
            self.mic_stop()
            return self.bubble_say("打不开麦克风。请看看电脑有没有麦克风，或者耳机的麦克风插好了没有。\nWindows：设定 → 隐私 → 麦克风，打开「让桌面应用使用麦克风」。" if type(e).__name__ != "ImportError" else "说话的组件坏了，请在「设置」再装一次。")
        self.mic_face()
        self.mic_look()

    def mic_look(self):
        """画出声音有多大，她就知道电脑听得到"""
        m, S = self.mic, self.S
        if m is None:
            return
        if not self.winfo_exists():
            return m.stop()
        if not m.over:
            w = self.bar.winfo_width()
            self.bar.delete("all")
            n = max(4, w // S(14))
            for i in range(n):
                h = S(5) + (S(22) * min(1.0, m.level * 1.6 * (0.55 + 0.45 * math.sin(i * 1.7 + time.monotonic() * 9))) if m.level > 0.02 else 0)
                self.bar.create_rectangle(i * S(14), S(15) - h / 2, i * S(14) + S(7), S(15) + h / 2, fill=PLUM if m.level > 0.02 else LINE, width=0)
            self.after(60, self.mic_look)
            return
        m.stop()
        self.mic = None
        if m.zero and m.long > 1:
            self.mic_stop()
            return self.bubble_say("麦克风没有声音。Windows：设定 → 隐私 → 麦克风，打开「让桌面应用使用麦克风」。")
        if m.spoke < 0.25:                              # 没有说话，就静静停下来
            first = self.last is None
            self.mic_stop()
            return self.bubble_say("我没有听到声音。请靠近一点，再按一次。") if first else None
        beep(False)
        self.mic_face("read")
        p = self.app.voice.box / "me.wav"
        m.save(p)
        self.app.voice.hear(p, self.heard)

    def mic_stop(self):
        self.live, self.yes = False, None
        if self.winfo_exists():
            self.mic_face()

    def bubble_say(self, text):
        self.last = self.bubble(text)
        self.app.after(40, self.look)
        self.app.speak(text, self)

    def heard(self, text, why):
        """听懂了"""
        try:
            (self.app.voice.box / "me.wav").unlink()    # 录音用完就删掉
        except OSError:
            pass
        if not self.winfo_exists():
            return
        self.mic_face()
        if not text:
            self.last = self.bubble("我听不清楚，请再说一次。")
            self.app.after(40, self.look)
            return self.app.speak("我听不清楚，请再说一次。", self, self.listen_on)
        yes, self.yes = self.yes, None
        if yes and re.search(r"不|没|免了|算了|等一下|停|别", text) and len(text) <= 10:
            self.last = self.bubble(text, True)
            return self.reply({"text": "好的。还有什么要问我吗？"})
        # 「好」「要」很短，常常听成别的字；反正只是示范或填格子，不会存
        if yes and (len(text) <= 2 or re.match(r"(要|好|可以|行|对|是|嗯|哦|来|请|麻烦|当然|没问题|ok|okay|yes|做给我看|示范|帮我)", text, re.I)) and len(text) <= 12:
            self.last = self.bubble(text, True)
            return yes()
        if re.fullmatch(r"(没有了?|没了|不用了?|谢谢你?|多谢|再见|拜拜|好了|就这样|没事了?|停)[，。 ]*(谢谢你?|再见|拜拜)?[。！]*", text):
            self.last = self.bubble(text, True)
            self.live = False
            return self.reply({"text": "不客气，有需要再叫我。"})
        d = demo_of(text) if re.search(r"做给我看|示范|指给我看|教我|带我", text) and self.over is None else ""
        if d:
            self.last = self.bubble(text, True)
            return self.app.show_me(d)
        self.ask(text)

    def close(self):
        if self.mic is not None:
            self.mic.stop()
            self.mic = None
        self.live = False
        if self.app.showing is None:
            self.app.hush()
        if self.app.brain_ is not None:
            self.app.brain_.stop()
        super().close()


def beep(up):
    """嘟一声：开始听、听完了"""
    def go():
        try:
            if os.name == "nt":
                import winsound
                winsound.Beep(880 if up else 587, 110)
        except RuntimeError:
            pass
    threading.Thread(target=go, daemon=True).start()


def nice_steps(lo, hi, most):
    """左边的刻度：0、5,000、10,000 这样整齐的数"""
    raw = max(hi - lo, 1) / most
    k = 10 ** math.floor(math.log10(raw))
    step = next(m * k for m in (1, 2, 2.5, 5, 10) if m * k >= raw * 0.999)
    a, out = math.floor(lo / step + 1e-9), []
    while a * step < hi + step * 0.999:
        out.append(a * step)
        a += 1
    return out


def sketch(app, parent, p, w, h, small=False):
    """在窗口里画图表。有 Pillow 就画得很平滑，没有也画得出来。small：给她选图用的小图，不写数目"""
    S, bg = app.S, parent["bg"]
    cv = tk.Canvas(parent, width=w, height=h, bg=bg, highlightthickness=0, bd=0)
    if p["none"]:
        cv.create_text(w / 2, h / 2, text="这段时间没有数目", font=app.font(1), fill=SOFT)
        return cv
    ops, texts, spots_ = [], [], []                     # 形状、字、鼠标碰到时要说的话
    ft = app.font(-4 if small else -2)
    fb = app.font(-4 if small else -2, True)
    lh, ss, n = ft.metrics("linespace"), p["series"], len(p["labels"])
    put = lambda x, y, t, a="center", c=INK, f=ft: texts.append((x, y, t, a, c, f))
    say = lambda s, i: (p["labels"][i].replace("\n", " ") + ("  " + s["name"] if len(ss) > 1 else "") + f"：RM {rm(s['cells'][i][0])}").strip("：")

    def fit(t, room, f=ft):
        while len(t) > 2 and f.measure(t) > room:
            t = t[:-2] + "…" if t.endswith("…") else t[:-1] + "…"
        return t
    y0 = S(4)
    if p["look"] == "pie":
        cells = ss[0]["cells"]
        total = sum(x[0] for x in cells) or 1
        r = min(h / 2 - S(8), w * (0.2 if not small else 0.22))
        cx, cy, a = S(8) + r, h / 2, 90.0
        for i, x in enumerate(cells):
            d = -360 * x[0] / total
            ops.append(("pie", cx, cy, r, a, d, p["hues"][i]))
            spots_.append((cx, cy, r, a, d, say(ss[0], i)))
            a += d
        x0, row = cx + r + S(16 if small else 28), min(lh * 1.7, (h - S(8)) / len(cells))
        y = h / 2 - row * len(cells) / 2 + row / 2
        for i, x in enumerate(cells):
            ops.append(("rect", x0, y - lh * 0.36, x0 + lh * 0.72, y + lh * 0.36, p["hues"][i], S(3)))
            pc = f"{x[0] * 100 / total:.0f}%"
            put(x0 + lh, y, pc if not small else fit(p["labels"][i], w - x0 - lh), "w", INK, fb if not small else ft)
            if not small:
                x1 = x0 + lh + fb.measure("100% ")
                money = rm(x[0])
                room = w - x1 - ft.measure(money) - S(14)
                put(x1, y, fit(p["labels"][i], room), "w")
                put(w - S(4), y, money, "e", SOFT)
                spots_.append((x0, y - row / 2, w, y + row / 2, say(ss[0], i)))
            y += row
    elif p["look"] == "bar":
        cells = ss[0]["cells"]
        if small:
            cells = cells[:6]
        names = [fit(t, w * 0.42) for t in p["labels"][:len(cells)]]
        left = max(ft.measure(t) for t in names) + S(10)
        lo, hi = min(0, *(x[0] for x in cells)), max(1, *(x[0] for x in cells))
        tail = 0 if small else ft.measure(rm(max(abs(lo), hi)) + "-") + S(10)
        k = (w - left - tail - S(4)) / (hi - lo)
        zero, row = left - lo * k, min(S(60), (h - S(4)) / len(cells))
        th = min(S(24), row * 0.68)
        for i, x in enumerate(cells):
            y = S(2) + row * (i + 0.5)
            put(left - S(8), y, names[i], "e")
            a, b = sorted((zero, zero + x[0] * k))
            ops.append(("rect", a, y - th / 2, max(b, a + 2), y + th / 2, LOSS_HUE if x[0] < 0 else p["hues"][i], S(4), (0, 1, 1, 0) if x[0] >= 0 else (1, 0, 0, 1)))
            if not small:
                put(b + S(7), y, rm(x[0]), "w", BAD if x[0] < 0 else INK)
            spots_.append((0, y - row / 2, w, y + row / 2, say(ss[0], i)))
        ops.append(("line", [(zero, S(2)), (zero, S(2) + row * len(cells))], "#C9C1D4", 1))
    else:
        if len(ss) > 1 and not small:                   # 颜色代表什么
            x = S(4)
            for s in ss:
                room = lh * 0.95 + ft.measure(s["name"]) + S(18)
                if x + room > w and x > S(4):
                    x, y0 = S(4), y0 + lh * 1.25
                ops.append(("rect", x, y0 + lh * 0.14, x + lh * 0.72, y0 + lh * 0.86, s["hue"], S(3)))
                put(x + lh * 0.95, y0 + lh / 2, s["name"], "w")
                x += room
            y0 += lh * 1.6
        tell = chart_tell(p) and not small and max(ft.measure(f"{x[0] / 100:,.0f}") for x in ss[0]["cells"]) + S(4) < (w - S(4)) / n
        if p["stack"]:
            tops = [sum(s["cells"][i][0] for s in ss) for i in range(n)]
        else:
            tops = [x[0] for s in ss for x in s["cells"]]
        lo, hi = min(0, *tops) / 100, max(1, *tops) / 100
        ticks = nice_steps(lo, hi, 4 if small else 5)
        lo, hi = ticks[0], ticks[-1]
        if tell and lo < 0:                             # 红色的数目写在条子下面，要留位置
            lo -= (hi - lo) * 0.09
        left = S(4) if tell or small else max(ft.measure(f"{t:,.0f}") for t in ticks) + S(10)
        two = any("\n" in t for t in p["labels"]) and not small
        bottom = h - (lh * (2 if two else 1) + S(6))
        top = y0 + (lh + S(4) if tell or p["look"] == "line" and not small else S(6))
        Y = lambda v: bottom - (v - lo) * (bottom - top) / (hi - lo)
        for t in ticks:
            if not tell or t == 0:
                ops.append(("line", [(left, Y(t)), (w, Y(t))], "#C9C1D4" if t == 0 else "#ECE7F2", 1))
            if not tell and not small:
                put(left - S(8), Y(t), f"{t:,.0f}", "e", SOFT)
        slot = (w - left) / n
        every = max(1, math.ceil(max(ft.measure(t.split("\n")[0]) for t in p["labels"]) * 1.12 / slot))
        for i, t in enumerate(p["labels"]):
            x = left + slot * (i + 0.5)
            a, _, b = t.partition("\n")
            if i % every == 0:
                put(x, bottom + S(4) + lh / 2, fit(a, slot * every), c=SOFT if len(ss) > 1 or p["along"] else INK)
            if two and b:
                put(max(x, left + ft.measure(b) / 2), bottom + S(4) + lh * 1.5, b, c=SOFT)
            if len(ss) == 1 or p["stack"] or p["look"] == "line":
                spots_.append((x - slot / 2, y0, x + slot / 2, h, "\n".join(say(s, i) for s in ss if s["cells"][i][0] or len(ss) == 1)))
        if p["look"] == "line":
            ends = line_ends(p)
            for j, s in enumerate(ss):
                pts = [(left + slot * (i + 0.5), Y(x[0] / 100)) for i, x in enumerate(s["cells"])]
                ops.append(("line", pts, s["hue"], S(3)))
                ops += [("dot", x, y, S(3 if small else 5), s["hue"]) for x, y in pts]
                if not small and j in ends:
                    t = f"{s['cells'][-1][0] / 100:,.0f}"
                    side = 1 if ends[j] == "below" and pts[-1][1] + S(10) + lh < bottom else -1
                    put(min(pts[-1][0], w - fb.measure(t) / 2), pts[-1][1] + side * (S(8) + lh / 2), t, f=fb)
        else:
            m = 1 if p["stack"] else len(ss)
            bw = min(S(34 if m == 1 else 26), slot * 0.74 / m)
            for i in range(n):
                x, up = left + slot * (i + 0.5) - bw * m / 2, 0.0
                for j, s in enumerate(ss):
                    v = s["cells"][i][0] / 100
                    a = x + (0 if p["stack"] else bw * j)
                    if p["stack"]:
                        b, up = up, up + v
                        if v:
                            ops.append(("rect", a, Y(up), a + bw, Y(b) - (1 if b else 0), s["hue"], 0))
                    elif v:
                        ops.append(("rect", a + (1 if m > 1 else 0), min(Y(v), Y(0) - 1), a + bw - (1 if m > 1 else 0), max(Y(v), Y(0)), LOSS_HUE if v < 0 and p["sign"] else p["hues"][i] if p["hues"] else s["hue"], S(4), (1, 1, 0, 0) if v > 0 else (0, 0, 1, 1)))
                        if m > 1:
                            spots_.append((a, y0, a + bw, h, say(s, i)))
                    if tell:
                        put(a + bw / 2, Y(v) + (lh / 2 + S(2)) * (1 if v < 0 else -1), f"{v:,.0f}", c=BAD if v < 0 else INK)
    smooth(app, cv, ops, w, h, bg)
    for x, y, t, a, c, f in texts:
        cv.create_text(x, y, text=t, anchor=a, fill=c, font=f)
    if not small:
        hover(app, cv, spots_, w)
    return cv


def smooth(app, cv, ops, w, h, bg):
    """把形状画上去"""
    try:
        from PIL import Image, ImageDraw
    except ImportError:
        for o in ops:
            if o[0] == "rect":
                cv.create_rectangle(*o[1:5], fill=o[5], width=0)
            elif o[0] == "line":
                cv.create_line(*[v for xy in o[1] for v in xy], fill=o[2], width=o[3])
            elif o[0] == "dot":
                cv.create_oval(o[1] - o[3], o[2] - o[3], o[1] + o[3], o[2] + o[3], fill=o[4], outline=bg, width=2)
            else:
                _, x, y, r, a, d, c = o
                cv.create_oval(x - r, y - r, x + r, y + r, fill=c, width=0) if abs(d) > 359.9 else cv.create_arc(x - r, y - r, x + r, y + r, start=a, extent=d, fill=c, outline=bg, width=2)
        return
    k = 3
    im = Image.new("RGB", (w * k, h * k), bg)
    d_ = ImageDraw.Draw(im)
    for o in ops:
        if o[0] == "rect":
            x0, y0, x1, y1 = [round(v * k) for v in o[1:5]]
            if x1 > x0 and y1 > y0:
                d_.rounded_rectangle((x0, y0, x1 - 1, y1 - 1), min(o[6] * k, (x1 - x0) // 2, (y1 - y0) // 2), fill=o[5], corners=tuple(map(bool, o[7] if len(o) > 7 else (1, 1, 1, 1))))
        elif o[0] == "line":
            d_.line([(round(x * k), round(y * k)) for x, y in o[1]], fill=o[2], width=round(o[3] * k), joint="curve")
        elif o[0] == "dot":
            for r, c in ((o[3] + app.k * 1.5, bg), (o[3], o[4])):
                d_.ellipse([v * k for v in (o[1] - r, o[2] - r, o[1] + r, o[2] + r)], fill=c)
        else:
            _, x, y, r, a, d, c = o
            d_.pieslice([v * k for v in (x - r, y - r, x + r, y + r)], -a, -a - d, fill=c)
    for o in ops:                                       # 圆饼图每一块之间留一条白线
        if o[0] == "pie" and abs(o[5]) < 359.9:
            _, x, y, r, a, d, c = o
            q = math.radians(a)
            d_.line([(x * k, y * k), ((x + math.cos(q) * r * 1.02) * k, (y - math.sin(q) * r * 1.02) * k)], fill=bg, width=2 * k)
    f = io.BytesIO()
    im.reduce(k).save(f, "PNG", compress_level=1)
    cv.im_ = tk.PhotoImage(master=cv, data=f.getvalue())
    cv.create_image(0, 0, image=cv.im_, anchor="nw")


def hover(app, cv, spots_, w):
    """鼠标放在哪里，就写那里的数目"""
    S = app.S

    def find(x, y):
        for s in reversed(spots_):
            if len(s) == 5:
                if s[0] <= x <= s[2] and s[1] <= y <= s[3]:
                    return s[4]
            elif math.hypot(x - s[0], y - s[1]) <= s[2]:
                a = math.degrees(math.atan2(s[1] - y, x - s[0]))
                if (s[3] - a) % 360 <= -s[4]:
                    return s[5]

    def move(e):
        t = find(e.x, e.y)
        cv.delete("tip")
        if t:
            i = cv.create_text(0, 0, text=t, font=app.font(-1, True), fill="#FFFFFF", anchor="nw", tags="tip")
            b = cv.bbox(i)
            tw, th = b[2] - b[0] + S(18), b[3] - b[1] + S(10)
            x = min(max(0, e.x + S(14)), max(0, w - tw))
            y = e.y - th - S(10) if e.y > th + S(14) else e.y + S(20)
            r = cv.create_rectangle(x, y, x + tw, y + th, fill=INK, width=0, tags="tip")
            cv.tag_lower(r, i)
            cv.coords(i, x + S(9), y + S(5))
    cv.bind("<Motion>", move)
    cv.bind("<Leave>", lambda e: cv.delete("tip"))


class PicButton(tk.Frame):
    """有图的按钮：看图就知道是哪一种"""

    def __init__(self, app, parent, make, title, text, command, room, on=False):
        S = app.S
        line = GOLD if on else LINE
        super().__init__(parent, bg=line, cursor="hand2", takefocus=1)
        f = tk.Frame(self, bg=CREAM if on else BG)
        f.pack(fill="both", expand=True, padx=S(3) if on else S(1), pady=S(3) if on else S(1))
        v = make(f)
        v.pack(padx=S(10), pady=(S(8), 0))
        a = app.label(f, title, 0 if room < S(200) else 1, True, fg=DEEP, wraplength=room, anchor="center" if not text else "w")
        a.pack(fill="x", padx=S(10), pady=(S(4), 0 if text else S(6)))
        kids = [self, f, v, a]
        if text:
            b = app.label(f, text, -1, fg=SOFT, wraplength=room)
            b.pack(fill="x", padx=S(10), pady=(0, S(8)))
            kids.append(b)
        for x in kids:
            x.bind("<Button-1>", lambda e: command())
            x.bind("<Enter>", lambda e: self.configure(bg=PLUM))
            x.bind("<Leave>", lambda e: self.configure(bg=line))
        self.bind("<FocusIn>", lambda e: self.configure(bg=PLUM))
        self.bind("<FocusOut>", lambda e: self.configure(bg=line))
        self.bind("<Return>", lambda e: command())
        self.bind("<space>", lambda e: command())


class GalleryWin(Win):
    """选图表：看图片选，图片就是用自己的账画出来的"""

    def __init__(self, app):
        super().__init__(app, "加一个图表", 1080, 780)
        S = self.S
        self.band("想看什么？按一下那张图", GOLD, "chart")
        b = tk.Frame(self, bg=BG)
        b.pack(side="bottom", fill="x", padx=S(22), pady=S(12))
        app.btn(b, "不要了", self.close).pack(side="right")
        app.label(b, "图里的数目是你自己的账。放进去以后，还可以改时间和图的样子。", fg=SOFT).pack(side="left")
        self.sc = Scroll(self)
        self.sc.pack(fill="both", expand=True)
        g = tk.Frame(self.sc.body, bg=BG)
        g.pack(fill="both", expand=True, padx=S(16), pady=S(8))
        T, cols = Tally(app.book), 3
        w = (self.wide - S(60)) // cols - S(38)
        have = [{k: c[k] for k in ("what", "when", "look")} for c in chart_list(app.book) if not c["name"]]
        for i, (c, name, text) in enumerate([*CHART_SET, (None, "自己做一个", "自己选看什么、哪段时间、用什么图")]):
            g.columnconfigure(i % cols, weight=1, uniform="g")
            if c is None:
                make = lambda f, w=w: self.blank(f, w)
            else:
                p = chart_plan(app.book, c, app.ym, T)
                make = lambda f, p=p, w=w: sketch(app, f, p, w, S(150), True)
            x = PicButton(app, g, make, name + ("（已经有了）" if c in have else ""), text, lambda c=c, had=c in have: self.take(c, had), w)
            x.grid(row=i // cols, column=i % cols, sticky="nsew", padx=S(7), pady=S(7))
        self.sc.wheel()
        self.show()

    def blank(self, f, w):
        S = self.S
        v = tk.Canvas(f, width=w, height=S(150), bg=f["bg"], highlightthickness=0, bd=0)
        v.create_image(w / 2, S(75), image=self.app.icon("plus", 64, LILAC))
        return v

    def take(self, c, had):
        app = self.app
        if c is None:
            self.close()
            return ChartWin(app, {"what": "pick", "items": ["in", "out"], "when": "last12"}, None)
        if had and not app.ask("这个图表已经有了。要再放一个一样的吗？", self):
            return
        self.close()
        app.chart_put([*chart_list(app.book), chart_fix(c)], "加好了。做 Excel 的时候，会放在「图表」那一页。")
        app.update_idletasks()
        app.cS.cv.yview_moveto(1)


class ChartWin(Win):
    """改一个图表：左边选，右边马上看到"""

    def __init__(self, app, c, at):
        super().__init__(app, "图表", 1180, 780)
        S, self.at = self.S, at
        self.c = chart_fix(c)
        self.T = Tally(app.book)
        self.band("改这个图表" if at is not None else "做一个新的图表", PLUM, "chart")
        b = tk.Frame(self, bg=BG)
        b.pack(side="bottom", fill="x", padx=S(22), pady=S(12))
        app.btn(b, "好了，放进报告", self.save, "main", "check").pack(side="left")
        app.btn(b, "不要改", self.close).pack(side="left", padx=S(8))
        m = tk.Frame(self, bg=BG)
        m.pack(fill="both", expand=True)
        self.lw = min(S(500), int(self.wide * 0.44))
        R = tk.Frame(m, bg=BG)
        R.pack(side="right", fill="both", expand=True, padx=S(20), pady=S(10))
        self.pv = R
        self.pw = self.wide - self.lw - S(80)
        self.sc = Scroll(m)
        self.sc.pack(side="left", fill="both")
        self.sc.cv.configure(width=self.lw)
        self.name = tk.StringVar(value=self.c["name"])
        self.name.trace_add("write", lambda *a: self.typed())
        self.vars = {k: tk.StringVar(value=self.c[k]) for k in ("what", "when")}
        self.fine = tk.StringVar(value="fine" if self.c["fine"] else "big")
        self.wait_ = None
        self.fill()
        self.draw()
        self.show()

    def part(self, text):
        self.app.label(self.sc.body, text, 1, True, fg=DEEP).pack(anchor="w", padx=self.S(20), pady=(self.S(12), self.S(4)))

    def fill(self):
        S, app, b, c = self.S, self.app, self.sc.body, self.c
        for x in b.winfo_children():
            x.destroy()
        room = self.lw - S(44)
        self.part("1.  看什么？")
        Chips(app, b, self.vars["what"], list(WHAT), room, command=lambda: self.turn("what"), names=WHAT).pack(anchor="w", padx=S(20))
        if c["what"] == "out":
            Chips(app, b, self.fine, ["big", "fine"], room, command=self.turn_fine, names={"big": "只看大类", "fine": "分细一点"}).pack(anchor="w", padx=S(20), pady=(S(6), 0))
        self.part("2.  哪段时间？")
        Chips(app, b, self.vars["when"], CAN.get(c["what"], tuple(WHEN)), room, command=lambda: self.turn("when"), names=WHEN).pack(anchor="w", padx=S(20))
        self.part("3.  用什么图？")
        f = tk.Frame(b, bg=BG)
        f.pack(anchor="w", padx=S(20))
        for k in chart_looks(c):
            PicButton(app, f, lambda p, k=k: self.sample(p, k), LOOK[k], "", lambda k=k: self.turn_look(k), S(104), k == c["look"]).pack(side="left", padx=(0, S(8)))
        n = 4
        if c["what"] == "pick":
            self.part("4.  要看哪几样？可以选很多")
            n = 5
            self.many(b, room)
        self.part(f"{n}.  标题（可以不写）")
        app.entry(b, self.name).pack(fill="x", padx=S(20), pady=(0, S(16)))
        self.sc.wheel()

    def sample(self, parent, k):
        """四种图的样子"""
        vals = {"col": [3, 5, 4, 7], "line": [3, 5, 4, 7], "bar": [7, 5, 3, 2], "pie": [45, 30, 15, 10]}[k]
        cells = [(v * 100, "in:x", "2026-01-01", "2026-02-01") for v in vals]
        p = {"none": False, "look": k, "labels": [""] * 4, "series": [{"name": "", "hue": IN_HUE, "cells": cells}], "hues": HUES[:4] if k == "pie" else [IN_HUE] * 4, "stack": False, "sign": False, "along": k == "line"}
        v = sketch(self.app, parent, p, self.S(96), self.S(64), True)
        return v

    def many(self, b, room):
        """自己选：按一下加进去，再按一下拿掉"""
        app, S, book = self.app, self.S, self.app.book
        used = {(r[1], r[2]) for r in self.T.rows}
        cats = lambda t: [f"{t}:{x}" for x in [*book.cats(t), *sorted({c for k, c in used if k == t} - set(book.cats(t)))] if (t, x) in used]
        for head, keys in (("总数", list(ITEMS)), ("支出的大类", [f"grp:{x}" for x in self.T.parts]), ("每一本账", [f"fund:{f}" for f, _ in book.books()]), ("收入", cats("in")), ("支出", cats("out"))):
            if not keys:
                continue
            app.label(b, head, fg=SOFT).pack(anchor="w", padx=S(20), pady=(S(6), 0))
            f, used_ = None, 0
            for k in keys:
                t = item_name(k)
                on_ = k in self.c["items"]
                w = app.font(0, on_).measure(t) + S(34)
                if f is None or used_ + w > room:
                    f, used_ = tk.Frame(b, bg=BG), 0
                    f.pack(anchor="w", padx=S(20), pady=S(2))
                used_ += w + S(6)
                app.btn(f, t, lambda k=k: self.toggle(k), "on" if on_ else "soft", size="s").pack(side="left", padx=(0, S(6)))

    def toggle(self, k):
        c = self.c
        if k in c["items"]:
            c["items"] = [x for x in c["items"] if x != k]
        elif len(c["items"]) >= 8:
            return self.app.say("最多选 8 样，再多就看不清楚了。请先按一下不要的，拿掉它。", parent=self)
        else:
            c["items"] = [*c["items"], k]
        self.again()

    def turn(self, k):
        self.c[k] = self.vars[k].get()
        if k == "what" and self.c["what"] == "pick" and not self.c["items"]:
            self.c["items"] = ["in", "out"]
        self.again()

    def turn_fine(self):
        self.c["fine"] = self.fine.get() == "fine"
        self.again()

    def turn_look(self, k):
        self.c["look"] = k
        self.again()

    def again(self):
        """选项变了，左边右边都重画，但左边不要跳回最上面"""
        self.c = chart_fix(self.c)
        for k, v in self.vars.items():
            if v.get() != self.c[k]:
                v.set(self.c[k])
        at = self.sc.cv.yview()[0]
        self.fill()
        self.update_idletasks()
        self.sc.cv.yview_moveto(at)
        self.draw()

    def typed(self):
        self.c["name"] = self.name.get().strip()[:40]
        if self.wait_:
            self.after_cancel(self.wait_)
        self.wait_ = self.after(300, self.draw)

    def draw(self):
        S, app = self.S, self.app
        self.wait_ = None
        for x in self.pv.winfo_children():
            x.destroy()
        p = chart_plan(app.book, self.c, app.ym, self.T)
        app.label(self.pv, p["title"], 2, True, fg=DEEP, wraplength=self.pw).pack(anchor="w", pady=(S(4), S(8)))
        c, f = app.box(self.pv, 12)
        c.pack(anchor="w")
        sketch(app, f, p, self.pw - S(28), min(S(400), self.tall - S(300))).pack()
        app.label(self.pv, chart_words(p) if self.c["items"] or self.c["what"] != "pick" else "请在左边选要看的东西。", 1, wraplength=self.pw).pack(anchor="w", pady=S(10))

    def save(self):
        app, cs = self.app, chart_list(self.app.book)
        if self.c["what"] == "pick" and not self.c["items"]:
            return app.say("请先选要看的东西。", parent=self)
        if self.at is None or self.at >= len(cs):
            cs.append(self.c)
        else:
            cs[self.at] = self.c
        self.close()
        app.chart_put(cs, "图表存好了。做 Excel 的时候，会放在「图表」那一页。")


class PhoneWin(Win):
    """第一次给手机扫 QR；以后只要在手机按「拍照」"""

    def __init__(self, app):
        was = app.book.get("phone_ip")
        ok = bool(app.book.get("phone_ok")) and was in my_addresses()
        super().__init__(app, "用手机拍照", 940, 720)
        S = self.S
        self.head_ = self.band("请在手机按「拍照」" if ok else "Wi-Fi 换了，请用手机再扫一次" if was else "第一次：用手机扫这个 QR 码", GOLD, "phone").winfo_children()[-1]
        b = tk.Frame(self, bg=BG)
        b.pack(side="bottom", fill="x", padx=S(24), pady=S(12))
        self.goB = app.btn(b, "去检查", self.check, "main", "check")
        self.shutB = app.btn(b, "关掉这个窗口", self.close)
        self.shutB.pack(side="left")
        app.label(b, "关掉也可以，手机一样能传照片来。", fg=SOFT).pack(side="left", padx=S(12))
        self.sc = Scroll(self)
        self.sc.pack(fill="both", expand=True)
        f = tk.Frame(self.sc.body, bg=BG)
        f.pack(fill="both", expand=True, padx=S(24), pady=S(12))
        L = tk.Frame(f, bg=BG)
        L.pack(side="left", anchor="n", padx=(0, S(24)))
        self.ips = my_addresses()
        self.at = 0
        self.pic_ = tk.Label(L, bg="#FFFFFF", bd=0)
        self.pic_.pack()
        self.url_ = app.label(L, "", -1, fg=SOFT, anchor="center")
        self.url_.pack(fill="x")
        if len(self.ips) > 1:
            app.btn(L, "扫了打不开？换一个", self.turn, "plain", size="s").pack(pady=S(6))
        R = tk.Frame(f, bg=BG)
        R.pack(side="left", fill="both", expand=True, anchor="n")
        room = self.wide - S(450)
        self.state = app.label(R, "", 3, True, fg=DEEP, wraplength=room)
        self.state.pack(anchor="w", pady=(0, S(8)))
        first = ("1.  手机和这台电脑，连同一个 Wi-Fi。\n2.  打开手机的相机，对着左边的 QR 码，按跳出来的网址。\n3.  手机会出现一个很大的「拍照」。按下去，拍好就会自己传来电脑。\n4.  把这一页放在手机的主画面，以后一按就开：\n    •  iPhone：按下面的「分享」，再按「加入主画面」。\n    •  Android：按右上角的三点，再按「添加到主屏幕」。")
        after = ("1.  在手机打开「拍收据」，按很大的「拍照」。\n2.  拍好会自己传来电脑，电脑马上开始读。\n3.  转账和电子钱包的截图，按「选手机里的图」。\n\n手机打不开那一页？请再扫一次左边的 QR 码。")
        app.label(R, after if ok else first, 1, wraplength=room).pack(anchor="w")
        c, g = app.box(R, 14, CREAM, GOLD)
        c.pack(fill="x", pady=(S(14), 0))
        app.label(g, "手机打不开？", 0, True, bg=CREAM).pack(anchor="w")
        app.label(g, "•  Windows 如果问要不要让 Python 使用网络，请按「允许」（Allow）。\n•  手机不要用自己的 data，要连 Wi-Fi。\n•  没有 Wi-Fi 的话，让电脑连手机的 hotspot 也可以。\n•  不小心按了「取消」？在 Windows 找「允许应用通过防火墙」，按「更改设置」，把 Python 右边两格都打勾。", wraplength=room - S(30), bg=CREAM).pack(anchor="w")
        self.start = time.time()
        self.had_n = app.link.n
        self.draw()
        self.sc.wheel()
        self.look()
        self.show(False)

    def draw(self):
        if not self.ips:
            self.state.configure(text="这台电脑还没有连 Wi-Fi。请先连上，再打开这个窗口。", fg=BAD)
            return
        ip = self.ips[self.at % len(self.ips)]
        u = self.app.link.url(ip)
        self.im_ = tk.PhotoImage(master=self, data=qr_png(u, self.S(370)))
        self.pic_.configure(image=self.im_)
        self.url_.configure(text=u)
        self.ip = ip

    def check(self):
        self.close()
        self.app.check_first()

    def turn(self):
        self.at += 1
        self.draw()

    def look(self):
        """看手机连上了没有"""
        if not self.winfo_exists():
            return
        if self.ips:
            link = self.app.link
            if link is not None and link.seen > self.start:
                if self.app.book.get("phone_ip") != self.ip:
                    self.app.book.put("phone_ip", self.ip)
                n, left = link.n - self.had_n, self.app.total - self.app.count
                if self.head_["text"] != "手机连上了":
                    self.head_.configure(text="手机连上了")
                self.state.configure(text="请在手机按「拍照」。" if not n else f"收到 {n} 张。电脑正在读……" if left > 0 else f"收到 {n} 张，都读好了。可以继续拍，或者按下面的「去检查」。", fg=GOOD)
                if n and left <= 0 and not self.goB.winfo_manager() and self.app.book.all("review"):
                    self.goB.pack(side="left", padx=(0, self.S(8)), before=self.shutB)
            elif time.time() - self.start > 45:
                self.state.configure(text="还没有连上。请看下面的「手机打不开？」", fg=BAD)
            else:
                self.state.configure(text="等手机连接……", fg=DEEP)
        self.after(700, self.look)


def month_story(book, ym):
    """每月报告，用说的"""
    S, L = book.sheet(ym), []
    if not S["parts"]:
        return f"{ym_name(ym)}还没有写账。"
    L.append(f"{ym_name(ym)}的教会账。上个月剩下 RM {rm(S['last'])}。")
    for t, a, b in (("in", "收到", S["in"]), ("out", "用掉", S["out"])):
        rows: dict = {}
        for p in S["parts"]:
            if p["type"] == t:
                for label, sen, *_ in p["lines"]:
                    n = label if t == "in" else part_name(p["head"], p["sub"])
                    rows[n] = rows.get(n, 0) + sen
        top = sorted(rows.items(), key=lambda x: -x[1])[:2]
        L.append(f"这个月{a} RM {rm(b)}" + ("，最多的是" + "，还有".join(f"{n} RM {rm(v)}" for n, v in top) if top else "") + "。")
    L.append(f"收到的比用掉的多 RM {rm(S['bal'])}。" if S["bal"] >= 0 else f"用掉的比收到的多 RM {rm(-S['bal'])}。")
    L.append(f"现在教会账还有 RM {rm(S['grand'])}。")
    for x in book.pockets([r for r in book.all() if r["date"][:7] <= ym]):
        if x[0] != MAIN and x[4] < 0:
            L.append(f"{x[0]}用过头了，多用了 RM {rm(-x[4])}。")
    return "\n".join(L)


class Getter:
    """在后面下载声音和 AI。窗口关掉也会继续；程序关掉的话，下次接着下载"""

    def __init__(self, app, ai):
        self.app, self.ai, self.state, self.text, self.part, self.why, self.stop = app, ai, "run", "正在准备……", 0.0, "", False
        self.t0, self.b0, self.what = time.monotonic(), 0, ""
        threading.Thread(target=self.run, daemon=True).start()

    def tell(self, what, have, total):
        if what != self.what:
            self.what, self.t0, self.b0 = what, time.monotonic(), have
        gone = time.monotonic() - self.t0
        left = (total - have) * gone / max(1, have - self.b0) if gone > 3 and have > self.b0 and total else 0
        self.part = have / total if total else 0.0
        self.text = f"{what}" + (f"：{have >> 20} / {total >> 20} MB" if total > 1 << 20 else "") + (f"，大约还要 {math.ceil(left / 60)} 分钟" if left else "")

    def run(self):
        try:
            miss = lacking(VOICE_NEED)
            if miss:
                self.tell("正在装小组件", 0, 0)
                log = pip_install([VOICE_NEED[n] for n in miss], lambda t: self.tell("正在装小组件", 0, 0))
                if log:
                    raise OSError(why_not(log))
            get_voice(self.tell, lambda: self.stop)
            if self.ai:
                get_brain(self.tell, lambda: self.stop)
            self.state = "ok"
        except Halt:
            self.state = "stop"
        except Exception as e:
            traceback.print_exc()
            self.state, self.why = "bad", str(e)
        self.app.done.put((lambda *a: self.finish(), None, None, ""))

    def finish(self):
        app = self.app
        if self.state == "ok":
            app.note("说话的功能装好了。按「跟我说话」试试看。", "试试看", app.talk)
        elif self.state == "bad":
            app.note("还没有下载完。" + self.why[:60], "再试一次", lambda: TalkWin(app))
        if app.at == "设置":
            app.show_talk()


class TalkWin(Win):
    """第一次：下载声音和 AI，全部免费"""

    def __init__(self, app, over=None):
        super().__init__(app, "说话和 AI", 720, 560, over=over)
        S = self.S
        self.band("让小帮手会说话", GOLD, "mic")
        room = self.wide - S(50)
        self.t = app.label(self, "", 1, wraplength=room)
        self.t.pack(anchor="w", padx=S(24), pady=(S(16), S(8)))
        self.s = app.label(self, "", 1, True, fg=DEEP, wraplength=room)
        self.s.pack(anchor="w", padx=S(24), pady=(S(4), S(4)))
        self.p = ttk.Progressbar(self, maximum=1000)
        self.b = tk.Frame(self, bg=BG)
        self.b.pack(side="bottom", fill="x", padx=S(24), pady=S(16))
        self.state = ""
        self.look()
        self.show(over is None)

    def buttons(self, *xs):
        for c in self.b.winfo_children():
            c.destroy()
        for text, go, kind in xs:
            self.app.btn(self.b, text, go, kind).pack(side="left", padx=(0, self.S(8)))

    def look(self):
        """照现在的情形写"""
        if not self.winfo_exists():
            return
        g, S = self.app.getter, self.S
        state = g.state if g is not None else "new"
        if state == "run":
            self.s.configure(text=g.text)
            self.p.configure(value=g.part * 1000)
        if state != self.state:
            self.state = state
            can = bool(brain() and my_kind()) and not brain_ready()
            size = sum(x[4] for x in VOICE_FILES) if not voice_ready() else 0
            both = size + (BRAINS[brain()][2] + 25 if can else 0)
            gb = lambda mb: f"{mb / 1000:.1f} GB" if mb >= 1000 else f"{mb} MB"
            if state == "run":
                self.t.configure(text="正在下载。可以关掉这个窗口，先做别的事，它会在后面继续。\n程序关掉也不要紧，下次接着下载。")
                self.p.pack(fill="x", padx=S(24), pady=S(8))
                self.buttons(("先做别的事", self.close, "main"), ("停", self.halt, "plain"))
            elif state == "ok":
                self.p.pack_forget()
                self.t.configure(text="装好了。以后不用网络也可以用。\n\n按「跟我说话」，听到「嘟」一声，就慢慢说。例如：\n•  昨天买圣诞节的装饰，六十八块，付现金。\n•  上个月电费多少钱？\n•  怎样写奉献？做给我看。")
                self.s.configure(text="")
                self.buttons(("跟我说话", lambda: (self.close(), self.app.talk()), "gold"), ("关掉", self.close, "plain"))
            else:
                self.p.pack_forget()
                free = shutil.disk_usage(Path.home()).free >> 20
                self.t.configure(text="装好以后：\n•  按一下麦克风，用说的就可以问，不用打字。\n•  小帮手会用华语回答，也会在画面上指给你看。\n" + ("•  还有会聊天的 AI，什么都可以跟它说。\n" if can else "") + "\n全部免费，不用钥匙。只要下载一次，以后不用网络。")
                self.s.configure(text=("上次还没有下载完，会接着下载。" + (f"\n（{g.why}）" if g.why else "")) if g is not None else "" if free > both * 2.2 else f"电脑只剩 {gb(free)} 的空间，可能不够。", fg=BAD if g is not None and g.why else DEEP)
                xs = [(f"全部装（下载 {gb(both)}）", lambda: self.go(True), "gold")] if can else []
                if size:
                    xs.append((f"只装声音（{gb(size)}）", lambda: self.go(False), "soft" if can else "gold"))
                self.buttons(*xs, ("以后再装", self.close, "plain"))
        self.after(300, self.look)

    def go(self, ai):
        self.app.getter = Getter(self.app, ai)
        self.look_now()

    def look_now(self):
        self.state = ""

    def halt(self):
        self.app.getter.stop = True


# ---- 做给你看 ----
def find_w(root, text):
    """窗口里写着这些字的按钮或文字"""
    for c in root.winfo_children():
        if isinstance(c, tk.Toplevel):
            continue
        try:
            t = str(c.cget("text"))
        except tk.TclError:
            t = ""
        if text in t and c.winfo_ismapped():
            return c
        r = find_w(c, text)
        if r is not None:
            return r
    return None


class Ring:
    """画面上的框，指着一样东西。四条细细的窗口合成一个框"""

    def __init__(self, app):
        self.app, self.at, self.on, self.color = app, None, True, 0
        self.b = []
        for _ in range(4):
            t = tk.Toplevel(app, bg=GOLD)
            t.withdraw()
            t.overrideredirect(True)
            t.attributes("-topmost", True)
            self.b.append(t)
        self.beat()

    def put(self, r):
        x0, y0, x1, y1 = [round(v) for v in r]
        k = self.app.S(6)
        for t, (x, y, w, h) in zip(self.b, ((x0 - k, y0 - k, x1 - x0 + 2 * k, k), (x0 - k, y1, x1 - x0 + 2 * k, k), (x0 - k, y0, k, y1 - y0), (x1, y0, k, y1 - y0))):
            t.geometry(f"{max(1, w)}x{max(1, h)}+{x}+{y}")
            if t.state() == "withdrawn":
                t.deiconify()
            t.update_idletasks()

    def to(self, r):
        """从上一个地方滑过去，眼睛才跟得上"""
        for t in self.b:                                # 先放到最前面才移动；倒过来的话，有些系统会不动
            t.lift()
        a = self.at or (r[0] - self.app.S(160), r[1] - self.app.S(120), r[2] + self.app.S(160), r[3] + self.app.S(120))
        self.at = r

        def step(i):
            if self.on and self.at is r:
                k = 1 - (1 - i / 14) ** 3
                self.put([p + (q - p) * k for p, q in zip(a, r)])
                if i < 14:
                    self.app.after(16, step, i + 1)
        step(1)

    def beat(self):
        if self.on:
            self.color ^= 1
            for t in self.b:
                t.configure(bg=GOLD if self.color else "#EC4647")
            self.app.after(420, self.beat)

    def hide(self):
        self.at = None
        for t in self.b:
            t.withdraw()

    def end(self):
        self.on = False
        for t in self.b:
            t.destroy()


class Demo:
    """一步一步做给她看：指着按钮，说明做什么。示范的时候什么都不会存"""

    def __init__(self, app, key):
        self.app, self.S, self.i, self.on, self.late, self.win = app, app.S, -1, True, None, None
        self.steps, self.wins = DEMOS[key][1](), []
        for w in list(app.winfo_children()):            # 先把小帮手收起来
            if isinstance(w, HelperWin):
                w.close()
        self.ring = Ring(app)
        S, b = self.S, tk.Toplevel(app, bg=GOLD)
        self.box = b
        b.withdraw()
        b.overrideredirect(True)
        b.attributes("-topmost", True)
        f = tk.Frame(b, bg=CREAM)
        f.pack(padx=S(3), pady=S(3))
        self.n = app.label(f, "", -1, True, fg=SOFT, bg=CREAM)
        self.n.pack(anchor="w", padx=S(18), pady=(S(12), 0))
        self.t = app.label(f, "", 4, True, fg=DEEP, bg=CREAM, wraplength=S(430))
        self.t.pack(anchor="w", padx=S(18), pady=(S(2), S(10)))
        r = tk.Frame(f, bg=CREAM)
        r.pack(anchor="w", padx=S(18), pady=(0, S(14)))
        self.go_ = app.btn(r, "下一步", self.next, "main")
        self.go_.pack(side="left")
        app.btn(r, "再说一次", self.again, "plain").pack(side="left", padx=S(8))
        app.btn(r, "不看了", self.end, "plain").pack(side="left")
        b.bind("<Escape>", lambda e: self.end())
        self.next()

    def later(self, ms, f):
        if self.late:
            self.app.after_cancel(self.late)
        self.late = self.app.after(ms, f)

    def next(self):
        if not self.on:
            return
        self.app.hush()
        self.i += 1
        if self.i >= len(self.steps):
            return self.end()
        try:
            do = self.steps[self.i].get("do")
            if do:
                do(self)
            self.app.update_idletasks()
        except Exception:
            traceback.print_exc()
            return self.end()
        self.later(180, self.show)

    def show(self):
        if not self.on:
            return
        s, S, app = self.steps[self.i], self.S, self.app
        self.n.configure(text=f"做给你看，第 {self.i + 1} 步，共 {len(self.steps)} 步")
        self.t.configure(text=s["say"])
        self.go_.configure(text="下一步" if self.i + 1 < len(self.steps) else "看完了")
        r = None
        try:
            ws = s["at"](self) if s.get("at") else None
            ws = [w for w in (ws if isinstance(ws, (list, tuple)) else [ws]) if w is not None and w.winfo_exists()]
            if ws:
                p = ws[0].master                        # 看不见的话，先滚过去
                while p is not None and not isinstance(p, Scroll):
                    p = p.master
                if p is not None:
                    p.see(ws[0])
                app.update_idletasks()
                r = (min(w.winfo_rootx() for w in ws), min(w.winfo_rooty() for w in ws), max(w.winfo_rootx() + w.winfo_width() for w in ws), max(w.winfo_rooty() + w.winfo_height() for w in ws))
        except Exception:
            traceback.print_exc()
        self.box.update_idletasks()
        w, h, sw, sh, g = self.box.winfo_reqwidth(), self.box.winfo_reqheight(), app.winfo_screenwidth(), app.winfo_screenheight(), S(18)
        if r is None:
            self.ring.hide()
            x, y = (sw - w) // 2, (sh - h) // 2
        else:
            r = (max(S(6), r[0]), max(S(6), r[1]), min(sw - S(6), r[2]), min(sh - S(6), r[3]))
            self.ring.to(r)
            x = min(max(S(8), (r[0] + r[2]) // 2 - w // 2), sw - w - S(8))
            y = r[3] + g                                # 先放下面，放不下就上面，再不行就旁边
            if y + h > sh - S(48):
                y = r[1] - g - h
            if y < S(8):
                y = min(max(S(8), (r[1] + r[3]) // 2 - h // 2), sh - h - S(48))
                x = r[2] + g if r[2] + g + w < sw else max(S(8), r[0] - g - w)
        self.box.lift()
        self.box.geometry(f"+{x}+{y}")
        if self.box.state() == "withdrawn":
            self.box.deiconify()
        self.box.update_idletasks()
        try:
            self.box.grab_set()
        except tk.TclError:
            pass
        self.box.focus_force()
        self.talk()

    def talk(self):
        """念完，等一下，自己做下一步"""
        t, i = self.steps[self.i]["say"], self.i
        go = lambda: self.later(900, self.next) if self.on and self.i == i and i + 1 < len(self.steps) else None
        if self.app.voice is not None and not self.app.book.get("no_say"):
            self.app.speak(t, None, go)
        else:
            self.later(1800 + len(t) * 190, lambda: self.next() if self.on and i + 1 < len(self.steps) else None)

    def again(self):
        self.app.hush()
        if self.late:
            self.app.after_cancel(self.late)
            self.late = None
        self.talk()

    def open(self, make):
        """打开一个示范用的窗口"""
        w = make()
        w.demo = True
        self.win = w
        self.wins.append(w)

    def shut(self):
        for w in reversed(self.wins):
            if w.winfo_exists():
                w.close()
        self.wins, self.win = [], None

    def typing(self, var, text):
        """一个字一个字写进去"""
        def one(i):
            if self.on:
                var.set(text[:i])
                if i < len(text):
                    self.app.after(140, one, i + 1)
        self.app.after(500, one, 0)

    def end(self):
        if not self.on:
            return
        self.on = False
        self.app.hush()
        if self.late:
            self.app.after_cancel(self.late)
        self.ring.end()
        try:
            self.box.grab_release()
        except tk.TclError:
            pass
        self.box.destroy()
        self.shut()
        self.app.showing = None
        self.app.focus_force()


def _home(d):
    d.shut()
    if d.app.at != "首页":
        d.app.go("首页")
    d.app.sc1.cv.yview_moveto(0)


def _tile(k):
    return lambda d: d.app.tiles.get(k)


def _go(n):
    def f(d):
        d.shut()
        d.app.go(n)
    return f


def _demo_offer():
    a = "奉献袋、奉献箱里的现金，写在这里。"
    return [{"do": _home, "at": _tile("offer"), "say": "收到奉献，就按「写奉献」。"},
            {"do": lambda d: d.open(lambda: OfferWin(d.app)), "at": lambda d: [find_w(d.win, "哪一天"), find_w(d.win, "今天")], "say": "先看日期。平常已经写好上个主日了。"},
            {"do": lambda d: d.typing(d.win.a["什一奉献"], "850"), "at": lambda d: d.win.e["什一奉献"], "say": "什一奉献有多少钱，就写在这里。比如说八百五十块。"},
            {"do": lambda d: d.typing(d.win.a["普通奉献（现金）"], "230"), "at": lambda d: d.win.e["普通奉献（现金）"], "say": a},
            {"do": lambda d: (d.typing(d.win.n[5000], "3"), d.typing(d.win.n[1000], "8")), "at": lambda d: d.win.cBox, "say": "不想自己加，就用这个。每一种钞票有几张，写几张，它会加起来。"},
            {"at": lambda d: find_w(d.win, "存起来"), "say": "看过没有错，就按「存起来」。现在是做给你看，所以不会存。"},
            {"do": _home, "at": _tile("offer"), "say": "就是这样。你也来试试看。"}]


def _demo_usual():
    return [{"do": _home, "at": _tile("usual"), "say": "每个月的薪资、租金、水电，按「每月固定开销」。"},
            {"do": lambda d: d.open(lambda: UsualWin(d.app)), "at": lambda d: [d.win.e[c] for c in ("牧师薪资", "师母薪资") if c in d.win.e], "say": "每个月一样的，已经照上次填好了。看一看，不一样就改。"},
            {"at": lambda d: d.win.e.get("教会电费"), "say": "水费和电费每个月不一样，看着单子写。"},
            {"at": lambda d: find_w(d.win, "存起来"), "say": "没有付的就留空。看过没有错，按「存起来」，全部一次写好。"},
            {"do": _home, "at": _tile("usual"), "say": "就是这样，一个月做一次就好。"}]


def _demo_new():
    new = lambda d: EditWin(d.app, dict(BLANK, date=dt.date.today().isoformat(), fund=MAIN))
    return [{"do": _home, "at": _tile("new"), "say": "没有照片，想自己写，就按「自己写一笔」。"},
            {"do": lambda d: (d.open(lambda: new(d)), d.typing(d.win.v["amount"], "68.00")), "at": lambda d: d.win.w["amount"], "say": "先写多少钱。比如说六十八块。"},
            {"at": lambda d: d.win.w["date"].master, "say": "再看哪一天。可以按「今天」、「昨天」或「上个主日」。"},
            {"do": lambda d: d.win.chose("圣诞节"), "at": lambda d: d.win.cb.master, "say": "这里选做什么用的。按一下，就会出现全部可以选的。比如说圣诞节。"},
            {"do": lambda d: d.typing(d.win.v["what"], "圣诞节装饰"), "at": lambda d: d.win.w["what"], "say": "写清楚买了什么。报告里会照这样印出来。"},
            {"at": lambda d: d.win.fund, "say": "钱从哪一本账付的。从银行付，选「教会账」。用小笔现金付，选那一本 Petty Cash。"},
            {"at": lambda d: d.win.ok, "say": "看过没有错，就按「存起来」。现在是做给你看，所以不会存。"},
            {"do": _home, "at": _tile("new"), "say": "就是这样。不会写的时候，每一格旁边都有问号，按了就告诉你。"}]


def _demo_photo():
    return [{"do": _home, "at": _tile("pick"), "say": "收据的照片，还有转账、电子钱包的图，按「电脑里的照片」。可以一次选很多张。"},
            {"at": lambda d: d.app.wait if d.app.wait.winfo_children() else None, "say": "电脑读好以后，首页会出现「开始检查」。按下去，左边是照片，右边是读出来的字。"},
            {"say": "看一看日期和多少钱，跟照片一样不一样。对了就按「没有错」，它会自己跳到下一张。"},
            {"do": _home, "at": _tile("pick"), "say": "没有检查过的，不会算进报告里，所以不用怕读错。"}]


def _demo_phone():
    return [{"do": _home, "at": _tile("phone"), "say": "想用手机拍收据，就按「用手机拍照」。"},
            {"do": lambda d: (d.app.use_phone(), setattr(d, "win", next((w for w in d.app.winfo_children() if isinstance(w, PhoneWin)), None))), "at": lambda d: d.win.pic_ if d.win is not None else None, "say": "第一次，用手机的相机对着这个方形的图，再按手机上出现的网址。手机和电脑要连同一个 Wi-Fi。"},
            {"say": "手机会出现一个很大的黄色按钮，写着「拍照」。以后只要按那个，拍好就自己传来电脑。"}]


def _demo_voucher():
    return [{"do": _home, "at": _tile("voucher"), "say": "要打印付款单，就按「付款单」。"},
            {"do": lambda d: (d.open(lambda: VoucherWin(d.app)), d.typing(d.win.v["what"], "圣诞节装饰")), "at": lambda d: find_w(d.win, "付给谁"), "say": "写付给谁、做什么用的，还有多少钱。"},
            {"do": lambda d: d.typing(d.win.v["amount"], "68"), "at": lambda d: find_w(d.win, "多少钱"), "say": "大写的数目不用自己写，它会写好。"},
            {"at": lambda d: find_w(d.win, "做好付款单"), "say": "按这里，就会打开付款单，可以打印出来，请人签名。"},
            {"do": _home, "at": _tile("voucher"), "say": "就是这样。"}]


def _demo_month():
    return [{"do": _go("每月报告"), "at": lambda d: d.app.nav["每月报告"], "say": "月底的时候，按左边的「每月报告」。"},
            {"at": lambda d: d.app.mT, "say": "先看是不是要的那个月。旁边的箭头可以换月份。"},
            {"do": lambda d: glide(d.app.mS.cv, 99999), "at": lambda d: d.app.mS, "say": "下面就是这个月收到和用掉的钱。最下面的「现在剩下」，要跟银行里的钱一样。"},
            {"at": lambda d: find_w(d.app.pages["每月报告"], "做成 Excel"), "say": "没有错，就按「做成 Excel」。打开以后可以打印。第一页的字最大，可以给牧师看。"}]


def _demo_chart():
    return [{"do": _go("图表"), "at": lambda d: d.app.nav["图表"], "say": "想看图，就按左边的「图表」。"},
            {"at": lambda d: find_w(d.app.pages["图表"], "加一个图表"), "say": "按「加一个图表」，会出现很多张图。"},
            {"do": lambda d: d.open(lambda: GalleryWin(d.app)), "at": lambda d: next((w for w in d.win.sc.body.winfo_children()[0].winfo_children() if isinstance(w, PicButton)), None), "say": "想看哪一种，就按哪一张。图里的数目，就是你自己的账。"},
            {"do": lambda d: d.shut(), "at": lambda d: find_w(d.app.pages["图表"], "做成 Excel"), "say": "选好的图，做成 Excel 的时候，会放在「图表」那一页。"}]


def _demo_fix():
    return [{"do": _go("账本"), "at": lambda d: d.app.nav["账本"], "say": "写错了不用怕。先按左边的「账本」。"},
            {"at": lambda d: d.app.bL, "say": "找到那一笔，点两下，就会打开。改好再按「存起来」。"},
            {"at": lambda d: find_w(d.app.pages["账本"], "找："), "say": "找不到的话，在这里写店名或数目，它会帮你找。"}]


def _demo_undo():
    return [{"do": _go("记录"), "at": lambda d: d.app.nav["记录"], "say": "删错了，或者改错了，按左边的「记录」。"},
            {"at": lambda d: d.app.gL, "say": "每一天做了什么，这里都有。点一下那一行。"},
            {"at": lambda d: d.app.gD, "say": "下面就会出现按钮，可以把那一笔拿回来，或者改回原来的样子。"}]


def _demo_rest():
    return [{"do": _home, "at": lambda d: find_w(d.app, "先休息"), "say": "累了就按「先休息」。写到一半的会自己存好，不会不见。"},
            {"say": "下次打开程序，在首页按「继续写」，就可以接着做。"}]


def _demo_backup():
    return [{"do": _go("设置"), "at": lambda d: find_w(d.app.pages["设置"], "打开资料夹"), "say": "按「设置」，再按「打开资料夹」。把整个「教会账目」资料夹，复制到 U 盘。每个月做一次就好。"}]


def _demo_start():
    return [{"do": _home, "at": _tile("offer"), "say": "我带你看一看。主日收到奉献，按这里。"},
            *([{"at": _tile("phone"), "say": "有收据，用手机拍照，按这里。"}] if hasattr(App, "use_phone") else []),
            {"at": _tile("pick"), "say": "照片已经在电脑里，按这里。"}, {"at": _tile("usual"), "say": "每个月的薪资、租金、水电，按这里。"}, {"at": _tile("new"), "say": "别的都可以自己写，按这里。"},
            {"at": lambda d: d.app.cash, "say": "下面看得到，现在还有多少钱。"}, {"at": lambda d: d.app.nav["每月报告"], "say": "月底要做报告，按左边这里。"},
            {"at": lambda d: find_w(d.app, "问小帮手"), "say": "不会的时候，随时问我。"}]


DEMOS = {"phone": (r"手机.{0,8}(拍|照|扫|连|传)|(拍|扫).{0,6}(收据|单|手机|码)|\bqr\b|二维码", _demo_phone), "photo": (r"(截图|转账|电子钱包|收据|照片|单据).{0,8}(读|放|传|扫|检查|进)|读.{0,3}(收据|照片|图)|电脑里的照片", _demo_photo),
         "voucher": (r"付款单|voucher|支票单", _demo_voucher), "offer": (r"奉献.{0,8}(怎|写|记|数|点|放)|(写|记|数|点).{0,4}奉献|数(现金|钱)|点算", _demo_offer), "usual": (r"固定开销|(薪资|薪水|租金|水电|水费|电费|epf|socso).{0,8}(怎|写|记)", _demo_usual),
         "undo": (r"删错|删掉了|删除了|救回|拿回来|改回去|恢复", _demo_undo), "chart": (r"图表|画图|(加|看).{0,3}图", _demo_chart), "backup": (r"备份|u盘|usb|换电脑", _demo_backup), "rest": (r"休息|一半|关掉.{0,4}(不见|可以)", _demo_rest),
         "month": (r"excel|打印|印出来|报告|月底|月结", _demo_month), "fix": (r"写错|记错|改(账|以前|日期|数目|金额|一笔)|怎.{0,2}(改|删)|找.{0,6}(账|笔|东西)|搜", _demo_fix),
         "new": (r"自己写|(写|记).{0,2}一笔|(怎|如何).{0,3}(写|记)(账|下来|进去)?$|支出.{0,4}(怎|写)|收入.{0,4}(怎|写)", _demo_new), "start": (r"从哪里开始|(怎|如何).{0,3}用|不会用|教我|第一步|这个程序", _demo_start)}


def demo_of(q):
    """问的是怎样做的话，有没有可以做给她看的"""
    s = simple(chinese(q)).replace(" ", "")
    return next((k for k, (pat, _) in DEMOS.items() if re.search(pat, s)), "")


def home_folder():
    d = Path.home() / "Documents"
    return (d if d.is_dir() else Path.home()) / APP


def alone():
    """同一时间只开一个程序，两个窗口一起改同一本账会乱。返回要一直拿着的锁；已经打开了就返回 None"""
    try:
        f = open(Path(tempfile.gettempdir()) / "church_accounts.lock", "a")
    except OSError:
        return True
    try:
        if os.name == "nt":
            import msvcrt
            msvcrt.locking(f.fileno(), msvcrt.LK_NBLCK, 1)
        else:
            import fcntl
            fcntl.flock(f, fcntl.LOCK_EX | fcntl.LOCK_NB)
    except OSError:
        return None
    return f


def bring_front():
    """Windows：把已经打开的窗口叫到前面"""
    try:
        import ctypes
        u = ctypes.windll.user32
        h = u.FindWindowW("TkTopLevel", APP)
        if h:
            if u.IsIconic(h):
                u.ShowWindow(h, 9)
            return bool(u.SetForegroundWindow(h))
    except Exception:
        pass
    return False


def main():
    if "--work" in sys.argv:
        return work(sys.argv[-1])
    lock = alone()
    if lock is None:
        if bring_front():
            return
        r = tk.Tk()
        r.withdraw()
        more = messagebox.askyesno(APP, "程序已经打开了，请看看屏幕下面的工作列。\n\n还是要再开一个吗？", icon="warning", default="no", parent=r)
        r.destroy()
        if not more:
            return
    if os.name == "nt":
        try:                                            # 让文字在高清屏幕上不模糊
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass
    try:
        app = App(home_folder())
    except Exception:
        t = traceback.format_exc()
        print(t)
        r = tk.Tk()
        r.withdraw()
        messagebox.showerror(APP, "程序打不开。请把这段文字给家人看：\n\n" + t[-900:])
        return
    app.mainloop()
    app.book.backup(again=True)
    app.book.db.close()
    app.work.close()
    app.hush()
    if app.brain_ is not None:
        app.brain_.shut()
    os._exit(0)                                         # 后台可能还在读照片，不用等它；下次可以接着读


if __name__ == "__main__":
    main()
