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
import lzma
import math
import os
import platform
import queue
import random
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


def py_exe():
    """在后面做事的，用 python.exe（没有黑色窗口的 pythonw 有时候传不回结果）"""
    p = Path(sys.executable)
    q = p.with_name(p.name.lower().replace("pythonw", "python", 1))
    return str(q) if p.name.lower().startswith("pythonw") and q.exists() else sys.executable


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


# 毛笔字：Ma Shan Zheng（马善政楷书），版权 2018 The Ma Shan Zheng Project Authors，SIL Open Font License 1.1（https://openfontlicense.org）。只留程序用到的字，笔画加粗过。标题里的数字和英文：LXGW WenKai TC（霞鹜文楷），版权 2024 The LXGW WenKai Project Authors，同样是 SIL Open Font License 1.1
BRUSH = """\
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
"""
BRUSH_HAS = "—…、。「」一丁七万三上下不与世丙东丢两个中为主么乐乙九也书买了事二互五些交享亮亲人什今从他付仙以件任份休会传但位体何余作你使例保信修候做停偿像允先克免入全八六共关兴其具典养内再写冷准减几出分列刚删利别到制刷前剩力办功加动勾包匙医十千半华单占卡印历原去双取变口另只叫可台右号各同名后吗否听启告员周和品响哦哪喜嗯嘟器四回因团固图圆圈圣在地场址坏块基堂填墙增声备复外多够大天太头夹奉契好如始子字存学它安完定审客宣室家容密对寿小少就局屋屏工左己已市布师帛带帮常幕平年庆序应底店建开式张当录形影往径很得微心志快念怀怎怕总恢恩息惠想意感慈慢懂成我或截户房所手才打执扫批找把报拍拔拜拿持指按捐换据捷掉排接插搜支收改放救教敬数整敷文料新方旁日旧时明星昨是普更最月有望期本机条来果查标样核格桌档检楚楷楼横次款歌止正步段母每比气水汽没油法注洁津活海消添清滤漆火灭灯点烦然照爱片牌牧物特献现理琴生用甲电画留疗白百的盘目直相看真着知码确示礼神票祷禄福私秋种租称程税空窍窗站笔符第等答筹签算管箱类糕紧累红约线组细经结给络继续维缩缴网置美耀者而耳聊聚胎能脑自至色节花范茶草荣药薪蚁蛋行表袋装西要见规角计认让记讲许设诉诊试诗话诞详语说请读谁谢负账贴贷费资赞起超跑跟路跳身车转轮软载边过近还这进远连退送选途逗通速道那部都酒里重金钞钟钥钮钱银销错键长门闪问间防院除险随隐零需青靠面音页项预题额风食餐饮饰饼首马鲜麦麻黄鼠！（），：？"      # 里面有的字；别的字用平常的字体
# 水墨画：这个程序自己画的
ART = {}
# hills
ART["hills"] = """\
iVBORw0KGgoAAAANSUhEUgAABkAAAADmCAMAAAC6R7lcAAAAqFBMVEX38N/38N728N/379/279/2797z7Nzv59ns5Nfq49bp4tXo4NTm39Pl3dLk3NHj29Hi2tDh2c/g2M7f187e1s3d1czc1Mzb08va0svZ0crY0MnXz8jWzcfUzMbTysXSycTRyMTQxsPOxcLNw8HLwb/JwL7Ivr3GvbzFu7vCuLm/tbe8s7W6sbS4rrK2rLG0qq+xpq2soamonaejmKOckJ2Th5ewZGF7bYZSg43YAAEAAElEQVR42uy9B2PcVrI06vdda4bk5JwwAYPJOZCr///PXndV9wGGIm3JK3u9Xpy712ISRQ6AU6e7K/zyy//9Ikv+8/9++f9+4fp/+N8n7/zy7p3/++Az+cpXvvKVr7/vsg37/z7b138LCP4/fctxIweQfOUrX/nKASQHkHzlK1/5ylcOIPnKV77yla8cQPKVr3zlK185gOQAkq985StfOYDkAJKvfOUrXzmA5ACSr3zlK1/5ygEkX/nKV77ylQNIvvKVr3zlKweQHEDyla985SsHkBxA8pWvfOUrB5AcQPKVr3zlK185gOQrX/nKV75yAMlXvvKVr3zlAJIDSL7yla985QCSA0i+8pWvfOUrB5B85Stf+cpXDiD5yle+8pWvHEDyla985StfOYDkAJKvfOUrXzmA5ACSr3zlK1/5ygEkX/nKV77ylQNIvvKVr3zlKweQHEDyla985SsHkBxA8pWvfOUrB5AcQPKVr3zlK185gOQrX/nKV75yAMlXvvKVr3zlAJIDSL7yla985QCSA0i+8pWvfOUAkgNIvvKVr3zlKweQfOUrX/nKVw4g+cpXvvKVrxxAcgDJV77yla8cQHIAyVe+8pWvHEByAMlXvvKVr3zlAJKvfOUrX/nKASRf+cpXvv72q/BUqlarpafi/+UAkgNIvvKVr3x95yo2F7vrv7iuu7hayAEkB5B85Stf+frd9aW6cvDwdZ4+5QCSA0i+8pWvfP32qm7/9cG6RoUcQHIAyVe+8pWvz1dh8a9P1rGaA0gOIPnKV77y9dkqHf/1+Yq+5ACSA8h/7RrWcEK6b4v5a5GvfP0Zq3n912+tRSEHkBxA/ktL6+vlXpY/XquL+y5/OfKVrz8BP/71O2tVyAEkB5D/yjVpSfHx8su9J2/nJUi+8vXzV/Vf//ofRJAcQP5nVvF+ifNXIV/5+lPW0+X3AeRfiy85gOQA8l97i+f4ka98/TmrsP3X96xODiA5gOQrX/nK18OKvgs//nUp5gCSA0i+8pWvfGWr++v3Aci/FjmA5ACSr3zlK1+ZtfjX966nHEByAMlXvvKVrx8vQP71rzgHkBxA8pWvfP1V67luu/Rt+OW/ewICW6xiDiA5gOQrX/n6a1byem/rn8XX2vF197dUUhSO3w8g/zAiVg4g+cpXvv6+67L78uW1ri4KaqUQt/+OP2PlB/DjX5scQHIA+fuvL/lLkK9/wtKOj4IHXBT+pmv6IwDyz+ph5QDyj1uFY0ldE6/V/KXIV+6i8Fcc1nY/AiD/KuUAkgPI33c93SevpV/u7da5nL8Y+cpdFP4CeLv+EID0fskBJAeQv28B8kXOa9fctSRf+fqLVumH8OOfpSXMASQ/r+UrX/n65U/14c2ubQ4gOYDkK1/5yhdW58cA5JgDSA4g+cpXvvKVA0gOIPnKV77y9cufF0X4HwSQL19yAMlXvvKVr1/yGcgfwI8/GUFyAMlXvvKVr1/+YSysL44ffy6C5ACSr3zl6z++hjX9b+G+/S/Uaf+gDiT6iyqPL79+yQEkX/nK1z9+Fa6Xu1pdvVYX991/34+//SEAqfxF+BFWDiD5yle+/sFr0pLi44V+V8V/bJ7tX+eF9eUvQ5AcQPKVr3z9kvtd/fIXDUG2fzl+5ACSr3zl65fcP+FDr95fnrr/Ye/pL3+vPJBfM9hRLBb+VATJASRf+crXf+cqXF5rOnm/vM7/sz9I72/VwUrho/A0HD3nAJKvfOUrX9+sU78A5+lfCrP/bFJh8fI3ykQndGjlUXgejsfj4p+JIDmA5Ctf+frlvzU17W/iPP3dY/Tr018CIMVyVC4WXkajbn/aywEkX/nKV75++ds6T393Knr01+DHeLGYj+qjYbvVGcV/ZgmSA0i+8pWvfP3yl9iZ7Ap/yfhjsEhm8WQ87LRanf6k9ScysXIAyVe+8pWvX/6KJta19JfgRzGZjqNo0G/L6nQH08KfR+bNASRf+cpXvv7tvXvxHQDS/Ev4V4VRHI2Gg06r2Wp3Ot3+pJYDSL7yla98/Y1XYfUfl4AYfrSXk2g06LWbzaYCSG/0J5YgOYDkK1/5ytdfgCB/DX58Ka+SsVQgvTYrkE5vMK3+aYr0HEDyla985etnIEj8m/OPv6Z/9aUwxwREWlg6AZH/9QajSeHPQpAcQPKVr3zl66ds4Z3Pjd13f838/EuhtlD8iIZ9BQ+lYfUGw1n5z0KQHEDyla985evnrKdP2ljXqPDXzD+eykk8lg7WaNCVGUirRQCJ5uVCDiD5yle+8vW3Xv9X+gBCrnHxl79ofj5fJBOdgOgMvVFvCIYogAzjPwtBcgDJV77yla+fWIVEj7L0Xe+vSgAp9BbJfBIpfvS7rUadANIfDofjZNEs5ACSr3zlK19/9/XlqRlvz5fr5byLm09f/gLsoIN7aT4do/zoC4BoBSII0uoqgESTZFn+M0qQHEDyla985evn7+uFQuHLX5odVRiPh4Oh4ocsAEit3tAKRGbq4+l8/pQDyD/1XvuSP2/5yle+/p3owWJn1u+g3hAEURVIo1arCYD0BECElzVOpn8CguQA8ve5CfLnIV/5ytcfA5BCaZxE3Q5G5oIg4mNSr9WqBJCRjEVGo8liVvzp+0wOIH/Wdf3xeyB/HvKVr3z9Mfxox8ls1Ot2CSC9TrNelQUAGWgPaxSN48Xwpw/ScwD5067rL991qbI1aP5E5Ctf+fojAFJKxL59pMOPwWAwlAlIo1apVKq1erMtXS0pQXQMEnOQngPIf891/YEWZo4g+cpXvv7APiN1xWim9iUKIP1ery8drEa1XFYAwRRdGlgCIJNpkvzsEiQHkD97tPXp5fry7cqn6vnKV75+MP3jqVoszqE+73V7PZmDdIWCVRcAKVcxRe8rNUtaWONxvCrnAPK3z2n+GBce8eGTlfl0/nzkK1/5+m38KBQLxd5kPuxNRxidq/2VWijKBL1SZgkCIYgByGQ+zgHkv6r6SJEhc+EePyV08aJSxr/kDa185StfP7DVFMpRbzSbTpO5BICAuwsDdwWQahZARuhhCYTMlj+ZiJUDyJ/kifkeDFJMePeZQrXVHLaqL8XClxxD8pWvfH0/frTjOJ6J9Hw8UferrhQfBJBWAwWIIki9qX7uESFkPE1mzz91a8kB5KfKAW3ff34qPX2AIh+ul9VqMY/jyaiWI0i+8pWv7z+qVhI1vpLSYyANrH5PA0C0hyUFSKNWLpdYgZCGNRKEGSoRaxUXf+bWkgPIn9C9epnHyUQaU8+/iyDyRfMl/JeFI/H8JUeQfOUrX99bgEwmQ7KuBjoA6UoDq0UAERWh4ocO0euNtmpDZMKuADKZzRf9n7m35ADyJ0w/osUiSVr1ybxV+B34qDSi5Ww6Vt52ZzAq/tZkPV/5yle+MrtNLR6KcrArqeci/hD3K1Gfi/uuViECIByBkIbFMboCiCBInBR/4s6SA8ifwMpOBBMmiaxFq1gsPhU+HosUnqqdeaLxk0K/azfqzajrXyLFy3cgyK85tOQrX/+7DN7xeCB9K6TWaiGCygMAojZYAJBKVYcg0sOCPF0BZDydxt2feDbNAeRnJxIXvjRi5WRPZ9NJvJiIBU3ZvGrSAqP4JLyrxmye
zGYT+VLpX3YatXpPgiexipVJXHyPIN9e77w6yVe+/hfR4xe4tz/PhgNOzsUBixMQAkhLfXirABBVo6sSRMYk8j+1NJlMJnEhB5C/LYCUG0VJBIvAuhbhTjKPZzNBiy+F+njgpUhxMolqnWQ+m8DkDADSrDc645mof+SKj+IkGRYeqL2/ZpHk19yDMV/5+h/XDxb6kbiWyAREaVcGIDoFkSUqkKpXIJVKXeywZHU5CpFdadb4eZtHDiA/WRU6m0fzCM4z+I/GS86iQb1Qno0nmgkmsPAyEtZVHE/Ve0D0PSN4n0mAcWcYi6HNdDoTYvdsEXUa5e+iceUIkq8/df2a32J/R/wozQYKIOhdqQAdFCxBkGYGQKoGICZQVwTBufYpHE5zAPn7XNaiVBrD2VSodSMaKOt/pcqM4njWmE2Gw1m9UCiVukLRkoso4IGlAZT9njIoOoNIPhGRkhUvlsvlsJgjSL7yuIF8PbpUwD0xngxRgGht0UUnywCkGQCkDACpNdtibiIAI8N0UYTI9jId9+Qw+1NC0nMA+XlXeDAo92NpMiozW4vFIchz/f5QMX8qhLvxvDeQ0bpoPuC43NPsFxWIjlCCwLMGXppqOzCZxsliPSkWcgTJ139gr/rANiF/af4G/t6BghPP9YiqhYUuwY9Wiy0sYWIFAKlUVArSALm3pTiCdMJoPE/mveeXQg4gf6cr/CRtqUSG5pFig4g/FSVGWl3om9Gg2+1HsySRwflYXTPl7CAV5Ui/BDWIXt+efkxnXRohJnyJOFlNy98FIfkjlq8fnsR+Vz7Nf+Quy+/o3/VHas7GOj3td1w7qJUHaLzNZqNRqxJAUIUIgCi26HxdtxyVpE9n8SKeN37CVc0B5Kdd4K6UhsqpitQTs9sbAj8UQPqKKMLW7o+EQ4epiHyF9i5BrgPK6BRdAEQDxRR8WJcIZztZL2efikkKGWzJH7J8/Zw9+hEwvs9W+k85bufrNwCkOCP9RllY8L9SABHkaDQUQOraumIBIv8RMTom6w3n8yrDZyJEnXnx33+lcwD55adMGeWSTvp9YIHCQ5fanZF2KftsV2klgum6DD/6Jv5Bv2pIFakAiNwFbeiC5JigcxStQUST2ARQFJ7e1SKFzrj8GYTkz1++/tge/cOF7uef+De3y/wqfXJN1Hu1Fyv5RgGkh+YVAKQBAFERCAFESby0w0Jt0mginZDHU+mRT+P2v38AzQHkZ13gTtTRkgJxYHIg0Es1GoJ8rWWIfmKA+fgoECfkY/y4yoHarED1MNHtGhIJgMSz6Ww+En3IUzueNIp+/yidqy4mWpP60yOn+8vDQ52ZvOWPYb7e70i//iiApLfR+6HuT2xD5UX171yT+qja1PgPPXr2u8q/abZDBdKUOUgjQ8IigBBbtMmh2w3zCaUKSV5yAPm7XODitO+WAmKqLC3Hrl4rI18rrABAJHVSG1x9NKvgYoMaRY8RUng2IANSbNGqRSYhckqQjtd0Hrc68VLsUYZCvyvWpu1S87nYXMxn8Xw+axYe5YaZhzrsEQ8d7fyBzDekH0qqgSLpgff5kFHw8Q70h7alXOD0+/hReJHe03wC7g3OqoodLRUPAkGa7dTLXQCEhrwCHvU6AQQsHe1+IR0kfv53X+wcQH5WATLud9mW0nk4KgkQ7DqdtNJQyq5iikzQu1idjiKOzkc6kmFcq3sRAvDREmSiRicR+pXxRIzQpt3WKI4XyTIeL+eqVpQmVxZBPj4z5iP3fH28If2aqSB+9Vvl3cytKLtO+UnyBn7jJnu8qf7orfb+Zs0vVXg1te1Ao+9yFE/iqVYQ2sxQIxOOznH+RAXSViOsEgBELXmFx6v4IQtDkCHa5iPMQabJ9N/1xcoB5Oc8joV41O8BQYbDbkuuYwvc6y6nIQogQ3SzhgNEFvcBLTryUA80OjDLBcZBQrxr4G2jop+JjtzltDDFn9F4Bv3hLJkvVsl4CEiaxK3vU4vkEJKvT5tUVocAMDBZK/hNVYwgehUdU+F776k/eqfpl//64BuXXy27CJ1R+0VNjp5lBwB4QElmDryKGwoROj7nDKRcelHkEBwpcYxer9fUmFdLkD6ms0gHGU/n0b9pa5IDyL9xZX9NH5b6TNWAMFYe9VsNQxBStPsYpA9dHAIE0R4W0l/My0ZbWFZ+Ko4oSasvLa8pbFFI1NKO58BMNSfxfBpxfDIcx6OnHEHy9eOmbR+uYjeOqk+F5pgIUhyps5vuWHHtjwDID9xrmSmxlzv5fcqLMBQyTTyoN0cC5BE8EXUGInsEC5AGSwyZfaAMEUMkBZCy9LFKJXN1l7m6ZIM0Wt2ecXSIIeIY/u/tCTmA/IyDXOFpLpbsPaPgAkAUDRQjIP/so40FMzPIztG9CgqgNuvQACDq4A/vswgVCKdlGMV325izKA9PGMMUovZH0zgq5gCSrx+qmIvN8sfc8O5MHNymrXkMG4TiMI5wl4mKaVL4hE1e/GbA/m8BSKEUxcOX/EZN+1f9RKpAEf+JsZ70wAc6vxhBhA79OSbk6FHVND8KceilF0UQwY+XEnOlVJIOSWEH+VIRLPhUsDwrhrNEDiD/Ifwodmaxbu8KIFJr9AKAaI3R7uo+38dTOByh7DTXAQUYooidIjALk1qzAUmh6EZQqMIsi1wuc27W+TpboGiQSWdr9PJ4oHx/vCz8GIJ4VyPfbv+p5Uc9SuIPTx1l2aKkR7qIx3IsKT4Jfsi8Tu+77mBW+ghBCuV+r/iR8vAHREoPw49CfRbP5rOnHEF+9Wsyn8pJUvZ6NbngNhINu13DD2VdNfA/rTL0zyoARBCkxD/cFEuGIWDpdDlGH4DQO2kXa6U/PgnJAeQnAEgniVV+jvJAVrephaRcKDgLoJqQymRgwWGDnrkOBBTpgoKFIVerhTK0pR9DlLEcNYboemnzCgDCPhkABO/DD2U6bfHpJnIUOxJEIm+5TKRQK75/qnP7o/9h/Ch2xQo60/5O9/pCFGlAqqCHtEaVADgegOijd+M4qnnGZiEMdeXwNI37hW8JGy/N7+6uP4zzvzSlOzuSSXHhf/wWTK/JGK7d6s+qewEOkKOB6sWww7BpwQJEI2z1DwWObwDEFCFtygkFQPS0O4pmo3jS+cOTkBxAfkIDK5Z2kkg5QJ/S6XgTxYRZY2rN0OPgHFws/UIGhyGAUmftHYUNDrmAJCBzt1Bq8p7p9agaodKwC0ebcTTo6HfAJ0bCyKvoj1LVSJGiRCJOJi+F4qDNG6O90CaXIkql+B31at7p+ofXH12NMZsscHfI7fKU2j6/TJVlLicXOZaMpW8y1lMKJ3nDSOqSCv5KsT6e9RuqR3qKhMwRJd3C+4K3OIvb39kaeaybC4uZesmNF5X/7XswUxRCNIiqAQAChuYAWYRtOl9xRq5tKhl0VFGAPAM5FEHQw6pQlO4AAhDqk6ozFm+l6CkHkP8YgMi8cehlBacaysJq0phf/uygtdXj1dICpW1D9maDdN8OAARDLgWQGioRVZf2zey9b38f/whG8z2dpvSgXu/B0lmf9oLea7Nyoz1NJLcymZTkaFFVBn8hSZbjgoLHaD0f1Cxo5FO9ej4t+YdTelqw8xxp5HLhqVztj3n40LtiNEQdDa7GEJbRPbNHEFRRXWtdm1bxer1aLiaVeiSRaYPuYJJ0sv0w4XEV+0LcapS+A0GyCjlFtEYy1mJdMnGKhSwT/X+reZV5WQoiHhsN3bZiYAYWKAw72Eps/GGqQfz58vz87EMQjNPpjAUA0ZOp7ia0x9AqRCk9f7QEyQHkB7uS3+ywxfpkADf2FsGAAALdZ7Np0nIDAGjOu5SKgm6nzgPWxaxWMePSEYgJCtvtnrGvtP3Vg/qw1WzyH9EzYhf1TbfP2yGKO4WnqRDzxPxkKqExMxm8
SRxiXXLX28k0XvaizXS0Wa1Wy1G7+ps0yXze/s/Gj0gZH9qoms6b1bHEL4u+VQQGPTlZPM16bRgquKG0bFRyl3VwDwupQzqnT8XOYrVMJCdtPhdukOBHpz+aLUYZBBnMhbMlo5R53ORZ5dfvst6Sc06pUJjHAiDyw00W8aOR6P/MJXp4UYrF+gxDUD0m2lIE6XWcu4nio2Y1BtXnpeenp2dWIFaCmK8iz6adni9VoOn/2sNy8Y+90DmA/NHCQ9M/0C6KI1JyrQKRziRpEY1WABBFEMrUMfdqKUq4vYAnUJIk0Wro3YACRsfv8EsbDKleh2mBIohcdvnMAKhFuYnORaJ5czwZjIQoPlOVqSRXRv2e8FmS5VLCrGaL1Wq7FQtOqUaWi/Ynz+UflR3mKPPfUzX3kumQZ46hND5nEwnWHsZPxdkifilNxj36IAypFpBdi8cUvcuk7B0OpPKVE8pc09BElTSbjHpwCY0Xo7DZF2UGPpdTVV9OM/1yofC5WP3xXqvJkafaWQmAKLpFs9VyUvsfQ5Bfv6EoyMFQiTc9QgezP/Qdzs9B4K2i6jD33QoaWE8CIM86A/EKJAMg3EE6gQmKE2xn1PljCJIDyB9tXHWF3vhSqg+TCeSgVoLo5e00qftkB6sNiO9CZageWNq3rGu7SmcdABCYn2kBQgDRXhabWzBkRKsSzF8UL65U1y6ovddhpuVwmsSDHrm/IIqrhbx0F2IGWElTa7Waa9ihnhwL30rV+acLuQqF339ys6elfH/+296z2QtVKDzPZ2MCiGDERHtZYg0tH1loSqbIYXXEhsXMmp4AiAqT9AQkVW9/MPU4zRGYHAPoCtRXqelPRnss78vsRLqrk0Uy6H2GIO/3SsGyZLmSuANKpgSUVovS/1Yt/C3FTdoJAyrM+g4b4OrgINoKAFKrBgApSwPrSRHkRd9/BJAa/E5ULkALeECJ7iqt3rBd/CMxhTmA/MHLW56LEVWso4YRRIEtupAgW1K7kmhENc3cChcd2NJWpq4CSBWFBhpddXC0qzZENwABGsEapctASgUnS6xsG4C4Z4rJTUbTqAfmFuXr6hEv3QV0KLQk0bmIHBnFX2s6Teq/qRJ5qhXLpd/XA/9OrZKDyt/PSKlRiaQ+pT20oAiGsj3Z6eNEtm8ROWs3Vm9iNFxhsiMkH+GVg7qhANITXsdkNpvAzE8MmcAK0kibSUJfz2I1hk8sDrlDIQSHaXgmo+p9Na9/tZQI6yvRn2NED1K18HnkGv+Pue6KoFKgWq4JOohoQXDSKgOpHiboaHUo/aYeAAQTdAWQp6AEKRNJSpCke9uDh1EkUeG42h11Ks8/jiA5gPxB5tUUp/p4OlF3KwAIuFeaLSkTDRoHNFI2FjtN8D3TjhXqjVog30Hkg6+3abpZodjk3BQlZvrfstrEAARSRHz1wEjiBJAhAWQYQU2i+VSzOQBEC5Tp5Ld8KQrjZJLMn5+6H9xPX37XuJWf+jUvS/6Ge1JFGpzjiJFnkL0OeH/JHH2iA44hvDE6PO+iXyLHIREXtOARLQDSUwpoNCF+jOgt3YN5tHi0vShBa5iQNKSnZqH+TmfT4TsAeB+u96U4GFcKhfFMumJTwY8xNNYQO02S4f/IQO7bh/Cp1pMAOjQSjL7f67TI3KQyoJMBkFCBlL8BEGoJQejVXQeuimiYqHtWp9eBjEQ2kl40HjZ+2AEgB5A/do3rsZ7xIzxBPdYfggZiVqZzCuIHy5CWs3XZbNQKpOGEbQUQwoe9q8s9B9o2fe9aVqV+B4AUiho9O2Ikwm+szo19N/+Fa3wEhFEi19A+IMaL0vKeork1WTR+A0Cac3HbErARm4PCty4V3+v8Ta+XHEb+RvtSUUAishgiNNMxjMXtNGbVCidQM4oG+7wnLp/VmjVUtS/VVYcE8LM4ZEeyplJMx1IuFGrTxRztLTr2aHNrNHsYZHwofp/N6y+JOszCfxptWyQ7yzD+ufC/gCDfviqlaSL+21Mt8rptNq449Gyb01HP/Cv0yJniB2oNAshzqcQhyIv/AY4WdGZt7XXUIDgDgJjV+6j5ozVIDiB/THs+Q6z5AM8PdB1mxt/hSLxWpX8Zvc0IIC4d1DEHWlak3yl6VFCQ8HRQs4vs1u4UC1nPEocFP4MAT1qsb0ASTgGEj7B2I/pDS82VwiQW/FB3LfSXXwqFT+yQimIWLUXKIpnMnp+Ln9UY34EfOY/rb9bA6o77ygXtm/+amj7DEJxR2agb2jZks6a7zNDNYQmE8R4UhZE5MWFK0uVflxJkkowGi8TaW+Se94EstQ+9EIITiphvCSFshjRPcYiF3BqTfLqOQ6TyVPjH3kwfviiSTyc8t+kUAUJdlwi0qB9rg3nZTQGEvu2+FD+KGIK8EDj8z1K5ys2lZbuUAIg1wsjaaXc0MOKHXuccQL6XZOTRCDD/aU9AyeZYXOOG6cVv4g8TdRBA4JDpXSjFD7r1V9SmXx5NAxCeDYA6GIfUTJgeulcoNLTKsa6YPOLWA22YP4FAh4q++szDHfrEjSGWih8TaSdIA4tZhxJ02Bo1PvSmGMQaOCNwIzXLbPTjVr85gvxN8aMWD7sQADDEros5B0ZsmGKAL97GLE+JnuCN9kAUxREVztE4u+gNps492kcFFDEALZqK45/y/9Q9gZE3TOCOChl7xPeNmlaUTIbC2sWRTOYeSHzuKM8QfdiRSE+KhXLS+cciyOPhDTtMsV7sTpn6BABppbIyHh+BHtx1cAY1ALGSQwGkCAB5IX4EAME2owFTuKomOGuyL65vSQu+/PxDCJIDyPcTWfQR7JeKT/XREG1elvjOwGraMgCpwACzBm257fltI95Z3EsV5mfsYIG+LVe2rtOwigGIVSEuMIFcxACEyBJcOIk00Ci2GWc4IOOrgzgSIIic7fRwyFaFVCOLpdAx31lo6TlRiB8T3LsCNTLkmbcKvwcPesfnIPJX3YiZMdTvvbDvba4W0z5yzGgCrhXFADpzBZCRRWOaq6eWsixAHECMIKLVLnNteGt1Uf/yHpPbZawjuAhReW3joUdRXH8ZxP3i+xtJPlCoTQR0IsSswjI0An5oVaOqE/2ZRpJ+MVquFo3Cl3+krvDxJRl2GoKXg5kYjAzsJCgg3XRVWSPQcjwCvV5jBVIh4wrrWfBDEAQVyMvLcwZAiCA2bcXWAV4vvm9T57OtYVCl5wDy869xRaYIIuCV+YDe3L2UTxdKkKYRqYACbEWxRqBMRCkt8nHy7VCoyJVX/OAghE5oFatFCAxtG5whKAZdriapWPIubyDwvcwTRQ+WA5rG0wMP8/YhPeABIGheC5rIrzKNp4MBwh+E3fkij/NT90kOe3NgzMj8d+he8Un3oYBhX7EYF3+jSZEjyE+8DX/58j5N9rezzQva/CnoqbKwSCLweXDPCh6gmYXyFpE11lfngadjXaxuO+iV0IRnK0vN/Pq8tXoYwFn+mVJKdOMfWS+sy+p3LHfabD4M8tWCUTXqwtiSRs2YdtPmOa0DkI5iDwFEqqSx8M/FibbziED/yCKxo7Yig84smkbkJqCt2LJjouEIRqLWfKhXa9xGTHX+ohp04IcDiGrSX3wSwo3GJ7TW5/A+Bvawdn80KP6PAIj2kgqFv/Aav4grpu67E6XBD+DxAO8rPHSWGtkgr4qSUDUnYYvRUKDV4GlBL2UVoxKCCfGjSkvNik1IGqEC4d/W4Ynx8GBJgH/Q2F7+/dHKwpiU4xPY94Ksqe0B5FIhGnHC/upcNpVSsdgadufzUqEynU+6i8UUTzQOlfLfcdz9DBIa445085L1JF6Pik+l4rflTI4g3xOi9J26zG8ToH4jsDyceZLeU7E9l/N/fz2DykMQBFNZAginsh3OPLpe5NLmEyWHbVuki4P1p6NxARBR
n5myCQon0v9GPlvXVLVWFyOX4VCCNbU8qTiXGDtUTeoVBQ+9Wz3wZsjINQCIopS22LqDsT50Ynj9rl7+p+GHxEXFyj8Tc+3hiN6rOAp20NJgO7xp3SxcFA7QuWOYaFDw4ukpBRAiSgZAypZ1i7pFWL2qaGY3q862ljiBR60fQJD/XgApby+vuq77+fOXv+QiF2YxOLHIeRoqi04P/G2dbZkbjRJzmd2CooJ59gFAMB7hxUY7EmcAM6mxIUgdjmh2iRuNMFYBOtDmhGeHunmoOV9Y/xV8GUTpA0SVOX+YlH+1TdN0EdjpSDCN8u1HAimSlTueK+FjLgTMsRAHY2wD5rijB8DpU/Ymz9Tbi2QRReKNst3K/47XTaP+Iq3XgsVoF7vFbzhZ+fp9y8rPHt7vnjU9EiIWy1jUFas4WiGzBiHLKFW7sOe0u6tDMGjS1LPpegMcjmrhJANrN7MT77WEt6PUUgCIaknAH4/YP+0DQMD1GCg+sOylYXRtIWFVYuEgN6G6lvTJ2cUth9S0XseM4HAOarf7ys1S5XvUrP7DKFnZYr5YES61eucPIvQWIfbiWKpRr8BJN+wGGKzqYRWTUwMQa18ZfgiAPAcAecl4mjDsFofcKgGEBNAmJ6ztzmDMJ/efDSDN+2tYb5fBl78APzqJupppc0fGA0P6irSgyLGyo4q5OBtT9KapmLqj2bL5SAMXW65oCiDullm1m4GAYiwtPrvoTrYaDTK1AFWNhjlwWkuT0ndn+KkcvmlbQ9etbwZRmi6ihPtIlWB6MhTIkOn6XGxQxZSRQ1CYfvaZWDXsp77f9dFzuOmHyWy+2SyT+fawvb69vb3erofFdisdrYLsUO3hpFuwNldegvw2Hnz74T+EH1++PdT21VdTCudkvVmqJK3bSUXIgQpKAg4ksOy+gnxOlXKrWavU6n4DNwxA1EinRZPFjgGN7vigi48gMuk42tC6CfAwbsqtoeK4xeCpNx73KFxSn4U+fQLhoYJObEtDK4gfHb0pkaAUzeLnf1BjNHudKlFnpO0A/Y279LrqdBmErQMruS4uTG7R+0jfZfOKY9QMgBQNQAxBHnpYWEiY0r9RgXgZfKwGY9XB9xmOe/rU/rMBZJ0FkLe34/tjXPGl/FT4qfhRlycQzlR4UMCts8lTs+F+mKBeVYkdcKep+jScoxCdj8iHSamzZlcpgyBpRWJULFYvNuUi5dukho4fNjqpw0mLBExl83bawcvRPB7hOBFZr2A8nYKOhTlHBMb9eCLqYa1TvPeszz7ImNOK3I7KDylW50mknSqtMJ7Wq3h5Ph+2u+v9/nqX/3+93+SP82bR0wS16WBcLRaro8HL7z/sX/7HGVK/fKOS+OV3TJI+QZD3c3Px1YSzjUZETSKqPty7AGZ6HfrhAAVUdY7uq7p6YmSHpqseg9CJtdRM2CD0u84u93QbsDdGVJl0efvhPAMfQAzoB5PRuDlO5sLgEI35sNentyxi0fBnb2B/Wf/xvvNAuhCeiPl0R9jChX8OgqSJjsXSTBiSs5nmDYKiD3Y1AQRQ3PCDaBN0HZwXmy4H4JnT8OMRQBQ8CCAvaRli2428XcYWgz6YNjBo7tqS0VXUfv7Ol/a/FkAKxwcAeds8fDaRj339+vZ6jL78hKuMvk1lmSDGHghi5GxnRtS9MKiaLX/gZKMrpc9fw4ZetZrHhVVsWGJXtJy5GcpGlwgzc1K1cctUjcuN9hWLHS185I+6ean0wMy02X7Lnm8AiMXjKo93Qr+TEQEFM3MpqnRz0NZzn04WfPj7UawPsBwKhVMpFo3tl2fhGvdXl+tJoOOm6367Xi76zv16lf+c5/Lth6JvHg4mM9WXFb7DVOt/WyP+UTnx5Ueqjw9ZDpPZGD4EEzGykTd15N1285u2trLoCO6OamrzWYXpnp11tXFaxfsAEOYQdLDB+e2FwQjuMko3UEN0PasAUhMtMXRy343iZCnyIqVwjIdd0yiRSaxnlU4HWiYqpqiidQDRu1O1bpnoo/92CAnFR68fTYW0q91xXCAF3T5knkPEWDcbHH7qbtBskhaHqUXVjp3OwAJaBAApEkCe3wFIcOcFgNTZcq8Eug9aKp3eCIHG/+gZSGF6yQDIa5T93Fgh5SvWW//fv8rVYeHL82IxM5Mejvq67aYTsW0SUffmlXUay2hh8XNNciGt5iCAEGpK4UjA5OKy9ymrVoU0refZJAPYml2eQIZ/EF44cm4EAbPnVpsWlNuwA2bP/LlZQ03GdKNgNvKICWU89MBJghm8GIMMhvHmslcrLc2Km8iURChci6NWG3fBDV3Xy/l8vlyv18vpdLne7rsxehyDSBjBk2RSf3kq/K6p1j8YK/7YRONdxJ+pkDI2l080hP4EPKRgbGq2HxjZqgGCw2Gb7uw0bkNDC4F29PzUt2ssQXDWhXitZv13Y4g0IFnmuRimGIoVbXCugCDQKXbaDbTTuxzAddAf0+46Rm46KNHios8nqdfh10H3SpFKy4ppgEl3CEJWV/+dYVzHa/D8cxHkP3H7OUsOCq2IxzjNiCOhAe7d8urAsIRE3YoJjLnj2PHTs6JK6FVl8eMdgGhAiMsKA4BUa6HjjgGu3wiC7Z3ve2X/CwHky1O02p0ut9frPQDI/hEmnl4DgHz92vq3M+3HceNJQpqQO2i8EjpROZ3aeHHQf7ghjfsnW9YgBxo+Q3dRDwuQknO2anov0MY/HYvUrUmGf6tqnN9qnQoifFGF94H+DMivojuw+cSrwYpZeA5pPWGZ6qxAhmxpDdB+RrwMmgkeYQJb1mh5ud22woOZKK13Hi9328MFNcfleDgcj8fT+SRLgOR8OuzlvettI+WMOO1oH2w4FuSJ+09fficT4h+LHh/9br/+kXqi3BYq61PFaJZfnsWvf9DplAScC9+Q3opyh/XGdCGAhjRWCl4f1nkt8gZbFBeBjAEaOAGkmgZH6MdaatxmYzbyRLDNW5QRoEM2dqgPef5A8nIWQHqWfdRSKJhwDocWDR8mfDnE1foN+l0jxbdMLic7qlQgPIoLdo2ThtBUe48OJ3/CLOqvwo8S+ntDUlYGfWst4kXrpQDiTXHrPDACJOOfaAACB5MPAYSjEGP1Wj4IqKAOIGWm4apvJrInelHhu16R/zYA+bWyvt65CB6z5/L7YceX4nP/FgDkrfXv3luVcRQLwRUmbzqL5oYLCxOrJuvOq04BxPpQ9UZGlo4tv4wRyEvJjg7wOisZD6tWcTVpKeX21jDB9NwxO3SQ8WsRMqxeUOGCkWlOzxiaqF8BAYRjyT7sTixUnX4siNrt85N9MCfNNJooMlzsLxcB7E2yjGeb4+W0uwA7TgIcx/1+v9vvASInKUIUQOQdQZCFHBhh4qqjl6m0LmbPv0Mv+kd3qj7sjHIVP6gdPsSPqjCqhnWhVA2kba52OhrMofVg9an6JOVGMXVxLRY6EwzqBjbemmp2h84R0LFqw/ATxjutptsb0CrH9iUWvup00ag5n4MiVwEevS/aJAE22dYCLEHFyqwjfNTCM1lGUOA+CDY7zKiC/w5KZd238CEzfMOdbD4+fQ3mpOVcbzQX1sZ4MZ+UfoIs5D/ZDeM/WJ2M2sGJiGlBnZ6l1cJEoq9gn2lsW8lQrVaz9lepAVYWQDgFecSRbAniynQCCBog1Tr+fY2sK/8TAaS4v93vDwBye5eI1NwrIYhL6pD7sfZvHxJG3a44hWKAwO3XLIBwjqtb8cERSOaqVh4BRDUfNea+WOJ92dnbpRRBKmXvUzowsDsZ5vRhxg4AAYOr7F9HrAAlhk2vRt1bYDbmNPPVLsyyxxyI6NSyz7oEPSxtVhshWOuQ7mAhjanj/ni9X2+Xi445blfBDik9BDgOCiCy9l6IHAVA5O3z9Rq1tJ/WYS6vOnPP
gtPnl1++fGTq+79DtmKNID3Ml1JzMHl6p858rrY/QhCJK57FS81yitvDfvFpJLZTUlbIK7uQTbUxXk6K1lQfx8umyrtlpkUpuFoxK4CAOqj4gVqj0TIzpTrZN2T74AxThh801arV4PRZxzikwc5Ww3qz6K62YUVN1hVyzxCoBopWN4QdyJep59YYTHLdI02rCEuFJr6Q8SMUSCuAYNAiyZz4Gzpbl3HBYrmU0KnZdFT+N2Uh/1G9q/WvhLjbMkju95nxhOjRNp4ewqtcgnIpRRAzPqpUKr+NHwYgBiPZQuRFo6bY5ggAUjE+Vx1lp8JY57tejv8uAClKK+UdgFQeNqPxa0APqUDGP6W4rQ41bkWHy6y8e7RSbwf2Veqr602pcF2lmWxcu5pfKJB4XzzmJQWQshG3XDtqFUoWQDJFK0XrHMAbaRiJhu66GIhhjJAhBbDdQ6IuRuVmk6CSL6CGAgi70BbvDrc9+cRMGlPH3e5w0lf+hpnHcbfd7hQ5FEF28s6WECJtLKKKIMjt0JUWlrYwhtoqE+3Mov/to/rrP11o+JHTvQ0wxiq50e3/IfOiUOrKq/VBXMuzyLyVc62pgPEsHsxkJjdZLuPxfLPdyf+t5kkP5UfjKAOpy2rUZSgyTG3VJ306HtHA2SxYSc8wBrgplRo13pKVmjnm4PRbMf0qK5B600RJNP0EIciGdC2eXnn3KdC03c2NRJAW5IEg+WmdDEdgbJYqYNOvU/q5u/O0u6hN5Lt3+MQRQIQOEM+1lzoeS37FH4GQv4VjAg3bJfm336rVmiRPMvcR5OqWmY9B26m8mzLbFWWTfTyghwMIQOMBQGw5fgQkoWcWGuW2L1VrLG4a5nrR+c4e1n8XgDxfvwGQ8/VVJrnH7agkv+vqLbO+3p+0GfDvPvtiTwODa9M1KYDgIN+y6YY3p5y+y+iWNIUYgxFcJC88YU8DzHiPICws4V7zEqDCHt563VpWmLDXoELlP+WJlqFxTfyg2NTb14ohergBs55asIj2RwYgPVJrOmgi+F3UH85OZwEJBQxtUUnfSgqM7Wa92aHw2OunNhsiiADI8YAPytuXW9JpQsTIEX00ma8+90QpZNTV/2QAybzdF798HUuMZ0thRhel0yAPf6HYksaTJBG/72sVXsZTFeRpZIewdiKgz3h9u1125yuehe1smsiEpNw73U6H4/12mOD6aW9SudqqxRv2O5YAoPt/vRFW3QmijSpnchUnbzTrKRm9xtxlH8pVg+WOAggse43gxUAczN7chcfiDliPolkKAEk93hq0me1aa4wTFBY6VLQDTVo6UNdfRTPbo+lk2H4p/ODW/zdxbdPkxliEH0MBkGrDLC2sJiNBwdwrm3Xn9pftylQz+OHbRwCQ4m8AyEMvy8NuK97AIoVUXuLJYntYibl++Xtejf+yFlZ5d9E2yl2YPtfjon9PabzSsDr29g8AginI6/08efo3nvxis99ib3dIH2xTWrRJjajVybGrhfaVxxCzyVj11hZZFPgi1/SU7VQRAKRUDo42/i2C7Tt9FjmfR7QYRiAKNmXa+QJADEHo8hweeO9SQFHI38BcEpiubBmmOPoQQMxCpTOcny57hQgBiT1bVlJxbFZrOfVy6SfXm40hiAIIoeV4uS6YbYf5oJQg0lf57JEtt54K/8hK5Dcm4jF8ydQUIF4Na+KOI2jSL3U1ZLzdHg6esvyqwktrGkfwoFETKp1syDl8Gl+VQn0V1ps2a1dxMmrshUytlDj52GWkVszCoB1N0EMUp1ypQBooDNo0aTcLA6tGFAWMFWh3tn6q4q13N+ip0SG0ah92AFG2B22a/O4jJuAgglm9fIRe0TiJ4VEyJ9IGA6ARdNSkwRsj1dglBhnDAATxuRNNvuopp2sxy1q1/fqjkeP/MQTRSKGFTHLkGQSAMFqWe4vaiJHkoM+iMXNCp9uGVNwyTNhRMgl6tv7IAIhhRqmEjhbfK2/l5rke1/1qGoarl7N11K2UHh/JSzZFMtuBTcmF/3UsrEK5NVn0W5ViIVWjB8y4H3dn+eN22sWdwMKSdR/+0ee+2B5aFAJnBFTl4WhkMh4kePh4o/xQUvj19p6llQp+1a1llfn6UlqAvJQCTYKSwZR2QSOtACAlp/JRMWxeneapErIOeabr+G3KmTmNkUiHAYJApoyoMoxBeqL1OG7X69WKkEH4WOt7UnVo3aEAIp8HhOy1BGFLawsEmdLMEdRnNQCef8Y4jZNp5R+JIB+bgsEJaqYloDqASG0m4giNalG2FJi2re50LLasUHMVJNuhK02b0cAApIcuqiDC8ni7gPmmChyRch53FxVzXpXOcDpfbkelRwgJYrJdSHjm4Xo9r+Jhq6W9drnSHbKoWhSomsN31QGE1tA1I2WVnTJYdmipV8temeBu0ZRmyJnbJnSrQdjKAAOiinxFvd1jCSIna0riSbmim1uzXvemmoIU7lY6yXUYBw7/FQRsRhjXSQSJ4Gj1e/hYGLt9+ZzwXCxm8PqvaWCJwaRKO7tNpT5Z6g8BRPlmeknouO1qMZJtdDSacW5/cZU5KVjFDwDkpdKsPL9IK2wyLJOGJXtG9VXoRdwz1y4lQEF5eQsAIvfSofy5SOnL3xBAfvTibd4ByNvbRCwW8T1+PX/Nru0fgg/xcxp3CSCQEML4x258G26E+TjJdJmiMvPccT7ufzw4mwWLAfubL+G4wEqmYv2xmtmcOOvXAIQONxV7tpFk2OmGVCvebBWLJrHzodljeZYQ4tY7nmEK7Qji2vWLJ9Ic3G0UMQQzgBcKGCuZYm5QlBiArAgwBiDoaenQ5HIWsTGN9lCCTFcvHyNIbTadzxv/QACxhIfOt273BQR7SbOiM0DS1xgN0j69zKX0G83E8zmZPBWeh7G40UpkRnCMwhhOXM731zs6int5pUWBc8ODIA+9Uqu1nXi576AZne1v1936AIy5neLkuJ3G2+N2F7WIG00zQ6o/CFtpeWCnFucEltkwTcdxHpGqFQmRpdVuGwTUzOHTnKqVgVinEQq93ts0CA0mTOATw1iD3I92UDm6kzyU7QYgSBvBXaU1yO9t/r9RCRafKq1xspjWmo3iX1WF0Nl7QmFOQ2cgTChvWy8AlgBVDQ5sGYCke4axdkvm1e6GV+/RwxHkpTXeXbaVhgwvb9d4OG6WVYJearw5gLy9HbjzAEBqlwx+qLVE55OsUX+R/k4AkmkU/54N75NQjyQsr8xfNgMgV5GJtMdiul4uWA/LyLzFPwAgxVp/MkBEW5eSbI65OvBlbzjxyljZlWxH0hGkYnVJpZIR/biox4ZfoGeXXOTDIjMbARMYwlW7kQxAGrVKWtimAEJBmKJANfPMU4PkkTSpyled9dqkzzixzKwNVBd20Hm5IMXKIEKX4MdisZSSY80PGL4IwAhmCICw34WG1vWwWUXmkqdqhEQcfz+gqBbUKC9Oiv88BMEIrdKNR8V3gr9CO1Fxf1/HwtDkmO8Tr4t/dBKPe/FiIWbm4u7d9Tqxq2g/iDai4sR4Clgti9PBm35Qmo1Shtxe13PpNp6vlyu4c5gf6n+kvyXti3PchAdSA5bONsWzCtf6GdUgVTJnHhYnXg6XglVPgw1dGvl6TkWjZc4bTZfY1pqIyISMHXjgX1vNaG1RzzuAPFgBaxeWL9fIAISuPM2n6m/b5XwGHrLntpc7LdiE/nE6zp4Kv2vc9rN0i4UZfMP6HcC4JUK0uz0HEMAtABajzxQ/UgB5CafNF7dwfwcg0t8eqlvE6+aASy/tzvN2N9E9o5/umq+1UilQsprXLIDIcaT4XW4JfwMA+c5O5JfKfH+1Ifpl/fp2j7bySNgr8XpdXFIO79fB+mwYcmv+EYfMYTwZwNQHMqcQ0dRx/S6PaLV6LQy4WTZ4Clio
N4NeNAsg5RRAXtL1zKZlBkBqwbakUnYlKWDFASRjm0KKZcfPLT5y139Yj4otM8TzhCrO7Tpw3kYlYi1obUf048XmegB+ACKWy7XhxTJJlhsbfeCTS12CIPujAcgWk/T9Se7Yw1I84sYjummsl4NK+aFhoBtrZ6bbQNz4J2Y9yD0k5UU8kFe+ktJ1C/XFNFJ7JxU5GJ8B9NcWSdjKYAV/TYwQZ1OZdkDB0ekZ2VP24GgjhLiz1ns6nTqqBOeidYgcNJUJJx3EI3xmBDeusjfiE/YfmR/eLmf5v0vcMIelRs1vsAyABIWANbUeoMVuxzLfphMC+R5NzzYw9z9z4EHxXam3QxwJBewtuvtUYO5WZ5wBWYtp3KpRxPCm8srQ+6OcCee6aCq2vr8ZxfptBBoEOJ31YqEvyFlu863w0E+rxvO3x5h3Rvn//v2Jb9GaWwZ902xQaR7T6XLc04A1EfkF/txnACQ9bj6/159nVqU9WsEfQmpP/TX1bdksb4frPXPovg39HKqXttnZ3LIAsvm+mdF/GkC+d5Yl/iWPLKy3t4IIB6sxDsODYbYY+fp1gFNG6cdcFTOx9jJ15MmgBX5dz1JpyZP1O90ouoEWYQDy7FqPcjml6OL9kln0k4v9EujZz1kECf6ZxqFE0yADIJVaxhQlAEjDHPCajbQdgeaY04GbqblJhwNz5VLK14Oz32IhjdyR9k5uvBPxQwFEyg72rQRA7E0pQYgfYusuRclquxMA2TmA6CT9pNua3LVHsXsXf8W5HqaT/lAcfEelCk7l0vbuJ2OYfY8LqYbubxTf9BvRgN/VqBDdQ19yV5ar5bxo/fan3mIuPatopJboXRDEB322vrlrtuh22IcBP2zLlArYgh2N7JijZLGHGEcKEL0Ku6OeoYEhMhE5QpkDMc5d9w25JHohYBSgek+V60D9ebkmfY2kHSzmMhGpZe5hs0moVMKUzretgB/Ws63WnBxS5sCPrD9GS9A91jOeMaUzoq8nIplBaAXu0qR7OIBQ58gBDb4TycZdOrrRcpp92J6wBMbjTunDW+ejppVQ3l5Kz43F/iDVmb5gW7nBMcQ7bNdPnzrJfOaf/Ifmq7FaXmseV/j9mi7FVO2gchdgigyypQGIUzdLwdYq4MdHAPK8Pp5xyeVGuOnvicZmaMvoHpms+jWHpHZyMmBJ8eOyLXwf6+A/DCDfy4YoHN/TeN9eC5lhZRY/BEGe3rMzvuO5/zUdrUVR3/LYmnQrtXBAMg/N1xChUN6+SgHEBhkpUZuqQQKIGSwDPwggztO2RLGnUJZwDl/3nBB+fUrGKL2kzgQwUQ1uz270Wwqni5pJQkymBZ2HRi+g5dWyKZ6pAWqNlZxWz/utoYTih+yBeEcABDMQztLlv5IlAgTZ7A7yBHI2ssd4BCBy4Yz3Kqkh8mVJsr7qpHe3i+TXa8XisDVDjkQ0LYnYofT0N3F/f7eN/PrjzivWnQMRajyTyJXloFAoNbpCuxJfTmhwemgeavo3AKRl7smMfGi54BOs1Tb6N6NkNR4nOzlHaqfqAABZGYCoulP/PJJ1zdHI+QTRjjYXT6Q4SGWIMlHO3Nfb+SLf4HK/7TfDRhZALLrOK+bAKiSyuA10mRokL6/LFfeGtpS7JofqLc4LIXBvmsOVCZXkXiSZEbOPai20hXWEgjlJE+P4RqBmdZSVDP+ELrgg7qwwiWcMvf31t/GjUKzPl9uN3KAHGe/t1UtBaYXkhcgLeVkVf4yp9YP3qat6JsjlUVqcEd5IYaP2owXpYKXeDNJOTzbnFuMtbmwVL58ByNBo9ehw4rQhfeUst+jr2+myadfrw1FveLinG6durFt1sBx0Bk+fxcM9vhr/WQD5bj5dcnsEkIu0sLJ3yS59DXalt6+FjzRcH6Wdf+CR+VRtTjRUo1EP5NjgP4oCBDV76qBrc4w0lvj5Ofhemi7dThBOhFAAcajJCH3CFCSwee2BtQmIfEnJp/NBdMjmAkrhVusdgOBH44NvfsD8jejFTQ8k37LMGqnRnMgGddhzwKEAogAhhccaYKL9KgOQNQqQRAOpFhutOzZ8EjFv30Ahouc86aWoa4DsZsny9Mrrd91ukim8Ylfn41JHisWi1CH1YuE/iyAf2aJ/+fIxsPzeOaQ8GWiV1x2qAW28qA3iuQzH1VldgwFA+G8jQRI5fC1zxXU3qI63sUTCIc5i3eHidL/LbIN9KSfFSe8Q+CCbxZ4osSWAHIXGcKSIR/ozahWwN4bcTph1UrioNvSVc5HbKUoRxAHE7l2nBHqboxKaW+XKo6GGWSqlAhNr7psHnB6qIW4gucj948wKlo5yNbMLrRkrmDGcDcqtlJClcKt7LwGkj4gsvE7TuPwNgnxbfEgHXDlqsmRAt9raS7jEXY7K+TQtfC+C/PpDZ50wetbV1t8B2ZDNmr9iTQsQlWD6esUApFkPj72TbczPquTi809aWE9l0FnIjjyzLJWb4uv79SZ3wPXx5I3eFXeHrkXRF4opxcAifj4Qcf5HAORHGNnlrBL9do6Kb2+Xh6+vLvTFWk/0Vnp7+0zF9e0//vie9BlK4pVA3W6D5EIbB1okMRjznIzbo5RCh4HA88tjCRLaTWkFUipli9BU6fOUNa4plX1qWQ6AU7KxfMnjxty5MQWQtIPFuXsaHGIOFEQQJ+lbWI3WzMIFn6xOJ1U3s/gQRFglKB4WMjfnEH2j0/QV4EM/IXaJcxmMyMO4Xvq0nd0v3bCE0Xu53mwop+U0+lqya53nasy60ot52U1mo0gKkjiq/WdrkO9O+/t9zk9Bey0AEK0jpgKzswl0cJF5czThbYuIr0HXHHK7ndROUEqQmTiRiXZz3B+vT7rdCzPmckoFN6gRd8q70j1CUeKwI4DIyVOtyXbmE4CChRdmq3WLXKWDXoUb3QWup2mjVnkomDM3bumdRZurniqZAIJvdEu2J4LX5xP4uvSgGJFklYVbxYWAtGABVyO317y4MG6U+7ZrAELDqK5xP+DjOI5rhU/AXvY8+Z+I/8fbI7RM8vJsllo0a/2Bpuwa1PTNZncefepw/Mf1I9/47MP8GtQA/f2aJh0EjULumAY6gpoCYekPKDWcqOkptb8BIM+l5vKA09+O9wGaAqfzbv/6Zg2s13dA8oAfr5MGN4fhiw4si/XZcqTmz/qNR/GwLJGSTy/fvAD/CQD5HRu5d9ehOF5pP+R23CR9QcQX4aB9ys/7+va7V/rjzxbLnb6wLEdw8UGWC0fPTcuFokOQU7L9qOYIkpV7vitAsgASeNx6CzzZ6PzZQ2BeUgRxAAkVx7N/VDTtLio1ElaDyQwp9w91EeOrqu4NjNOdebx32CZIV0t+tc7qcJKbDxihE/I15ua6Fig8Fhiio+5n+TGXQbGk4STSR96ulKFl03ZHEIrYsVndVOaGdosW1rfzdrtWOpEaK+/izV6+ah3Pin+1rcR3MT4/+uTvbBYvY50ZE0DU0VDs8Jn/jcxSzgEgs1YLQp1EBW0dvKXw9w53Au9JaVay2wt9ChaWO6NVO596L8ABoNiZQmcHTkMwmtGxx44XRrdMkB7A3uL1OF1Owsoqp/Fmmc5rmmUXPD699HAgsZu8EkYktZQ4jgKEOCQ8rI70bfCrg2rV8BQdd5OrhIDnmrXCUKKYmbnOQPT1Q92Bjk9X3RMEkTQ2ZDbvFD4G+86qPk4Ga7w6G1srFM2yNnpHa3WtjPTl5nCZjuufI8hvgcv3nkmEN4JACPSba2CnwZwMBElNg2vWKnyevwUQrQhtF/gcP6rj1f6sFYj2KW965Dhrv1KC97QaRQF2vrx9U4xkAOSCRrPcalsZ1w0imeAtZ1FvMDuDiiHmRotR4+mTSEx2dv4aAHksMKuNypN5lBbea0vDj5dhRLYkSOqzi1n8ev+B
7OjsGqhNxFC1VjQjrQUA8VSwdosA8mBnVgo6jqdgOfPw+ZDpkgEQs2B+ek5Vo5yEPGUApOYxh6UALN8ASAWxIMy/bTqAuGWBOWvVQLCquvE7Ju5ktwS/LJ3jLfUpg9ZD4UNnH8AJ7b1ozSGiNyFoUQ+yND9YCZwQ0qniCwDkYQmAoMWCvQpmKNz/dup3AlqIMoLkXKC9Gdkhl3Hrr1YF/3BOx/sQ2U9kRDL77gBAYAE1hvRcVXymFrPGRQ9xfZ2mWeLaHEoZsf1kd8RLhNQueCBrO3tvHgChzguiTna19J3tZusAwpm6Achua2eABWcn0s85whpTzqmLbsUm6CnnKgWQQAPyccc3pYoNQXxIUnP2VN0NGAAgjPxAZeFDcxfKVkOiMzJIKFEBeJgrHOs1Jo60jAqC/2i/T4LPkuaHaF8UD2lt58mLssI9rPi5TOJkrf28DUro5Yat2pUYTl+Og4zX7yMBu/Rc+OEy5D1+1JQ3guh39KjkV0Xl72YwHbB4PSiuHIoOjtFLWfKVbhimIHwKo5Cn5g6FvmZeeL3hGCG3gnSUEUB9eQAPAogK0PeLh7TXVznmbVYSI6mv0glMcY39OZ+2zeLnmcp/BYC8A3Y9+Es7uF5ptqQFWC9+EPT8/nJEwiN4LGBSJk/l60VVQsVi4XMp5YfrKVldxmw9tHEla8xiazY9pBzZ5qlpe7mUQRAfgj+/vAeQF9/OfQQSOFcPKwiDAgaRcRUIwIGIFQhdJg2psjNl48lqJcsOBn+/gafWIw2BFz5WTwGkMzlsSMsF+QoUK8UJqTLE+E/IRAux8kvUwG+N9pVWH2OsaYKSBAMS8rUwgoeCXTcoTQ3BLM+PzUI/lT1RbnT1gtcD9hVyhv28+BcaS7xnbH7X0DB8Nv1bv377PUpxn9mQaswNV1zYcXYt7svmBC1GmFIIYFYHKE5a3TEZtzj0aaFwZsFwCACyIZnaoWSbLn19D9bOQmmy59/R117wgx1HDt0PB1rUHC+7TqNbY8UL+aDu2VUn/XCmV0rHHaVS+d0y+88UQEIQs5mM6lnbh+icbVAia7yuqqlLHgHEKfBV3Wh7FofYdsYB2CBGRhCuQvE9f0p3hPn5IFTdnTStFvqLowm7EmPjZEUAwdlIXr213OzCVhfi0mVRKzrRvFEvmPe+BFn1t8tysfBjCPK+y1JJpiNccXaMUVmpcrBa5xykDVNL6xhkAcSQ/DkLIO5g8tSayLcpPT2Xn/un6+s35YXhyPWW/Yw0lsFXfVNzKMGGfTJq1uorJ2KFgchlo76fsgesrn6WkTtnU5OW1uMGm9mr/2wA+fWdh3WtI5wn8fvXrDzdjPqF328jLN7ehgE65HtUyvKa1usl7daNvp6KL4vjJs5c7+9pbRYGk7evq76dkyxNJwMgFmJbzRQgpgnMAMhT2Nc5xbbPBJ7ucxiYPH2LIDZDQSlDaGDS1GMBEioSJwxXzRKv6XEz3lMLbC4CSM37Aaw8Uj4MWJLD+X67UMrQSuuPlXOs5ur8N1UEUQCZ6dFNAUTbV7MZrpiKAfWzeAZ1Rqt99tXSPVDgsEj8MPG6tFB068LRUEn4GjGig9/763lYeOhm/gUTj1+/ec4bxQJi4D+8Z4qlbw8i32wWSuODRR7TvOCgP+yTD+4KcMRm9AZ9y7dsaSNGXk9NppNrcVSth3rjX1gnoBWIwQYBhFw4dgxJirNyBBxrRY2t0hi2VppY1SIAojL3xQbsXswEQEWSmchue95GUgy1x0MpsqOFGGg1qxnBUukdaGTLD7cHDaEVNbagUvwggDBtoAlrk5RzRaComsE0bmd7jexJq6ApZlJLDiQ93J3MZyUjRLP2u4lnoVwsNs460EPdNSeZXI8+cvbB2E4ARI9GBiCozIQ7eD2tOrj+lfH5OH4ulgdRs/QUbaWmW48bn9UnH9+uj/dVuSNzPsSbNEnTBV8gOB238AhXaaQX7CY8WLD0qP4Q6LD+xXPjfJObY9NLrovb6zeTja/WnHqHKxd6EymWyguyPiyF7NeJd6+P8xCFkNUUFchyfZImKtbllDRIBi18SHz+cwHk3fNYldZmT1zFRGgEepvaOzQLv1s4bN/eqqwJywIcu5t6NYhQ5Lqf12vHr/fjDeL0ACGFyu8jSKEaj16/zvUxb/sELwCIhdPqyani1XspmCCG0wFBwBpWZlLyvu78EED8k/YtgDQlku1DaqVN0VHWvxBp2MOqGe/e2lRV+sYHhLGKmJ/xcDM6etdNDNZoRevj5biaT2dyp6xRTWjHCl0qmQqN1XwcxYiOO7TeT8xSVsNFRtF0jlG7PoO6gVE9ovoQM1g8eP2ReqOAYQoP+KP+qRM/ORXdesVa9FL4C8qQj51ytXpIht1Rq9odg32S8TVUKk9xFD/9TlmrAsmJJXy3OgwBULou4l07TddA1OiZR6dAwYzBeKvlxmYktKL5/q4sKmn0yQREsfbA1K6Teeg7gKxMjaM0a5R8GJErcFPVGRpc+jf0P2v0bGQAQNIWoUWwfrNXkaEoRzY77XJvoVzf6MlAWGCV0nPaw0oDCAJ0pOBScRvPOgUhtYwcEQDCNNw6xe4VP83UzC3lPYBUUl9rFcp2STMAaZAWhJgZqVsEjFuKWa8NEXIeNvPjcYM5nlbREoyy0GMRbl20YqVdO5/xjsYLs0TtJnXfZdmo9FdywDmfNslW/jxsz6fdSu/nRdg0C63u76W0P3av5IA1x0GCvwRdX2RazleMfJ0mdcm1hhnepboALz+enkP+oJhdDToNPWyoZPD20VAc/1GftAcAkbcP4KDhkZaHfCkON8vpZr87vseP19fTQlNgad4p2KEVyLpRlasjP+iDI/KXvwBAvjnP9cRUDNFndUhx1aVAzJobv7vdn97envWUMFJUtBhbswi7Z17F+1EMs+Wb1ZJ68fHAoGmghYfjRE3GHwIgHUiCacLgsTkWoYOYWCRHV7L9q5fHAsSvd6BbvTwHbPi4Aik6gIRCxAGk4kFUgbD1Ug6KEqcLqwok0zKoeoeL/xg7APVgBc0Eqnqd52COMRudhdyA560IM6YJig/Z/pf6nCG5Atbjc87MEwxIcIoDfiBbZKRtUpC1bAzCk95qswsIYmfnjdkzwhdeeUOoRQ5gxxy1c3vbns6b8p9mk/qbKrHCk87h5CXQX0Z+znGx8Nxuhhb4kwRUDufzWek3uToFYatMoVagt3GnTz/nQQ8nZqo5OQYQeQcyRKU5E803J5153O7ScxHcuGp76ay+d5cDch81ORgMrNCpQpFHqFa4J5osIdnhp40TFxAHO6ZeucUa8pCDjdaXivsHRNqrzwlH9tgt0EM7b/pp9ZE1QCgFAHnJGsBhJNfg7ehEd71Jmx0IJht1UyBWAnPLrXcylJBGiN30CoQm7/BVJIJ0aaoFx2wNWB9nw7iEd6XqyrMKBQ0/xBAhQQmitXMMWuFaAGQ2X/KO1uMPmn9S7klvVUdOSoOWm1P7rYftShtfu/OxTAvGYnO3qxYL7yuRD/ADTZKnuhzH4jE8TNourweAWHBXUyvRlr06MGp19fDLA348pQ2s0kx9MoXYrceL6wN+ePmA/1D7kMLHZfv16x6jTD0FxuvLzW3Nbwc9d79mC5DblV4oVn1s9NFYz+p2vYqFwm/18n4egHzyvHaGsITRDQ1yCwaqjqbV30QQuR5SYVRKT82FKfMdau/6Pqlq7OR9fdsMZSwmVdhsVHtOp2CFcfepPJhFdgcUiqXGbDIigKCz2qynefN1j9DBhCEzAgkc3QyABIwIvlbP7wcdwYMgyIAys/TMF5ayHlqOP4SvlzQepqwjDnMWSj2MXJDiXK5q8MQrZ0xS+Hu1Bjvla+wl7k0yaDHtAB7EUwCIRpEK116rEQWQdcAPRRYlF4mYPIYghCUI
CL+oQLSHRVEh9ekEkAW1JNrI2u+Ybbjfe5aIWMru9pvnD0zcfmLR8Ql+1KeT5kt7Jk6vk5nsOYv1dCi/l1Uc1dlEGWfReLEYtD+7P2VnaUiIbNS33BjBiEEyHiD7uuf7Bj0+anKvD3S8tNya9E/nk5BeavKjGu3i0Ph2J9sgCyA797J0NvViGagP7GeBKbfBPGTr7CNtb+lcSwBkS20IPwd/ga3Jzk74Q6sd/eOCBvk1yggNX7Jt21KqgCqVA08rAEg2CE0zt7ss7ZmhWglG4hSAeEO4YmFVtRDRxsEdeWoKHg+kA0jwFKCHs1qYoD31t/qbHHfAD32VJVVrrAiyAClEulngpS/0AM6SW29fUF/NSUGUSxsQEYWQKPev4qx87Wp/OfYnk6XsozJC2cQDeXjL/cxB9Nf3fszi3qdcipl46ouFjSxqBMx3EolcCJRtehQ1C5L6A4CE+UfoVqivbnzBUEIqSYlxe8vgh4MGNXP3FEHebhflyQiAYCKmbILLoxJE1malpEja4xz3FE44gJzn1DNF1kcvvfAk/icDyMcPW1kODr0O9UI4YfCGkB5SNG0XP5tgyjP6Uh/Ib30+H2EUd/eXCK/m9Q67YmDJHYXb29u8MxWP04W08Et+VRuzRE4eq9WkIWZk5XpnPJ+P5Sl/+7rutOj0ZrHj7rJgt7WKMkI17+zsR1qVD8MfLUoyuJDxsAGKpP7LaW+TkvQUo/zY8Wz8mNDBoo6QAFKrVlMPCpOlgMhbq6efsINizZ0jxGRoftTmyXG7mCqAzBdLYoFVIJBOaxzcXIMo5CHDBERzUqW5FUFVK35WxA894q3peaKn4jVJQTuPvwWA2Hl5pTkjO7c+QUCV0ETURH612i0/JLz8+m/Oyn+HmPmsJ9WJdKkjEKekqlqJ8G86xFcVp9PZRPepkSSrLubtj8PLW5I6i8wK4od07ge7t0syRBZym6ZHsI/ptbqbxWiDrjIeTRhOyLbOufn5dPfNwLaF+8WnFpbndVAq9Ma3Pu1ikVztVAZMSDYbH5LQfEZb3gkBRNFoa/wjKni0LMGYHm1FHbxw9CJP2aTyyCdMoaP0krHvcQzxLDMYZTlLCzFTzRRAvGRxAm8GQOws9GAQTJcXePQ2GFBAQKbHtAC0qEGGdlWelsJNVqhdZwBE62j0axRBCCCoTZRhiFdxjh4WoRk3rtQceBgWJI6w80VLDLXRWi/ljhZ/heN1+1L4RChQrI/kn9TBE+8rZPGoYx3h1RS+GLeCzUIAsVlSFkCybQsMPgbxTgFezWl2p3vGpsTqBtPNeQki7+q9dIOJ2u7rG81Rk8Pbt0tYznpsnMhIbjLbvgMQPWPI99gIsbdTe1EceynK1U9P5sWs1eLPAJBPy4gyx9UcItUsmKzdQmZFNOkU3lGseGcUC+V4IyndGvUBurLavaS/oBbdghqqfb5BaouK5G0nfGZNpYjH/E7PJXnQl2ClyhhNZF5LJLwMtQyMmjwiVs1LtxoiPZkFqAOGb85gWfx4eifneBx3mOD8yQHEiBTEFuk2P2e+icUXPwBIaGE5UqG/TDZuLWNJESYvZANXK5lntGKW3fIrNYcLVfvp+Xa/TqaI0Ma0wztWiQoYBCGmfAhnABB54eTmUq8/nQlKeno042OpM3jdymxPW213mTmutbCW6ETLgXlHR9ldCKgCOWu/SuLFbl3+qDb+N8qOD72Ryum0TU5R41mk024NwcLcW35BAchIRBJPheJgMhIjPwif5cmKk3poTmRu1J68cBOL8UZwU2ugUZmvS5EP9ntwjOmIv2JnvD2pS+pF1R2ktbjI7WACjRvQwwtqbVq/Qc8P2i2M3PVA+XremlDHAYQv/NpH7GsWe0vH9QQ7qLRq9g4geq3Qr4MrP9papHGFpbXQtWe3T0oQefABfU5NQssV+ndSb+6UX3NbZIZVNYQcAG1snmihOOY3bTuoZxhwf2izgKsbZ8lUl5ZSIP5hszauRiGBreQGOvO1woBmrsBcTG9v0gr19VBa4TwAiNQiG2c7c7qU6AOgJ80dqxX5y+sd9BAikxAO8FJbf8ofPLZTStJD/RFpJ1ipJqqBZJi0AAj7BTY9x6tUNRG/tfMq1QyAlFL84CYgb7VUCnrGMWC/z+o6WH/gXHIL+MHwMdxL8pe2m4MCiL48uw/w401bfNNIhtETtUHd6GxZ/r4A8tJYgShNZcIkycJ6pMXe98UCDJ6zIsOfASCf9KC08Ou0yFurBCkcnrCuWhWMpnUzwhZrkWrFfqpCv1M641WRV0qPbpcLAQSvGMBRD0zeugs9rbdEuJTK8orbarr5JPY5GjKtbVG9Q+TGmIlmZsA2YsQ7vRZ22gAgGRvDb1amzsjGR2bPDZk5+XsA0TdKlc52pI9eJQWQb9CJZYn9c2FKXmMPiwxM+/xzBkBCJhA/T9GX/kqd1UXvDXW7OOykg4Vdc04skKVP2hhFBgAEbWQCiOqqZ0rjHSmzUi5XTFUhvLEwf8fJzgFkZ2dhM9KipH0HfbSjxxbblmylKxlsrg77uPkZZ/InJQNK2t9k/Ow3ZKk8iKW7oEQpmoWPwA8QoYZkyE7b4zhiIEcXHrpSsOqtWen3xTo1TFU7assyZFgwk4H6kpSpB5qVlHFy+BRUSu5v9+3VzoR6/x4t7NHCuPQEpIbSKKJvN96+b44jrzxgXoMW7L5bEey18agFyDyeO5rYoH0d7MxWNtZKYF5GQ1/srwB7O31D4L7dHzJYdb7cj816y6e6TEwrpbc3xW4PWhHrjoYjjZ6wabSILnClkgGQajac0/2m3Tee+d3MbG77DL7G/O6WufW2LW56GM16Ikkv9FX2wcPKiqcZPe/oNq6nnrnex1OdfKwSmQAsXO4kr9wKDb+15xTohESfBv3wGqMTJSEe2EvUltZcWe1Sr50ld2U7efqWMFqRL5qOIR/VW2rkANJ0rOAMyOyM67bRVHxGlBphBQ6WbhT1bnevBSnYFZfr2ztJoB6szfHB6g8qiXgaEQuP/eXrK/BjsX+HHXf5wKv+ohplqQgidfdMj46gy8xOAUC0x7mfR1XsMIppAO5S6alceuwd/ZsA8onSr1KXB7HNy287da1htiFk6PWieDh40ZN2o6dAQw+W6jg+v4IQIL/rWQ01Ved8s5cIvHZ1In0FoCgCc4z09vV1s1C92yQ+X3fFosiOpoInei5QlbAeTWSrGPqYaQEH0CpH2LzC5BySJV96jyApSqS9qJSP9V7x8QAgmQCYl8H2dD0rlWZVwfziOXvrpB2w4GngnC7G3NIEywEkxQ/PLXxH2+e0s7UTtcHpsKNwQAAEd42c0mKCh4jMp/rSaAr1TN+R2YDCw1w/PJ5pY3nYw9VSNNHFvWyJ3jKGIMQPpVKaiy8eTZvkBgDBY4tz7+mk7r3JVqgw2+HHI7ovv++K+T3iwKeWYiMsHOU0Iz97hORwuf80v0m7DRCOSzg8bB+hYnMEkUjVVqFQJpe5zp9SnNrnE32x1KUJZpz1tqRk3vXo97pKVmccCAkEb3LDUuBx3Dt8Qrh/uRv30g5FHG++3rwUSWk09v7bRT32F1TqsF1DPMBQZGVtLcK6Xji9tkK0022PaLFAVbIwSrBeozV9zA6cTqlLivxYx/0xbtXLGZeeks35gn9POmDPBHH6DMSnInUGfTuA4FYMSWtlt48OOZxm4kChkwFIiDyEaN9UIZyDRDMx5nzebvDr4LeH/lUwA3ol3RHFMmeqm2GCV0vu5yUp61pfLNnYWdGFepmgzOZrs0IjTAWInNcBQHSCpWOTI6qS1Td914JQLiY4gTETjHbCvTYlWPr7VdgK8KkklZeVwErT5mCpVEEphhej/PJUirZCgRfrLtn6Tsf729eHZqcDCEz+b5yjIyvmfLk52UjO33fYuCTz
Q2YCcj9v5kv5Qx/+qXIr1XtHEUR/B7x6ccAPWErsxpH8vC/adUcJUpRLJT9w4ROTkx8FkE8n4M8wbmibio1s7wodjM2ZUiJVhyJOWyh/NBq0ZMJegwN4FJ1eAaY3lVlpUxgSK2j2deBzoIMxz3dXh2A8tW/CRrudtMbYT4SYd5J2DVqSUAnrTjFNH9CTsek4EKwFCV71MVewlPHBenl5ztQUT8Ga5Jlb/WPO/TsAedJ64mUk4mz58cUr9LwZ1ssvD+zvh9F6djLvAFKvpRFyGQB5r2lM/d+RArS+Aj4gGd9vBUCgWNBpowLIjGNynp/GuJXwPIk2BCcS/ewIWbjSctRPowJRANHxibbClu5TR67o2jy0nAq0d7U0ntv1hnzfvaBPst6DTdn9hObxrlnwmT7wN4SAhafpfNztRFGr+EVPFHLmGtJjokOHvgjkW3n2h/rsIB1LdeTdHkuQcdwsx9iXomlVd45CVXcLbhb90Woku117JQ/rTd1avr6limB70LWO0JYUbUbAJjhQBaaUkDvzOxh6zu8RICRDOUQRcjlfT3NF9jWGwnpoJoCsN0rvXXE6JR8zUagSIbaYC3OOOgsAYmP4zdYEPJxbab8LD9Vp261kSLtZO9BQMJdTBAnzDZYgRl6GtRv17JXgyugZOOF0UwsCWgvBMaWTZ+YyQ9d86uDN00dCiFyb4nxNdTkDmdlwJYCMMeOTxqQYlMnrtUwMd0HUms1oqAAiG5tanAnCvkf6uzoGXKydF6KsLHktFyzWZHh0OG3enb6/tBKtezRrUqM5YbCsdG6j8FpoaBh61EI2ywN+lGv9qRjn9ldx1Oyt2+VEFUK77ZG3SoZ5FWYgdyh0QYBwKpUQNC63kMAnnSwSz2TGsxWfNbkVd2v8OhsVP8QAEPlp5amW46TSeK+MpDpfN1v9XXVYdtiNB7KDRp2Sjm3FUr+gP638/3dM1L8HQD6jqTxXqapwGY0NqwEgiDyCs5+01eU8oH2PBQI4+62qRKKPtyKNRDyKFhzwkVPIMP4hbEcZE62Ye0lfwbf0yZX/4ENCOhqz1c3+5CZbB762asHjxwlMJMg+AEhaWWaiJb/pZD2UJhnzEoePl84ialeGMogQ2qAaLuxkoL0elYkgobjhfJ1jjxRTnt21t+q5heYsjx/p5QNbFXXWbvT79Xq3k1xouScPm+4nWoGMMEBmPTGFTBAGqAMJUlWMmFDwQQCJ1KAD4bgDu9V0J0qg1JrzJLwyQbq2AEg1XVPJxTaKAYiFG/q+tZ6rUBjnust51S4VEUP1vS4Sv+FfpTOLJ6WNCNe2OU/G/VazN477T0MBgiFGHwQQRt7p8654gGJEI2IxAtF4MUWWKBaU1M1Bh7fTlphI6G4S6+siKb2761G+PtY+FM4xbw8MfYeSq3Yh0L5Sn2L7hP4dbSueEQLFfuwVZfZDAGd4x4Kb9cVGm36mG+FyybkHTAXAO5JtEEO/GHo6XBPssAvkVomwbm2RL7Q72xpzjhiv/DhtgbxekrhfLX8MIFm1oY+Bq8FZq+q2u7WQ0FlJAcTN20IJUq1W0qG9EbOanD27dMmk2+Zy2ulCaNgdLpe7xH4db0Tp2YaH6AilMgDEhE0JOlgL7Wuh2FhbTDOaWsrckr8sd6P4R08AJlCwQ8e0pi5qAwBRn/zdcTd5etjrcEhFlj0zsIYqKFUtEImdeBxpi08nGM8XMpmAvral6ig5nrarjRawcg0uG51GyBjj7b3o4y1TgMjJBLui0bB0czyxt48WqJw6tAenCQtn9Tx5OydCZ9ZfR4YilyleoiHzBKabq0ca6rqtR+BcLpfTSHrXqsAZDxVBXnSWbkfmwscP548ByAcER318oQqquOlBw+064V+gSjgrScXbOFJ0lIsl8ujJsDeMlUGyU2s5KZ704VLT2D1DoM/qGcTzHF+3YDR65Rgpe/7DPPKuL62M1gesKofDyzvl/7CSktBDu5bpOaVgTZJ2JtNo+4+aVe8+ngEP+aLyTJkNe7Xplngb2YLipQ7ILkn1JUsDLrrtzbu5vMtFnL/7YlP3h+lmCiHyVj3ebS+XZHnW2FobbINvu4xxvyuAxAYgTMzrowSZaLOPABJP7CsRMOoAIggyT2yZ/0maiLsOnvAOIFvKpXc7z8ZF60R/IAAIyZRyUjhJmsh8WPkeDMnyc3/94B58qbSknugVCyUtb4dd4UOJjdI00UkOElelOw1xAZgcA2R4I7RjCNvDnjRK1Aq2j4ka4sw18mOkp9rdbr08XDWvCTnlF0UAaZ0i2EkR5HHZXXaDu5X87y3rsU27iAvaBVcHEN0NAjf/bvSQcDiSoeiSyh3pM2pf30w7OPhwMxovQBbwCFBj9zW3Vx0FrJynZd0sesZrr2ZLWtYZmXbSqWkYA9GI4kH+5HeaEf1qmQLEiFn1NI+qnEGR4B4dWFe11KXULRlMuFQPbgqtVgogLWbcyKVZSJN6DiTYkG+uhYRsiTzy6J4YY6iN4QZYIvA2iSGWRSXGiBCoD2m0IHybjVQgWn4L+G7QkVX4RdtrvmIJgqCV4ynJWJ+XZW/VyRcSi3EDyW4rAILYc5dYltPAUlALMt1mnWSWmiupxO2UfMe+ddlLu3cf4MJvBO5sVoCc/VjNNr4CyJG9fgzY8VdlbLM5vdqueFnJSyHHDNHXHac2Eka2cmBhGYDM1WaaNsj62suTMlQEeXquNGHQV5JL9x5Bfv0DAPINfFR0dlZv1FzDXXGZnmkR0M+q63RMn2E5A04o8bGMu62O8qQGU2wFXV42P6WNHHBv62ujzXxogExuf7EXzBUhb1/tFXZy/e2e6LFTNUjRt/4x68o77zgq8B6ode+zwd5hxcMHjbL7rvgot3pb2SKVKXmWE98WRCg51Kh0adP05MJHAHlOiVzO9rXyKB3wp+PNzCyenYTuxnzxdWtGPY6ur9xNC52cRWMcz3T+ISRdZG/2IYVDPh4ARE9m+pUM5gSAaHCtntb0JrRRCDwzcALE1qRS3+UDgGCITiPt9QozYO5rmy2UCpwqi/8b/Xf2036v+HsI8iljg0OK2oiix0ldwnanEprTFJ6tTNvkTQ3a1jyfhtlntvE+ooyR+tSjjVW3R8BEjqJWrj09hclMHQ/mDXecbrLnw+kGoyGWwtdsZk8WQl6173q9ZLSv6F9zw1BqL46Nd6bSpg2Ja+a9V4Y4v11X6FEpmUhfdmnRJz4e1raWfHSRkDs3X5iUE/0tFC3e6ceVWLv1uzGvN2iv6VOmhf/1tuuUA20k1SbgTnspBWeTlGGFd8hFcaHrI4I8EhptLJJOWQKANDy93ZXbLUtbYEBBTx7kJeI+YLEbmndxABAwaWZAkClY6WCMSEs1nuK2n8Xofa04eo+poRWfLXlthNGNJq1WI5wWcbYixF5krlig8yHyzbM8moypIFXFI2wzB4iglOFvKr0vPTjD2MuR8daPDkqw3zEcSv2Yhed+2B0uKX74wcJsS155/x1PpuS42S14sqM170fvgqayw/sOr5XY9u600yD67h5abucMi/ciU1rlXQJALFpSPMoUQZ7L0WJQkUGNaGPbjad3h71vEoJ/G0BkcPLItZfCw+qNmjtElSueP1Nvy485mw16UGFqerf6P3QjvdUXOBVhtig7PnwkNRIGtg4OIIjPwaHvTIMlEOvB52X14We2VHKIR1eTKGLI4Ia7j+zHru0gNs8ASKUcGLqlh3jip3fUqgcAeZiWEw0Q/DLfKkUS2i0Ev6ACmcSadiMNnN2kqY52YdzxrAj03k2NQxDDj4xvYwogLowHm2W0PfMwodPzPeTJNCKV5tmcPT3Dj6nG4Q3R0udpnGNIPbNxxEZCCWK8B9oJ9M6Xbkgcpi9W7n+6XrtxdgCQBXUg7FWjr8XOin5E3nT1tEhD
dE4jr8dhP3pkzX6DIB9TrVoCGR3NlC3By1X2e9lLZzgKimG/mIyP6TPShU2udloa3hTpYsCjFUhPnxjgB/vtwyFF+F3++nuKkE5G8ZRreXg1Tv795qNwOy++vqWtaJ2RvKWdCH65SkJO1HE5xxCjy+vd6o9bhmNjH5Jvdtd22Ol+PVz0C677JbwwMZCaTnlF0MiZsodFU4AlEZ8WaOaL4qkuTrwmgNDjA62QU79sQ7/Hfu2LJ66Wyt/si9BTWUJ65V32yCMrxTM8U/fRsFkEAEEB0mx6vwLywt5MTtTSmNhBcL9cMfBMYWJiAKJRsri7ZYo+AbVoQlmccCSsdYvcgpVN1TEDlCs905mSSoK817c1TY20cqdaghBAIOA8mItCcTIZ9XVeNsSUsKcDGvY7BrBsf+dJmeZeG7Qo76AXrS7sMivFxOIFT6fXh3l5FkAcPyDiufDUgb0fjmoElBsG7BCFBPxA6ttJh5MCLWsohwdd8NpG4z0toS9CbhmNzlf5FM1mW56RLb9bNBTP/GQxU8CEDvv5uVh472mXbRT8BoB8Kzd/FvjgscH8Pcshx11NmPqLNYkfiw5cQ6QqErSeKTtEy0XJ3zzf/eiFgF/1GVD+sx6NDkeYKMGrlHbhxwtdfeDIkNHj8/ELAnVgyO28kID73Yf2lYCQBwc5VM50CXkpvYRw4pSendGVP33YsbJPYRAufza2nN0gOI7DCG1JT2YLDupO563sdKMq+wW17qCsT+wjYKUtrIqzd1MfRSdYvviMsj444WbSKZJuy5sV9bjQjwuAoPE/dqqjUlKRPw2zDQRboMqIwUyEJIpZer0hRycsXLSJMot5/l2jmYyHOSG9dGOPNceRSEUiTwgWCfToMBaNfm6rKXKI/9ZJc6fcHrZ+KPKnUE1wmhw+F8rDDrigghiJ9nilXyUbkpiM03cEAOJCcYaM0hmhjxiKbof4ARuNXg8fhKpY29tzHVKetH8FYr5uvDd7vu94xO/p85193LPyL7c/BYPmfDYAuVjf6AxperiZLxdnGQad8WNzTNZNI21XpDw4XZ1aCPjRWKY9AYS1Iog5RBImSjo9DnYBJlSXmMnbuV8y1sg3AOLFuXWy0mfHxNXltGMVPv+S9oTDoTw1nzUvBSMacgSvwvS2VSBNEnpbg7O2alAJ7LShtzI7hZmSQsAmFAKU8AmFww//T230j0n8kLQWuu4rKQv8g2VCAJkqgEznBsN8pWAXKjcVHoQJS5DDjgXdarfRrfNLcTRRBt/AinToVFCny9m+CwAJGpmPfI3lRahP9nrKo9pTJ4T7E0bXx3uGsIvTxT010AWA6EWCMRCnIDdXqYbmjDT6bwFxMBBWL61X7eEIsCQ699d5H4afIzS09WVQOLlcEIfVbhl8mCPocDxfxsKMFvbliGb7rYbcC8XPj3toUjmA+Bv/76P2wZOnKus2FzLOkHMk91R7JIKexM6jK53cSMsgllv34k+PcZlv9/BKEEGw+20PcFOC0xySoaWjdWY/i/Xaw5nNXumUz6ITzttn8KHrVs9w2y2TSa9vvV9zrV4GP94nS4YlATCZj740+mKH0a50jmpeIRdtCwKSuW3r7Y7nW72ilDF3XMUzffTld11UZGTSqJUeaFnG03X1+VOatP7sFQg7bS/lWnwg11lPk5oYszbZuPYv1ouZSgbVzXIyA29eOFYGIF3ykiKHiSmDveWTiGbtDuBYPnEA0TY8OlhLnuVojjInRqzt0JusXCXtY3WefTGR2XATW6+0AlEAwRcJHV/eHT+Zd/9npqiFNF1d8IO+wcmsP+7VlP4pP+1Ypzvai9YI+DZ+QfVSZyIgfJiapnFWKlVPJx4oUZgzJt+hh4kJDK50RjK73jEN33qi7+5w+/rmEi67D1OLidfMfp9SZ+xwQ8bMCSOQ8/EU+CGHk5XUdx/vWQ0CfNL/f7BffbU/z3J12bGRl2EGWsT0PYBAOrJKDZhNtk72HIJzQcmCxYl2UwRBLq1y6fkp66GQFT69ZCm9KYDUghqplNV9BAAJdYh5prx8CyCBuqTOJm16EqLfKNOsjR6990YI367oXA8AQfc1GqKO7OswTwvoiWDKBH29OQAECDKjJc8CwnRVY2sFAh84NLxALVxtgBTC650quWsKKUg4Ca1PcadXKvbjKFrtEj10Dft2AhvH+jpK16PbrFbqOkLrNusPjsaZd9obhBwcPP5ztaG483zLdENNTmSScysmVCrokiJrYIGsYRpVna9B6xDcsjCnu1x8WhzjwZdHHv4wkdYjZGLKO9cz8IO+5EB08VrQ8adIaib6MklrWP72aChpWdo6eX76ncGldZ4VQD6ivBRwf72EytRPHozqrncnMisVesNE534ImRQbpNWOHSmTUmIGdLOxxhkQzBtZg4+2Ryj5NfoXRhBqMHpCyRW+gSlpLmdXGPpxjVNMfdDPe6E07OTpuqte9byTiy6WJoPhYn9dEv40v7Yvs1bJJBDn8kks5gX9eulhfP5huD2frdp83nkJ1cnzAH39i0zK9aQASRIV21Doyas/hpxbn1t1dpPkhiMzgXbHTW+YHHaD8vMDsdd18T7PzIYjPqf2v2ImLfpRs8I4arYExRm6oesxfT4ZocyOdLshg3doZn+alTYYDgNFa2psVUSUtlodSCNYuVgTi8PaBYKn/IGcJ55LNWcvAJ1kikLcjgMdaKk7tmRhyhGBFQhRRl4mcfDYRw1x6m6rs7b2R19Kj4rDYnvqAvOXoSCyDnP0h9a8AyWQ90djne4MugSQFoM7wN7ttCmVVtma5XJrj8sApEOrBFrBdqE2FIAdjMRO6HpUVuzKhC/b4yum4TatuGZrYXvmX985EKXedwiD06pab+kjy+kTerO3u0tmrxfy/P27AadeM0kO6S1+PajDGbuLU9hianm4MpLSAmBOAwH4L3t4mCIIxvvCv6bBh94zuGnkthRZSGdQe84CSGq94E3TRwSpZqcfpUct1QOAmP9Cmo3DFlbQY5G5VTPZsQJIuyuisc7UKOm8beTnNdk9xxtaf0zHegrQ+9ucBuaIvhH8jNnCGoGjNQc1y/p9GkE8jskKmYEmsqBKRHoFU8zjJ8nKerEA5OVOQ4JXy8lsr3nz+uiKZ81A8WN30atzk69Nhq0E5dJmWucIveQyGPtPd8/rrvlu5BZv1L/sdHN/AkMLHk/SGlTnZfq8QFQVAET3RT00XhhMdnaGFrfXO+0QcH+p8ZNKogYyAxwqqs536xiOd1q9ja/HYR91OlOw9cWPkP6QQGko9xZPJLOo2yzj6j0Vfj+Y7ZP+czHLHMoUpoYftVqkSdo6uoXvEBxndgdAAb1HUXI5I9ex08wx5UXS10j1kMyOx1OnlfbZw54zAHIL88jXLFyrDAsEZ6ElbEaD1pvekOedDPNfvw7lJzWZnq665AGcziJO0G+uddF131fjkcDgzeo60rf08y25Fy5xvfRMzUf9iOso3+dMFyjZx20cIAAigZdSDy7ciRASAW5Nsstuye4+x+WXbxAk8H1TAHF7R9o6lifCugrR2IeT8kZAN4FqXL5/rFwkvW0UQGAdhABRDo7pFYFjGpO9dZwAL3JQ5jAEQQkyCyueG6MXf9I3OgCIBflsrH2VuB+H8Xn3ByoSoPulq51ubzgzSA7Vfh1NxVm7/VSvFGvHY5LNJSh0ZQOgEc5LskossUQwoKPzDQ22U0sCAxDFilbHAETN1p0kahmNUnQ22n3z0mXDxNpb1KsLyXey0TGW9sBXC06idycy/VIyeXCVsA/e7mH6bVP114Axxsw6mI0I/HDpEHu93cNZ6nTgAdN3kIzzkR+S/Ba/LfAaKO5PzBYTI+Y1hetxuFLs20AZsQ70643RsrTygFWWBh5KbNH1uqt/08J6eQ4u0Ok0I5gf
GDM3lU+lSZ2lbO3i9KsH+zfPqrLhfM3i3bSiHM1Pl91axDDalXCfNaFJUaIfo96QO3YsjUyMtIAK8t8Zu6tLBKOBEjIEvIKblWidrQRN2Pikw3jyu/DSKfNVXtP5ivnqqqnRXeysbKmz/HE1hL/fD0u5J3f313APXE/ck87HuFcrV1v9avjNAbeDw/Vy9jMeHoA1LPiF2PeWFrCvrpcOFxwUjANEV7otkohFAGEw6AVnj/PFK+O7b4/WNJX75SDPXDLqdaNExqJbUaed1jOUJOIIedup+62VfeNEHvgV26Qz9CSUozCh3GY6logrjWj/PQT5XG4eNtUUQAJXr9aVfwvzU3BHwaCTIymrZbi5cTp+toHG6cQ0Xyh390czfTtYx3mPmmRvHnNX19uTE2MIezYe3P0WWlv6eN2JTPrGMXrTsLjzVg6hr18HpXKjLHtzpSn5YY3OXLN3TtdgmiJvXTZdaENbHen3yS/luPHcKgeFYK1SHRy1nyZpkQOxHit3hKOLECXpIeE0t9ub3SDt+SWwbIh4JtVzkeFKQoiSCJdbmEtfLnGt/CglLJcfxOnpKMQEjS/lxuysLjhrDyvXGRLn28pXVJGAVCDKKUoBRE8dIB1pg0ezWCGh035AZJK7rp3c+0NOSFTpq/FTWr9MJtyXKHSmBCGx0eacjkywHw/wwdQausgKwxfO4xxQ7tYQUgNq1jIaOu8h3T4cNufzRsNxD73ngtsqN2QzmCZtrUrGi/mU+KGApx58jYZat0JBOui26EgkmMLRuABIw+j4dVQgSOiqS9nZH1ithb/QaDmASLm2Vn6H8mQYW7TScKY3V3PYvZIpQuwOzCSHcjew5hYKEL0vyHs6M4jwyLKbellavrFXe7Up6S3gxz30zchAhMJ4ieCvKecAGt6XuFZOxyPjCSdWC5s5W/27oS/Uiuw5NkWO8M/aSm9Vf49jg/HLD6KnUAR70yFkrZtM6YFm/kAafPxAqLKfMzx1Xxif4jgQJeJGDpKBbrdLa5vi513SEXTMQK+Rnox7bZyQUGxMcSjTWQksedy+Bn1Y61mBRaJjwRnvYG1huRMP3XrUsZriwrV5WK9OV0YRXwT2sS2rZ43cBsZdwaYvA4czHSDOh2l7drmL+0Swo6w1Rge55mc7KEhV8Aq3IbCnKEFI+1W2y/npQdUMouhCN3i3P/ko7RBc1tjHIdOINwmmbnarXSFjFbLrKop2yg3V9tb1IqYlUoNLT+a2HWBS2OoMxwnNCrYQYY6tyTWkKgLbQaMEpulT4Y+RJ9+dw8N9o3dQfTwH+1ovy4zCA55Tl3Dw2e7YaXGPAGaynY40odGnC1ZwwBmoQTADoR3dORh+pS+tlWiXa3pkC8P0K0YnYOxf3qKOAkhdAWRYGR3GlXJ1ppGYG9n1tRds6d6kWUoJkcisaXE67WYjGSK9ED4qi/Oq8qx1yFMllp/obKxMkV604oOcVo87q5VoW2c8lz2USQIg8uJD7Q1SEstiUGpF+2zkVskj3c763Xr52c1Nyg+aeHPXDrx6ebuZyJFmr+akll0H5fmCh03tYemsdZoCCLznBoiAg7VMC3lwfT5iGCB0zIMIigl2t5TKq2KRCdqmqVYrNmNGKqRhTQRMWW1soh6kI/C140Rov1tZ9BGafBzELxVAcNOKfkE+p8xuVQZdpO9YVhOkKk2rhG08rhWeF+jEUQAgo8s6AuGZHqHsyhb7VY2O/pY62hB3BKp9auSXMHy1BYlax8wzNNwIo3j09KY7zNc0g0nP6kpOPtyDGvA9gLy9+u14S6uFmxH5uQeAsm9HKDszpgBypfciZtm7A/UmJnu6pTUIb/dLEI7IvS3+YspFQlGJA/XCPE7mM1LrSJozxeHCzOEBIMvg0c9YsJ32to5nUJZPA8kRjbrlhzIkGFKX0kNjZjj8Xqb0UH2k3uUvWfs3qrGqTlFyy3e5ZNHmor/0xQIvNwtMc1bgSan9CObjygwZjWI9wkzbSKmX+3Mm958bSCsxfQSZhja2tHoOAAKmiCh9QEFQ75750nqumtWZhIw11TnxLLQ62gTraCE3Zwu0N3P8N8pCL0eLghSk0XEVZAMVObC0o1gcGg/78+v7UFqneaeiUrPluGeqCf13t7QTQG//YgCi9ciF9r06Rua95E3Ri3V8ZBDyxrn8VTYu+DBrISRjSDUOS8TLYyMTHeG8jxbwvcepV5uEcICjFQCIm3g4Ru0ytM/PxU8jHD8HkEJ2EvAcojF4W7XhZ5qAnR7Ttos2y8mDC7iey484WkDtAaE5tWcops2TBqnPB0xB9jpkPfNy0Yc6VcEwWDo9rwV9IcYCb1/VLeLrcdxpXrY1BZDxWHTQi+Hyyr+tajY13wCIHQ/OHVYnTvvWpwmMziZafG7GtWrzpbHBrQO3POqqoVbZpfaBEM/p1HhnBch8RtpgwtgGjNVt+An7HqMQHvQ3PK4bjy6oVUlXGU5GTeg9BpNus6/nrEXS1WmOz+Ps2ZIX1GI813oLqEogAyATdMshfkBIiyauQoYNajhmbOxdoT7RBpZ2ACIAyNh6RlGaYoi+ss5FEgYd0iiLlCwHGISNzNk94Sh6o7ytNVz/tsgQwbgE+vWNthNks9bMPo1DUPHesVto6v00BttemCPNUWyANgaAiLsAXPh069cJToctLACIzj4w8ggpefTZAYAAJDuciVg2JUKMRLCj5YdWxtob3CBqe/fq/Jjb9QFADC5MkhX6DvdbxjL1Rk+3g/WwKAZhqG1W4ITT08GkhheeJdO7+u4dXxuy3yFIuW4MP2QsiiIDYnU6xU4A6AmDMmhmtrQ4qjUBBKhuAKIjKmw2chjSDemwqD6/J677HCQbQWUy1wyAZCZ0jwDywGykn3QtdX0v0xxLbsnoSGXD2bKxVonxkd24U374yVC5UKMxVJbihKznh0kyX1q9NYeuUiwlR2p7Bv8nBRBEULGF1ZVnYjJX9wUoaZOl+R9bYCesxVJ2+nxDChRuiS26JBY+r5fQrWpe3666qx0zJpnbeNgdi7uj0g5VHPT2YbK5OaR5wwqzXT9HcLNTAFnrQXyHrqOdwPe6aZ4tEeBATcnV/hIA5IgZydl3NXlT543G38Lllr99vR/mo/k2SfbormFJ211JW+Bqgiwgr6O2g3Vq2qtSK0TgKBaLhe8BEA2Ufhwlp3dJSaIrOuococ1G0HW0ny57Vuwa5jmjULdGAzlgumEnMhwz9ASEMFTWKOaGAQSRc5nyFFCNKW7eUhElCzfCdTgAcs54lddCIufl09LHSiLp7TZbr18lIkOpSlcbvahVzJyRl2yvId8H10HZm4pkh0m3KwkP4jQgh2SZeK8OWnvoBaN0dQ/9/MESgZgFt2CYzToASAwAmRszH9cngXmP6Jmm/JA8zaqMkYu/77Srhh0t4aZu8FRfT2I9PJPOzsVq1is5u3sS/53jzwqEmwM8WhfyqHWUowSyIedmjBAFSRJWEYIhGHbodtw0AIGOkNaDkfWLoJBQyRa2JTm2zdCCQ6/dDDUIILDt1R78nLaE1n+3n5EZcSoA2UJlCN3C2kxXNId9LUfhCxMsFJ6jGEPPPjYMaWMlsPUCmwwdq5oGp6iaQwWCiJ2E5XijDe/1OhOpUwCpNwggGj2Br7CgbhU0gfy+v1KzpcWx+X0nm7upP8zP82pPuBujBki5GQMzE9lgE47L0QHEEcQA5OJUkiMMqk52soVnVlAd4xBKXrupkG/m5LMyX7NIHTH9ED2DOjQ2WTaF6skSwwGS5JY81kGjg+hIDRrBZnQJ85lV4wMA8YiQzDS99JICiA8P3yHIBwakGaWs4Ydmhrdk9LE6YQNFQQbEWHGcR19IpkFtkgjG2wuk782mgh9Ce1guebKZKbEKwsuV5n71h6hApqQTTqiD6ki/
BgACsew42E7zBZv5ZG/JQd+cTxe8jrdmSrlnN+VyTz0w1Uw8MEDfLLiIdwG4ma9vqdtZlnZ1M4ObMPFg4XCyEZkBiD4uOIVB/nnB2dqpRiAJwsvDpnPuQ3skSvCAIk+dtCnA1eRMAQcaqUzOYBMf0bFFbqk6iIKN2GOibH8Awol1LdRfWEbFSnbhbPgbKdd7ACl8wEV69q5KpRHRaEU3G31rSre+ETqPNBBPTApr52RUFqEDa5qa/cEvj/eBUINwxg6+wTm8pByAoBCzlvE7ABE5sBgDKDn6q8LB23k420jZL8lGCP7knGWLcBn7p3Fl8JiD+GViuB2MuC5HdompuiJy4IdVBMGvsnalL8pe1XJJaypUIAqnU0w8EjhR0FJBj0IaPI5nWZ8QlMby+GylRJc7fLw729EBEkE7ldrwiO3hLfZfe7iU46/diblZH0IeOBlKqdHBQzSBSpCx3tAMQdzZ6XDGrhZYqtnGMLnT6ZgogkZaI7ytxz4OH0mnh1XWPDj1kjhKmfTU7H/1NBEzkcrEvhyCaJvS0ltVJy0nq40yjiMCCAWYOtQRepYN/hlQN51yYAM7VLWwE/1vHalEXQ7N2xyZ1zUWlaKohvtk1NGqgvFrrYkmHkIomP2jACKgueQLrJUx0BkFyO1rYFdawXC23uk9a9HmmvWbTz7s/Mj5htlP0dntai2sc0AQELC3+/SBt0/dfOJnABL+DbO5WM9wpI58KLywAoT1PzIz0L5ZuBXjxnqM7GKRzLsjrRdRU3Jv6eB6e9hW3kUVPD2bUbTHfDzoBV8yAGJuKC/B2vf5vYE1AaTi3SuFoGp/tt7rINi6w0cOC+GbiMdmw+HNgjXunLlQ+gvGAhCjGeFjBrdQWGBhqDFR3zMyEGf0odbGjMhNW8K9hP+brhnuVHvFZnBYxEhpyQdpkeGoWK8Y28UFlWDqzJ8tK14d5C33xTjYGb2QT8mMT3T1iRq3NlYJNjE/k0rA8zfaaUiAwmmcm5beXNiegtAQNoI2BtGacstYFHm8iIPattCPSYYZMiv3iBwlPQaaKgBIxzraPeTVg26ilUi3JcYCpp22lc3RyQJIoVAoFD8HkGpvyAOhDabgM4/+whCn3pk59Sw3ZhaAgAj0Bzb0U9jTwWfDCmXjwuUtEf4UcnmOp+DSGw6JNk+6ZgDkNViQfSWA6CxFaL03dRs7KxkO31ePuBtUx2gE2yVgXaE03K0lLgBVqI3Tv3gK/gZ07NATHKhWK8un1qtAnitovDo1lkE2PczUNISSLj2kw+svCk5TixX7CWfraOh8TQUy2lo7+an1BIbaNitStLnKhq/gij6s1j3Sin3QbghplS4djh/mWNcyZR06yOoP1wLXlQEuABAueKCDtSSNreDJiJm6qwvNqpeQwD1s4oeJ6Xzh5lnqa78EgODUsPbAPSX/Jkp21pGQXGmkvMpfUIaD7CTL6RCtNnHEZR/N7LSlTQXSLlOTOy3GyzLrHrKoesh9QUw8l85DUgDxL5CiRQ6xQoej/Rp/QPxst0C/uqXc87TisAMkAOQWjjKsE9xz4nLkHq03EwafmO4dOEYzCpb2ce2cxMbDKUWpm2XjWhytKZWhD1FJkVYcSJecc8IMZrbeWdgNFedjG5CsjKjFEEOSAi3YhYys48GoH5vjqkJnrOfn95nMmRKEdghpOpLhBHMzs6aMLzBdCM7WHu3sAFJpJhe+WtK60o0P9CtIjngAXTDTDEw/pi/PDCFhZzVHqYC+8IQGPGShqZJ6pPM/AIicc4V9K2KnVr0hPGG1OGcoBp1Q/BUDAC2hj9WKbs5tSS7ebuNimv3xGuqOQKHKzDUeP5YxJeAWxf94qsclaxJ79wbnMRCOdBy3XgYAAZGPbY9dcFg2AAlS9Ss2SGANBmw70jM33N1CJLJuGvsjurULzoDQw5uB7g+RFJdtGTiSwVpdHi+9P56zerigVM+E/9r6QA0Bl5zaYMQEbaqv0MOaQtqkp26mhUHTRAMTMNH3KCvQ1FOqq20lILGD5GnxN142HvZM54E6/WyPlFqLHeCy6Kc/f5yzPouv0v77qngrFITbXRtbIMPt9gYKQsRDC4vy3DDGACisbXyG+QTVcWvS6BH9baYcW3B116b7Ztd0icLXMjNXKAe9FTSJHwBENsSZBT2ZJ6gWQHpMBYwcvKpB2w/P9h78X6dj2pFsRaGFCvbERg9nTzq3ay+x3wKAgCk/UJm5h063aDjUMrBAQ6iOHRWyOgcQxuZgKSFYmyUc/xtDy3pY7FotLOyHXXgNHpgwtZr9d1WhU4qu2+ceCaMrc2RU0xXp5Msvs8dkTHHyyJ6NXO2N+sAtpwMYX42ppwcYNhmKpwxEGDGYuRKm5WxmNRj9CztxRsZrzgABBBwuyIcFQYY7uY/YxSSvA1fU5B+3lG57DQx0J+FaS8sH4td0TmfDb9kB5N6GuhltA4aXa73hNQjkcujbgfGODsYp3O1XrztDU8Oqbbo37rdzADZyQaRjGmpbhPaBPLcI2bgsEaFiB4GDclcW/Pi1WTcvtpdNMi2/91+QDaNcDvryUuB5pBrBdOKeDbB572wdAMQEveOj/5oHOyyiacN+qBFQMKEARjKeNfZUQhhK47elP++YIZxUIk2HMKAVDI3RKAGANGuNDvwyZxOUtMCRCWe4RBA66YOFsFTw1/Mlj7iA2utbRjp+c2fNzFj8liFdQ+eRqoUcR15vrv7h4PV+t60NU41DYHzTXwIp97xOuhGybR7C23auCbEmFutozNZZgOz0omLzM4GL2bs4M2/DKRAeYzCg9bBJJmM7uJO16CvCrG0LOhHN6FOI87YqxAGkUPgUQZSJV600RXZGWVoPXY8Idytp+rpnTWDYQ7myqchsXI4hKk7dwTtJpStQomGP2Vm/a2/TCDCVcCpjfDEG7jyqmTffNcN8DAENMkmXc4PEHiit96Kv4irEfIpJlR7NbDN2/NASdcdoFqOlBnk1pw0cW2+IeqA+cQ+EYM6i5HTpbwIAmXIATWkMvyMUTXKiRyNWuz9apm8gD8EwRX9VJb0aeR+DO2vxQdG9DipF/xkZl70UP0GePY2sNBI7skaHjj3AAB4jWgQQVKTdnunnOi1Mk/WzyDqgLnsQ/tOFuZ3KfUnJikyKMAeAxHDvW8CKaUYAIXeLCGIAgkJTUdcqcPnVFJDlb8UAEHkRSO4+I7+bYwK5qntxpb5dVqsZ+jXy2sEV0c5EMF/ouKZDY2cD3QqZjjRFhWzN4qkbYJuRBGxuHC0hJdyMuqITTwy47q9mppu6QTv/5hKmbxdLagjtLbazMn8FR0je7HtGOh3AoTmzzsBX7DlFwyfZuj0agFjf8uhp5vd7RgrPTewS06QcHYCxmmWOpnN0GgniwHAcazBnl9MLZiROy8LR1oaPltSXrE/yD21fMs49aabmS9AHutFO6V2TKusn9xGAPGcj0RqjLZNIWfqhi2z6D4Ld3HVF3EuUgzKOJm7OY5Egc3Pn1TUxIYy2v2KtwbQKTtSMAcddYe81uwog8n3SMd/E5LIzK0GWsHPQvXXJ6YPhB001Q1VhHF4TAQXV5z201PVrLrAbt8GZz8huZE9wnG19FPSecPeFeZn2nCBI8Sy3fRjH0PiOcxnVPWAqbvch9NlHDMtVmq3DJPMdpkISxsZLgggcONmbhm+vxjWr4Lhtys6wGD9J9aeHTaTX9h2AFB7WNwVIU8lfbYxdWev0lCozhqJrhOwS5icysnlJo2mLadYOFhj2xHWYb2gnPQMg0OJ5TWApqq69Ai9yb0X30TkL18zcMetJdD3IBVQ9zfWwwS2Bs5bcoQvNswQ5LuMzt7LgMwBI8BDa8nam2ndtMUpQN4j4QgGELMm11YB8V/+SphLQN2BIDhNJthMlEQmAjBnnDKbl
in7cGybB7rUflSxDAiBPDp4wt3HfClLcVjRP3GjgGkvxqcF4T31JYJzI6WGbnR0eKggg7uChkrt6cB2EXy/cRs38vae02M6AABKZ0RDtehcmXottHmKtBOZGk/tLWz/WTthAgdR7ZvdJ720BAFloA+t0uRi3xAgvesmFUKfX9jzDVEYtfdTKqkXOlRRZcoaR2mTQEVFhB967KknPZAsQQGjcV6lgit5BxYX00UqlsQSXG51D+UMMDC+vqRk7F2PbvKucnvVglBh0sSTJ4Gb0YkWP1RvzRNkHAJF2tO8eOFFt2OI1AGEHw5M5z3rHHu0jGU8G9wI+6pEczSrYdsu0akqS0QQAQvb1gtM2GJ1PcLWM3ITaerenk7IByFI1A6/xy4OhaJaji/EHRx5Whzx9m5uTkTE9PdikvDiAiEJ7TTc3ne1iHkyWnkWVwa8K3CoW6mQBTsfY7wOAIKwgPdlMeDNqUaICLASnLJYgYcHtTVxSkLg5m4xM7jRm4IEGqagh4xQqkQS6LR3S2YFNShF6Fn4NRgP32y012Hj1Sfg9Y0YCIekOM9RQnbJZBfYErqq1443Ozf49SV7kVwQA2dgTRMrnZrV6aOygZeUAonfQYb/3iYFqY1Rhz11uSe0LRmPUC/EF1uGmTUsNQFqOH5gogjdfCwYETq57nIMQQAqFTxCExweJpe22m9Yyx+qZeDmy1nkEO3D0wpNANgLfQ5mD8hNb12a7dktw68dgE+do3Zrh3GZQ/puT0IEkAk5CLu4kFEScn7lhQVhMBxoGWM6xb3s9iJqB8QEEEIwXrDm1NBPatcWirVdWgVjAKHfw2FPEl2sETGoUsezewn4aIr0G6rlYRTqS1C0AoienmGXa2rt3zAZazCDmX4cq1SoQxEJzBI2BC30NpWem+KUFeJxYuocOvsnXHZhRImbLtPVAKUryqgEIT+Sq1mZ6Bh2zBnA8QOiamiyOdJoTmccva5BgKxQn5lDH1jLUftpBmIcyyQ8QJ+5VfkDYC5jLI5xsyXQ9n0wEAJ4FHi7U9oIiZ2Cvh5S3cEMLfojOZqPJAMvp5rSCVZGORxgnUEmdm2pm3CeEH+X51uGFpj2ueozkADE9kAf+csoQLq1H4fJfG1xQBUvDaDvFADv0sT2xp237gR0Abc5A9FQ0QA+LRMsLS3I0cVfbndFMAoAgmfNgdmcXF45kjrPqmXVIsJlOXEDHFtaUIwFjXyfOsZkRQMwDnvc8fjI8bBvOGjZw6hprj0LnFykTy2bmwZnkySuRbPjBI4B4BFsqc38puYqkubPXbW93w9baLMyAStTLmvbCIVUA+VH6G4Q7jbYuBJDRiGGa6oc10fLXnuZFgixa3DfNFhI3MbvlpgVL43gKVLGbWm3e0dDTYy0pK5trZvARXGhSQoVlugRhkAlJwUvYHwOvyj7MswPuH+5jmJ4fSM85HOxZOHAcx1Qwujp4s0SEHH6SxXHk6Np0AxAYJmnc4I5tc9EtO1cU8iy4QSzNoVJfW/zySHPF4DxFD00EZ8NX84srWfx4KD8wBPktACmJqBIKNCkDzaGOs1gkdBkh1GyOrVFO32m6+S/pILZHeGRiXt/oCZn/xZIqCgfbALkZAGHLGDKSo/U7OG/MAMinVoq7g7YmwGLSk5YMQcCAh5jKSI4s6cj+QBVhlkKY5HEtWfo5gCy83SVXlAQkPJ3Q1yFSe6D9n95Ib8ul9ntAclCy7Jgsg/ncv4HPtlTNo1AwT/hs7zhusRin5cpeMxwfVmunpyQ4QaA0B4CoXYea2xiABM9N0FsNLTrWwgKA2Bgdqroe7ECY2Ie/ioJFShDlQg4IIJF1sXB0mVEkMnMeHkqFAWTSjIWjHHpnViZrLy3hciSvyWS9DcwJyINsDKaH7wuU2kLLum7HdkBSG11mYHbjkA+IPoIkwu4mLQOQapCpoQLR96pNCUVXglpD42oGcidPLpYc8GY5l9l+dgZAeCo8UwCLxhUFb2rez0SCQyoPZtK0S0o2HsdB7qGeMw97Oi4AQHAuxPHmwJfAai94sVI1ZbxfPy8F4yzNJpHwB/KqlTU+VHcT84yiqJcDATOimRqAWGCI3kY+CkShiNbPRqey95tMb6JeB3NyQkLG6orOOs8fAcjTtwASvORshGpSp9URRHorRp0/w8kotz0IzCjQmFm6AAHE7jSrOWaOH+7BM49Nkk+BSLKcIYuWQ2ECSATyD3y1RhPMRKb45ugDI7oouNmgOXHNHCrMVPlyDdLxjBfB1X2X7ihADlD5QKqcYs2NHiSUoVG0gDd3Nh3nBnfcu3cFjYIWbs6vp9r53HS6YIkRh6wpqvcMq/iTmruiMTDDLHrLJB+oJxF6uUjMyw5HDpAuB136kLLwaJqfHPtX1dQ9M4TuBfz4HQApQ7ELwj2mkoYgFviheoMx3JZSJTMGWhYShkISrWBVaGlLjrRCGMiSRbZYepeIG6nzHmgRcvC24IGvsBEPz+HBut5+B0F0R9AEXPlDOlryb25x2ny7wsbWrACd/TF33V+CRyqxniFbATj6gzu7MLvPFRIG0EqYwEV6SUKcjaN076XBiD7XchIS/1eymqj3SlahOQU/3RgkNo75U1dYDs45U7DMjQV0UAogpD/FFuyt/0hHubkYgox4Zqf1kzh41Bgp2u4wpw8AYgQmAoiynBihwWqWWTP0HYI+lZwoc+y1+Ft0z0jDUwsE+boRKpAlp7iUlJp4bePiGZ2ESOxWvEllWuRBgTN5YIT3AVRrCcZYGEVEbUpqSqka7jMEGB+Avc3q1boca+BkAppVU53iJH6gXGlOzxJRfpTwsVG3FZ+3yUo5Na+yEbx9fXtMFQ16QAzajk4MNFhzmjm7qaTbH+1+tL3BKPZup86N4UDuzJ66MOKHkTFw/j7YX7w4o2a/dxqiCWoZBOUqdaRb3cVaQX0/ZhEBRFEdgcYj7odk+6HRbUd2OjCiuF57kj374fpson1+o6Z5NZb7sQEbhHq9Un6IXUNR8mhg/SBhNy5wxoy0aGN07WRMTpsVO/OWg0zXeafp2ck4MS+rGRHEsqJA+DS1Ejur4yh9P8YvOgVFC4J8KUGEutIl97A3Gpu3aJ+xtNoNgLmiTdSl9F/z5dHOOuMp7rwzPBLmFjz9rmFA7tjgjic8AFAmej5fHwGERYPfURQn7q0/hbOT0tG2tiGAieJKYYualO1hzR6JnbQORyNeoaRjv1QagtoagfHwasN2D7n+Fou8cFuJ2PolqEC6dtyse+lRJ5VR8y8erF4f8CMFkG9mIJrVyjNqU49+zEiu6zstBCFCUYBTb8ca6zagmvpIC1swqg4NyYCDKPr45ti6SIJ/q3eOUrLZ1qcg3icENRsi/tCW5jVL2ZSpI5ETJR7BRPX97i5w8eG49YUWrvxb0pODvI6lN7fQpFoCQNZm3LFgcWGaPYQMG4BgStTtAUDAsp6M6as+QJranM+GhjU633XNUfRkNjWPdJ5gcQ7iy2hsrnmqoJWINSY+88kxtw8oBntweep7OEbLAAQp1ASQ0cBsB/1M0GEB0nYeH6fTzRavcZ9mJyPX+SL91uTpKIIJIBp9OGLnDq+c+YHtmbWwsRYlrrWUpMGrwdmkNFJjgB5ZSuAqyr+AM0pfPbSrrfk9bTap7OJus+Vxoz1Jkn5dAUR4V1LuJTOxbGjUO8ndjJsvr7vV9eYZsl52pB1uM9N1/hWKoBOVSZx2s0kAO1t2sawDB6Enfaa9uliFhPgDjz/mEh+0YMiWX5tLLnpkD75H/NAlZfh6OC7zEc2LT944JUoc1/M0LCE4VTZFIamvZFnPkNa3DLFgGKA7gKgnAJEQHo9o0h/kCRgNt7t4WK2Usrmdz9kB+rfpOc9ZACmGHhbUH6PzbmGBu7QAwkYNbxs9WZpElfkmScAP
Wl3AkWAEnrm+w0xN6pYiBxDYuS/Make3yqhHOYOEkKFC7nU7Zrug3YDZODy+G/WP13b2grLE9e7mmnPapV8DS+Kcca9y8kTGHpdmVrpbBStGk0JTT20uzUc7V/BURZ8Z0NG4HbLnETJ41kzISgxMNpRDe53KsRqPK2oOpfzMSTqLtLAes0lzb4mY+KGbgTaRrF9B2Kgh3Z0RMBXGqn5cgHwMIHARLCP+lUFioK5UNM0SHnVNKtC6Q2suWF99ZGbhU1fpQKCzsWnvBGfu1YIA4mGVNHDdBgQxHtJ24wiCuRIN4DhEd0/GIBQJzhIIZLgHcqWbZb19OCG50jba2kIGzzSdJZ8lZp6SJS6Qm8oKBExcXAk6/aGlOqPt4BjZqTpQ6A9NHwxyzISzzohFtv4DGta48jJoQS7TdGp5abyLrEOdmF/J0o5nfMrEuBLRIwYgzDeXWYCXGciKagAg2pwxw2HQK5Bu2wHEEKTTCQlMLD9qahvSpWMtDQ5gtTY2p0UDEARzQPaHr1NuHiaaVrbpCUL5Ppv1yitxdDZhgrd2eybmHjnvbbP2AbNecbE62w3psNCuV1t72/rVFCJceL3Er/FG3rhOFfe6yW6nsW+X/X69OKU5yBogEzg1BI63rJNu6kR1NfkfEWTv3EktlDCnU5c9m1zYUP1Mx23ON9B43DgdInA20BinqjjESPLwecpU1ixAcIvzVj+Hc68Zr+JNPyHJKEg3zjntDizxBXhBhJ9iZKxrhnPd3Evarae5oHPKseyBI9292i1CjqJFyWZScduS56xa/dvcnFTN/gGAlFtz8QhK5rSI80RFLztxS6CDFZu6iQYIKtqwKiOtQCZuCzZ0As/MCvGp2Vu5D+gA/v4tOPrDmprsHxi/z7Rk078zjhZspa+oZFR6uTmUZNOIuLNcUoul1FvZ3QpIT9Yh+iEdgRi94nw0bR9Id1S37/ikO7UaOjP2z1ZrLw65C1EusORLhs5nQBCQGCF228FrQEkqM/jWrwlFnHtg1kUFP922zdhAn27IrFpNY8NTjWtU+DT8JZ2AFH4DQFz2UfI0y6qxIRFlWWu2LK5HJWmkf/XYVkcTawQdz5R98inVZhvNKplMGG/LxsaKKkj2Oj27bhMIqt4bBV7bmc4A5IDG3wmPts/Yr6lXkXUaWU8yeur1fXKD+8Dv8PQ4gFChgR8JLzA2wRVbbeYB5S0syu2tuCDDdUq/QeQN95C/ISPz6QzCGMjw2Aeyr1S0mCaB57VaGoCEU8M2vCIcccIEV2fmPGDFqjZeoTkGBwC6fI8AIOro0WYcuM6N600yupFbr9kZyLlUhi9tQIKa0BQjzgCHoAJpf3JsQ3JIH39YsrppQvSXi4y3hTsRVRZzqhdpyC3sMwwswQVADcWh7p4qSXt+eQ+wTofzhqZZ3pOBBtHNo37/8DVEQb/eM1f+zY0jXpPpcn/P0vK4DzzWo27Bngn5yJqRcDAZLEANQEAHYeNlu3eDJIg/aZxwcF+D7cadRFI6HQd7GQBZB6YmJz+hF6ayYytUACN2ZgpOolc77aaxuqJQn/BGY0t75PI6HjMxd7Ygw2Vw5ffm6cr49OaQzSu0WiJJUvssIMVN3Dv6OaNWL34CIE/PTx8ASLncO96ue3VLBCOEbQiW9Qd0uVnQ6rCDhyyVNs0AIKTFj83jM6J+gLvfgDuPpaXgdwxOJfpMT3pttnWHnimm5zjQPSYAEEGdJJnZhq1dad20th5ZHhLCjlYeXoL252ZhgZ7PgWMH756TAQhLEFL3MC9Xxim3NEsvQ1rImhSdtMfru+TKeulu3sW+hx4xmVF8YMVxZDWyc2/wNU3CYitAAoDYDARtZ3eYY3u4jwYEjEYteNIdk78BkCwD6wFADEGKKf0izYF1F2YZSDYQOk0A6dPTDrphWGHKz0Mdz9QUOtwmlqKuU1mdT8+1+QM2Umym4FuvPWjVgS6H0yDNgRqRwieS/4408j1ayryReu+e33A2H4gQt5K67z/ELECqTl7bwl5yHSyZbeDcWSw4tHlAlPqFwkSBt7gBiN6/+PsqfTUBeEem6JhyzkwoIxdp4GJL7T2pG9zSdkxyZTD+XK5CN88qNcKVfJHVpT4Cw8jepX7KpbCM1wYBhMK7OqdiFGjDv053eyWntHxOxstpGQGmIuL4QFpBPa1kYKPVI46MuBmNw6FPdQh9wib819CDd3dYF97Y6Isn3iUd4mmaZT4x202avU4Z0YY2RLqDXWfD4VTo2bfXr2n58HpLPZup086kMGXx4i0ENaXw8W6ZhUjg2VyccXV0sQJPd/ud+xTs6ZBDajJ5VHv64+zCr7Jx4TCJNqGFdXBVj/GiMCc52NTDhGUn+4MqM6eBhXZJ6q2iHbk3kQEy7lYlmE5oeQAQemOahgdmJyCvQAGll8L4CztLOVzQUXlnCdOXXuk526J6ByChJPkmA9rG7M8a/3ASm6EduvomSIA0YQ12wRaiqjl6xySZYNA2mcWu93Cm+Jiz1onN5gxA9Je12DEzZjB7aElW6juxZIiJeo9KWiVvyXeeeFiBJd1oIHWy9Sr11dKIpCo8XTKqUlNxwIzd8jku7lhwyQIInaqMfAVZ8JY2gHZKlinHYuULMp2teSKYlmcebDLpOYHZsj8be2ta0XttZ40btL0Tck6Nu7nwtXTrCHZO9NntwloOOl0mttYpxpWdv2YJ9iYCSgGk8BmAFItBRBQSyYzFZckydSq3gh82CiB2TIJymL4XE5J61YxAU/omlC7r7UlzggmdkyzFjgfP9RIW4WvuH0aDNBfBDRlqO9L+tu507MeCK6Wf8BE6uxUd3VJhJhRydbOKH9X1bkhPYMXMNC7SAv1Ftw6WiTRWdFGYxeHWHtkBCERz07yZCm+CzgLwQ1tbfXRveVaamp0tcWIBJi4BxA5Da5uuG1zoeEZ+sDlH8LQgUNX7OBzHlISljadmi+Hf7ZYrgdiEhAWUJUv1uqTx8rMkajUY4+cAUtOupUouOkjPEAjRVimzOEL4FM+BuPwqMu3ooYK+aHHi0xs7U62MErJkxIjHF6anroWnVSUcFVoOq2y599tyfXt7dMVm9M7ZbSEwEYDZ9oN5XUYX7FVIKD1Sjv57ADFuJOgydLzZpi4S4BHSZc2Gwbt9alG0JziYpSQ/vXMRsXWr9igu8UIs1ymLk8XGKSTm4A/z8UuH7FeI0UxBduO9rQOene4LqjYK0S40xpqmACJ91gyArLKGIVpxmFWva6LW/KG5ER7qL48tqo8AJFuMZCoQxY/q8qzCTff/XNjkEQ3sHQPXFknIDHBvBTwsJvcYO3q4FhBMdT0MDSC6goGJVb9uEA2rxemk3bQIADT626hGYDck3zIBsd6a0lBdTmYBP4J7/0Xp2he3dD2nMjTzDTd+lScGatzNIe2wX1DHHg1A9jxj0I9jbYkmPHJYB9c0Djbtnlnb2titKBBRttkttzcAsaMNqFvcxWbmnb0ghix93AvlbxSxAEFUkO5ZKYDULOtdPYGqFQeQl48KkHcA8iAdfJdpWUGebblaN/2ZblN9TF8w4jQAGYzsSo8n7LzCNxQxrxZiwEnwnH10TBJWa9et62ungopVhsSyM+rsagPu894VErv90ZvDl1Bw2AENRUhwKTI3ule6ENxTZeiNMqATTaYw+Ji7Y8I0dGG0cUQT2iW5EMG1bmohXtagVZp65BEc2rTnzDzssj1MCKZWbE/ZFvOZ8hSCTGVzWTaphftxrsh6aE4AQQFE9cdomDaHMTbn6LtNM03vaEIAYQBimg8vT6AUAoLgixuYujebaQ9LjW7tuKDXGKGGw0GYplsHq08lknLzlOVCZZeNuCgW5ZGcU51QVK29W6evAmaEq5XJdVIhxUG1wK9hkJFhTN149LvezWwI400PC30N
QbNByp3mjd/vDxmA90wmYCY982h5AwFAQoNBb8YT5a3wgTyYjMWKKXjcpKbEW2dl0WRJ4rVwh3sNYu1vGiLRWcUqb2fowKtALW/M9gjR2jagYP2lOXRMpIQvjT+DVE7YcBISdZW6TukGz6h7hksmS1rVbWmyp/f+Op3PHI+XlViyhgS0b1pYz+8H6g87SbkxWN+Qz7TbuJM6Jh5M34Wi1iwfYyZExGbOAwAx/LBif2SMciRFWV+Vw0Xmxc/clxibrmxA0+mQPSxtAujNrL33EfTrusWSzBvPXfa+iJO3B5MrPVOc3WbqbB1LO7qGksQM+82oREfhu2PGO/N4ohgIommOBDHLYLpnAjTXfvk6VQwvLGJnNmUNwstGMo0ZYxopnrUIpHTG99edYhwZH3Jh0KiuBOynzGxuiwrETHftvKnT8xRAPISynOa7fA4gj/JzM2l+ByBSgRjBXjYdzaLkwFgnU32j/gwjN77Q9goBRGfLqnViBZLMuanKCYAC0KWNeozdS5X3Jhi/7KGLge8eQ6fMvxdNW2II/rxljExPrsq6pxnq7wBEjSwuIERK1MIBTaSpkVdQC8c2KFc9EqqnBZ3bOYRCn24SpeQBPxcNvYGFo3gGQHQ4IoN1tHhnZFZykIwmZUyOemSxKp4wvjTjQk/kRIuX0yVVf0TD0K+IRkHbAasohIDAizZ4DFZqVjl2zQkd90rN1N1289S9JqnbEATPHOSJ7FPhKuN3m+L3iIZhCtdhuCFc0lwD5mJRauipQ/CMqqWxgfjQIFZRPznTlOpN6v2zP72GR/qrJ8i+2SU8p4QJ4smN1UiWk+csvdfXt2yQ6C09YnguoLdAMXRgqodTTl33tgkAQkqv+UyTeR4GV7pBrlaBEsIDJ2sSU80xz5xdLLOmsqkoxqEMi2Oqzkbbt4hXN5IoOl4yKTnTRsWQ8bZNxn3GS/pDaKXp0M4ZM8a6WnmNzqzxnjT4y7zXliwGFhszo6WV12nVq7fLHv/x/FyuVTJ9qiyivAOQcnu6PlzgXQJLbDuXhQCyBfTf7KSR/ph5CsdTH/BRvDEyTSvon7znGHIDaQgqkCmLc7LldfYq7XNoYuXLuzDqgJ+o6FitFYKtCENb3ah3klVL+v+rZ5ZnelTBMOE9gJyOGQA5a42pVuouETpReO8b156tcwKIHJgYkUC51zrlTcHaHDHuxsWZzRd2dy1NdZ1K1cNjtLImlUYfgy+RWAbDYukWY5PIW1jRCEGd7a4fOGEU58Jz6HGrKYBkruw3APLev8QcCR4BpBIUWlW2sdpu3ohUO0xSYaKBFuPIVAOWKTZCGIafqKeUHDIFlcmoqxXVkouUIxIM32lqZZQYejDYHNMyVo4GINrWuJhlVoao7UVHJjlUU7DFJg09ZDm+rdylivQEutOz16ZHN7MI5QAY7h2TqYvwdfYDOXBkNWHHAlMjmi7Qg5tc2DHqct14mSLPnFf8KyNzOE6DHewGx92tH52Og6cc5w9pxzuC8KNtAGLGu60GMcFczis1dy7Ru0U/VCXVAmQsAAjeMRvCGgGk22FV0oFIvWthTpiV83yL4qOPmQu+tTbqpjPfB+Y2yVt4y8ppCUaT3tjJiXMRmGspgKwzAMKEQDekzZhjyyXMyn1BpQXFNaTLelURAt/8b17dUNfr1muIKzWNoA27TZPE9jId0bTBiCGIy1e2wa1ovaSG0g4Ay6VpZNmtMARxzYMR81cmqDww5XJvjnBe8uAl29g0yABkb0PTA13/vTv3dt8M0ZAgUTVKjSJYMqKhyh2JdxkNpPDe0o33AGyIzqEom1bQm71YhO+Terne6kmRXW+sjvte7ekjAClmsOTlpbZhcAUC5BjZ5TNH6s1FC8OijcoEmCGlADL2GspMoi1ygJQqlLw42AwwC2QXgBW+DdP1W4wkOWCgexVSxzAPkb8/oejLDBbt7JiswpTNAIQOumfTex+p8T3QuOz2UID4aTaYLbvhDQ02rckURoKLhIfHhb0idruQW7Ba+lDWVDxzMkMX1IMp0ITCduPOXdYXBXBOcQZOjL3r/TC+K7vxyM/4GIZmOhbVcsa1rEwmrpQNmYDJ3wCQ4jcZhC8kY5k7RNldhmpUFSqZ17mf7Kz3ySgGUZRXGqNW5O2OJoa05JBNHFmN57z0GQ+V134wNWMTy5i3cxpFZwxUh9npkfP0tAHBiaOT+j2px9+k3EfPeQitV7ubt92CulcYDOuImwQImB3D62ARRlGojGkSi67dwKzQ6T/VswwnxHLg12cwc99mICpbMgCZWychsUziIS3yzZx9FhhXMQlivJfo2Q16Y8QU45HVH9psYhBfCyEgBiB6qeBnYzmvbUvSMKYFQaTeJFHLEKRm6T/qhN4mbUI5E5ju9Gg9wNDDMbj10K9b9Egb4sMJ7WLBFluT6cOmjjYpzWHck1HMp143tCUlIqvs4ODw+pX07Psjm04BZA/DD2tAQdd3ub3awdEEQbe7m1t5G8u0FNeMRbupvWGB5fzZDP3K9vw1GwE2urHOAeOZOBeniSrPj3Ho0nGCZ1W2AQh+zYQsf5gPHA4Hc17cAUKs8IEmYIndXesNqAxAEuVA/5jJukKVtuxpX2DAkzo01woeXqhyagUX7TgJUff0yXJLkTWLQZX9LmmMQPiEE8t2qdocMaw/oiU1kl3i275VePOlPR5vue3SkBkAMiefyLxKYidh4ueYTaydNOdPavPyyDMGQrmvlKpuiK/ogz2OckMRZGYGDXx25cGS79GVh0J8efV81YNTgyL3Ei5y6EFTabm8pqYEfqtk/Jht6rVnCWIAYmagGZcMBsKAm2eIQvtM3CJ2YrKSwzM5MkNuWDgsXe0HFSVVLlpB0rljHWw7vNe/dfKixWyZmIaIgeMnB0PaURnroAHbs02FsgBi2OHDi0q1YgVIqgH5vAIpfJBB6D6aFiTmgxUUItio7LRLwxPrZ9k9664D4LAO4bDAKpXDPQYUgS1rem9jPS3d4pA0cXJ4zHnO70S6LLHop8+ERdem63Z3D0wX8aYRPYhtgcX2FWdWQZAEnSHrXyW7835hQixMt+cWmGwBS2xXDSCpGAyNTAj1t9zRmBoogETMJo+AH2oUIjQs+A3ygGBcdR6VIj7x01CBzGb+fDvBeDo2tzyEdkIGBASJaMdMi3Ozt8IwHAASfAVpV9v04oT51Aj6UX5Wg+zvLH4oDQsiEm1YmtYQ7u98YieW/oTRhxpsGhOYmdUsUFQZuV45sQcmzLjIDiBkA4FIrf/bSEbgXXLeFB1MPapycZWAXqzfGJ5uvbYIg/KYY+01n693B5CwrpkYMmqFQpLC3WsXp9Z4sgLx40CnO3s+DezRdaKtDU4yiDxBe9tETpyBzsjJZnCB/5r08gSjALRVCwDfsgIJcGWzFx6U1MlojU4eAITHWxNzH7MtPLKYu7gAuC2HtBEIOS/jYEY4Dck9lki83ARPKjP2ESSkIZMJ1vWJ3J08XUtHjTIakHuwnE7OM3NzNK8i6bxdaBy5M+uUVTiXudtVYtEIc88DCPkE5nRlGZn8jYaeeYYDU9vogRwuTukKzYyPGVVKY4YVyQvRbvYkzVCOV305gav03Kwjxvy88kZjxY+MKcGrU8XTOiMAiLN66bx/Yo6qIQjrjf3R3mOHiwxpan82TlUI40CTEiSLlF9gI6GJix71l0LgBF3Zd2nKBwfnZq7EPgrqL9+vaMCHk6i8x52G594+vI+8K9HkHmAdq1Lad8pKQL4ZgWQBpFD0MNunpyyAZFAJcpCyRhyby2sTEXHYXyyQRCQQo1EqLBzDypz5dvN5anBDUYPpMIypzFM+hyDMH8LZzWj1XtgTQIwKfXCjIosfBeXaxuqvzBI5nggggcGNJ8BDfs7k7ryd19CfS990ujqc5SBy
1ydd7RGRQq26izkmjnMnhuCXJBGNT2m/w4aidJJaXZvscd5nSN/jyB3DzclkFnLkE7U0GplPnB3AqOef4+Wa+wgEvimgxE/NRrOP4ya2ccvlg3UJuVdWX7A9VUUJ0mzTsoC+5xUrQ2puelPxPA1wJir1lpmom6UNc3A56JjQyMYuf8fss1h7RdZ8mMwSWoA6dxNvmVV3wh6eeQvv5boEkbi+/EpsPxhh95rRX4fh+JVijfNDIQHGnZP0U4/1W+rDDcDIpgzerpdM1tPRsvqsa+3OrHiseZqD0dvWMk7g7r9lBpAdIZfU9UxJVTYbfqImjI3WrGNjjz0OWXNpXgfbWTSrghpTqw5YUzO8z1wp2Te5pnSyt9dYLkZvwCoxIv/PhZ4jjytm8gIKDwKIyXUwAzFnHwV+xUMLTlP6z2K5NcvkM1zIIapeVEov3wgLtfxoLNDt4cNq/kQua3JT6jg22qF0sOzWnjBx1kygWUVRJQvRh7ew4DVN5x3YPtCqRLm5NIeeBQozSpdoMmwpb7dZ78tzNcPwB6czNvmobY8vX99eMzeY6/6N7YcBrDFDzR2AN4rtQG5lwwzvbepGEya3uFc8LgKP9pxV+iKImY3waYdVhVGQM1GPqXaMALIOALK2sA94Z2G/ottpEk67fCGorZiD+8+zruwbQ00FqtGhomM6EMcPG19kAaT4+wDyoCV0AAmhZKVSSuqtkorVBDNUt66OBSFCaDA0/73ItPK4xJAsWEvfrRYWS4/c5HGcqnuy1WinROrvYrEKPrU8EdJFaP8tgLgHhPGyVFB80tGqjkopxuJOcQCzn8cEBFJKETJf6MXdh4SRt9sKkwZNz2OSq5OoONdgdAbNwGAZCzNDjdpo9hhMOOEdDGOqlqKKa6I8ypo76Wzs7BLc+iQKW+bLjFP0NO/B4p3GIF71zJmkEwAEug9Pw+ClogykWvOLBpPNMutKSoZgXBtGXnbwEBdmAgjaYoQIJgJywmM0QCrZzTilCZikYH1ssYzL4OK1DFEPIGuqgk3L+tPt9f4Q8aZXQHFDP/gaYkBDRGiQB1/MROIWgICmtdbVSs+PNiR3AGGv4UEo7NSrw9FY++ijmdXMcuGGNzHnFlaBbDCzVNE5a+hgf+OoLweflZvhJKkdldtJ4AkAXlCCSJYwMggO3M49V0eNXejQxaBN3T+4mdOayWc8t0lL2o3YVB1AqAIdMGzSpdwYNy9QbMzgI2qtdJSIUEBbHoPxHvSD8wVdtIxCKlxVeQbXybBZfn56GKA+FZ/HW+Yy7tzGBgCSOXczDys2RrGfygxAzDiR+IFHA6wrzFhHNkJHqATUR+qlpBlqigQGIFOb0BE/dMg+VFpo1FcKgU3xF4kTXNBtnm4Dey9oSy1BMK0rUkcBs5k5Hb0HQpNEak/32xRArHChj6UPxWCkR51Y7PnECyaCG1dq7m4jNBYAFS1eUO9ATa6RV3VhhyQOOx8AQ65gWhJGBjFDUgZmideqY0pqz68DiLasrAQJPljfDyAPPSw2w0rvKVkqN6FtI3YURk10jWU94KI0HfWSkEOggdAC04JvraJKFoEAHs5p8ouvaDQC4FhblGuw0GEv0Ui+EFsdyXG8XoLHySXYnGC0egseR97n0tgucLnkvHC+EjIu+8uDWl13rwRdZNVg6QYwTed6yiJUXSuHyAM+pm0c1pvaaR3SAG5MvqHs8LL7dlKZl2vxcOqYY07Cio3zPPq0Wxt0SvXhxKgT5qxOxhfCoAZdTjZaboZGNzR3pq2xX8WJeoNs7wpN0ogWnhbDj6TxP1KBmJiEnllmzdgyJiQARGEL/7andVjxFQAks8yAAF53SGA43cWi6vL6Lh2UEaHBw+x65oEvAIgdDlPC9pUHA75nIX73tKVpI48PAOSWeqyynQ0jKuwIDh5GzOeYhgMpxMrsGVMGoj1mGkYDhf7L7Tjg529eOKpyTogvtMG3L5IGFe7iwy50s5XkdfSYV9KB5U69WJghA3Q4fGEz5eaJIbIuA9aBKkQah6wHvVOHwzA0G2PHJEtEDyjuqmJTWPUCT6ATZ8NliYYIOXVObKHXzlozJferXukdgowOO7MkN8crtrAWSQCQWVqC4OVgMwnW6pYdRd8SpOuMSFQZGAyO8EsZfvRgDT6MrJTwVhYDzlCrwLzEmseTyTRzPJ+hjGYahdB36V1h5xOLuE8bWAcn4m2gIbBIjqNpwclWy5wFAoAcqRLfGo9i46SRCd0CgvPlIq1HkrnHXanLnLUb5AiOi7LMAIiZLi6ZHqbuFMyJpSVlYLR51AYcNwkgOrHuIya6poE57TADcf9l3+5L3wMg3+TZmhzd1CAKSI+ULI7RcTY1E+C2VSID2sv3GIxH+oS42ukQxLxrMcSb8g+zXZxb7CaDemOlG6y98jDFlTPpjWi/cprvwabo8L/DmycT9xhanA1AroF6pxdWDd7XW+tUuiVfKl0OEPKqkRSyD5J9JfCN4xtO/z3jgPA2hisYW4qKq90hLaip1IbDLdIC+0NPJOCgWTu+iV3WkbEObNYZpiFwF6NTBSEZCMK6o0trEifuuguzvlENvAd0HSuWFm7w8Vhv8AMGINa3lD9VGQLadr3ZsgkLnE+6MFdECWRtuzZ5wOrvq0ot6HytI5Ey/0ke1bU+KYTfH4I4zCzQ5t2hm4WANwBI8NB20tXZvGrhsa0fSGOZbo95tJcwbWaO6Dk1cw5feT6j22CcKFMKezrscpFaAEDdghGFsSOZ0RK4LnAbkpOumi77FBNWAmgakeUP0w50kjQoZ2e5vjYaZbzzLti76MchP1BDpY1RcDB8OQZZm8ffvu7aDTYaB25VgQlVlxQXtrYizttsE6VR3dZt2egowlimtbmd2MR7uTKCPabtqKbWyjc6LcoPHJzybrtQXHJhg81SVpm+Cn53uh0Z8VSPapEx3yde5A/DCAePnJpekNIYHjplj5M3YGQzRN1awJnTH7OhRbH5FtEobIzpivQYrh547oxNN7Y5p6Q8l/S4/6UZFYD2YCGi7u6294zZkwnFneSNAwlzFo2uGDxSY6o9Fswn1t6DMnVAWOGLMzfNfPCVgwxibfJMEx2YnnKeAohh6nRGZzHUHmpg0qGhUYNjCIQhlIKBfynTfXrJjkB+G0AK34zR339Dy3yjZgBei8b9YXejjwO3Trf67Mpgm+nqecgAZDIOs2BzDMF5zAKQ4SSirmFLcz1YmvNeIFLyZTPrGGqwXBDiQTyXc3iwEDznIxCKSY/MGd6QGpxxw/j6NT0FB8uT81670IcNnLGRNWjWJJj36JkOVbSJcSDDU9orAsU1xAavRVcnIw3tLfRxAlRuxZS2k5iqcEiIHu7MxonIeGALa8r4m3SaiCQWqes4jxhmwj9YYjCIspIWGBW/aumEPMhE3wNIevKoAEBqljuOcCrTkqACHpIKw+pHpyr6DzRA2NIh+9iYP9xAqUC2oIrta/DDDS86+1A24HZ53BsB5ORmdQE/OO42JCCAnNFNCP5oHqbho8wwNb+anNgduA1AbJs4oKy1RFM2DAKAODUuIfkU8UPsHvgvBjJZYicAWt6E1rZ54vDEpPaiaNUIOTNMsNOAGDPWY4ObZETmlQJANvZvb/jBy9WdF2Dpk0i9L/dDZ8BZc1cnBW2QIPo82eEIT9tL9zqJlwYgoLbynM7cm1XAD7O2S20YV3r01bOcQMjiJQMgpXi/mI0nNiHnmMgnIBzwQQo19QgohObwbORUsaA1NxtPvqM/PRyUzDmHD12bAMJSYxyE6/yOAz6ceExI67HSJzYrIlpqjY84ORqA3FMen8dAPfgsw9TMhxtpRLYZ5RqAmDaE9hlk7AV18Bwuw3S5nIboxdmMYh3TKpv/MHZOXLEZrknw5CXlWndIY1rR+d5j37Cx
TGN3I4A1AQTLQ/SEOhjWqiQDHQQASNmyXzL7/aOJyXcAyLse1jcAYsYmqWaA89p6nf1xnMkx0+3ysA2Xb/i0kj2EXic7OBwj46VLK0v0/9VsdjE3mhJEoquVhU8tQ6KSUdhoj3UyOY8ByOnoc66DsnUR9HI+kVJ3wvgP7JBAqLi/ZoZnoaXsaROqS7trDBIzzSIGxkL9oqkoIxgCmA06DaWa2rPDlRtonYI8Pb1SbfZreUV588yNkouzIRGWAAJFFCs1N6UYRZENzjXAtmsAMoC7brORJlHWMDa3MQd9MEMBkspLS15tED+8auW0S9+t0IuZtu9NaA8x5tDUQxtk2rFB7kX+GzUUo/DMhv5rkg56Eioz5Y7fvX19e+c5EgbfcLdNL4gqzD0ZMKvtudm8O42nRJYsGj3msnjNkLrdNYuEXzNitzm68zF5+9C8fZfae7JBwCDQmRMf/MBuJBB3B2UfAkcNmzTEJvWm9iFJfddIpSU504xO1itzuNiYVQWGINCcbckZFAbtbm2AAkuVPX3gUWXbFOj1Pp8tpto1xvEbxECIW231eISnXAdG0bJFzaxYWENSCyEzi+MFJxRwPkDY+MqQFT/XysLVZEAzSRGklBw34jIv+93S3WtWllow95ra+0xK9NZ/Uu5nSMh8DK4AQpxg1WS9OFMLoK6CR1vXtYFQhrDrEbRRBBCwBAOAOG5CS8A5nnzXaE2PtHsaXRtkAVR5wIZfCRAgXh9IviLxepPG96zWNr8ym8NjMFqny6EHJrJ9BjNgppik9l9zZ2Gms1ZCYcRGuuUSgh3vzlBWbUxpWTNxANFrxiM7Ox7efMeBE4c+GlS0gwyEzaYMgHzbwPp+AEnHIGqG8lCBQFHoehCaLeke07HMdKbb9dknh5srZNZTDNFprjAeO2XPyuhZFkCSJfT4cWBsmA4tAyD6ZJnejLmgvNCeG2p5j8qa30owEXrmCG4w2wH0KRm4SgB5JcXTQ3u4t7y+BWGRTtT1nGSTHTUklNPQKEpO1+102OVG2iTNCXIlHMLH5gGKPFb1OeT4YOxXGmO0Gezeezy321LjCfhdkdzu157nsD4BhB4AaE102kbA4owc9UdGD2TL+1cVZ2WXUgBRpsVLyeZd5mNTYaaMWS5C2c4aBKMXOMaDeqW/uXs2g9TR7dt2MGZiNSoQbrSL1fGeCgKdgMrBN8dYh8PZa0LLmD6wULxlTHM53MoACJrUW2SIWEr5Ywsr2KPdlP5rEdQMmvNjJrsRpu+AReraKpDE4sUNP+YMHDVrYbOos9MQAr31RKDXSLfhEM0x94Ztwg0sRh/DdPc7q2eYBEySOgRQK5PL7OBreDlSFAX/D3kAdidub0f1NWGc+kUnwa+bYReazx5nzd22D7Dk2vTp/wH7D5jRDARAVpu0Ow/8m2TVrLESPcac4TAEjuxrznfkBzpe4maJs/SnuRTtwiscTRILsoGhjTZc/Ogf2OigYhqNHaz4oZlU2YyvC5FRn5jX9VqCpMO2H9pAmqfbHEsVm9CZW7njx4BiX4ipcMDHBo12WHR8+2rGBa8hE8YpfObKbABi0h0zDTCvPs9VFMXz9mBRH0yQodo0pMP5NM2nPiPmRKfy+6nBG43smWLSd8dIigkWa+iul8tVkJGZiG1C08yJtb8pP8RmYtxN96CEgwnFYFUTjjUDgGDjt5lF6Y8ASCGTMvacgZBSOlahJJ37icVXuSwETF69vqKbG3Hy1YcDplUg1psMOWL4zSGyNraqRd9gyBRbq9LTOThVtJi+4HniySEMarEMkQPTFKDpudjZ9mTEbY8Z3TJHMu2vs4/iKdTmrGQliczYLrvlNpmgmZisY/Vq0cO0zHlXY7UcZABHmxEEKvpgTiA02kxoIoFphMYe1RIz5jPpjTwwGzxzqpnRMNFIu3ZUNN0etB+YjVrBx/kHRt1QE34DIKH+qGTwo5yh1pWQYGp3kItI3dykxpGXKdsVITxyxDOrmrRLwd9oddKIGKuzNI9LtHCX/Xp7dT/ctwdb3LtHvp2J6TdzI7GI1+CO7SE+Jhn3wNfLhSane4aUXx6Ewo8AwlrFmj82amf5QZZ/wA/zKCIbEDZ0XoBk4mEpf8VZDzg5p809qUOa8Mvuj9NG7PQJGjemDdF4TgCBS5grFXU8Tg+fhUlPNKIDTq/mFYfCaLmlT9+RkkKtUPbHGyT7pzEt9unMBpUpRaYd9rEGrp2IIGBFDt9qFQAkQikw9TmJ9uXGjE1b+gGY1CyzG9hfrlJ2jHSY3pCwxAUAZL70r0MaOxJtsNdN09vadj5S0mGGRLlKpCW2rT5tW6k40k4cVKs4spmUQOWtXVrtasvDOaAD2p0AQCiZgv8oJEpTPnijfm8Una1/ZZpjY3qDJg52VUCC9cIijNg6J4DsQkKWAYjrDcyZZpsBEAo0aCc7obWw2V7Sj9V8WmHvPbGUH85wonHaVgzWiEurZqezMOtgTRNaWAYg7uofjfGidJSQ36ybiLjFMEIdgYTkMN/3sfc/fdzB+m0AeXp2Z/f0OwUAgSlW1eKm6NgH6VqDRkzKyEJZiduCFQh1DhPzgXTVA351eplPLSRVPrJAFCyiOlHYzajZpeF3mFh6wOPGAYQDUDYn4f4OLstmd76R0KtlytEWupcHyzg0WyQ92HLISuqOKc9ukA1Q6/v17Xi4Mr1KR/Meqn2PtX7oaZvKjG07NK6lX5leoTqbjc4uMKmw1xuRiwLNMi6igQFkjPAaJYBQq9hnrrkfyXrdthOwAkuXE5BSZshhE5CK+WKGUwHNBjAne35xxoTRMPQCEz9gyRi8sxQicI4x3rDdf5ZbqQUKAcTm/ZNkp/tams8REqWD0UzKmjo7ptMiUa1Q93uXzAX4YAXiSRlGltSop3Pg9hrZ6mIHh0uQAYGnv2OJ6tWLZfLQUVdP90ERzGdVBwHTiTUb5twSN+R5oAmNaG3utigsbACMlr7NseiguUjsXDBB6IH2ilZegCTB0IJT9TUtLaA82VAEbl6+OM7Lc0IA2dvg74yw9zP9ee7JqO8zgi4BROelsGruMtqVO7XuTTDoNaXO3EKoZjMb0pEuhhS0JV2+cA7HZIiE3AXNA2+3/aj8sjvJtDzW2Nj5klF6HvCN4yIAhBW4WRZM3W4UlVFkNk2joSGGEwAoNEN8RddVqxbarGWVdmXIxgJZC1U+xpOW04xfGRMAPnRTP5VF++vX1DjR5mR6R1grA9Yx5ltjBmaeNWD9Tv2E0XsUQA5BMGIWx1uj8SZBQ2n3gDmWTUKEEqX0JPtNOaAxm0H4fbl6yiXXes6esRNJfcHE9gu0jc3T2IyMWRKPUIGQ7dNMT4RNKInLaQWSnYW8fAYgXz4HkGI2oPIlRaPQI6+kinSfhTRUf0Cls5aWSsZJ0+z6DHIJSwFEMXU2895dZCLUKYILCCCTmecCKHdyYacfoxUuCCeMQj1Sv0OZ6MnSSOmhLABCF6HDgaw7nZMEX7TTKeOnBLcT9rquJmZXn3AN+lQh9GPc+lsaTiSP62Z3ue37GuOHo55sokP2YMl01Q223urY4N0ZlVFk1SWs+Y2kSObi2Fh3Ucb41ivy/pBv2hOVWrc37F6o183I/z2CwKGk8n5W5gDy9GLzLgMQbUil19fewkSkDRJHy839mzBsNM5wnR0u0LRGnFoe3jIRwxyYB6fDgN1k3J98PkEPZQBIiB6/2RUyk9Ns8CuDYhVArmdztWMf83xgjqhDkKY7wFn95M7cRK2jOYjYhkD/Upyy+bySNhNbNsNyw4Eq5yPJLJyATAJtJ2oGVRh+jCce52KsGDZrYheXLReOVtQp0nhS/zVweWGOgSH6eg1NtxR2mOIxQORszawDDMHgrjDsUrxjMZPwW1bFVs9kIhNafeC04jkdSzKiMvNd
91ifkZrFPvMc5nBLa58kELMcVa+530hslNhLj/pDrUBWwTQSziHYHt3HzW3nLY0AsRSqCaR6HI16tqngmGg2pahAegYgraZrCdA1dwAZDEwE0+eHyUOzJBADkOnMyMI6Pv8aqBkkVqBtqhbu+pruLXRj5xiY0JrPzGcsXN4ABFduf3DJMxwqaX24QWgWSUKoxDLZJuxlT40rNYVXkcZdjeiBpJXZAD0sq19cer3UsNepaXZnVk8alZN0BWTHE4mGgVUARo+uWq1qzQVsGaEAeXm3nj/vYP02gCA9xooQ63dAqFgqZw+1Fn/YcCcm7ea4INYZ6Bij886I3I/ASauQ20lpid8Z/JUEebEWzskMjYSnwWBoaJl2NEamKtd62MeQwqPUbC1QTgCQowAGA0b01sAEzIgSWVEZDX2vDwByVCOJe8rt1d5K8GZ6zRi9XloCIC0ACIYdeCrQf9YdvdYi53XgAX7kHXqnk9Rn5KUNBlTux2SvY/uJzIC0DR/99Egmz4fuEvVayIeil641MLMI4tP0bwCkXAZ+PL+Usp+RGUjdApLrKYBUQeoFtYcD9iYFjDXTsCP3ELEgjC6cLkXYnxHXmBuuv97Orr1djBZpqJCSbm1mZWLRwK4yBn7AD9CYjqR33XF4POwstsO60ScrTFIACTFBZ2tbBxeulQkfF2ZvviTFBeHjeiDXRGJOkY3+QoOQ+ZwZFGPOZulCETgQ45gnUEYhBwDhANvP6q6a1aG6mXpTush7fOeOv/PYCFxH3u7UsBztdcLduevjaNH0K0TKTZcpdNSD6MnFXCLoC0CDKJerWkIsDcVVOQIzEm0qL6zfhfzOZAEiAP26LhrKPRn14Z+6dNeOJdUeRiaNuCUaTtn5iXY/2DaHQ9pLg5djTntd9F06vUwF0iJvRJ+2rjnQjUauduEUvkuLT4saMB2liii3W3TUkosx9yH98NkH+FVHsPIOplhWu5qlddiVeWahsiEciiS29dataFIjtfVqYyMg9uusbWckE8scVu6AvR5MN4E0DOdPNTsH92ZGL4wk3JWmJpm4tFj5dcghMkcTYArIBCNKB9nDsNRq3BFm2M0jZ+klHVyEP34cQAoZALE/yNBxVWEpBRDmFTI8HQNXWDG1oC7rsgNpHcz+0C1OjNeNVLCZv5SReZ3oyzhh3AUcMUBiNX//LIslTuPm1R51uz+6U42HBdvYS66pAwgEvcdTGJMcaWLDEuTVDsSWcHxjzOGr2r2f9vvTJU0R1a7W1ee8Jl1ActXr27HfkfBuzLPBghnQYwTFonoT6nEQFSmziAEgYTZOEX9kLls4vI4RV2VDEoQ2AYKMjtIzL+RusG63erReY5vKyRSV7JL3w+0RyHUZAAkt0LJyqlIAYfVRM7FHhyRyvAMVoedWVtWuTq7sWsT+8jrvd69MdQooy1FHOqQEg+FuIh6rNtygw/xnyY+iWJTEKkIGWXRWgMgDfA0VotMnrbI4HDOTgtM+BMmeLXvwuHMqpkXFrRYhljdJYntUkSJBWjWtPixckRk9E5t8oiVJUtAI7pfTqQPIlONzdI7GVlcqu39pFihznpOWTtR1jZlpwveWSgTXIz0LLy3517IL93vmrAXnyMVIb0ZssqxKq1oGc3hmZgIDnvpnxlQhjZdVQUQA4Sg9QXDGAplL8vm5G0nPbQrCEGK9GqKwkpbeSH75uTPUTGk9tabVFNmJ1PeNJ2MfZUNHxpxTZRamjSqGoHUQmommbccymKlNQuMc03TkbPN8BsKiPlXw+OxgFGQ2xZN4fVKd0au6472Ze3uYwjG1y5QcBwcD6kaX85lrd8z7kj6aBiAkzJnzl51E9DBCDgGHaMxNnPPRRhk6RkrvOMiEaS08DmUYUVRmqhOcT7TDHxRH6s3ufSvuG4zX4uDNBP3u89oLL2u77Qno1GM4gJQDgGj6C7FD/vv8BwCkGOKNn6wECYYmGaOtEDkSuh3a5yfhw6OLupY71Q9m7/QAsTEI+5CEkxh6OXST0QWwV1jfi9kMJmdNDzJzy4K04fpmZ85FTHk8mPe7HIakXX1Ujz65sbc0oGN26HFvfr7nYCjkE1UfwlJ5IHublLNXzyRKDV3t6GwCE1G0y/jyJhL5YetDAKlW4R4WAIQR4zb+4OW1Oo3ZIHoDsE5jDxPjQBJnzYXUeli9LuM9ahYO1bAGFq9+WoQEhXm202ltSXawQvIYPssKBN85LOJJg+Y5dskbKLAMQKr14TqeSY2XppJrIypjp3632K+rmZdR+neBOofVhlYGwUbXSw247xuv8sSWNNUR57OT9M+ZHiM1gdqrdARhU0LxYu8CotStaOuRHxvana5od26249hHxzaymgb2KTbF2dzP7FMPKpjw9Nv3drvHRvKazhhlOXaivwU3LKGipVRsbUfWJDiGbTjr074WCm8WBtiuLBDXAeRs6ZxwBTtt5WbEJmvCoEpVwR9DAWzgyHntDy3CZWEieadKTtQcDuKXJWX46NbpL5o4MBiALK1IUv2KevoJgAxUt5CxdprPnE06MY+uyN3y5KfoWg3R69PUQW5q91fj3L9Ls5x2x7RHdEZoGIDwTN3qBpX10DJDum61EwBkvLhkm9Ffs+x9uuE4JdzyjPcciqtwlPrHOVp2ezO+pMZ8Y6w8I1nvQgaAVosoQcBmQ19lhjPHyNyOCNUhGI5x7WzKKIAQRAVARhPyjRgEkUBBJjAUpZ5h3ryzGseIynpeNzaBSSwcQBq1WmpPQXXxSwZAjEfFEOPPZuiZQKkPhyAhIh0trLJNXsN4NgCIzltrBBDQWM10T84NXfzQPWvxD8nM4pwrsuzCoU2J0Jdk54rmHh72h24sOYWmH1UAodsJ5yKWsMIxqFx2kuzAYxEV4MX8d+1MKqc0PaCim4Uq5MRkBReehunqje15DaXMAogjiAEIuyoSVXalfvoy1DudQi6zySWA1I1HiRkIRcFpOA7oiezT0pRBD6gRp4ERjopgSbfthpJjWNe7wmwmpWFQ4WZgUZEBkEy+WBZASsy8tgrEik4NoGQ6CE383epdqePmvoaoKvVFs+GKvN2OrvL6ZJ/PV/OQ8ehZM7e6BiIVfUgOmqBwpkP/yS12cRo8mNngySGHA6xtMBQ8mttpdlt4PRExUGkezZ6Qg/NTGmp5sgrmsNu6laGFK5O7arI3vfPiydinr5NJ7LkWtMSbOYBgYDdDvdhlgTl2so0TNmmkDHNc+R+tOkPOEpVPS3OBd4ExKexspa/NvjqYIB4MYFlrHZ2tdjMS4TXidQL/Tu+DmtrXuWs2bdH1dDudGkvMI08ZIUKL9cQsInDmJUFwuVoGxz+mjbosCwAylp7UUKnoi9RyejxyK2rwowZu70hdW4fJFCT9h12OGTZdG/TRe69tAGL4Qacdmkb3PKYQANI33GHGGpRp8iMkryZizcAHM43BzCD56kA+3j74X+HmECmYXkK6F++2HsmsBOwV/V8XZJyFALIt6Xzq+sIkpAjm8cqxgqbMSgS2sayIQF/LbaDMcF3vJprOIxAsYTssjsfBk8+sIbIAMnXK68h0z10a3ppvNzrQBBC/PUrpDMSLB8sw/h0A+QY/3iEIAaQc+uolN2t0tijHp5jStdwiWFGjy8Myjjw6VR86tdcAJDhtKv1CfnGzVJsSVUajYB01nZn/mp32rALByHFthaMFT+8tbR5RVHpp9wYg7HHvOWGnv8A+3VcAItpxP7OrdfX8EAeQTAsLtW5qDo/AtT3TKOSmvPaUhiXHOg1J78EnynM3eMgivaDro+YUQPoDM12IfLrIeZHbTtnZoQn3kI75iOhMTMOM69n8QZSjNhdPA10cP16y7IiyeRU8hRtHr/4jgNCLkYWunmLt6aYJvNk1ym/XnWX8SSxY+uZ4HJTkV3+xz2GQ
jSoPXgI2rQhm7GerIPTzzAc9wbmWT+keCAE51+qWBZCvqEPhUiPliI00yd097lLDEPxbaHdt3R5iyYGvhWaw459YA2bsIh3XBpox+dRS4qcu9xVpZ4dWDIGtycktKpCRORrYCDv28AYTClgy3dK9tZYWfezZ8QtLo+Iwl9M8VmHg+rrnNBDk6y3uNsM9oQc9Nnx8lAae74CVAf2pKFg19t/MPBEWlgIGAJl6XCcT7vTlWJhG3fiqAiD6RKNx4M5ToWmj/0C/6wUB+zT6EzUptA0Dc/IZzSap0zYAMds38q+aQehKjlmXk/iee4x20d5tNAOACGv6/qhgTVPnbma8ezaZsTeidu5hslYHRNqqSzW4s8Qi2MrAtA9Ds5WFF7ME8SHtFlbrYMVA/8YazcJ8CCBj91UxsyR4gOHcSADRlzOEbiknUKfxusMYZFJM2R9YbjY5WQZECLqj2RSeXD9oMjAIxnnsbT+/AxCbg3/O4v20hWXZlP5NXrLA4WVIahhPAPGoQvP1JlOn6U1Xt6TB79PzAwiGXuD6jnSuaEYEkNbRwNnKXJMdgTpBQosb9S4yZWMAEB9f4bN7atLNrsZ8avbW8MK+QrIn6aBG2UkdhmRzy85AXl/vmTb+jb38k6pKztgiZcM6dSW/Zr49HeNhz/JjKZJAbWbNrQ7UFMGkodfPGDdw4xlHIYwNVr90NLRgQT5IZuVf9zCoeqYAecHx4eW9Q4nxKrJDELfk5sCMcjAJsw75ICgvSJOo2im2bdQryM81s6oZrYVB6rPyrO36xQyrgCB3z42kd/LR5eSnPcqFvbUfL0zwYAFifUm9QCDYKTfCLF73r6hxTrptvT4AyPnk9vBvYahJOxCfI2w5QznDndzbV0bfhY++W9rBI1sOj5HZYLILkXiwHgHEoyjYiRggmGNoU1E7AlECITf5iN3LiCIMPeebJdLCiLLMMFwYSlHl5+oP7PLz1JMLSjWa+cmY5BzuWrlFNeD36+u23zJnzZIDSBtR2HpqQV3bH4VDGse3PLdxSmPZdgkDiWJzAQ1koBgMZhLFOEMCrVlD5LQCmbtdIPx63Kxq2FOWjRnNDyCM9nF3f0Q+lqV0O4K028GMre3ViAEITmYNGO6QYkZ7RfVn6AQA0W8tXaAEN0zWtj1NHHPvG8R3bDwX1cIx10YwGFNPiWAXh3V4otF8KTEDSn7eYrrfAQjo3vEUR2TeAm7AAt8O72v3YToj1Zk89ASQyfRB9DGBWZaiB2ZErsZnpHQ8Dd5HjshWe7RMEuQpD0rOrNUoDksB5JnHyG86WO9HIJ+2sMzX34chz1kq72Mbq1xKAaSqKSGtph2Se8r01Kva77qYx7IJ+qkcwu1sByM/rZGbEKVdnkD34zkJNQiZ64usu1jIUQ/ONOTpb/YMmtx5KjE0IiYg3YWS5Gj2mhD3ns0JwzIYJI3hds+K3q5ZHz9l9uh3O7FRIxvoaREfdR+9TnrsYFmDh4FPGAt1MQ3vW6SIz8XZvw331CiUpnwQzJGqGVSbAUAsDcrbSakk6OXl0eTKAOT5QwB5dsbFUwogboqC6TkApIxmXGiMyAFGdoPdm5N07yl4BNvD6y01/IOmk6zT4z6YPBFAiBVH/wvmULKz8BYVymnRuGPXWY+Ih/vXNETkw3XGJrtHdxOng/12bak8O7L1TtSVblbrEBtF7V9sSreYEZCpSZ+n10Pui+w7joO9qc/ZQo++xBOrXKY80U/M2YhmTRT0uZQsMcuslXu+wSCOSu4NRbRzEmwIN6vUEo4zwP3JTb98TCeX4jBq1uzYp8SIpkXA9Tm5bjLCxSaSHFAwDW5KRcjY9OgpgNB4iP78czp/ItjkcrLZv5LwRyTDzGJz6piEaETgqz0GkHjIlj9cLCS3bRYNRuuYFnpdN3hmDBqt3ur2DqNvTPRUZReVBEAyd/swfNLzlT43fFJ6UXygcis1QKBtyYNvATuktNHfuoHrdu1p4wogHpRicU5rk5NqXYjYWTdSC75LW1KAKQCiXmgasY+PAsTtOSLujK4f5BDExkD9ETWHgdYHl94BmzsWSjRIAQROrkCgLnrdDiDe9WsEAElH2SWdfWSIV1aB/IYO/bcAJOPO7PkghiAlezPdkigMwTX00pIAoj+vEgfNx2ZgHIkeQonM6ly+bkCis+MHKhC4+hrZDx+yqpqDqGnsVvAgC27ssPCAH2Z6IonOF5A3GWUIseGZVBwbvOMEp8BxOhr/1+g5BBAdvyOVyr00bt59QdLRlTENOP5Zq/+r830vQ7RqASB4cTgH1JOfWYLw5ej2GK7Wc5wN7G3cY3ob0fq4YWPrls8GmVCL709KRbWahsDY/CqLIGEEkgIIW1hugPZsR48X9xswK0bKfmrMGGmGAqTanA17Me0R9dm8sfeetgauTH26BjOqKwFEyVWHrWrmaBmgtEl1IyGeX8wPIFQgnFYcOM7Und4SYg7Hz5CDs5BdakC+tU5PiGbY7VK/CTUOoVXu3M2S+JBaYLZ1YMwlfDxjTKQlsJLyYQtbZL/bMa4sOgkTTwLzTsUwcmvMkUnJ9GjpIXVLEkQSd2qlEI+aRbfqxujdAMR77rsDAeTmpsMkEl5nnbpeQe1KWuhxxwGk2aC12chDC3nXccLLc/EMMxDWYWwBEEBWG4m5FUnmTmYAIqC7SfrwZQtmsxLQLdCa7GYXV46Mp96lB6LJxPrdkVC9dep/255EoivP2mk3GzAYzUIjTOpUbzS8EK97G98S0Tic66GcGYpvXd8bNkyz6UT7O4tjPQKmxs7ZJNOzhYmx+Z1JHt+smMdNCwFOpUILy+zUQWpOOE63A8CCRO8l9yJzrpxaC8skggwVZd+a/i2C56NBx4R0nZZTknCnTAEg7MNMprBU7fZc58Kyxfr9zgTug59A8gEVab5Ay3N+f9qdAIYEAHl6/jYK/ccB5PlBmlh6YIAST7B9VXEWMGYEhrz47S14ss+bpW+2Axz9wJaQROdR5CGW7AH2swAyNbIaihMPf03cp4+8lU2oRCxTXed8S3OBOLK83likmE5Sd/vDzoCHTPpjWCf39CU6qKHWLYimUwDxbe6MKa58kU2L34KD1r7X5OggAIhAq74WbTy5ZO92cRPQ9k5fjL4HNg2MeoACRJ+dBg00KbfpdB1AapVMNBTrDx+GPz9a8Zu75vNTJvKlFAYfz5npmV7TmudShW/vPStYDrfkz+5eiM5vPo40R9jXbGuZNpZXD/ny4fkJOk9wP+lLd7C+Iswxz2nEE/RY5Pee9sEVIlm4jc3h/jl+HHF5bTwOhxAqwpYL2pGAw8TephuHJO6h7y0pc62N3GoGdym0SdRh0/vKbfYjlhb9Lr02g3k/59LGiOCcCxd4YHe8VtZmoDkDSVZlxt6qgmf3wmOp0kgm/Ar7XbjloTa80lYM9fSFlm6vh7hZH8/FcAci5Fbqraj2OxDuDNzleTiw9FhKCyL4epqTJLXN2Mbkx9pxnAAdhQtFzxqFCzMXz96cegGHljUPRH2QU3WzZz93eAxD7dTg/zLrWOJpGwBirHHqWkw5608Wb0wlKctz1BOm1XE7HsiBu9PXf0pVvcPxOcuBubl30WNqLa1LEF2CAEmQ8lYZO2a9LxL2zddepWjWe2JxN4s1ncLMcgmwM0c8hQdYmcnEmEbz1rfu0wgSXEvttSmAWBvOSa3Ufk7MgoVdmQnMWhnmAL2+e9oH510TDir/2Vht5pWX+hqlbtylF6fuhqojmzb5WwDy5UcB5DmTV4g3q4SzIEZoGTOPJ+UuO659+0/wkUUSbHAJxfkEQIFTN+sUK0rGAVyYPBMyU5jjZZqQTSrrobQXTJUAIGsNgEPjwuJfSPzf2knULNIcQyhSV+sLVhfutQY/JTjYmc3rxQBEiURXRLBzM9U/
N92GW4io7wxtTgYDLdCF0tsf4PjQ7ngiMOPlEQuLlmYXN5kcFFOKFeo8ksNBw2LEuRnv1igIIhs37T6+B5AUXF5KXoAQQMLfMyl6cNXy5ClUIkq6Hyxno9X+/sCGROck45qbOrS7H+7tSrNkI99aJAuxm75BlMM5xdaUwJA4nI9M9VFj19hsrdG9+aQIudpBgr4jVAsd9w5ADiB7b3hyqKFNKewUrEDM8TLN/OJpceIzEu4GUciaRIGiPhzU9ViU0djYluq/YA7iIxildft0XSTdMCZHnbl0YX6wcOPbuaUBO4LoNHcbco5QlaEE4VjOFP20Nn7dbVSCc79vjFpuEcQ6n6vrPqt6EGuZU3EXkSTG5BDVLc5cmsYe1vrylu73PvUSqx9GUMXqRISX0OykJ+N4t1/PJ/Rp7zJ8rt/uDgWgxpsw1/5q/48/9rIhC+8sHvfbsCNlLnOz5cqWeio/4kZYgxRkcVU/sGMSycu/Wk2Go1kiD+Yt9V6joYFRDcwOP4w/6JzLtHIbiRlJbm7Rfh4VBqc0vQmXzAyDQp8hYKggIQG1JErASWxMZmhh0KUaUOCAsmPorDitJfpUPmKK3KTfV3/oQzjXeQrPf9D1qNAuPC7ob2GexmCTo/JoWi1mTQzrXbk1biV7tDT8eMo2oP4tAMnES9mZ1cocF4cwANF1ZO7dyu3N5um0BO0aHYtG5G5x1u+ELFzq6PCgmZE/aUkja+iMbNIkPjsGIDwWxaZ5pc+c536ZBHYNgwvV8ILZsoJ1VmqyvAn22WB60tDbtjDye4E92lz2RCOmURyM1IMJPTxTPOsyKETQzdl36jUmjpPIhAPfoNtUd1519GUZ4Qw7nMv6tr3QLlG/pNUIfiIYl1sbAn8XTv7BN7EWPNGePkKQUmDqZoxq7H5R1Ej/Gq5pLfA/3Rde/5TM905vcja+7iOj5Uphh9tWZTwN3aKKiSy0tDThoCUuHKjn2x9P5hGgnznYBNzUckztk3i/mDHrggHy2nsLx3KX+M0ZGY1EPM8Wtwm82ZBvGR5lA/SliVTh34npByV1wQd7RNoQE1mm3E7pkzBxUwqLMUKMcz+4+tGDaWSkQpvujdDn0sPxKDBFKDSb2iwkZsJ1QlcVeFLR19fm93pG9nxsTkw0m4MSGwThsMnq6SrmoX/brWejLuRaNESqteRn6XdI7hi6RYJp05jRQWNXmuuwObU6YZzwGkgTr6S5fzVv/utuluzk507o/SE/3OaOsmKXTGARJ/9Esouj6V7PGGFklkqtvIxHW3Q1MKYIaTqUf9Rd8ZS6htabndHi5FEBN+VRvL2eb6/ZvEsSO65+mMl0r1juApGXNAMnKW5JflwSswkym7u0HjwCN7ynbbG5ma2RWhvTVhwuxsuFuS8z+12THvRB76F/b5UYve50e1AGGQ1cPGWIEzVWsGMPlRSE1/qCjpJoiPeIM2xxjUcuRCPrpW79obrNPsrf0Gs4M39+iLj/GQDylHVIMQAJMxF8sGylkCkbm2ywMCebNLwOU5eAJGQPucdNlwaMzswa2Zw92OAMzZcQ5e/IuNIzBoVP49APZvLtmhQWsiCN63hgRqkS8dSGYIdQZ49XXzPQZ89gMfs4QisRp36DBFGNwq+hb3pjZ35HEzvdEg9bjHX3wRnFujnSF/567Nvs2cozDM87DXkYmtoG7rp9GIJ/tAJhB8EiByGmaVuwUzCkgmu6yUJoxExjXUunzQLI06cA8pShXDjp4iULIG55VkkNUYAfnXi72t6DsUvWVPd+Da6Hj5bqZ7MOYSLL0UwiKMUwBDkezIMOVF0LJ4e5qVkuH2kdodd2DSIMxsaMauACgOhI5RCMrTiX38B8U1uVe7YcLJTscLAKhFbmScgAJW5MZhN/5s3bawRaCyoQdrgUSqYT8+TwyK+B5TdZLqeTs2HETN+Ovlsro/IeWxXiEwaLH4H8yQV+yBsClZ0SxxgAsjZfYPZP9AWwJBzmrJ6Dr5iTj3TbvybD8aiHKI1Oq5PIpYrVMmNAt5wu96pU2AaFPcyxYwqn483rW3YabWaEr5lkTxlpKL5ctsud2DuKlNS5ea/neSIzhvNNy4RbSr240yLtzav3gHq6NlG/3SDttM4pa0s448OW3Z4CHTUUIJ3oFCIYstURnTl1PpeKf28mSz2n4w8mianqT93rY4dv9jbnpusFnjJYLHgV8GsBlguzyBAMwkFgDgS1rEfTBU3MW8KckRU2+gRvO0v3WcH2zfXLbFpMq84WDWbG2ipN9Zbs8KiNi9UoIy1QjHCAYjPIBqsP0BuCP6w38QcA5MtvA8hTCiClFEBesgBiFQjFCJxb8UdHBdJuc9TRaZsoiJYcTGymWIZuzJG52fBkjq8ZmLpu4NGWGpBLo9DZNLaD2cKi01cMDlnzilFtpdsGE0I1iXuzs21lx2Q19pF9t7GNiMaLJ1OQQPPsJ2stQBhExvMuTVJXS0OQE8TVr5aiq9rCa7+hTpcEEE7RRfunANKmgwMhpNszMS4BxFgkbpZIwns9JW9TjIG6tGb+umgzBQrvU6YEyXjxvzxWIGRePQXuFdpZKYCE/BAlX3FO2R4fnNAceM33tDkAI2y31s0c8BxA4E+HYs8V4hw/nUKQwv5gpib0voS9+sZMavYsQHZBlPOd67igKTqTfZj+hAaQ+eFtjIBlXiNRsIudeGkBFDDdJ8w/ps4NnKKzM6EbEaLxBiZHcAc4S9WL0JgceDYS/zsYuFrU+ligDTOnEyNT1cETTqzegSLDkjsZTb40h8M1KxDr/e3obXL2gC7f7pVbcL1fNn0hmy/WCfhzr3EfDQKO4vqW7TcaWc4s6KdzV7zEO2szvdq3tCQEZrDZtv81Q49LTxr63mv4SNjrLcY+hBaDxO3WBfrDX3fjjrJ65XbXs7i88FJp3FddfZpajXa0XXSErjNc3DzA5/U1o/vFt/bvmbpH8HWyXqmFP2z0aCKSQYubSCWjoFGAWqAfZ5QRWXJMnEisZFykrpQaO89eGCdawGHL7ND7pGuh2Cg7cKLomYug8Wn6NgRgjLRVwNFo5NHWMgJ5FOwH5/PI5Mf6HWhSSDVzaGP43Lz0gB9uPvLYwXr6HD++G0AChpS81HlEkGzqRCCa0mPcAYQxvHxPy9Bmu+MNrRZ7Xj2fq/cHjLuzV4U+YLaUwoV4qnjuSQsxKYbUgyIG1HzeMI+EX9B+ax9MjL6zZ2joinG5rhdiN8Ma8UhIRaohsSLQUAVAqCI5sODQiPWVmTnoX0SxcvdMEdGmd2sOILL/9obQN9VAOzRzEhqUwM+nY8MhjRlskT3BtHMzFqlYNi1E/zB0CGHGpjh3YeBHCJIZjzx/Y1VgJQhrzhfUTI1G1WfnNWlDt6f76xX0AM/feXvNPvoe3GUU3KNbrhNB7LXSjiC7haHcg+GVuQuxm2gAYvNvAxCA/orHOj3VzXWODMXPwiAhJHowiQnE3BVDy3mhlW4FdpMeD5drYzGBy+9hszbH8GPc2DtTxpcZWPrwJJDLoZfQhgIebTvGd2yYZV413s9C+ZEu+/g4dLepF7E0MYxfYg85nXKkH2L9Ymew//+9XdeWWzmSfNpRGXrvvfe8ZB39/58tMiISAEvqGfXMzuqhW6ZKpniJQGa4LaqakIp7VHY9zJHHozcZFq/1KzxYj/3pLXIPz2Wfa9SWaTz6JCN1W4Oe17y7KD5ZBaUUD2jyXLrcqzAyrjPTDJC2XIVv02KQdXTmkmH0Xp67BlkJbW3afeyn/c5wN5/YROPJnLcQVHQ77q4WiH3YW2dAZg8UtnnykJI7FabDMY1qcg4ilmiz4w3UeBdWBVIuzZfDLQZElvlchNRS/ZKq49ZcAs/IbCknjHTQCB5nwo2tl1oNsk86HQekPCxuFedisEV2yFQ18YFK
g8QqlIGT5qdpxlD7dscRJIaeA0AaEUDQRe69QKWYbPhCjcqA/nL0/w5A/vG3ASQiyEfWOuQI4gAiO2Gd92PPV6Tow1VZirEB0U4rk0IKOop+73JvQ21Bt9PuekaazfumWTKxM9XOypumLt7jeVUbORuzmBkyeUpvsJZkgxgAxFqdN2yZxlHFvuedEOZMwxtOvBj7DuLtzNzWgxSnSEndxSyVMzoQ1cMNZ2Hb8D7wQ43ucrm/TEyGUrNsE3I/JBVVRaWhawABHzeB6DNkdn7FGyENfhTnYAuyz88XkHh7+xVBPEv5PXHoET/eMrbrTT5Ci93tTGedehs30P54uxxRM/ss3Gb59AbHbDqLacbXkzv1bt4UhWkNE95JFU5Om5/EqXvMKT3pRzWFcvtEBgRqKdCVqz1fIixsvBzs7nVTRK/wf1wpWIPMdLuld8qu1jsah1EVBGfHNKbajXxhMIpJQ0pSADPgslw3TEym/HCwCB12WdhVR1k1Fn02HCpfo6Mhpe2Fe4mClwhzPvcc6plq1SQEVkWHOg3pSNgwIW5qAHJWaZpg+qB8xWcMjvY0/fBc3p85/b23VjNt3331Zj8ajDn0bE5WaLU54DQvClcx8RIRVdpJH/uIldAaJYr7PVZN+tor6mmj8iIaddkYyYwRMiKP6zPXaX29sPgvyVaP2DTD3+169aKxB6OfLxFBVFhLczGzLTaeOyATpFrCRu4EmujoQdcvBWpzldLOPPEVsxoqjfWrS4qZZfyAm7JpxQgdTxgBIdoiXy5lbte7qmnH7iqzxC/ZhAf5JrjZoGNblRkysov8gGMGJ0eqm/vMDvH3l1vnv5xA/gaAfEOQmPIbOZB3SnYYywulBN2fpH7rDiAdN7Loi8Kpo6NUZuT3KqY8PMLMTGuSKO72PXAQuQddtr/OdENYqKxapYVED6tkgYBkwz2F3THtpV7Qvys5aNiGm56CHyMQ2HLJFc1rl/DzRqN4oYQAJApDeSiaIMiZXPOke2Qg30ZX01E12h3TEv78WQQas123UMLOYLa/FI/7bsx+DXRtgPgJI1jD13+NmtTucXFZrjiA1OnNKHk9VCn5Al/CaBJh9TsAyeUS9mtBVdcP74Pd7fm8r26MsHo4af40kLj6pq7wtzpjXUyf5ksUg+GLd5JzhwW9AT3gVMJluitXNpy8E5RbRjjoTEtHszUX/rwYXl+rqdJGnvlG+iW6hRfRcbpdQexkBzCVmkayqxx0rgJQV+wyC4AcnIuqvTTVR5ORrB5jymAZm9xW+ctAenRE1/TJjXSUMNpuMmk2y4YbDdm5CgafAKKIkakCqtiaPZN5fU2Tmp1vqFc/QJ9w4nh9YBjgmU8hE8sZJeOzcbbsCfT6EWbyEV3NMrC2++P5/hiaq+4yiGLjdL/J7u5F9fdrigF+eprj84W7Ljx7OVPT3u9xdH0FkDvXn9E6dFe/dMZqRKI9W5n5RrXwJDvNH1dmnl35d2QbmachxHLacAtkHBmil4fKuQTzM3P6ZySP/pyNTakET/Ub01jNPU3hZ2yIWiwFIH1aB02JifUMd4esjmSocEedvZAhgUdmIBjOwUG6e3TV6Vb3tjCa+fvYc9mT2msrd5e1or6+qFS8lzRT1r4eGr9wIP/4vwMQdzh/ROjiwpxhbawGYf4AAYTJG0xQUBI9HOtNJXHUVSXCeJ4ut7BqgmUbjkXYsksJEmD6JIy9pJ0LpwEyQb0tBK/vFFT7GhkLVs+Dlzr+BNLRMJKsIe61j1EMqgBG9+dAwAY3+zkL/hNgIAUYitSTPO4mMTVUsWod79YjtfgorsvdmaJXu4wdl4NWfzxb3/W2eJ5WgdVU6gJOlQ4acrUJrGq8i8wXRMEMUidDn8LbfwWQt4T33wDk9XF5cwNhO3QV5SSD1so6cR43ui4TgNwdWVnj5Popn9GAIVe1rx73DiCnQwQQSyq5uLTBkxJ9fWUIbz3UKI3aq2dJ79w5XFrIrpop5Q7JWHhlFVYAvn2zhGppR1OwOcLRc0nN/o7+6bnydCfKkRklAnyodjSUNPRj9xe73sYpL3Eo+aCvJfoD1xN2lWbX5Q0JQX+4bcYAAlpDhmMpX6f0oDD8yA6kQY/BJwzKYwk7U/yIiLgsKYVcsT179XQ8nl9xXrCAY9ObP7Ih4Cu7zz82geTYTQSdEy6G0qjyfESlRJEA5Kb4nziJEkoyCkLWxpTokI2uvsOKn3xXUrOG/ps+8cvRQg7A4jsV9owzh6/AFBsBALnenPvgPvVG7/CJ0ktbUiynCE2fcGy0AFzD7xkF1mNtMTUHouwL0G4EmLTKaCpeMGQSG8eZAIQjy3SMTlnYvIIS06p1Wh6pjSZX0hnKvHMDfqNJzWVHD0sncsq0anPBHc4OfVzPQ89Nv9mEAJramyj1r0Trx6dPA7/HDxwLP/4mgPyKIKkg5AVAHLoIIJ6qWJPWqMUUKMabNJuM3/AgyHrDndQ8BKseRNCVkK2Lk5MLMDMEDXqdGP/UU97gjHOkKWW4LFZCKjL72VNtsOL1CmzFWapdwQGEvlLl+IhEOxyz7fxhs7TOTpYXUmF/1MkWkOfEfQHjb2wnFu6EYYUFAEEmB3N8c7E8r3zF6VvJ4X3dt1y7gQ4ZQ9+aomuUpRWlE5+yg7OTo6Id5odehl8B5O09CSDek0Pk/Zd5NcBHfcHL5s/0d3XH1YPnQShIUei6X2ghccZW6+pNsyiZPaDEAnIq3PWORyXhSj8b02eOLq0mD7Xbqu7ePAWIPFtb15sAZMWkEfAVs8V6d3Cx170osiPIvp03K+XbIYsIMr014zewn1gp0TkpsLi7mKqVRYoO5ifDlKP1wUBUiBGVg+iAHTN1JqqywWb1oFrvdiXTdnBBTJNZgbouxmGsjazEclzMZtrVhkOth1qhacwT9axejNbWMMKmIyeTOL7tzaHpydEPIr5VbPo2p0jUdcZOBHZhGYBrd1HCdLr0cwKHUEKTAaaLKyXvGQq4LIvZo2x/YXi/n/KKaVaVUw4gbJx0TTzKYi63bP/lKdhZS8Az4QcFHPc4vcRe41RHphHkgq5BSfiZQ2/XUvqYO2F5x7I/dUqMFRViVwxk2DhQjDWV2MMz9XSCuVwjcMKoDB6TTXjBB5BIdxqe86VvTImE8Cj+j41ZTWmOEBPWoZEHfuS262sQ1er2Cbvg9JUohiSlaDF2r1i5lAPI+/vvF1gv3/6cRP8dgOShWHnt4adilT7dlKJUPwW21mR7o1SZWU4+cNg/FjQwrdqVumY3jBhoUvEicWCGQQpSOJvMOWWpukoMJ2ye4vBodnVK1qdkGnfKxUKBV2BfFb8Iv6lciHb8s5xyDVrWgxktbiMQ7QAQ5b6rf3tHBRd8014UZ12j4U3sE8gJC657vDtxA/DUTvcrn8jx3/Nsc76HFQJjKI0k8cS4Cm0Ynp6P9LFaNAVFbkO9X78CyFtSYf8TAHn/LNdXj5iji0J45SrZu+165/vzdtJ0BmeMnIKu2r1mKiCma/Arh87ho35un0w4ezBPSmz3UFxE4roddIOoCKmvZQLBC0ttKQHk7ofRIzehFOd1DiBgnTerxSxWR4vxhMpSiSXeUaFs5D4TFDRI8Hu9Xj82SKLSTx4Py89QbgRJEGYvIKicWwmVG1Ec0WJgQ4c+274rRJBmNPOiiIn8FxPL18Lu1gup+LQv1fYUPtho7h2+StQwS71mL5XlKiYAseCxqxN6RVz1ZKWb9gxcUbuURWPikkB64nrzfkgux26szCnSK+ALMx3pLNvwS0ecP9LqM3vx+KHhzaPlqDUEWqv0Xe+kKPfDn/jIhAEp7Rl/vWT1yPJRFbkbrzRu/6J7MEx2C+Q+wqWBpqeJIqgmdG7ADy4WZB7LYEykBmH3dEaDwcw/lb5LjjK2BbMHiyustmK6
2NHgqnwx3ows8h/KStgVfjCgBfsYJoahLaIuKp2iYFmU7XcoS5BfcgBhtwO33pxAXvDjx5/jx+8B5B8//noG+fjem+vziLsa2XAL4TFyzBXdlOKX2YDFKYQAQnaHRXf00tkEQvKnha8CpG3Gttetd70jfzpjw0QuGoAsfPnIPEZLIpqxPB2KHVNyj6xWjdKr/dZFdhvfamHVtXMxrzp81haHdshkWag6pEONd2dL79yorBpoc2PRHUrvbkmf8lRD1RVBqS/jdwxy+Loswxa6a/kkZSXD1LLZs+Tiu5p6HirUXel1+IzRJL+hQV4B5O392yPz3lrGtDlurnEzRMo9rmm3B3VWpz1I7QubJ5Jcl29PxesqJQZWc/oy7WRzZOb4saV1x6MAZOfYIWiEKdg2EIKfUGeYoTZ2luEOaHU6QeiyDZwG1bSIsuPvoE00/os09NUCN4w1lETEiIA+c9fyo2iGXR2wHTFoQlmfXY/8AyRwZOgwrMgmDnalgQUZsH9Ca+0ORf4QrTfV5NJqeaULLo9aYVDGSQDpDSjxciWYrIoW8GsfNXY23RfrfOYtn8sEIgdq2xAMp5QFQ+/7IzLLBYJFQ/mAN/AVuqr7Y5qpcKN0ixqqInuBlTaqDdYJv2GRDxI+2vC3ZlOsnhkFyqUxIQ4jBJub2lyEMWa7OqthwSdiG3Zv3wAkxncCP3zsuV05zghBPEgntnDF0o/NcqbI7xGYVrd+j1VZbiUvSHxJcmqZhuCNWbruYeGvCKM0R77g4vUEABI+AWEUNe6safXjBZkJxLWqbt51iloNa7CgIZcMbr2dAYjyIRhQAQDpOetsLrGSTyB5CyAAJJYO/qcA8s9ZkDxV8Vvv+vu7uwZQGcJQv2pdN2fFY0XpFUcS5RDUTYPGkBu2aXOIgzSpQ/Kn0ZY7grqsBrVL4RVQozJeWanrJvM4UqImElr+GTiOrWTYo0HoScOtlMWgS/nYtcNiH86WyyhFfkMkuaKOlB3cFF0JQLCMsW3Y2rtGwyb+cFGsJ0eQmILy1BuYhGOcv/PKcFitRjaAlEvuHKm69MrlEwEkKuOJPYH+E6mJ1gDk7e2vEeR3+MEGkIW7upzW1JaaDTvhS4GRw86fbYBUd8bYdOIaXegLoIwKIBNN/gYd5Mi9OBZ8Blq/UY+0VTnHkdF1G2ZSrRlquiP4r3deNqFQu6nFUw0RBLu2njw4uDeKsVnHMkF7eaHCwvSJ+/rM49ZGkfOETjbaPdTRgj0Vo/alzFUXZJccZ5dR5FBPIjXRTvkmr5VAEPyKuvTq0h82I4xkNilemohX9ucm/n6kYIpgGZNJyFvWyNxCLoL3gDnGV17NCS5OMVm/AxAlfyrKzdPMH/lGSI9CJmeK5y/pwFRIbKyYjQgF9bI8uSNB/tDvXNwRa50A5ubdkwo0JJjgicNl4xz14Bjmr6L+4wYLz58jSHQkkTRXnw/WZgx9pghQlyEVIksYTuX+frOYyvYzRIIWc8qGA8VChttBh7GvlICSn1KnoKW0K/x+TtHciEnLnsXMoBr5ByGtQIg2lJjQX2pJwys3mtpY9pkSalsSbAFAakGCEwGEYa1OqDCRVSvTZr3ifRvKkXD+3BdYuX34x1/ix98DkL8cQRSVosMIeSY8kLzzlghikoCGirIVbsImpDqVZN6wDV4EAwhHML2/bFiD/6UaAITVyO0eJWsGQHXUwsYtlnzDE8qu5yoCDi8em0ORBLHdwMlroakTmNY3ystewETKOF+oqkzKBwBR5HdIdl4hzUY5sXSs7pWYxpPvRK0pZhqLM9gdL0qFZtkI5vAYEBWu8LfYV/XM7bziHIL1cNhu2L2BGer1qmiPDEBKwxBvNOu3qrpMfLznGJGqXF6LJV8d6gk7wrdqZ5XjhyRVN+/rtX+KmmaDBG0dviAHvb8RumR3S/6ruB9BWKW7/E8nvlkPStBHBC92ziaoWhNBQIrsgdobNiatPJNmBUPwdu8xiqxDGPO9bQBiqssRGlid75InkDHpFkUUKir45mYnEvOeh7RXL7QHlfeq7xH7jEru9xjkhlTstgrSsLcmi4krX9drgLqtes11hy31Olv5b51izG/4gculFhhSZnXlwnABmMiVkR04ikSyA4xZK/rLK6UvPOuA2T3DxGWb3B9Q0OWt34U0hMasPxKC0MiBtdMj85dHDx7HlZg3CErhck2e2Ssj+G+ScJNtiKXPGlWPYaS/Fr7pKtAflpTXN6UI208w69TfOuqBIcmSeI7LNem+Ujq7MM4/kzkFVO6nSoCjmLcovdxzAqHK1uSv2HoMETzD4BoDkGAg6PdFUk1ZoIrXhpQs4gpGSA9gnPggBpe4+Ne4NcRcAUDs3KeY0nb11KfW2DLrAAL+okYOAOigiI+aNWSjMMMDXQggjLRgQqsmmjIAJGuP1YmRlhXxTMhqPP4NAPmf7zT7j29Ikkl3dBjpRgvfgLeFCEAwP5RjzDhy2zyFBe15Ff2LmyrUpn1ElTFdN8/V9W4LbxyM/Ir973n6aerxQUkIGBBVQzIWdTynoWxl7zJzCY/nq2gWRewRlFqgRDbbwxGhVgfGZfAtaCa11TaFf4enM6DMFuY0u/ExJ0W9Y6sg+VvuTqy5ixuEi6+x8nOZA/8zM3JH3+3Pe/DdlnlxYAmHdTmUECzCu0MDu6b7vhd+sRx58/c0Y/x4mUhz2a7GEfw++EGpWi11te+OGljsrq4a/E0whUZxXC0vh6CJ3R48A+J8VAz+1R0ZF9FEARkCMFCNQHcfTJzG7J4Uyq44IZj4NYFsafSYQ1+9oWiXkTTcbrlYCofsBAAyR5x6BiD6KOn1Lc6IVQ525s4Urz4cjFzSrzXEiEY/D5WgqtzkU111onU7QpBEfDZx7bNMQJgNLXHDH1rlSwRM8QQnxfDrE1Wm14yB3fiNZQQfenzWUC5GwyGjCW1AYUSXG6G8BUoAwuF5o7UsWSgByJ3tmdZPcAafLbkSh02fBVL55tPZpHs8jdVaL2KLo82zcJLhdrmmbMKbEn3wPdtghZaNIDApoirr4iW8or0pscWl5LhTCOoNyHVm75sTJUAl1vaopixF6SCs86RxwwgPS6HgDRFsECz6TnGidW6rhTWaFFWojkawHpL3+iKlEFzY89ZxMOvCD6VPQupN5Zb7TtU/NhZrZTssriLDg9WCfJLVCKmRuqbyTy6lYtdn/IYLB3BFNmR8CrYVvKOQZ0OZb4o5UpJddJ6zFsj+8xvd7p8AyP/8CYB8n0VSw2EWg+FVEmpHVXEEq/FkmxagRA89ayvM21xXHqhnMruJnTnT/ES+4dpUrIlaanveG2iqqbeGkm0kfvSd2pwyzsZGk7DaDA/FXD1vFGxNSLMrAX5/iGG+6xUbIw473H9R+Uz/WwCMHfFnbvfi8yuAhE3a5mATCK7Y0FVivn/4A84rktN8efQ5XLJsNfw6rdrlUkXujxK9muCKcPDXbyLei824Vv7WKRjrjPNrRXrNgsuj2u5PFuGBnjQ+3kutQ1g6p9ghzyW6R9rz7u90XhXvt1AAEVZYZwotrydqsnCCID1XnkA0fe6ZeCxNkJhxkwZpmmANn63/jsg5dLmDBXOsVzFsCDsshplBEMm9JceO8HHhjY/QPx8lN6jqZqsgQgfRnMfU9Lk3zZO2YJN5dA6aiwP7qvAubXX76nLrCEBsdcURJHIZSpHw/P2OwQJlhxRlB0F6E13POCUaaQLh5F31cFlvYIMdKhZde06WIVrLk9eHchx+AxBsZ9F05GXPO8+atlNbRzlM6ntEnhSSR9wdIkRpZWqnhxdD3iKrd2JlDsrrWRr85Dbq4slS/sdc716ew7kkGKpChQgBpHAAOakz4eq8PPegGAzsHoaftB6YE4ql+Y0ix/DJVxfrRgARYxfjnCEHDI8i
cyJAxdGiL6U4AQS5m2ETGk4IAsjAEmzDtWDC0i+sPC1wsuNN9zx3gB9Udw8ZwjRkLsFQiRljBTXHCWQYLgItFgJhe4DFS6MWESTVm5ToG69UJMb0EEmwolbkZt7rZkqUrNT9A0DCwYcM+7kjSLnM7qasWC5jS3/8i2+/x49/F0Didfbj3csPMwBxKZaHmwhba/hyVPzrwpbUhgOoQwuDZu39JWZISml08glAWul1VIcotlXabSBNApsICNnnCwlV7BHohAnEsujIPs4YrrneeYWIjf5blWOzUSYchCs0L+x2crCf3dYexhcTkdLmblhhwc6GYMuww8LFx3S+EOYHBCmiRQoDuc/fiRopoh6eC+hHmHD6DZJfUOhWamTRP0v1a8qL+9rYkPr+9gog75+1ulUcf5ZSNcybfqU6u/kVsxg0vQvqZ8qVkFgTb/oLSzm0bMBRc7UGIaNrLxcBCH0fApAUJmKlHYdokYlByUoUoVcDAEJHDaQJO31plRjoDAUluOh1ox5yxAIeclrqL/JdpB0FE9wt6AiySnMUQpErg5VLFPVEgqcRXXrjATM8rUoz6DfUzs20/ZZKpbnKcgBpsr25DxNhvwvxNa+CJjjEMN1QazePAhf6N7XgbagcCZUN4ftNSyR383rfi0PCT7SsAKDT7XtdJQFEOkQ754aQYSWrpY1jO7hkj5e7kw5XlqkdTspGpgFQfIYz0NHB4TsuLy1ADwLTZtDKdlRqz43lxKklB9/TaGONYmidtNkTJIgnzp8OznTAVwT6gy1i5HCYBckN1kUfweUvlCz85EfWFUq8Oh9xa7skAFHQEIQwTM9U2aDmNWhgVjOo6NAEaDXA9VZf4fuYAgcdUVVDFRP5/NFN/aoDFEzi5bAoOwYRDNgrRgAx8S53T9hMlyieUsi2wu6qNecrdChG3Kh6GiKu33VPuacusxZD7u0W0iKA4Pr5Ut30+V8DkD9BkPdv3zIA+Yg7rLJX7VbIqMcuC84aZXZPkR5xAPUs3/oLgCRmSGDLSplmeh3H6oMcecL2mJ0GPQbsj5AluoD0fwQZBUaSlXIrRlx8wP+xhaFMfcdbpMOr8ngxR+4p7SNwHLFbFOsqnI0eJb+CCGwRCALbYFlCuK16OIJEWfoFt/Qr2UYlQoQ3FXX5L76RYOpqcgAxAEGCouFw8+olPoCQVQ0IE16Nz7J3STWWt+uqXanPd62ALh9pdPwoDy/PzCH4zBwqcYvGv2cEkMtJJVsEkPPOqG+UT1xvUitfPFNIiboHEtno0osV0Rt49nZcB4Y14BzlPCBBoDfF0ov8xYxFLx5VM7PsKxZN2NCo4m7bNw3D3iYQHLQFLfkqwCnI3OsJ07fdBjaMPPmIy22o96Zjt/BZzY+LKZGVTCl9S9JbuLvUwkIEkX6f9gAHECkvKULvtFSsV+VR4AjSgEqiXI33xmYbwXeomB14XpYMhoYgbS53e5y9Ryy1gkctgGMfoVUzy1PMshV3CntDoWY45vEiXs+x/LbAzqnQWrVIOy1yCg8+AA4gICJOMa8aRBebOoubVE14Tph85tYNogscuQYg51shy+n1EkPmLHweJIcycGxHDH6RURAQS128RJof42UyvhxODCPnZWgmr+yasRUWeTZ1A7Dq3L1GKoHYLCfMuUAdbgg7rbX6rAPtY4IYdLy4yQYLLT7srMnyXq1oAvgxhJGNrYKq6kJs83iADkizDDJhtQJNaq2SjkpDiWpewkNrNhc4VbED6JK2bRaXXoYRZRcn4VmK9VG/BRC3oKfq2h///wDylgVhZK23CTirsbU9AYjqUcHolBXvVFG/uvMgBJBGvKE15bFpcAOGIaXNsh4BCLNTJ1LPD2n6YqitxS5OtTQf0gg0SqFcwgAACX5JREFUSwBig38gRXa8tZlaC4srnHVoOqYC1CYQ7x+TFoib+MliK2oXuq7Aodu9xGj0E/S/gSU5XHg78xWzaQpP1KwUUcXIYYRXvvtL4tycXwn78oSzZbCaTter2888bvTn16rXqNQ6rVq5u5mGZ6hV/WgXSJwwE/HjsBhNa2WTagQc+mxtFILHrrrkbpTIOLp8k35eQVNaOdsGC2ImuCvZGaj0qvCxF5YKYvpaSUKrpaCBMxTVSo4x1ctsqQKFHYB4u0IQ0QJjBjWV0OYj4hzYYkgABhxDRLgQAEAwkJgMC8FmeHUmEjExhdyWz+EkYDiu0km03J5yhEVwOXzCiA8yrPa2liaXzVISNtuen6yeBfygi8tqH+OGNrEBMaowE1O5juWE9ImGIACQsJZUO7Axe4z60epMrEvXM6rDdkwtyGypQqsVs4AncI2FvwLM6LS8LBYswsPV5nC+ZQBygvOGAHJlzw1teY4kLp8qsLRyjTY3Ts7smVIiINGZSjzeInC/N/mtUgrRqYv2nIv+XPubuLhWSQXYkcJEyu+Cpg9LJ8z2l+goQnPlNc5D/NmjZz088/2wF8OpEeACJxcB6Rg7HPRUcuNH5m0xwfUhSDxDTFUtnEUtVKvb2lsS7VZSwk2ptGZpj0UsKet1NMEVFiEiSNDo9z35ZmIynn6bqU1tl0d5RqpjhcIOS9mhCEJAWtUaV15Gn9QaKaaixLpiPmrYqnr/eSUHECh33Xf88eEpRn+AHz9+jx//eoX1lwCSUer8tVR0C3xIpYn4V+NLUKnEKCeaW6q+1o8JT7U6Q10IIIkaAquuz8IuuOclohNXzMd1lhXCtbEI8HFzJm2WxRANpwvXbs6sMWc0XaK2EpLStZYAqqPaoG/M9id2eoGixd5U2Rkh+GCzZ5odZpQNAWS6pIHEkCdwBeeLypS0EAagcHHADJAUFPokgGRdCM+tCU9Ho16jvZyHEo6nqh2yaFVLmduGrVRxtlbqy/VxnT6sYoEfqW6d8O46jruNxQNJRlKBPbKQVnM4ZumIeJdyrLB3pDkqLajP3uz7FZsS1jtcC2PpLPOt5C7fgcmwr6DerfAEbtxWjq8i40Ywg6AYCS6aNbaNEzY5zdEOiNaNBWr5aBuFRhK9f72wwrKqnyHGidlyQ3UDBg4JLaZkydHjYbgx8GYANAtO9AQN+hFAUGRjDiRwIS32gTJFAV7fVk6AqJ2iDeLbAaTqAGKXIUGK3gx8oAEg0NnVzC1VJ9hQz2lEebebAIQOkQF8Z+Zc7w28FhcsEGqFGLMymmBOs2uMzV2rrb7kOLYhuIYFgjqRs2gNSaQyptyr0x7sxVWYspdDHmkCApugqmeyGeoBO6HkHia9Mzp1Ub8G+ZOFynECIX6ER8N4DgEI23XoGTrt6ee1X71hZ7w/CA6U7IwNFhkUCY3dNRj+ngYgcalmGyxkdTNcUvsC1Zdi4bnSQ2M95a1mx8JNm2Cs8N0wEfoKS1Zvdt2TmwJH1mXOK3lz8FF9cNjcRvYVfGMAMuq3NCAkfa0YD9/8e0V56TOFe2h9U9FRGrZfBhh0aJNrBhZVXZaBx5OjTVkKnKjczVqc/gaA/OMPAORPJ5C3929GtVRbyOBwa6UI75TYpo3db72aSrBYWxExpuRR5MqrbyAGizBcqSl2EbS6isfqqs1QRSHXjLCCcJ+FTbbJIiXVwjGBaTRoawYTF//P2dk5XXhpzGrFfD1IfGUhMBXvQrw781zNwr6g7cyM0HaJsc/D4YiUDPtJyLeWUJ/awRv5A7uli1K4JeXJDZ0NjDWla0QJ2ImYOBU/v7Jx4esZSxi+t+dgKnncVWuV+xSflmb6cMKStH3KHXQaJpbQgt7ACsuIjQM3CiGQdclazxD+evYeKGOCTrRU8ksE9x+832uv+ISqCj1ukCfYh5CfWrHtiUG7CMIeoX2JvbEzVm/YdAFwGUUACYLIQGlhFcmSmNmSSL+EDL9PAJlwAPU4drALMn6reW9KfZ79qE+Co8lzHGR6
HYFswAuj7BotNwV6GrKdCB10DliaKoMYuD2wB7WpIiR/N+CBxhtfAEIflBwB/INB18cJhFFZxoHUNIKY0NT+xUOV2zFdZQQrIUaQGYJOANaGzr44AglyQfsZRxBy6I9saekA8niSUafDR2m1BxZy7dz3uZOo6nZKTZJqrz+fCAn2dJ89cnS3cQAhM7FcEUAo/pZ3ysaV856ilP1ZrL8lQ55VA5rw46i9qocPMDHhBMH9FbTKDRrJDeKb96YFPFJhuTYdiG8T2PkYjoOBDQZaMIVXrW4BGJ1mi4NrjwWrqJodjFSSytRwZmoriAY9jrSPRgDhbEIAafCBatR5mw63DB7zWtyUs5JZSW7hnKvGbY7hjS0TyqYw4gSCE7Rcdb1SUxGKVZrOs+KNVwTx2Pb/KoD8iiC/mNT4a+/RC41k3nLSHQtAaGDBV4ctd+orKmmw4qyitx33Np8imZTtK7YIja5tGYBBpaKkEI0J6K4emBzSPFx9+Q1Jd6FlxM4clcFgAAELojII9qtvOdBigUIL4kLR/1sNvmb3mBFAYH62ZRWeSXiiJwi1O+7xZJpy9eS2D/CJtwtXsSe5Y4t7SppmVKq9Hb6+YgXPM4cAJkSI7JbCPi2zYrrqo5CFAzDxSPUMX5Zb5Cl1KXubjq8iWoTVk2VXwJv6F/csXAyXw/l4aoNDWGJh13z0CETcT9nQhchb2vhWGt+gDFoj7nSjeYMs+tJnPSzvyVdg8AeAzKh+DECBlh7Yz9m1GkwXeDFxdQySlzHqX1AlhiyrHocKjiBjzhjqgVPMISGGPj0m7fa4n5KCCsMIlwZRBJNJKpvKBq3Vmgw56TGAWnmitMo2tN/2Yq4KM4tYA0YA4UI3kLb2kOMPBs1igv4Oqw3Cbw8xF2j0bt/bDHlt4r/V1FmklDCC8Jk2BaIByEkuP8hvrbxmvUVcwj1FiCW+PLnJY4G9sXaIUQ7/3cncA3vFGUsqlHbSDKozHjLuo6S9J1w9rraYggqLAAJ9/PZ4cXcf6Q6qwE8Q3gZ2wiy5gLwduXtssnRrOSKC00OyJRvEYg3YFQHkuEez7mqPVStbgKxld01tB8QemHxD97qZDchQhRfMdlgEEOsJg0cUuw/tpHQjbcXYzAFzEnnQsKgceghdVsb2UvVbjXSBKKlzpxaPQx56JbcLfxJGKhxgBSFU1QQhvrvtJLQqRxkSs7RqKq79/Mj7ZCOQ0BT2HwPI/wJwLMrosAhXOgAAAABJRU5ErkJggg==
"""
# head
ART["head"] = """\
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
"""
# rail
ART["rail"] = """\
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
"""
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
        """最近最常用的类别。刚开始用，就看以前的账"""
        ask = lambda more: [r[0] for r in self.db.execute(f"SELECT cat, count(*) FROM (SELECT cat FROM records WHERE status='ok' AND type=? {more} ORDER BY date DESC, id DESC LIMIT 200) GROUP BY cat ORDER BY 2 DESC", (typ,))]
        have, out = set(self.cats(typ)) - {MOVE}, []
        for more, skip in (("AND src=''", []), ("", USUAL)):
            out += [c for c in ask(more) if c in have and c not in out and c not in skip]
            if len(out) >= 4:
                break
        return out[:n]

    def wrote(self, cat, typ, n=6):
        """这个用途以前写过的字，给她按，不用打。写了月份和日期的不要"""
        rows = self.db.execute("SELECT what FROM records WHERE status='ok' AND type=? AND cat=? AND what<>'' GROUP BY what ORDER BY count(*) DESC, max(date) DESC LIMIT 60", (typ, cat))
        return [r[0] for r in rows if len(r[0]) <= 18 and r[0] != cat and not re.search(r"\d|月|某", r[0])][:n]

    def who(self, typ, cat="", n=5):
        """以前写过的名字：同一个用途的在前面，再来是最近的"""
        return [r[0] for r in self.db.execute("SELECT party FROM records WHERE status='ok' AND type=? AND party<>'' GROUP BY party ORDER BY sum(cat=?) DESC, max(date) DESC, max(id) DESC LIMIT ?", (typ, cat, n))]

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
            self.p = subprocess.Popen([py_exe(), "-X", "utf8", os.path.abspath(__file__), "--work", self.kind], stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, **low)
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
    "date": ("哪一天", "写付钱或收钱的那一天，通常就是收据上印的日期，不是今天。\n不用打字：按「日历」，按那一天就好。只写 22/12 也可以。\n收据没有日期，就问买的人是哪一天付的。"),
    "amount": ("多少钱", "写最后真正付的钱，在「Total」「Jumlah」「总计」旁边。\n不要写「Cash」或「Tunai」，那是给了多少现金。\n不要写「Change」或「Baki」，那是找回的钱。\n转账的图，就写最大的那个 RM 数目。"),
    "party": ("付给谁", "写店名，或收钱的人，例如「新发五金」「陈牧师」「TNB」。\n收据最上面通常就是店名。可以不写；要做付款单的话，就要写。"),
    "party_in": ("从谁收到", "写是谁给的。不想写名字，可以写「无名氏」，或者留空。"),
    "what": ("写清楚", "写买了什么、为什么买，让别人一看就懂。\n例如「圣诞节装饰」「十二月份 Birthday Cake」「换厕所的灯」。\n以前写过的字，下面会出现，按一下就填好。\n报告里会照你写的字印出来，不必把收据上每一样都写。"),
    "cat": ("做什么用的", "想一想：这笔钱是为了什么事？看用途，不是看买了什么东西。\n按下去，先选一大类，再选里面的一样。\n例如买蛋糕：庆祝生日，选「生日蛋糕和礼物」；圣诞晚会吃的，选「圣诞节」。\n不知道的话，在下面告诉我：买了什么，用来做什么。"),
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
    ("怎样给牧师看", "怎样给牧师看|牧师要看账|牧师看不清楚|字太小牧师看不到|怎样给牧师看报告|牧师年纪大看不到", "按「每月报告」，选好月份，再按「给牧师看」。整个月的账会写在一幅大大的卷轴上，字很大，站远一点也看得见。\n可以按「读给我听」，念给牧师听。要纸的话，按「做成 Excel」，第一页字最大，可以打印。", {}, "每月报告"),
    ("放到桌面", "怎样放到桌面|桌面没有图示|怎样打开这个程序|找不到这个程序|每次都要找文件", "按「设置」，再按「放到桌面」。以后在桌面按两下，就会打开。", {}, "设置"),
    ("付款单怎样做", "付款单怎样做|payment voucher 怎样做|voucher 在哪里|要打印付款单", "在首页按「付款单」，写付给谁、多少钱，再按「做好付款单」。格式跟教会原来的一样，大写的数目也会写好。\n已经写进账本的，在「账本」点那一笔，再按「付款单」。", {}, ""),
    ("怎样备份", "怎样备份|电脑坏了怎么办|电脑坏了账会不见吗|资料会不会不见|怎样放进 usb|复制到 u 盘", "把 U 盘插进电脑。按「设置」，再按「复制到 U 盘」，按「现在复制」。每个月做一次。\n程序每天也会在「备份」里自动留一份，不过电脑坏了，就要靠 U 盘。", {}, "设置"),
    ("换电脑", "换电脑怎么办|搬去另一台电脑|新电脑怎样用|在两台电脑用", "1.  在旧电脑按「设置」，再按「复制到 U 盘」。\n2.  在新电脑打开 U 盘里最新的那个文件，把里面的「教会账目」资料夹放进「文档」，把「教会账目.py」放在桌面。\n3.  在新电脑安装 Python 3.14，再打开程序。\n两台电脑的账不会自动合在一起，所以只用一台来写。", {}, ""),
    ("有人送东西给教会", "有人送东西给教会要记吗|捐了一台冷气怎么记|实物奉献怎么写|送礼物给教会", "不是钱，就不用写在账里。\n可以另外写一张清单：谁送的、什么东西、哪一天。", {}, ""),
    ("迟来的收据", "上个月的收据现在才拿来|去年的收据怎么办|迟交的收据|报告已经交了才发现漏记|过期的收据", "上个月的报告还没交：照收据的日期写，再做一次报告。\n报告已经交了：日期写还钱给他的那一天，算在这个月，「备注」写收据上的日期。", {}, ""),
    ("会不会记两次", "会不会记两次|同一张收据读了两次|重复了怎么办|说可能写过了是什么意思", "同一张照片再选一次，程序会自动跳过。\n同一天、同一个数目，程序会提醒「可能写过了」。真的是同一张，就按「删除」；如果是两张不同的收据，再按一次就会存。", {}, ""),
    ("开收据给奉献者", "要不要开收据给奉献者|免税收据怎样开|奉献可以扣税吗|official receipt", "这个程序不会开收据。\n免税收据有政府的规定，要先得到税务局批准。请问总会或审核账目的人。", {}, ""),
    ("怎样点算奉献", "怎样点算奉献|数奉献要注意什么|点奉献要几个人", "最好两个人一起点，两个人都签名。\n按首页的「写奉献」，下面有「帮我数现金」：写每一种钞票有几张，程序会加起来。", {}, ""),
    ("谁看得到这些账", "奉献者的名字会不会给人看到|谁看得到这些账|资料保密吗|可以把 excel 传给别人吗", "账只存在这台电脑里，用得到这台电脑的人都能打开。\nExcel 里的「全部明细」有名字。把 Excel 传给别人之前，请先想一想。", {}, ""),
    ("没有适合的项目", "没有适合的项目怎么办|可以自己加类别吗|加新的项目|项目不够用", "可以自己加。按「设置」，再按「自己加的项目」。写好名称，按「加进去」，最后按「存起来」。\n只用一次的话，选「其他支出」，写清楚就好。", {}, "设置"),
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
        (r"给牧师.{0,4}看|牧师.{0,5}(看不|要看|想看|看得|看到|眼)|太小.{0,8}牧师", "怎样给牧师看"),
        (r"(放|加|做).{0,4}桌面|桌面.{0,6}(图示|图标|没有|找不到)|怎.{0,3}(打开|开).{0,3}(这个)?(程序|软件)|找不到.{0,3}(程序|软件)", "放到桌面"),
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
    """1234.50 → 一千两百三十四块五毛"""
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
<style>§font-face{font-family:Brush;src:url("@/brush.ttf") format("truetype");font-display:swap}*{box-sizing:border-box}
body{margin:0;background:#F7F0DF;color:#2A2320;font:20px/1.5 -apple-system,"PingFang SC","Noto Sans SC","Microsoft YaHei",sans-serif;padding:0 16px;min-height:100vh;min-height:100dvh;display:flex;flex-direction:column}
header{background:#fff;margin:0 -16px;padding:calc(10px + env(safe-area-inset-top)) 16px 10px;border-bottom:3px solid #C9983F;box-shadow:0 3px 0 #fff,0 4.5px 0 #B23A2C;display:flex;align-items:center;gap:12px}header img{height:84px;margin:-8px 0 -8px -14px}
h1,.big,.two{font-family:Brush,"STXingkai","KaiTi","STKaiti",sans-serif;font-weight:400}h1{font-size:38px;margin:0;color:#43305F}
label{position:relative;display:flex;align-items:center;justify-content:center;gap:16px;border-radius:14px;corner-shape:scoop;cursor:pointer;-webkit-tap-highlight-color:transparent}label:after{content:"";position:absolute;inset:4px;border:1px solid;opacity:.45;border-radius:12px;corner-shape:scoop;pointer-events:none}label:active{transform:scale(.98)}label:focus-within{outline:4px solid #B23A2C;outline-offset:3px}input{position:absolute;opacity:0;width:1px;height:1px}
.big{background:#F3B83B;border:2px solid #A8741A;color:#2A2320;font-size:56px;line-height:1.2;min-height:236px;margin-top:22px;flex-direction:column;gap:8px}.big svg{width:92px;height:92px;padding:14px;background:#B23A2C;border-radius:6px}.big small{font:19px/1.4 -apple-system,"PingFang SC","Noto Sans SC","Microsoft YaHei",sans-serif}.two{background:#5B3E86;border:2px solid #C9983F;color:#FFF9EA;font-size:32px;min-height:84px;margin-top:16px}
ul{list-style:none;margin:6px 0 0;padding:0}li{background:#FFFDF6;border:1px solid #D6BF8F;border-radius:10px;corner-shape:scoop;padding:14px;margin-top:10px;display:flex;gap:14px;align-items:center}li img{width:72px;height:72px;object-fit:cover;border-radius:6px;background:#F2E7CF;flex:none}li b{display:block;font-size:21px}li span{color:#655848;font-size:18px}.bad b{color:#A82A1E}.ok b{color:#1F6B45}
p{color:#655848;font-size:18px;margin:16px 2px}footer{margin:auto -16px 0;height:calc(150px + env(safe-area-inset-bottom));background:url("@/hills.png") 38% calc(100% - env(safe-area-inset-bottom))/auto 150px no-repeat}</style></head><body>
<header><img src="@/logo.png" alt="兴起教会"><h1>拍收据</h1></header>
<label class="big"><input type="file" accept="image/*" capture="environment" id="cam"><svg viewBox="0 0 24 24" fill="none" stroke="#FFF6E4" stroke-width="1.8" stroke-linejoin="round"><path d="M3 8h4l1.8-3h6.4L17 8h4v11H3z"/><circle cx="12" cy="13.2" r="3.6"/></svg>拍照<small>拍好会自己传到电脑</small></label>
<label class="two"><input type="file" accept="image/*,application/pdf" multiple id="old">选手机里的图</label>
<p>转账和电子钱包的截图，按「选手机里的图」。一张图只放一张收据，四个角都要拍到。</p><ul id="list" aria-live="polite"></ul><footer></footer>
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

            def out(self, code, body=b"", kind="text/plain; charset=utf-8", keep="no-store"):
                if not isinstance(body, bytes):
                    body = json.dumps(body, ensure_ascii=False).encode("utf-8")
                    kind = "application/json; charset=utf-8"
                self.send_response(code)
                for k, v in (("Content-Type", kind), ("Content-Length", str(len(body))), ("Cache-Control", keep), ("X-Content-Type-Options", "nosniff"), ("Referrer-Policy", "no-referrer")):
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
                    return self.out(200, PHONE_PAGE.replace("@", "/" + me.token).replace("§", "@").encode("utf-8"), "text/html; charset=utf-8")
                if at == "logo.png":
                    return self.out(200, logo_bytes(), "image/png")
                if at == "brush.ttf":
                    return self.out(200, brush_file().read_bytes(), "font/ttf", "max-age=604800")
                if at == "hills.png":
                    return self.out(200, base64.b64decode(ART["hills"]), "image/png", "max-age=604800")
                if at == "m.json":
                    return self.out(200, {"name": "教会账目 拍收据", "short_name": "拍收据", "start_url": "/" + me.token, "display": "standalone", "background_color": "#F7F0DF", "theme_color": "#5B3E86", "icons": [{"src": f"/{me.token}/logo.png", "sizes": "478x448", "type": "image/png"}]})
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
WHITE = "#FFFFFF"                                       # 教会标志后面的白色，跟原来的图一样
BG, PLANE, LINE = "#FFFDF6", "#F7F0DF", "#D6BF8F"       # 细宣纸、粗宣纸、泥金的细线
INK, SOFT, BAD, GOOD = "#2A2320", "#655848", "#A82A1E", "#1F6B45"     # 墨、说明的字、提醒的字、没问题的字
DEEP, LILAC, TINT = "#43305F", "#9E81BB", "#F2E7CF"     # 黛紫、标志的紫、旧纸
GOLD, CREAM = "#F3B83B", "#FFF1CC"                      # 藤黄、淡金
SEAL, RIM = "#B23A2C", "#C9983F"                        # 朱砂印、泥金边
#            底色、边线、字、滑鼠经过、按下去
SKINS = {
    "main": (PLUM, RIM, "#FFF9EA", "#6D4C9E", DEEP),
    "gold": (GOLD, "#A8741A", INK, "#FFD06A", "#DF9F1F"),
    "plain": (BG, "#B89F6E", INK, "#F6ECD6", "#EADBB8"),
    "soft": (TINT, "#DECB9E", DEEP, "#EBDCB9", "#DDC999"),
    "bad": (BG, "#D8A59C", BAD, "#FBEDE6", "#F5D9CF"),
    "on": (PLUM, RIM, "#FFF9EA", PLUM, PLUM),
    "nav": (DEEP, DEEP, "#F1E6CF", "#5A4380", "#35254C"),
    "navon": ("#FBF3DF", RIM, DEEP, "#FBF3DF", "#FBF3DF"),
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


def round_png(w, h, r, fill, line=None, thick=0.0, back="#FFFFFF", inner=None, gap=0.0, lw=1.0):
    """中式的框：四个角往里凹（委角），可以有里外两层线。只有四个角要一点一点算，中间每一行都一样。
    角落直接填上后面的底色，不用半透明，Windows 画起来快很多"""
    f, g, u, v = rgb(fill), rgb(line or fill), rgb(back), rgb(inner or fill)
    lim = lambda t: min(1.0, max(0.0, t))

    def dot(x, y):
        px, py = min(x + 0.5, w - x - 0.5), min(y + 0.5, h - y - 0.5)
        d = min(px, py, math.hypot(px, py) - r) if r else min(px, py)       # 离边线有多远
        a, b = lim(d + 0.5), lim(d - thick + 0.5) if thick else 1.0
        c = lim(d - gap + 0.5) * lim(gap + lw - d + 0.5) if inner else 0.0
        return bytes(round(k + ((q + (p - q) * b) * (1 - c) + n * c - k) * a) for p, q, k, n in zip(f, g, u, v))
    e = min(w // 2, h // 2, math.ceil(max(r, thick, gap + lw if inner else 0)) + 2)

    def row(y):
        left = b"".join(dot(x, y) for x in range(e))
        right = b"".join(dot(x, y) for x in range(w - e, w))
        return left + dot(w // 2, y) * (w - 2 * e) + right
    return png(w, h, b"".join(row(y) for y in range(e)) + row(h // 2) * (h - 2 * e) + b"".join(row(y) for y in range(h - e, h)), 3)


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
    "person": [("o", 12, 7.6, 3.7, 0, 360), (4.6, 20.4, 5.4, 16.4, 8.6, 13.8, 12, 13.4, 15.4, 13.8, 18.6, 16.4, 19.4, 20.4, 4.6, 20.4)],
    "bolt": [(13.4, 2.8, 5.6, 13.4, 11.4, 13.4, 10.4, 21.2, 18.4, 10.2, 12.6, 10.2, 13.4, 2.8)],
    "tool": [("o", 7.4, 7.4, 4, 10, 280), (9.6, 10.6, 18.6, 19.6), (11.4, 8.4, 20.4, 17.6), (7.4, 3.6, 7.6, 7.4, 11.2, 7.6), (18.6, 19.6, 20.4, 17.6)],
    "car": [(3, 16.6, 3, 12.4, 5, 11.4, 7.2, 6.8, 16.2, 6.8, 19, 11.4, 21, 12.4, 21, 16.6, 3, 16.6), (5.4, 11.4, 18.8, 11.4), ("o", 7.4, 17, 2, 0, 360), ("o", 16.6, 17, 2, 0, 360)],
    "heart": [(12, 20.2, 4.4, 12.6, 3.6, 8.8, 5.2, 5.6, 8.4, 5, 11, 6.4, 12, 8.4, 13, 6.4, 15.6, 5, 18.8, 5.6, 20.4, 8.8, 19.6, 12.6, 12, 20.2), (12, 10.4, 12, 15), (9.7, 12.7, 14.3, 12.7)],
    "star": [(12, 3.2, 14.6, 9, 20.8, 9.6, 16.2, 13.8, 17.4, 20, 12, 16.8, 6.6, 20, 7.8, 13.8, 3.2, 9.6, 9.4, 9, 12, 3.2)],
    "gift": [(4.4, 11, 19.6, 11, 19.6, 20.4, 4.4, 20.4, 4.4, 11), (3.4, 7.4, 20.6, 7.4, 20.6, 11, 3.4, 11, 3.4, 7.4), (12, 7.4, 12, 20.4), (12, 7.4, 8.4, 6.6, 7.6, 4.4, 9.4, 3.4, 12, 7.4, 14.6, 3.4, 16.4, 4.4, 15.6, 6.6, 12, 7.4)],
    "bag": [(5, 8, 19, 8, 20, 20.4, 4, 20.4, 5, 8), (8.6, 10.6, 8.6, 6.6, 10, 4, 14, 4, 15.4, 6.6, 15.4, 10.6)],
    "bank": [(3.4, 9.4, 12, 3.8, 20.6, 9.4, 3.4, 9.4), (6, 9.4, 6, 17), (10, 9.4, 10, 17), (14, 9.4, 14, 17), (18, 9.4, 18, 17), (3.4, 20, 20.6, 20), (4.6, 17, 19.4, 17)],
    "print": [(7, 9, 7, 3.4, 17, 3.4, 17, 9), (7, 17, 3.6, 17, 3.6, 9, 20.4, 9, 20.4, 17, 17, 17), (7, 14, 17, 14, 17, 20.6, 7, 20.6, 7, 14)],
}


def _curl(cx, cy, r, a0, a1):
    """一卷云头：从里面转到外面"""
    n = 44
    return tuple(v for i in range(n + 1) for v in (cx + (0.6 + (r - 0.6) * i / n) * math.cos(math.radians(a0 + (a1 - a0) * i / n)), cy + (0.6 + (r - 0.6) * i / n) * math.sin(math.radians(a0 + (a1 - a0) * i / n))))


def _wave(x0, x1, y, high, turns):
    """云后面拖着的长尾巴"""
    return tuple(v for i in range(31) for v in (x0 + (x1 - x0) * i / 30, y + high * math.sin(math.pi * turns * i / 30) * (1 - i / 60)))


CLOUD = [_curl(13, 15, 6.4, -40, 520), _curl(24.5, 10.6, 7.6, -60, 480), _curl(35.4, 15.4, 5.4, 200, 560), _wave(7, 72, 22.8, 1.3, 2.2), _wave(20, 60, 26.8, -1.0, 1.7), _wave(41, 66, 16.2, 1.5, 1.8)]


def stroke_mask(strokes, w, h, k):
    """把一笔一笔的线画平滑，返回每一点有多浓。k：放大多少"""
    hw, mask = max(0.75, k * 0.95), bytearray(w * h)
    for s in strokes:
        if s[0] == "o":
            _, cx, cy, r, a0, a1 = s
            n = max(8, round(r * k * abs(a1 - a0) / 90))
            s = [v for i in range(n + 1) for v in (cx + r * math.cos(math.radians(a0 + (a1 - a0) * i / n)), cy + r * math.sin(math.radians(a0 + (a1 - a0) * i / n)))]
        p = [(s[i] * k, s[i + 1] * k) for i in range(0, len(s), 2)]
        for (x0, y0), (x1, y1) in zip(p, p[1:]):
            dx, dy = x1 - x0, y1 - y0
            q = dx * dx + dy * dy
            for y in range(max(0, int(min(y0, y1) - hw - 1)), min(h, int(max(y0, y1) + hw + 2))):
                for x in range(max(0, int(min(x0, x1) - hw - 1)), min(w, int(max(x0, x1) + hw + 2))):
                    t = min(1, max(0, ((x + 0.5 - x0) * dx + (y + 0.5 - y0) * dy) / q)) if q else 0
                    a = hw + 0.5 - math.hypot(x + 0.5 - x0 - t * dx, y + 0.5 - y0 - t * dy)
                    if a > 0:
                        i = y * w + x
                        mask[i] = max(mask[i], 255 if a >= 1 else int(a * 255))
    return mask


def icon_mask(name, size):
    return stroke_mask(ICONS[name], size, size, size / 24)


def cloud_png(high, color, back):
    """祥云"""
    k = high / 30
    w = round(76 * k)
    m, f, u = bytes(stroke_mask(CLOUD, w, high, k)), rgb(color), rgb(back)
    out = bytearray(w * high * 3)
    for i in range(3):
        out[i::3] = m.translate(bytes(round(q + (p - q) * v / 255) for v in range(256) for p, q in ((f[i], u[i]),)))
    return png(w, high, bytes(out), 3)


def icon_png(name, size, color):
    c, mask = bytes(rgb(color)), icon_mask(name, size)
    return png(size, size, b"".join(c + mask[i:i + 1] for i in range(size * size)))


def seal_png(name, size, back, ink=SEAL, paper="#FFF6E4"):
    """朱红印章：图示是白色的，四边有一点不整齐，像真的盖上去"""
    small = round(size * 0.66)
    at, mask, out = (size - small) // 2, icon_mask(name, small), bytearray()
    f, g, u, rnd = rgb(ink), rgb(paper), rgb(back), random.Random(name)
    n = size // 3 + 2
    bite = [[rnd.random() for _ in range(n)] for _ in range(4)]         # 四条边，每一小段凹进去多少
    dust = {(rnd.randrange(size), rnd.randrange(size)) for _ in range(size * size // 70)}      # 没有印到的小点
    for y in range(size):
        for x in range(size):
            d = min(x - bite[0][y // 3] * 1.5, size - 1 - x - bite[1][y // 3] * 1.5, y - bite[2][x // 3] * 1.5, size - 1 - y - bite[3][x // 3] * 1.5, math.hypot(min(x, size - 1 - x), min(y, size - 1 - y)) - size * 0.05)
            a = min(1.0, max(0.0, d + 0.6)) * (0.72 if (x, y) in dust else 1.0)
            t = mask[(y - at) * small + x - at] / 255 if at <= x < at + small and at <= y < at + small else 0.0
            out += bytes(round(k + (p + (q - p) * t - k) * a) for p, q, k in zip(f, g, u))
    return png(size, size, bytes(out), 3)


def brush_file():
    """毛笔字（马善政楷书，免费的 OFL 字体，加粗过）：放在暂存的资料夹，只给这个程序用，不用安装"""
    p = big_dir() / f"brush_{zlib.crc32(BRUSH.encode()):08x}.ttf"
    if not p.exists():
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_bytes(lzma.decompress(base64.b64decode(BRUSH)))
    return p


def brush_load():
    """请系统认得这个字体（关掉程序就没有了）"""
    try:
        import ctypes
        import ctypes.util
        p = str(brush_file())
        if os.name == "nt":
            ctypes.windll.gdi32.AddFontResourceExW(p, 0x10, 0)
        elif sys.platform == "darwin":
            cf, ct = (ctypes.cdll.LoadLibrary(ctypes.util.find_library(n) or n) for n in ("CoreFoundation", "CoreText"))
            cf.CFURLCreateFromFileSystemRepresentation.restype = ctypes.c_void_p
            b = p.encode("utf-8")
            u = cf.CFURLCreateFromFileSystemRepresentation(None, b, ctypes.c_long(len(b)), False)
            ct.CTFontManagerRegisterFontsForURL(ctypes.c_void_p(u), 1, None)
        else:
            ctypes.CDLL(ctypes.util.find_library("fontconfig") or "libfontconfig.so.1").FcConfigAppFontAddFile(None, p.encode("utf-8"))
    except Exception:                                   # 用不到毛笔字，就用平常的字
        traceback.print_exc()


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
        subprocess.run([py_exe(), "-m", "ensurepip", "--default-pip"], capture_output=True, **quiet())
    cmd = [py_exe(), "-m", "pip", "install", "--no-input", "--disable-pip-version-check", "--prefer-binary"]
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
2.  按「每月固定开销」。一样的按「跟上次一样」，没有的按「没有付」，水电照单子写。
3.  按「每月报告」，看「现在剩下」跟银行的钱一样不一样。
4.  按「做成 Excel」，打印出来，请人签名。
5.  按「给牧师看」，整个月的账会写在一幅大大的卷轴上。

写错或删错的时候
•  按「账本」，点两下那一笔，就可以改。
•  按「记录」，看得到哪一天做了什么。删错的可以拿回来，改错的可以改回去。

付款单（Payment Voucher）
•  按「付款单」，写付给谁、多少钱，就做成跟教会原来一样的付款单。
•  已经写进账本的，按「从账本里选」，不用再写一次。

怎样拍照读得最准
•  一张照片只拍一张收据，四个角都要拍到。
•  把收据压平，光线要亮，不要有影子和反光。
•  转账和电子钱包：在手机打开「成功」的那一页，截图最清楚。
•  手写的收据和褪色的收据常常读错，请自己写。

小窍门
•  同一家店检查过一次，下次会自动填上你用过的名称和用途。
•  数目可以写成 10+20+50，程序会帮你加。
•  不想打字：日期按「日历」，以前写过的字和名字，按一下就填好。
•  按「2026年10月」那几个字，就可以直接选别的月份。
•  想看以前付过的电费、买过的东西：按「账本」，再按「按用途找」。

资料放在哪里
在「文档」里的「教会账目」资料夹。按「设置」，再按「打开资料夹」就看到。
照片、声音和 AI 都在这台电脑里面跑，不会把账目传到网络上。
每个月请复制到 U 盘一次：插进 U 盘，按「设置」，再按「复制到 U 盘」，按「现在复制」。
程序每天也会在「备份」里自动留一份，不过电脑坏了，就要靠 U 盘。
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
            cv.winfo_toplevel().after(9, step)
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
                    while i > 1 and (row[i] in "。，、；：！？…」』）》" or row[i - 1] in "「『（《"):
                        i -= 1                          # 带一个字到下一行，标点就不会在行首
                    out.append("".join(row[:i]).rstrip())
                    row = [pad] * bool(pad) + row[i:]
                    used = sum(self.wide(x) for x in row)
            out.append("".join(row))
        return "\n".join(out)


class Scroll(ttk.Frame):
    """内容太长时可以上下滚动的框；内容放在 .body 里"""

    def __init__(self, parent, bg=BG, scene=None):
        super().__init__(parent)
        self.scene = scene                              # 内容很短时，下面空着的地方画什么
        self.cv: Any = tk.Canvas(self, bg=bg, highlightthickness=0, yscrollincrement=1)
        self.bar = ttk.Scrollbar(self, command=self.cv.yview)
        self.body = tk.Frame(self.cv, bg=bg)
        self.win = self.cv.create_window(0, 0, window=self.body, anchor="nw")
        self.cv.configure(yscrollcommand=self._show)
        self.cv.pack(side="left", fill="both", expand=True)
        self.body.bind("<Configure>", self._size)
        self.cv.bind("<Configure>", lambda e: (self.cv.itemconfigure(self.win, width=e.width), self._draw()))

    def _size(self, e):
        self.cv.configure(scrollregion=(0, 0, e.width, e.height), height=min(self.body.winfo_reqheight(), 4000))
        if self.cv.canvasy(0) + self.cv.winfo_height() > e.height:          # 内容变短了，不要停在空白的地方
            self.cv.yview_moveto(max(0, e.height - self.cv.winfo_height()) / max(1, e.height))

        self._draw()

    def _draw(self):
        if self.scene:
            self.cv.delete("scene")
            w, h = self.cv.winfo_width(), self.cv.winfo_height()
            im = self.scene(w) if w > 200 else None
            if im and h - self.body.winfo_reqheight() > im.height() * 0.6:
                self.cv.create_image(w / 2, h, anchor="s", image=im, tags="scene")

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
        rule = mix(SEAL, self["bg"], 0.62)              # 旧账簿的红格：直的细线和外框
        for i in range(1, len(self.rows[0][0]) if self.rows else 0):
            x = w - self.col * (len(self.rows[0][0]) - i) + S(2)
            self.create_line(x, 0, x, y, fill=rule)
        self.create_rectangle(0, 0, w - 1, y - 1, outline=rule, width=S(2))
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
    """大按钮：印章图示、一句话、一行说明。small：没有图示，用来选一样东西"""

    def __init__(self, app, parent, kind, icon, title, text, command, big=False, small=False):
        self.app, self.kind, self.bg0, self.command = app, kind, parent["bg"], command
        super().__init__(parent, style=app.card(SKINS[kind][0], SKINS[kind][1], self.bg0), padding=(app.S(16), app.S(9 if small else 12)), takefocus=1, cursor="hand2")
        fill, _, fg, _, _ = SKINS[kind]
        fg2 = "#F0E6D8" if fill == PLUM else mix(fg, fill, 0.18)
        self.kids = []
        if icon:
            ink, size = SEAL if fill != PLUM else RIM, app.S(50 if big else 46)
            i = tk.Label(self, image=app.pic(("seal", icon, size, fill), lambda: seal_png(icon, size, fill, ink)), bg=fill)
            i.grid(row=0, column=0, rowspan=2, padx=(0, app.S(13)), sticky="n", pady=(app.S(1), 0))
            self.kids.append(i)
        a = self.a = app.label(self, title, 1 if small else 6 if big else 5, True, fg=fg, bg=fill, brush=not small)
        a.grid(row=0, column=1, sticky="w")
        b = self.b = app.label(self, text, -1 if small else 0, fg=fg2, bg=fill)
        b.grid(row=1, column=1, sticky="nw")
        self.kids += [a, b]
        self.side = app.S(90 if icon else 38)
        self.columnconfigure(1, weight=1)
        for w in (self, *self.kids):
            w.bind("<Button-1>", lambda e: self.invoke())
            w.bind("<Enter>", lambda e: self.paint(3))
            w.bind("<Leave>", lambda e: self.paint(0))
        self.bind("<Return>", lambda e: self.invoke())
        self.bind("<space>", lambda e: self.invoke())
        self.bind("<FocusIn>", lambda e: self.paint(3))
        self.bind("<FocusOut>", lambda e: self.paint(0))
        self.bind("<Configure>", self.fit)
        self.title, self.text, self.last = title, text, 0

    def fit(self, e):
        w = e.width - self.side
        if abs(w - self.last) > 24 and w > 60:
            self.last = w
            for b, t in ((self.a, self.title), (self.b, self.text)):
                b.room = w
                b.configure(text=t)

    def paint(self, n):
        c = SKINS[self.kind][n]
        self.configure(style=self.app.card(c, SKINS[self.kind][1], self.bg0))
        for k in self.kids:
            k.configure(bg=c)

    def invoke(self):
        self.command()


class App(tk.Tk):
    def __init__(self, folder):
        brush_load()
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
        elif hasattr(self, "ask_desk"):
            self.after(1500, self.ask_desk)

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

    def B(self, add=0):
        """毛笔字：大标题和大按钮用。数目和说明还是用清楚的字"""
        return (self.brush, self.base + add + 3, "normal") if self.brush else self.F(add, True)

    @staticmethod
    def inky(text):
        """毛笔字里有没有这些字（自己取的名字，可能有些字没有）"""
        return all(c <= "\u2000" or c in BRUSH_HAS for c in str(text))

    def art(self, name, high=0):
        """水墨画。high：缩到这个高度（有 Pillow 才缩，没有就用原来的大小）"""
        def make():
            raw = base64.b64decode(ART[name])
            try:
                from PIL import Image
                im = Image.open(io.BytesIO(raw)).convert("RGB")
                f = io.BytesIO()
                im.resize((max(1, round(im.width * high / im.height)), high), Image.Resampling.LANCZOS).save(f, "PNG", compress_level=1)
                return f.getvalue()
            except ImportError:
                return raw
        return self.pic(("art", name, high), make)

    def hills(self, wide):
        """页底的山水，跟窗口一样宽，两边才会淡淡地不见"""
        return self.art("hills", max(60, round(wide / 40) * 40 * 230 // 1600))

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
            S, r, st, thick = self.S, self.S(9), ttk.Style(self), max(1.0, self.k)
            big = kind in ("main", "gold", "on", "navon")                     # 重要的按钮，里面多一条细线
            box = lambda f, l, t=thick: self.pic(("box", f, l, bg, t, big), lambda: round_png(2 * r + 90, 2 * r + 30, S(5), f, l, t if l != f else 0, bg, mix(l, f, 0.55) if big else None, S(3.4), thick * 0.7))
            ring = SEAL if kind in ("gold", "plain", "soft", "bad", "navon") else GOLD
            st.element_create(name + ".box", "image", box(fill, line), ("disabled", box(mix(fill, bg, 0.6), mix(line, bg, 0.6))), ("pressed", box(down, line if line != fill else down)),
                              ("active", box(over, line if line != fill else over)), ("focus", box(fill, ring, thick * 2)), border=r, padding=0, sticky="nsew", width=2 * r, height=2 * r)
            st.layout(name, [(name + ".box", {"sticky": "nsew", "children": [("Button.padding", {"sticky": "nsew", "children": [("Button.label", {"sticky": "nsew"})]})]})])
            pad = {"": (S(16), S(8)), "s": (S(12), S(6)), "b": (S(22), S(12)), "n": (S(12), S(9)), "q": (S(9), S(5)), "d": (S(4), S(4)), "t": (S(8), S(4))}[size]
            brush = self.brush and (size == "t" or kind in ("main", "gold", "nav", "navon") and size not in ("q", "d"))      # d：日历；t：月份
            st.configure(name, background=bg, foreground=fg, width=0, padding=pad, anchor="w" if size == "n" else "center",
                         font=self.B({"b": 3, "n": 3, "s": 0, "t": 7}.get(size, 1)) if brush else self.F({"b": 2, "n": 1, "q": -1, "d": 4}.get(size, 0), kind in ("main", "gold", "on", "navon") or size in ("b", "n")))
            st.map(name, background=[("active", bg)], foreground=[("disabled", mix(fg, bg, 0.5))])
        return name

    def card(self, fill=BG, line=LINE, bg=PLANE):
        """圆角的卡片"""
        name = f"c{fill[1:]}{line[1:]}{bg[1:]}.TFrame"
        if name not in self.skins:
            self.skins.add(name)
            r, st, thick = self.S(13), ttk.Style(self), max(1.0, self.k)
            two = mix(line, fill, 0.5) if line != fill else None
            im = self.pic(("card", fill, line, bg), lambda: round_png(2 * r + 320, 2 * r + 160, self.S(8), fill, line, thick if line != fill else 0, bg, two, self.S(4), thick * 0.7))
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
        self.brush = next((n for n in ("Arise Brush", "STXingkai", "华文行楷", "Xingkai SC", "KaiTi", "楷体", "STKaiti", "Kaiti SC") if n in have), "")
        S, st = self.S, ttk.Style(self)
        st.theme_use("clam")
        st.configure(".", font=self.F(), background=BG, foreground=INK, bordercolor=LINE, lightcolor=BG, darkcolor=BG, troughcolor=PLANE, focuscolor=PLUM)
        r = S(9)
        for bg in (BG, PLANE, TINT, CREAM):
            n = f"f{bg[1:]}"
            box = lambda l, t: self.pic(("field", l, bg, t), lambda: round_png(2 * r + 200, 2 * r + 24, S(2), "#FFFFFF", l, t, bg))
            st.element_create(n + ".field", "image", box("#B79C66", max(1.0, self.k)), ("disabled", box(LINE, 1)), ("focus", box(PLUM, self.k * 2.2)), border=r, padding=0, sticky="nsew", width=2 * r, height=2 * r)
            st.layout(n + ".TEntry", [(n + ".field", {"sticky": "nsew", "children": [("Entry.padding", {"sticky": "nsew", "children": [("Entry.textarea", {"sticky": "nsew"})]})]})])
            st.configure(n + ".TEntry", padding=(S(11), S(8)), background=bg, fieldbackground="#FFFFFF", insertcolor=INK, insertwidth=S(2), borderwidth=0)
            st.element_create(n + ".pick", "image", box("#B79C66", max(1.0, self.k)), ("disabled", box(LINE, 1)), ("focus", box(PLUM, self.k * 2.2)), border=r, padding=(S(3), S(3), S(10), S(3)), sticky="nsew", width=2 * r, height=2 * r)
            st.layout(n + ".TCombobox", [(n + ".pick", {"sticky": "nsew", "children": [("Combobox.downarrow", {"side": "right", "sticky": "ns"}), ("Combobox.padding", {"expand": "1", "sticky": "nsew", "children": [("Combobox.textarea", {"sticky": "nsew"})]})]})])
            st.configure(n + ".TCombobox", padding=(S(8), S(6)), background="#FFFFFF", fieldbackground="#FFFFFF", bordercolor="#FFFFFF", lightcolor="#FFFFFF", darkcolor="#FFFFFF", insertcolor=INK, arrowsize=S(18), arrowcolor=PLUM, borderwidth=0)
            st.map(n + ".TCombobox", fieldbackground=[("readonly", "#FFFFFF")], selectbackground=[("readonly", "#FFFFFF")], selectforeground=[("readonly", INK)], background=[("active", "#FFFFFF")])
        st.configure("Treeview", rowheight=S(40), fieldbackground=BG, background=BG, borderwidth=0)
        st.map("Treeview", background=[("selected", TINT)], foreground=[("selected", INK)])
        st.configure("Treeview.Heading", font=self.F(0, True), background=TINT, foreground=DEEP, relief="flat", padding=(S(4), S(9)))
        st.map("Treeview.Heading", background=[("active", TINT)])
        st.layout("Treeview", [("Treeview.treearea", {"sticky": "nsew"})])
        st.configure("Vertical.TScrollbar", background="#CDB27C", troughcolor=PLANE, bordercolor=PLANE, lightcolor="#CDB27C", darkcolor="#CDB27C", arrowcolor=DEEP, arrowsize=S(15), width=S(15))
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

    def label(self, parent, text="", add=0, bold=False, fg=INK, brush=None, **k):
        """brush：要不要用毛笔字。没有说，就看看是不是大标题（有数目的不用，才看得清楚）"""
        if brush is None:
            brush = self.inky(text) and bold and add >= 2 and bool(re.search(r"[\u4e00-\u9fff]", str(text))) and not re.search(r"RM|\d[\d,]*\.\d|\n", str(text))
        bg = k.pop("bg", None) or (parent["bg"] if isinstance(parent, (tk.Frame, tk.Toplevel, tk.Canvas, tk.Label, tk.Tk)) else BG)
        return Words(parent, k.pop("wraplength", 0), text, font=self.B(add) if brush else self.F(add, bold), fg=fg, bg=bg, anchor=k.pop("anchor", "w"), justify=k.pop("justify", "left"), **k)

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
        top = tk.Frame(self, bg=WHITE)
        top.pack(fill="x")
        in_ = tk.Frame(top, bg=WHITE)
        in_.pack(fill="x", padx=S(20), pady=(S(6), S(4)))
        b = logo_png(S(74))
        if b:
            tk.Label(in_, image=self.pic("logo", lambda: b[0]), bg=WHITE, bd=0).pack(side="left", padx=(0, S(18)))
        t = tk.Frame(in_, bg=WHITE)
        t.pack(side="left")
        self.head = self.label(t, "", 12, True, fg=DEEP, brush=True)
        self.head.pack(anchor="w")
        d = dt.date.today()
        self.label(t, f"{d.year}年{d.month}月{d.day}日  星期{'一二三四五六日'[d.weekday()]}", fg=SOFT).pack(anchor="w")
        self.btn(in_, "先休息", self.rest, "plain", "cup").pack(side="right")
        self.btn(in_, "不会？问小帮手", lambda: HelperWin(self), "soft", "chat").pack(side="right", padx=S(10))
        self.btn(in_, "跟我说话", self.talk, "gold", "mic").pack(side="right")
        hill = tk.Canvas(in_, bg=WHITE, highlightthickness=0, bd=0, width=10, height=S(84))     # 水墨山：有多少位置，就画多大
        hill.pack(side="left", fill="both", expand=True, padx=S(10))

        def hills(e):
            hill.delete("all")
            high = min(S(86), round(e.width * 112 / 520)) // 4 * 4
            if high > S(40):
                hill.create_image(e.width / 2, e.height, anchor="s", image=self.art("head", high))
        hill.bind("<Configure>", hills)
        for c, n in ((RIM, 2), (WHITE, 2), (SEAL, 1)):  # 两条线，像旧书的边
            tk.Frame(self, bg=c, height=max(1, S(n))).pack(fill="x")
        mid = tk.Frame(self, bg=PLANE)
        mid.pack(fill="both", expand=True)
        rail = tk.Frame(mid, bg=DEEP)
        rail.pack(side="left", fill="y")
        self.spine(mid)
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
            b = self.btn(rail, n, lambda n=n: self.go(n), "nav", ic, "n")
            b.pack(fill="x", padx=S(10), pady=S(3))
            p = tk.Frame(self.area, bg=PLANE)
            self.nav[n], self.pages[n], self.icons_[n] = b, p, ic
            make(p)
        moon = tk.Canvas(rail, bg=DEEP, highlightthickness=0, bd=0, width=10, height=10)   # 左下角的山和月亮
        moon.pack(side="bottom", fill="both", expand=True)
        moon.bind("<Configure>", lambda e: (moon.delete("all"), moon.create_image(e.width / 2, e.height, anchor="s", image=self.art("rail", S(170))) if e.height > S(60) else None))

    def spine(self, mid):
        """左边的选单像一本线装书：旁边有穿线的书脊"""
        S = self.S
        c = tk.Canvas(mid, bg="#35254C", width=S(13), highlightthickness=0, bd=0)
        c.pack(side="left", fill="y")

        def sew(e):
            c.delete("all")
            th = max(1, S(2))
            c.create_line(S(5), 0, S(5), e.height, fill="#EFE3C8", width=th)
            y = S(22)
            while y < e.height:
                c.create_line(0, y, S(13), y, fill="#EFE3C8", width=th)
                y += S(66)
        c.bind("<Configure>", sew)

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
        self.head.configure(text=self.book.name + "  账目", font=self.B(12) if self.inky(self.book.name) else self.F(12, True))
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
        grow = sum(w for _, w, _, s in cols if s)

        def fit(e):                                     # 窗口小的时候，长的格子窄一点，数目才不会给切掉
            free = e.width - sum(self.S(w) for _, w, _, s in cols if not s)
            for n, w, _, s in cols:
                if s:
                    t.column(n, width=max(self.S(70), free * w // grow))
        t.bind("<Configure>", fit)
        t.tag_configure("bad", foreground=BAD)
        t.tag_configure("soft", foreground="#8C7F6C")
        t.tag_configure("in", foreground=DEEP)
        t.tag_configure("line", background="#FBF6E9")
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
        jobs += [("pick", "main" if jobs else "gold", "photo", "电脑里的照片", "收据、转账、截图", self.pick), ("offer", "main" if not jobs else "plain", "give", "写奉献", "什一、普通、感恩奉献", lambda: OfferWin(self)),
                 ("usual", "plain", "month", "每月固定开销", "薪资、租金、水电费", lambda: UsualWin(self)), ("new", "plain", "pen", "自己写一笔", "收入或支出都可以", self.new),
                 ("voucher", "plain", "print", "付款单", "打印出来，请人签名", lambda: VoucherWin(self))]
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
        self.cash.pack(fill="x", padx=S(24), pady=(S(12), S(6)))
        far = tk.Canvas(b, bg=PLANE, highlightthickness=0, bd=0, width=10, height=S(150))         # 页底的山水
        far.pack(fill="x")

        def scene(e):
            im = self.hills(e.width)
            far.delete("all")
            far.configure(height=im.height())
            far.create_image(e.width / 2, 0, anchor="n", image=im)
        far.bind("<Configure>", lambda e: scene(e) if e.width > 200 and abs(e.width - getattr(far, "wide", 0)) > 20 and not setattr(far, "wide", e.width) else None)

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
        self.bM = self.btn(t, "", lambda: MonthWin(self, self.bY, self.book_to), "plain", "", "t", width=10)
        self.bM.pack(side="left", padx=S(6))
        self.btn(t, "", lambda: self.book_step(1), "plain", "right", "s").pack(side="left")
        self.bA = self.btn(t, "看全部月份", self.book_all, "soft", size="s")
        self.bA.pack(side="left", padx=S(10))
        self.btn(t, "按用途找", lambda: PickWin(self, self, "out", MAIN, self.bQ.get(), self.bQ.set, True), "soft", "find", "s").pack(side="left")
        self.label(t, "找：").pack(side="left", padx=(S(10), 0))
        self.bX = self.btn(t, "不找了", lambda: self.bQ.set(""), "gold", size="s")
        self.entry(t, self.bQ, width=10).pack(side="left", fill="x", expand=True)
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
        self.book_to(ym_move(self.bY, n))

    def book_to(self, ym):
        self.bAll, self.bY = False, ym
        self.show_book()

    def book_all(self):
        self.bAll = not self.bAll
        self.show_book()

    def show_book(self):
        S, names = self.S, [b for b, _ in self.book.books()]
        if names != self.bC.values:
            self.bC.fill(names)
        if self.bB.get() not in names:
            self.bB.set(MAIN)
        name, q = self.bB.get(), self.bQ.get().strip().lower()
        whole_ = self.bAll or bool(q)
        if q:
            self.bX.pack(side="right", padx=(S(8), 0))
        else:
            self.bX.pack_forget()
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
        self.mT = self.btn(t, "", lambda: MonthWin(self, self.ym, self.month_to), "plain", "", "t", width=11)
        self.mT.pack(side="left", padx=S(8))
        self.btn(t, "", lambda: self.month_step(1), "plain", "right").pack(side="left")
        self.btn(t, "做成 Excel", self.make_report, "gold", "sheet").pack(side="right")
        if hasattr(self, "speak"):
            self.btn(t, "读给我听", self.read_month, "plain", "sound").pack(side="right", padx=S(8))
        self.btn(t, "给牧师看", self.show_pastor, "plain", "person").pack(side="right")
        self.mW = self.label(p, "", fg=BAD, bold=True)
        self.mS = Scroll(p, PLANE)
        self.mS.pack(fill="both", expand=True)
        self.ym = (self.book.months() or [self.today_ym])[0]

    def month_step(self, n):
        self.month_to(ym_move(self.ym, n))

    def month_to(self, ym):
        self.note_keep()
        self.ym = ym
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
        want = {"新写的": ("新增", "确认", "读收据", "读照片"), "改过的": ("修改", "改回"), "删掉的": ("删除", "救回"), "其他": ("生成报告", "改设置", "做报告", "付款单", "放进旧账", "复制到 U 盘")}.get(k)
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
        self.cT = self.btn(t, "", lambda: MonthWin(self, self.ym, self.chart_to), "plain", "", "t", width=11)
        self.cT.pack(side="left", padx=S(8))
        self.btn(t, "", lambda: self.chart_step(1), "plain", "right").pack(side="left")
        self.btn(t, "加一个图表", lambda: GalleryWin(self), "gold", "plus").pack(side="right")
        self.btn(t, "做成 Excel", self.make_report, "plain", "sheet").pack(side="right", padx=S(8))
        self.cS = Scroll(p, PLANE)
        self.cS.pack(fill="both", expand=True)

    def chart_step(self, n):
        self.chart_to(ym_move(self.ym, n))

    def chart_to(self, ym):
        self.ym = ym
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
        f = card(parent, "手机拍照", "手机和电脑要在同一个 Wi-Fi。照片只在你家的网络里传，不会上传到别的地方。", "phone")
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
        self.read_out(month_story(self.book, self.ym))

    def read_out(self, text):
        """念出来；正在念的话，再按一下就停"""
        if self.voice is None:
            return TalkWin(self)
        if self.voice.busy:
            return self.voice.hush()
        self.voice.say(text)

    def set_voice(self, card, parent, wide):
        S = self.S
        f = card(parent, "说话和 AI", "免费。全部在这台电脑里面跑，不用钱，不用钥匙，也不会把账目传到网络上。", "mic")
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

    # ════ 给牧师看、复制到 U 盘、放到桌面 ════
    def show_pastor(self):
        self.note_keep()
        PastorWin(self)

    def usb(self):
        UsbWin(self)

    def set_more(self, card, parent, wide):
        S = self.S
        f = card(None, "复制到 U 盘", "电脑坏了，账还在 U 盘里。把 U 盘插进电脑，按下面的按钮就好。每个月做一次。", "folder")
        self.uT = self.label(f, "", 1, True, fg=DEEP)
        self.uT.pack(anchor="w", pady=(0, S(10)))
        self.btn(f, "现在复制", self.usb, "gold", "folder").pack(anchor="w")
        f = card(None, "放到桌面", "在桌面放一个图示，以后按两下就打开，不用去找文件。", "home")
        self.btn(f, "放到桌面", self.desk, "gold", "home").pack(anchor="w")

    def show_usb(self):
        """上一次什么时候复制到 U 盘"""
        self.uT.configure(text=usb_said(self.book))

    def desk(self):
        """在桌面放一个图示"""
        try:
            p = desk_icon(self.book.name + "账目")
        except Exception:
            traceback.print_exc()
            return self.say("放不到桌面。请叫家人在文件上按右键，再选「传送到」→「桌面」。")
        self.book.put("desk", 1)
        self.note(f"放好了。以后在桌面按两下「{p.stem}」，就会打开。")

    def ask_desk(self):
        """Windows 第一次打开：问要不要放到桌面"""
        if os.name == "nt" and not self.book.get("desk") and self.at == "首页" and not self.bar.winfo_manager():
            self.book.put("desk", 0.5)                  # 只问一次
            self.note("要在桌面放一个图示吗？以后按两下就打开。", "放到桌面", self.desk)

    # ════ 设置 ════
    def page_set(self, p):
        S = self.S
        self.label(p, "设置", 7, True, fg=DEEP).pack(anchor="w", padx=S(24), pady=(S(14), S(4)))
        f = tk.Frame(p, bg=PLANE)
        f.pack(side="bottom", fill="x", padx=S(24), pady=S(10))
        self.btn(f, "存起来", lambda: self.set_save(True), "main", "check").pack(side="left")
        self.btn(f, "打开资料夹", lambda: self.open(self.book.folder), "plain", "folder").pack(side="right")
        mid = tk.Frame(p, bg=PLANE)
        mid.pack(fill="both", expand=True, padx=(S(24), 0))
        side = Scroll(mid, PLANE)                       # 左边：选要改什么；右边：只出现那一样
        side.pack(side="left", fill="y", pady=S(4))
        menu = side.body
        self.sS = Scroll(mid, PLANE)
        self.sS.pack(side="left", fill="both", expand=True)
        wide = self.w0 - S(620)
        self.parts: dict = {}

        def card(parent, title, text="", icon="slide"):
            c, f = self.box(self.sS.body, 24)
            self.label(f, title, 6, True, fg=DEEP).pack(anchor="w", pady=(0, S(4)))
            if text:
                self.label(f, text, fg=SOFT, wraplength=wide).pack(anchor="w", pady=(S(2), S(12)))
            b = self.btn(menu, title, lambda: self.set_part(title), "plain", icon, "n")
            b.pack(fill="x", pady=(0, S(8)))
            self.parts[title] = (b, c, icon)
            return f
        f = card(None, "字的大小", "选了以后，关掉程序再打开，就会变。", "find")
        self.sZ = tk.StringVar(value={1.0: "标准", 1.15: "大", 1.3: "特大"}[self.zoom])
        x = tk.Frame(f, bg=BG)
        x.pack(anchor="w")
        for i, (n, z) in enumerate((("标准", 1.0), ("大", 1.15), ("特大", 1.3))):
            Chips(self, x, self.sZ, [n], S(200), "b").grid(row=i, column=0, sticky="w", pady=S(4))
            tk.Label(x, text="这个月剩下 1,234.50", font=(self.family, round(self.base / self.zoom * z) + 2, "bold"), bg=BG, fg=INK).grid(row=i, column=1, sticky="w", padx=S(20))
        for more in ("set_phone", "set_voice", "set_more"):
            if hasattr(self, more):
                getattr(self, more)(card, None, wide)
        f = card(None, "每一本账", "用这个程序写第一笔以前，那本账原来有多少钱。以前的账已经放进来了，这里都填好了，不用改。", "book")
        self.sF = tk.Frame(f, bg=BG)
        self.sF.pack(fill="x")
        self.btn(f, "加一本账", lambda: self.book_add("", 0, None), "soft", "plus").pack(anchor="w", pady=(S(12), 0))
        f = card(None, "自己加的项目", "报告里会多出这一行。写好名称，按「加进去」。程序本来就有的不用再加。", "plus")
        self.sI, self.sE, self.sX = {"in": [], "out": []}, {}, {}
        for t, h in (("out", "支出"), ("in", "收入")):
            self.label(f, h, 1, True, fg=DEEP).pack(anchor="w", pady=(S(6), 0))
            self.sX[t] = tk.Frame(f, bg=BG)             # 已经加了的，一个一个按钮
            self.sX[t].pack(fill="x")
            x = tk.Frame(f, bg=BG)
            x.pack(fill="x", pady=(S(4), S(12)))
            self.btn(x, "加进去", lambda t=t: self.item_add(t), "gold", "plus").pack(side="right", padx=(S(8), 0))
            self.sE[t] = tk.StringVar()
            e = self.entry(x, self.sE[t], 1)
            e.pack(side="left", fill="x", expand=True)
            e.bind("<Return>", lambda e, t=t: self.item_add(t))
        f = card(None, "教会的名字", "", "home")
        self.sN, self.sK = tk.StringVar(), tk.StringVar()
        self.entry(f, self.sN, 1).pack(fill="x", pady=(S(6), S(16)))
        self.label(f, "教会在银行户口的名字", 1, True, fg=DEEP).pack(anchor="w")
        self.label(f, "读转账的图时，看到这个名字收钱，就知道是收入。有两个名字，中间用逗号分开。", fg=SOFT, wraplength=wide).pack(anchor="w", pady=(S(2), S(6)))
        self.entry(f, self.sK, 1).pack(fill="x")
        self.rows = []
        menu.update_idletasks()
        side.cv.configure(width=menu.winfo_reqwidth())
        side.wheel()
        self.set_part("字的大小")

    def set_part(self, title):
        """设置里选了哪一样，右边就只出现那一样"""
        S = self.S
        for n, (b, c, icon) in self.parts.items():
            on = n == title
            b.configure(style=self.skin("on" if on else "plain", PLANE, "n"), image=self.icon(icon, 22, SKINS["on" if on else "plain"][2]))
            if on:
                c.pack(fill="x", padx=S(16), pady=(S(4), S(16)))
            else:
                c.pack_forget()
        self.sS.cv.yview_moveto(0)

    def item_add(self, t):
        """自己加的项目：写好名称，按「加进去」"""
        c = self.sE[t].get().strip()[:30]
        have = {x.lower() for q in ("in", "out") for _, _, _, items in SECT for x, _, _ in items} | {MOVE} | {x.lower() for q in self.sI.values() for x in q}
        if not c:
            return True
        if re.search(BAD_SIGN, c):
            self.say(f"「{c}」有不能用的符号。")
            return False
        if c.lower() in have:
            self.say(f"「{c}」本来就有了，不用再加。")
        else:
            self.sI[t].append(c)
        self.sE[t].set("")
        self.show_items()
        return True

    def item_drop(self, t, c):
        self.sI[t].remove(c)
        self.show_items()

    def show_items(self):
        S = self.S
        for t, f in self.sX.items():
            for c in f.winfo_children():
                c.destroy()
            for c in self.sI[t]:
                x = tk.Frame(f, bg=TINT)
                x.pack(fill="x", pady=S(2))
                self.label(x, c, 1, True, bg=TINT).pack(side="left", padx=S(12), pady=S(5))
                self.btn(x, "拿掉", lambda t=t, c=c: self.item_drop(t, c), "plain", size="q").pack(side="right", padx=S(6), pady=S(3))
            if not self.sI[t]:
                self.label(f, "还没有加。", fg=SOFT).pack(anchor="w")
        self.sS.wheel()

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
        for t in self.sI:
            self.sI[t] = list(self.book.get("cats_" + t, []))
            self.sE[t].set("")
        self.show_items()
        self.show_talk()
        self.show_usb()
        self.was = self.set_now()

    def set_now(self):
        return [self.sN.get(), self.sK.get(), self.sZ.get(), [(r["n"].get(), r["a"].get()) for r in self.rows], [list(x) for x in self.sI.values()], [x.get().strip() for x in self.sE.values()]]

    def set_done(self):
        """离开设置之前：改了没存就先问。返回可不可以离开"""
        self.note_keep()
        if self.at == "设置" and self.set_now() != self.was:
            if self.ask("设置改了还没有存。要存起来吗？"):
                return self.set_save()
            self.set_load()
        return True

    def set_save(self, tell=False):
        bad = lambda s: re.search(BAD_SIGN, s)
        for t in self.sE:                               # 写了还没有按「加进去」的，也算
            if not self.item_add(t):
                self.set_part("自己加的项目")
                return False
        books, seen = [], set()
        for r in self.rows:
            n = r["n"].get().strip()
            if not n:
                self.set_part("每一本账")
                self.say("有一本账还没有名字。")
                return False
            if bad(n) or n.lower() in seen or len(n) > 28:
                self.set_part("每一本账")
                self.say(f"账本的名字「{n}」重复了、太长，或有不能用的符号。")
                return False
            try:
                books.append([n, to_sen(r["a"].get()) or 0])
            except ValueError:
                self.set_part("每一本账")
                self.say(f"「{n}」一开始有多少钱，请写数目，例如 5000。")
                return False
            seen.add(n.lower())
        cats = self.sI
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
                self.book.put("cats_" + t, list(cats[t]))
        self.book.rename_books(ren)
        self.book.put("books", books)
        if what:
            self.book.log("改设置", what="；".join(what))
        self.mine = bank_names(self.book)
        self.set_load()
        self.refresh()
        if tell:
            self.note("存好了。" + ("字的大小，下次打开程序就会变。" if self.sZ.get() != {1.0: "标准", 1.15: "大", 1.3: "特大"}[self.zoom] else ""))
        return True

    # ════ 使用说明 ════
    def page_help(self, p):
        S = self.S
        t = tk.Frame(p, bg=PLANE)
        t.pack(fill="x", padx=S(24), pady=(S(14), S(4)))
        self.hB = self.btn(t, "回去看全部", lambda: self.help_all(), "main", "left")
        self.hT = self.label(t, "", 7, True, fg=DEEP, brush=True)
        self.hT.pack(side="left")
        self.hS = Scroll(p, PLANE, self.hills)
        self.hS.pack(fill="both", expand=True)
        self.how = {x.split("\n")[0]: x.split("\n", 1)[1] for x in HELP.strip().split("\n\n")}
        self.help_all()

    def help_all(self):
        """想知道什么，按一下就好"""
        S, b = self.S, self.hS.body
        for c in b.winfo_children():
            c.destroy()
        self.hB.pack_forget()
        self.hT.configure(text="想知道什么？按一下")
        g = tk.Frame(b, bg=PLANE)
        g.pack(fill="x", padx=S(20), pady=S(4))
        n = 3 if self.w0 > S(1080) else 2
        g.columnconfigure(tuple(range(n)), weight=1, uniform="h")
        for i, name in enumerate(self.how):
            icon, text, _ = HOW.get(name, ("help", "", ""))
            Tile(self, g, "plain", icon, name.split("（")[0], text, lambda name=name: self.help_one(name)).grid(row=i // n, column=i % n, sticky="nsew", padx=S(4), pady=S(5))
        self.hS.wheel()
        self.hS.cv.yview_moveto(0)

    def help_one(self, name):
        S, b = self.S, self.hS.body
        for c in b.winfo_children():
            c.destroy()
        icon, _, demo = HOW.get(name, ("help", "", ""))
        self.hB.pack(side="left", padx=(0, S(16)), before=self.hT)
        self.hT.configure(text=name)
        c, f = self.box(b, 24)
        c.pack(fill="x", padx=S(24), pady=S(4))
        for line in self.how[name].split("\n"):
            m = re.match(r"(•|\d+\.)\s+", line)
            x = tk.Frame(f, bg=BG)
            x.pack(fill="x", pady=S(6))
            if m:
                self.label(x, m[1], 3, True, fg=SEAL, width=3, brush=False).pack(side="left", anchor="n")
            self.label(x, line[m.end():] if m else line, 3, wraplength=self.w0 - S(420)).pack(side="left", anchor="w")
        x = tk.Frame(f, bg=BG)
        x.pack(anchor="w", pady=(S(14), 0))
        if demo and hasattr(self, "show_me"):
            self.btn(x, "做给我看", lambda: self.show_me(demo), "gold", "find").pack(side="left", padx=(0, S(10)))
        if hasattr(self, "speak"):
            self.btn(x, "读给我听", lambda: self.read_out(name + "。\n" + self.how[name]), "plain", "sound").pack(side="left")
        self.hS.wheel()
        self.hS.cv.yview_moveto(0)


# 使用说明每一样：图示、一句话、可以做给她看的
HOW = {"每个主日": ("give", "写奉献、放收据", "offer"), "每个月底": ("month", "固定开销、做成 Excel", "month"), "用说的，不用打字": ("mic", "跟小帮手说话", ""), "不会写的时候": ("chat", "问小帮手", "new"),
       "写错或删错的时候": ("pen", "改回来、拿回来", "fix"), "累了想休息的时候": ("cup", "写到一半也会存好", "rest"), "Petty Cash": ("wallet", "小笔现金怎样写", ""), "付款单（Payment Voucher）": ("print", "打印出来签名", "voucher"),
       "怎样拍照读得最准": ("camera", "收据、转账的图", "phone"), "小窍门": ("star", "写得更快", ""), "资料放在哪里": ("folder", "复制到 U 盘", "backup")}
BAD_SIGN = r'[*?~<>=":\[\]/\\]'                          # 这些符号会弄乱 Excel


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
        S, fg = self.S, "#FFF9EA" if color != GOLD else INK
        f = tk.Frame(self, bg=color)
        f.pack(side="top", fill="x")
        if icon:
            tk.Label(f, image=self.app.icon(icon, 28, fg), bg=color).pack(side="left", padx=(S(20), 0))
        self.app.label(f, text, 7, True, fg=fg, brush=True).pack(side="left", padx=S(12), pady=S(8))
        ink = mix(RIM if color != GOLD else "#8A5A00", color, 0.3)
        tk.Label(f, image=self.app.pic(("cloud", color), lambda: cloud_png(S(34), ink, color)), bg=color, bd=0).pack(side="right", padx=(0, S(14)))       # 祥云
        tk.Frame(self, bg=RIM, height=max(1, S(2))).pack(side="top", fill="x")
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

    def after(self, ms, func=None, *args) -> Any:
        """等一下才做的事，由主窗口记着；到时候这个窗口已经关掉的话，就不做"""
        return self.app.after(ms, lambda: func(*args) if func and self.winfo_exists() else None)

    def after_cancel(self, id):
        self.app.after_cancel(id)

    def pick_day(self, var):
        """打开日历，选好就写进格子"""
        try:
            now = to_date(var.get())
        except ValueError:
            now = ""
        DayWin(self.app, self, now, lambda day: var.set(show_date(day)))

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


class Taps(tk.Frame):
    """一排可以按的字：按一下就填进格子，不用打字。没有东西可以按，就不出现"""

    def __init__(self, app, parent, room, command, lead="", size="q"):
        super().__init__(parent, bg=parent["bg"])
        self.app, self.room, self.command, self.lead, self.size_ = app, room, command, lead, size
        self.values, self.home, self.b = None, None, {}

    def put(self, home):
        """放在哪一个框里"""
        self.home = home
        if self.values:
            self.pack(in_=home, anchor="w", pady=(self.app.S(4), 0))
            self.lift()

    def fill(self, values, more=None):
        """more：最后再加一个按钮（字，做什么）"""
        S, app, key = self.app.S, self.app, [*values, *((more[0],) if more else ())]
        if key == self.values:
            return
        self.values, self.b = key, {}
        for c in self.winfo_children():
            c.destroy()
        ft = app.font({"q": -1, "s": 0}.get(self.size_, 1))
        f, used = None, 0
        if self.lead and key:
            f = tk.Frame(self, bg=self["bg"])
            f.pack(anchor="w")
            app.label(f, self.lead, -1, fg=SOFT).pack(side="left", padx=(0, S(4)))
            used = app.font(-1).measure(self.lead) + S(10)
        for i, v in enumerate(key):
            last = more is not None and i == len(key) - 1
            w = ft.measure(v) + S({"q": 24, "s": 32}.get(self.size_, 40))
            if f is None or used + w > self.room and used:
                f, used = tk.Frame(self, bg=self["bg"]), 0
                f.pack(anchor="w", pady=(S(3) if i else 0, 0))
            used += w + S(6)
            self.b[v] = app.btn(f, v, more[1] if last and more else lambda v=v: self.command(v), "plain" if last else "soft", size=self.size_)
            self.b[v].pack(side="left", padx=(0, S(6)))
        if self.home is not None:
            if key:
                self.put(self.home)
            else:
                self.pack_forget()


# 选「做什么用的」时，先看这些大类：图示、名称
KINDS = {("固定支出", "员工"): ("person", "员工薪资"), ("固定支出", "教会"): ("home", "教会租金水电"), ("维修", ""): ("tool", "维修"), ("牧师楼", "房屋"): ("home", "牧师楼"), ("牧师楼", "交通"): ("car", "牧师车"),
         ("员工医疗", ""): ("heart", "员工医疗"), ("福音车", ""): ("car", "福音车"), ("事工支出", ""): ("star", "事工"), ("活动", ""): ("gift", "节日和活动"), ("额外支出", ""): ("bag", "买东西和其他"),
         ("固定收入", ""): ("give", "主日的奉献"), ("额外收入", ""): ("heart", "别的收入")}


class PickWin(Win):
    """这笔钱是做什么用的？先按一大类，再按里面的一样，不用在长长的名单里找"""

    def __init__(self, app, over, typ, fund, now, back, both=False):
        """both：收入和支出都可以选（在账本里找的时候）"""
        super().__init__(app, "做什么用的？", 1120, 790, over=over)
        S = self.S
        self.typ, self.fund, self.now, self.back, self.kind, self.first = typ, fund, now, back, None, ""
        self.band("要找哪一种？" if both else "这笔钱是从哪里来的？" if typ == "in" else "这笔钱是做什么用的？", GOLD if typ == "out" else PLUM, "find")
        t = self.top = tk.Frame(self, bg=BG)
        t.pack(fill="x", padx=S(24), pady=(S(12), S(2)))
        self.all_ = app.btn(t, "回去看全部", lambda: self.look(None), "main", "left", "s")
        self.ask_ = app.label(t, "写几个字来找也可以：", fg=SOFT)
        self.ask_.pack(side="left")
        self.q = tk.StringVar()
        e = app.entry(t, self.q, 1)
        e.pack(side="left", fill="x", expand=True)
        app.btn(t, "不改了", self.close, "plain", size="s").pack(side="right", padx=(S(10), 0))
        if both:
            self.which = tk.StringVar(value=typ)
            Chips(app, self, self.which, ["out", "in"], S(500), "", self.swap, {"in": "收入（收到的钱）", "out": "支出（用掉的钱）"}).pack(anchor="w", padx=S(24), pady=(S(6), 0))
        self.sc = Scroll(self)
        self.sc.pack(fill="both", expand=True, padx=S(10), pady=(S(4), S(10)))
        self.fill()
        self.q.trace_add("write", lambda *a: self.look(None))
        self.bind("<Return>", lambda e: self.first and self.choose(self.first))
        self.bind("<Escape>", lambda e: self.q.set("") if self.q.get() else self.look(None) if self.kind else self.close())
        self.show()

    def swap(self):
        self.typ = self.which.get()
        self.look(None)

    def groups(self):
        """[(图示, 名称, [类别])]。Petty Cash 里没有的不出现"""
        cats, top, bank = self.book.cats(self.typ, self.fund), self.book.topups(), []
        petty = [c for c in cats if c in top and top[c] != FD]
        out: list = []
        for t, head, sub, items in self.book.layout():
            got = [c for c, _, _ in items if t == self.typ and c in cats and c not in petty]
            if head == LOW:
                bank += got
            elif got:
                out.append((*KINDS.get((head, sub), ("bag", part_name(head, sub))), got))
        if petty:
            out.append(("wallet", "给 Petty Cash", petty))
        bank += [MOVE] if MOVE in cats else []
        return out + ([("bank", "银行和 FD", bank)] if bank else [])

    def look(self, kind):
        """kind：打开哪一大类；没有就是全部"""
        self.kind = kind
        self.fill()

    def fill(self):
        S, app, q, gs = self.S, self.app, self.q.get().strip(), self.groups()
        b = self.sc.body
        for c in b.winfo_children():
            c.destroy()
        cats = [c for _, _, xs in gs for c in xs]
        self.first = ""
        if self.kind:
            self.all_.pack(side="left", padx=(0, S(16)), before=self.ask_)
        else:
            self.all_.pack_forget()
        if q:                                           # 写了字：把最合适的排前面
            hit = [c for c in cats if q.lower() in c.lower()]
            hit += [c for _, c, _ in match_cat(q, self.book.get("cats_" + self.typ, []))[:12] if c in cats and c not in hit]
            self.first = hit[0] if hit else ""
            if hit:
                self.cards("最像的", hit[:9])
            else:
                self.cards("没有很像的。可以选下面这个，再写清楚是什么", [OTHER[self.typ]])
        elif self.kind:
            self.cards(self.kind, next((xs for _, n, xs in gs if n == self.kind), []))
        else:
            often = [c for c in self.book.often(self.typ) if c in cats]
            if len(often) >= 3:
                app.label(b, "最近常用的", 3, True, fg=DEEP).pack(anchor="w", padx=S(14), pady=(S(4), S(2)))
                t = Taps(app, b, self.wide - S(70), self.choose, size="")
                t.fill(often)
                t.pack(anchor="w", padx=S(14))
            if len(cats) <= 20:                         # 不多：全部放出来
                for _, n, xs in gs:
                    self.cards(n, xs)
            else:
                app.label(b, "先按一类", 3, True, fg=DEEP).pack(anchor="w", padx=S(14), pady=(S(12), S(2)))
                self.grid_([(ic, n, "、".join(short(c) for c in xs[:4]) + ("……" if len(xs) > 4 else ""), lambda n=n: self.look(n), "soft" if self.now in xs else "plain") for ic, n, xs in gs], 262)
        self.sc.wheel()
        self.sc.cv.yview_moveto(0)

    def grid_(self, xs, each, small=False):
        """排成一格一格的大按钮"""
        S, n = self.S, max(1, (self.wide - self.S(40)) // self.S(each))
        g = tk.Frame(self.sc.body, bg=BG)
        g.pack(fill="x", padx=S(10))
        g.columnconfigure(tuple(range(n)), weight=1, uniform="k")
        for i, (ic, t, text, do, kind) in enumerate(xs):
            Tile(self.app, g, kind, ic, t, text, do, small=small).grid(row=i // n, column=i % n, sticky="nsew", padx=S(4), pady=S(4))

    def cards(self, title, cats):
        self.app.label(self.sc.body, title, 3, True, fg=DEEP).pack(anchor="w", padx=self.S(14), pady=(self.S(8), self.S(2)))
        self.grid_([("", c, guide_of(self.book, c)[0], lambda c=c: self.choose(c), "on" if c == self.now else "plain") for c in cats], 340, True)

    def choose(self, c):
        self.close()
        self.back(c)


def short(c):
    """大按钮下面举的例子，写短一点"""
    return re.sub(r"（.*?）|^教会(?=.{1,3}费|租金)|^牧师楼(?=.)|^牧师车(?=.)|^福音车(?=.)|^给(?=.* Petty)| Petty Cash$|^教会 (?=I)", "", c)


class DayWin(Win):
    """选日子：一个月的日历，按一下就选好，不用打字"""

    def __init__(self, app, over, now, back):
        super().__init__(app, "选日子", 640, 690, over=over)
        S, today = self.S, dt.date.today()
        self.back, self.now, self.ym, self.days = back, now or "", (now or today.isoformat())[:7], {}
        self.band("是哪一天？", PLUM, "month")
        b = tk.Frame(self, bg=BG)
        b.pack(side="bottom", fill="x", padx=S(24), pady=S(14))
        for text, day in (("今天", today.isoformat()), ("昨天", (today - dt.timedelta(days=1)).isoformat()), ("上个主日", last_sunday())):
            app.btn(b, text, lambda day=day: self.choose(day), "soft").pack(side="left", padx=(0, S(8)))
        app.btn(b, "不改了", self.close).pack(side="right")
        t = tk.Frame(self, bg=BG)
        t.pack(pady=(S(12), S(6)))
        app.btn(t, "", lambda: self.turn(-1), "plain", "left").pack(side="left")
        self.t = app.btn(t, "", lambda: MonthWin(app, self.ym, self.to, self, True), "plain", "", "t", width=11)
        self.t.pack(side="left", padx=S(8))
        app.btn(t, "", lambda: self.turn(1), "plain", "right").pack(side="left")
        g = tk.Frame(self, bg=BG)
        g.pack(fill="both", expand=True, padx=S(24))
        g.columnconfigure(tuple(range(7)), weight=1, uniform="d")
        g.rowconfigure(tuple(range(1, 7)), weight=1, uniform="w")
        for i, n in enumerate(("主日", "一", "二", "三", "四", "五", "六")):
            app.label(g, n, 1, True, fg=SEAL if not i else SOFT, anchor="center").grid(row=0, column=i, sticky="ew", pady=(0, S(4)))
        self.b = [app.btn(g, "", lambda i=i: self.choose(self.days[i]), "plain", "", "d") for i in range(42)]
        for i, x in enumerate(self.b):
            x.grid(row=1 + i // 7, column=i % 7, sticky="nsew", padx=S(3), pady=S(3))
        self.draw()
        self.show()

    def turn(self, n):
        self.to(ym_move(self.ym, n))

    def to(self, ym):
        self.ym = ym
        self.draw()

    def draw(self):
        y, m, today = int(self.ym[:4]), int(self.ym[5:]), dt.date.today().isoformat()
        self.t.configure(text=f"{y}年{m}月")
        first = dt.date(y, m, 1)
        lead, n = (first.weekday() + 1) % 7, int(month_end(self.ym)[8:])
        self.days = {i: f"{self.ym}-{i - lead + 1:02d}" for i in range(lead, lead + n)}
        for i, b in enumerate(self.b):
            d = self.days.get(i)
            if d:
                b.configure(text=str(int(d[8:])), style=self.app.skin("on" if d == self.now else "gold" if d == today else "bad" if i % 7 == 0 else "plain", BG, "d"))
                b.grid()
            else:
                b.grid_remove()

    def choose(self, day):
        self.close()
        self.back(day)


class MonthWin(Win):
    """选月份：一年十二个月，按一下就到"""

    def __init__(self, app, ym, back, over=None, every=False):
        super().__init__(app, "选月份", 620, 500, over=over)
        S = self.S
        self.back, self.now, self.y, self.have = back, ym, int(ym[:4]), None if every else {*self.book.months(), app.today_ym, ym}
        self.band("要看哪一个月？" if not every else "哪一个月？", PLUM, "month")
        b = tk.Frame(self, bg=BG)
        b.pack(side="bottom", fill="x", padx=S(24), pady=S(14))
        app.btn(b, "这个月", lambda: self.choose(app.today_ym), "soft").pack(side="left")
        app.btn(b, "上个月", lambda: self.choose(ym_move(app.today_ym, -1)), "soft").pack(side="left", padx=S(8))
        app.btn(b, "不改了", self.close).pack(side="right")
        t = tk.Frame(self, bg=BG)
        t.pack(pady=(S(14), S(6)))
        app.btn(t, "", lambda: self.turn(-1), "plain", "left").pack(side="left")
        self.t = app.label(t, "", 9, True, fg=DEEP, width=8, anchor="center", brush=True)
        self.t.pack(side="left", padx=S(8))
        app.btn(t, "", lambda: self.turn(1), "plain", "right").pack(side="left")
        g = tk.Frame(self, bg=BG)
        g.pack(fill="both", expand=True, padx=S(24))
        g.columnconfigure((0, 1, 2, 3), weight=1, uniform="m")
        g.rowconfigure((0, 1, 2), weight=1, uniform="m")
        self.b = [app.btn(g, f"{i + 1}月", lambda i=i: self.choose(f"{self.y}-{i + 1:02d}"), "plain", "", "t") for i in range(12)]
        for i, x in enumerate(self.b):
            x.grid(row=i // 4, column=i % 4, sticky="nsew", padx=S(4), pady=S(4))
        self.draw()
        self.show()

    def turn(self, n):
        self.y += n
        self.draw()

    def draw(self):
        self.t.configure(text=f"{self.y}年")
        for i, b in enumerate(self.b):
            ym = f"{self.y}-{i + 1:02d}"
            b.configure(style=self.app.skin("on" if ym == self.now else "plain", BG, "t"), state="normal" if self.have is None or ym in self.have else "disabled")

    def choose(self, ym):
        self.close()
        self.back(ym)


class NameWin(Win):
    """以前写过的名字：按一下就填好"""

    def __init__(self, app, over, typ, back):
        super().__init__(app, "名字", 780, 640, over=over)
        S = self.S
        self.back, self.names = back, self.book.who(typ, "", 200)
        self.band("从谁收到？" if typ == "in" else "付给谁？", PLUM, "person")
        t = tk.Frame(self, bg=BG)
        t.pack(fill="x", padx=S(24), pady=(S(12), S(4)))
        app.label(t, "写几个字来找也可以：", fg=SOFT).pack(side="left")
        self.q = tk.StringVar()
        app.entry(t, self.q, 1).pack(side="left", fill="x", expand=True)
        app.btn(t, "不改了", self.close, "plain", size="s").pack(side="right", padx=(S(10), 0))
        self.sc = Scroll(self)
        self.sc.pack(fill="both", expand=True, padx=S(24), pady=(S(6), S(14)))
        self.t = Taps(app, self.sc.body, self.wide - S(80), self.choose, size="")
        self.t.put(self.sc.body)
        self.none = app.label(self.sc.body, "没有这个名字。请关掉这个窗口，自己写。", 1, fg=SOFT)
        self.fill()
        self.q.trace_add("write", lambda *a: self.fill())
        self.show()

    def fill(self):
        q = self.q.get().strip().lower()
        xs = [n for n in self.names if q in n.lower()]
        self.t.fill(xs)
        if xs:
            self.none.pack_forget()
        else:
            self.none.pack(anchor="w", pady=self.S(10))
        self.sc.wheel()
        self.sc.cv.yview_moveto(0)

    def choose(self, n):
        self.close()
        self.back(n)


class RecentWin(Win):
    """付款单：从账本里选一笔，不用再写一次"""

    def __init__(self, app, over, back):
        super().__init__(app, "选一笔", 900, 720, over=over)
        S = self.S
        self.back = back
        self.band("要做哪一笔的付款单？", PLUM, "book")
        t = tk.Frame(self, bg=BG)
        t.pack(fill="x", padx=S(24), pady=(S(12), S(4)))
        app.label(t, "写几个字来找也可以：", fg=SOFT).pack(side="left")
        self.q = tk.StringVar()
        app.entry(t, self.q, 1).pack(side="left", fill="x", expand=True)
        app.btn(t, "不改了", self.close, "plain", size="s").pack(side="right", padx=(S(10), 0))
        self.sc = Scroll(self)
        self.sc.pack(fill="both", expand=True, padx=S(10), pady=(S(4), S(12)))
        self.fill()
        self.q.trace_add("write", lambda *a: self.fill())
        self.show()

    grid_ = PickWin.grid_

    def fill(self):
        q = self.q.get().strip().lower()
        for c in self.sc.body.winfo_children():
            c.destroy()
        rows = [r for r in self.book.all() if r["type"] == "out" and r["cat"] != MOVE]
        rows.sort(key=lambda r: (r["date"], r["id"]), reverse=True)
        rows = [r for r in rows if not q or q in f"{self.book.label(r)} {r['cat']} {r['party']} {show_day(r)} {rm(r['amount'])}".lower()][:24]
        if rows:
            self.grid_([("", self.book.label(r), "    ".join(x for x in ("RM " + rm(r["amount"]), show_day(r), r["party"], r["fund"] if r["fund"] != MAIN else "") if x), lambda r=r: self.choose(r), "plain") for r in rows], 400, True)
        else:
            self.app.label(self.sc.body, "没有找到。" if q else "账本里还没有支出。", 1, fg=SOFT).pack(anchor="w", padx=self.S(14), pady=self.S(10))
        self.sc.wheel()
        self.sc.cv.yview_moveto(0)

    def choose(self, r):
        self.close()
        self.back(r)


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
        q = tk.Frame(d, bg=BG)
        q.pack(fill="x")
        app.btn(q, "日历", lambda: self.pick_day(self.v["date"]), "gold", "month", "s").pack(side="right", padx=(S(6), 0))
        e = app.entry(q, self.v["date"], 1, width=9)
        e.pack(side="left", fill="x", expand=True)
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
        self.tc = Taps(app, f, inner, self.chose, "常用的：")             # 按一下就选好，不用打字
        self.tw = Taps(app, f, inner, self.v["what"].set, "以前写过：")
        self.tp = Taps(app, f, inner, self.v["party"].set)
        self.lc = self.put(3, 0, "做什么用的", "cat", c, 2, focus=self.cb, under=self.tc)
        self.lw = self.put(4, 0, "写清楚", "what", app.entry(f, self.v["what"], 1), 2, under=self.tw)
        self.fund = Chips(app, f, self.v["fund"], self.funds(), inner, "s", self.refund)
        self.put(5, 0, "哪一本账", "fund", self.fund, 2, focus=self.fund)
        self.lp = self.put(6, 0, "付给谁", "party", app.entry(f, self.v["party"], 1), 2, under=self.tp)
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

    def put(self, row, col, text, key, widget, span=1, focus=None, under=None):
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
        if under is not None:
            under.put(b)
        b.grid(row=row, column=col, columnspan=span, sticky="new", padx=(0, S(8)) if col == 0 and span == 1 else (S(8), 0) if col else 0, pady=S(4))
        self.w[key] = focus or widget
        return l

    def hints(self):
        """可以按的字：常用的、这个用途以前写过的、以前的名字"""
        t, c = self.v["type"].get(), self.v["cat"].get()
        cats = self.book.cats(t, self.v["fund"].get() or MAIN)
        self.tc.fill([] if c else [x for x in self.book.often(t) if x in cats][:6])
        self.tw.fill(self.book.wrote(c, t) if c else [])
        who = self.book.who(t, c, 6)
        self.tp.fill(who[:5], ("更多名字", lambda: NameWin(self.app, self, self.v["type"].get(), self.v["party"].set)) if len(who) > 5 else None)
        self.sc.wheel()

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
        self.hints()
        self.cb.configure(text=(f"{c}" + (f"   （{head}{'：' + sub if sub else ''}）" if c != MOVE else "")) if c else "还没有选，按这里", style=self.app.skin("soft" if c else "gold", BG))
        hint = GUIDE.get(c, ("", ""))[1] if "GUIDE" in globals() else ""
        self.lw.configure(text="写清楚" + ("（可以不写）" if c and not own else f"（例如：{hint}）" if hint else "（买了什么、为什么）" if self.v["type"].get() == "out" else ""))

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
        self.date, self.a, self.e, self.o, self.none, self.wrote = tk.StringVar(), {}, {}, {}, set(), {}
        app.label(f, "哪一天", 1, True, fg=DEEP).grid(row=0, column=0, sticky="w", pady=S(6), padx=(0, S(16)))
        d = tk.Frame(f, bg=BG)
        d.grid(row=0, column=1, columnspan=3, sticky="ew", pady=S(6))
        app.entry(d, self.date, 1, width=13).pack(side="left")
        for text, day in self.days():
            app.btn(d, text, lambda day=day: self.date.set(show_date(day)), "soft", size="q").pack(side="left", padx=(S(6), 0))
        app.btn(d, "日历", lambda: self.pick_day(self.date), "gold", "month", "q").pack(side="left", padx=S(6))
        tk.Frame(f, bg=LINE, height=S(2)).grid(row=1, column=0, columnspan=4, sticky="ew", pady=S(8))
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

    def line(self, i, cat, hint="", value="", opts=(), did=""):
        """一样东西一行：名称、上次的数目、写数目的格子。opts：可以按的（字，数目），不用打字。did：这个月已经写了多少"""
        S, app, f = self.S, self.app, self.f
        x = tk.Frame(f, bg=BG)
        x.grid(row=i, column=0, sticky="w", pady=S(4), padx=(0, S(16)))
        app.label(x, cat, 1, True).pack(anchor="w")
        if hint:
            app.label(x, hint, -2, fg=SOFT).pack(anchor="w")
        v = self.a[cat] = tk.StringVar(value=value)
        self.o[cat] = []
        for text, sen in opts:                          # 第一格「跟上次一样」，第二格「没有付」
            b = app.btn(f, text, lambda sen=sen: self.tap(cat, sen), "soft", size="s")
            b.grid(row=i, column=2 if sen else 3, sticky="ew", padx=(S(8), 0))
            self.o[cat].append((b, sen))
        e = app.entry(f, v, 3, True, justify="right", width=8)
        e.grid(row=i, column=1, sticky="ew", pady=S(4))
        v.trace_add("write", lambda *x: (self.none.discard(cat) if v.get().strip() else None, self.mark(cat), self.total()))
        self.e[cat] = e
        self.mark(cat)
        if did:                                         # 写过了就不用再写，才不会写两次
            row = [e, *(b for b, _ in self.o[cat])]
            for w in row:
                w.grid_remove()
            t = app.label(f, "写好了  " + did, 1, True, fg=GOOD)
            t.grid(row=i, column=1, sticky="e", padx=S(11), pady=S(9))
            more = app.btn(f, "再写一笔", lambda: self.again(cat), "plain", size="s")
            more.grid(row=i, column=2, columnspan=2, sticky="e", padx=(S(8), 0))
            self.wrote[cat] = ([t, more], row)
        elif self.first_ is None:
            self.first_ = e
        return e

    def again(self, cat):
        """写过了，还要再写一笔：把格子拿出来"""
        if cat in self.wrote:
            old, row = self.wrote.pop(cat)
            for w in old:
                w.destroy()
            for w in row:
                w.grid()
            self.e[cat].focus_set()

    def tap(self, cat, sen):
        """按了「没有付」或「跟上次一样」"""
        if sen:
            self.none.discard(cat)
        else:
            self.none.add(cat)
        self.a[cat].set(sen)
        self.mark(cat)

    def mark(self, cat):
        """现在是哪一个，就变深色"""
        now = self.a[cat].get().strip()
        for b, sen in self.o[cat]:
            b.configure(style=self.app.skin("on" if (now == sen if sen else cat in self.none and not now) else "soft", BG, "s"))

    touch = EditWin.touch

    def now(self):
        return {"date": self.date.get(), "a": {k: v.get() for k, v in self.a.items()}, "none": sorted(self.none)}

    def put(self, v):
        self.date.set(v["date"])
        self.none = set(v.get("none", ()))
        for k, x in v["a"].items():
            if k in self.a:
                if x.strip():
                    self.again(k)
                self.a[k].set(x)
                self.mark(k)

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
        now: dict = {}                                  # 这个月已经写了的
        for r in self.book.all():
            if r["date"][:7] == day[:7] and r["type"] == "out" and r["fund"] == MAIN:
                now[r["cat"]] = now.get(r["cat"], 0) + r["amount"]
        for i, c in enumerate(USUAL, 2):
            x, last = self.book.last_of(c, day[:7] + "-01"), ""
            hint = "这个月写过了" if c in now else "" if c in SAME else "看着单子写"
            if x and c not in now:
                last, hint = rm(x[1][0]) if c in SAME else "", f"{int(x[0][5:])}月是 " + "、".join(rm(v) for v in x[1][:3])
            self.line(i, c, hint, last, [*([("跟上次一样", last)] if last else []), ("没有付", "")], rm(now[c]) if c in now else "")
        app.label(self.f, "薪资、租金这些每个月一样的，已经照上次的填好。请看一看，不一样就改数目；没有付的，按「没有付」。", fg=SOFT, wraplength=self.wide - S(60)).grid(row=20, column=0, columnspan=4, sticky="w", pady=S(8))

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
        super().__init__(app, "付款单", 760, 690)
        S = self.S
        self.band("付款单  Payment Voucher", PLUM, "print")
        bar = tk.Frame(self, bg=BG)
        bar.pack(side="bottom", fill="x", padx=S(24), pady=S(12))
        app.btn(bar, "做好付款单，打开来打印", self.go, "main", "print").pack(side="left")
        app.btn(bar, "关掉", self.close).pack(side="right")
        self.err = app.label(self, "", 0, True, fg=BAD, wraplength=self.wide - S(50))
        if r is None:                                   # 写过的不用再写一次
            t = tk.Frame(self, bg=CREAM)
            t.pack(fill="x")
            app.label(t, "账本里写过的，不用再写一次：").pack(side="left", padx=(S(24), S(8)), pady=S(9))
            app.btn(t, "从账本里选", lambda: RecentWin(app, self, self.take), "gold", "book", "s").pack(side="left")
        self.sc = Scroll(self)
        self.sc.pack(fill="both", expand=True)
        f = tk.Frame(self.sc.body, bg=BG)
        f.pack(fill="x", padx=S(24), pady=S(12))
        f.columnconfigure(1, weight=1)
        self.r = r
        r = r or dict(BLANK, date=dt.date.today().isoformat(), pay="现金")
        self.v = {"party": tk.StringVar(value=r["party"]), "date": tk.StringVar(value=show_date(r["date"])), "what": tk.StringVar(value=r["what"] or r["cat"]), "amount": tk.StringVar(value=rm(r["amount"]) if r["amount"] else ""), "pay": tk.StringVar(value=r["pay"] or "现金")}
        for i, (k, t) in enumerate((("party", "付给谁"), ("date", "日期"), ("what", "做什么用的"), ("amount", "多少钱（RM）"))):
            app.label(f, t, 1, True, fg=DEEP).grid(row=i, column=0, sticky="nw", padx=(0, S(16)), pady=S(12))
            h = tk.Frame(f, bg=BG)
            h.grid(row=i, column=1, sticky="ew", pady=S(5))
            if k == "date":
                app.btn(h, "日历", lambda: self.pick_day(self.v["date"]), "gold", "month", "s").pack(side="right", padx=(S(8), 0))
            e = app.entry(h, self.v[k], 1)
            e.pack(side="left" if k == "date" else "top", fill="x", expand=True)
            if k == "party":
                e.focus_set()
                p, who = Taps(app, h, self.wide - S(250), self.v["party"].set), self.book.who("out", r["cat"], 5)
                p.fill(who[:4], ("更多名字", lambda: NameWin(app, self, "out", self.v["party"].set)) if len(who) > 4 else None)
                p.put(h)
        app.label(f, "怎样付钱", 1, True, fg=DEEP).grid(row=5, column=0, sticky="nw", padx=(0, S(16)), pady=S(6))
        Chips(app, f, self.v["pay"], PAYS[1:6], self.wide - S(230)).grid(row=5, column=1, sticky="w", pady=S(6))
        self.also = tk.StringVar(value="不用")
        if self.r is None:
            app.label(f, "也写进账本吗", 1, True, fg=DEEP).grid(row=6, column=0, sticky="w", padx=(0, S(16)), pady=S(6))
            Chips(app, f, self.also, ["不用", "要，等一下写"], self.wide - S(230)).grid(row=6, column=1, sticky="w", pady=S(6))
        app.label(f, "跟教会原来的格式一样，有教会的标志，大写的数目也会写好。打印出来，再请批准的人和收钱的人签名。", fg=SOFT, wraplength=self.wide - S(60)).grid(row=7, column=0, columnspan=2, sticky="w", pady=S(6))
        self.sc.wheel()
        self.show()

    def take(self, r):
        """从账本里选了一笔：照着重新打开"""
        app = self.app
        self.close()
        VoucherWin(app, r)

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
        app, also = self.app, self.also.get() != "不用"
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
        super().__init__(app, "先休息", 680, 500)
        S, book, day = self.S, app.book, dt.date.today().isoformat()
        self.configure(bg=PLANE)
        self.band("都存好了，放心去休息", PLUM, "cup")
        b = tk.Frame(self, bg=PLANE)
        b.pack(side="bottom", fill="x", padx=S(24), pady=S(16))
        app.btn(b, "关掉程序", lambda: (self.close(), app.leave()), "main", "off").pack(side="left")
        app.btn(b, "继续做", self.close).pack(side="left", padx=S(10))
        tk.Label(self, image=app.hills(self.wide), bg=PLANE, bd=0).pack(side="bottom", fill="x")
        n = sum(x["at"][:10] == day and x["act"] in ("新增", "确认") for x in book.history())
        if n:
            app.label(self, f"今天已经写好 {n} 笔。", 1).pack(anchor="w", padx=S(24), pady=(S(14), 0))
        half_ = [d for d in book.drafts() if d["kind"] != "review"]
        left = [(len(book.all("review")), "张等你检查"), (len(half_), "样写到一半"), (len(book.unread()), "张照片还没有读")]
        text = "\n".join(f"•  {n} {t}" for n, t in left if n)
        app.label(self, "还没做完的：\n" + text if text else "没有做到一半的事。", 1, wraplength=self.wide - S(50)).pack(anchor="w", padx=S(24), pady=S(10))
        app.label(self, "下次打开程序，在「首页」接着做。", fg=SOFT, wraplength=self.wide - S(50)).pack(anchor="w", padx=S(24), pady=S(4))
        if book.get("usb_at", "") < (dt.date.today() - dt.timedelta(days=30)).isoformat():       # 一个月没有复制到 U 盘
            app.btn(b, "复制到 U 盘", lambda: (self.close(), app.usb()), "gold", "folder").pack(side="right")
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
        ops.append(("line", [(zero, S(2)), (zero, S(2) + row * len(cells))], "#CDBB94", 1))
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
                ops.append(("line", [(left, Y(t)), (w, Y(t))], "#CDBB94" if t == 0 else "#EFE6D2", 1))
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
                xs = [(f"全部装，下载 {gb(both)}", lambda: self.go(True), "gold")] if can else []
                if size:
                    xs.append((f"只装声音，{gb(size)}", lambda: self.go(False), "soft" if can else "gold"))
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
            ws = [w for w in (ws if isinstance(ws, (list, tuple)) else [ws]) if w is not None and w.winfo_exists() and w.winfo_ismapped()]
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

    def pop(self):
        """关掉最上面的示范窗口，回到前一个"""
        w = self.wins.pop()
        if w.winfo_exists():
            w.close()
        self.win = self.wins[-1] if self.wins else None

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
            {"at": lambda d: next((b for b, sen in d.win.o["师母薪资"] if not sen), None), "say": "这个月没有付的，就按「没有付」。"},
            {"at": lambda d: d.win.e.get("教会电费"), "say": "水费和电费每个月不一样，看着单子写。"},
            {"at": lambda d: find_w(d.win, "存起来"), "say": "看过没有错，按「存起来」，全部一次写好。"},
            {"do": _home, "at": _tile("usual"), "say": "就是这样，一个月做一次就好。"}]


def _demo_new():
    new = lambda d: EditWin(d.app, dict(BLANK, date=dt.date.today().isoformat(), fund=MAIN))
    return [{"do": _home, "at": _tile("new"), "say": "没有照片，想自己写，就按「自己写一笔」。"},
            {"do": lambda d: (d.open(lambda: new(d)), d.typing(d.win.v["amount"], "68.00")), "at": lambda d: d.win.w["amount"], "say": "先写多少钱。比如说六十八块。"},
            {"at": lambda d: d.win.w["date"].master.master, "say": "再看哪一天。可以按「今天」、「昨天」，或者按「日历」，自己选一天。"},
            {"at": lambda d: d.win.cb.master, "say": "这里选做什么用的。按下去。"},
            {"do": lambda d: d.open(lambda: PickWin(d.app, d.win, "out", MAIN, "", lambda c: None)), "at": lambda d: find_w(d.win, "节日和活动").master, "say": "先按一大类。比如说买圣诞节的装饰，就按「节日和活动」。"},
            {"do": lambda d: d.win.look("节日和活动"), "at": lambda d: find_w(d.win, "圣诞节").master, "say": "再按「圣诞节」，就选好了。"},
            {"do": lambda d: (d.pop(), d.win.chose("圣诞节"), d.typing(d.win.v["what"], "圣诞节装饰")), "at": lambda d: d.win.w["what"], "say": "写清楚买了什么。以前写过的字，会出现在下面，按一下就好。"},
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
            {"do": lambda d: d.open(lambda: VoucherWin(d.app)), "at": lambda d: find_w(d.win, "从账本里选"), "say": "账本里已经写了的，按这里选，就不用再写一次。"},
            {"do": lambda d: d.typing(d.win.v["what"], "圣诞节装饰"), "at": lambda d: find_w(d.win, "付给谁"), "say": "没有写过的，就写付给谁、做什么用的，还有多少钱。"},
            {"do": lambda d: d.typing(d.win.v["amount"], "68"), "at": lambda d: find_w(d.win, "多少钱"), "say": "大写的数目不用自己写，它会写好。"},
            {"at": lambda d: find_w(d.win, "做好付款单"), "say": "按这里，就会打开付款单，可以打印出来，请人签名。"},
            {"do": _home, "at": _tile("voucher"), "say": "就是这样。"}]


def _demo_month():
    return [{"do": _go("每月报告"), "at": lambda d: d.app.nav["每月报告"], "say": "月底的时候，按左边的「每月报告」。"},
            {"at": lambda d: d.app.mT, "say": "先看是不是要的那个月。要换月份，就按这里，会出现十二个月。"},
            {"do": lambda d: glide(d.app.mS.cv, 99999), "at": lambda d: d.app.mS, "say": "下面就是这个月收到和用掉的钱。最下面的「现在剩下」，要跟银行里的钱一样。"},
            {"at": lambda d: find_w(d.app.pages["每月报告"], "给牧师看"), "say": "按「给牧师看」，整个月的账会写成很大的字，牧师站远一点也看得见。"},
            {"at": lambda d: find_w(d.app.pages["每月报告"], "做成 Excel"), "say": "没有错，就按「做成 Excel」。打开以后可以打印，请人签名。"}]


def _demo_chart():
    return [{"do": _go("图表"), "at": lambda d: d.app.nav["图表"], "say": "想看图，就按左边的「图表」。"},
            {"at": lambda d: find_w(d.app.pages["图表"], "加一个图表"), "say": "按「加一个图表」，会出现很多张图。"},
            {"do": lambda d: d.open(lambda: GalleryWin(d.app)), "at": lambda d: next((w for w in d.win.sc.body.winfo_children()[0].winfo_children() if isinstance(w, PicButton)), None), "say": "想看哪一种，就按哪一张。图里的数目，就是你自己的账。"},
            {"do": lambda d: d.shut(), "at": lambda d: find_w(d.app.pages["图表"], "做成 Excel"), "say": "选好的图，做成 Excel 的时候，会放在「图表」那一页。"}]


def _demo_fix():
    return [{"do": _go("账本"), "at": lambda d: d.app.nav["账本"], "say": "写错了不用怕。先按左边的「账本」。"},
            {"at": lambda d: d.app.bL, "say": "找到那一笔，点两下，就会打开。改好再按「存起来」。"},
            {"at": lambda d: find_w(d.app.pages["账本"], "按用途找"), "say": "找不到的话，按「按用途找」，选是做什么用的，全部月份都会出来。"},
            {"at": lambda d: find_w(d.app.pages["账本"], "找："), "say": "也可以在这里写店名或数目，它会帮你找。"}]


def _demo_undo():
    return [{"do": _go("记录"), "at": lambda d: d.app.nav["记录"], "say": "删错了，或者改错了，按左边的「记录」。"},
            {"at": lambda d: d.app.gL, "say": "每一天做了什么，这里都有。点一下那一行。"},
            {"at": lambda d: d.app.gD, "say": "下面就会出现按钮，可以把那一笔拿回来，或者改回原来的样子。"}]


def _demo_rest():
    return [{"do": _home, "at": lambda d: find_w(d.app, "先休息"), "say": "累了就按「先休息」。写到一半的会自己存好，不会不见。"},
            {"say": "下次打开程序，在首页按「继续写」，就可以接着做。"}]


def _demo_backup():
    return [{"do": _go("设置"), "at": lambda d: d.app.nav["设置"], "say": "先把 U 盘插进电脑，再按左边的「设置」。"},
            {"do": lambda d: d.app.set_part("复制到 U 盘"), "at": lambda d: d.app.parts["复制到 U 盘"][0], "say": "按「复制到 U 盘」。"},
            {"at": lambda d: find_w(d.app.pages["设置"], "现在复制"), "say": "再按「现在复制」，全部的账、照片和报告，都会放进 U 盘。每个月做一次就好。"}]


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


class PastorWin(Win):
    """给牧师看：一个月的账，写在一幅打开的卷轴上，字很大，站远一点也看得见"""

    def __init__(self, app):
        super().__init__(app, "给牧师看", 1500, 900)
        S = self.S
        self.ym, self.w = app.ym, 0
        self.configure(bg=DEEP)
        b = tk.Frame(self, bg=DEEP)
        b.pack(side="bottom", pady=(0, S(14)))
        app.btn(b, "上个月", lambda: self.turn(-1), "plain", "left").pack(side="left")
        app.btn(b, "下个月", lambda: self.turn(1), "plain", "right").pack(side="left", padx=S(10))
        if hasattr(app, "read_out"):
            app.btn(b, "读给我听", lambda: app.read_out(month_story(self.book, self.ym)), "gold", "sound").pack(side="left")
        app.btn(b, "看好了", self.close, "plain", "check").pack(side="left", padx=S(10))
        self.cv = tk.Canvas(self, bg=DEEP, highlightthickness=0, bd=0)
        self.cv.pack(fill="both", expand=True)
        self.cv.bind("<Configure>", lambda e: self.draw())
        self.bind("<Left>", lambda e: self.turn(-1))
        self.bind("<Right>", lambda e: self.turn(1))
        try:                                            # 放到最大
            self.state("zoomed") if os.name == "nt" else self.attributes("-zoomed", True)
        except tk.TclError:
            pass
        self.show()

    def turn(self, n):
        ym = ym_move(self.ym, n)
        have = self.book.months() or [self.ym]
        if min(have) <= ym <= max(max(have), self.app.today_ym):
            self.ym = ym
            self.draw()

    def close(self):
        if hasattr(self.app, "hush"):
            self.app.hush()
        super().close()

    def draw(self):
        c, app, W, H = self.cv, self.app, self.cv.winfo_width(), self.cv.winfo_height()
        if W < 300 or H < 200:
            return
        c.delete("all")
        k = min(W / 1500, H / 780)                      # 字跟着窗口放大
        px = lambda n: -max(9, round(n * k))
        word, num, ink = (app.family, px(34)), (app.family, px(40), "bold"), lambda n: (app.brush, px(n)) if app.brush else (app.family, px(n * 0.8), "bold")
        x0, x1, y0, y1 = W / 2 - 660 * k, W / 2 + 660 * k, H / 2 - 335 * k, H / 2 + 350 * k
        # 卷轴：织锦的边、宣纸、左右两根轴
        c.create_rectangle(x0, y0, x1, y1, fill="#B99A5B", width=0)
        for i in range(int((x1 - x0) / (44 * k)) + 1):  # 织锦上的花纹
            for y in (y0 + 13 * k, y1 - 13 * k):
                x = min(x1 - 10 * k, x0 + (22 + i * 44) * k)
                c.create_polygon(x, y - 7 * k, x + 7 * k, y, x, y + 7 * k, x - 7 * k, y, fill="#D9BE82", width=0)
        c.create_rectangle(x0, y0 + 26 * k, x1, y1 - 26 * k, fill=PLANE, width=0)
        im = app.hills(x1 - x0)
        c.create_image((x0 + x1) / 2, y1 - 26 * k, anchor="s", image=im)
        for x in (x0, x1):
            for d, col in ((25, "#4A2C17"), (19, "#7A4B28"), (10, "#A06A3A"), (4, "#C08A52")):
                c.create_rectangle(x - d * k, y0 - 12 * k, x + d * k, y1 + 12 * k, fill=col, width=0)
            for y, s in ((y0 - 12 * k, -1), (y1 + 12 * k, 1)):
                c.create_rectangle(x - 16 * k, y, x + 16 * k, y + s * 16 * k, fill=RIM, width=0)
                c.create_oval(x - 20 * k, y + s * 10 * k, x + 20 * k, y + s * 28 * k, fill=RIM, width=0)
        recs = self.book.all()
        R = self.book.sheet(self.ym, recs)
        c.create_text(W / 2, y0 + 88 * k, text=f"{int(self.ym[:4])}年{int(self.ym[5:])}月  教会账", font=ink(72), fill=DEEP)
        c.create_line(x0 + 90 * k, y0 + 140 * k, x1 - 90 * k, y0 + 140 * k, fill=RIM, width=max(1, 2 * k))
        # 左边：这个月的钱
        low = sum(x[1] for x in R["low"])
        rows = [("上个月剩下", R["last"], INK), ("这个月收到", R["in"], PLUM), ("这个月用掉", R["out"], "#8A5A00"), *([("定期存款和其他", low, INK)] if low else [])]
        a, b, y = x0 + 80 * k, W / 2 - 40 * k, y0 + 192 * k
        for t, v, col in rows:
            c.create_text(a, y, text=t, font=word, fill=INK, anchor="w")
            c.create_text(b, y, text=rm(v), font=num, fill=col if v >= 0 else BAD, anchor="e")
            y += (66 if len(rows) < 4 else 56) * k
        c.create_rectangle(a - 18 * k, y - 16 * k, b + 18 * k, y + 82 * k, fill=CREAM, outline=SEAL, width=max(2, 3 * k))
        c.create_text(a, y + 33 * k, text="现在还有", font=ink(46), fill=DEEP, anchor="w")
        c.create_text(b, y + 33 * k, text="RM " + rm(R["grand"]), font=(app.family, px(52), "bold"), fill=DEEP if R["grand"] >= 0 else BAD, anchor="e")
        if R["bal"]:
            c.create_text((a + b) / 2, y + 112 * k, text=f"这个月用掉的比收到的多，多用了 {rm(-R['bal'])}" if R["bal"] < 0 else f"这个月收到的够用，多出 {rm(R['bal'])}", font=(app.family, px(25), "bold"), fill=BAD if R["bal"] < 0 else GOOD)
        # 右边：钱用在哪里
        use: dict = {}
        for p in R["parts"]:
            if p["type"] == "out":
                n = part_name(p["head"], p["sub"])
                use[n] = use.get(n, 0) + p["sum"]
        top = sorted(use.items(), key=lambda x: -x[1])
        if len(top) > 5:
            top = top[:4] + [("其余的", sum(v for _, v in top[4:]))]
        a, b, y = W / 2 + 60 * k, x1 - 80 * k, y0 + 186 * k
        c.create_text(a, y, text="钱用在哪里", font=ink(46), fill=DEEP, anchor="w")
        y += 56 * k
        for n, v in top:
            c.create_text(a, y, text=n, font=(app.family, px(28)), fill=INK, anchor="w")
            c.create_text(b, y, text=rm(v), font=(app.family, px(30), "bold"), fill=INK, anchor="e")
            c.create_rectangle(a, y + 20 * k, a + (b - a) * v / max(1, top[0][1] if n != "其余的" else max(x[1] for x in top)), y + 28 * k, fill=GOLD, width=0)
            y += 62 * k
        if not top:
            c.create_text(a, y, text="这个月还没有写。", font=(app.family, px(28)), fill=SOFT, anchor="w")
        # 下面：每一本 Petty Cash
        rest = [x for x in self.book.pockets([r for r in recs if r["date"][:7] <= self.ym]) if x[0] != MAIN and (x[4] or x[2])]
        n = max(1, len(rest))
        for i, x in enumerate(rest):                    # 一块一块的小牌子，不会给后面的山挡住
            w = min((x1 - x0 - 110 * k) / n, 330 * k)
            at = (x0 + x1) / 2 + (i - n / 2) * w
            c.create_rectangle(at + 7 * k, y1 - 132 * k, at + w - 7 * k, y1 - 46 * k, fill=BG, outline=RIM, width=max(1, 1.5 * k))
            c.create_text(at + w / 2, y1 - 108 * k, text=x[0], font=(app.family, px(23)), fill=INK)
            c.create_text(at + w / 2, y1 - 72 * k, text=rm(x[4]), font=(app.family, px(30), "bold"), fill=INK if x[4] >= 0 else BAD)


def usb_drives():
    """插着的 U 盘：[(路径, 名称)]"""
    out = []
    if os.name == "nt":
        import ctypes
        k = ctypes.windll.kernel32
        bits = k.GetLogicalDrives()
        for i in range(3, 26):
            d = chr(65 + i) + ":\\"
            if bits >> i & 1 and k.GetDriveTypeW(d) == 2:                       # 2：可以拔出来的
                name = ctypes.create_unicode_buffer(64)
                k.GetVolumeInformationW(d, name, 64, None, None, None, None, 0)
                out.append((Path(d), f"{name.value or 'U 盘'}（{d[:2]}）"))
        return out
    me = os.environ.get("USER", "")
    for root in ("/Volumes", "/media/" + me, "/run/media/" + me):
        if os.path.isdir(root):
            out += [(p, p.name) for p in sorted(Path(root).iterdir()) if p.is_dir() and os.path.ismount(p) and os.access(p, os.W_OK)]
    return out


def usb_said(book):
    at = book.get("usb_at", "")
    return f"上一次：{show_date(at)}" if at else "还没有复制过。"


def pack_all(book_folder, to, tell):
    """把整个资料夹和程序放进一个 zip，写好再检查一次。返回（文件，多大）。账本用刚备份好的那一份，才不会抄到一半"""
    src, day = Path(book_folder), dt.date.today().isoformat()
    box = Path(to) / (APP + " 备份")
    box.mkdir(parents=True, exist_ok=True)
    new, tmp = box / f"{APP} {day}.zip", box / f"{APP} {day}.tmp"
    keep = src / BACKUPS / f"账目 {day}.db"
    files = [(keep, f"{APP}/账目.db")] + [(p, f"{APP}/{p.relative_to(src).as_posix()}") for p in sorted(src.rglob("*")) if p.is_file() and p.name not in ("账目.db", "账目.db-journal") and p.suffix != ".tmp"]
    files.append((Path(__file__).resolve(), Path(__file__).name))
    try:
        with open(tmp, "wb") as f:
            with zipfile.ZipFile(f, "w", zipfile.ZIP_DEFLATED, compresslevel=1) as z:
                for i, (p, n) in enumerate(files):
                    z.write(p, n, zipfile.ZIP_STORED if p.suffix.lower() in (".jpg", ".png", ".pdf", ".xlsx", ".docx") else None)
                    if i % 10 == 0:
                        tell(i / len(files) * 0.8)
            f.flush()
            os.fsync(f.fileno())
        with zipfile.ZipFile(tmp) as z:                 # 读一次，看有没有坏
            for i, n in enumerate(z.namelist()):
                with z.open(n) as f:
                    while f.read(1 << 20):
                        pass
                if i % 10 == 0:
                    tell(0.8 + i / len(files) * 0.2)
        os.replace(tmp, new)
    finally:
        if tmp.exists():
            tmp.unlink()
    for old in sorted(box.glob(f"{APP} 2*.zip"))[:-12]:                           # 最近 12 次就够
        old.unlink(missing_ok=True)
    return new, new.stat().st_size


class UsbWin(Win):
    """复制到 U 盘：插进去，按一下就好"""

    def __init__(self, app):
        super().__init__(app, "复制到 U 盘", 720, 500)
        S = self.S
        self.band("复制到 U 盘", GOLD, "folder")
        self.busy, self.seen, self.part = False, None, 0.0
        b = tk.Frame(self, bg=BG)
        b.pack(side="bottom", fill="x", padx=S(24), pady=S(16))
        self.out = app.btn(b, "关掉", self.close)
        self.out.pack(side="right")
        self.els = app.btn(b, "放去别的地方", self.other, "soft", "folder")
        self.els.pack(side="left")
        self.t = app.label(self, "", 3, True, fg=DEEP, wraplength=self.wide - S(50), brush=False)
        self.t.pack(anchor="w", padx=S(24), pady=(S(16), S(4)))
        self.s = app.label(self, "", fg=SOFT, wraplength=self.wide - S(50))
        self.s.pack(anchor="w", padx=S(24))
        self.f = tk.Frame(self, bg=BG)
        self.f.pack(anchor="w", padx=S(24), pady=S(14))
        self.p = ttk.Progressbar(self, maximum=1.0)
        self.show()
        self.look()

    def look(self):
        """有没有插 U 盘，一直看着"""
        if self.busy:
            self.p.configure(value=self.part)
        else:
            try:
                xs = usb_drives()
            except Exception:
                traceback.print_exc()
                xs = []
            if xs != self.seen:
                self.seen = xs
                for c in self.f.winfo_children():
                    c.destroy()
                self.t.configure(text="看到 U 盘了。按下面的按钮，就开始复制。" if xs else "请把 U 盘插进电脑。")
                self.s.configure(text="会把全部的账、照片、报告和这个程序，放进一个文件。\n" + usb_said(self.book))
                for d, n in xs:
                    self.app.btn(self.f, "复制到 " + n, lambda d=d, n=n: self.go(d, n), "main", "folder").pack(anchor="w", pady=self.S(4))
        self.after(400, self.look)

    def other(self):
        d = filedialog.askdirectory(parent=self, title="要放在哪里？")
        if d:
            self.go(Path(d), Path(d).name or d)

    def go(self, to, name):
        self.book.backup(again=True)                    # 先留一份完整的账本，再从那一份抄
        src, self.busy, self.part = self.book.folder, True, 0.0
        for c in self.f.winfo_children():
            c.destroy()
        for w in (self.els, self.out):
            w.configure(state="disabled")
        self.t.configure(text="正在复制，请不要拔出来……")
        self.s.configure(text="")
        self.p.pack(fill="x", padx=self.S(24), pady=self.S(6))

        def work():
            try:
                r, why = pack_all(src, to, lambda x: setattr(self, "part", x)), ""
            except Exception as e:
                traceback.print_exc()
                r, why = None, "U 盘不够位置，请换一个。" if getattr(e, "errno", 0) == 28 or getattr(e, "winerror", 0) == 112 else "写不进去。请看看 U 盘有没有插好，或者换一个。"
            self.app.done.put((self.end, None, (r, name), why))
        threading.Thread(target=work, daemon=True).start()

    def end(self, r, why):
        if not self.winfo_exists():
            return
        self.busy, (got, name) = False, r
        self.p.pack_forget()
        for w in (self.els, self.out):
            w.configure(state="normal")
        if not got:
            self.t.configure(text=why)
            self.after(3000, lambda: setattr(self, "seen", None))
            return
        self.book.put("usb_at", dt.date.today().isoformat())
        self.book.log("复制到 U 盘", what=f"{name}：{got[0].name}")
        self.seen = usb_drives()
        self.t.configure(text="复制好了，也检查过没有坏。")
        self.s.configure(text=f"{name} 里面的「{got[0].parent.name}」，一共 {max(1, got[1] >> 20)} MB。\n等 U 盘的灯不闪了，再拔出来，收在安全的地方。")
        if hasattr(self.app, "uT"):
            self.app.show_usb()

    def close(self):
        if not self.busy:
            super().close()


def desk_place():
    """桌面在哪里（有些电脑的桌面在 OneDrive 里）"""
    if os.name == "nt":
        import ctypes
        b = ctypes.create_unicode_buffer(600)
        if ctypes.windll.shell32.SHGetFolderPathW(None, 0x10, None, 0, b) == 0 and b.value:
            return Path(b.value)
    return Path.home() / "Desktop"


def desk_icon(name):
    """在桌面放一个图示，返回它的位置"""
    at, me, name = desk_place(), Path(__file__).resolve(), re.sub(r'[\\/:*?"<>|]', "", name)
    at.mkdir(parents=True, exist_ok=True)
    exe = Path(sys.executable)
    if os.name == "nt":
        n = exe.name.lower()                            # pythonw：没有黑色的窗口
        w = exe if n.startswith("pythonw") else exe.with_name(n.replace("python", "pythonw", 1))
        try:
            p = at / (name + ".lnk")
            win_link(p, w if w.exists() else exe, f'"{me}"', logo_ico(), me.parent)
            return p
        except Exception:                               # 做不到有标志的，就放一个普通的
            traceback.print_exc()
            p = at / (name + ".pyw")
            p.write_text(f"import runpy\nrunpy.run_path({str(me)!r}, run_name='__main__')\n", encoding="utf-8")
            return p
    if sys.platform == "darwin":
        p = at / (name + ".command")
        p.write_text(f'#!/bin/bash\nexec "{exe}" "{me}"\n', encoding="utf-8")
    else:
        p = at / (name + ".desktop")
        p.write_text(f'[Desktop Entry]\nType=Application\nName={name}\nExec="{exe}" "{me}"\nIcon={logo_ico()}\nTerminal=false\n', encoding="utf-8")
    p.chmod(0o755)
    return p


def logo_ico():
    """教会标志做成图示文件：只是缩小，四边留白，不改样子"""
    p, pics = big_dir() / "logo.ico", []
    for n in (256, 64, 48, 32):
        b = logo_png(round(n * 0.62))
        if not b:
            return ""
        w, h, rows = png_rows(b[0])
        white, x = b"\xff\xff\xff", max(0, (n - w) // 2)
        line = lambda r: white * x + r[:min(w, n) * 3] + white * (n - x - min(w, n))
        up = (n - h) // 2
        pics.append((n, png(n, n, (white * n) * up + b"".join(line(bytes(r)) for r in rows) + (white * n) * (n - up - h), 3)))
    head, at, data = struct.pack("<HHH", 0, 1, len(pics)), 6 + 16 * len(pics), b""
    for n, b in pics:
        head += struct.pack("<BBBBHHII", n % 256, n % 256, 0, 0, 1, 24, len(b), at + len(data))
        data += b
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_bytes(head + data)
    return str(p)


def win_link(at, target, args, icon, folder):
    """Windows 的捷径（IShellLinkW），中文的名称也可以"""
    import ctypes

    class GUID(ctypes.Structure):
        _fields_ = [("a", ctypes.c_ulong), ("b", ctypes.c_ushort), ("c", ctypes.c_ushort), ("d", ctypes.c_ubyte * 8)]
    guid = lambda n: ctypes.byref(GUID(n, 0, 0, (ctypes.c_ubyte * 8)(0xC0, 0, 0, 0, 0, 0, 0, 0x46)))
    ole, ptr, text = ctypes.windll.ole32, ctypes.c_void_p, ctypes.c_wchar_p

    def call(o, n, kinds, *a):
        table = ctypes.cast(o, ctypes.POINTER(ctypes.POINTER(ptr)))[0]
        r = getattr(ctypes, "WINFUNCTYPE")(ctypes.c_long, ptr, *kinds)(table[n])(o, *a)
        if r < 0:
            raise OSError(f"捷径 {n} {r & 0xFFFFFFFF:08x}")
    ole.CoInitialize(None)
    link, file = ptr(), ptr()
    if ole.CoCreateInstance(guid(0x21401), None, 1, guid(0x214F9), ctypes.byref(link)) < 0:
        raise OSError("捷径")
    try:
        call(link, 20, [text], str(target))
        call(link, 11, [text], args)
        call(link, 9, [text], str(folder))
        if icon:
            call(link, 17, [text, ctypes.c_int], icon, 0)
        call(link, 0, [ptr, ptr], guid(0x10B), ctypes.byref(file))
        call(file, 6, [text, ctypes.c_int], str(at), 1)
        call(file, 2, [])
    finally:
        call(link, 2, [])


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


def no_black():
    """Windows：按两下打开时会多一个黑色的窗口，不小心关掉它，程序也会跟着关。所以换成没有黑色窗口的 pythonw 重新打开"""
    try:
        import ctypes
        exe, k = Path(sys.executable), ctypes.windll.kernel32
        new, ids = exe.with_name(exe.name.lower().replace("python", "pythonw", 1)), (ctypes.c_ulong * 16)()
        if not exe.name.lower().startswith("python") or exe.name.lower().startswith("pythonw") or not new.exists():
            return False
        for pid in ids[:min(16, k.GetConsoleProcessList(ids, 16))]:
            h, name, n = k.OpenProcess(0x1000, False, pid), ctypes.create_unicode_buffer(600), ctypes.c_ulong(600)
            k.QueryFullProcessImageNameW(ctypes.c_void_p(h), 0, name, ctypes.byref(n))
            k.CloseHandle(ctypes.c_void_p(h))
            if not Path(name.value).name.lower().startswith("py"):                # 从 VS Code 或命令行打开的，照旧
                return False
        subprocess.Popen([str(new), os.path.abspath(__file__)], creationflags=0x00000008, close_fds=True)
        return True
    except Exception:
        return False


def main():
    if "--work" in sys.argv:
        return work(sys.argv[-1])
    if os.name == "nt" and no_black():
        return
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
