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
BRUSH_HAS = "—…、。「」一丁七万三上下不与世丙东丢两个中为主么乐乙九也书买了事二互五些交享亮亲人什今从他付仙以件任份休会传但位体何余作你使例保信修候做停偿像允先克免入全八六共关兴其具典养内再写冷准减几出分列刚删利别到制刷前剩力办功加动勾包匙医十千半华单占卡印历原去双取变口另只叫可台右号各同名后吗否听启告员周和品响哦哪喜嗯嘟器四回因团固图圆圈圣在地场址坏块基堂填墙增声备复外多够大天太头夹奉契好如始子字存学它安完定审客宣室家容密对寿小少就局屋屏工左己已市布师帛带帮常幕平年庆序应底店建开式张当录形影往很得微心志快念怀怎怕总恢恩息惠想意感慈慢懂成我或截户房所手才打执扫批找把报拍拜拿持指按捐换据掉排接插搜支收改放救教敬数整敷文料新方旁日旧时明星昨是普更最月有望期本机条来果查标样核格桌档检楚楷楼横次款歌止正步段母每比气水汽没油法注洁津活海消添清滤漆火灭点烦然照爱片牌牧物特献现理琴生用甲电画留疗白百的盘目直相看真着知码确示礼神票祷禄福私秋种租称程税空窍窗笔符第等答筹签算管箱类糕紧累红约线组细经结给络继续维缩缴网置美耀者而耳聊聚胎能脑自至色节花范茶草荣药薪蚁蛋行表袋装西要见规角计认让记讲许设诉诊试诗话诞详语说请读谁谢负账贴贷费资赞起超跑跟路跳身车转轮软载边过近还这进连退选途逗通速道那部都酒里重金钞钟钥钮钱银销错长门闪问间防院除险随隐零需青靠面音页项预题额风食餐饮饰饼首马鲜麦麻黄鼠！（），：？"      # 里面有的字；别的字用平常的字体
# 水墨画：这个程序自己画的
ART = {}
# hills
ART["hills"] = """\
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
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
    ("付款单怎样做", "付款单怎样做|payment voucher 怎样做|voucher 在哪里|要打印付款单", "在首页按「付款单」，写付给谁、多少钱，再按「做好付款单」。格式跟教会原来的一样，大写的数目也会写好。\n已经写进账本的，在「账本」点那一笔，再按「付款单」。", {}, ""),
    ("怎样备份", "怎样备份|电脑坏了怎么办|电脑坏了账会不见吗|资料会不会不见|怎样放进 usb|复制到 u 盘", "按「设置」，再按「打开资料夹」，把整个「教会账目」资料夹复制到 U 盘。每个月做一次。\n程序每天也会在「备份」里自动留一份，不过电脑坏了，就要靠 U 盘。", {}, "设置"),
    ("换电脑", "换电脑怎么办|搬去另一台电脑|新电脑怎样用|在两台电脑用", "1.  把「教会账目」资料夹复制到新电脑的「文档」里。\n2.  把「教会账目.py」也复制过去。\n3.  在新电脑安装 Python 3.14，再打开程序。\n两台电脑的账不会自动合在一起，所以只用一台来写。", {}, ""),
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
2.  按「每月固定开销」。一样的按「跟上次一样」，没有的按「没有付」，水电照单子写。
3.  按「每月报告」，看「现在剩下」跟银行的钱一样不一样。
4.  按「做成 Excel」，打印出来，请人签名。「给牧师看」那一页字最大。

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
        self.book_to(ym_move(self.bY, n))

    def book_to(self, ym):
        self.bAll, self.bY = False, ym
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
        self.mT = self.btn(t, "", lambda: MonthWin(self, self.ym, self.month_to), "plain", "", "t", width=11)
        self.mT.pack(side="left", padx=S(8))
        self.btn(t, "", lambda: self.month_step(1), "plain", "right").pack(side="left")
        self.btn(t, "做成 Excel", self.make_report, "gold", "sheet").pack(side="right")
        if hasattr(self, "speak"):
            self.btn(t, "读给我听", self.read_month, "plain", "sound").pack(side="right", padx=S(8))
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
        menu = tk.Frame(mid, bg=PLANE)                  # 左边：选要改什么；右边：只出现那一样
        menu.pack(side="left", fill="y", pady=S(4))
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
            tk.Label(x, text="这个月剩下 7,356.51", font=(self.family, round(self.base / self.zoom * z) + 2, "bold"), bg=BG, fg=INK).grid(row=i, column=1, sticky="w", padx=S(20))
        for more in ("set_phone", "set_voice"):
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

    def __init__(self, app, over, typ, fund, now, back):
        super().__init__(app, "做什么用的？", 1120, 790, over=over)
        S = self.S
        self.typ, self.fund, self.now, self.back, self.kind, self.first = typ, fund, now, back, None, ""
        self.band("这笔钱是从哪里来的？" if typ == "in" else "这笔钱是做什么用的？", GOLD if typ == "out" else PLUM, "find")
        t = self.top = tk.Frame(self, bg=BG)
        t.pack(fill="x", padx=S(24), pady=(S(12), S(2)))
        self.all_ = app.btn(t, "回去看全部", lambda: self.look(None), "main", "left", "s")
        self.ask_ = app.label(t, "写几个字来找也可以：", fg=SOFT)
        self.ask_.pack(side="left")
        self.q = tk.StringVar()
        e = app.entry(t, self.q, 1)
        e.pack(side="left", fill="x", expand=True)
        app.btn(t, "不改了", self.close, "plain", size="s").pack(side="right", padx=(S(10), 0))
        self.sc = Scroll(self)
        self.sc.pack(fill="both", expand=True, padx=S(10), pady=(S(4), S(10)))
        self.fill()
        self.q.trace_add("write", lambda *a: self.look(None))
        self.bind("<Return>", lambda e: self.first and self.choose(self.first))
        self.bind("<Escape>", lambda e: self.q.set("") if self.q.get() else self.look(None) if self.kind else self.close())
        self.show()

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
