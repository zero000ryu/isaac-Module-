#!/usr/bin/env python3
"""叫貨內容轉訂單：從 LINE 匯出的聊天記錄挑出「150萬扣」「個人扣」的叫貨，加上單價，輸出訂單 Excel。

用法
  雙擊（exe 或 .py）→ 選 LINE 匯出的聊天記錄 → 同一個資料夾會產生「叫貨訂單_日期.xlsx」
  程式旁邊（或聊天記錄旁邊）有這兩個檔就會自動使用：
    單價表.csv   兩欄「名稱,單價」；名稱是總表的分類（如 Healing）或型號開頭（如 PTCMK），型號優先
    修正.json    人工修正，格式見下面
  也可以用指令：
  python text_to_order.py 聊天記錄.txt [-o 訂單.xlsx] [--fix 修正.json]
      [--price implant=9500 --price hiossen=10000 --price healing=1100 --price coping=1400 --price analog=400 --price abutment=2000 --price screw=900 --price locator=3000]

處理方式
  - 一則訊息裡「150萬扣／扣個人」之後的品項都算那個帳戶，直到下一個標記或訊息結束
  - 分類：植體（Osstem、Hiossen 分開）、healing、coping（impression／transfer／GSTIM／GSTIS／GSPIM／GSPIS）、
    analog（GSTLA）；數位 analog（TSDLA）；其他料號依 ITEM_PRICES 定價，查不到的單價留白
  - 同一帳戶 7 天內後面的訊息完整包含前面那張單 → 視為重貼，只算後面那張，前面的列在「沒有計入」
  - 沒寫數量以 1 計，和其他不確定的地方一起寫在「檢查」欄並標黃

聊天裡完全沒寫「150萬扣／個人扣」時，自動改用不分帳戶的格式：
  - 自己發的每則叫貨分成 叫貨／借貨／換貨退貨／待確認，並帶出診所、寄送對象、醫師、患者、使用日
  - 旁邊有 折數表.csv（名稱,起始日,折數,折後單價）就多算折後價；名稱是分類或「配件」，折數填「含」＝含在植體組價
  - 修正檔的 kind {"行號": "借貨"} 可以改類型

修正檔（JSON，鍵是聊天記錄的行號；人工看過對話後的判斷寫在這裡）
  skip    {"行號": "原因"}            標記行 → 整張不算；品項行 → 那一行不算；沒寫帳戶的行 → 不算也不列出
  keep    [行號]                      自動判為重貼、但其實要算的單
  replace {"行號": [[分類, 品名, 數量], ...]}   用指定品項取代那一行
  add     {"行號": "150萬扣"}         沒寫標記、但要算進某帳戶的行（從那一行開始）；沒指定的自動算個人扣
  lines   {"行號": "日期|文字"}       那一行原本的內容；重新匯出後行號移動時用來重新對位，對不到就不套用並提醒
  note    {"行號": "說明"}            加到「檢查」欄（標記行 → 整張；品項行 → 那一行）
"""
import argparse
import csv
import datetime as dt
import io
import json
import os
import re
import subprocess
import sys
import unicodedata
from collections import Counter

try:
    import openpyxl  # noqa: F401
except ImportError:
    if getattr(sys, "frozen", False):
        raise
    print("第一次使用，正在安裝 openpyxl（讀寫 Excel 的套件）…")
    subprocess.run([sys.executable, "-m", "pip", "install", "--user", "openpyxl"], check=False)
    import importlib
    import site
    if site.getusersitepackages() not in sys.path:
        sys.path.append(site.getusersitepackages())
    importlib.invalidate_caches()

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ACCOUNTS = ("150萬扣", "個人扣")
CATS = {"implant": "Osstem 植體", "hiossen": "Hiossen 植體", "healing": "Healing", "coping": "Impression coping",
        "analog": "Analog", "danalog": "數位 Analog", "abutment": "Abutment", "locator": "Locator 支台",
        "temp": "Temp abutment", "tspl": "TSPL 支台", "screw": "Abutment screw",
        "scan": "Scan body", "mua": "MUA", "other": "其他"}
PRICES = {"implant": 9500, "hiossen": 10000, "healing": 1100, "coping": 1400, "analog": 400, "abutment": 2000, "screw": 900, "danalog": 1200, "locator": 3000,
          "scan": 2500}
# 沒有分類單價的依品名定價（牌價）；對不到的留白
ITEM_PRICES = [(r"MERR300", 350), (r"MHCR100|MSR[12]00", 1000), (r"Bone profiler|Fixture driver|Extension driver", 3500),
               (r"PTCMC|PTCMK", 1200), (r"PTCIC|MTR100", 1400), (r"PTCLA40", 500), (r"GSTTA|TSMA", 1600), (r"GS(?:17|30)M", 3000),
               (r"TSQTA[45]550", 1600), (r"TSPL45(?:42C|64R)", 2300),
               (r"PTC(?:PMS|EM06S|EM12S)", 500), (r"Sidecut 2\.0", 3500), (r"Lance drill", 3000),
               (r"drill 2\.2\*", 3000), (r"OBT\d|Bone tac", 850), (r"GSCS40L-G", 500), (r"Guide pin", 1500),
               (r"GSBP\d\d", 3500), (r"SB3H107F", 5000), (r"SBS2008I", 3500), (r"SBCC4000", 1500),
               (r"Bone compaction kit", 60000), (r"Taper kit|新款一階器械盒", 80000)]
ITEM_PRICES += [(r"OssMem.* 15\*20", 1500), (r"OssMem.* 20\*30", 2500), (r"OssMem.* 30\*40", 4500),
                (r"OssGuide 15\*20", 1800), (r"OssGuide 20\*30", 3200), (r"OssGuide 30\*40", 5500)]
MODEL_PRICES = []  # 單價表.csv 裡的型號，長的優先

DATE_RE = re.compile(r"^(\d{4})/(\d\d)/(\d\d)（.）$")
MSG_RE = re.compile(r"^(\d\d:\d\d)\t([^\t]*)\t(.*)$")
MARK_RE = re.compile(r"(?P<big>扣\s*150|150\s*萬)|(?P<own>扣個人|個人扣|\(個人\)|^個人(?=$|要多加))")
CN = {c: i for i, c in enumerate("零一二三四五六七八九十")} | {"兩": 2, "壹": 1, "ㄧ": 1, "伍": 5}
N = r"(?:\d+|[一二三四五六七八九十兩壹ㄧ])"
UNIT = r"(?:支|個|隻|顆|組|pc|盒|片)"
QTY_RE = re.compile(rf"^[\s.]*(?:(?:[*x:_\-–(]|要)[\s*x:_\-–(]*(?P<a>{N})\s*{UNIT}?|(?P<b>{N})\s*{UNIT}|(?<=\s)(?P<c>\d+)$)", re.I)
LINK_RE = re.compile(r"^(?:\s(?!\s*\d+$)|\]|\((?!\*)[^)]*\)|healing|transfer|coping|regular|rgular|mini|screw|\(r\)|\(m\)|\(rp\)|的|短|長)+", re.I)
SIZE = r"(?:(?<![A-Z])(?P<hp>[RM]))?(?<![\d.])(?P<w>[2-7](?:\.\d)?)\s*[*x]\s*(?P<l>1\d(?:\.5)?|\d(?:\.[05])?)(?!\d)"
CODE = (r"(?P<code>PTC(?:MK|IC|LA40|MC|PMS|MT|EM06S|EM12S)|PRCLA40|TWLDSK|GSAB[SB][SMB]|TSNSB(?:[MR][LS](?:TH)?|HDM|HDR)|GSCS40L-G|"
        r"AHD09SH|SB3H107F|SBS2008I|SBCC4000|OSTIP38|OBT\d{1,2}|GSBP\d\d|MT[RW]100(?:TH)?|MERR300|MHCR100|MSR[12]00|SSCI?TI?S?\d{3}|SSFA\d{3}|SSH\d{3}|SSCA\d{3}|"
        r"(?:GS|TS|GA)\d{0,2}[A-Z]{1,4}\d{3,4}(?:CWH|TH|WH|[A-WYZ](?=\s*x\s*\d|\s+\d+\s*[支個隻顆])|[A-Z](?![A-Z\d]|\s*\d))?)")
HEAL = r"(?<![A-Z\d])(?P<heal>[RM]\s?[4-7]0?5?\d(?!\d|\.)|[4-7][05]\d[RM])"
ABUT = r"(?<![\d.*])(?:(?P<am>[RM]|mini|regular)\s*)?(?P<ab>[3-7]\d[1-7][0-24](?:\s?[RM](?![a-z]))?)(?![\d.])"
SHORT = r"(?<![\d.])(?P<sw>30|35|40|45|50)(?P<sl>70|85|10|11|13)(?=\s*\*)"
LAB = r"(?P<lab>(?<![A-Z])(?:[RM]\s?)?(?:3\.5|4\.0|[34][05]0)(?![\d.]))"
# 再生膜：OssMem 15*20、Ossmem2030、OCMS1520、OssGuide 15*20、TG-1
MEM_RE = re.compile(r"(?:ocm(?P<hs>[hs])\s*|(?P<brand>ossmem|ossguide)[\s_]*(?P<kind>hard|soft|硬|軟)?[\s_的]*)"
                    r"(?P<w>15|20|30)\s*[*x]?\s*(?P<l>20|30|40)(?!\d)|(?<![a-z])tg\s*-?\s*(?P<tg>[123])(?!\d)", re.I)
CORE_RE = re.compile("|".join([CODE, SHORT, SIZE, HEAL, ABUT]), re.I)
ANALOG_RE = re.compile("|".join([CODE, HEAL, LAB]), re.I)
HEADS = [("danalog", r"數位.*analog|digital\s*analog"), ("healing", r"hea?i?ling?\b|healin|heling"),
         ("coping", r"transfer|coping|印模套件|impression"), ("analog", r"analog"), ("scan", r"scan\s*body"),
         ("screw", r"(?<!bone )\bscrew"), ("hiossen", r"hiossen"), ("abutment", r"abutment"),
         ("implant", r"osstem|ossstem|植體|韓貨")]
MR_RE = re.compile(r"(mini|regular|rgular)|(?<![a-z\d])([rm])p?(?![a-z\d])", re.I)
IGNORE_RE = re.compile(r"^(?:共|診所|謝謝|感謝|加訂|追加|新叫|候補|等補貨|上次植體|收件人|地址|電話|dr\.?|病患|麻煩|叫貨|明天|週|周|誠耘|"
                       r"\(?緊急|\(?來不及|我日|請|朋友|東西|需要東西|需叫貨|另外拿|幫我|另|送到|診所需要|但我)|牙醫|技工所|技術所|數位中心|"
                       r"^(?:台北市|新北市|高雄市|242)|^[\d\s-]{9,}$|^\d{1,2}/\d{1,2}|^\d+支$|來得及|拿貨$|#\d|^青森-|^[\d.、\s()]*$", re.I)
PLACE_RE = re.compile(r"尊悅|青森|寰宇|寰星|鈺宬|康升|富緻|中二技工所|高雄")
PICK_RE = re.compile(r"(?:\d{1,2}/\d{1,2}\s*)?(?:\([^)]*\)\s*)?(?:(?:明天|今天|[下]?[週周]\S)\S{0,6}?(?:拿|送|寄出)|拿)(?:\([^)]*\))?")


def norm(s):
    s = unicodedata.normalize("NFKC", s).replace("×", "x").replace("–", "-")
    return re.sub(r"\s+", " ", s).strip().strip('"').strip()


def to_int(s):
    return int(s) if s.isdigit() else CN[s]


def qty_of(m):
    return to_int(next(v for v in m.groupdict().values() if v))


def price_of(it, prices):
    for key, p in MODEL_PRICES:
        if re.sub(r"^(?:Healing|Abutment) (?=[RM]?\d)", "", it["name"]).upper().startswith(key):
            return p
    if it["cat"] in prices:
        return prices[it["cat"]]
    return next((p for pat, p in ITEM_PRICES if re.match(pat, it["name"], re.I)), None)


def dim(s):
    """4 → 4.0；8.5 → 8.5（植體、healing 的直徑統一寫法）"""
    return f"{float(s):.1f}"


def length(s):
    return f"{float(s):g}"


def side(text):
    m = MR_RE.search(text)
    return "" if not m else ("M" if (m[1] or m[2]).lower().startswith("m") else "R")


def code_cat(code):
    c = code.upper()
    for cat, pat in (("coping", r"G[SA][TP]I|SSC(?:IT|TI)"), ("danalog", r"[GT]SDLA"), ("analog", r"G[SA]TLA|SSFA"), ("healing", r"TSHA|SSH"),
                     ("screw", r"GSAB"), ("scan", r"TSNSB"),
                     ("locator", r"TS(?:TP|PT)A"), ("temp", r"GSTTA|GSRRA|TSQTA"), ("tspl", r"TSPL"), ("mua", r"GS(?:17|30)M|TSMA"),
                     ("abutment", r"GSTA|GSAA|SSCA")):
        if re.match(pat, c):
            return cat
    return "other"


class Parser:
    """一個帳戶區塊；cat 是目前的小標（Osstem／Healing／Transfer…）"""

    def __init__(self):
        self.cat, self.side, self.branded = None, "", False

    def line(self, text):
        """一行 → (品項清單, 是否看懂)。品項 = (分類, 品名, 數量, [檢查])"""
        low = text.lower()
        heads = [c for c, p in HEADS if re.search(p, low)]
        if heads:
            self.cat = heads[0]
        m = re.search(r"bone\s*tac[ck]?(?P<mm>\s*\d+\s*mm)?", text, re.I)
        q = m and QTY_RE.match(text[m.end():])
        if q:  # 沒有數量的「Bone tac」是小標，不算品項
            return [("other", "Bone tac" + (" " + re.sub(r"\s", "", m["mm"]) if m["mm"] else ""), qty_of(q), [])], True
        m = MEM_RE.search(text)
        if m:
            tg = {"1": "15*20", "2": "20*30", "3": "30*40"}.get(m["tg"])
            if tg or m["brand"] and m["brand"].lower() == "ossguide":
                name = f"OssGuide {tg or m['w'] + '*' + m['l']}"
            else:
                kind = {"h": "Hard ", "硬": "Hard ", "s": "Soft ", "軟": "Soft "}.get((m["hs"] or m["kind"] or " ")[0].lower(), "")
                name = f"OssMem {kind}{m['w']}*{m['l']}"
            q = QTY_RE.match(re.sub(r"^[\s_]*(?:hard|soft|硬的?|軟的?)", "", text[m.end():], flags=re.I))
            return [("other", name, qty_of(q) if q else 1, ["再生膜，請確認是不是另外付款"] + ([] if q else ["沒寫數量，以 1 計"]))], True
        if re.search(r"sidecut|side cut|drill|kit|driver|guide pin|cytoplast|ossmem|locator|loctor", low):
            return self.word(text, "other")
        core = ANALOG_RE if self.cat in ("analog", "danalog") else CORE_RE
        hits = list(core.finditer(text))
        if not hits:
            if self.cat in ("analog", "danalog", "scan", "screw") and (side(text) or heads):
                return self.sided(text, heads)
            if heads:
                self.side = side(text)
                return [], True
            return [], bool(IGNORE_RE.search(text))
        items, prev, last = [], 0, ""
        for i, h in enumerate(hits):
            end = hits[i + 1].start() if i + 1 < len(hits) else len(text)
            before, after = text[prev:h.start()], text[h.end():end]
            tail = LINK_RE.sub("", after)
            q = QTY_RE.match(tail)
            qty = qty_of(q) if q else 1
            checks = [] if q else ["沒寫數量，以 1 計"]
            prev = end
            sd = side(before) or side(after.split("/")[0]) or self.side or last
            last = sd
            cat, name, more = self.name(h, sd)
            checks += more
            if re.search(r"\(缺\)|\(排\)", after):
                checks.append("當時缺貨候補")
            items.append((cat, name, qty, checks))
        if text.rstrip().endswith("各1") or re.search(r"各一|各兩", text):
            items = [(c, n, 1, []) for c, n, _, _ in items]
        return items, True

    def name(self, h, sd):
        g = h.groupdict()
        if g.get("code"):
            cat, code = code_cat(g["code"]), g["code"].upper()
            return cat, f"{code} {sd}" if cat in ("abutment", "locator", "temp", "tspl") and sd and code[-1].isdigit() else code, []
        if g.get("lab"):
            s = re.sub(r"[^\d]", "", g["lab"]).ljust(3, "0")
            m = side(g["lab"][0]) or sd
            return self.cat, f"{CATS[self.cat]} {s}{m}", []
        if g.get("heal"):
            s = g["heal"].upper().replace(" ", "")
            m = "M" if "M" in s else "R"
            return "healing", f"Healing {m}{re.sub(r'[RM]', '', s)}", []
        if g.get("ab"):
            m = ("M" if g["am"][0].lower() == "m" else "R") if g["am"] else ""
            if self.cat == "coping":
                return "coping", f"Coping {m}{g['ab']}", []
            return "abutment", f"Abutment {m}{g['ab'].upper()}", ["只寫尺寸，沒有完整料號"]
        w, l = (g["w"], g["l"]) if g.get("w") else (f"{g['sw'][0]}.{g['sw'][1]}", {"70": "7", "85": "8.5"}.get(g["sl"], g["sl"]))
        l = {"11": "11.5"}.get(l, l) if g.get("sw") else l
        if g.get("hp") and self.cat != "coping":  # R4.5*5 是 healing 的寫法
            return "healing", f"Healing {g['hp'].upper()} {dim(w)}*{length(l)}", []
        if self.cat in ("healing", "coping"):
            label = "Healing" if self.cat == "healing" else "Coping"
            return self.cat, f"{label} {sd} {dim(w)}*{length(l)}".replace("  ", " "), [] if sd else ["沒寫 Mini／Regular"]
        if self.cat == "hiossen":
            return "hiossen", f"Hiossen {dim(w)}*{length(l)}", []
        more = [] if self.cat == "implant" else ["沒寫品牌，當作 Osstem"]
        self.cat = "implant"
        return "implant", f"Osstem {dim(w)}*{length(l)}", more

    def sided(self, text, heads):
        """「Mini 8」「Regular screw x1」「Scan body R*4 /M*4」「10支 regular digital analog」"""
        out = []
        for part in text.split("/"):
            sd = side(part)
            rest = re.sub(r"scan\s*body|digital|analog|screw|螺絲|\((?:r|m|regular|mini)\)|mini|regular|(?<![a-z])[rm](?![a-z])", " ", part, flags=re.I)
            q = QTY_RE.match(rest) or re.match(rf"\s*(?P<a>{N})\s*$", rest)
            if not sd and not q:
                return [], True  # 只有小標
            out.append((self.cat, f"{CATS[self.cat]} {sd}".strip(), qty_of(q) if q else 1,
                        [] if q else ["沒寫數量，以 1 計"]))
        return out, True

    def word(self, text, cat):
        m = re.search(rf"(?:[*x]\s*({N})|({N})\s*{UNIT})\s*(?:\(.*\))?$", text)
        qty = to_int(m[1] or m[2]) if m else 1
        name = (text[:m.start()] if m else text).strip(" -.:,。")
        name = re.sub(r"side\s?cut", "Sidecut", name, flags=re.I)
        return [(cat, name, qty, [] if m else ["沒寫數量，以 1 計"])], True


def read_chat(path):
    """每行 → (行號, 日期, 訊息編號, 說話的人, 文字)"""
    with open(path, encoding="utf-8-sig") as f:
        lines = f.read().replace("\r\n", "\n").split("\n")
    date, who, msg, out = None, "", 0, []
    for n, raw in enumerate(lines, 1):
        if m := DATE_RE.match(raw.strip()):
            date, who, msg = dt.date(*map(int, m.groups())), "", msg + 1
            continue
        if m := MSG_RE.match(raw):
            who, msg, raw = m[2], msg + 1, m[3]
        out.append((n, date, msg, who, norm(raw)))
    return out


def extract(chat, fix):
    skip, note = fix.get("skip", {}), fix.get("note", {})
    replace, add = fix.get("replace", {}), fix.get("add", {})
    orders, unknown, cur, cur_msg = [], [], None, None
    loose, loose_msg, auto = Parser(), None, None
    chat_by_msg = {}
    for row in chat:
        chat_by_msg.setdefault(row[2], []).append(row)
    for n, date, msg, who, text in chat:
        if msg != cur_msg:
            cur, cur_msg = None, msg
        k, m = str(n), MARK_RE.search(text)
        if k in add or (m and who):
            acct = add.get(k) or ACCOUNTS[0 if m["big"] else 1]
            pick = PICK_RE.search(text)
            cur = {"line": n, "who": who, "date": date, "acct": acct, "items": [], "place": [], "parser": Parser(),
                   "pick": pick[0] if pick else "", "why": skip.get(k, ""), "note": note.get(k, "")}
            orders.append(cur)
            if k not in add:
                text = text[:m.start()] + " " + text[m.end():]
                text = PICK_RE.sub(" ", re.sub(r"\d{1,2}/\d{1,2}\s*(?:\([^)]*\))?", " ", text)).strip(" .,。扣萬從")
                if not re.search(r"[A-Za-z]", text) and k not in replace:
                    text = ""
        if not cur:
            if orders and who and msg != loose_msg:
                loose, loose_msg = Parser(), msg
            if orders and who == orders[0]["who"] and k not in skip:
                found, _ = loose.line(text)
                # 有完整料號或寫了數量的尺寸就算；其餘要同一則訊息前面已經有叫貨才算
                more = auto is not None and auto["msg"] == msg
                nq = lambda i: "沒寫數量，以 1 計" in i[3]
                ask = re.search(r"牌價|多少|沒錯|有貨", text)
                items = [i for i in found if not ask and (re.search(CODE, text, re.I) or MEM_RE.search(text) or (not nq(i) if i[0] == "other" and more
                                                                                          else i[0] != "other" and (more or not nq(i))))]
                if items:
                    if not more:
                        pick = PICK_RE.search(" ".join(t for _, _, g, _, t in chat_by_msg[msg]))
                        auto = {"line": n, "who": who, "date": date, "acct": ACCOUNTS[1], "items": [], "place": [], "auto": True,
                                "msg": msg, "pick": pick[0] if pick else "", "why": "", "note": note.get(k, "")}
                        orders.append(auto)
                    auto["place"] += [p for p in PLACE_RE.findall(text) if p not in auto["place"]]
                    extra = ["沒寫帳戶，自動算個人扣"] + (["原文是問句，請確認有沒有出貨"] if re.search(r"嗎|[?？]", text) else [])
                    for c, nm, q, chk in items:
                        auto["items"].append({"cat": c, "name": nm, "qty": q, "checks": chk + extra, "line": n, "raw": text, "why": ""})
                    unknown.append((n, date, "沒寫", text, "沒寫帳戶，已算個人扣"))
                elif found and not ask and any(not nq(i) for i in found):
                    unknown.append((n, date, "沒寫", text, "可能是叫貨，沒有計入，請確認"))
            continue
        cur["place"] += [p for p in PLACE_RE.findall(text) if p not in cur["place"]]
        if k in replace:
            items, ok = [(c, nm, q, []) for c, nm, q in replace[k]], True
        elif not text:
            continue
        else:
            items, ok = cur["parser"].line(text)
        if not ok and not cur["why"]:
            unknown.append((n, date, cur["acct"], text, "看不懂，沒有計入"))
        for c, nm, q, chk in items:
            own = skip.get(k, "") if n != cur["line"] else ""
            extra = [note[k]] if k in note and n != cur["line"] else []
            cur["items"].append({"cat": c, "name": nm, "qty": q, "checks": chk + extra, "line": n, "raw": text, "why": own})
    return orders, unknown


def bag(o):
    c = Counter()
    for i in o["items"]:
        if not i["why"]:
            c[i["name"], i["qty"]] += 1
    return c


def drop_resends(orders, keep):
    """後面的訊息完整包含前面那張單 → 前面那張不算"""
    for i, b in enumerate(orders):  # 寫了帳戶的單，同一天又貼一次但沒寫帳戶 → 後面那張不算
        for a in orders[:i] if b.get("auto") and b["line"] not in keep else ():
            if a["date"] == b["date"] and not a["why"] and not a.get("auto") and not bag(b) - bag(a):
                b["why"] = f"重貼：和同一天的單（第 {a['line']} 行）重複"
                break
    for i, a in enumerate(orders):
        if a["why"] or a["line"] in keep or not a["items"]:
            continue
        for b in orders[i + 1:]:
            if (b["date"] - a["date"]).days > 7:
                break
            # 沒寫帳戶的單，隔天以內補寫帳戶重發也算重貼
            near = a.get("auto") and (b["date"] - a["date"]).days <= 1
            if (b["acct"] == a["acct"] or near) and not b["why"] and not bag(a) - bag(b):
                a["why"] = f"重貼：和 {b['date']:%Y/%m/%d} 的單（第 {b['line']} 行）重複"
                break


# ---------- Excel ----------
FILL = lambda c: PatternFill("solid", fgColor=c)
HEAD, WARN, TOTAL, SUB = FILL("1F4E78"), FILL("FFF2CC"), FILL("DDEBF7"), FILL("F2F2F2")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def put(ws, r, vals, fill=None, bold=False, color=None):
    for c, v in enumerate(vals, 1):
        cell = ws.cell(r, c, v)
        cell.border = BOX
        cell.alignment = Alignment(vertical="center", wrap_text=True)
        if fill:
            cell.fill = fill
        if bold or color:
            cell.font = Font(bold=bold, color=color)
        if isinstance(v, dt.date):
            cell.number_format = "yyyy/mm/dd"
        elif isinstance(v, (int, float)) or (isinstance(v, str) and v.startswith("=")):
            cell.number_format = "#,##0"


def sheet(wb, title, heads, ws_widths):
    ws = wb.create_sheet(title)
    put(ws, 1, heads, HEAD, True, "FFFFFF")
    for i, w in enumerate(ws_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.page_setup.orientation, ws.page_setup.paperSize, ws.page_setup.fitToHeight = "landscape", 9, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = "1:1"
    return ws


def write_excel(orders, unknown, prices, out):
    wb = Workbook()
    sm = wb.active
    sm.title = "總表"
    good = [o for o in orders if not o["why"] and any(not i["why"] for i in o["items"])]
    last, seq = {}, Counter()
    for acct in ACCOUNTS:
        ws = sheet(wb, acct, ["叫貨日期", "單號", "分類", "品名", "數量", "單價", "金額", "取貨", "送達／診所", "檢查", "原文", "對話行號"],
                   [12, 17, 18, 28, 7, 9, 11, 16, 14, 34, 30, 10])
        r, shade = 1, False
        for o in (o for o in good if o["acct"] == acct):
            seq[acct, o["date"]] += 1
            o["no"] = f"{'A' if acct == ACCOUNTS[0] else 'P'}{o['date']:%Y%m%d}-{seq[acct, o['date']]:02d}"
            shade = not shade
            for it in (i for i in o["items"] if not i["why"]):
                r += 1
                chk = "；".join(dict.fromkeys(([o["note"]] if o["note"] else []) + it["checks"]))
                put(ws, r, [o["date"], o["no"], CATS[it["cat"]], it["name"], it["qty"], price_of(it, prices),
                            f'=IF(F{r}="","",E{r}*F{r})', o["pick"], "、".join(o["place"]), chk, it["raw"], it["line"]],
                    WARN if chk else SUB if shade else None)
        last[acct] = max(r, 2)
        put(ws, r + 1, ["合計", "", "", "", f"=SUM(E2:E{last[acct]})", "", f"=SUM(G2:G{last[acct]})"] + [""] * 5, TOTAL, True)
        ws.auto_filter.ref = f"A1:L{last[acct]}"

    # 總表：分類 × 帳戶（公式）
    sm["A1"] = "叫貨訂單總表"
    sm["A1"].font = Font(bold=True, size=14)
    put(sm, 3, ["分類", "單價", "150萬扣 數量", "150萬扣 金額", "個人扣 數量", "個人扣 金額", "合計數量", "合計金額"], HEAD, True, "FFFFFF")
    rg = lambda a, c: f"'{a}'!${c}$2:${c}${last[a]}"
    r = 3
    for cat, label in CATS.items():
        r += 1
        unit = "依型號" if cat in ("other", "temp", "tspl", "mua") else prices.get(cat, "未提供")
        f = [f"=SUMIFS({rg(a, c)},{rg(a, 'C')},$A{r})" for a in ACCOUNTS for c in "EG"]
        put(sm, r, [label, unit] + f + [f"=C{r}+E{r}", f"=D{r}+F{r}"], None if cat in prices else WARN)
    put(sm, r + 1, ["合計", ""] + [f"=SUM({c}4:{c}{r})" for c in "CDEFGH"], TOTAL, True)
    sm.cell(r + 2, 1, "黃色分類有品項還沒有單價，金額不含那些品項（見「未定價品項」）；在明細填入單價後會自動加總。")
    r += 4
    put(sm, r, ["月份", "", "150萬扣 數量", "150萬扣 金額", "個人扣 數量", "個人扣 金額", "合計數量", "合計金額"], HEAD, True, "FFFFFF")
    a0 = r + 1
    for y, m in sorted({(o["date"].year, o["date"].month) for o in good}):
        r += 1
        nxt = f"DATE({y},{m + 1},1)"
        f = [f'=SUMIFS({rg(a, c)},{rg(a, "A")},">="&DATE({y},{m},1),{rg(a, "A")},"<"&{nxt})' for a in ACCOUNTS for c in "EG"]
        put(sm, r, [f"{y}/{m:02d}", ""] + f + [f"=C{r}+E{r}", f"=D{r}+F{r}"])
    put(sm, r + 1, ["合計", ""] + [f"=SUM({c}{a0}:{c}{r})" for c in "CDEFGH"], TOTAL, True)
    for i, w in enumerate([20, 10, 14, 14, 13, 14, 11, 14], 1):
        sm.column_dimensions[get_column_letter(i)].width = w

    ws = sheet(wb, "未定價品項", ["分類", "品名", "150萬扣 數量", "個人扣 數量"], [18, 34, 14, 14])
    tot = Counter()
    for o in good:
        for i in o["items"]:
            if not i["why"] and price_of(i, prices) is None:
                tot[i["cat"], i["name"], o["acct"]] += i["qty"]
    order = list(CATS)
    for r, (c, nm) in enumerate(sorted({k[:2] for k in tot}, key=lambda x: (order.index(x[0]), x[1])), 2):
        put(ws, r, [CATS[c], nm] + [tot[c, nm, a] or None for a in ACCOUNTS])

    ws = sheet(wb, "沒寫帳戶的叫貨", ["叫貨日期", "原文", "說明", "對話行號"], [12, 60, 40, 10])
    for r, (n, d, _, t, w) in enumerate((u for u in unknown if u[2] == "沒寫"), 2):
        put(ws, r, [d, t, w, n])

    ws = sheet(wb, "沒有計入", ["叫貨日期", "帳戶", "內容", "原因", "對話行號"], [12, 11, 70, 50, 10])
    rows = [u for u in unknown if u[2] != "沒寫"]
    for o in orders:
        if o["why"] or not o["items"]:
            body = "、".join(f"{i['name']} x{i['qty']}" for i in o["items"]) or "（沒有文字品項，可能是照片）"
            rows.append((o["line"], o["date"], o["acct"], body, o["why"] or "內容是照片，匯出的文字檔看不到"))
        else:
            rows += [(i["line"], o["date"], o["acct"], f"{i['name']} x{i['qty']}", i["why"]) for i in o["items"] if i["why"]]
    for r, (n, d, a, t, w) in enumerate(sorted(rows), 2):
        put(ws, r, [d, a, t, w, n])
    wb.save(out)
    return good


# ---------- 沒有分帳戶的聊天（整份都沒寫 150萬扣／個人扣）----------
LABS = re.compile(r"威登|家家|興鴻|崧皓|達爾文|柏創")
CLINICS = re.compile(r"星采|星漾|星皓|星承")
TYPO = [(r"(?<![a-z])g(?:ata|sat|at|sta)a?s(?=\d{4})", "GSTAS"), (r"(?<![a-z])gstss(?=\d{4})", "GSTAS"), (r"(?<![a-z])(?:gata|gst|gats|gets|\(g\)sta|gtsa)(?=\d{4})", "GSTA"),
        (r"(?<![a-z])gtta(?=\d{4})", "GSTTA"), (r"(?<![a-z])tstpa(?=\d{4})", "TSPTA"), (r"(?<![a-z])tspta405(?=r)", "TSPTA4050"),
        (r"(?<![a-z])ga(?=(?:17|30)ma)", "GS"), (r"(?<![a-z])gtis(?=\d{4})", "GSTIS"), (r"hios+tem|hioseen", "hiossen"), (r"ptmck", "PTCMK"), (r"(?<=gs30mas)4800", "4850"), (r"(?<=ma[sm])41(?=8\d0)", "4"), (r"0s+tem|ossstem|(?<![a-z])osst?(?![a-z])", "osstem"),
        (r"(?<=\d{4}) (?=[rm](?![a-z]))", "")]
PLAIN_CODE = re.compile(r"(?<![A-Z\d])(?P<code>PTCMK|PTCIC|PTCLA\d\d|PTCMC|PTAAH\d+P|TWLDSK|TS(?:17|30)PA\s?M?\d{3}|(?:GS|TS)(?:17|30)MA[MS]\d{4}|TSMTB\d{4}G?|TSPM10[A-Z]+|"
                        r"GSPGPM\d+|GSP[IG][MS]\d{4}N?|HGLCA\d{4}S?|GSBI[MS]\d{4}S?|MT[RSW]\d{3}(?:TH)?|MERR\d{3}|MHCR\d{3}|MSR\d{3}|GP\d{3}|GSCS\d\dL(?:-G)?|GSBP\d\d|"
                        r"GSAB[A-Z]{2}|TSNSB[A-Z]*|OBT\d{1,2}|OSTIP\d+|SSCA\d{4,5}H?|SSCI?TI?S?\d{3}|SSTIS\d{3}|SSFA\d{3}|SAFA\d{3}|SSH\d{3}|[GT]S[A-Z]{1,4}\d{3,4}(?:CWH|NWH|WH|TH|MN|[MRNCS](?![A-WYZ]))?)", re.I)
PLAIN_SIZE = re.compile(r"(?<![\d.*])(?P<w>[3-7](?:\.[05])?)\s*[*x]\s*(?P<l>(?:7|8\.5|8|10|11\.5|11|13|15|[345])(?!\.\d|\d))", re.I)
PLAIN_HEAL = re.compile(r"(?<![A-Z\d*.])(?:(?P<a>[RM])\s?(?P<b>[4-7][05][3-9])|(?P<c>[4-7][05][3-9])\s?(?P<d>[RM](?![a-z])|\((?:mini|m|r|regular)\)))(?!\d)", re.I)
PLAIN_ABUT = re.compile(r"(?<![\d.*#-])(?P<ab>[3-7][05]?\d[1-7][0-5])(?P<abs>[RMNS](?![a-wyz]))?(?![\d.-])", re.I)
PLAIN_Q = re.compile(rf"^(?:\s|[.,:()\[\]、。]|\((?:mini|regular|m|r)\)|healing|植體|支台|的|locator|analog)*(?:"
                     rf"(?:[*x\-–(]|要|共|有|/?數量:)[\s*x\-–(.]*(?P<a>{N})\s*(?:{UNIT}|之)?(?!\d|\s*[*x]\s*\d|\.\d)|(?P<b>{N})\s*(?:{UNIT}|之|壹支)|"
                     rf"/\s*(?P<c>[1-6])(?=\s*(?:$|[、,]))|(?<=[\s。])(?P<d>\d)(?=\s*(?:$|/)))", re.I)
PRE_Q = re.compile(rf"(?P<a>{N})\s*{UNIT}\s*(?:的|一般的|hiossen|osstem|植體|healing|abutment|\s)*$", re.I)
NOT_ITEM = re.compile(r"[路街]\S*\d+號|^地址|^電話|^約診|\d{2,4}-\d{6,}|^https?:|您已收回|無人接聽|通話時間|航班")
ORDER_CUE = re.compile(r"叫貨|需要|我要|還要|要叫|幫我(?:寄|叫|送|準備|帶|拿|出)|幫忙(?:寄|送)|寄[給送出到一家威興崧]|[給送]\s*(?:威登|家家|興鴻|崧皓|達爾文)|借貨|改單|補貨|庫存|\d{1,2}/\d{1,2}\s*(?:用|需要|號|要)|品項|型號")
LOAN_CUE = re.compile(r"借")
SWAP_CUE = re.compile(r"換|退|還(?:你|妳|給)|欠|沒用|用不到|沒貨|多出")
BACK_RE = re.compile(r"[^\n,，。()]*(?:沒用到|未使用|沒有用)[^\n,，。()]*(?:退|還)[^\n()]*|\(?\d+[支隻]用換貨\)?|診所要換貨|診所會退|lab會退|再退給我", re.I)
ASK_CUE = re.compile(r"嗎|有沒有|多少|牌價|[?？]|是不是|哪|什麼時候|甚麼時候")
TYPES = ("叫貨", "借貨", "換貨／退貨", "待確認")


def tidy_plain(t):
    for a, b in TYPO:
        t = re.sub(a, b, t, flags=re.I)
    t = re.sub(r"(?<![A-Za-z])([A-Za-z]{2,5}(?:17|30)?[A-Za-z]{0,3}) (?=[MR]?\d{3,4})", lambda m: m[0].replace(" ", "") if re.match(r"GS|TS|MT|ME|MS|MH|GP", m[1], re.I) else m[0], t)
    t = re.sub(r"#\s*\d\d(?!\d)(?:\s*[、,/.]?\s*\d\d(?!\d))*", " ", t)  # 牙位
    t = re.sub(r"(?<![\d.*x/])\d{1,2}/\d{1,2}(?:-\d{1,2}(?:/\d{1,2})?)?(?![\d.*x/]|\s*[*x]\s*\d)", " ", t, flags=re.I)  # 日期
    # 3.5*8.5/10 → 3.5*8.5/3.5*10
    for _ in range(4):
        t = re.sub(r"((?<![\d.])[3-7](?:\.[05])?\s*[*x]\s*)((?:7|8\.5|10|11\.5|13)(?:\s*[*x]?\s*\d支?)?)\s*/\s*(?=(?:7|8\.5|10|11\.5|13)(?![\d.]|\s*[*x]\s*(?:7|8\.5|1[013])))", r"\1\2 / \1", t, flags=re.I)
    return t


def plain_items(rows):
    """一則訊息的每一行 → [(行號, 文字, 分類, 品名, 數量, [檢查])]"""
    out, cat, pre, sd0 = [], None, "", ""
    for n, raw in rows:
        if NOT_ITEM.search(raw):
            continue
        t = tidy_plain(raw)
        m = re.search(r"(?:(?:以上|共|都)?各|都\s*[*x])\s*(\d+|[一二兩三四五六])\s*(?:支|個|組)?", t)
        each = to_int(m[1]) if m else None
        if m:
            t = t[:m.start()] + " " + t[m.end():]
        low, hits = t.lower(), []
        for m2 in re.finditer(r"hiossen|美國|(?<![a-z])h\)|osstem|(?<![a-z])o\)|韓國|hea?ling|\br\)|\bm\)|abut?ment|coping|analog|支台", low):
            w = m2[0]
            c = "hiossen" if w in ("hiossen", "美國", "h)") else "implant" if w in ("osstem", "o)", "韓國") else \
                "healing" if w.startswith("hea") or w in ("r)", "m)") else "coping" if w == "coping" else "analog" if w == "analog" else "abutment"
            hits.append((m2.start(), m2.start(), "head", c, m2))
        mem = MEM_RE.search(t)
        if mem:
            for c, nm, q, chk in Parser().line(t)[0]:
                out.append([n, raw, c, nm, q, chk])
            continue
        taken = []
        for kind, rx in (("code", PLAIN_CODE), ("size", PLAIN_SIZE), ("heal", PLAIN_HEAL), ("ab", PLAIN_ABUT)):
            for h in rx.finditer(t):
                if not any(h.start() < b and h.end() > a for a, b in taken):
                    taken.append((h.start(), h.end()))
                    hits.append((h.start(), h.end(), kind, None, h))
        if re.search("analog", low):
            for h in re.finditer(r"(?<![A-Z\d])(?:([RM])\s?)?(300|350|400)\s?([RM](?![a-z]))?(?!\d)", t, re.I):
                if not any(h.start() < b and h.end() > a for a, b in taken):
                    hits.append((h.start(), h.end(), "lab", None, h))
        hits.sort(key=lambda x: (x[0], x[1]))
        real = [h for h in hits if h[2] != "head"]
        if not real:
            for h in hits:
                cat = h[3]
            if each:
                for it in out:
                    if "沒寫數量，以 1 計" in it[5]:
                        it[4], it[5] = each, [x for x in it[5] if x != "沒寫數量，以 1 計"]
            continue
        used = 0
        brands = [h for h in hits if h[2] == "head" and h[3] in ("implant", "hiossen")]
        if len(brands) == 1 and brands[0][0] > max(h[0] for h in real):  # 4*10 hiossen：品牌寫在後面
            cat = brands[0][3]
        for i, (a, b, kind, c, h) in enumerate(hits):
            if kind == "head":
                cat = c
                continue
            end = next((x[0] for x in hits[i + 1:] if x[2] != "head"), len(t))
            q = PLAIN_Q.match(t[b:end]) or (PRE_Q.search(t[used:a]) if kind != "head" else None)
            used = b + q.end() if q and q.re is PLAIN_Q else b
            qty, chk = (qty_of(q), []) if q else (1, ["沒寫數量，以 1 計"])
            if q and 11 <= qty <= 48 and 1 <= qty % 10 <= 8 and re.search(r"[(–-]\s*\d+$", q[0].strip()):  # GSTA4622 - 34：34 是牙位
                qty, chk = 1, [f"{qty} 是牙位，數量以 1 計"]
            if kind == "code":
                code = re.sub(r"\s", "", h["code"].upper())
                nm, k = code, code_cat(code)
                k = "coping" if re.match(r"GSBI|GSP[IG][MS]\d|SSTI", code) else "healing" if code.startswith("TSMTB") else k
                p = re.match(r"(.*?)(\d{4})[A-Z-]*$", code)
                pre = p[1] if p else ""
            elif kind == "size":
                if h["l"] in "345" and cat != "healing":
                    continue
                k = cat if cat in ("implant", "hiossen") else "healing" if cat == "healing" and float(h["l"]) < 8 else "implant"
                l = "11.5" if h["l"] == "11" else h["l"]
                nm = f"{ {'implant': 'Osstem', 'hiossen': 'Hiossen', 'healing': 'Healing'}[k]} {dim(h['w'])}*{length(l)}"
                if k == "implant" and cat != "implant":
                    chk.append("沒寫品牌，當作 Osstem")
            elif kind == "lab":
                k, nm = "analog", f"Analog {(h[1] or h[3] or '').upper()}{h[2]}"
            elif kind == "heal":
                s = (h["a"] or h["d"].strip("(")[0]).upper()
                k, nm = "healing", f"Healing {s}{h['b'] or h['c']}"
            else:
                if pre and len(h["ab"]) == 4:  # 接著前一個料號只寫尺寸
                    nm = f"{pre}{h['ab']}{(h['abs'] or '').upper()}"
                    k = code_cat(nm)
                elif len(h["ab"]) == 4 and h["ab"][:2] + h["ab"][2:] and re.match(r"[4-7][05]1[1-4]$", h["ab"]) and cat == "coping":
                    k, nm = "coping", f"Coping {h['ab']}"
                else:
                    k, nm = "abutment", f"Abutment {h['ab']}{(h['abs'] or '').upper()}"
                    chk.append("只寫尺寸，沒有完整料號")
            out.append([n, raw, k, nm, qty, chk])
        mine = [it for it in out if it[0] == n]  # TSMA5020 / 5030 / 5040 x3：尾端的數量是每個都要
        if len(mine) > 1 and mine[-1][4] > 1 and "/" in t and re.search(r"[A-Z]\d{4}(?:\s*/\s*\d{4})+\s*[*x]?\s*\d+\s*$", t, re.I) and all("沒寫數量，以 1 計" in it[5] for it in mine[:-1]):
            for it in mine[:-1]:
                it[4], it[5] = mine[-1][4], ["數量寫在最後，當作每個都要"]
        if each:
            for it in out:
                if "沒寫數量，以 1 計" in it[5] and (it[0] == n or "以上" in raw):
                    it[4], it[5] = each, [x for x in it[5] if x != "沒寫數量，以 1 計"]
    return out


PT_RE = re.compile(r"(?:病人|患者|病患|PT)\s*[:.]?\s*[,、]?\s*([\u4e00-\u9fff]{2,5}?)(?=醫師|醫生|型號|約診|$|[^\u4e00-\u9fff])", re.I)
DR_RE = re.compile(r"(?:醫師\s*[:.]\s*([\u4e00-\u9fff]{2,3})|Dr\.?\s*([\u4e00-\u9fff]{1,3}?)(?=PT|[^\u4e00-\u9fff]|$)|([\u4e00-\u9fff]{1,3})醫師)", re.I)
NAME_RE = re.compile(r"(?<![\u4e00-\u9fff])(?!(?:威登|家家|興鴻|崧皓|送|給|寄|急|星|一支|兩支|技工|林禹木|叫貨|借貨|需要|感謝|謝謝|幫我))([\u4e00-\u9fff]{3,4})(?![\u4e00-\u9fff])")


def extract_plain(chat, fix, other):
    """沒有帳戶標記：自己發的每則訊息是一張單，分成叫貨／借貨／換貨退貨／待確認"""
    skip, note, replace, kinds = (fix.get(k, {}) for k in ("skip", "note", "replace", "kind"))
    msgs = {}
    for row in chat:
        msgs.setdefault(row[2], []).append(row)
    orders = []
    for rows in msgs.values():
        n0, date, _, who, first = rows[0]
        if not date or not who or who == other:
            continue
        whole = "\n".join(r[4] for r in rows)
        lines, blocks = [(r[0], r[4]) for r in rows], []
        # 同一則裡前面叫貨、後面「借貨」要分開算
        cut, cur = [], []
        for n, t in lines:
            if cur and re.search(r"借貨|^(?:dr\b|叫貨|osstem|hiossen|\(?[oh]\))|^\d{1,2}/\d{1,2}|寄|^(?:病人|星)", t, re.I) and (had := plain_items(cur)) and (
                    not re.match(r"osstem|hiossen|\(?[oh]\)", t, re.I) or not any(i[2] in ("implant", "hiossen") for i in had)):
                cut.append(cur)
                cur = []
            cur.append((n, t))
        cut.append(cur)
        loan0 = bool(re.search(r"借貨", "\n".join(t for _, t in cut[0][:3])) and not re.search(r"借貨", "\n".join(t for b in cut[1:] for _, t in b)))
        brand, d0, p0 = None, "", ""
        for b in cut:
            txt = "\n".join(t for _, t in b)
            items = plain_items(b)
            dr = DR_RE.search(txt)
            doctor = next((g for g in dr.groups() if g), "") if dr else ""
            pt = PT_RE.search(txt) or (doctor or LABS.search(txt)) and NAME_RE.search(re.sub(r"[\u4e00-\u9fff]{1,3}醫師", " ", txt))
            use = re.search(r"(?<![\d*x/])(?<!\d\.)(\d{1,2}/\d{1,2})(?![\d*x/]|\.\d)", txt)
            lab = LABS.search(txt) or LABS.search(whole)
            cl = CLINICS.search(txt) or CLINICS.search(whole)
            if not items and str(b[0][0]) not in replace:
                continue
            n = b[0][0] if str(b[0][0]) in replace else items[0][0]
            k = str(n)
            if k in replace:
                items = [[n, next(t for ln, t in b if ln == n), c, nm, q, []] for c, nm, q in replace[k]]
            sure = any("沒寫數量，以 1 計" not in i[5] for i in items) or any(re.match(r"[GT]S|MT|PTC", i[3]) for i in items)
            why = ""
            if re.match(r"\[記事本\]", whole):
                why = "記事本整理，內容在原本的叫貨已計入"
            elif re.search(r"(?<![\d.])\d[\d,]*元|https?:", whole) and not ORDER_CUE.search(whole):
                why = "談價錢，不是叫貨"
            body = BACK_RE.sub("", whole)
            cond = BACK_RE.search(whole)
            metal = any(i[2] in ("implant", "hiossen") for i in items)
            # 一行幾乎只有品項，而且有品牌／日期／數量／多項／患者／技工所 → 是列單，不是聊天
            listed = (len(items) > 1 or any("沒寫數量，以 1 計" not in i[5] for i in items) or pt or lab or use or re.search(r"osstem|hios|\([oh]\)", whole, re.I)) and any(
                len(re.sub(r"[\W\d_]|osstem|hios+\w+|healing|給|支台?|[A-Za-z]{1,6}|[隻個兩一二三四五]|植體|要", "", x)) <= 3 for _, x in b if plain_items([(0, x)]))
            if re.search(r"借貨|借\S{0,3}支|跟[你妳]\S{0,2}借|\d借", txt) or loan0 and not metal:
                kind = "借貨"
            elif SWAP_CUE.search(body):
                kind = "換貨／退貨"
            elif re.search(r"牌價|多少|定價|有貨|現貨|身上|有嗎|寄出了|寄了嗎|應該|好像|我有|我這邊", whole) and not re.search(r"叫貨|幫我寄|甚麼時候|什麼時候", whole):
                kind = "待確認"
            elif listed or ORDER_CUE.search(whole) and sure and not ASK_CUE.search(txt):
                kind = "叫貨"
            else:
                kind = "待確認"
            if cond and kind == "叫貨":
                items = [[*i[:5], i[5] + [cond[0].strip("() ")[:20]]] for i in items]
            kind = kinds.get(k, kind)
            orders.append({"line": n, "date": date, "acct": kind, "why": skip.get(k, why), "note": note.get(k, ""), "place": [cl[0]] if cl else [],
                           "pick": use[1] if use else "", "lab": lab[0] if lab else "", "dr": doctor, "pt": pt[1] if pt else "", "text": whole,
                           "items": [{"cat": c, "name": nm, "qty": q, "checks": chk, "line": ln, "raw": raw,
                                      "why": (skip.get(str(ln), "") if str(ln) != k else "") or ("註明已經拿了，在原本的叫貨計入" if re.search(r"已(?:經)?拿|已出", raw) else "")}
                                     for ln, raw, c, nm, q, chk in items]})
    return orders


DISCOUNTS = []  # 折數表.csv：(名稱, 起始日, "折"/"價"/"含", 數字)


def load_discounts(path):
    """折數表.csv：名稱,起始日,折數,折後單價；名稱是分類名或「配件」（植體以外全部），折數填「含」表示含在植體組價裡"""
    with open(path, "rb") as f:
        raw = f.read()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        text = raw.decode("cp950")
    DISCOUNTS.clear()
    for n, row in enumerate(csv.reader(io.StringIO(text)), 1):
        row = [c.strip() for c in row] + [""] * 4
        if not row[0] or row[0] == "名稱":
            continue
        try:
            day = dt.date(*map(int, re.split(r"[/-]", row[1])))
            fixed = float(row[3].replace(",", "")) if row[3] else None
            rate = None if row[2] in ("", "含") else float(row[2].replace("折", ""))
            if fixed is None and rate is None and row[2] != "含" or rate is not None and not 0 <= rate <= 10:
                raise ValueError
        except (ValueError, TypeError):
            raise SystemExit(f"折數表第 {n} 行看不懂：{','.join(row[:4])}（起始日 2025/7/1、折數 3.5 這樣寫）")
        DISCOUNTS.append((row[0], day, "價" if fixed is not None else "含" if row[2] == "含" else "折", fixed if fixed is not None else rate))


def discount_of(it, date):
    """→ (種類, 數字)；沒有設定就是 None"""
    for name in (CATS[it["cat"]], None if it["cat"] in ("implant", "hiossen") else "配件"):
        hit = [d for d in DISCOUNTS if d[0] == name and d[1] <= date]
        if hit:
            return max(hit, key=lambda d: d[1])[2:]
    return None


def net_price(it, date, prices):
    p, d = price_of(it, prices), discount_of(it, date)
    if d and d[0] == "含":
        return 0
    if d and d[0] == "價":
        return d[1]
    return None if p is None else int(p * d[1] / 10 + 0.5) if d else p


def drop_plain_resends(orders, keep):
    """同一位患者、或 3 項以上的單在 7 天內又完整出現 → 前面那張視為重貼"""
    for i, a in enumerate(orders):
        if a["why"] or a["line"] in keep:
            continue
        for b in orders[i + 1:]:
            gap = (b["date"] - a["date"]).days
            if gap > 30:
                break
            if a["pick"] and a["pick"] == b["pick"] and not b["why"] and a["acct"] == b["acct"] and a["lab"] == b["lab"] == "" and not bag(a) - bag(b):
                a["why"] = f"重貼：和 {b['date']:%Y/%m/%d} 的單（第 {b['line']} 行）同一天使用、品項相同"
                break
            if gap > 7:
                continue
            same = a["pt"] and a["pt"] == b["pt"] or len(a["items"]) >= 3 and not (a["pt"] and b["pt"])
            if same and not b["why"] and "換貨／退貨" not in (a["acct"], b["acct"]) and not bag(a) - bag(b):
                a["why"] = f"重貼：和 {b['date']:%Y/%m/%d} 的單（第 {b['line']} 行）重複"
                break


def write_plain(orders, prices, out):
    wb = Workbook()
    sm = wb.active
    sm.title = "總表"
    good = [o for o in orders if not o["why"] and any(not i["why"] for i in o["items"])]
    last, seq = {}, Counter()
    for ti, kind in enumerate(TYPES):
        ws = sheet(wb, kind.replace("／", "、"), ["叫貨日期", "單號", "分類", "品名", "數量", "牌價", "牌價金額", "折數", "折後單價", "折後金額", "使用日", "診所", "寄送", "醫師", "患者", "檢查", "原文", "對話行號"],
                   [12, 17, 18, 24, 7, 9, 11, 10, 10, 11, 9, 9, 9, 9, 10, 30, 40, 10])
        r, shade = 1, False
        for o in (o for o in good if o["acct"] == kind):
            seq[kind, o["date"]] += 1
            no = f"{'ABCD'[ti]}{o['date']:%Y%m%d}-{seq[kind, o['date']]:02d}"
            shade = not shade
            for it in (i for i in o["items"] if not i["why"]):
                r += 1
                chk = "；".join(dict.fromkeys(([o["note"]] if o["note"] else []) + it["checks"]))
                d = discount_of(it, o["date"])
                rate = "" if not d else "含在植體組" if d[0] == "含" else d[1] if d[0] == "折" else f'=IF(F{r}="","",{d[1]:g}/F{r}*10)'
                put(ws, r, [o["date"], no, CATS[it["cat"]], it["name"], it["qty"], price_of(it, prices), f'=IF(F{r}="","",E{r}*F{r})',
                            rate, f'=IF(H{r}="含在植體組",0,IF(F{r}="","",IF(H{r}="",F{r},ROUND(F{r}*H{r}/10,0))))', f'=IF(I{r}="","",E{r}*I{r})',
                            o["pick"], "、".join(o["place"]), o["lab"], o["dr"], o["pt"], chk, it["raw"], it["line"]], WARN if chk else SUB if shade else None)
                ws.cell(r, 8).number_format = '0.0#"折"'
        last[kind] = max(r, 2)
        put(ws, r + 1, ["合計", "", "", "", f"=SUM(E2:E{last[kind]})", "", f"=SUM(G2:G{last[kind]})", "", "", f"=SUM(J2:J{last[kind]})"] + [""] * 8, TOTAL, True)
        ws.auto_filter.ref = f"A1:R{last[kind]}"
    sm["A1"] = "叫貨訂單總表（不分帳戶）"
    sm["A1"].font = Font(bold=True, size=14)
    sm["A2"] = "借貨、換貨退貨、待確認另外列，不加進叫貨合計；「含在植體組」的支台折後以 0 計。"
    heads = ["叫貨 數量", "叫貨 牌價金額", "叫貨 折後金額", "借貨 數量", "借貨 牌價金額", "借貨 折後金額", "換貨退貨 數量", "待確認 數量"]
    cols = [(TYPES[0], "E"), (TYPES[0], "G"), (TYPES[0], "J"), (TYPES[1], "E"), (TYPES[1], "G"), (TYPES[1], "J"), (TYPES[2], "E"), (TYPES[3], "E")]
    rg = lambda a, c: f"'{a.replace('／', '、')}'!${c}$2:${c}${last[a]}"
    r = 4  # 植體、支台、配件總數
    put(sm, r, ["總數統計", ""] + heads, HEAD, True, "FFFFFF")
    groups = [("Osstem 植體（韓國）", ["implant"]), ("Hiossen 植體（美國）", ["hiossen"]), ("植體 合計", ["implant", "hiossen"]), ("支台 Abutment", ["abutment"]),
              ("配件（不含支台）", [c for c in CATS if c not in ("implant", "hiossen", "abutment")])]
    for label, cats in groups:
        r += 1
        put(sm, r, [label, ""] + ["=" + "+".join(f'SUMIFS({rg(a, c)},{rg(a, "C")},"{CATS[k]}")' for k in cats) for a, c in cols], TOTAL if "合計" in label else None, "合計" in label)
    put(sm, r + 1, ["全部 合計", ""] + [f"=SUM({c}7:{c}9)" for c in "CDEFGHIJ"], TOTAL, True)
    r += 3
    base = r + 1
    put(sm, r, ["分類", "牌價"] + heads, HEAD, True, "FFFFFF")
    for cat, label in CATS.items():
        r += 1
        put(sm, r, [label, "依型號" if cat in ("other", "temp", "tspl", "mua") else prices.get(cat, "未提供")] + [f"=SUMIFS({rg(a, c)},{rg(a, 'C')},$A{r})" for a, c in cols])
    put(sm, r + 1, ["合計", ""] + [f"=SUM({c}{base}:{c}{r})" for c in "CDEFGHIJ"], TOTAL, True)
    for title, keys in (("年份", sorted({(o["date"].year, 0) for o in good})), ("月份", sorted({(o["date"].year, o["date"].month) for o in good}))):
        r += 3
        put(sm, r, [title, ""] + heads, HEAD, True, "FFFFFF")
        a0 = r + 1
        for y, m in keys:
            r += 1
            lo, hi = (f"DATE({y},{m},1)", f"DATE({y},{m + 1},1)") if m else (f"DATE({y},1,1)", f"DATE({y + 1},1,1)")
            put(sm, r, [f"{y}/{m:02d}" if m else f"{y} 年", ""] + [f'=SUMIFS({rg(a, c)},{rg(a, "A")},">="&{lo},{rg(a, "A")},"<"&{hi})' for a, c in cols])
        put(sm, r + 1, ["合計", ""] + [f"=SUM({c}{a0}:{c}{r})" for c in "CDEFGHIJ"], TOTAL, True)
    if DISCOUNTS:
        r += 3
        put(sm, r, ["折數設定", "", "起始日", "折數", "折後單價"], HEAD, True, "FFFFFF")
        for name, day, how, v in DISCOUNTS:
            r += 1
            put(sm, r, [name, "", day, v if how == "折" else "含在植體組" if how == "含" else "", v if how == "價" else ""])
    for i, w in enumerate([24, 10, 12, 15, 15, 12, 15, 15, 15, 13], 1):
        sm.column_dimensions[get_column_letter(i)].width = w
    ws = sheet(wb, "未定價品項", ["分類", "品名", "叫貨 數量", "借貨 數量"], [18, 34, 12, 12])
    tot = Counter()
    for o in good:
        for i in o["items"]:
            if not i["why"] and o["acct"] in TYPES[:2] and price_of(i, prices) is None:
                tot[i["cat"], i["name"], o["acct"]] += i["qty"]
    for r, (c, nm) in enumerate(sorted({k[:2] for k in tot}, key=lambda x: (list(CATS).index(x[0]), x[1])), 2):
        put(ws, r, [CATS[c], nm] + [tot[c, nm, a] or None for a in TYPES[:2]])
    ws = sheet(wb, "沒有計入", ["叫貨日期", "類型", "內容", "原因", "對話行號"], [12, 11, 70, 50, 10])
    r = 1
    for o in orders:
        its = [i for i in o["items"] if o["why"] or i["why"]]
        if its:
            r += 1
            put(ws, r, [o["date"], o["acct"], "、".join(f"{i['name']} x{i['qty']}" for i in its), o["why"] or its[0]["why"], o["line"]])
    wb.save(out)
    return good


def app_dir():
    return os.path.dirname(os.path.abspath(sys.executable if getattr(sys, "frozen", False) else __file__))


def beside(chat, name):
    """聊天記錄旁邊或程式旁邊的檔案"""
    for d in (os.path.dirname(os.path.abspath(chat)), app_dir()):
        if os.path.isfile(os.path.join(d, name)):
            return os.path.join(d, name)
    return None


def load_prices(path, prices):
    with open(path, "rb") as f:
        raw = f.read()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        text = raw.decode("cp950")  # Excel 存的 CSV 是 Big5
    names = {v.upper(): k for k, v in CATS.items()}
    models = []
    for n, row in enumerate(csv.reader(io.StringIO(text)), 1):
        name = row[0].strip() if row else ""
        p = re.sub(r"[,$\s]|NT|元", "", row[1]) if len(row) > 1 else ""
        if not name or not p or name == "名稱":
            continue
        if not re.fullmatch(r"\d+(\.\d+)?", p):
            raise SystemExit(f"單價表第 {n} 行的單價看不懂：{row[1]}")
        p = float(p) if "." in p else int(p)
        if name.upper() in names:
            prices[names[name.upper()]] = p
        else:
            models.append((name.upper(), p))
    MODEL_PRICES[:] = sorted(models, key=lambda x: -len(x[0]))


def realign(fix, chat):
    """重新匯出後行號可能移動：用日期和文字把修正對回正確的行，回傳（新的修正, 對不到的數量）"""
    want = fix.get("lines")
    if not want:
        return fix, 0
    where = {}
    for n, date, _, _, text in chat:
        where.setdefault(f"{date}|{text}", []).append(n)
    moved, lost = {}, 0
    for k, sig in want.items():
        hits = where.get(sig, [])
        if int(k) in hits:
            moved[k] = k
    shift = 0
    for k in sorted(want, key=int):
        if k in moved:
            shift = 0
            continue
        hits = where.get(want[k], [])
        if hits:  # 同一天同樣文字有好幾行時，取最接近目前位移的
            best = min(hits, key=lambda n: abs(n - int(k) - shift))
            shift, moved[k] = best - int(k), str(best)
        else:
            lost += 1
    out = {"keep": [int(moved[str(k)]) for k in fix.get("keep", []) if str(k) in moved]}
    for part in ("skip", "replace", "add", "note", "kind"):
        out[part] = {moved[k]: v for k, v in fix.get(part, {}).items() if k in moved}
    return out, lost


def pick_file():
    """雙擊執行時跳出選檔視窗；沒有視窗環境就請使用者輸入路徑"""
    try:
        import tkinter
        from tkinter import filedialog
        root = tkinter.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        path = filedialog.askopenfilename(parent=root, title="選擇 LINE 匯出的聊天記錄（.txt）",
                                          filetypes=[("LINE 聊天記錄", "*.txt"), ("所有檔案", "*.*")])
        root.destroy()
        return path
    except Exception:  # noqa: BLE001
        return input("把聊天記錄 .txt 拖進來，再按 Enter：").strip().strip('"')


def free_path(path):
    stem, ext = os.path.splitext(path)
    n = 2
    while os.path.exists(path):
        path, n = f"{stem}-{n}{ext}", n + 1
    return path


def run_plain(chat, fix, prices, path, a):
    title = re.search(r"與(.+?)的聊天", chat[0][4])
    DISCOUNTS.clear()
    dpath = beside(path, "折數表.csv")
    if dpath:
        load_discounts(dpath)
        print(f"使用折數表：{dpath}")
    orders = extract_plain(chat, fix, title[1] if title else "")
    drop_plain_resends(orders, set(fix.get("keep", [])))
    if not orders:
        print("沒有找到叫貨內容。請確認是電腦版 LINE 匯出的聊天記錄。")
        return 1
    out = a.output or free_path(os.path.join(os.path.dirname(os.path.abspath(path)), f"叫貨訂單_{dt.date.today():%Y%m%d}.xlsx"))
    good = write_plain(orders, prices, out)
    print("這份聊天沒有寫「150萬扣／個人扣」，改用不分帳戶的格式。")
    for kind in TYPES:
        its = [i for o in good if o["acct"] == kind for i in o["items"] if not i["why"]]
        net = sum(i["qty"] * (net_price(i, o["date"], prices) or 0) for o in good if o["acct"] == kind for i in o["items"] if not i["why"])
        print(f"{kind}：{sum(o['acct'] == kind for o in good)} 張單、{len(its)} 筆、{sum(i['qty'] for i in its)} 個；"
              f"牌價 {sum(i['qty'] * (price_of(i, prices) or 0) for i in its):,}；折後 {net:,.0f}；"
              f"未定價 {sum(i['qty'] for i in its if price_of(i, prices) is None)} 個")
    print(f"沒有計入：{len(orders) - len(good)} 張\n已輸出：{out}")
    if not a.chat and hasattr(os, "startfile"):
        os.startfile(out)
    return 0


def main(argv=None):
    for stream in (sys.stdout, sys.stderr):
        if stream and hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(description="LINE 叫貨內容轉訂單 Excel")
    ap.add_argument("chat", nargs="?", help="LINE 匯出的聊天記錄 .txt；不給就跳出選檔視窗")
    ap.add_argument("-o", "--output", help="輸出檔名（預設放在聊天記錄旁邊）")
    ap.add_argument("--fix", help="人工修正 .json（預設用旁邊的 修正.json）")
    ap.add_argument("--price-list", help="單價表 .csv（預設用旁邊的 單價表.csv）")
    ap.add_argument("--price", action="append", default=[], metavar="分類=單價", help="分類：" + "、".join(CATS))
    a = ap.parse_args(argv)
    path = a.chat or pick_file()
    if not path:
        print("沒有選檔案。")
        return 1
    if not os.path.isfile(path):
        print(f"找不到檔案：{path}")
        return 1
    try:
        chat = read_chat(path)
    except UnicodeDecodeError:
        print("這個檔案不是 UTF-8 文字檔，請直接用 LINE 匯出的 .txt。")
        return 1

    prices = dict(PRICES)
    MODEL_PRICES.clear()
    plist = a.price_list or beside(path, "單價表.csv")
    if plist:
        load_prices(plist, prices)
        print(f"使用單價表：{plist}")
    for p in a.price:
        k, _, v = p.partition("=")
        if k not in CATS or not re.fullmatch(r"\d+(\.\d+)?", v):
            ap.error(f"--price 格式錯誤：{p}")
        prices[k] = float(v) if "." in v else int(v)
    fix, fpath = {}, a.fix or beside(path, "修正.json")
    if fpath:
        with open(fpath, encoding="utf-8-sig") as f:
            fix, lost = realign(json.load(f), chat)
        print(f"使用修正檔：{fpath}")
        if lost:
            print(f"注意：有 {lost} 筆修正在這份聊天記錄裡找不到，沒有套用。")
    if not any(who and MARK_RE.search(t) for _, _, _, who, t in chat):
        return run_plain(chat, fix, prices, path, a)
    orders, unknown = extract(chat, fix)
    drop_resends(orders, set(fix.get("keep", [])))
    if not orders:
        print("沒有找到「150萬扣」或「個人扣」的叫貨。請確認是電腦版 LINE 匯出的聊天記錄。")
        return 1
    out = a.output or free_path(os.path.join(os.path.dirname(os.path.abspath(path)), f"叫貨訂單_{dt.date.today():%Y%m%d}.xlsx"))
    good = write_excel(orders, unknown, prices, out)
    for acct in ACCOUNTS:
        its = [i for o in good if o["acct"] == acct for i in o["items"] if not i["why"]]
        print(f"{acct}：{sum(o['acct'] == acct for o in good)} 張單、{len(its)} 筆、{sum(i['qty'] for i in its)} 個；"
              f"已定價金額 {sum(i['qty'] * (price_of(i, prices) or 0) for i in its):,}；"
              f"未定價 {sum(i['qty'] for i in its if price_of(i, prices) is None)} 個")
    print(f"沒有計入：{len(orders) - len(good)} 張；沒寫帳戶：{sum('已算' in u[4] for u in unknown)} 行（已算個人扣）；"
          f"可能是叫貨但沒算：{sum('可能是' in u[4] for u in unknown)} 行；"
          f"看不懂：{sum(u[2] != '沒寫' for u in unknown)} 行")
    print(f"已輸出：{out}")
    if not a.chat and hasattr(os, "startfile"):
        os.startfile(out)
    return 0


if __name__ == "__main__":
    code = 1
    try:
        code = main()
    except SystemExit as e:
        if isinstance(e.code, str):
            print(e.code)
        else:
            code = e.code
    except Exception as e:  # noqa: BLE001  雙擊執行時視窗會馬上關掉，要讓人看得到錯誤
        import traceback
        traceback.print_exc()
        print(f"發生錯誤：{e}")
    if os.name == "nt" and not any(x.startswith("-") for x in sys.argv[1:]):
        try:
            input("\n按 Enter 關閉視窗…")
        except EOFError:
            pass
    sys.exit(code)
