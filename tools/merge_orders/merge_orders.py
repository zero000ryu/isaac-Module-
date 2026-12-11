#!/usr/bin/env python3
"""訂貨彙整加總：把多個「訂貨彙整_YYYY年MM月.xlsx」合併成一個檔案，並統計數量和金額。

用法
  1. 執行檔（merge_orders.exe）：把它和要合併的 Excel 放在同一個資料夾，雙擊執行；
     或把 Excel 檔（可多選）拖到 exe 上。
  2. Python：python merge_orders.py [檔案或資料夾 ...]（不給參數就處理程式所在資料夾）

讀取每個檔案的「彙整」工作表（表頭：日期、單號、客戶、品項、品名、數量、單價、金額…），
略過「小計」「合計」和空白列；同一張單號的同一個品項出現兩次只算一次。
每個客戶輸出一個「客戶名稱_訂貨總彙整_起月-迄月.xlsx」，工作表：
  總表        各月份、各客戶的數量和金額
  品項統計    每個品名的總數量、總金額、平均單價（折扣列另外分類）
  月份品項統計 每月 × 品名
  客戶品項統計 每客戶 × 品名
  明細        所有品項列（含來源檔案），有篩選
所有合計都用 Excel 公式（SUMIFS），改明細後會自動重算。
"""
import datetime as dt
import glob
import os
import re
import sys

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

OUT_PREFIX = "訂貨總彙整"
HEAD_FILL = PatternFill("solid", fgColor="1F4E78")
HEAD_FONT = Font(bold=True, color="FFFFFF")
SUB_FILL = PatternFill("solid", fgColor="DDEBF7")
TOT_FILL = PatternFill("solid", fgColor="FFF2CC")
BOLD = Font(bold=True)
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
MONEY = "#,##0;[Red]-#,##0"
QTY = "#,##0.##"


def base_dir():
    if getattr(sys, "frozen", False):  # PyInstaller exe
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def norm(s):
    if s is None:
        return ""
    s = str(s).replace("　", " ").replace("\xa0", " ")
    s = "".join(chr(ord(c) - 0xFEE0) if "！" <= c <= "～" else c for c in s)
    return re.sub(r"\s+", " ", s).strip()


def num(v):
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return v
    s = norm(v).replace(",", "").replace("NT$", "").replace("$", "")
    try:
        f = float(s)
        return int(f) if f.is_integer() else f
    except ValueError:
        return None


def parse_date(v):
    """115/10/12（民國）、2026/10/12、2026-10-12、Excel 日期 → date"""
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    m = re.match(r"^\s*(\d{2,4})\s*[/\-.年]\s*(\d{1,2})\s*[/\-.月]\s*(\d{1,2})", norm(v))
    if not m:
        return None
    y, mo, d = map(int, m.groups())
    if y < 1911:
        y += 1911
    try:
        return dt.date(y, mo, d)
    except ValueError:
        return None


HEAD_KEYS = {
    "date": ("日期", "出貨日期", "訂貨日期"),
    "no": ("單號", "訂單號碼", "出貨單號"),
    "customer": ("客戶", "客戶名稱", "診所"),
    "line": ("品項",),
    "name": ("品名",),
    "qty": ("數量",),
    "price": ("單價",),
    "amount": ("金額",),
    "note": ("備註",),
    "status": ("狀態",),
}


def find_header(rows):
    for i, row in enumerate(rows[:20]):
        cells = [norm(c).replace(" ", "") for c in row]
        if "品名" in cells and ("金額" in cells or "數量" in cells):
            cols = {}
            for key, names in HEAD_KEYS.items():
                for j, c in enumerate(cells):
                    if c in names:
                        cols[key] = j
                        break
            return i, cols
    return None, None


def read_file(path):
    wb = load_workbook(path, data_only=True)
    sheets = ["彙整"] if "彙整" in wb.sheetnames else wb.sheetnames
    out, warn = [], []
    for sn in sheets:
        rows = [list(r) for r in wb[sn].iter_rows(values_only=True)]
        hi, cols = find_header(rows)
        if hi is None:
            continue
        get = lambda r, k: r[cols[k]] if k in cols and cols[k] < len(r) else None
        for r in rows[hi + 1:]:
            first = norm(r[0] if r else "")
            name = norm(get(r, "name"))
            if not name or first.startswith(("小計", "合計", "總計")):
                continue
            d = parse_date(get(r, "date"))
            qty, price, amount = num(get(r, "qty")), num(get(r, "price")), num(get(r, "amount"))
            if amount is None and qty is not None and price is not None:
                amount = qty * price
            if d is None:
                warn.append(f"{os.path.basename(path)}：{name} 沒有日期")
            out.append({
                "date": d, "no": norm(get(r, "no")), "customer": norm(get(r, "customer")),
                "line": norm(get(r, "line")), "name": name, "qty": qty, "price": price,
                "amount": amount, "note": norm(get(r, "note")), "status": norm(get(r, "status")),
                "file": os.path.basename(path),
            })
        break
    if not out:
        warn.append(f"{os.path.basename(path)}：找不到品項（需要有「品名」「數量」「金額」表頭）")
    return out, warn


def collect(args):
    files = []
    for a in args or [base_dir()]:
        if os.path.isdir(a):
            files += glob.glob(os.path.join(a, "*.xlsx")) + glob.glob(os.path.join(a, "*.xlsm"))
        elif os.path.isfile(a):
            files.append(a)
    files = sorted({os.path.abspath(f) for f in files
                    if not os.path.basename(f).startswith("~$") and OUT_PREFIX not in os.path.basename(f)})
    return files


def is_discount(r):
    return (r["amount"] or 0) < 0 or (r["price"] or 0) < 0


def style_header(ws, row, ncol):
    for c in range(1, ncol + 1):
        cell = ws.cell(row, c)
        cell.fill, cell.font, cell.border = HEAD_FILL, HEAD_FONT, BOX
        cell.alignment = Alignment(horizontal="center", vertical="center")


def style_row(ws, row, ncol, fill=None, bold=False):
    for c in range(1, ncol + 1):
        cell = ws.cell(row, c)
        cell.border = BOX
        if fill:
            cell.fill = fill
        if bold:
            cell.font = BOLD


def widths(ws, ws_widths):
    for i, w in enumerate(ws_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def build(rows, out_path, title=OUT_PREFIX):
    rows.sort(key=lambda r: (r["date"] or dt.date.max, r["customer"], r["no"], r["line"]))
    wb = Workbook()

    # ---------- 明細 ----------
    det = wb.active
    det.title = "明細"
    head = ["月份", "日期", "單號", "客戶", "品項", "品名", "類別", "數量", "單價", "金額", "備註", "狀態", "來源檔案"]
    det.append(head)
    style_header(det, 1, len(head))
    for r in rows:
        det.append([r["date"].strftime("%Y/%m") if r["date"] else "", r["date"], r["no"], r["customer"], r["line"],
                    r["name"], "折扣" if is_discount(r) else "商品", r["qty"], r["price"], r["amount"],
                    r["note"], r["status"], r["file"]])
    n = len(rows) + 1
    for i in range(2, n + 1):
        det.cell(i, 2).number_format = "yyyy/mm/dd"
        det.cell(i, 8).number_format = QTY
        det.cell(i, 9).number_format = MONEY
        det.cell(i, 10).number_format = MONEY
        style_row(det, i, len(head))
    det.append([])
    t = n + 2
    det.cell(t, 1, "合計")
    det.cell(t, 8, f'=SUMIFS(H2:H{n},G2:G{n},"商品")').number_format = QTY
    det.cell(t, 10, f"=SUM(J2:J{n})").number_format = MONEY
    style_row(det, t, len(head), TOT_FILL, True)
    det.auto_filter.ref = f"A1:{get_column_letter(len(head))}{n}"
    det.freeze_panes = "A2"
    widths(det, [9, 11, 13, 16, 6, 22, 7, 8, 9, 11, 18, 9, 26])

    # 公式用的範圍
    R = lambda col: f"明細!${col}$2:${col}${n}"
    MON, CUS, NAME, KIND, QTYC, AMT, NO = R("A"), R("D"), R("F"), R("G"), R("H"), R("J"), R("C")

    months = sorted({r["date"].strftime("%Y/%m") for r in rows if r["date"]})
    custs = sorted({r["customer"] for r in rows if r["customer"]})
    names_goods = sorted({r["name"] for r in rows if not is_discount(r)})
    names_disc = sorted({r["name"] for r in rows if is_discount(r)} - set(names_goods))

    # ---------- 總表 ----------
    sm = wb.create_sheet("總表", 0)
    sm.append([f"{title}（{months[0] if months else ''} ~ {months[-1] if months else ''}）"])
    sm["A1"].font = Font(bold=True, size=14)
    sm.append([f"共 {len(set(r['file'] for r in rows))} 個檔案、{len({r['no'] for r in rows if r['no']})} 張單、{len(rows)} 筆品項；"
               "商品數量不含折扣列，金額已扣折扣"])
    sm.append([])
    head = ["月份", "客戶", "單數", "商品數量", "商品金額", "折扣金額", "應收金額"]
    sm.append(head)
    style_header(sm, 4, len(head))
    first = 5
    for m in months:
        for c in custs:
            sub = [r for r in rows if r["date"] and r["date"].strftime("%Y/%m") == m and r["customer"] == c]
            if not sub:
                continue
            i = sm.max_row + 1
            sm.append([m, c, len({r["no"] for r in sub}),
                       f'=SUMIFS({QTYC},{MON},A{i},{CUS},B{i},{KIND},"商品")',
                       f'=SUMIFS({AMT},{MON},A{i},{CUS},B{i},{KIND},"商品")',
                       f'=SUMIFS({AMT},{MON},A{i},{CUS},B{i},{KIND},"折扣")',
                       f"=E{i}+F{i}"])
            style_row(sm, i, len(head))
    last = sm.max_row
    i = last + 1
    sm.append(["總計", "", f"=SUM(C{first}:C{last})", f"=SUM(D{first}:D{last})", f"=SUM(E{first}:E{last})",
               f"=SUM(F{first}:F{last})", f"=SUM(G{first}:G{last})"])
    style_row(sm, i, len(head), TOT_FILL, True)
    for r_ in range(first, i + 1):
        sm.cell(r_, 4).number_format = QTY
        for c_ in (5, 6, 7):
            sm.cell(r_, c_).number_format = MONEY
    widths(sm, [10, 18, 7, 10, 12, 12, 12])
    sm.freeze_panes = "A5"

    # ---------- 品項統計 ----------
    it = wb.create_sheet("品項統計", 1)
    head = ["品名", "類別", "數量", "金額", "平均單價", "單數", "月份數"]
    it.append(head)
    style_header(it, 1, len(head))

    def item_block(ws, names, kind):
        a = ws.max_row + 1
        for nm in names:
            sub = [r for r in rows if r["name"] == nm and (is_discount(r) == (kind == "折扣"))]
            i = ws.max_row + 1
            ws.append([nm, kind, f'=SUMIFS({QTYC},{NAME},A{i},{KIND},B{i})',
                       f'=SUMIFS({AMT},{NAME},A{i},{KIND},B{i})', f'=IF(C{i}=0,"",D{i}/C{i})',
                       len({r["no"] for r in sub}), len({r["date"].strftime("%Y/%m") for r in sub if r["date"]})])
            style_row(ws, i, len(head))
        b = ws.max_row
        i = b + 1
        ws.append([f"{kind}小計", "", f"=SUM(C{a}:C{b})" if b >= a else 0, f"=SUM(D{a}:D{b})" if b >= a else 0])
        style_row(ws, i, len(head), SUB_FILL, True)
        return i

    s1 = item_block(it, names_goods, "商品")
    s2 = item_block(it, names_disc, "折扣") if names_disc else None
    i = it.max_row + 1
    it.append(["總計（金額已扣折扣）", "", f"=C{s1}", f"=D{s1}" + (f"+D{s2}" if s2 else "")])
    style_row(it, i, len(head), TOT_FILL, True)
    for r_ in range(2, i + 1):
        it.cell(r_, 3).number_format = QTY
        it.cell(r_, 4).number_format = MONEY
        it.cell(r_, 5).number_format = MONEY
    widths(it, [24, 7, 9, 12, 10, 7, 8])
    it.freeze_panes = "A2"

    # ---------- 交叉表：月份 × 品名、客戶 × 品名 ----------
    def cross(title, keys, keyrange, label, idx):
        ws = wb.create_sheet(title, idx)
        allnames = names_goods + names_disc
        ws.append(["品名", "類別"] + [f"{k} 數量" if False else k for k in keys] + ["合計"])
        ws.append(["", ""] + ["數量 / 金額"] * len(keys) + [""])
        # 兩段：數量、金額
        ws.delete_rows(2)
        ncol = len(keys) + 3
        style_header(ws, 1, ncol)
        for part, rng, fmt_ in (("數量", QTYC, QTY), ("金額", AMT, MONEY)):
            r0 = ws.max_row + 1
            ws.cell(r0, 1, f"【{part}】").font = BOLD
            a = r0 + 1
            for nm in allnames:
                kind = "商品" if nm in names_goods else "折扣"
                i = ws.max_row + 1
                ws.cell(i, 1, nm)
                ws.cell(i, 2, kind)
                for j, k in enumerate(keys):
                    col = get_column_letter(j + 3)
                    ws.cell(i, j + 3, f'=SUMIFS({rng},{NAME},$A{i},{KIND},$B{i},{keyrange},{col}$1)').number_format = fmt_
                lc = get_column_letter(len(keys) + 2)
                ws.cell(i, ncol, f"=SUM(C{i}:{lc}{i})").number_format = fmt_
                style_row(ws, i, ncol)
            b = ws.max_row
            i = b + 1
            ws.cell(i, 1, f"{part}合計" + ("（不含折扣）" if part == "數量" else "（已扣折扣）"))
            for j in range(3, ncol + 1):
                col = get_column_letter(j)
                f = (f'=SUMIFS({col}{a}:{col}{b},$B{a}:$B{b},"商品")' if part == "數量" else f"=SUM({col}{a}:{col}{b})")
                ws.cell(i, j, f).number_format = fmt_
            style_row(ws, i, ncol, TOT_FILL, True)
            ws.append([])
        widths(ws, [24, 7] + [12] * len(keys) + [12])
        ws.freeze_panes = "C2"

    cross("月份品項統計", months, MON, "月份", 2)
    cross("客戶品項統計", custs, CUS, "客戶", 3)

    wb.save(out_path)


def short_name(s):
    """檔名用簡短的客戶名稱：星宇牙醫診所 → 星宇牙醫（Excel 裡仍是完整名稱）"""
    t = re.sub(r"(診所|醫院)$", "", s.strip())
    return t if len(t) >= 2 else s


def safe_name(s):
    s = short_name(s)
    return re.sub(r'[\\/:*?"<>|\x00-\x1f]+', "_", s).strip(" ._") or "未填客戶"


def main(argv):
    # Windows 把輸出導到檔案或管線時預設 cp1252，印中文會當掉
    for stream in (sys.stdout, sys.stderr):
        if stream and not stream.isatty() and hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="replace")
    files = collect(argv)
    if not files:
        print("找不到 Excel 檔。請把 .xlsx 和程式放在同一個資料夾，或把檔案拖到程式上。")
        return 1
    rows, warns = [], []
    for f in files:
        try:
            r, w = read_file(f)
        except Exception as e:  # noqa: BLE001
            r, w = [], [f"{os.path.basename(f)}：無法讀取（{e}）"]
        print(f"讀取 {os.path.basename(f)}：{len(r)} 筆")
        rows += r
        warns += w
    # 同一張單號、同一個品項、同品名只算一次（重複上傳的檔案）
    seen, uniq, dup = set(), [], 0
    for r in rows:
        k = (r["no"], r["line"], r["name"], r["qty"], r["amount"]) if r["no"] else None
        if k and k in seen:
            dup += 1
            continue
        if k:
            seen.add(k)
        uniq.append(r)
    if dup:
        warns.append(f"有 {dup} 筆重複（同單號同品項），只算一次")
    if not uniq:
        print("沒有讀到任何品項。")
        return 1
    out_dir = os.path.dirname(files[0]) if argv else base_dir()
    # 依客戶分開存檔：「客戶名稱_訂貨總彙整_起月-迄月.xlsx」
    by_cust = {}
    for r in uniq:
        by_cust.setdefault(r["customer"] or "未填客戶", []).append(r)
    outs = []
    for cust in sorted(by_cust):
        rs = by_cust[cust]
        ms = sorted(r["date"].strftime("%Y%m") for r in rs if r["date"])
        label = (ms[0] if ms[0] == ms[-1] else f"{ms[0]}-{ms[-1]}") if ms else dt.date.today().strftime("%Y%m%d")
        out = os.path.join(out_dir, f"{safe_name(cust)}_{OUT_PREFIX}_{label}.xlsx")
        build(rs, out, f"{cust} {OUT_PREFIX}")
        goods = [r for r in rs if not is_discount(r)]
        print()
        print(f"【{cust}】")
        print(f"  商品數量合計：{sum(r['qty'] or 0 for r in goods):,}")
        print(f"  商品金額合計：{sum(r['amount'] or 0 for r in goods):,}")
        print(f"  折扣金額合計：{sum(r['amount'] or 0 for r in rs if is_discount(r)):,}")
        print(f"  應收金額合計：{sum(r['amount'] or 0 for r in rs):,}")
        outs.append(out)
    print()
    for w in warns:
        print("注意：" + w)
    print(f"已輸出 {len(outs)} 個檔案（每個客戶一個）：")
    for o in outs:
        print("  " + o)
    return 0


if __name__ == "__main__":
    code = main(sys.argv[1:])
    if getattr(sys, "frozen", False) and os.name == "nt":
        try:
            input("\n按 Enter 關閉視窗…")
        except EOFError:
            pass
    sys.exit(code)
