#!/usr/bin/env python3
"""Word 訂貨確認單 (.docx) → 每月一個 Excel

用法：
    雙擊執行檔 → 選 Word 檔（可多選）
    或 python word_to_excel.py 檔案.docx / 資料夾 ...

結果：
- 依單上的「日期」分月，每月一個檔：訂貨彙整_2026年04月.xlsx
- 第一個工作表「彙整」：當月所有訂單品項，一列一個品項，最下面有金額合計
- 一個 Word 裡有多張單也可以，會依「單號」自動拆開
- 之後每個 Word 檔一個工作表，保留原本版面
- 同月份的 Excel 已存在時會「加進去」；同一個 Word 再轉一次會覆蓋舊資料，不會重複
"""
import io
import math
import re
import sys
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from docx.table import Table, _Cell
from docx.text.paragraph import Paragraph
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

VERSION = "v10"
THIN = Side(style="thin", color="000000")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
NUM_RE = re.compile(r"^-?(0|[1-9]\d{0,2}(,\d{3})+|[1-9]\d*)(\.\d+)?$")
DEFAULT_SIZE = 12


# ---------- 讀取 Word ----------

def display_width(text):
    return sum(2 if ord(ch) > 0x2E80 else 1 for ch in str(text))


def to_value(text):
    """純數字字串 → 數字；其他保持文字。"""
    t = text.strip()
    if NUM_RE.match(t):
        n = float(t.replace(",", ""))
        return int(n) if n.is_integer() and "." not in t else n
    return t


def run_style(paragraphs):
    """從段落中第一個有字的 run 取得字型樣式。"""
    for p in paragraphs:
        for r in p.runs:
            if not r.text.strip():
                continue
            color = None
            try:
                if r.font.color is not None and r.font.color.rgb is not None:
                    color = str(r.font.color.rgb)
            except (ValueError, AttributeError):
                color = None
            size = r.font.size.pt if r.font.size else None
            if size is None and p.style is not None and p.style.font.size:
                size = p.style.font.size.pt
            bold = r.bold if r.bold is not None else bool(p.style is not None and p.style.font.bold)
            return {"bold": bool(bold), "size": size, "color": color}
    return {"bold": False, "size": None, "color": None}


def para_align(p):
    a = p.alignment
    if a is None and p.style is not None:
        a = p.style.paragraph_format.alignment
    if a is None:
        return "left"
    name = str(a).lower()
    if "center" in name:
        return "center"
    if "right" in name:
        return "right"
    return "left"


def cell_fill(tc):
    tcPr = tc.tcPr
    if tcPr is None:
        return None
    shd = tcPr.find(qn("w:shd"))
    if shd is None:
        return None
    fill = shd.get(qn("w:fill"))
    if fill and fill.lower() not in ("auto", "ffffff"):
        return fill
    return None


def iter_block(parent_elm, parent):
    """依文件順序產生段落與表格（含文字方塊中的段落）。"""
    for child in parent_elm.iterchildren():
        if child.tag == qn("w:p"):
            yield Paragraph(child, parent)
            # 文字方塊內的段落（略過 Fallback 避免重複）
            for tx in child.iter(qn("w:txbxContent")):
                if any(a.tag.endswith("}Fallback") for a in tx.iterancestors()):
                    continue
                yield from iter_block(tx, parent)
        elif child.tag == qn("w:tbl"):
            yield Table(child, parent)
        elif child.tag == qn("w:sdt"):
            content = child.find(qn("w:sdtContent"))
            if content is not None:
                yield from iter_block(content, parent)


def read_table(table):
    """回傳 (儲存格清單, 欄數)；每格含 row, col, rowspan, colspan, 文字, 樣式。"""
    cells, open_vmerge, ncols = [], {}, 0
    for r, tr in enumerate(table._tbl.tr_lst):
        col = 0
        trPr = tr.trPr
        if trPr is not None:
            gb = trPr.find(qn("w:gridBefore"))
            if gb is not None:
                col = int(gb.get(qn("w:val"), 0))
        for tc in tr.tc_lst:
            span = tc.grid_span
            vm = tc.vMerge
            if vm == "continue" and col in open_vmerge:
                open_vmerge[col]["rowspan"] += 1
            else:
                cell = _Cell(tc, table)
                info = {
                    "row": r, "col": col, "rowspan": 1, "colspan": span,
                    "text": cell.text.strip(),
                    "style": run_style(cell.paragraphs),
                    "align": para_align(cell.paragraphs[0]) if cell.paragraphs else "left",
                    "fill": cell_fill(tc),
                    "imgs": images_in(tc, table.part),
                }
                cells.append(info)
                if vm == "restart":
                    open_vmerge[col] = info
                else:
                    open_vmerge.pop(col, None)
            col += span
        ncols = max(ncols, col)
    return cells, len(table._tbl.tr_lst), ncols


def collect_blocks(doc):
    blocks = []
    try:
        header = doc.sections[0].header
        blocks.extend(iter_block(header._element, header))
    except (IndexError, AttributeError):
        pass
    blocks.extend(iter_block(doc.element.body, doc))
    return blocks


# ---------- 寫入 Excel ----------

def apply_style(c, style, align="left", fill=None, border=False, wrap=True):
    c.font = Font(
        bold=style.get("bold", False),
        size=style.get("size") or DEFAULT_SIZE,
        color=style.get("color"),
    )
    c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
    if fill:
        c.fill = PatternFill("solid", fgColor=fill)
    if border:
        c.border = BORDER


def merge(ws, r1, c1, r2, c2, border=False):
    if r2 > r1 or c2 > c1:
        ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
    if border:
        for row in ws.iter_rows(min_row=r1, max_row=r2, min_col=c1, max_col=c2):
            for c in row:
                c.border = BORDER


def safe_sheet_name(name):
    name = re.sub(r"[\[\]\:\*\?\/\\]", "_", name).strip() or "Sheet1"
    return name[:31]


# ---------- 圖片（Logo、QR Code…） ----------

EMU_PER_PX = 9525
_img_cache = {}


def images_in(elm, part):
    """找出這個段落／儲存格「自己」的圖片（不含文字方塊裡的），
    回傳 [(PNG bytes, 寬 px, 高 px, 是否浮動), ...]"""
    out = []
    for blip in elm.iter(qn("a:blip")):
        owner = next((a for a in blip.iterancestors() if a.tag == qn("w:p")), None)
        if elm.tag == qn("w:p") and owner is not elm:
            continue
        frame = next((a for a in blip.iterancestors()
                      if a.tag in (qn("wp:anchor"), qn("wp:inline"))), None)
        if frame is None:
            continue
        ext = frame.find(qn("wp:extent"))
        w = max(1, int(int(ext.get("cx")) / EMU_PER_PX))
        h = max(1, int(int(ext.get("cy")) / EMU_PER_PX))
        rid = blip.get(qn("r:embed"))
        crop = blip.getparent().find(qn("a:srcRect"))
        crop_key = tuple(crop.get(k, "0") for k in "ltrb") if crop is not None else None
        key = (id(part), rid, crop_key, w, h)
        if key not in _img_cache:
            try:
                data = image_bytes(part.related_parts[rid].blob, crop, w, h)
            except Exception:  # noqa: BLE001 — 圖片格式讀不了就略過
                data = None
            _img_cache[key] = data
        if _img_cache[key]:
            out.append((_img_cache[key], w, h, frame.tag == qn("wp:anchor")))
    return out


def image_bytes(blob, crop, w, h):
    """依 Word 的裁切設定裁圖，縮成顯示大小（2 倍解析度）後轉 PNG。"""
    from PIL import Image as PILImage
    im = PILImage.open(io.BytesIO(blob))
    im.load()
    if im.mode not in ("RGB", "RGBA"):
        im = im.convert("RGBA")
    if crop is not None:  # 單位：千分之一百分比
        W, H = im.size
        l, t, r, b = (int(crop.get(k, "0")) / 100000 for k in "ltrb")
        box = (int(W * l), int(H * t), int(W * (1 - r)), int(H * (1 - b)))
        if box[2] > box[0] and box[3] > box[1]:
            im = im.crop(box)
    im.thumbnail((w * 2, h * 2))
    buf = io.BytesIO()
    im.save(buf, "PNG", optimize=True)
    return buf.getvalue()


def add_images(ws, imgs, row, col=1, x_offset=0):
    """把圖片放在 (row, col)；回傳圖片佔用的高度（點）。"""
    from openpyxl.drawing.image import Image as XLImage
    used = 0
    for data, w, h, _floating in imgs:
        pic = XLImage(io.BytesIO(data))
        pic.width, pic.height = w, h
        ws.add_image(pic, f"{get_column_letter(col)}{row}")
        used = max(used, h * 0.75)
    return used


KEEP_KEYS = ("單號", "日期", "客戶", "地址", "電話/傳真", "連絡人")


SUBTOTAL_FILL = PatternFill("solid", fgColor="FFF2CC")


def build_layout(ws, groups):
    """畫「合併」頁。groups = [(客戶, [每張單的 blocks, ...], 小計金額, 張數), ...]
    每張單只有：單號、日期、客戶、地址、電話、連絡人、出貨表格；同客戶的單排在一起並加小計。"""
    all_blocks = [b for _, orders, _, _ in groups for blocks in orders for b in blocks]
    tables = [read_table(b) for b in all_blocks if isinstance(b, Table)]
    ncols = max([t[2] for t in tables] + [1])
    if ncols == 1:
        ncols = 6

    col_width = {c: 6 for c in range(1, ncols + 1)}
    para_rows = []  # (row, 文字, 跨欄數, 字體大小) 用來估算列高
    row = 1
    t_iter = iter(tables)

    stream = []  # 依序要畫的東西：block，或 ("gap",) / ("subtotal", 文字)
    for cust, orders, subtotal, n in groups:
        for blocks in orders:
            stream.extend(blocks)
            stream.append(("gap",))
        if n > 1 or len(groups) > 1:
            amount = f"NT$ {subtotal:,.0f}" if isinstance(subtotal, (int, float)) else ""
            stream.append(("subtotal", f"{cust or '（未填客戶）'}　本月小計：{amount}（共 {n} 張單）"))
            stream.append(("gap",))

    for b in stream:
        if isinstance(b, tuple):
            if b[0] == "gap":
                row += 1
            else:
                c = ws.cell(row=row, column=1, value=b[1])
                apply_style(c, {"bold": True, "size": DEFAULT_SIZE + 1}, "right", "FFF2CC", border=True)
                merge(ws, row, 1, row, ncols, border=True)
                ws.row_dimensions[row].height = 22
                row += 1
            continue
        if isinstance(b, Paragraph):
            text = b.text
            style = run_style([b])
            align = para_align(b)
            parts = [p.strip() for p in text.split("\t") if p.strip()]
            if len(parts) <= 1:
                c = ws.cell(row=row, column=1, value=to_value(text.strip()))
                apply_style(c, style, align)
                merge(ws, row, 1, row, ncols)
                para_rows.append((row, text.strip(), ncols, style.get("size")))
            else:
                # Tab 分隔：平均分配到各欄區塊
                k = len(parts)
                edges = [round(i * ncols / k) for i in range(k + 1)]
                for i, part in enumerate(parts):
                    c1 = edges[i] + 1
                    c2 = max(edges[i + 1], c1)
                    c = ws.cell(row=row, column=c1, value=to_value(part))
                    apply_style(c, style, "left")
                    merge(ws, row, c1, row, c2)
                    para_rows.append((row, part, c2 - c1 + 1, style.get("size")))
            row += 1
        else:
            cells, nrows, _ = next(t_iter)
            spans = []
            for info in cells:
                r1 = row + info["row"]
                c1 = info["col"] + 1
                r2 = r1 + info["rowspan"] - 1
                c2 = c1 + info["colspan"] - 1
                c = ws.cell(row=r1, column=c1, value=to_value(info["text"]))
                apply_style(c, info["style"], info["align"], info["fill"], border=True)
                if info.get("imgs"):
                    h = add_images(ws, info["imgs"], r1, c1)
                    ws.row_dimensions[r1].height = max(ws.row_dimensions[r1].height or 0, h)
                merge(ws, r1, c1, r2, c2, border=True)
                w = max((display_width(l) for l in info["text"].splitlines()), default=0) + 3
                spans.append((c1, c2, w))
            row += nrows
            # 欄寬：先算單欄，再把跨欄文字不夠的寬度平均補到各欄
            for c1, c2, w in sorted(spans, key=lambda x: x[1] - x[0]):
                cur = sum(col_width[c] for c in range(c1, c2 + 1))
                if w > cur:
                    add = (w - cur) / (c2 - c1 + 1)
                    for c in range(c1, c2 + 1):
                        col_width[c] += add

    for c, w in col_width.items():
        ws.column_dimensions[get_column_letter(c)].width = min(w, 50)

    for r, text, span, size in para_rows:
        total = sum(min(col_width[c], 50) for c in range(1, span + 1)) or 1
        lines = sum(max(1, math.ceil(display_width(l) / total)) for l in text.splitlines() or [""])
        pt = (size or DEFAULT_SIZE) * 1.5 * lines
        cur = ws.row_dimensions[r].height or 0
        ws.row_dimensions[r].height = max(cur, pt)

    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = True


# ---------- 擷取訂單資料（給「彙整」表用） ----------

FIELDS = {  # 彙整欄位 : Word 上的標籤
    "單號": "單號", "日期": "日期", "客戶": "客戶", "統編": "統編",
    "地址": "地址", "電話/傳真": "電話/傳真", "連絡人": "連絡人",
}


def label_regex(label):
    sp = r"[ \t\u3000]*"  # 不跨行，避免空白欄位抓到下一行
    chars = [re.escape(ch) for ch in label if not ch.isspace()]
    return re.compile(
        sp.join(chars) + sp + r"[：:][ \u3000]*([^\t\n]*?)[ \u3000]*"
        r"(?=\t|\n|[ \u3000]{2,}[^\s：:]{1,8}[ \u3000]*[：:]|$)"
    )


LABEL_RE = {k: label_regex(v) for k, v in FIELDS.items()}


def norm(text):
    return re.sub(r"\s+", "", text or "")


TOTAL_WORDS = ("總計", "合計", "小計", "總金額")


def row_line(grid, r):
    """把表格的一列轉成一行文字（Tab 分隔，合併格不重複）。"""
    parts, prev = [], None
    for col in sorted(c for (rr, c) in grid if rr == r):
        t = grid[(r, col)].strip()
        if t and t != prev:
            parts.append(t)
        prev = t
    return "\t".join(parts)


def table_grid(table):
    cells, nrows, _ = read_table(table)
    grid = {}
    for c in cells:  # 上下合併的儲存格：每一列都填入相同內容
        for rr in range(c["row"], c["row"] + c["rowspan"]):
            grid[(rr, c["col"])] = c["text"]
    return grid, nrows


ITEM_KEYS = ("品項", "品名", "數量", "單價", "金額", "備註")


def find_header(grid, nrows):
    """找品項表的標題列；標題可能是「品名 / 型號 / 規格」這種寫法。"""
    for r in range(nrows):
        cols = {}
        for (rr, col), t in sorted(grid.items()):
            n = norm(t)
            if rr != r or not n or len(n) > 20:
                continue
            for key in ITEM_KEYS:
                if key not in cols and key in n:
                    cols[key] = col
                    break
        if "品名" in cols and ("數量" in cols or "金額" in cols):
            return r, cols
    return None, {}


def extract_orders(doc):
    """一個 Word 可能有很多張單：遇到「單號：」就開始新的一張。
    回傳 [(訂單欄位 dict, 品項清單), ...]"""
    orders = []
    cur = None
    last_header = []

    def new_order():
        o = {"lines": [], "items": [], "status": "", "total": None, "blocks": [], "closed": False}
        orders.append(o)
        return o

    def add_line(line):
        nonlocal cur
        if not line.strip():
            return
        if LABEL_RE["單號"].search(line):
            cur = new_order()
        if cur is not None:
            cur["lines"].append(line)

    def add_table_rows(grid, r1, r2, cols):
        nonlocal cur
        if cur is None:
            cur = new_order()
        ncol = max((c for (_, c) in grid), default=0)
        note_col = cols.get("備註", ncol)
        for r in range(r1, r2):
            texts = [grid.get((r, c), "") for c in sorted(set(c for (rr, c) in grid if rr == r))]
            normed = [norm(t) for t in texts]
            is_total = any(n.startswith(TOTAL_WORDS) or "NT$" in n.upper() or "新台幣" in n for n in normed)
            if any(n.startswith(("總計數量", "總數量", "小計")) for n in normed):
                continue  # 數量小計列（例如「總計數量 / 總剩餘量」），不是品項也不是狀態
            if is_total:
                # 總計 / 總金額列：抓總金額與狀態（未請款、匯款日期…），不當成品項
                for t in texts:
                    n = norm(t).upper()
                    if "NT$" in n and cur["total"] is None:
                        num = re.sub(r"[^\d.\-]", "", n)
                        if num:
                            cur["total"] = to_value(num)
                note = grid.get((r, note_col), "").strip()
                nn = norm(note)
                if note and not cur["status"] and "NT$" not in nn.upper() and "新台幣" not in nn \
                        and not nn.startswith(TOTAL_WORDS):
                    cur["status"] = note
                continue
            get = lambda name: grid.get((r, cols[name]), "").strip() if name in cols else ""
            if not get("品名"):
                if get("備註") and not cur["status"]:
                    cur["status"] = get("備註")  # 例如空白列上的「扣預儲方案」
                continue
            if not (get("數量") or get("單價") or get("金額")):
                continue  # 只有品名、沒有數量金額的空白範本列
            cur["items"].append({
                "品項": get("品項"), "品名": get("品名"),
                "數量": to_value(get("數量")), "單價": to_value(get("單價")),
                "金額": to_value(get("金額")), "備註": get("備註"),
            })

    for b in collect_blocks(doc):
        if isinstance(b, Paragraph):
            for line in b.text.split("\n"):
                add_line(line)
            # 「合併」頁只保留：單號、日期、客戶、地址、電話、連絡人
            if cur is not None and not cur["closed"] and any(LABEL_RE[k].search(b.text) for k in KEEP_KEYS):
                cur["blocks"].append(b)
            continue
        grid, nrows = table_grid(b)
        head, cols = find_header(grid, nrows)
        ncols = max((c for (_, c) in grid), default=-1) + 1
        has_total = any("NT$" in norm(t).upper() for t in grid.values())
        if head is None and has_total and ncols >= 5:
            # 標題列是空白的表格：沿用前面表格的欄位位置（沒有就用標準格式）
            head = -1
            cols = last_header[1] if last_header and last_header[0] == ncols and "金額" in last_header[1] else \
                {"品項": 0, "品名": 1, "數量": ncols - 4, "單價": ncols - 3, "金額": ncols - 2, "備註": ncols - 1}
        elif head is not None:
            last_header[:] = [ncols, cols]
        if head is None:  # 不是品項表（例如排版用的表格）→ 當成文字
            for r in range(nrows):
                add_line(row_line(grid, r))
            continue
        for r in range(head):  # 標題列之前的列（單號、客戶…）
            add_line(row_line(grid, r))
        add_table_rows(grid, head + 1, nrows, cols)
        if not cur["closed"]:
            cur["blocks"].append(b)  # 出貨表格
            cur["closed"] = True

    result = []
    for o in orders:
        text = "\n".join(o["lines"])
        info = {}
        for key, rx in LABEL_RE.items():
            m = rx.search(text)  # 取這張單第一次出現的（避免抓到下方備註的「連絡人」）
            info[key] = m.group(1).strip() if m else ""
        info["日期"] = re.sub(r"\s*([/\-.])\s*", r"\1", info["日期"])
        info["客戶"] = re.sub(r"\s+", " ", info["客戶"].replace("\xa0", " ")).strip()
        info["狀態"] = o["status"]
        info["總計"] = o["total"]
        info["_blocks"] = o["blocks"]
        if info["單號"] or o["items"]:
            result.append((info, o["items"]))
    return result


def order_month(info, path):
    """先看單號（20260616A → 2026/06），單號不是日期格式才看「日期」。"""
    m = re.match(r"(20\d{2})(\d{2})(\d{2})", info.get("單號", ""))
    if m and 1 <= int(m.group(2)) <= 12 and 1 <= int(m.group(3)) <= 31:
        return int(m.group(1)), int(m.group(2))
    m = re.search(r"(\d{2,4})\s*[/\-.年]\s*(\d{1,2})", info.get("日期", ""))
    if m:
        y, mo = int(m.group(1)), int(m.group(2))
        if y < 1911:
            y += 1911  # 民國年
        if 1 <= mo <= 12:
            return y, mo
    import datetime as dt
    t = dt.datetime.fromtimestamp(Path(path).stat().st_mtime)
    return t.year, t.month


# ---------- 每月一個 Excel ----------

SUMMARY = "彙整"
COLUMNS = ["日期", "單號", "客戶", "統編", "連絡人", "品項", "品名",
           "數量", "單價", "金額", "備註", "狀態", "來源檔案"]
HEAD_FILL = PatternFill("solid", fgColor="DDEBF7")


def write_summary(ws, rows):
    """彙整頁：同客戶排在一起，每個客戶下面一列小計，最後一列合計。"""
    amt = COLUMNS.index("金額") + 1
    L = get_column_letter(amt)
    money = [COLUMNS.index(c) + 1 for c in ("數量", "單價", "金額")]
    ws.append(COLUMNS)
    sub_rows = []
    i = 0
    while i < len(rows):
        cust = rows[i].get("客戶", "")
        start = ws.max_row + 1
        while i < len(rows) and rows[i].get("客戶", "") == cust:
            ws.append([rows[i].get(c, "") for c in COLUMNS])
            i += 1
        end = ws.max_row
        n = len({r.get("單號") for r in rows if r.get("客戶", "") == cust})
        ws.append(["小計", "", cust, "", "", "", f"共 {n} 張單", "", "", f"=SUM({L}{start}:{L}{end})"])
        sub_rows.append(ws.max_row)
    last = ws.max_row
    if rows:
        total_row = last + 2
        ws.cell(row=total_row, column=1, value="合計")
        ws.cell(row=total_row, column=amt, value=f'=SUMIF(A2:A{last},"小計",{L}2:{L}{last})')
        for c in ws[total_row]:
            c.font = Font(bold=True)
        ws.cell(row=total_row, column=amt).number_format = "#,##0"
    for row in ws.iter_rows(min_row=1, max_row=last):
        for c in row:
            c.border = BORDER
            c.alignment = Alignment(vertical="center", wrap_text=False)
            if c.column in money and c.row > 1:
                c.number_format = "#,##0"
    for r in sub_rows:
        for c in ws[r]:
            c.font = Font(bold=True)
            c.fill = SUBTOTAL_FILL
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = HEAD_FILL
        c.alignment = Alignment(horizontal="center", vertical="center")
    for i, name in enumerate(COLUMNS, 1):
        w = max([display_width(name)] + [display_width(r.get(name, "")) for r in rows])
        ws.column_dimensions[get_column_letter(i)].width = min(w + 3, 45)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(COLUMNS))}{max(last, 1)}"
    ws.sheet_properties.tabColor = "4472C4"


def read_summary(ws):
    rows = []
    head = [c.value for c in ws[1]]
    for vals in ws.iter_rows(min_row=2, values_only=True):
        if not any(v not in (None, "") for v in vals) or vals[0] in ("合計", "小計"):
            continue
        rows.append({h: ("" if v is None else v) for h, v in zip(head, vals)})
    return rows


def customer_groups(orders):
    """[(info, items), ...] → 依客戶分組（客戶依筆畫/名稱排序，同客戶內依日期）。"""
    by = {}
    for info, items in orders:
        by.setdefault(info.get("客戶", ""), []).append((info, items))
    groups = []
    for cust in sorted(by):
        lst = sorted(by[cust], key=lambda o: (norm(o[0].get("日期", "")), o[0].get("單號", "")))
        total = 0
        for info, items in lst:
            t = info.get("總計")
            if not isinstance(t, (int, float)):
                t = sum(i["金額"] for i in items if isinstance(i.get("金額"), (int, float)))
            total += t
        groups.append((cust, [o[0]["_blocks"] for o in lst], total, len(lst)))
    return groups


def file_safe(name):
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", name).strip(" .")
    return name[:80] or "未填客戶"


def process(files, out_dir=None):
    """依「客戶 + 月份」分組：每個客戶每個月一個 Excel，
    放在「2026年06月」這種月份資料夾裡，檔名是「客戶名稱_2026年06月.xlsx」。
    回傳 (結果訊息, 錯誤訊息)。"""
    from openpyxl import load_workbook

    groups = {}   # (年, 月) -> {"files": {路徑: doc}, "rows": [...]}
    errors = []
    for f in files:
        p = Path(f)
        if p.name.startswith("~$"):
            continue
        try:
            doc = Document(p)
            orders = extract_orders(doc)
        except Exception as e:  # noqa: BLE001
            errors.append(f"{p.name}：讀取失敗（{e}）")
            continue
        if not orders:
            errors.append(f"{p.name}：找不到訂單資料")
            continue
        for info, items in orders:
            ym = order_month(info, p)
            g = groups.setdefault((ym, info.get("客戶", "")), {"files": {}, "rows": [], "orders": 0, "seen": {}})
            no = info.get("單號", "")
            prev = g["seen"].get(no)
            if no and prev and prev != p:
                # 同客戶同單號出現在另一份 Word：以後讀到的為準，移除前一份的
                g["files"][prev] = [o for o in g["files"][prev] if o[0].get("單號") != no]
                g["rows"] = [r for r in g["rows"] if not (r["單號"] == no and r["來源檔案"] == prev.name)]
                g["orders"] -= 1
            if no:
                g["seen"][no] = p
            g["files"].setdefault(p, []).append((info, items))
            g["orders"] += 1
            base = {k: info.get(k, "") for k in ("日期", "單號", "客戶", "統編", "連絡人", "狀態")}
            base["來源檔案"] = p.name
            for it in items or [{}]:
                g["rows"].append({**base, **it})

    results = []
    for ((y, mo), cust), g in sorted(groups.items()):
        base_dir = Path(out_dir) if out_dir else next(iter(g["files"])).parent
        folder = base_dir / f"{y}年{mo:02d}月"
        folder.mkdir(parents=True, exist_ok=True)
        dst = folder / f"{file_safe(cust)}_{y}年{mo:02d}月.xlsx"
        if dst.exists():
            wb = load_workbook(dst)
            old = read_summary(wb[SUMMARY]) if SUMMARY in wb.sheetnames else []
        else:
            wb = Workbook()
            wb.remove(wb.active)
            old = []

        names = {p.name for p in g["files"]}
        for p, file_orders in g["files"].items():  # 每個 Word 檔一頁「合併」：只放這個月的單
            sheet = safe_sheet_name(p.stem)
            if sheet in wb.sheetnames:  # 同一個 Word 再轉一次 → 覆蓋
                del wb[sheet]
            if file_orders:
                build_layout(wb.create_sheet(sheet), customer_groups(file_orders))

        new_nos = {r["單號"] for r in g["rows"] if r.get("單號")}
        rows = [r for r in old if r.get("來源檔案") not in names and r.get("單號") not in new_nos] + g["rows"]
        # 同客戶排在一起，客戶內依日期、單號；穩定排序，品項維持原順序
        rows.sort(key=lambda r: (str(r.get("客戶", "")), norm(str(r.get("日期", ""))), str(r.get("單號", ""))))

        if SUMMARY in wb.sheetnames:
            del wb[SUMMARY]
        write_summary(wb.create_sheet(SUMMARY, 0), rows)
        others = sorted((s for s in wb._sheets if s.title != SUMMARY), key=lambda s: s.title)
        wb._sheets = [wb[SUMMARY]] + others
        wb.active = 0
        n_orders = len({(r.get("單號"), r.get("客戶")) for r in rows})
        try:
            wb.save(dst)
            results.append(f"{folder.name}\\{dst.name}：本次 {g['orders']} 張單，這個月共 {n_orders} 張")
        except PermissionError:
            errors.append(f"{dst.name}：檔案正在開啟中，請先關閉 Excel 再轉換")
    return results, errors


# ---------- 執行介面 ----------

# ---------- 存檔資料夾（建議放 OneDrive / Google 雲端硬碟，換電腦也能接著編輯） ----------

def config_path():
    import os
    base = os.environ.get("APPDATA") or str(Path.home())
    return Path(base) / "WordToExcel" / "config.json"


def load_out_dir():
    import json
    try:
        d = json.loads(config_path().read_text(encoding="utf-8")).get("out_dir")
        return d if d and Path(d).is_dir() else None
    except Exception:  # noqa: BLE001
        return None


def save_out_dir(d):
    import json
    p = config_path()
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(json.dumps({"out_dir": str(d)}, ensure_ascii=False), encoding="utf-8")


def cloud_default():
    """找電腦上的雲端同步資料夾（OneDrive、Google 雲端硬碟）。"""
    import os
    cands = [os.environ.get(k) for k in ("OneDrive", "OneDriveConsumer", "OneDriveCommercial")]
    home = Path.home()
    cands += [str(home / "OneDrive"), str(home / "Google Drive" / "我的雲端硬碟"),
              str(home / "Google Drive" / "My Drive"), "G:\\我的雲端硬碟", "G:\\My Drive"]
    for c in cands:
        if c and Path(c).is_dir():
            return str(Path(c) / "訂貨彙整")
    return None


def gui():
    """雙擊執行檔時：選 Word 檔 → 確認存檔資料夾 → 轉換。"""
    import os
    import tkinter as tk
    from tkinter import filedialog, messagebox

    root = tk.Tk()
    root.withdraw()
    files = filedialog.askopenfilenames(
        title="選擇要轉換的 Word 檔（可多選，不同月份會自動分開）",
        filetypes=[("Word 檔案", "*.docx")],
    )
    if not files:
        return

    out_dir = load_out_dir()
    if out_dir:
        ans = messagebox.askyesnocancel(
            "存檔位置",
            f"Excel 會存到：\n{out_dir}\n\n按「是」繼續\n按「否」換一個資料夾",
        )
        if ans is None:
            return
        if ans is False:
            out_dir = None
    if not out_dir:
        suggest = cloud_default()
        messagebox.showinfo(
            "選擇存檔資料夾",
            "請選擇 Excel 要存放的資料夾。\n\n"
            "想在不同電腦用同一個帳號接著編輯，請選 OneDrive 或 Google 雲端硬碟裡的資料夾"
            + (f"\n（建議：{suggest}）" if suggest else "") + "。",
        )
        if suggest:
            Path(suggest).mkdir(parents=True, exist_ok=True)
        out_dir = filedialog.askdirectory(
            title="選擇 Excel 存檔資料夾",
            initialdir=suggest or str(Path(files[0]).parent),
        )
        if not out_dir:
            return
        save_out_dir(out_dir)  # 記住，下次不用再選

    results, errors = process(files, out_dir)
    msg = ""
    if results:
        months = sorted({r.split("\\")[0] for r in results})
        shown = results if len(results) <= 12 else results[:12] + [f"……其餘 {len(results) - 12} 個檔案"]
        msg += (f"完成！共 {len(results)} 個客戶檔案，依月份放在：\n{out_dir}\n"
                f"（{'、'.join(months)}）\n\n" + "\n".join(shown))
    msg += f"\n\n程式版本：{VERSION}"
    if errors:
        msg += "\n\n有問題的檔案：\n" + "\n".join(errors)
    (messagebox.showerror if errors and not results else messagebox.showinfo)(f"Word 轉 Excel {VERSION}", msg.strip())
    if results:
        os.startfile(out_dir)


def expand(args):
    out = []
    for a in args:
        p = Path(a)
        if p.is_dir():
            out += sorted(p.glob("*.docx"))
        elif p.suffix.lower() == ".docx":
            out.append(p)
    return out


if __name__ == "__main__":
    if len(sys.argv) < 2:
        gui()
    else:
        results, errors = process(expand(sys.argv[1:]))
        print("\n".join(results + errors + [f"程式版本：{VERSION}"]))
