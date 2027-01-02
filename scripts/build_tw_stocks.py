#!/usr/bin/env python3
"""台股選股資料：只用證交所（TWSE）與櫃買中心（TPEx）的官方公開資料。

data/tw_stocks.json   每日更新：最新股價、估值、月營收、季報、三大法人、短期走勢
data/tw_history.json  每月更新：2012 年度起的 EPS、ROE、股利、本益比，與 2016/4 起的月底含息股價（回測用）

歷年 EPS、ROE、股利由交易所每日公布的本益比、淨值比、殖利率推算（EPS = 股價 ÷ 本益比），
都是當時市場看得到的數字，也包含後來下市的公司，所以回測不會用到未來資料或只挑到存活的股票。
已公布的資料快取在 .cache/tw/；第一次執行約 30 分鐘，之後只抓新的部分。
"""
import bisect, calendar, datetime as dt, http.client, json, math, re, statistics, sys, time, urllib.error, urllib.request
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
CACHE = ROOT / '.cache' / 'tw'
OUT, HIST = ROOT / 'data' / 'tw_stocks.json', ROOT / 'data' / 'tw_history.json'
TWSE, TPEX = 'https://www.twse.com.tw/rwd/zh', 'https://www.tpex.org.tw/www/zh-tw'
TWSE_API, TPEX_API = 'https://openapi.twse.com.tw/v1', 'https://www.tpex.org.tw/openapi/v1'
TZ = dt.timezone(dt.timedelta(hours=8))
PAUSE = {'www.twse.com.tw': 5}      # 秒；證交所會擋太頻繁的連線，其他主機 2 秒
DAYS, INSTI = 62, 20
Y0, BT0 = 2013, (2016, 4)           # 第一個年度快照、回測起點
LIMIT = 0.115        # 漲跌停 10%；超過又沒有除權息，視為減資、分割等
_last = {}


def get(url):
    """抓 JSON；同一主機依 PAUSE 間隔，失敗重試，最後仍失敗就拋出例外。"""
    host = url.split('/')[2]
    for attempt in range(6):
        wait = PAUSE.get(host, 2) - (time.monotonic() - _last.get(host, -99))
        if wait > 0:
            time.sleep(wait)
        try:
            req = urllib.request.Request(url, headers={'User-Agent': 'Mozilla/5.0', 'Accept': 'application/json'})
            with urllib.request.urlopen(req, timeout=60) as r:
                return json.loads(r.read().decode('utf-8-sig'))
        except (OSError, http.client.HTTPException, ValueError) as e:
            err = e
            blocked = isinstance(e, urllib.error.HTTPError)      # 被擋就等久一點；單純斷線很快再試
            print(f'重試 {attempt + 1}：{url[8:110]} {e!r}'[:220], file=sys.stderr, flush=True)
            if attempt < 5:
                time.sleep((20 if blocked else 4) * 2 ** attempt)
        finally:
            _last[host] = time.monotonic()
    raise RuntimeError(f'{url}: {err}')


def num(v):
    s = re.sub(r'<[^>]*>|[,\s%+]', '', str(v if v is not None else ''))
    try:
        x = float(s)
        return x if math.isfinite(x) else None
    except ValueError:
        return None


def is_stock(code):
    return bool(re.fullmatch(r'(?!91)[1-9]\d{3}', code))   # 普通股；排除 ETF、特別股、權證、存託憑證


def table(doc, *need):
    """從回應裡找出含指定欄位的表格，回傳 dict 列表；當天沒有資料時回傳 []。"""
    for t in doc.get('tables') or [doc]:
        fields = [re.sub(r'<[^>]*>|\s', '', str(f)) for f in (t.get('fields') or [])]
        if all(n in fields for n in need):
            return [dict(zip(fields, r)) for r in t.get('data') or []]
    if any(t.get('data') for t in doc.get('tables') or [doc]):
        raise RuntimeError(f'欄位改變，找不到 {need}')
    return []


def cached(name, day, fetch):
    """已公布的資料不會再變，存成檔案；今天還沒公布的空結果不快取。"""
    f = CACHE / f'{name}-{day:%Y%m%d}.json'
    if f.exists():
        return json.loads(f.read_text())
    data = fetch(day)
    if data or day < dt.datetime.now(TZ).date() - dt.timedelta(days=3):
        f.write_text(json.dumps(data, ensure_ascii=False, separators=(',', ':')))
    return data


TR = '發行量加權股價報酬指數'


def prices_twse(day):
    doc = get(f'{TWSE}/afterTrading/MI_INDEX?date={day:%Y%m%d}&type=ALLBUT0999&response=json')
    rows = table(doc, '證券代號', '收盤價', '成交股數', '成交金額')
    out = {r['證券代號'].strip(): [r['證券名稱'].strip(), num(r['收盤價']), num(r['成交股數']), num(r['成交金額'])]
           for r in rows if is_stock(r['證券代號'].strip())}
    for t in doc.get('tables') or []:
        for r in t.get('data') or []:
            if str(r[0]).strip() == TR:
                out[TR] = num(r[1])          # 含息大盤，回測的比較基準
    return out


def prices_tpex(day):
    rows = table(get(f'{TPEX}/afterTrading/dailyQuotes?date={day:%Y/%m/%d}&type=EW&response=json'),
                 '代號', '收盤', '成交股數', '成交金額(元)')
    return {r['代號'].strip(): [r['名稱'].strip(), num(r['收盤']), num(r['成交股數']), num(r['成交金額(元)'])]
            for r in rows if is_stock(r['代號'].strip())}


def insti_twse(day):
    rows = table(get(f'{TWSE}/fund/T86?date={day:%Y%m%d}&selectType=ALLBUT0999&response=json'),
                 '證券代號', '外陸資買賣超股數(不含外資自營商)', '投信買賣超股數', '三大法人買賣超股數')
    return {r['證券代號'].strip(): [num(r[k]) or 0 for k in ('外陸資買賣超股數(不含外資自營商)', '投信買賣超股數', '三大法人買賣超股數')]
            for r in rows if is_stock(r['證券代號'].strip())}


def insti_tpex(day):
    # 每個法人的欄位都叫「買賣超股數」，只能依位置讀
    doc = get(f'{TPEX}/insti/dailyTrade?type=Daily&sect=EW&date={day:%Y/%m/%d}&response=json')
    rows = (doc.get('tables') or [{}])[0].get('data') or []
    if rows and len(rows[0]) != 24:
        raise RuntimeError(f'櫃買三大法人欄位改變：{len(rows[0])} 欄')
    return {r[0].strip(): [num(r[4]) or 0, num(r[13]) or 0, num(r[23]) or 0] for r in rows if is_stock(r[0].strip())}


def val_twse(day):
    rows = table(get(f'{TWSE}/afterTrading/BWIBBU_d?date={day:%Y%m%d}&selectType=ALL&response=json'), '證券代號', '本益比')
    return {r['證券代號'].strip(): [num(r['本益比']), num(r['股價淨值比']), num(r['殖利率(%)']), None] for r in rows}


def val_tpex(day):
    rows = table(get(f'{TPEX}/afterTrading/peQryDate?date={day:%Y/%m/%d}&response=json'), '股票代號', '本益比')
    return {r['股票代號'].strip(): [num(r['本益比']), num(r['股價淨值比']), num(r['殖利率(%)']), num(r.get('每股股利'))] for r in rows}


def roc(s):
    """民國日期（105年01月06日、105/01/05、1050108）轉 YYYYMMDD。"""
    m = re.match(r'(\d{2,3})\D?(\d{2})\D?(\d{2})', s.strip())
    return f'{int(m[1]) + 1911}{m[2]}{m[3]}'


def events(rows, code, date, before, after):
    out = []
    for r in rows:
        b, a = num(r[before]), num(r[after])
        if b and a and is_stock(r[code].strip()):
            out.append([r[code].strip(), roc(r[date]), a / b])
    return out


def ex_twse(y):
    return events(table(get(f'{TWSE}/exRight/TWT49U?startDate={y}0101&endDate={y}1231&response=json'), '股票代號', '除權息參考價'),
                  '股票代號', '資料日期', '除權息前收盤價', '除權息參考價')


def ex_tpex(y):
    return events(table(get(f'{TPEX}/bulletin/exDailyQ?startDate={y}/01/01&endDate={y}/12/31&response=json'), '代號', '除權息參考價'),
                  '代號', '除權息日期', '除權息前收盤價', '除權息參考價')


def cap_twse(y):
    """減資與變更面額。"""
    q = f'startDate={y}0101&endDate={y}1231&response=json'
    return [e for path in ('reducation/TWTAUU', 'change/TWTB8U')
            for e in events(table(get(f'{TWSE}/{path}?{q}'), '股票代號', '恢復買賣參考價'),
                            '股票代號', '恢復買賣日期', '停止買賣前收盤價格', '恢復買賣參考價')]


def cap_tpex(y):
    q = f'startDate={y}/01/01&endDate={y}/12/31&response=json'
    return (events(table(get(f'{TPEX}/bulletin/revivt?{q}'), '股票代號', '減資恢復買賣開始日參考價格'),
                   '股票代號', '恢復買賣日期', '最後交易日之收盤價格', '減資恢復買賣開始日參考價格')
            + events(table(get(f'{TPEX}/bulletin/pvChgRslt?{q}'), '證券代號', '恢復買賣開始參考價'),
                     '證券代號', '恢復買賣日期', '最後交易日之收盤價格', '恢復買賣開始參考價'))


def yearly(name, y, fetch, today):
    """過去年度的事件不會再變；今年的每次重抓。"""
    f = CACHE / f'{name}-{y}.json'
    if f.exists():
        return json.loads(f.read_text())
    data = fetch(y)
    if y < today.year:
        f.write_text(json.dumps(data))
    return data


def pick(row, *keys):
    return next((row[k] for k in keys if row.get(k) not in (None, '')), None)


def pct(a, b):
    return round((a / b - 1) * 100, 2) if a is not None and b else None


def sig(x, n=4):
    return None if x is None else float(f'{x:.{n}g}')


def rank(rows, key, high=True):
    """全市場百分位 0–100；同值取平均名次。"""
    vals = sorted(r[key] for r in rows if r[key] is not None)
    out = {}
    for r in rows:
        if r[key] is not None and len(vals) > 1:
            p = (bisect.bisect_left(vals, r[key]) + bisect.bisect_right(vals, r[key]) - 1) / 2 / (len(vals) - 1) * 100
            out[r['code']] = p if high else 100 - p
    return out


# 五個面向，各由幾項指標的全市場百分位平均而成；至少要有一半的指標才給分
FACTORS = {
    'sValue': [('ey', True), ('pb', False), ('yield', True)],
    'sGrowth': [('revYoY', True), ('cumYoY', True)],
    'sQuality': [('roe', True), ('opm', True), ('npm', True)],
    'sChip': [('insti5', True), ('insti20', True), ('trust20', True)],
    'sTrend': [('r20', True), ('r60', True), ('r240', True)],
}


class Market:
    """某一天的資料 = 上市 + 上櫃。兩個主機各用一條執行緒，彼此不互相等。"""
    def __init__(self):
        self.twse = ThreadPoolExecutor(1)
        self.jobs = {}

    def trading(self, day):
        """櫃買當天有行情就是交易日，並排入證交所的下載。"""
        if day.weekday() > 4 or not cached('px-tpex', day, prices_tpex):
            return False
        self.want('px', day, prices_twse)
        return True

    def want(self, kind, day, fetch):
        if (kind, day) not in self.jobs:
            self.jobs[kind, day] = self.twse.submit(cached, f'{kind}-twse', day, fetch)

    def both(self, kind, day, tpex):
        t, o = self.jobs[kind, day].result(), cached(f'{kind}-tpex', day, tpex)
        if not t or not o:
            raise RuntimeError(f'{kind} {day}：上市 {len(t)} 檔、上櫃 {len(o)} 檔，資料不完整')
        return t, o


def last_trading(mkt, day, back=15):
    for _ in range(back):
        if mkt.trading(day):
            return day
        day -= dt.timedelta(days=1)
    raise RuntimeError(f'{day} 前後找不到交易日')


def write(path, meta, cols, rows):
    dump = lambda x: json.dumps(x, ensure_ascii=False, separators=(',', ':'))
    tmp = path.with_suffix('.tmp')
    # 一檔股票一行，git 差異比較小也比較好讀
    tmp.write_text('{"meta":' + dump(meta) + ',"cols":' + dump(cols) + ',"rows":[\n' + ',\n'.join(map(dump, rows)) + '\n]}\n', encoding='utf-8')
    tmp.replace(path)


def main():
    CACHE.mkdir(parents=True, exist_ok=True)
    today, mkt = dt.datetime.now(TZ).date(), Market()

    # ---- 要抓哪些日子 ----
    days, d = [], today
    while len(days) < DAYS:
        if mkt.trading(d):
            days.append(d)
        d -= dt.timedelta(days=1)
        if (today - d).days > DAYS * 2 + 30:
            raise RuntimeError('交易日不足')
    days.reverse()
    last = days[-1]
    for d in days[-INSTI:]:
        mkt.want('insti', d, insti_twse)
    # 每年 4 月中（年報 3/31 截止後）看上一年度獲利；每年年底看上一年度股利（此時都已公布）
    aprs = [last_trading(mkt, dt.date(y, 4, 15)) for y in range(Y0, last.year + 1) if dt.date(y, 4, 15) <= last]
    month_end = lambda y, m: dt.date(y, m, calendar.monthrange(y, m)[1])
    decs = [last_trading(mkt, month_end(y, 12)) for y in range(Y0 - 1, last.year + 1) if month_end(y, 12) < today]
    months = []
    y, m = BT0
    while month_end(y, m) < today:
        months.append(last_trading(mkt, month_end(y, m)))
        y, m = (y, m + 1) if m < 12 else (y + 1, 1)
    for d in [last, *aprs, *decs]:
        mkt.want('val', d, val_twse)
    years = range(Y0 - 1, today.year + 1)
    twse_ev = [mkt.twse.submit(yearly, n, y, f, today) for n, f in (('ex-twse', ex_twse), ('cap-twse', cap_twse)) for y in years]
    for d in days[-INSTI:]:
        cached('insti-tpex', d, insti_tpex)
    for d in {last, *aprs, *decs}:
        cached('val-tpex', d, val_tpex)
    print('櫃買完成，等待證交所', len(mkt.jobs), '項', flush=True)

    px, val = {}, {}
    for d in sorted({*days, *aprs, *decs, *months}):
        t, o = mkt.both('px', d, prices_tpex)
        px[d] = {**t, **o}
    for d in {last, *aprs, *decs}:
        t, o = mkt.both('val', d, val_tpex)
        val[d] = {**t, **o}
    caps = [e for y in years for e in yearly('cap-tpex', y, cap_tpex, today)] + [e for j in twse_ev[len(years):] for e in j.result()]
    exs = [e for y in years for e in yearly('ex-tpex', y, ex_tpex, today)] + [e for j in twse_ev[:len(years)] for e in j.result()]
    ev, cap = {}, {}
    for c, k, f in {tuple(e) for e in exs + caps}:
        ev.setdefault(c, []).append((k, f))
    for c, k, f in {tuple(e) for e in caps}:
        cap.setdefault(c, []).append((k, f))
    key = lambda d: f'{d:%Y%m%d}'

    def factor(src, code, a, b):
        """(a, b] 之間所有除權息／減資／分割的累積比例。"""
        return math.prod(f for k, f in src.get(code, ()) if key(a) < k <= key(b))

    # ---- 歷史檔：月底含息指數與年度財務 ----
    codes = sorted({c for d in (*months, *aprs, *decs) for c in px[d] if c != TR})
    hrows = []
    for c in codes:
        idx, prev, acc = [], None, 1.0
        for d in months:
            row = px[d].get(c)
            if row and row[1]:
                if prev:
                    acc /= factor(ev, c, prev, d)
                idx.append(sig(row[1] * acc, 5))
                prev = d
            else:
                idx.append(None)
        def snap(d):
            """該日 [本益比, ROE, 換算成現在股數的 EPS, 股利]；本益比空白代表近四季虧損，EPS 記 0。"""
            v, p = val[d].get(c), (px[d].get(c) or [0, None])[1]
            if not v:
                return None, None, None, None
            pe, pb, yld, div = v
            f = factor(cap, c, d, last)
            if div is None and yld is not None and p:
                div = yld * p / 100
            return (pe or None, round(pb / pe * 100, 1) if pe and pb else None,
                    sig(p / pe * f) if pe and p else 0 if p else None, sig(div * f) if div is not None else None)
        A, Z = [snap(d) for d in aprs], [snap(d) for d in decs]
        if not any(x is not None for x in idx) or not any(a[2] is not None for a in A):
            continue
        name = next(px[d][c][0] for d in reversed(sorted(px)) if c in px[d])
        amt = [round((px[d].get(c) or [0, 0, 0, 0])[3] / 1e8, 2) if px[d].get(c) and px[d][c][3] else 0 for d in aprs]
        hrows.append([c, name, [a[2] for a in A], [a[1] for a in A], [z[3] for z in Z], [a[0] for a in A], [z[0] for z in Z], amt, idx])
    bench = [px[d].get(TR) for d in months]
    hmeta = {'months': [f'{d:%Y-%m}' for d in months], 'aprs': [str(d) for d in aprs], 'decs': [str(d) for d in decs], 'bench': bench}
    print('歷史', len(hrows), '檔', len(months), '個月', flush=True)
    if None in bench or len(hrows) < 1700:
        sys.exit('歷史資料不完整，不更新')

    # ---- 每日檔 ----
    openapi = lambda a, b: {pick(r, '公司代號', 'SecuritiesCompanyCode'): r for r in get(f'{TWSE_API}/{a}') + get(f'{TPEX_API}/{b}')}
    revenue = openapi('opendata/t187ap05_L', 'mopsfin_t187ap05_O')
    income = openapi('opendata/t187ap14_L', 'mopsfin_t187ap14_O')
    insti = []
    for d in days[-INSTI:]:
        t, o = mkt.jobs['insti', d].result(), cached('insti-tpex', d, insti_tpex)
        insti.append((d, {**t, **o} if t and o else None))
    if insti[-1][1] is None:                # 法人資料比收盤價晚公布
        insti.pop()
    if any(v is None for _, v in insti):
        sys.exit('三大法人資料不完整，不更新')
    tpex_codes = cached('px-tpex', last, prices_tpex)
    year_ago = max((m for m in months if (last - m).days >= 350), default=months[0])

    rows = []
    for code in px[last]:
        if code == TR or not px[last][code][1]:
            continue                        # 今天沒有成交價（停牌）
        h = [(d, px[d][code][1] * factor(ev, code, d, last), px[d][code][2] or 0, px[d][code][3] or 0)
             for d in days if code in px[d] and px[d][code][1]]
        c, v = [x[1] for x in h], [x[2] for x in h]
        rv, inc = revenue.get(code, {}), income.get(code, {})
        pe, pb, yld, _ = val[last].get(code, (None,) * 4)
        ago = lambda n: c[-1 - n] if len(c) > n else None
        ma = lambda n: sum(c[-n:]) / n if len(c) >= n else None
        vols = {x[0]: x[2] for x in h}
        def net(n, i):
            """近 n 日買賣超占同期成交量 %。"""
            total = sum(vols.get(d, 0) for d, _ in insti[-n:])
            return round(sum(m.get(code, (0, 0, 0))[i] for _, m in insti[-n:]) / total * 100, 2) if total else None
        sales = num(pick(inc, '營業收入'))
        margin = lambda k: round(num(inc.get(k)) / sales * 100, 2) if sales and num(inc.get(k)) is not None else None
        lr = [math.log(b / a) for a, b in zip(c, c[1:])]
        y1 = px[year_ago].get(code)
        rd = lambda x: None if x is None else round(x, 2)
        rows.append({
            'code': code, 'name': px[last][code][0], 'mkt': '上櫃' if code in tpex_codes else '上市',
            'ind': (pick(rv, '產業別') or '其他').strip(), 'close': px[last][code][1], 'chg': pct(c[-1], ago(1)),
            'amt20': round(sum(x[3] for x in h[-20:]) / len(h[-20:]) / 1e8, 3),
            'volR': round(v[-1] / (sum(v[-21:-1]) / 20), 2) if len(v) > 20 and sum(v[-21:-1]) else None,
            'pe': pe or None, 'pb': pb or None, 'yield': yld,
            'ey': 100 / pe if pe else (0 if code in val[last] else None),
            'roe': round(pb / pe * 100, 1) if pe and pb else None,
            'eps': num(pick(inc, '基本每股盈餘(元)', '基本每股盈餘')),
            'opm': margin('營業利益'), 'npm': margin('稅後淨利'),
            'revYoY': rd(num(rv.get('營業收入-去年同月增減(%)'))), 'cumYoY': rd(num(rv.get('累計營業收入-前期比較增減(%)'))),
            'foreign20': net(20, 0), 'trust20': net(20, 1), 'trust5': net(5, 1), 'insti5': net(5, 2), 'insti20': net(20, 2),
            'r20': pct(c[-1], ago(20)), 'r60': pct(c[-1], ago(60)),
            'r240': pct(c[-1], y1[1] * factor(ev, code, year_ago, last)) if y1 and y1[1] else None,
            'dMa20': pct(c[-1], ma(20)), 'dMa60': pct(c[-1], ma(60)),
            'vola': round(statistics.stdev(lr) * math.sqrt(244) * 100, 1) if len(lr) >= 40 else None,
        })
    for f, parts in FACTORS.items():
        ranks = [rank(rows, k, hi) for k, hi in parts]
        for r in rows:
            got = [m[r['code']] for m in ranks if r['code'] in m]
            r[f] = round(sum(got) / len(got)) if len(got) * 2 >= len(parts) else None

    period = lambda src, *k: next((str(pick(r, *k)) for r in src.values() if pick(r, *k)), None)
    meta = {'date': str(last), 'instiDate': str(insti[-1][0]), 'revMonth': period(revenue, '資料年月'),
            'quarter': f"{period(income, '年度', 'Year')}Q{period(income, '季別', 'Season')}"}
    filled = {k: sum(r[k] is not None for r in rows) for k in ('pe', 'pb', 'eps', 'opm', 'revYoY', 'insti5', 'r60', 'r240')}
    print(len(rows), '檔', filled, meta)
    if len(rows) < 1500 or any(filled[k] < len(rows) * .6 for k in filled):
        sys.exit('資料不完整，保留舊檔')
    cols = [k for k in rows[0] if k != 'ey']
    write(OUT, meta, cols, [[r[k] for k in cols] for r in sorted(rows, key=lambda r: r['code'])])
    write(HIST, hmeta, ['code', 'name', 'eps', 'roe', 'div', 'peA', 'peD', 'amt', 'px'], hrows)


if __name__ == '__main__':
    main()
