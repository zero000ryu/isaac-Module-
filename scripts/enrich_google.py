#!/usr/bin/env python3
"""Add Google Maps rating / review count / website to data/google.json via the official Places API (New).

Needs env GOOGLE_MAPS_API_KEY (a Google Cloud key with "Places API (New)" enabled; billing applies,
see README). Without the key this script does nothing, so the scheduled job still succeeds.

Each run refreshes at most --limit clinics, oldest first, so cost stays predictable and every clinic
is re-checked about every (open clinics / limit) runs.
"""
import argparse, datetime as dt, json, os, re, sys, time, urllib.request, urllib.error

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, 'data')
URL = 'https://places.googleapis.com/v1/places:searchText'
FIELDS = ','.join('places.' + f for f in (
    'id', 'displayName', 'formattedAddress', 'nationalPhoneNumber', 'rating', 'userRatingCount',
    'websiteUri', 'googleMapsUri', 'businessStatus', 'regularOpeningHours'))


def digits(s):
    d = re.sub(r'\D', '', s or '')
    return d[-8:]  # local number without area code differences


def norm(s):
    return re.sub(r'[\s()（）]', '', s or '').replace('台', '臺')


def search(key, query):
    body = json.dumps({'textQuery': query, 'languageCode': 'zh-TW', 'regionCode': 'TW', 'pageSize': 3}).encode()
    req = urllib.request.Request(URL, data=body, method='POST', headers={
        'Content-Type': 'application/json', 'X-Goog-Api-Key': key, 'X-Goog-FieldMask': FIELDS})
    with urllib.request.urlopen(req, timeout=30) as r:
        return json.load(r).get('places', [])


def pick(clinic, places):
    """Accept a result only if the phone matches, or the name matches and it sits in the same district."""
    pd = digits(clinic.get('phone'))
    for p in places:
        if pd and len(pd) >= 7 and digits(p.get('nationalPhoneNumber')) == pd:
            return p, 'phone'
    n = norm(clinic['name'])
    for p in places:
        pn = norm((p.get('displayName') or {}).get('text'))
        addr = norm(p.get('formattedAddress'))
        if pn and (pn == n or n in pn or pn in n) and clinic.get('district', '') in addr:
            return p, 'name'
    return None, None


def opening_periods(h):
    """Google regularOpeningHours -> [[day 0=Mon..6=Sun, 'HHMM', 'HHMM'], ...] plus the text Google shows."""
    if not h:
        return None
    out = []
    for p in h.get('periods') or []:
        o, c = p.get('open') or {}, p.get('close') or {}
        if 'day' not in o:
            continue
        day = (o['day'] + 6) % 7  # Google: 0 = Sunday
        start = f"{o.get('hour', 0):02d}{o.get('minute', 0):02d}"
        end = f"{c.get('hour', 23):02d}{c.get('minute', 59):02d}" if c else '2359'
        if c and c.get('day') != o['day']:
            end = '2359'  # runs past midnight
        out.append([day, start, end])
    return {'periods': out, 'text': h.get('weekdayDescriptions') or []}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--limit', type=int, default=int(os.environ.get('GOOGLE_LIMIT', 30)))
    ap.add_argument('--max-age-days', type=int, default=30)
    # Text Search with rating / website is billed as "Text Search Enterprise": 1,000 free calls a
    # month. Count every call we make and never pass this, however often the workflow runs.
    ap.add_argument('--monthly-cap', type=int, default=int(os.environ.get('GOOGLE_MONTHLY_CAP', 950)))
    a = ap.parse_args()
    key = os.environ.get('GOOGLE_MAPS_API_KEY', '').strip()
    if not key:
        print('GOOGLE_MAPS_API_KEY not set; skipping Google enrichment', file=sys.stderr)
        return
    clinics = json.load(open(os.path.join(DATA, 'dental.json'), encoding='utf-8'))['clinics']
    gpath = os.path.join(DATA, 'google.json')
    g = json.load(open(gpath, encoding='utf-8')) if os.path.exists(gpath) else {}
    today = dt.date.today()
    cutoff = (today - dt.timedelta(days=a.max_age_days)).isoformat()
    todo = [c for c in clinics if c['status'] != '已終止' and g.get(c['code'], {}).get('fetched', '') < cutoff]
    todo.sort(key=lambda c: g.get(c['code'], {}).get('fetched', ''))
    upath = os.path.join(DATA, 'google_usage.json')
    usage = json.load(open(upath, encoding='utf-8')) if os.path.exists(upath) else {}
    month = dt.datetime.now(dt.timezone.utc).strftime('%Y-%m')
    allowed = max(0, min(a.limit, a.monthly_cap - usage.get(month, 0)))
    if allowed < a.limit:
        print(f'google: {usage.get(month, 0)} calls already this month, cap {a.monthly_cap}; doing {allowed}', file=sys.stderr)
    done = found = 0
    for c in todo[:allowed]:
        usage[month] = usage.get(month, 0) + 1
        try:
            places = search(key, f"{c['name']} {c.get('address', '')}")
        except urllib.error.HTTPError as e:
            print('Places API error', e.code, e.read()[:300], file=sys.stderr)
            if e.code in (400, 401, 403):
                break  # bad key / API not enabled / quota: stop instead of burning requests
            continue
        p, how = pick(c, places)
        rec = {'fetched': today.isoformat()}
        if p:
            found += 1
            rec.update({'googlePlaceId': p.get('id'), 'googleRating': p.get('rating'), 'googleReviews': p.get('userRatingCount'),
                        'website': p.get('websiteUri'), 'googleUrl': p.get('googleMapsUri'),
                        'businessStatus': p.get('businessStatus'), 'matchedBy': how,
                        'hours': opening_periods(p.get('regularOpeningHours'))})
        g[c['code']] = {k: v for k, v in rec.items() if v not in (None, '')}
        done += 1
        time.sleep(0.1)
    with open(gpath, 'w', encoding='utf-8') as f:
        json.dump(g, f, ensure_ascii=False, indent=0, sort_keys=True)
    with open(upath, 'w', encoding='utf-8') as f:
        json.dump(usage, f, indent=0, sort_keys=True)
    print(f'google: calls this month {usage.get(month, 0)}/{a.monthly_cap}; checked {done}, matched {found}, remaining stale {max(0, len(todo) - done)}', file=sys.stderr)


if __name__ == '__main__':
    main()
