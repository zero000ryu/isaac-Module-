#!/usr/bin/env python3
"""Website, email, LINE, Facebook and Instagram for dental clinics from OpenStreetMap (no key needed).

OpenStreetMap data is © OpenStreetMap contributors, licensed under the ODbL
(https://www.openstreetmap.org/copyright); build_dental.py lists it as a source with that credit.

Downloads every dentist in Taiwan once (one Overpass API query), then matches each one to a clinic
by phone number, or by name when the name is unique in that city. Results go to data/osm.json keyed
by 醫事機構代碼. If Overpass cannot be reached, the previous data/osm.json is kept.
"""
import datetime as dt, json, os, re, sys, time, urllib.parse, urllib.request

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, 'data')
UA = 'dental-roster-builder/1.0 (internal clinic directory)'
SERVERS = ['https://overpass-api.de/api/interpreter', 'https://overpass.kumi.systems/api/interpreter',
           'https://overpass.private.coffee/api/interpreter']
QUERY = ('[out:json][timeout:180];area["ISO3166-1"="TW"][admin_level=2]->.tw;'
         '(nwr["amenity"="dentist"](area.tw);nwr["healthcare"="dentist"](area.tw););out tags center;')
CITY_FIX = str.maketrans({'台': '臺'})
SUFFIX = re.compile(r'(牙醫診所|齒顎矯正牙醫診所|牙科診所|牙醫|牙科|診所)$')


def download():
    body = urllib.parse.urlencode({'data': QUERY}).encode()
    for url in SERVERS:
        for i in range(2):
            try:
                req = urllib.request.Request(url, data=body, headers={'User-Agent': UA})
                with urllib.request.urlopen(req, timeout=240) as r:
                    return json.load(r)['elements']
            except Exception as e:
                print('  overpass', url, repr(e)[:120], file=sys.stderr)
                time.sleep(10)
    return None


def digits(p):
    d = re.sub(r'\D', '', p or '')
    if d.startswith('886'):
        d = '0' + d[3:]
    return d


def phones(tags):
    out = set()
    for k in ('phone', 'contact:phone', 'contact:mobile', 'mobile'):
        for p in re.split(r'[;,/]', tags.get(k, '')):
            d = digits(p)
            if len(d) >= 8:
                out.add(d[-8:])
    return out


def core(name):
    n = re.sub(r'[\s()（）.。,，、·・]', '', (name or '')).translate(CITY_FIX)
    return SUFFIX.sub('', n)


def city_of(tags):
    for k in ('addr:city', 'addr:province', 'is_in:city', 'addr:county'):
        v = tags.get(k, '').translate(CITY_FIX)
        if v:
            return v
    return ''


def contacts(tags):
    out = {}
    for k in ('website', 'contact:website', 'url'):
        v = tags.get(k, '').split(';')[0].strip()
        if v:
            if not v.startswith('http'):
                v = 'https://' + v
            if 'facebook.com' in v:
                out.setdefault('facebook', v)
            elif 'line.me' in v or 'lin.ee' in v:
                out.setdefault('line', v)
            elif 'instagram.com' in v:
                out.setdefault('instagram', v)
            else:
                out.setdefault('website', v)
            break
    for k, field in (('email', 'email'), ('contact:email', 'email'), ('contact:facebook', 'facebook'), ('facebook', 'facebook'),
                     ('contact:line', 'line'), ('line', 'line'), ('contact:instagram', 'instagram'), ('instagram', 'instagram')):
        v = tags.get(k, '').split(';')[0].strip()
        if v and field not in out:
            if field == 'facebook' and not v.startswith('http'):
                v = 'https://www.facebook.com/' + v.lstrip('@')
            if field == 'instagram' and not v.startswith('http'):
                v = 'https://www.instagram.com/' + v.lstrip('@')
            out[field] = v
    return out


def main():
    path = os.path.join(DATA, 'osm.json')
    elements = download()
    if elements is None:
        print('osm: Overpass unreachable; keeping previous data/osm.json', file=sys.stderr)
        return
    clinics = [c for c in json.load(open(os.path.join(DATA, 'dental.json'), encoding='utf-8'))['clinics'] if c['status'] != '已終止']
    by_phone, by_name = {}, {}
    for c in clinics:
        d = digits(c.get('phone'))
        if len(d) >= 8:
            by_phone.setdefault(d[-8:], []).append(c)
        by_name.setdefault(core(c['name']), []).append(c)

    today = dt.date.today().isoformat()
    out, useful, how_count = {}, 0, {'phone': 0, 'name': 0}
    for e in elements:
        tags = e.get('tags') or {}
        info = contacts(tags)
        if not info:
            continue
        useful += 1
        city = city_of(tags)
        match, how = None, None
        for p in phones(tags):
            cand = by_phone.get(p, [])
            if city:
                cand = [c for c in cand if c.get('city') == city] or cand
            if len(cand) == 1:
                match, how = cand[0], 'phone'
                break
        if not match:
            names = {core(tags.get(k)) for k in ('name', 'name:zh', 'name:zh-Hant', 'official_name') if tags.get(k)}
            for n in names:
                if len(n) < 2:
                    continue
                cand = by_name.get(n, [])
                if city:
                    cand = [c for c in cand if c.get('city') == city]
                if len(cand) == 1:
                    match, how = cand[0], 'name'
                    break
        if not match or match['code'] in out:
            continue
        how_count[how] += 1
        out[match['code']] = {'fetched': today, 'matchedBy': how, 'osm': f"{e['type']}/{e['id']}", **info}

    with open(path, 'w', encoding='utf-8') as f:
        json.dump(out, f, ensure_ascii=False, indent=0, sort_keys=True)
    counts = {k: sum(1 for v in out.values() if k in v) for k in ('website', 'email', 'line', 'facebook')}
    print(f'osm: {len(elements)} dentists, {useful} with contacts, matched {len(out)} ({how_count}); {counts}', file=sys.stderr)


if __name__ == '__main__':
    main()
