#!/usr/bin/env python3
"""Rebuild the app's schedule (the EV array in index.html) from the master
schedule sheet exported as CSV (first tab, "Schedule").

Usage: python3 tools/sync_schedule.py sheet.csv index.html
Prints a summary; exit code 0 = changed, 3 = no change, 1 = error.

Only columns A (Activity), B (Time), C (Location) and E's exact group word
(Boys / Girls) are used. Notes (D) and staff notes (E) are never published.
"""
import csv, re, sys, json

DAYS = {'THURSDAY': 0, 'FRIDAY': 1, 'SHABBOS': 2, 'SATURDAY': 2, 'SUNDAY': 3, 'MONDAY': 4}
STOP = re.compile(r'^(REGIONAL ARRIVALS|OPTIONS TO RESEARCH)', re.I)
# Rows that read like planning notes, not schedule items, are skipped.
INTERNAL = re.compile(r'(\?|^need\b|^maybe\b|^check\b|^tbd\b|^todo\b|^staff\b|^advis[eo]rs?\b|\bhuddle\b|^\[)', re.I)
HIDE_E = re.compile(r'^\s*(staff( only)?|hide|hidden|internal)\s*$', re.I)
BLANK = {'', '-', 'tbd', 'n/a', 'na', '?'}

# Map searches for places that show up in the sheet.
KNOWN = [
    (r'ben gurion', 'Ben Gurion Airport'),
    (r'kotel|western wall', 'Western Wall, Jerusalem'),
    (r'machane yehuda|shuk', 'Machane Yehuda Market, Jerusalem'),
    (r'netiv', 'Netiv Aryeh, Jerusalem'),
    (r'aish', 'Aish HaTorah World Center, Jerusalem'),
    (r'diaspora', 'Diaspora Yeshiva, Mount Zion, Jerusalem'),
    (r'ben yehuda', 'Ben Yehuda Street, Jerusalem'),
    (r'mamilla', 'Mamilla Mall, Jerusalem'),
    (r'yad sarah', 'Yad Sarah, Jerusalem'),
    (r'gush etzion', 'Gush Etzion Junction'),
    (r'old city', 'Old City, Jerusalem'),
]


def clean(s):
    return re.sub(r'\s+', ' ', (s or '').replace('\n', ' ')).strip()


def fix_caps(s):
    # "Opening Activity: JEEPING" -> "Opening Activity: Jeeping"
    return re.sub(r'\b([A-Z]{3,})\b', lambda m: m.group(1).capitalize(), s)


def parse_time(t):
    t = clean(t).upper().replace('ARRIVE BY', '').strip()
    m = re.search(r'(\d{1,2})(?::(\d{2}))?\s*(AM|PM)?', t)
    if not m:
        return None
    h, mi = int(m.group(1)), int(m.group(2) or 0)
    ap = m.group(3) or (re.search(r'(AM|PM)', t).group(1) if re.search(r'(AM|PM)', t) else None)
    if ap == 'PM' and h != 12:
        h += 12
    if ap == 'AM' and h == 12:
        h = 24  # midnight belongs to the end of that day
    if ap == 'AM' and h < 5:
        h += 24  # 1-4 AM: still the same trip night
    return f'{h:02d}:{mi:02d}'


def split_title(a):
    """Return [(group, title)] from the activity text."""
    # "Girls - X / Boys - Y" (slash or line break between them)
    parts = [clean(x) for x in re.split(r'\s*(?:/|\n)\s*(?=(?:boys|girls|girs)\b)', a or '', flags=re.I) if clean(x)]
    out = []
    for p in parts:
        m = re.match(r'^(boys|girls|girs)\b\s*[:\-–]?\s*(.+)$', p, re.I)
        if m:
            out.append(('boys' if m.group(1).lower() == 'boys' else 'girls', m.group(2)))
            continue
        m = re.match(r'^(.+?)\s*[-–]\s*(boys|girls)\b\s*(\(.*\))?$', p, re.I)
        if m:
            out.append((m.group(2).lower(), m.group(1)))
            continue
        out.append((None, p))
    return out


def split_loc(c):
    """'Boys: Netiv Rooftop / Girls: Aish Rooftop' -> {'boys':..., 'girls':...}"""
    res = {}
    for m in re.finditer(r'\b(boys|girls)\s*[:\-–]\s*(.+?)(?=\s*(?:/|\n|\b(?:boys|girls)\s*[:\-–])|$)', c or '', re.I | re.S):
        res[m.group(1).lower()] = clean(m.group(2))
    return res


AT_HOTEL = re.compile(r'^(wake ?up|good ?night|menucha|davening|shacharis|breakfast|late night snack|region time|prepare for shabbos|load the bus)', re.I)
LEAVE = re.compile(r'^(depart|bus|busses|buses|travel)\b', re.I)


def tidy_loc(loc):
    loc = clean(loc)
    loc = re.sub(r'\s*[;/]\s*[^;/]*\bTBD\b[^;/]*', '', loc, flags=re.I)  # "; meeting point TBD", "/ TBD"
    loc = re.sub(r'\s*\bTBD\b\s*', ' ', loc, flags=re.I).strip(' ;/?-')
    return loc


def place(loc, title):
    l = (loc or '').lower()
    t = title.lower()
    if 'visit' in t:
        return 'V'
    if re.search(r'hotel|apartment|leonardo|grand court|conference room|davening room|\bshul\b', l):
        return 'H'
    if not l and (AT_HOTEL.search(title) or re.search(r'hotel|apartment', t)):
        return 'H'
    for pat, q in KNOWN:
        if re.search(pat, l):
            return q
    if not l and not LEAVE.search(title):
        for pat, q in KNOWN:
            if re.search(pat, t):
                return q
    if l and not LEAVE.search(title) and not l.startswith('depart'):
        return loc if re.search(r'israel|jerusalem', l) else loc + ', Israel'
    return ''


def display_loc(loc, mp):
    if mp == 'H':
        return 'Your hotel'
    if mp == 'V':
        return 'See My Visits'
    return loc


def norm(s):
    return re.sub(r'[^a-z0-9]', '', s.lower())


def js(s):
    return "'" + s.replace('\\', '\\\\').replace("'", "\\'") + "'"


def main(csv_path, html_path):
    rows = list(csv.reader(open(csv_path, encoding='utf-8')))
    html = open(html_path, encoding='utf-8').read()
    a = html.index('const EV = [')
    b = html.index('\n];', a)
    old_block = html[a:b + 3]

    # keep hand-written details for items that still exist
    old_details = {}
    for m in re.finditer(r"^\[(\d),'[^']*','((?:[^'\\]|\\.)*)','(\w+)','(?:[^'\\]|\\.)*','((?:[^'\\]|\\.)*)'", old_block, re.M):
        old_details[(m.group(1), norm(m.group(2).replace("\\'", "'")), m.group(3))] = m.group(4)

    # Map columns by their header names, so moving columns around in the sheet doesn't break the sync
    col = {'act': 0, 'time': 1, 'loc': 2, 'grp': 4}
    for r in rows[:15]:
        h = [clean(c).lower() for c in r]
        if 'activity' in h and 'time' in h:
            col['act'], col['time'] = h.index('activity'), h.index('time')
            col['loc'] = next((i for i, c in enumerate(h) if c.startswith('location')), col['loc'])
            col['grp'] = next((i for i, c in enumerate(h) if c.startswith('program')), col['grp'])
            break
    day, items, skipped = None, [], []
    for r in rows:
        r = r + [''] * 12
        Araw, B, C, E = r[col['act']], clean(r[col['time']]), r[col['loc']], clean(r[col['grp']])
        A = clean(Araw)
        if STOP.match(A) or STOP.match(clean(r[0])):
            break
        up = clean(r[0]).upper()
        hit = next((d for d in DAYS if up.startswith(d)), None)
        if hit and not clean(r[1]):
            day = DAYS[hit]
            continue
        if day is None or not A or A.lower() in ('activity', 'time'):
            continue
        if HIDE_E.match(E) or INTERNAL.search(A):
            skipped.append(A)
            continue
        t = parse_time(B)
        if not t:
            skipped.append(A + ' (no time)')
            continue
        locs = split_loc(C)
        for g, title in split_title(Araw):
            if g is None:
                g = E.lower() if E.lower() in ('boys', 'girls') else 'all'
            title = fix_caps(title).strip(' -:')
            title = re.sub(r'\s*[-–]\s*for everyone( together)?\s*$', '', title, flags=re.I)
            title = re.sub(r'\s*@\s*', ' @ ', title)
            title = re.sub(r'(\w)-\s+(?=\w)', r'\1-', title)
            title = title[:1].upper() + title[1:]
            groups = ['boys', 'girls'] if (g == 'all' and len(locs) > 1) else [g]
            for gg in groups:
                loc = locs.get(gg) if locs else C
                if locs and re.match(r'\s*hotels?\b', C, re.I) and not re.search(r'hotel|leonardo|grand court', loc or '', re.I):
                    loc = 'Hotel'
                loc = tidy_loc(loc)
                loc = '' if loc.lower() in BLANK else loc
                mp = place(loc, title)
                det = old_details.get((str(day), norm(title), gg), old_details.get((str(day), norm(title), 'all'), ''))
                items.append((day, t, title, gg, display_loc(loc, mp), det, mp))

    items.sort(key=lambda x: (x[0], x[1], {'all': 0, 'boys': 1, 'girls': 2}[x[3]]))
    lines, cur = [], None
    for it in items:
        if cur is not None and it[0] != cur:
            lines.append('')
        cur = it[0]
        lines.append('[' + ','.join([str(it[0])] + [js(x) for x in it[1:]]) + '],')
    if lines:
        lines[-1] = lines[-1].rstrip(',')
    new_block = 'const EV = [\n' + '\n'.join(lines) + '\n];'

    print(json.dumps({'items': len(items), 'skipped': skipped}, ensure_ascii=False))
    if new_block == old_block:
        print('NO CHANGE')
        return 3
    open(html_path, 'w', encoding='utf-8').write(html[:a] + new_block + html[b + 3:])
    print('UPDATED')
    return 0


if __name__ == '__main__':
    sys.exit(main(sys.argv[1], sys.argv[2]))
