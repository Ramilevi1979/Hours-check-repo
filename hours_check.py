#!/usr/bin/env python3
"""בדיקת דיווחי שעות מדוח IW47 (קובץ htm מה-Job, או xlsx).
שימוש:  python hours_check.py REPORT.htm [--names names.csv] [--state seen.json] [--out summary]
פלט:  summary.html (גוף מייל), summary.txt, ו-summary.json עם מספר החריגות.
--state: קובץ זיכרון. אם צוין, יוצגו רק חריגות חדשות מאז הריצה הקודמת."""
import sys, re, json, csv, html, argparse, datetime as dt

def load_html(path):
    t = open(path, encoding='utf-8', errors='replace').read()
    rows = [[html.unescape(re.sub(r'<[^>]+>', '', c)).replace('\xa0', ' ').strip()
             for c in re.findall(r'<td[^>]*>(.*?)</td>', r, re.S | re.I)]
            for r in re.findall(r'<tr[^>]*>(.*?)</tr>', t, re.S | re.I)]
    head = next((r for r in rows if 'Confirm.' in r and 'Pers.No.' in r), None)
    if not head: raise SystemExit('לא נמצאו כותרות הדוח בקובץ')
    ix = {k: head.index(k) for k in ['Confirm.', 'Order', 'Pers.No.', 'Act. work', 'AcTyAct', 'Exec.Start', 'Act. Start', 'ActEndDate', 'Exec. End']}
    data = [r for r in rows if len(r) == len(head) and r[ix['Confirm.']].isdigit()]
    m = re.search(r'Records\s+passed\s+([\d.,]+)', re.sub(r'\s+', ' ', html.unescape(t.replace('&nbsp;', ' '))))
    if m and int(re.sub(r'\D', '', m.group(1))) != len(data):
        raise SystemExit(f'הדוח לא נקרא במלואו: {len(data)} מתוך {m.group(1)}')
    def num(x):
        x = x.strip(); neg = x.endswith('-'); x = x.rstrip('-').replace('.', '').replace(',', '.')
        return -float(x or 0) if neg else float(x or 0)
    def d(x): return dt.datetime.strptime(x, '%d.%m.%Y').date()
    def tm(x, end=False): h, m_, *_ = x.split(':'); return 1440 if end and h == '23' and m_ == '59' else int(h) * 60 + int(m_)
    return [dict(c=r[ix['Confirm.']], o=r[ix['Order']], pn=r[ix['Pers.No.']], w=num(r[ix['Act. work']]), at=int(r[ix['AcTyAct']] or 0),
                 s=d(r[ix['Exec.Start']]).toordinal() * 1440 + tm(r[ix['Act. Start']]),
                 e=d(r[ix['ActEndDate']]).toordinal() * 1440 + tm(r[ix['Exec. End']], True)) for r in data]

def load_xlsx(path):
    import openpyxl
    ws = openpyxl.load_workbook(path, read_only=True).active
    it = ws.iter_rows(values_only=True); h = list(next(it)); g = lambda r, n: r[h.index(n)]
    def d(v): return (v if isinstance(v, dt.datetime) else dt.datetime.strptime(str(v)[:10], '%Y-%m-%d')).date()
    def tm(v, end=False):
        h, m_ = (v.hour, v.minute) if hasattr(v, 'hour') else (int(str(v)[:2]), int(str(v)[3:5]))
        return 1440 if end and h == 23 and m_ == 59 else h * 60 + m_
    return [dict(c=str(g(r, 'Confirmation')), o=str(g(r, 'Order')), pn=str(g(r, 'Personnel number')), w=float(g(r, 'Actual work') or 0), at=int(g(r, 'Activity type (act.)')),
                 s=d(g(r, 'Actual Execution Start Date')).toordinal() * 1440 + tm(g(r, 'Actual Execution Start Time')),
                 e=d(g(r, 'Actual Execution End Date')).toordinal() * 1440 + tm(g(r, 'Actual Execution End Time'), True)) for r in it if r[0] is not None or g(r, 'Confirmation')]

def fd(day): return dt.date.fromordinal(day).strftime('%d/%m/%Y')
def ft(m): m %= 1440; return f'{m // 60:02d}:{m % 60:02d}'
def hrs(m): return round(m / 60, 2)
def is_travel(at): return 200101 <= at <= 200148 and (at - 200101) % 8 >= 4

def check(rows):
    net = {}
    for r in rows: net[r['c']] = net.get(r['c'], 0) + r['w']
    seen, act = set(), []
    for r in rows:
        if net[r['c']] <= 0.001 or r['w'] <= 0 or r['c'] in seen: continue
        seen.add(r['c'])
        if not re.fullmatch(r'0*', r['pn']) and not 200151 <= r['at'] <= 200156: act.append(r)
    by = {}
    for r in act: by.setdefault(r['pn'], []).append(r)
    ov, dtf = {}, []
    for pn, g in by.items():
        g.sort(key=lambda r: r['s'])
        for i, a in enumerate(g):
            for b in g[i + 1:]:
                if b['s'] >= a['e']: break
                lo, hi = b['s'], min(a['e'], b['e'])
                if hi <= lo: continue
                day = lo // 1440; key = (pn, day, tuple(sorted({a['o'], b['o']})))
                x = ov.setdefault(key, dict(iv=[], rows={}))
                x['iv'].append((lo, hi)); x['rows'][a['c']] = a; x['rows'][b['c']] = b
        calls = {}
        for r in g: calls.setdefault(r['o'], []).append(r)
        hit = set()
        for o, l in calls.items():
            ch, end = [l[0]], l[0]['e']
            def flush():
                s0 = ch[0]['s']
                if (end - 1) // 1440 > s0 // 1440:
                    hit.update(r['c'] for r in ch)
                    dtf.append(dict(kind='date', pn=pn, day=s0 // 1440, orders=[o], confs=[r['c'] for r in ch],
                        text=f"התחלה {fd(s0 // 1440)} {ft(s0)}, סיום {fd((end - 1) // 1440)} {'24:00' if end % 1440 == 0 else ft(end)} ({hrs(end - s0)} שעות)"))
            for r in l[1:]:
                if end - 1 <= r['s'] <= end: ch.append(r); end = max(end, r['e'])
                else: flush(); ch, end = [r], r['e']
            flush()
        # חשד לתאריך שגוי: שורה שמתחילה באותה שעה בדיוק שבה הסתיימה השורה הקודמת
        # באותה קריאה, אבל בתאריך מאוחר יותר -- חתימת דיווח רטרואקטיבי שבו המערכת
        # מילאה את תאריך הדיווח במקום תאריך העבודה האמיתי.
        for o, l in calls.items():
            for a, b in zip(l, l[1:]):
                prev_day = (a['e'] - 1) // 1440 if a['e'] > a['s'] else a['e'] // 1440
                if b['s'] > a['e'] and b['s'] // 1440 > prev_day and b['s'] % 1440 == a['e'] % 1440:
                    dtf.append(dict(kind='wrongdate', pn=pn, day=b['s'] // 1440, orders=[o], confs=[a['c'], b['c']],
                        text=f"חשד לתאריך שגוי: מתחיל {fd(b['s'] // 1440)} {ft(b['s'])}, בדיוק בשעת הסיום של השורה הקודמת באותה קריאה ב-{fd(prev_day)} -- ייתכן שהתאריך האמיתי {fd(prev_day)} ({hrs(b['e'] - b['s'])} שעות)"))
        for r in g:
            if r['c'] not in hit and is_travel(r['at']) and r['w'] > 4:
                dtf.append(dict(kind='travel', pn=pn, day=r['s'] // 1440, orders=[r['o']], confs=[r['c']], text=f"נסיעה ארוכה: {r['w']} שעות ({ft(r['s'])}-{ft(r['e'])}), לבדוק תאריך"))
    out = []
    for (pn, day, orders), x in ov.items():
        tot, end = 0, -1
        for a, b in sorted(x['iv']):
            if b > end: tot += b - max(a, end); end = b
        l = sorted(x['rows'].values(), key=lambda r: r['s'])
        # רשימת ביטול: בחירה חמדנית -- בכל צעד השורה עם תרומת החפיפה הגדולה ביותר,
        # עד שלא נשארת חפיפה. כפילות מדויקת -> המאוחרת; שוויון -> נסיעה, ואז הקצרה.
        rest, cancel = list(l), []
        while True:
            pairs = [(a, b) for i, a in enumerate(rest) for b in rest[i + 1:]
                     if min(a['e'], b['e']) > max(a['s'], b['s'])]
            if not pairs: break
            exact = [max(a, b, key=lambda r: r['c']) for a, b in pairs if a['s'] == b['s'] and a['e'] == b['e']]
            if exact: cand = exact[0]
            else:
                score = {r['c']: sum(max(0, min(r['e'], q['e']) - max(r['s'], q['s'])) for q in rest if q is not r) for r in rest}
                cand = max(rest, key=lambda r: (score[r['c']], is_travel(r['at']), int(r['c'])))
            ov_h = sum(max(0, min(cand['e'], q['e']) - max(cand['s'], q['s'])) for q in rest if q is not cand)
            # שעות החפיפה בפועל (איחוד מרווחים), לא סכום כפול
            ivs = sorted((max(cand['s'], q['s']), min(cand['e'], q['e'])) for q in rest if q is not cand and min(cand['e'], q['e']) > max(cand['s'], q['s']))
            tot, end = 0, -1
            for a_, b_ in ivs:
                if b_ > end: tot += b_ - max(a_, end); end = b_
            cancel.append(dict(c=cand['c'], o=cand['o'], h=hrs(tot), total=hrs(cand['e'] - cand['s']))); rest.remove(cand)
        out.append(dict(kind='overlap', pn=pn, day=day, orders=list(orders), confs=[r['c'] for r in l], cancel=cancel,
                        text=f"חפיפה של {hrs(tot)} שעות: " + "; ".join(f"{r['o']} {ft(r['s'])}-{'24:00' if r['e'] % 1440 == 0 else ft(r['e'])}" for r in l)))
    # חפיפה שנגרמה כנראה מתאריך שגוי: מקרה אחד לטיפול, עם הערת ההסבר -- בלי כפילות
    keep = []
    for f in dtf:
        host = next((x for x in out if f['kind'] == 'wrongdate' and x['pn'] == f['pn'] and f['confs'][1] in x['confs']), None)
        if host: host['text'] += ' | ' + f['text']; host['cancel'] = [c for c in host.get('cancel', []) if c['c'] != f['confs'][1]] or host.get('cancel', [])
        else: keep.append(f)
    dtf = keep
    for f in out:
        if f.get('cancel'): f['text'] += ' | לביטול: ' + ', '.join(f"{c['c']} ({c['h']} שעות מתוך {c['total']})" for c in f['cancel'])
    for f in out + dtf: f['id'] = f"{f['kind']}|{f['pn']}|{f['day']}|{','.join(sorted(f['confs']))}"
    return sorted(out + dtf, key=lambda f: (f['pn'], f['day']))

def main():
    ap = argparse.ArgumentParser(); ap.add_argument('report'); ap.add_argument('--names', default='names.csv'); ap.add_argument('--state'); ap.add_argument('--out', default='summary')
    a = ap.parse_args()
    rows = load_html(a.report) if a.report.lower().endswith(('.htm', '.html')) else load_xlsx(a.report)
    names = {}
    try: names = {r['personnel_number']: r['name'] for r in csv.DictReader(open(a.names, encoding='utf-8'))}
    except FileNotFoundError: pass
    F = check(rows); total = len(F)
    if a.state:
        try: old = set(json.load(open(a.state)))
        except (FileNotFoundError, ValueError): old = set()
        new = [f for f in F if f['id'] not in old]
        json.dump(sorted(old | {f['id'] for f in F}), open(a.state, 'w'))
        F = new
    days = [r['s'] // 1440 for r in rows]
    rng = f"{fd(min(days))} - {fd(max(days))}, {len(rows)} שורות" if days else ''
    nm = lambda pn: names.get(pn, pn)
    lines = [f"{nm(f['pn'])} ({f['pn']}) | {fd(f['day'])} | קריאות {', '.join(f['orders'])} | {f['text']}" for f in F]
    head = f"בדיקת דיווחי שעות ({rng}): " + (f"{len(F)} חריגות חדשות" if F else "לא נמצאו חריגות חדשות")
    canc = [f"{nm(f['pn'])} ({f['pn']}) | {fd(f['day'])} | קונפרמציה לביטול {c['c']} | קריאה {c['o']} | שעות לביטול {c['h']} מתוך {c['total']}"
            for f in F for c in f.get('cancel', [])]
    open(a.out + '.txt', 'w', encoding='utf-8').write(head + "\n" + "\n".join(lines) +
        ("\n\nביטולים מומלצים:\n" + "\n".join(canc) if canc else "") + "\n")
    tr = ''.join(f"<tr><td>{html.escape(nm(f['pn']))}<br><small>{f['pn']}</small></td><td>{fd(f['day'])}</td><td>{'<br>'.join(f['orders'])}</td><td>{html.escape(f['text'])}</td><td>{'<br>'.join(f['confs'])}</td></tr>" for f in F)
    open(a.out + '.html', 'w', encoding='utf-8').write(f'<html dir="rtl"><body style="font-family:Arial"><h3>{html.escape(head)}</h3>' + (f'<table border="1" cellpadding="6" style="border-collapse:collapse"><tr><th>מהנדס</th><th>תאריך</th><th>קריאות</th><th>מה נמצא</th><th>קונפרמציות</th></tr>{tr}</table>' if F else '') + '</body></html>')
    json.dump(dict(new=len(F), total=total, range=rng), open(a.out + '.json', 'w'))
    print(head)
main()
