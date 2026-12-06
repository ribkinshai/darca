# -*- coding: utf-8 -*-
"""
סנכרון אוטומטי: גאנט בית הספר (Google Sheets) -> exams.json של האתר.
רץ אוטומטית מ-GitHub Actions (קובץ .github/workflows/sync-gantt.yml).

מה הסקריפט עושה:
1. מוריד את הגאנט (הקישור שמור בסוד GANTT_URL ב-GitHub).
2. מזהה את העמודות לפי הכותרות בשורה הראשונה (תאריך, חגים, שש שנתי, שכבת ז'...).
3. מסנן פריטים פנימיים לצוות (רשימת INTERNAL למטה).
4. ממזג עם exams.json הקיים: שומר שעות, משך, נושאים והערות שהוזנו בדף הניהול,
   ושומר פריטים שנוספו רק בדף הניהול.
m.s.r
"""
import io, json, os, re, sys, hashlib, datetime as dt, urllib.request
import openpyxl

# ---------- כללי סינון (אפשר לעדכן) ----------
# פריטים שמכילים אחד מהביטויים האלה לא יופיעו באתר
INTERNAL = ['קהילה לומדת', 'השתלמות', 'ישיבות פרופיל', 'ישיבה פדגוגית', 'ישיבות פדגוגיות', 'ישיבת צוות',
            'סגירת ציונים', 'להזנת ציונים', 'איתור וזיהוי', 'ביקור מנהלים', 'מפקח', 'rng', 'שיחות בשכבת',
            'תגבורים', 'העברת שיעור חינוך', 'חשיפה בבתי הספר לקראת רישום', 'אל"ה ושילוב',
            'הרמת כוסית', 'חגי תשרי', 'טיול פתי"ש']
# חגים שבהם אין לימודים (מעמודת "חגים") -> ימים חסומים בלוח
HOLIDAYS = ['ראש השנה', 'כיפור', 'סוכות', 'חנוכה', 'פסח', 'שבועות', 'פורים', 'יום העצמאות']
# פריטים מעמודת "חגים" שהם פעילות לתלמידים (ולא רק יום ציון)
D_EVENTS = {'חילופי שלטון': ('all', 'special')}
SUBJECTS = ['עברית', 'היסטוריה', 'הסטוריה', 'אזרחות', 'תנ"ך', 'ערבית', 'אנגלית', 'מדעים', 'מתמטיקה',
            'ספרות', 'פיזיקה', 'לשון', 'מדעי המחשב', 'גאוגרפיה', 'ביולוגיה', 'כימיה']
KEEP_FIELDS = ['start', 'end', 'duration', 'topics', 'notes', 'location']  # נשמרים מדף הניהול


def download(url):
    """מקבל קישור רגיל לגוגל שיטס (או לקובץ אקסל בדרייב) ומחזיר את הקובץ כ-xlsx."""
    m = re.search(r'/d/([a-zA-Z0-9_-]{20,})', url) or re.search(r'[?&]id=([a-zA-Z0-9_-]{20,})', url)
    if not m:
        sys.exit('GANTT_URL אינו קישור תקין לגוגל שיטס')
    fid = m.group(1)
    tries = [f'https://docs.google.com/spreadsheets/d/{fid}/export?format=xlsx',
             f'https://drive.google.com/uc?export=download&id={fid}']
    for u in tries:
        try:
            req = urllib.request.Request(u, headers={'User-Agent': 'darca-gantt-sync'})
            data = urllib.request.urlopen(req, timeout=60).read()
            if data[:2] == b'PK':  # קובץ xlsx תקין
                return data
        except Exception as e:
            print('נכשל:', u, e)
    sys.exit('לא הצלחתי להוריד את הגאנט. ודאו שהוא משותף ב"כל מי שיש לו את הקישור – צופה".')


def find_layout(ws):
    """מוצא את שורת הכותרות, עמודת התאריך והתפקיד של כל עמודה."""
    for r in range(1, 11):
        heads = {c.column: str(c.value).strip() for c in ws[r] if c.value not in (None, '')}
        if any('תאריך' in h for h in heads.values()):
            break
    else:
        sys.exit('לא נמצאה שורת כותרות עם "תאריך"')
    roles = {}
    for col, h in heads.items():
        if 'חג' in h:
            roles[col] = 'holidays'
        elif 'שש' in h:
            roles[col] = 'all'
        elif 'השתלמויות' in h or 'ביקורים' in h or 'פעילות חוץ' in h:
            roles[col] = 'staff'
        else:
            g = re.search(r"שכבת\s*(י\"?ב|י\"?א|ז|ח|ט|י)", h)
            if g:
                roles[col] = g.group(1).replace('"', '')
    # עמודת התאריך = העמודה עם הכי הרבה ערכי תאריך
    counts = {}
    for row in ws.iter_rows(min_row=r + 1, max_row=min(ws.max_row, r + 60)):
        for c in row:
            if isinstance(c.value, (dt.datetime, dt.date)):
                counts[c.column] = counts.get(c.column, 0) + 1
    if not counts:
        sys.exit('לא נמצאה עמודת תאריכים')
    return r, max(counts, key=counts.get), roles


def kind_of(t, role):
    if any(k.lower() in t.lower() for k in INTERNAL):
        return 'internal'
    if role == 'staff':
        return 'event' if ('שכבת' in t or 'נציגי' in t) else 'internal'
    if 'מבחן' in t or 'מיפוי' in t or 'בוחן' in t:
        return 'exam'
    if 'מסע' in t:
        return 'annual'
    if 'יום שדה' in t or 'טיול' in t or 'נודד' in t:
        return 'trip'
    if 'טקס' in t:
        return 'ceremony'
    if 'יום הורים' in t:
        return 'parents'
    if role not in ('all', 'staff') and any(t.startswith(s) or (' ' + s) in t for s in SUBJECTS) \
            and not any(w in t for w in ['פעילות', 'חשיפה', 'ביקור', 'האגודה', 'נוער']):
        return 'exam'
    return 'event'


def times(t):
    m = re.search(r'(\d{1,2}:\d{2})\s*-\s*(\d{1,2}:\d{2})', t)
    if m:
        a, b = sorted([m.group(1).zfill(5), m.group(2).zfill(5)])
        return a, b
    m = re.search(r'(\d{1,2}:\d{2})', t)
    return (m.group(1).zfill(5), '') if m else ('', '')


def parse(wb):
    ws = wb[os.environ['GANTT_SHEET']] if os.environ.get('GANTT_SHEET') else wb.worksheets[0]
    hr, dcol, roles = find_layout(ws)
    items, blocked = [], []
    for row in ws.iter_rows(min_row=hr + 1):
        cells = {c.column: c.value for c in row}
        d = cells.get(dcol)
        if not isinstance(d, (dt.datetime, dt.date)):
            continue
        ds = d.strftime('%Y-%m-%d')
        for col, role in roles.items():
            v = cells.get(col)
            if v is None or not str(v).strip():
                continue
            txt = str(v).replace('\t', ' ').strip()
            if role == 'holidays':
                for blk in re.split(r'\n\s*\n', txt):
                    b = ' '.join(x.strip() for x in blk.split('\n') if x.strip())
                    if any(h in b for h in HOLIDAYS) and 'ערב ל"ג' not in b:
                        blocked.append((ds, b))
                    else:
                        for k, (g, ty) in D_EVENTS.items():
                            if k in b:
                                items.append(dict(date=ds, grade=g, title=b, detail=[], type=ty, start='', end=''))
                continue
            if role == 'all':
                parts = [[x] for x in re.split(r'\n+', txt)]
            else:
                parts = []
                for b in re.split(r'\n\s*\n', txt):
                    ls = [x for x in b.split('\n') if x.strip()]
                    if not ls:
                        continue
                    if 'מיפוי גלים' in ls[0] or all(x.strip().startswith('שעות') for x in ls[1:]):
                        parts.append(ls)
                    else:
                        parts += [[x] for x in ls]
            for lines in parts:
                lines = [re.sub(r'\s{2,}', ' ', x.strip()) for x in lines if x.strip()]
                if not lines:
                    continue
                title = re.sub(r'^\d{1,2}:\d{2}\s*-\s*', '', lines[0]).strip()
                t = ' '.join(lines)
                k = kind_of(t, role)
                if k == 'internal':
                    continue
                if role == 'all' and title in ('חנוכה', 'טו בשבט', 'ט"ו בשבט', 'חג סיגד'):
                    continue
                g = 'all' if role in ('all', 'staff') else role
                if role == 'staff':
                    g = 'ז' if 'שכבת ז' in t else 'ט' if 'נציגי ט' in t else 'all'
                st, en = times(t)
                items.append(dict(date=ds, grade=g, title=title, detail=lines[1:], type=k, start=st, end=en))
    # איחוד אירועים רצופים זהים (למשל מסע של 3 ימים)
    items.sort(key=lambda x: (x['grade'], x['title'], x['date']))
    merged = []
    for it in items:
        p = merged[-1] if merged else None
        if p and it['type'] != 'exam' and (p['grade'], p['title'], p['type'], p['detail']) == (it['grade'], it['title'], it['type'], it['detail']):
            gap = (dt.date.fromisoformat(it['date']) - dt.date.fromisoformat(p.get('endDate') or p['date'])).days
            if 1 <= gap <= 3:
                p['endDate'] = it['date']
                continue
        merged.append(dict(it))
    # ימים חסומים
    blocked.sort()
    rng = []
    for ds, l in blocked:
        lab = re.sub(r'^(ערב |חופשת )', '', l).replace('שושן ', '').strip()
        lab = {'כיפור': 'יום כיפור'}.get(lab, lab)
        if 'חנוכה' in lab:
            lab = 'חנוכה'
        if rng and (dt.date.fromisoformat(ds) - dt.date.fromisoformat(rng[-1]['to'])).days <= 1 \
                and (rng[-1]['label'] in l or lab in rng[-1]['label'] or rng[-1]['label'] in lab):
            rng[-1]['to'] = ds
        else:
            rng.append({'from': ds, 'to': ds, 'label': lab, 'src': 'gantt'})
    return merged, rng


def key_of(grade, typ, title):
    clean = re.sub(r'\s+', ' ', title or '').strip()
    return '|'.join([str(grade), str(typ), clean])


def build(new_items, new_blocked, old):
    old = old or {'settings': {'fridayIsSchoolDay': False, 'blocked': []}, 'exams': []}
    settings = old.get('settings') or {}
    manual_blocked = [b for b in settings.get('blocked', []) if b.get('src') != 'gantt']
    # ימים חסומים שהוזנו ידנית נשמרים; של הגאנט מתחלפים
    settings['blocked'] = new_blocked + [b for b in manual_blocked if not any(
        b.get('from') == n['from'] and b.get('label') == n['label'] for n in new_blocked)]
    settings.setdefault('fridayIsSchoolDay', False)

    # פריטים קיימים מהגאנט, לפי מפתח (שכבה|סוג|שם) ומספר מופע
    old_gantt, manual = {}, []
    for e in old.get('exams', []):
        from_gantt = e.get('src') == 'gantt' or re.fullmatch(r'g\d+', str(e.get('id', '')))
        if from_gantt:
            old_gantt.setdefault(key_of(e.get('grade'), e.get('type', 'exam'), e.get('subject', '')), []).append(e)
        else:
            manual.append(e)
    for v in old_gantt.values():
        v.sort(key=lambda e: e.get('date', ''))

    out, seen = [], {}
    for it in sorted(new_items, key=lambda x: (x['date'], x['grade'], x['title'])):
        k = key_of(it['grade'], it['type'], it['title'])
        n = seen.get(k, 0)
        seen[k] = n + 1
        prev_list = old_gantt.get(k, [])
        # התאמה: קודם לפי אותו תאריך, אחרת לפי סדר המופע
        prev = next((p for p in prev_list if p.get('date') == it['date'] and not p.get('_used')), None) \
            or (prev_list[n] if n < len(prev_list) and not prev_list[n].get('_used') else None)
        e = {'id': 'g' + hashlib.md5(f'{k}#{n}'.encode()).hexdigest()[:10], 'src': 'gantt',
             'type': it['type'], 'grade': it['grade'], 'subject': it['title'], 'date': it['date']}
        if it.get('endDate'):
            e['endDate'] = it['endDate']
        if it['start']:
            e['start'] = it['start']
        if it['end']:
            e['end'] = it['end']
        if it['detail']:
            e['topics'] = it['detail']
        if prev:
            prev['_used'] = True
            e['id'] = prev.get('id', e['id']) if str(prev.get('id', '')).startswith('g') else e['id']
            for f in KEEP_FIELDS:  # מה שהוזן בדף הניהול גובר
                if prev.get(f) not in (None, '', []):
                    e[f] = prev[f]
        out.append(e)
    removed = sum(1 for v in old_gantt.values() for p in v if not p.get('_used'))
    exams = out + manual
    exams.sort(key=lambda e: (e.get('date') or '9999', e.get('start') or ''))
    for e in exams:
        e.pop('_used', None)
    return {'settings': settings, 'exams': exams}, removed, len(manual)


if __name__ == '__main__':
    src = sys.argv[1] if len(sys.argv) > 1 else os.environ.get('GANTT_URL', '')
    if not src:
        sys.exit('חסר GANTT_URL')
    data = open(src, 'rb').read() if os.path.exists(src) else download(src)
    wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
    items, blocked = parse(wb)
    path = os.environ.get('EXAMS_PATH', 'exams.json')
    old = json.load(open(path, encoding='utf-8')) if os.path.exists(path) else None
    before = json.dumps(old, ensure_ascii=False, sort_keys=True)
    new, removed, manual = build(items, blocked, json.loads(before))
    if old is not None:
        if before == json.dumps(new, ensure_ascii=False, sort_keys=True):
            print('אין שינויים בגאנט.')
            sys.exit(0)
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(new, f, ensure_ascii=False, indent=1)
        f.write('\n')
    print(f'עודכן: {len(items)} פריטים מהגאנט, {len(blocked)} תקופות חסומות, {manual} פריטים ידניים נשמרו, {removed} פריטים שנמחקו מהגאנט הוסרו.')
