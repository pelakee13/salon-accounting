#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""ادغام مشتریان تکراری — قانون: شماره تماس = شناسه مشتری.
همان شماره + همان اسم کوچک + فامیلی نزدیک → همان نفر → ادغام
همان شماره + اسم کوچک متفاوت → احتمالاً خانواده → دست نمی‌خورد
Usage: python3 dedupe_customers.py [--apply]"""
import sys, os, re
sys.path.insert(0, '/opt/salon-accounting')
os.chdir('/opt/salon-accounting')
import web_app as w
from openpyxl import load_workbook

APPLY = '--apply' in sys.argv

# موارد قطعی که خودم تأیید کردم (تایپ اشتباه آشکار)
EXTRA_MERGE = [('فاعزه اتشی', 'فائزه اتشی')]

def nphone(p):
    d = re.sub(r'\D', '', str(p or '').translate(w._DIGIT_MAP))
    if d.startswith('98'): d = d[2:]
    if d.startswith('0'): d = d[1:]
    return d

nname = w._norm_fa

def lev(a, b):
    if abs(len(a) - len(b)) > 2: return 99
    prev = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        cur = [i]
        for j, cb in enumerate(b, 1):
            cur.append(min(prev[j] + 1, cur[j-1] + 1, prev[j-1] + (ca != cb)))
        prev = cur
    return prev[-1]

def split_name(n):
    parts = nname(n).split() if False else re.split(r'\s+', str(n or '').strip())
    if not parts or not parts[0]: return '', ''
    return parts[0], ''.join(parts[1:])

def same_person(c, d):
    pc, pd = nphone(c['phone']), nphone(d['phone'])
    if not (pc and pc == pd and len(pc) >= 8): return False
    nc, nd = nname(c['name']), nname(d['name'])
    if nc == nd: return True
    f1, l1 = split_name(c['name']); f2, l2 = split_name(d['name'])
    f1, f2 = nname(f1), nname(f2)
    l1, l2 = nname(l1), nname(l2)
    if not f1 or not f2 or f1 != f2: return False          # اسم کوچک باید یکی باشد
    if not l1 or not l2: return True                        # یکی فامیلی ندارد
    return lev(l1, l2) <= 2 or (l1 in l2 or l2 in l1)       # فامیلی نزدیک

def extra_match(c, d):
    for a, b in EXTRA_MERGE:
        if nname(c['name']) == nname(a) and nname(d['name']) == nname(b): return True
        if nname(c['name']) == nname(b) and nname(d['name']) == nname(a): return True
    return False

custs = w.get_customers()
tx_wb = load_workbook(w.TRANSACTIONS_FILE)
tx_ws = tx_wb.active
txn_names = [str(r[1] or '') for r in tx_ws.iter_rows(min_row=2, values_only=True) if r[0]]

def tx_count(name):
    n = nname(name)
    return sum(1 for t in txn_names if nname(t) == n)

def filled(c):
    return sum(1 for k in ('phone', 'specialty', 'join_date', 'birth_date', 'note') if c.get(k))

used = set(); groups = []
for i, c in enumerate(custs):
    if i in used: continue
    g = [i]
    for j in range(i+1, len(custs)):
        if j in used: continue
        if same_person(c, custs[j]) or extra_match(c, custs[j]):
            g.append(j); used.add(j)
    used.add(i)
    if len(g) > 1: groups.append(g)

in_group = set()
for g in groups: in_group.update(g)

susp = []
for i, c in enumerate(custs):
    for j in range(i+1, len(custs)):
        if i in in_group and j in in_group and any(i in g and j in g for g in groups): continue
        d = custs[j]
        pc, pd = nphone(c['phone']), nphone(d['phone'])
        if pc and pc == pd and len(pc) >= 8:
            susp.append((i, j))

print('مشتریان فعلی: %d' % len(custs))
print('گروه‌های تکراری برای ادغام: %d (مجموع %d رکورد → %d)' % (
    len(groups), sum(len(g) for g in groups), len(groups)))
renames = {}
for g in groups:
    members = [custs[i] for i in g]
    canon = max(members, key=lambda m: (tx_count(m['name']), filled(m), len(nname(m['name']))))
    print('\n── «%s» ← تلفن %s' % (canon['name'], canon['phone']))
    for i in g:
        c = custs[i]
        tag = '◄ اصلی' if c is canon else '→ ادغام'
        print('   %s «%s» | مراجعه %s | تولد %s | عضویت %s | %d تراکنش' % (
            tag, c['name'], c['visit_count'], c.get('birth_date') or '—', c.get('join_date') or '—', tx_count(c['name'])))
        if c is not canon: renames[c['name']] = canon['name']
    print('   مراجعات نهایی: %d | امتیاز: %d' % (
        sum(int(m.get('visit_count') or 0) for m in members), sum(int(m.get('points') or 0) for m in members)))

if susp:
    print('\nموارد باقی‌مانده (خانواده/نامشخص — دست نمی‌خورند): %d' % len(susp))
    for i, j in susp:
        c, d = custs[i], custs[j]
        print('   «%s» ↔ «%s» | تلفن %s' % (c['name'], d['name'], c['phone'] or '—'))

if not APPLY:
    print('\n*** DRY-RUN — هیچ تغییری ذخیره نشد ***')
    sys.exit(0)

# ── اعمال ──
outside = {}
for idx, c in enumerate(custs):
    if idx not in in_group:
        outside.setdefault(nname(c['name']), []).append(c['name'])
rename_map = {}
for old, new in renames.items():
    if nname(old) not in outside:
        rename_map[nname(old)] = new

renamed_rows = 0
for row in tx_ws.iter_rows(min_row=2):
    if not row[0].value: continue
    key = nname(row[1].value)
    if key in rename_map and str(row[1].value) != rename_map[key]:
        row[1].value = rename_map[key]
        renamed_rows += 1

merged = []
emitted = set()
for idx, c in enumerate(custs):
    g = next((g for g in groups if idx in g), None)
    if g is None:
        merged.append(c); continue
    if g[0] in emitted: continue
    emitted.add(g[0])
    members = [custs[i] for i in g]
    canon = max(members, key=lambda m: (tx_count(m['name']), filled(m), len(nname(m['name']))))
    rec = dict(canon)
    rec['visit_count'] = sum(int(m.get('visit_count') or 0) for m in members)
    rec['points'] = sum(int(m.get('points') or 0) for m in members)
    rec['join_date'] = min((m.get('join_date') for m in members if m.get('join_date')), default=rec.get('join_date', ''))
    for k in ('phone', 'specialty', 'birth_date'):
        if not rec.get(k):
            for m in members:
                if m.get(k): rec[k] = m[k]; break
    notes = []
    for m in members:
        nt = (m.get('note') or '').strip()
        if nt and nt not in notes: notes.append(nt)
    rec['note'] = ' | '.join(notes)
    merged.append(rec)

w.save_customers(merged)
tx_wb.save(w.TRANSACTIONS_FILE)
print('\n✔ انجام شد: مشتریان %d → %d | نام تراکنش‌ها اصلاح‌شده: %d' % (len(custs), len(merged), renamed_rows))
