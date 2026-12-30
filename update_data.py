#!/usr/bin/env python3
"""刀帳アプリのデータ更新スクリプト

Excel（刀剣乱舞データベース.xlsx）を読み、HTML の中のデータ部分
（<script type="application/json" id="m"> と id="u"）だけを書き換えます。
HTML の他の部分（デザインや機能）は一切変更しません。

使い方（Excel は保存して閉じてから）:
    pip install openpyxl            # 最初の1回だけ
    python update_data.py 刀剣乱舞データベース.xlsx touken_app.html

書き換え前の HTML は「touken_app.html.bak」に1世代だけ残します。
注意: Excel の列の並びを変えた（列の挿入・削除をした）場合は、このスクリプトの列番号も直す必要があります。
"""
import sys, re, json, shutil, datetime, warnings
warnings.filterwarnings('ignore')
try:
    import openpyxl
except ImportError:
    sys.exit('openpyxl が入っていません。  pip install openpyxl  を実行してください。')

if len(sys.argv) < 2:
    sys.exit('使い方: python update_data.py <Excelファイル> [HTMLファイル(省略時 touken_app.html)]')
XLSX = sys.argv[1]
HTML = sys.argv[2] if len(sys.argv) > 2 else 'touken_app.html'

try:
    wb = openpyxl.load_workbook(XLSX, data_only=True)   # data_only: Excel が保存した計算結果を読む
except PermissionError:
    sys.exit('Excel を開いたままのようです。保存して閉じてから、もう一度実行してください。')

def dt(v):
    if isinstance(v, datetime.datetime): return v.date().isoformat()
    if isinstance(v, datetime.date): return v.isoformat()
    if isinstance(v, (int, float)) and not isinstance(v, bool) and 20000 < v < 60000:
        return (datetime.date(1899, 12, 30) + datetime.timedelta(days=int(v))).isoformat()
    return None
norm = lambda s: s.replace('\u3000', ' ').strip() if isinstance(s, str) else s
def num(v):
    try: return int(float(v))
    except Exception: return None
def cv(v):
    if v is None or v == '': return None
    if isinstance(v, float) and v == int(v): return int(v)
    return v if isinstance(v, (int, str)) else str(v)

# ---------------- 刀剣男士 ----------------
w = wb['刀剣男士']; R = range(3, w.max_row + 1)
stats = lambda r: [[cv(w.cell(r, c).value) for c in range(a, a + 9)] for a in (17, 26)]
hdr = {c: w.cell(2, c).value for c in range(73, 83)}
rows = {norm(w.cell(r, 6).value): r for r in R if w.cell(r, 6).value}

k = wb['育成記録']; gr_src = {}
for r in range(2, k.max_row + 1):
    n = norm(k.cell(r, 2).value)
    if n:
        iv = k.cell(r, 9).value
        gr_src[n] = [num(k.cell(r, 5).value), num(k.cell(r, 7).value), num(k.cell(r, 8).value),
                     1 if k.cell(r, 6).value == '極' else 0, num(k.cell(r, 10).value),
                     (num(iv) if num(iv) is not None else (str(iv) if iv else None)),
                     [cv(k.cell(r, c).value) for c in range(13, 22)]]

sw = []; own = []; got = {}; gr = {}; tg = {}; kgot = {}; cfm = {}
tk = re.compile(r'^(.+)・特([一二三四五六七八九十]+)$')
for r in R:
    if w.cell(r, 9).value != '初' or not w.cell(r, 6).value: continue
    nn = norm(w.cell(r, 6).value)
    if tk.match(nn): continue                      # 髭切・特一 などは「段階」として扱う
    s = dict(n=nn, no=w.cell(r, 5).value, t=w.cell(r, 10).value, s=w.cell(r, 11).value,
             r=w.cell(r, 12).value, sl=w.cell(r, 13).value, d=dt(w.cell(r, 7).value), st=stats(r))
    s['get'] = {str(hdr[c]): str(w.cell(r, c).value) for c in range(73, 83)
                if c not in(80, 81) and w.cell(r, c).value not in (None, False, '') and hdr[c]}
    fm = []; prevN = cv(w.cell(r, 14).value); lastO = cv(w.cell(r, 15).value); rr = r + 1
    while rr <= w.max_row:
        m = tk.match(norm(w.cell(rr, 6).value or ''))
        if not m or m.group(1) != nn: break
        fm.append(dict(k='特' + m.group(2), lv=prevN, st=stats(rr)))
        if w.cell(rr, 1).value is True: cfm[nn] = '特' + m.group(2)
        prevN = cv(w.cell(rr, 14).value); lastO = cv(w.cell(rr, 15).value) or lastO; rr += 1
    if fm: s['fm'] = fm
    s['tl'] = [None if fm else cv(w.cell(r, 14).value), lastO]
    kr = rows.get(nn + '・極')
    if kr and w.cell(kr, 9).value == '極':
        s['kx'] = dict(d=dt(w.cell(kr, 7).value), sl=w.cell(kr, 13).value, st=stats(kr), u=1 if w.cell(kr, 4).value == '未' else 0)
    sw.append(s)
    if kr and dt(w.cell(kr, 8).value): kgot[nn] = dt(w.cell(kr, 8).value)
    if w.cell(r, 1).value is True: own.append(nn)
    if dt(w.cell(r, 8).value): got[nn] = dt(w.cell(r, 8).value)
    g = gr_src.get(nn) or gr_src.get(nn + '・極')
    if g: gr[nn] = g
    t = [lab for c, lab in ((60, '軽装'), (61, '祝装'), (62, '近侍曲')) if w.cell(r, c).value not in (None, False, '')]
    if t: tg[nn] = t

# ---------------- 年表 ----------------
y = wb['年表']; ev = []
def sub(r, det_col, stop_cols):
    lines = []
    rr = r + 1
    while rr <= y.max_row:
        if any(y[f'{c}{rr}'].value not in (None, '') for c in stop_cols):
            break
        v = y[f'{det_col}{rr}'].value
        if v in (None, ''):
            break
        lines.append(str(v).strip())
        rr += 1
    return '\n'.join(lines)

def add(l, a, b, kind, text, detail=''):
    a = dt(a); b = dt(b)
    if (a or text) and text: ev.append([l, a, b, kind or '', str(text), detail])

for r in range(2, y.max_row + 1):
    g = lambda c: y[f'{c}{r}'].value
    if g('K') and (g('H') or g('I')):
        txt = ' '.join(str(x) for x in (g('H'), g('I')) if x)
        add(7 if '周年' in txt else 0, g('K'), g('M'), '', txt, sub(r, 'J', ('H', 'I', 'K')))
    elif isinstance(g('H'), str):
        m = re.match(r'(\d{4})/(\d{1,2})/(\d{1,2})\s*(.*)', g('H'))
        if m: add(7 if '周年' in m[4] else 0, datetime.date(int(m[1]), int(m[2]), int(m[3])), None, '', m[4], sub(r, 'J', ('H', 'I', 'K')))
    add(1, g('W'), g('Y'), g('T'), g('U'), sub(r, 'V', ('T', 'U', 'W')))
    add(2, g('AJ'), g('AL'), g('AG'), g('AH'), sub(r, 'AI', ('AG', 'AH', 'AJ')))
    add(3, g('BC'), g('BE'), g('AZ'), g('BA'), sub(r, 'BB', ('AZ', 'BA', 'BC')))
    add(4, g('BR'), g('BT'), '', g('BP'), sub(r, 'BQ', ('BP', 'BR')))

# ---------------- 回想 ----------------
h = wb['回想']; rec = []; rc = []
for r in range(3, h.max_row + 1):
    b = h.cell(r, 2).value
    if isinstance(b, (int, float)) and (h.cell(r, 3).value or h.cell(r, 4).value or h.cell(r, 5).value):
        rec.append([int(b)] + [h.cell(r, c).value for c in (3, 4, 5, 6)])
        if h.cell(r, 1).value is True: rc.append(int(b))

### ---------------- 戦場・必要経験値（シミュレーター用） ----------------
b_ws = wb['戦場']
btl = []
exp_ws = wb['経験値・周回計算']
head = next((r for r in range(1, exp_ws.max_row + 1) if norm(exp_ws[f'S{r}'].value) == '所要時間'), None)
if head is None: sys.exit('「経験値・周回計算」のS列に「所要時間」の表が見つかりません。')
sp_map = {}
r = head + 1
while norm(exp_ws[f'S{r}'].value):
    sp_map[norm(exp_ws[f'S{r}'].value)] = float(exp_ws[f'T{r}'].value)
    r += 1
era = ''
no_time = set()
for r in range(3, b_ws.max_row + 1):
    era = norm(b_ws.cell(r, 1).value) or era
    code = norm(b_ws.cell(r, 4).value)
    if not code: continue
    area = norm(b_ws.cell(r, 2).value) or ''
    name = norm(b_ws.cell(r, 3).value) or ''
    m_exp = float(b_ws.cell(r, 14).value or 0)
    b_exp = float(b_ws.cell(r, 15).value or 0)
    masu = float(b_ws.cell(r, 43).value or 0)
    if era not in sp_map: no_time.add(era)
    sp = sp_map.get(era, 1.0)
    res = [round(float(b_ws.cell(r, c).value or 0) * float(b_ws.cell(r, c+1).value or 0), 4) for c in (16, 18, 20, 22, 24)]
    koban = round(float(b_ws.cell(r, 26).value or 0)*float(b_ws.cell(r, 27).value or 0) + float(b_ws.cell(r, 28).value or 0)*float(b_ws.cell(r, 29).value or 0), 4)
    res.append(koban)
    frag = [round(float(b_ws.cell(r, c).value or 0), 4) for c in range(30, 43)]
    info = [cv(b_ws.cell(r, c).value) for c in range(45, 55)]
    drops = [norm(b_ws.cell(r, c).value) or '' for c in (55, 57, 59, 56, 58, 60)]
    kebi = 1 if b_ws.cell(r, 61).value is True else 0
    btl.append([era, area, name, code, m_exp, b_exp, round(masu * sp, 4), res, frag, info, drops, kebi, masu])

if no_time: print('  所要時間の表に無い時代（1マス1分で計算）: ' + '、'.join(sorted(no_time)))

e_ws = wb['必要経験値']
exp_tbl = {}
exp_cols = [('初', 1), ('短刀・極', 5), ('脇差・極', 10), ('打刀・極（レア2）', 15), ('打刀・極（レア3）', 20), ('太刀・極', 25), ('大太刀・極', 30), ('槍・極', 35), ('薙刀・極', 40), ('剣・極', 45)]
for key, col in exp_cols:
    arr = [0]
    for r in range(3, 102):
        v = e_ws.cell(r, col + 1).value
        if v is not None: arr.append(int(float(v)))
    exp_tbl[key] = arr


# ---------------- 資源メモ ----------------
res = []
if '資源メモ' in wb.sheetnames:
    s_res = wb['資源メモ']
    for r in range(3, s_res.max_row + 1):
        d = dt(s_res.cell(r, 1).value)
        vals = [num(s_res.cell(r, c).value) for c in range(2, 22)]
        if d and any(v is not None for v in vals):
            res.append([d] + vals)
    res.sort(key=lambda x: x[0])

# ---------------- 戦場マップ・敵部隊編成（戦闘シミュレーター用） ----------------
b_maps = []
if '戦場マップ' in wb.sheetnames:
    ws_m = wb['戦場マップ']
    for r in range(2, ws_m.max_row + 1):
        mp = norm(ws_m.cell(r, 1).value)
        nd = norm(ws_m.cell(r, 2).value)
        if mp and nd:
            b_maps.append([
                mp, nd, norm(ws_m.cell(r, 3).value) or '',
                int(float(ws_m.cell(r, 4).value or 0)),
                norm(ws_m.cell(r, 5).value) or '',
                norm(ws_m.cell(r, 6).value) or '',
                norm(ws_m.cell(r, 7).value) or '', norm(ws_m.cell(r, 8).value) or ''
            ])

# 遷移先の書き忘れ・誤記を警告する（終点は END）
node_ids = {(x[0], x[1]) for x in b_maps}
for x in b_maps:
    where, nxt = f'  [マップ] {x[0]} {x[1]}', str(x[5]).strip()
    if not nxt: print(where + ': 遷移先が空欄（終点なら END）'); continue
    if nxt == 'END': continue
    for tok in nxt.split(','):
        to, sep, w = tok.partition(':')
        if (x[0], to.strip()) not in node_ids: print(where + f': 行き先「{to.strip()}」がありません')
        if sep and not w.strip().replace('.', '', 1).isdigit(): print(where + f': 確率「{w}」が数値ではありません')

b_enm = []
if '敵部隊編成' in wb.sheetnames:
    ws_e = wb['敵部隊編成']
    for r in range(2, ws_e.max_row + 1):
        mp = norm(ws_e.cell(r, 1).value)
        nd = norm(ws_e.cell(r, 2).value)
        if mp and nd:
            b_enm.append([
                mp, nd, norm(ws_e.cell(r, 3).value) or '',
                [norm(ws_e.cell(r, c).value) or '' for c in range(4, 10)],
                int(float(ws_e.cell(r, 10).value or 0)),
                int(float(ws_e.cell(r, 11).value or 0)),
                norm(ws_e.cell(r, 12).value) or ''
            ])

# ---------------- 戦闘シミュレーター用（敵・装備・乱舞） ----------------
enemies = []
if '敵シミュレーター用' in wb.sheetnames:
  ew = wb['敵シミュレーター用']
  for r in range(3, ew.max_row + 1):
    eid = norm(ew.cell(r, 1).value)
    if not eid: continue
    enemies.append([
      eid,
      norm(ew.cell(r, 3).value) or '',
      norm(ew.cell(r, 5).value) or '初',
      norm(ew.cell(r, 7).value) or '',
      num(ew.cell(r, 8).value) or 1,
      [norm(ew.cell(r, c).value) or '' for c in (11, 12, 13)],
      [num(ew.cell(r, c).value) for c in range(16, 24)] + [norm(ew.cell(r, 24).value) or '単']
    ])

equips = []
if '装備' in wb.sheetnames:
  qw = wb['装備']
  for r in range(3, qw.max_row + 1):
    qn = norm(qw.cell(r, 4).value)
    if not qn: continue
    cat = 'troop' if r <= 38 else ('horse' if r <= 61 else 'treasure')
    ok_t = [qw.cell(2, c).value for c in range(14, 22) if qw.cell(r, c).value == '◯']
    equips.append([
      qn, cat, norm(qw.cell(r, 2).value) or '',
      [float(qw.cell(r, c).value or 0) for c in range(5, 13)],
      ok_t
    ])

ranbu_st = {}
if '乱舞レベル' in wb.sheetnames:
  rw = wb['乱舞レベル']
  for r in range(3, rw.max_row + 1):
    lv_r = num(rw.cell(r, 1).value)
    if lv_r:
      ranbu_st[lv_r] = [int(rw.cell(r, c).value or 0) for c in range(2, 10)]

enm_all = {}
if '敵一覧' in wb.sheetnames:
  aw = wb['敵一覧']
  raw_e = []
  for r in range(3, aw.max_row + 1):
    eid = norm(aw.cell(r, 1).value)
    if not eid: continue
    raw_e.append([eid, norm(aw.cell(r, 3).value) or '', norm(aw.cell(r, 4).value) or '',
      norm(aw.cell(r, 5).value) or '初', norm(aw.cell(r, 6).value) or '',
      num(aw.cell(r, 7).value), [norm(aw.cell(r, c).value) or '' for c in (10, 11, 12)],
      [num(aw.cell(r, c).value) for c in range(15, 23)] + [norm(aw.cell(r, 23).value) or '単']])
  avg = {}
  for row in raw_e:
    k = (row[1], row[4])
    if row[7][1] is not None:
      avg.setdefault(k, []).append((row[5] or 50, row[7][1], row[7][2] or 30, row[7][3] or 30))
  for eid, mp, nm, st, tp, lv, eqs, sts in raw_e:
    defs = avg.get((mp, tp)) or [(99 if mp.startswith('8-') else 50, 40, 40, 40)]
    dlv, datk, ddef, dspd = defs[0]
    sts[1] = sts[1] if sts[1] is not None else datk
    sts[2] = sts[2] if sts[2] is not None else ddef
    sts[3] = sts[3] if sts[3] is not None else dspd
    enm_all[eid] = [mp, nm, st, '敵' + tp, lv or dlv, eqs, sts]

# 敵編成の各敵を「敵一覧」の個体に対応づける（合計生存が一致する組み合わせを選ぶ）
foe_idx = {}
for eid, v in enm_all.items():
    foe_idx.setdefault((v[0], v[1]), []).append(eid)
def foe_cands(mp, raw):
    m = re.match(r'(.*?)(?:\(レア(.)\))?$', raw); nm, rare = m[1], m[2]
    ch = mp[0]
    keys = [mp, {'7-4-長':'7-4長距離','7-4-中':'7-4中距離','7-4-短':'7-4短距離'}.get(mp, mp), ch + '-4' if mp.startswith('7-4') else mp]
    keys += ['1～5面'] if ch in '12345' else [ch + '面', '6面', '1～5面'] + [f'{ch}-{i}' for i in range(1, 5)]
    for k in keys:
        c = foe_idx.get((k, nm), [])
        if rare and rare.isdigit(): c = [e for e in c if f'_レア{rare}_' in e] or c
        if c: return c
    return []
foe = {}; miss = set()
for row in b_enm:
    best = {0: []}
    for raw in filter(None, row[3]):
        c = foe_cands(row[0], raw)
        if not c: miss.add(row[0] + ' ' + raw); c = [None]
        nxt = {}
        for total, ids in best.items():
            for e in c: nxt.setdefault(total + ((enm_all[e][6][0] or 0) if e else 0), ids + [e])
        best = dict(sorted(nxt.items(), key=lambda x: abs(x[0] - row[4]))[:200])
    ids = min(best.items(), key=lambda x: abs(x[0] - row[4]))[1]
    row.append(ids)
    for e in ids:
        if e: foe[e] = enm_all[e]
if miss: print(f'  敵一覧に無い敵 {len(miss)}種: ' + ', '.join(sorted(miss)[:10]))

### ---------------- 部隊編成（戦闘シミュレーター用） ----------------
def ki_band(v):
    s = norm(v) or ''
    if s in ('絶好調/好調(50~100)', '普通(20~49)', '疲労(10~19)', '重疲労/疲労困憊(0~9)'):
        return s
    n = num(v)
    if n is None:
        return '絶好調/好調(50~100)'
    return '絶好調/好調(50~100)' if n >= 50 else ('普通(20~49)' if n >= 20 else ('疲労(10~19)' if n >= 10 else '重疲労/疲労困憊(0~9)'))

presets = []
if '部隊編成' in wb.sheetnames:
    pw = wb['部隊編成']
    by_name = {}; last_name = None; filled = {}
    for r in range(2, pw.max_row + 1):
        pname = norm(pw.cell(r, 1).value) or last_name      # 編成名が空欄なら上の行と同じ編成
        sw_name = re.sub(r'・極$', '', norm(pw.cell(r, 3).value) or '')   # 「・極」は外す
        if not pname or not sw_name:
            continue
        last_name = pname
        sn = num(pw.cell(r, 2).value)
        slot = sn - 1 if sn and 1 <= sn <= 6 else min(5, filled.get(pname, 0))   # 枠番号が1〜6以外なら出現順
        filled[pname] = filled.get(pname, 0) + 1
        g = gr.get(sw_name)
        if pname not in by_name:
            by_name[pname] = [{'n': '', 'lv': 1, 'rnb': 1, 'ki': '絶好調/好調(50~100)', 'eq': ['', '', ''], 'hs': '', 'tr': '', 'shk': False} for _ in range(6)]
            presets.append({'name': pname, 'team': by_name[pname]})
        by_name[pname][slot] = {
            'n': sw_name,
            'lv': (g[1] if g and g[1] is not None else 1),
            'rnb': (g[0] if g and g[0] is not None else 1),
            'ki': ki_band(pw.cell(r, 4).value),
            'eq': [norm(pw.cell(r, c).value) or '' for c in (5, 6, 7)],
            'hs': norm(pw.cell(r, 8).value) or '',
            'tr': norm(pw.cell(r, 9).value) or '',
            'shk': False
        }
_own = {s['n'] for s in sw}
print('  部隊編成: ' + ' / '.join(f"{p['name']}={sum(1 for u in p['team'] if u['n'])}振り" for p in presets))
_bad = sorted({u['n'] for p in presets for u in p['team'] if u['n'] and u['n'] not in _own})
if _bad: print('  名簿に無い刀剣名: ' + '、'.join(_bad))

### ---------------- 簡易チェック ----------------
if len(sw) < 100 or len(ev) < 100 or len(rec) < 100: sys.exit(f'データ件数が少なすぎます（刀剣{len(sw)}・予定{len(ev)}・回想{len(rec)}）。Excelの列構成が変わっていないか確認してください。')

### ---------------- 出力の形に整える（番号の並びを名前付きにする） ----------------
def named(keys, row): return dict(zip(keys.split(), row))
def stats_out(st): return named('initial max', st)
def sword_out(s):
    o = dict(name=s['n'], touchouNo=s['no'], toushu=s['t'], touha=s['s'], rare=s['r'], tousouSlots=s['sl'],
             jissouDate=s['d'], stats=stats_out(s['st']), obtainFrom=s['get'])
    if 'fm' in s: o['tokuForms'] = [dict(formName=f['k'], lv=f['lv'], stats=stats_out(f['st'])) for f in s['fm']]
    o['needLv'] = named('toku shugyou', s['tl'])
    if 'kx' in s:
        k = s['kx']
        o['kiwame'] = dict(jissouDate=k['d'], tousouSlots=k['sl'], stats=stats_out(k['st']), isUnreleased=k['u'])
    return o
def map_out(b):
    m = named('era area name code arujiExp danshiExp lapMinutes resources fragments info drops hasKebiishi masuCount', b)
    m['info'] = named('difficulty recLv kiryokuDown place time weather horse toushu tousou kaisouNo', m['info'])
    m['drops'] = named('normal boss common normalOnly bossOnly kebiishi', m['drops'])
    return m
def unit_out(u):
    return dict(swordName=u['n'], lv=u['lv'], ranbu=u['rnb'], kiryoku=u['ki'], tousouList=u['eq'],
                horse=u['hs'], treasure=u['tr'], isHissatsu=u['shk'])

start_date = dt(wb['本丸情報']['B3'].value) if '本丸情報' in wb.sheetnames else None
MASTER = dict(
    swords=[sword_out(x) for x in sw],
    schedules=[named('lane start end category title detail', x) for x in ev],
    kaisou=[named('no name members place condition', x) for x in rec],
    maps=[map_out(x) for x in btl],
    expTable=exp_tbl,
    masuList=[named('map id type exp env next col7 hakai', x) for x in b_maps],
    enemyParties=[named('map masu label enemyNames totalHp totalTousou col12 enemyIds', x) for x in b_enm],
    enemies={k: named('map name stage type lv equips stats', v) for k, v in foe.items()},
    simuEnemies=enemies,
    equips=[named('name group kind stats toushuList', x) for x in equips],
    ranbuJoushou=ranbu_st)
MINE = dict(   # 自分のゲームデータ（非公開）
    owned=own, kengenDates=got,
    growth={k: named('ranbu lv exp isKiwame shugyouLv kiwameEquivLv stats', v) for k, v in gr.items()},
    tags=tg, doneKaisou=rc, kiwameDates=kgot, tokuStage=cfm,
    resourceMemo=[dict(date=x[0], items=x[1:]) for x in res],
    shuuninDate=start_date,
    presets=[dict(name=p['name'], team=[unit_out(u) for u in p['team']]) for p in presets])
dump = lambda o: json.dumps(o, ensure_ascii=False, separators=(',', ':'), default=str).replace('</', '<\\/')

# ---------------- HTML のデータ部分だけ差し替え ----------------
html = open(HTML, encoding='utf8').read()
def swap(h, ident, obj):
    pat = re.compile(r'(<script\s+type="application/json"\s+id="%s"\s*>)(.*?)(</script>)' % ident, re.S)
    if not pat.search(h): sys.exit(f'HTML に id="{ident}" のデータ部分が見つかりません。')
    tag = '<script type="application/json" id="%s">' % ident   # 元のタグに改行があっても1行に戻す
    return pat.sub(lambda m: tag + dump(obj) + m.group(3), h, count=1)
new_html = swap(swap(html, 'm', MASTER), 'u', MINE)   # 差し込みに失敗したら、ここで終わる（元の HTML はそのまま）
shutil.copyfile(HTML, HTML + '.bak')
open(HTML, 'w', encoding='utf8').write(new_html)

last = max(e[1] for e in ev if e[1])
print(f'更新しました: {HTML}（元の版は {HTML}.bak）')
print(f'  刀剣 {len(sw)}振り（所持 {len(own)}）／ 年表の予定 {len(ev)}件（最新の開始日 {last}）／ 回想 {len(rec)}件（回収済 {len(rc)}）')