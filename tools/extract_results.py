"""試合結果.xlsx から各対戦・各セットのリレー累計スコアを抜き出す。
使い方: python extract_results.py <試合結果.xlsx> [--orders data/orders.js] [--emit data/results.js]
シートの形: 「第1セット」見出し行 → チーム名の行（A/B, D/E, G/H 列）→ 5行の累計スコア（上から第1〜5試合＝試合順番）。
対戦ブロックは縦に並べる（間に空行）。チーム名はオーダー（選手名簿）のチーム名に寄せる（沖縄→沖縄選抜）。
"""
import sys, re, json, os, unicodedata, warnings
import openpyxl
warnings.filterwarnings('ignore')

SET_COLS = [(1, 2), (4, 5), (7, 8)]   # A/B, D/E, G/H

def norm(s):
    return unicodedata.normalize('NFC', str(s if s is not None else '')).strip()

def canon(name, teams):
    name = norm(name)
    if name in teams:
        return name
    for t in sorted(teams, key=len):
        if t.startswith(name) or name.startswith(t) or name in t:
            return t
    return name

def num(v):
    if v is None or v == '':
        return None
    try:
        return int(float(v))
    except (TypeError, ValueError):
        return None

def check_set(label, rows, warns):
    """累計スコアの妥当性：減らない／各試合でどちらかが 11×n に到達／55点で決着"""
    prev = (0, 0)
    for k, (a, b) in enumerate(rows, 1):
        if a is None or b is None:
            continue
        if a < prev[0] or b < prev[1]:
            warns.append(f'{label} 第{k}試合: 累計が前の試合より減っている（{a}-{b}）')
        if max(a, b) != 11 * k and not (k == 5 and max(a, b) == 55):
            warns.append(f'{label} 第{k}試合: どちらも{11 * k}点に届いていない（{a}-{b}）')
        if max(a, b) > 11 * k:
            warns.append(f'{label} 第{k}試合: {11 * k}点を超えている（{a}-{b}）')
        prev = (a, b)

def main():
    src = sys.argv[1]
    teams = set()
    if '--orders' in sys.argv:
        txt = open(sys.argv[sys.argv.index('--orders') + 1], encoding='utf-8').read()
        data = json.loads(txt[txt.index('['): txt.rindex(']') + 1])
        teams = {o['チーム1'] for o in data} | {o['チーム2'] for o in data}
    ws = openpyxl.load_workbook(src, data_only=True).worksheets[0]
    warns, result = [], []
    r, maxr = 1, ws.max_row
    while r <= maxr:
        if not re.match(r'第\s*1\s*セット', norm(ws.cell(r, 1).value)):
            r += 1
            continue
        head = r + 1
        t1, t2 = canon(ws.cell(head, 1).value, teams), canon(ws.cell(head, 2).value, teams)
        if teams and not {t1, t2} <= teams:
            warns.append(f'{head}行目: チーム名がオーダーにない（{t1}／{t2}）')
        sets = []
        for si, (ca, cb) in enumerate(SET_COLS, 1):
            ha, hb = canon(ws.cell(head, ca).value, teams), canon(ws.cell(head, cb).value, teams)
            if (ha, hb) != (t1, t2):
                warns.append(f'{head}行目 第{si}セット: チームの並びが第1セットと違う（{ha}／{hb}）')
            rows = [(num(ws.cell(head + k, ca).value), num(ws.cell(head + k, cb).value)) for k in range(1, 6)]
            if all(a is None and b is None for a, b in rows):
                continue   # 未実施のセットは出さない
            label = f'{t1}vs{t2} 第{si}セット'
            check_set(label, rows, warns)
            done = [x for x in rows if x[0] is not None and x[1] is not None]
            last = done[-1] if done else (0, 0)
            fin = len(done) == 5 and max(last) == 55
            sets.append({'セット': si, '累計': [list(x) for x in rows],
                         '最終': list(last), '勝者': (t1 if last[0] > last[1] else t2) if fin else None})
            if not fin:
                warns.append(f'{label}: 決着していない（途中経過として表示）')
        won = [s['勝者'] for s in sets]
        result.append({'チーム1': t1, 'チーム2': t2, 'セット': sets,
                       'セット数': [won.count(t1), won.count(t2)]})
        r = head + 6
    if '--emit' in sys.argv:
        with open(sys.argv[sys.argv.index('--emit') + 1], 'w', encoding='utf-8') as f:
            f.write('// 自動生成: tools/extract_results.py（手で編集しない）\n')
            f.write('window.RESULTS = ' + json.dumps(result, ensure_ascii=False, indent=1) + ';\n')
    for m in result:
        a, b = m['セット数']
        print(f"== {m['チーム1']} {a}-{b} {m['チーム2']}")
        for s in m['セット']:
            print(f"  第{s['セット']}セット {s['最終'][0]}-{s['最終'][1]}  " +
                  ' / '.join(f'{x}-{y}' for x, y in s['累計']) + f"  勝:{s['勝者'] or '–'}")
    for w in warns:
        print('⚠', w)

main()
