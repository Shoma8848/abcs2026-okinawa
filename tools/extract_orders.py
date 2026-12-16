"""試合進行フォルダのスコアシート(xlsx)から団体戦オーダーを抜き出す。
使い方: python extract_orders.py <試合進行フォルダ> [--emit <出力js>]
各シート: A2=試合順番, A3=種目, BA~BC列=選手番号入力欄(位置/番号/氏名), 選手名簿シートでチーム・読み方を引く。
"""
import sys, re, json, glob, os, unicodedata, warnings
import openpyxl
warnings.filterwarnings('ignore')

Z2H = str.maketrans('０１２３４５６７８９', '0123456789')

def norm(s):
    return unicodedata.normalize('NFC', str(s or '')).strip()

def team_of(part, teams):
    """ファイル名のチーム表記（例：沖縄）を選手名簿のチーム名（例：沖縄選抜）に寄せる"""
    part = norm(part)
    for t in teams:
        if t == part:
            return t
    for t in sorted(teams, key=len):
        if t.startswith(part) or part.startswith(t) or part in t:
            return t
    return part

def read_file(path, warns):
    name = norm(os.path.basename(path))
    m = re.match(r'(.+?)\s*(?:vs|VS|Vs|ｖｓ|v|V|ｖ|対)\s*(.+?)\s*第\s*([0-9０-９])\s*セット', name)
    if not m:
        warns.append(f'{name}: ファイル名が「AvsB第Nセット.xlsx」の形でないため読み飛ばし')
        return None
    wb = openpyxl.load_workbook(path, data_only=True)
    roster = {}
    if '選手名簿' in wb.sheetnames:
        for r in wb['選手名簿'].iter_rows(min_row=4, values_only=True):
            if r and isinstance(r[0], (int, float)) and len(r) > 2 and r[2]:
                roster[int(r[0])] = {'チーム': norm(r[1]), '氏名': norm(r[2]), '読み': norm(r[4] if len(r) > 4 else '')}
    else:
        warns.append(f'{name}: 選手名簿シートがない')
    teams = {p['チーム'] for p in roster.values()}
    t1, t2 = team_of(m.group(1), teams), team_of(m.group(2), teams)
    set_no = int(m.group(3).translate(Z2H))
    games = []
    for ws in wb.worksheets:
        if ws.title == '選手名簿':
            continue
        a2 = norm(ws['A2'].value).translate(Z2H)
        a3 = norm(ws['A3'].value)
        me = re.search(r'(MS|WS|MD|WD|XD)\s*$', a3)
        if not me:
            warns.append(f'{name}/{ws.title}: 種目が読めないため読み飛ばし（A3={a3!r}）')
            continue
        mo = re.search(r'(\d+)', a2)
        order = int(mo.group(1)) if mo else None   # 空欄は他セットから補う（ルール：3セットとも同じ順番）
        left, right = [], []
        for r in range(3, 12):
            pos = norm(ws.cell(r, 53).value)   # BA
            num = ws.cell(r, 54).value          # BB
            if not pos or num in (None, '') or not (pos.startswith('左') or pos.startswith('右')):
                continue
            try:
                p = roster.get(int(float(num)))
            except (TypeError, ValueError):
                p = None
            if p is None:
                warns.append(f'{name}/{ws.title}: 選手番号{num}が名簿にない→その選手は表示しない')
                continue
            (left if pos.startswith('左') else right).append(p)
        # 左右のチームが名簿と逆なら入れ替える（ファイル名の左＝t1 にそろえる）
        if (left and left[0]['チーム'] == t2) or (right and right[0]['チーム'] == t1):
            left, right = right, left
        odd = sorted({x['チーム'] for x in left + right} - {t1, t2})
        if odd:
            warns.append(f'{name}/{ws.title}: ファイル名にないチームの選手がいる（{"・".join(odd)}）→ファイル名か番号を確認')
        games.append({'順番': order, '種目': me.group(1), '左': left, '右': right, 'シート': ws.title})
    return t1, t2, set_no, games

def main():
    folder = sys.argv[1]
    out = {}
    warns = []
    for path in sorted(glob.glob(os.path.join(folder, '**', '*.xlsx'), recursive=True)):
        base = norm(os.path.basename(path))
        if base.startswith('~$') or base.startswith('試合結果'):
            continue   # 試合結果.xlsx は tools/extract_results.py で読む
        day = norm(os.path.basename(os.path.dirname(path)))
        try:
            got = read_file(path, warns)
        except Exception as e:   # 1ファイルの不備で全体を止めない
            warns.append(f'{base}: 読み込めないため読み飛ばし（{e}）')
            continue
        if got is None:
            continue
        t1, t2, set_no, games = got
        out.setdefault((day, t1, t2), {})[set_no] = games
    result = []
    for (day, t1, t2), sets in out.items():
        known = {}
        for s in sorted(sets):
            for g in sets[s]:
                if g['順番'] is not None:
                    if known.get(g['種目'], g['順番']) != g['順番']:
                        warns.append(f"{day} {t1}vs{t2} {g['種目']}: セットにより試合順番が違う")
                    known.setdefault(g['種目'], g['順番'])
        for s in sorted(sets):
            for g in sets[s]:
                if g['順番'] is None:
                    if g['種目'] not in known:
                        warns.append(f"{day} {t1}vs{t2} 第{s}セット {g['種目']}: 試合順番が空欄で補えない→末尾に表示")
                        continue
                    g['順番'] = known[g['種目']]; g['順番補完'] = True
                    warns.append(f"{day} {t1}vs{t2} 第{s}セット {g['種目']}: 試合順番が空欄→他セットの{g['順番']}を使用")
                if not g['左'] or not g['右']:
                    warns.append(f"{day} {t1}vs{t2} 第{s}セット {g['種目']}: 選手が未入力")
            sets[s].sort(key=lambda g: (g['順番'] is None, g['順番'] or 0))
        result.append({'日': day, 'チーム1': t1, 'チーム2': t2,
                       'セット': [{'セット': s, '試合': sets[s]} for s in sorted(sets)]})
    if '--emit' in sys.argv:
        dst = sys.argv[sys.argv.index('--emit') + 1]
        with open(dst, 'w', encoding='utf-8') as f:
            f.write('// 自動生成: tools/extract_orders.py（手で編集しない）\n')
            f.write('window.ORDERS = ' + json.dumps(result, ensure_ascii=False, indent=1) + ';\n')
    for m in result:
        print(f"== {m['日']} {m['チーム1']} vs {m['チーム2']}")
        for s in m['セット']:
            print(f"  第{s['セット']}セット")
            for g in s['試合']:
                l = '・'.join(p['氏名'] for p in g['左']); r = '・'.join(p['氏名'] for p in g['右'])
                print(f"    {g['順番']} {g['種目']}: {l}  vs  {r}   [{g['シート']}]")
    for w in warns:
        print('⚠', w)

main()
