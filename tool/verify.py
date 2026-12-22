"""발주서 검사 (사용자 12/22: 원본과 수량이 맞는지, 알맞게 나뉘었는지 확인이 제일 귀찮음).
build.py가 만든 결과를 build.py의 계산을 쓰지 않고 따로 검사함: 쿠팡 원본과 완성된 파일에 실제로 적힌 칸만 읽어서 맞춰 봄.
(박스 기준표·무게표·상품 이름 나누기 같은 '규칙 표'만 같이 씀)
사용: python3 tool/verify.py 결과.xlsx 바코드.xls 원본.xlsx [원본2.xlsx …]"""
import os, re, sys, json
from collections import OrderedDict, defaultdict
import openpyxl
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from parse import parse
from weights import weight_of
from order import capacity, truck_capacity, MAX_BOX
from xls_read import read_xls

PRIVATE = ['회송담당자', '회송담당자 연락처', '회송지주소']                 # 사람·주소 (글자가 결과에 있으면 안 됨)
MONEY = ['매입가', '공급가', '부가세', '총발주 매입금']                     # 돈 (칸 이름이 결과에 있으면 안 됨)
KG = 26.0


def _s(v): return '' if v is None else str(v).strip()


def _q(v):
    if v in (None, ''): return 0
    return int(round(float(str(v).replace(',', ''))))


def _date(v):
    t = _s(v)
    if hasattr(v, 'strftime'): return v.strftime('%Y%m%d')
    if t.endswith('.0'): t = t[:-2]
    m = re.match(r'^(\d{4})[-./ ]?(\d{1,2})[-./ ]?(\d{1,2})', t)
    return f'{int(m.group(1)):04d}{int(m.group(2)):02d}{int(m.group(3)):02d}' if m else t


def _md(d): return f'{d[4:6]}/{d[6:]}' if len(d) == 8 and d.isdigit() else (d or '입고일 없음')


def read_orig(paths):
    """쿠팡 원본 -> {(발주번호, 바코드): {센터, 이름, 수량, 입고일}}, 개인정보 글자 모음, 오류"""
    lines, secret, errs = OrderedDict(), set(), []
    for p in paths:
        ws = openpyxl.load_workbook(p)['상품목록']     # read_only는 쿠팡 파일 크기 정보가 틀려서 첫 칸만 읽힘
        it = ws.iter_rows(values_only=True)
        hdr = [_s(h) for h in next(it)]
        col = {h: i for i, h in enumerate(hdr)}
        ia = next((i for i, h in enumerate(hdr) if h.replace(' ', '').startswith('입고예정')), None)
        for r in it:
            if not r or _s(r[col['상품이름']]) == '': continue
            k = (_s(r[col['발주번호']]), _s(r[col['상품바코드']]))
            if k in lines: errs.append(f'원본에 같은 줄이 두 번 있음: 발주번호 {k[0]} 바코드 {k[1]}')
            lines[k] = {'center': _s(r[col['물류센터']]), 'name': _s(r[col['상품이름']]),
                        'qty': _q(r[col['발주수량']]), 'date': _date(r[ia]) if ia is not None else ''}
            for h in PRIVATE:
                if h in col and len(_s(r[col[h]])) >= 2: secret.add(_s(r[col[h]]))
    return lines, secret, errs


def read_blocks(ws, ncol):
    """상품목록/바코드 시트 -> [(제목, 날짜칸, [줄 칸 값들], 합계칸 수식)]. 제목 줄 = A칸만 있고 머리글·숫자가 아님"""
    blocks, cur = [], None
    for r in ws.iter_rows(values_only=True):
        r = list(r) + [None] * (ncol + 2 - len(r))
        a = _s(r[0])
        if a == '발주번호': continue
        if a and not a.isdigit() and all(x in (None, '') for x in r[1:ncol]):
            cur = [a, _s(r[ncol]), [], None]; blocks.append(cur); continue
        if cur is None: continue
        if a: cur[2].append(r)
        elif any(_s(x).startswith('=') for x in r): cur[3] = next(_s(x) for x in r if _s(x).startswith('='))
    return blocks


def verify(result, barcode, origs):
    orig, secret, errs0 = read_orig(origs)
    wb = openpyxl.load_workbook(result)
    po = read_blocks(wb['상품목록'], 6)            # A~F + G(날짜 / 트럭 번호)
    bs = read_blocks(wb['바코드'], 4) if '바코드' in wb.sheetnames else []
    checks = []

    def add(name, bad, note='', warn=()):
        checks.append({'name': name, 'ok': not bad, 'bad': bad[:30], 'more': max(0, len(bad) - 30), 'note': note, 'warn': list(warn)[:30]})

    # ① 수량: 원본 줄마다 = 상품목록 = 바코드 시트 = 바코드 파일
    bad = list(errs0)
    s_po, s_bs = defaultdict(int), defaultdict(int)
    for t, _, rows, _f in po:
        for r in rows: s_po[(_s(r[0]), _s(r[3]))] += _q(r[5])
    for t, _, rows, _f in bs:
        for r in rows: s_bs[(_s(r[0]), _s(r[2]))] += _q(r[3])
    for k in OrderedDict.fromkeys(list(orig) + list(s_po) + list(s_bs)):
        o = orig.get(k, {}).get('qty')
        nm = orig.get(k, {}).get('name', '')
        if o is None: bad.append(f'원본에 없는 줄이 들어감: 발주번호 {k[0]} 바코드 {k[1]}'); continue
        if s_po.get(k, 0) != o: bad.append(f'{nm} (발주 {k[0]}): 원본 {o}장 / 상품목록 {s_po.get(k, 0)}장')
        if bs and s_bs.get(k, 0) != o: bad.append(f'{nm} (발주 {k[0]}): 원본 {o}장 / 바코드 시트 {s_bs.get(k, 0)}장')
    for t, _, rows, f in po:                       # 박스 합계 칸 수식이 그 박스 줄을 정확히 더하는지
        if len(rows) > 1 and f and not re.fullmatch(r'=SUM\(F\d+:F\d+\)', f): bad.append(f'{t}: 합계 칸 수식이 이상함 ({f})')
    tot_o, tot_p = sum(v['qty'] for v in orig.values()), sum(s_po.values())
    add('수량 (원본 = 상품목록 = 바코드)', bad, f'원본 {tot_o:,}장 · 상품목록 {tot_p:,}장 · 줄 {len(orig)}개')

    # ② 섞임: 한 박스 = 한 센터 + 한 입고일, 박스 이름과 내용이 맞는지
    bad = []
    for t, _, rows, _f in po:
        cs = OrderedDict.fromkeys(_s(r[1]) for r in rows)
        ds = OrderedDict.fromkeys(orig.get((_s(r[0]), _s(r[3])), {}).get('date', '') for r in rows)
        if len(cs) > 1: bad.append(f'{t}: 센터가 섞임 ({", ".join(cs)})')
        if len(ds) > 1: bad.append(f'{t}: 입고일이 섞임 ({", ".join(_md(d) for d in ds)})')
        parts = t.split('_')
        if len(parts) >= 2 and len(cs) == 1 and parts[1] != next(iter(cs)): bad.append(f'{t}: 박스 이름의 센터와 상품 센터({next(iter(cs))})가 다름')
        for r in rows:
            k = (_s(r[0]), _s(r[3]))
            if k in orig and orig[k]['center'] != _s(r[1]): bad.append(f'{t}: {orig[k]["name"]} 센터가 원본({orig[k]["center"]})과 다름')
        sfx = {re.sub(r'(-\d+)+$', '', p) for p in parts[2:]}
        miss = sorted({_s(r[0])[-4:] for r in rows} - sfx) if len(parts) > 2 else []
        if miss: bad.append(f'{t}: 박스 이름에 없는 발주번호 끝자리 {", ".join(miss)}')
    add('박스에 센터·입고일 섞임 없음', bad)

    # ③ 장수·무게: 택배는 26kg 이하 + 박스가 닫히는 장수(기준표) 이하, 트럭은 트럭 기준표 이하
    bad, unk, info = [], [], {}
    for t, _, rows, _f in po:
        truck = any(_s(r[6]) for r in rows)
        load = kg = 0.0; n = 0
        for r in rows:
            k = (_s(r[0]), _s(r[3])); q = _q(r[5]); n += q
            name = orig.get(k, {}).get('name') or _s(r[4])
            fab, _, gar, size = parse(name)[:4]
            load += q / (truck_capacity(fab, gar, size, name) if truck else capacity(fab, gar, size, name, tight=True))
            w = weight_of(fab, gar, size, name)
            if w: kg += q * w
            elif not truck: unk.append((t, name, q))
        info[t] = (truck, n, kg)
        if load > 1 + 1e-9: bad.append(f'{t}: {n}장, 박스 기준표의 {load:.0%} (100% 넘음)')
        if not truck and kg > KG + 1e-9: bad.append(f'{t}: 예상 {kg:.1f}kg (26kg 넘음)')
    add('박스 장수·무게', bad, f'박스 {len(po)}개' + (f' · 무게표에 없는 상품 {len(unk)}줄({sum(q for *_, q in unk)}장)은 무게를 못 셈 (장수 기준표로만 검사)' if unk else ''),
        [f'무게 모름: {t} · {n} {q}장' for t, n, q in unk])

    # ④ 택배는 센터·입고일당 9박스까지
    bad, cnt = [], OrderedDict()
    for t, _, rows, _f in po:
        if not rows: continue
        k0 = (_s(rows[0][0]), _s(rows[0][3]))
        key = (_s(rows[0][1]), orig.get(k0, {}).get('date', ''))
        c = cnt.setdefault(key, [0, info[t][0]]); c[0] += 1; c[1] = c[1] or info[t][0]
    for (c, d), (n, truck) in cnt.items():
        if not truck and n > MAX_BOX: bad.append(f'{c}' + (f' 입고 {_md(d)}' if d else '') + f': 택배 {n}박스 ({MAX_BOX}박스 넘음)')
    add(f'센터별 택배 {MAX_BOX}박스 이하', bad, f'센터·입고일 {len(cnt)}곳 · 박스 {len(po)}개' + (f' (트럭 {sum(1 for v in cnt.values() if v[1])}곳)' if any(v[1] for v in cnt.values()) else ''))

    # ⑤ 상품목록 = 바코드 시트 = 바코드 파일: 박스 이름·순서·바코드·수량이 똑같은지
    bad = []
    want = [(t, [(_s(r[3]), _q(r[5])) for r in rows]) for t, _, rows, _f in po]
    if bs:
        got = [(t, [(_s(r[2]), _q(r[3])) for r in rows]) for t, _, rows, _f in bs]
        bad += _same(want, got, '바코드 시트')
    if barcode:
        if barcode.lower().endswith('.xls'): sheets = read_xls(barcode)
        else:
            bw = openpyxl.load_workbook(barcode); sheets = [(w.title, [list(r) for r in w.iter_rows(values_only=True)]) for w in bw.worksheets]
        got = []
        for name, rows in sheets:
            body = [r for r in rows[1:] if len(r) >= 3]
            title = next((_s(r[0]) for r in body if _s(r[0]) and _s(r[1]) == '' and _q(r[2]) == 1), name)
            got.append((title, [(_s(r[1]), _q(r[2])) for r in body if _s(r[1])]))
        bad += _same(want, got, '바코드 파일')
        for (t, _), (name, _r) in zip(want, sheets):
            if name != t[:31] and not re.fullmatch(re.escape(t[:27]) + r'.*~\d+', name): bad.append(f'바코드 파일 시트 이름 {name} ≠ 박스 {t}')
    add('상품목록 = 바코드 파일', bad, f'박스 {len(po)}개' + (' · 바코드 파일까지 비교' if barcode else ''))

    # (덤) 결과 파일에 회송담당자·주소·매입가가 들어가지 않았는지
    bad = []
    texts = []
    for w in wb.worksheets:
        for r in w.iter_rows(values_only=True):
            texts += [_s(x) for x in r if x is not None]
    if barcode and barcode.lower().endswith('.xls'):
        for _n, rows in read_xls(barcode): texts += [_s(x) for r in rows for x in r]
    blob = '\n'.join(texts)
    for s in secret:
        if s in blob: bad.append('회송담당자·연락처·주소 정보가 결과 파일에 있음'); break
    for h in MONEY:
        if h in texts: bad.append(f"결과 파일에 '{h}' 칸이 있음")
    add('개인정보·매입가 안 들어감', bad)
    return checks


def _same(want, got, what):
    bad = []
    if len(want) != len(got): bad.append(f'박스 수가 다름: 상품목록 {len(want)}개 / {what} {len(got)}개')
    for i, ((t, a), (t2, b)) in enumerate(zip(want, got)):
        if t != t2: bad.append(f'{i + 1}번째 박스 이름이 다름: 상품목록 {t} / {what} {t2}'); continue
        if a != b:
            da, db = defaultdict(int), defaultdict(int)
            for k, q in a: da[k] += q
            for k, q in b: db[k] += q
            diff = [f'{k} {da.get(k, 0)}/{db.get(k, 0)}' for k in OrderedDict.fromkeys(list(da) + list(db)) if da.get(k, 0) != db.get(k, 0)]
            bad.append(f'{t}: {what}와 다름 (바코드 상품목록/{what}: {", ".join(diff[:4])})' if diff else f'{t}: {what}와 줄 순서가 다름')
    return bad


def report(checks):
    n = sum(c['ok'] for c in checks)
    out = [f'검사 {n}/{len(checks)} 통과' + (' ✅' if n == len(checks) else ' ❌')]
    for c in checks:
        out.append(f"{'✅' if c['ok'] else '❌'} {c['name']}" + (f" — {c['note']}" if c['note'] else ''))
        out += [f'    - {b}' for b in c['bad']] + ([f"    - … {c['more']}개 더"] if c['more'] else [])
        if '-v' in sys.argv: out += [f'    · {w}' for w in c.get('warn', [])]
    return '\n'.join(out)


if __name__ == '__main__':
    a = sys.argv[1:]
    if '--json' in a: a.remove('--json'); js = True
    else: js = False
    if len(a) < 3: raise SystemExit(__doc__)
    ch = verify(a[0], a[1] if a[1] not in ('-', '') else None, a[2:])
    print(json.dumps(ch, ensure_ascii=False) if js else report(ch))
    sys.exit(0 if all(c['ok'] for c in ch) else 1)
