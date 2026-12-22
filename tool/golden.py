"""정답 파일 비교 (대표 결정 12/22). 규칙을 바꿀 때 예전에 맞다고 확인한 발주서와 달라진 곳만 보여 줌.
정답 폴더는 비공개 저장소(coupang-order-history)의 golden/ 에 둠. 이 공개 저장소에는 넣지 않음.
  golden/<이름>/원본.xlsx    쿠팡 원본에서 발주서에 쓰는 칸만 남긴 것 (매입가·회송담당자 없음)
  golden/<이름>/meta.json    {"date": "1222", "note": "어떤 경우인지", "ok_by": "누가 언제 확인"}
  golden/<이름>/정답.json    맞다고 확인한 발주서의 요약 (박스·장수·이름·바코드 파일·피벗 순서)

사용:
  python3 tool/golden.py run    정답폴더            -> 지금 규칙으로 다시 만들어 정답과 비교 (다르면 끝 코드 1)
  python3 tool/golden.py accept 정답폴더 [이름 …]  -> 지금 결과를 새 정답으로 (대표 확인 뒤에만)
  python3 tool/golden.py add    정답폴더 이름 발주서.xlsx 날짜(MMDD) "설명"
                                                  -> 작업 기록의 발주서에서 원본(필요한 칸만)을 되살려 새 정답 후보로"""
import os, sys, re, json, glob, shutil, tempfile, subprocess, zipfile
from collections import OrderedDict, defaultdict
import openpyxl
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from xls_read import read_xls
from version import rule_version

HERE = os.path.dirname(os.path.abspath(__file__))
KEEP = ['발주번호', '물류센터', '상품번호', '상품바코드', '상품이름', '발주수량', '입고예정일', '발주등록일시']   # 발주서 만들 때 쓰는 칸 전부
SECRET = ['회송담당자', '회송담당자 연락처', '회송지주소', '매입가', '공급가', '부가세', '총발주 매입금']


def _s(v): return '' if v is None else str(v).strip()


def _q(v):
    try: return int(round(float(_s(v).replace(',', '') or 0)))
    except ValueError: return 0


# ---------- 발주서 요약 ----------
def snapshot(result, barcode):
    wb = openpyxl.load_workbook(result)
    blocks, cur = [], None
    for r in wb['상품목록'].iter_rows(values_only=True):
        r = list(r) + [None] * 8
        a = _s(r[0])
        if a == '발주번호': continue
        if a and not a.isdigit() and all(x in (None, '') for x in r[1:6]):
            cur = {'box': a, 'in': _s(r[6]), 'truck': '', 'items': []}; blocks.append(cur); continue
        if cur is not None and a:
            if _s(r[6]) and not cur['items']: cur['truck'] = _s(r[6])
            cur['items'].append([_s(r[3]), _s(r[4]), _q(r[5])])
    bc = []
    if barcode and os.path.exists(barcode):
        for name, rows in read_xls(barcode):
            bc.append([name, [[_s(x) if i < 2 else _q(x) for i, x in enumerate(r[:3])] for r in rows[1:] if len(r) >= 3]])
    pivot = OrderedDict()                 # 피벗 칸 순서 (원단·옷·사이즈·색상 순서가 여기 담김)
    with zipfile.ZipFile(result) as z:
        for n in sorted(x for x in z.namelist() if re.match(r'xl/pivotCache/pivotCacheDefinition\d+\.xml$', x)):
            x = z.read(n).decode('utf-8')
            for m in re.finditer(r'<cacheField name="([^"]*)"[^>]*>(.*?)</cacheField>', x, re.S):
                items = re.findall(r'<s v="([^"]*)"', m.group(2))
                if items: pivot[f"{ {'1': '나염 피벗', '2': '옷 피벗'}.get(n[-5], os.path.basename(n))} {m.group(1)}"] = items
    return {'blocks': blocks, 'barcode': bc, 'pivot': pivot}


def _center(box):
    p = box.split('_'); return p[1] if len(p) > 1 else box


def compare(old, new):
    """-> 달라진 곳 (사람이 읽는 글)"""
    out = []
    # 센터·입고일별 박스 수와 장수
    def per(s):
        d = OrderedDict()
        for b in s['blocks']:
            k = (_center(b['box']), b['in']); c = d.setdefault(k, [0, 0, set()]); c[0] += 1; c[1] += sum(i[2] for i in b['items'])
            if b['truck']: c[2].add('트럭')
        return d
    po, pn = per(old), per(new)
    for k in OrderedDict.fromkeys(list(po) + list(pn)):
        a, b = po.get(k, [0, 0, set()]), pn.get(k, [0, 0, set()])
        if a[:2] != b[:2] or a[2] != b[2]:
            f = lambda c: f"{c[0]}박스 {c[1]}장" + (' (트럭)' if c[2] else '')
            out.append(f'[박스 수] {k[0]} 입고 {k[1] or "-"}: {f(a)} → {f(b)}')
    # 박스 안 구성
    ob, nb = OrderedDict((b['box'], b) for b in old['blocks']), OrderedDict((b['box'], b) for b in new['blocks'])
    for t in OrderedDict.fromkeys(list(ob) + list(nb)):
        a, b = ob.get(t), nb.get(t)
        if not a: out.append(f'[새 박스] {t}'); continue
        if not b: out.append(f'[없어진 박스] {t}'); continue
        qa, qb = defaultdict(int), defaultdict(int)
        for i in a['items']: qa[i[0]] += i[2]
        for i in b['items']: qb[i[0]] += i[2]
        nm = {i[0]: i[1] for i in a['items'] + b['items']}
        d = [f'{nm[k]} {qa.get(k, 0)}→{qb.get(k, 0)}장' for k in OrderedDict.fromkeys(list(qa) + list(qb)) if qa.get(k, 0) != qb.get(k, 0)]
        if d: out.append(f'[박스 구성] {t}: ' + ', '.join(d[:5]) + (f' 외 {len(d) - 5}줄' if len(d) > 5 else ''))
        elif [i[0] for i in a['items']] != [i[0] for i in b['items']]: out.append(f'[줄 순서] {t}: 상품 순서가 바뀜')
        if a['truck'] != b['truck'] or a['in'] != b['in']: out.append(f'[박스 칸] {t}: 입고 {a["in"]}/{a["truck"] or "택배"} → {b["in"]}/{b["truck"] or "택배"}')
    # 상품 이름 (발주서에 보이는 이름)
    na = {i[0]: i[1] for b in old['blocks'] for i in b['items']}; nn = {i[0]: i[1] for b in new['blocks'] for i in b['items']}
    ch = [(na[k], nn[k]) for k in na if k in nn and na[k] != nn[k]]
    if ch: out.append(f'[상품 이름] {len(ch)}개 바뀜: ' + ', '.join(f'"{a}" → "{b}"' for a, b in ch[:4]) + (' …' if len(ch) > 4 else ''))
    # 바코드 파일
    ba, bb = dict((n, r) for n, r in old['barcode']), dict((n, r) for n, r in new['barcode'])
    if [n for n, _ in old['barcode']] != [n for n, _ in new['barcode']]: out.append(f'[바코드 파일] 시트 이름·순서가 바뀜 ({len(ba)}개 → {len(bb)}개)')
    nmch = [(x[0], y[0]) for n in ba if n in bb for x, y in zip(ba[n], bb[n]) if x[1] and x[1] == y[1] and x[0] != y[0]]
    if nmch: out.append(f'[바코드 이름] {len(set(nmch))}개 바뀜: ' + ', '.join(f'"{a}" → "{b}"' for a, b in list(OrderedDict.fromkeys(nmch))[:4]))
    qch = [n for n in ba if n in bb and [(x[1], x[2]) for x in ba[n]] != [(y[1], y[2]) for y in bb[n]]]
    if qch: out.append(f'[바코드 수량] {len(qch)}개 시트가 바뀜: ' + ', '.join(qch[:4]))
    # 피벗 순서
    for k in OrderedDict.fromkeys(list(old['pivot']) + list(new['pivot'])):
        a, b = old['pivot'].get(k, []), new['pivot'].get(k, [])
        if a != b:
            if sorted(a) == sorted(b): out.append(f'[피벗 순서] {k}: {" · ".join(a)} → {" · ".join(b)}')
            else: out.append(f'[피벗 항목] {k}: 빠짐 {sorted(set(a) - set(b)) or "-"} / 새로 {sorted(set(b) - set(a)) or "-"}')
    return out


# ---------- 다시 만들기 ----------
def build(case, tmp):
    meta = json.load(open(os.path.join(case, 'meta.json'), encoding='utf-8'))
    srcs = sorted(glob.glob(os.path.join(case, '원본*.xlsx')))
    out = os.path.join(tmp, 'r.xlsx')
    p = subprocess.run([sys.executable, '-W', 'ignore', os.path.join(HERE, 'build.py'), out, meta['date'], 'auto'] + srcs, capture_output=True, text=True)
    if p.returncode: raise RuntimeError((p.stdout + p.stderr)[-800:])
    m = re.search(r'확인필요 (\d+)건', p.stdout)
    return snapshot(out, out[:-5] + '_바코드.xls'), int(m.group(1)) if m else -1, out


def cases(root, names=None):
    cs = sorted(d for d in glob.glob(os.path.join(root, '*')) if os.path.exists(os.path.join(d, 'meta.json')))
    return [c for c in cs if not names or os.path.basename(c) in names]


def run(root):
    bad = 0
    print(f'규칙 버전 {rule_version()} · 정답 {len(cases(root))}개와 비교')
    for c in cases(root):
        name = os.path.basename(c); tmp = tempfile.mkdtemp()
        try:
            new, flags, _ = build(c, tmp)
            ref = os.path.join(c, '정답.json')
            if not os.path.exists(ref): print(f'\n■ {name}: 정답이 아직 없음 (확인 뒤 accept)'); bad += 1; continue
            old = json.load(open(ref, encoding='utf-8'))
            diff = compare(old['snap'], new) + ([f'[확인필요] {flags}건'] if flags else [])
            if diff:
                bad += 1; print(f'\n■ {name}: 달라짐 {len(diff)}곳  (정답 규칙 {old.get("ver", "?")})')
                for d in diff[:40]: print('  ' + d)
                if len(diff) > 40: print(f'  … {len(diff) - 40}곳 더')
            else: print(f'✅ {name}: 같음')
        except Exception as e:
            bad += 1; print(f'\n■ {name}: 만들기 실패\n  {e}')
        finally: shutil.rmtree(tmp, ignore_errors=True)
    print('\n' + ('전부 정답과 같음 ✅' if not bad else f'정답과 다른 곳 {bad}개 ❌ (일부러 바꾼 거면 대표 확인 뒤 accept)'))
    return bad


def accept(root, names):
    for c in cases(root, names):
        tmp = tempfile.mkdtemp()
        try:
            snap, flags, out = build(c, tmp)
            if flags: raise SystemExit(f'{os.path.basename(c)}: 확인필요 {flags}건이라 정답으로 못 둠')
            json.dump({'ver': rule_version(), 'snap': snap}, open(os.path.join(c, '정답.json'), 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
            shutil.copy(out, os.path.join(c, '정답_발주서.xlsx')); shutil.copy(out[:-5] + '_바코드.xls', os.path.join(c, '정답_바코드.xls'))
            print(f'정답으로 저장: {os.path.basename(c)} (규칙 버전 {rule_version()})')
        finally: shutil.rmtree(tmp, ignore_errors=True)


def add(root, name, result, date, note):
    """작업 기록의 발주서 '원본데이터' 시트 -> 원본.xlsx (발주서에 쓰는 칸만)"""
    ws = openpyxl.load_workbook(result)['원본데이터']
    it = ws.iter_rows(values_only=True); hdr = [_s(h) for h in next(it)]
    assert not set(hdr) & set(SECRET), '원본데이터에 개인정보 칸이 있음'
    wb = openpyxl.Workbook(); o = wb.active; o.title = '상품목록'; o.append(KEEP)
    for r in it:
        if _s(r[hdr.index('상품이름')]): o.append([r[hdr.index(h)] if h in hdr else None for h in KEEP])
    d = os.path.join(root, name); os.makedirs(d, exist_ok=True)
    wb.save(os.path.join(d, '원본.xlsx'))
    json.dump({'date': date, 'note': note, 'from': os.path.basename(result)}, open(os.path.join(d, 'meta.json'), 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    print(f'정답 후보 추가: {name} ({o.max_row - 1}줄)')


if __name__ == '__main__':
    a = sys.argv[1:]
    if not a: raise SystemExit(__doc__)
    if a[0] == 'run': sys.exit(1 if run(a[1]) else 0)
    elif a[0] == 'accept': accept(a[1], a[2:])
    elif a[0] == 'add': add(a[1], a[2], a[3], a[4], a[5] if len(a) > 5 else '')
    else: raise SystemExit(__doc__)
