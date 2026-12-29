"""무신사 송장 작업 (대표 요청 12/29)
1) 주문내역 -> 우체국 송장 등록용 엑셀   2) 우체국 송장번호 -> 무신사 일괄등록용 메모장(.txt)
받는 곳(물류센터 이름·전화·주소)은 이 공개 저장소에 적지 않음. 샘플 파일이나 비공개 저장소에서 받아 씀.

사용: python3 musinsa.py post  주문내역.xlsx|.xls 샘플완성파일.xlsx 결과.xlsx
      python3 musinsa.py match 우체국송장번호.xlsx 주문번호_일련번호.txt 결과.txt
사이트(index.html)는 아래 함수들을 바로 불러 씀."""
import sys, os, re, io
from collections import Counter, OrderedDict

HEAD = ['고객주문처명', '주문번호', '수취인명', '수취인 전화번호', '수취인 우편번호', '수취인 주소', '상품명', '수량']
DEST = [('name', '수취인명'), ('phone', '수취인 전화번호'), ('zip', '수취인 우편번호'), ('addr', '수취인 주소')]
ORDER_NO = re.compile(r'(?<!\d)\d{18}(?!\d)')


def _txt(v):
    if v is None: return ''
    if isinstance(v, float) and v == int(v): v = int(v)
    return str(v).replace('\xa0', ' ').strip()


def _sheets(path):
    """엑셀(.xlsx·.xls) -> [[칸 값, ...], ...] 시트마다"""
    with open(path, 'rb') as f: old = f.read(8) == b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1'
    if old:
        import xls_read
        return [rows for _, rows in xls_read.read_xls(path)]
    import openpyxl
    with open(path, 'rb') as f: wb = openpyxl.load_workbook(io.BytesIO(f.read()), data_only=True)   # 확장자를 따지지 않게
    return [[list(r) for r in ws.iter_rows(values_only=True)] for ws in wb.worksheets]


def _table(path, need):
    """머리글에 need가 모두 있는 첫 표 -> (열 이름 목록, [줄, ...]). 없으면 None"""
    for rows in _sheets(path):
        for i, r in enumerate(rows[:10]):
            head = [_txt(v) for v in r]
            if all(any(n in head for n in (alt if isinstance(alt, tuple) else (alt,))) for alt in need):
                return head, [x for x in rows[i + 1:] if any(_txt(v) for v in x)]
    return None


ORDER_NEED = ['주문번호', '상품명', '옵션', ('주문수량', '수량')]
TRACK_NEED = ['등기번호', '상품명']


def kind(path):
    """올린 파일이 무엇인지: orders(주문내역) / track(우체국 송장번호) / sample(샘플완성파일) / ''"""
    for k, need in (('track', TRACK_NEED), ('sample', [h for _, h in DEST]), ('orders', ORDER_NEED)):
        if _table(path, need): return k
    return ''


def short_name(product, option):
    """상품명 + 옵션(색^사이즈) -> 송장에 찍을 이름. -> (이름, 확인할 점 또는 '')"""
    parts = [' '.join(p.split()) for p in option.split('^')]
    if len(parts) != 2 or not all(parts):
        return '_'.join((product + ' ' + ' '.join(parts)).split()), '옵션이 "색^사이즈" 모양이 아님'
    color, size = parts
    name = re.sub(r'\s*남녀공용\s*빅사이즈.*$', '', ' '.join(product.split()))
    name = re.sub(r'^컴포트 쭈리 ', '', name)
    if name.endswith(f'[{color}]'): name = name[:-len(color) - 2].rstrip()
    # 이름 끝에 색이 또 적혀 있으면 뺌 ("… 맨투맨 솔트워싱 블랙" / "… 맨투맨 블랙")
    cw = color.split()
    for k in range(len(cw)):
        tail = ' ' + ' '.join(cw[k:])
        if name.endswith(tail): name = name[:-len(tail)].rstrip(); break
    # 색 앞에 붙은 말(솔트워싱 등)이 이름에 이미 있으면 뺌. 마지막 말(진짜 색)은 늘 남김
    cw = [w for w in cw[:-1] if w not in name.split()] + cw[-1:]
    flag = '대괄호가 남아 있음' if '[' in name else ''
    return '_'.join(name.split() + cw + size.split()), flag


def read_orders(path):
    """-> {rows: [{no, name, qty, flag}], zips: [센터 우편번호], errors: [...]}"""
    t = _table(path, ORDER_NEED)
    if not t: raise ValueError('주문내역 파일이 아닙니다 (주문번호·상품명·옵션·수량 칸이 필요)')
    head, body = t
    col = lambda *ns: next((head.index(n) for n in ns if n in head), None)
    c_no, c_p, c_o, c_q, c_z = col('주문번호'), col('상품명'), col('옵션'), col('주문수량', '수량'), col('센터 우편번호')
    rows, errors, zips = [], [], []
    for i, r in enumerate(body, 1):
        g = lambda c: _txt(r[c]) if c is not None and c < len(r) else ''
        no, q = g(c_no), g(c_q)
        if isinstance(r[c_no], (int, float)) or not re.fullmatch(r'\d{18}', no):
            if g(c_p) or no: errors.append(f'{i}번째 줄: 주문번호가 18자리 글자가 아님 ({no or "빈칸"})')
            continue
        if not g(c_p): errors.append(f'{i}번째 줄: 상품명이 빈칸'); continue
        if not re.fullmatch(r'[1-9]\d*', q): errors.append(f'{i}번째 줄: 수량을 읽지 못함 ({q or "빈칸"})'); continue
        name, flag = short_name(g(c_p), g(c_o))
        rows.append({'no': no, 'src': f'{g(c_p)} / {g(c_o)}', 'name': name, 'qty': int(q), 'flag': flag})
        z = g(c_z)
        if z and z.zfill(5) not in zips: zips.append(z.zfill(5))
    return {'rows': rows, 'zips': zips, 'errors': errors}


def read_dest(path):
    """샘플완성파일에서 받는 곳을 읽음. 줄마다 다르면 어느 것인지 알 수 없으므로 오류"""
    t = _table(path, [h for _, h in DEST])
    if not t: raise ValueError('샘플완성파일이 아닙니다 (수취인명·전화번호·우편번호·주소 칸이 필요)')
    head, body = t
    seen = {tuple(_txt(r[head.index(h)]) for _, h in DEST) for r in body}
    if len(seen) != 1: raise ValueError(f'받는 곳이 한 곳이 아닙니다 ({len(seen)}곳)')
    d = dict(zip([k for k, _ in DEST], seen.pop()))
    d['zip'] = d['zip'].zfill(5)
    if not all(d.values()): raise ValueError('받는 곳에 빈칸이 있습니다')
    return d


def make_post(rows, dest, out):
    """우체국 등록용 엑셀. 수량 칸은 1개면 비우고 2개 이상만 숫자를 적음 (대표 결정 12/29)"""
    import openpyxl
    from openpyxl.styles import Font, Alignment, Border, Side
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'sheet1'
    ws.append(HEAD)
    line = Side(style='thin')
    for c in ws[1]:
        c.font = Font(name='NanumGothic', size=9, bold=True); c.number_format = '@'
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        c.border = Border(left=line, right=line, top=line, bottom=line)
    z = dest['zip']
    for r in rows:
        ws.append([None, None, dest['name'], dest['phone'], z if z.startswith('0') else int(z), dest['addr'],
                   f"{r['name']}({r['no']})", r['qty'] if r['qty'] > 1 else None])
        for c in ws[ws.max_row]: c.font = Font(name='Arial' if c.column in (1, 2, 4, 5, 8) else '돋움', size=10)
        ws.cell(ws.max_row, 7).alignment = Alignment(horizontal='left', vertical='center')
    for k, w in {'A': 21.14, 'B': 21.14, 'C': 21.14, 'D': 21.14, 'E': 14, 'F': 84.43, 'G': 44.71, 'H': 21.14}.items():
        ws.column_dimensions[k].width = w
    wb.save(out)
    # 저장한 파일을 다시 열어 주문번호·수량이 원래 줄과 같은지 확인
    got = []
    for r in list(openpyxl.load_workbook(out).active.iter_rows(values_only=True))[1:]:
        got.append((r[6][-19:-1], r[6][:-20], r[7] or 1))
    if got != [(r['no'], r['name'], r['qty']) for r in rows]: raise ValueError('저장한 파일이 주문내역과 다릅니다')
    return len(got)


def read_track(path):
    """우체국 송장번호 파일 -> ([(주문번호, 등기번호, 상품이름)], 오류)"""
    t = _table(path, TRACK_NEED)
    if not t: raise ValueError('우체국 송장번호 파일이 아닙니다 (등기번호·상품명 칸이 필요)')
    head, body = t; c_t, c_p = head.index('등기번호'), head.index('상품명')
    out, errors = [], []
    for i, r in enumerate(body, 1):
        tn, p = re.sub(r'[\s-]', '', _txt(r[c_t])), _txt(r[c_p])
        if not tn and not p: continue                      # '합계' 줄
        m = ORDER_NO.findall(p)
        if not re.fullmatch(r'\d{13}', tn): errors.append(f'{i}번째 줄: 등기번호가 13자리가 아님 ({tn or "빈칸"})')
        elif len(m) != 1: errors.append(f'{i}번째 줄: 상품명에서 주문번호를 못 찾음 ({p})')
        else: out.append((m[0], tn, re.sub(r'\(\d{18}\)\s*$', '', p)))
    return out, errors


def read_pairs(text):
    """붙여 넣은 '주문번호  주문일련번호' 목록 -> ([(주문번호, 일련번호)], 오류)"""
    out, errors = [], []
    for i, line in enumerate(text.splitlines(), 1):
        if not re.search(r'\d', line): continue            # 머리글·빈 줄
        m = re.fullmatch(r'\s*(\d{18})[\s,]+(\d{8,10})\s*', line)
        if m: out.append(m.groups())
        elif re.search(r'\dE\+\d', line, re.I): errors.append(f'{i}번째 줄: 엑셀에서 주문번호가 깨졌습니다 ({line.strip()}). 칸을 글자(텍스트)로 바꿔 다시 복사해 주세요')
        else: errors.append(f'{i}번째 줄을 읽지 못함 ({line.strip()[:60]})')
    return out, errors


def match(track, pairs):
    """주문번호로 짝지음. 같은 주문에 여러 줄이면 두 목록에 적힌 순서대로.
    개수가 다른 주문은 어느 것이 빠졌는지 알 수 없으므로 통째로 빼고 알려 줌 (추측하지 않음)
    -> {lines: [{serial, track, no, name, multi}], skipped: [...], errors: [...]}"""
    errors = [f'주문일련번호 {s}가 두 번 있음' for s, n in Counter(s for _, s in pairs).items() if n > 1]
    errors += [f'등기번호 {t}가 두 번 있음' for t, n in Counter(t for _, t, _ in track).items() if n > 1]
    T, P = OrderedDict(), OrderedDict()
    for no, t, name in track: T.setdefault(no, []).append((t, name))
    for no, s in pairs: P.setdefault(no, []).append(s)
    skipped = []
    for no in OrderedDict.fromkeys(list(P) + list(T)):
        a, b = len(P.get(no, [])), len(T.get(no, []))
        if a != b:
            skipped.append(f'{no}: ' + ('송장번호가 없음' if not b else '붙여 넣은 목록에 없음' if not a else f'일련번호 {a}개, 송장번호 {b}개로 개수가 다름'))
    lines, at = [], Counter()
    for no, s in pairs:
        if len(P[no]) != len(T.get(no, [])): continue
        t, name = T[no][at[no]]; at[no] += 1
        lines.append({'serial': s, 'track': t, 'no': no, 'name': name, 'multi': len(P[no]) > 1})
    return {'lines': lines, 'skipped': skipped, 'errors': errors}


def upload_text(lines):
    """무신사 일괄등록 모양: 주문일련번호(탭)송장번호(빈칸), 윈도우 줄바꿈, 머리글 없음"""
    return ''.join(f"{x['serial']}\t{x['track']} \r\n" for x in lines)


def main(a):
    if len(a) != 4 or a[0] not in ('post', 'match'): sys.exit(__doc__)
    if os.path.exists(a[3]): sys.exit(f'이미 있는 파일입니다: {a[3]}')
    if a[0] == 'post':
        o, dest = read_orders(a[1]), read_dest(a[2])
        for r in o['rows']: print(f"{r['src']} => {r['name']}({r['no']})" + (f"  수량 {r['qty']}" if r['qty'] > 1 else '') + (f"  !! {r['flag']}" if r['flag'] else ''))
        bad = [z for z in o['zips'] if z != dest['zip']]
        if bad: print(f"!! 주문내역의 센터 우편번호 {', '.join(bad)} 가 샘플의 받는 곳({dest['zip']})과 다름")
        if o['errors']: sys.exit('!! 만들지 않음\n' + '\n'.join(o['errors']))
        n = make_post(o['rows'], dest, a[3])
        print(f"저장: {n}줄, 주문 {len({r['no'] for r in o['rows']})}건")
    else:
        track, e1 = read_track(a[1])
        with open(a[2], encoding='utf-8-sig') as f: pairs, e2 = read_pairs(f.read())
        m = match(track, pairs)
        for x in m['lines']: print(x['serial'], x['track'], x['name'], '(여러 개 주문: 순서로 짝지음)' if x['multi'] else '')
        for s in m['skipped']: print('!! 뺀 주문', s)
        if e1 + e2 + m['errors']: sys.exit('!! 만들지 않음\n' + '\n'.join(e1 + e2 + m['errors']))
        with open(a[3], 'w', encoding='ascii', newline='') as f: f.write(upload_text(m['lines']))
        print(f"저장: {len(m['lines'])}줄, 뺀 주문 {len(m['skipped'])}건")


if __name__ == '__main__': main(sys.argv[1:])
