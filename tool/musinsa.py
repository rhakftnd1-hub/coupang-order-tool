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


RESAVE = '엑셀에서 연 뒤 [다른 이름으로 저장]에서 .xlsx로 저장해서 다시 올려 주세요'


def _html_rows(text):
    """이름만 .xls이고 속은 웹 표(HTML)인 파일 -> 줄 목록"""
    from html.parser import HTMLParser
    rows, cell = [], [None]
    class P(HTMLParser):
        def handle_starttag(self, t, a):
            if t == 'tr': rows.append([])
            elif t in ('td', 'th'):
                if not rows: rows.append([])
                cell[0] = []
        def handle_data(self, d):
            if cell[0] is not None: cell[0].append(d)
        def handle_endtag(self, t):
            if t in ('td', 'th') and cell[0] is not None: rows[-1].append(''.join(cell[0]).strip()); cell[0] = None
    P().feed(text)
    return rows


def _sheets(path):
    """엑셀(.xlsx·.xls), 속이 웹 표인 .xls, .csv -> [[칸 값, ...], ...] 시트마다. 확장자가 아니라 내용으로 알아봄"""
    with open(path, 'rb') as f: b = f.read()
    if not b: raise ValueError('빈 파일입니다')
    if b[:8] == b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1':
        if 'EncryptedPackage'.encode('utf-16-le') in b: raise ValueError('암호가 걸린 엑셀입니다. 암호를 풀고 저장해서 다시 올려 주세요')
        import xls_read
        try: return [rows for _, rows in xls_read.read_xls(path)]
        except Exception as e: raise ValueError(f'이 .xls 파일을 읽지 못했습니다. {RESAVE}') from e
    if b[:2] != b'PK':
        for enc in ('utf-16' if b[:2] in (b'\xff\xfe', b'\xfe\xff') else 'utf-8-sig', 'cp949'):
            try: text = b.decode(enc); break
            except UnicodeError: text = None
        if text is None or '\0' in text: raise ValueError(f'엑셀 파일이 아니거나 회사 보안(DRM)이 걸린 파일 같습니다. {RESAVE}')
        if re.search(r'<t[rdh][\s>]', text, re.I): return [_html_rows(text)]
        import csv
        first = text.split('\n', 1)[0]
        return [list(csv.reader(io.StringIO(text), delimiter='\t' if '\t' in first else ','))]
    import openpyxl
    try: wb = openpyxl.load_workbook(io.BytesIO(b), data_only=True)
    except Exception as e: raise ValueError(f'이 엑셀 파일을 읽지 못했습니다. {RESAVE}') from e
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
    for k, need in (('track', TRACK_NEED), ('orders', ORDER_NEED), ('sample', [h for _, h in DEST])):
        if _table(path, need): return k
    return ''


def first_row(path):
    """무슨 파일인지 못 알아봤을 때 보여 줄 첫 줄 칸 이름들"""
    for rows in _sheets(path):
        for r in rows[:10]:
            v = [_txt(x)[:20] for x in r if _txt(x)]
            if v: return v[:15]
    return []


def short_name(product, option):
    """상품명 + 옵션(색^사이즈) -> 송장에 찍을 이름. -> (이름, 확인할 점 또는 '')
    완성 파일에서 줄인 말만 줄이고, 나머지는 원본 이름 그대로 둠 (대표 결정 12/29: 임의로 고치지 말 것)
    줄이는 것: 맨 끝의 '남녀공용 빅사이즈 S~4XL', 맨 앞의 '여성', 색과 똑같은 [대괄호],
      '컴포트 쭈리' 상품 끝에 겹친 색. 이름에 '솔트워싱'이 있을 때만 맨 앞의 '컴포트 쭈리'와 색 앞의 '솔트워싱'도 뺌
      (솔트워싱이 없는 컴포트 쭈리 상품은 '컴포트_쭈리_'를 그대로 적음: 완성 파일 4개로 확인)"""
    name, parts = ' '.join(product.split()), [' '.join(p.split()) for p in option.split('^')]
    if len(parts) != 2 or not all(parts):
        return '_'.join((name + ' ' + ' '.join(parts)).split()), '옵션이 "색^사이즈" 모양이 아니어서 원본 이름 그대로 둠'
    color, size = parts
    name = re.sub(r' 남녀공용 빅사이즈( \d?[SMLX]+~\d?[SMLX]+)?$', '', name)
    if name.endswith(f' [{color}]'): name = name[:-len(color) - 3]
    name = name.removeprefix('여성 ')
    if name.startswith('컴포트 쭈리 '):
        base = color.removeprefix('솔트워싱 ')
        for tail in (' ' + color, ' ' + base):
            if name.endswith(tail): name = name[:-len(tail)]; break
        if '솔트워싱' in name.split(): name, color = name[len('컴포트 쭈리 '):], base
    flag = '줄이지 않은 말이 있음 (원본 이름 그대로 둠)' if '[' in name or '빅사이즈' in name else ''
    return '_'.join((name + ' ' + color + ' ' + size).split()), flag


def read_orders(path):
    """-> {rows: [{no, serial, name, qty, flag}], zips: [센터 우편번호], errors: [...]}"""
    t = _table(path, ORDER_NEED)
    if not t: raise ValueError('주문내역 파일이 아닙니다 (주문번호·상품명·옵션·수량 칸이 필요)')
    head, body = t
    col = lambda *ns: next((head.index(n) for n in ns if n in head), None)
    c_no, c_p, c_o, c_q, c_z = col('주문번호'), col('상품명'), col('옵션'), col('주문수량', '수량'), col('센터 우편번호')
    c_s = col('주문일련번호')       # 있으면 2번(메모장)에서 붙여 넣기 없이 짝지음
    rows, errors, zips = [], [], []
    for i, r in enumerate(body, 1):
        g = lambda c: _txt(r[c]) if c is not None and c < len(r) else ''
        no, q = g(c_no), g(c_q)
        if isinstance(r[c_no], (int, float)) or not re.fullmatch(r'\d{18}', no):
            if g(c_p) or no: errors.append(f'{i}번째 줄: 주문번호가 18자리 글자가 아님 ({no or "빈칸"})')
            continue
        if not g(c_p): errors.append(f'{i}번째 줄: 상품명이 빈칸'); continue
        if not re.fullmatch(r'[1-9]\d*', q): errors.append(f'{i}번째 줄: 수량을 읽지 못함 ({q or "빈칸"})'); continue
        serial = g(c_s)
        if c_s is not None and not re.fullmatch(r'\d{8,10}', serial): errors.append(f'{i}번째 줄: 주문일련번호를 읽지 못함 ({serial or "빈칸"})'); continue
        name, flag = short_name(g(c_p), g(c_o))
        rows.append({'no': no, 'serial': serial, 'src': f'{g(c_p)} / {g(c_o)}', 'name': name, 'qty': int(q), 'flag': flag})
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
    from openpyxl.styles.colors import Color
    from openpyxl.worksheet.dimensions import ColumnDimension
    # 셀 서식은 샘플완성파일과 똑같이 (대표 요청 12/29)
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'sheet1'
    ws.append(HEAD)
    def box(ix, left=True):
        t = Side(style='thin', color=Color(indexed=ix))
        return Border(left=t if left else Side(), right=t, top=t, bottom=t)
    for c in ws[1]:
        c.font = Font(name='NanumGothic', size=9, bold=True, family=3); c.number_format = '@'
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        c.border = box(8, c.column == 1)
    arial, dotum = Font(name='Arial', size=10, family=2), Font(name='돋움', size=10, family=3, charset=129)
    left, line = Alignment(horizontal='left', vertical='center'), box(64)
    z = dest['zip']
    for r in rows:
        ws.append([None, None, dest['name'], dest['phone'], z if z.startswith('0') else int(z), dest['addr'],
                   f"{r['name']}({r['no']})", r['qty'] if r['qty'] > 1 else None])
        n = ws.max_row
        for k in range(1, 9): ws.cell(n, k).font = dotum if k in (3, 6, 7) else arial
        g = ws.cell(n, 7); g.alignment = left; g.border = line; g.number_format = '#,##0_);[Red]\\(#,##0\\)'
    for k, lo, hi, w in (('A', 1, 4, 21.140625), ('E', 5, 5, 14), ('F', 6, 6, 84.42578125), ('G', 7, 7, 44.7109375), ('H', 8, 8, 21.140625)):
        ws.column_dimensions[k] = ColumnDimension(ws, index=k, min=lo, max=hi, width=w, customWidth=True)
    ws.row_dimensions[1].height = 21
    ws.sheet_format.defaultRowHeight = 12.75
    ws.page_setup.orientation = 'portrait'
    ws.page_margins.left = ws.page_margins.right = 0.75; ws.page_margins.top = ws.page_margins.bottom = 1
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
    """주문번호로 짝지음.
    - 합포장(그 주문의 송장번호가 한 가지): 일련번호 줄마다 같은 송장번호를 적음. 같은 일련번호가 여러 줄이면 여러 줄 그대로 (대표 결정 12/29)
    - pairs에 송장에 찍은 이름도 있으면 [(주문번호, 일련번호, 이름)] 이름으로 짝지음 (여러 상품 주문도 정확함)
    - 송장번호가 여러 가지인데 이름이 없거나 서로 다르면 두 목록에 적힌 순서대로 (multi로 표시). 개수가 다르면 추측하지 않고 통째로 빼고 알려 줌
    -> {lines: [{serial, track, no, name, multi, shared}], skipped, warns, errors}"""
    T, P = OrderedDict(), OrderedDict()
    for no, t, name in track: T.setdefault(no, []).append((t, name))
    names = OrderedDict()
    for no, s, *n in pairs: P.setdefault(no, []).append(s); names.setdefault(no, []).append(n[0] if n else None)
    own, box = {}, {}
    for no, s, *_ in pairs: own.setdefault(s, set()).add(no)
    for no, t, _ in track: box.setdefault(t, set()).add(no)
    errors = [f'주문일련번호 {s}가 서로 다른 주문 {len(v)}건에 있음' for s, v in own.items() if len(v) > 1]
    warns = [f'송장번호 {t}가 서로 다른 주문 {len(v)}건에 있음: {", ".join(sorted(v))}' for t, v in box.items() if len(v) > 1]
    warns += [f'{no}: 같은 일련번호가 여러 줄이라 {len(v)}줄 그대로 적음' for no, v in P.items() if len(set(v)) < len(v)]
    skipped = []
    for no in OrderedDict.fromkeys(list(P) + list(T)):
        a, b, kinds = len(P.get(no, [])), len(T.get(no, [])), len({t for t, _ in T.get(no, [])})
        if not b: skipped.append(f'{no}: 송장번호가 없음')
        elif not a: skipped.append(f'{no}: 주문일련번호를 찾지 못함')
        elif kinds > 1 and a != b: skipped.append(f'{no}: 일련번호 {a}개, 송장번호 {b}개로 개수가 다름')
    byname = {no for no, v in names.items() if None not in v and sorted(v) == sorted(n for _, n in T.get(no, []))}
    left = {no: list(T[no]) for no in byname}
    lines, at = [], Counter()
    for no, s, *n in pairs:
        ts = T.get(no, []); one = len({t for t, _ in ts}) == 1
        if not ts or (not one and len(P[no]) != len(ts)): continue
        if no in byname: t, name = left[no].pop(next(i for i, x in enumerate(left[no]) if x[1] == n[0]))
        else: t, name = ts[at[no]] if len(ts) == len(P[no]) else (ts[0][0], ', '.join(n for _, n in ts)); at[no] += 1
        lines.append({'serial': s, 'track': t, 'no': no, 'name': name, 'multi': len(P[no]) > 1 and not one and no not in byname, 'shared': len(P[no]) > 1 and one})
    return {'lines': lines, 'skipped': skipped, 'warns': warns, 'errors': errors}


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
        if kind(a[2]) == 'orders':                         # 주문일련번호 칸이 있는 주문내역 엑셀
            o = read_orders(a[2]); pairs, e2 = [(r['no'], r['serial'], r['name']) for r in o['rows']], o['errors']
            if not all(p[1] for p in pairs): sys.exit('!! 이 주문내역에는 주문일련번호 칸이 없음')
        else:
            with open(a[2], encoding='utf-8-sig') as f: pairs, e2 = read_pairs(f.read())
        m = match(track, pairs)
        for x in m['lines']: print(x['serial'], x['track'], x['name'], '(여러 개 주문: 순서로 짝지음)' if x['multi'] else '(합포장: 같은 송장번호)' if x['shared'] else '')
        for s in m['skipped']: print('!! 뺀 주문', s)
        for s in m['warns']: print('!! 확인', s)
        if e1 + e2 + m['errors']: sys.exit('!! 만들지 않음\n' + '\n'.join(e1 + e2 + m['errors']))
        with open(a[3], 'w', encoding='ascii', newline='') as f: f.write(upload_text(m['lines']))
        print(f"저장: {len(m['lines'])}줄, 뺀 주문 {len(m['skipped'])}건")


if __name__ == '__main__': main(sys.argv[1:])
