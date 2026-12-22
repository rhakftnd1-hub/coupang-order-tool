"""쿠팡 발주 원본(xlsx) -> 상품이름 자동 분리 + 피벗테이블 2개(옷 / 나염) 파일 생성
사용: python3 build.py 결과.xlsx 발주일(1208) 입고예정일("12/14(월)") 원본.xlsx [추가발주.xlsx ...]"""
import sys, os, re, zipfile, shutil, tempfile
from collections import OrderedDict, defaultdict
from xml.sax.saxutils import escape
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from parse import parse
from weights import weight_of
from order import capacity, truck_capacity, plan_center, MAX_BOX, display_name, fill_color, barcode_name

# 사용: python3 build.py 결과.xlsx 발주일 입고예정일 원본1.xlsx [원본2.xlsx ...]  (추가발주 파일은 뒤에 계속)
args = sys.argv[1:]
MOVES = None
if '--moves' in args:                      # --moves 조정.json : 박스 수동 조정
    k = args.index('--moves'); MOVES = args[k + 1]; del args[k:k + 2]
EDIT = None
if '--edit' in args:                       # --edit 고친파일.xlsx : 원본데이터 '박스' 칸을 고친 파일로 다시 만들기
    k = args.index('--edit'); EDIT = args[k + 1]; del args[k:k + 2]
STOCK = None
if '--stock' in args:                      # --stock 재고.xlsx : 재고 대조 (점검 시트 4번, 표시만. 대표 12/22)
    k = args.index('--stock'); STOCK = args[k + 1]; del args[k:k + 2]
SPLIT = '--split' in args          # --split : 입고일마다 파일을 따로 만들기 (기본은 한 파일에 입고일별 블록)
if SPLIT: args.remove('--split')
out, ORDER_DATE, ARRIVE, srcs = args[0], args[1], args[2], args[3:]
def find_arrive_col(hdr):
    """'입고예정일' 칸 위치. '입고예정일자', '입고 예정일'처럼 이름이 조금 달라도 찾음. 없으면 None"""
    for i, h in enumerate(hdr):
        if str(h or '').replace(' ', '').startswith('입고예정'): return i
    return None
def norm_date(v):
    """날짜 -> 'YYYYMMDD'. 하이픈·점·슬래시가 섞인 글자, 엑셀 날짜, 엑셀 날짜 숫자(46000), 실수형(20261222.0) 모두"""
    import datetime as _dt
    if v in (None, ''): return ''
    if isinstance(v, (_dt.datetime, _dt.date)): return v.strftime('%Y%m%d')
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        n = int(v)
        if 19000101 <= n <= 29991231: return str(n)
        if 20000 < n < 80000: return (_dt.date(1899, 12, 30) + _dt.timedelta(days=n)).strftime('%Y%m%d')   # 엑셀 날짜 숫자
        return str(v).strip()
    t = str(v).strip()
    if t.endswith('.0') and t[:-2].isdigit(): t = t[:-2]
    m = re.match(r'^(\d{4})[-./ ]?(\d{1,2})[-./ ]?(\d{1,2})', t)
    if m: return f'{int(m.group(1)):04d}{int(m.group(2)):02d}{int(m.group(3)):02d}'
    return t
def to_qty(v, where):
    """수량: 10, '10', '1,000', 10.0 -> 정수. 소수(10.5)면 멈춤"""
    if v in (None, ''): return 0
    f = float(str(v).replace(',', '').strip())
    if abs(f - round(f)) > 1e-9: raise SystemExit(f'수량이 정수가 아님: {where} -> {v}')
    return int(round(f))
# 입고예정일이 여러 개면 날짜별로 나눠서 파일을 따로 만듦 (같은 센터라도 입고일이 다르면 쉽먼트가 달라서)
def _arrive_of(r, ia): return norm_date(r[ia]) if ia is not None else ''
if SPLIT and not EDIT and not os.environ.get('BUILD_CHILD'):
    _dates = OrderedDict()
    for _s in srcs:
        _ws = openpyxl.load_workbook(_s)['상품목록']
        _it = _ws.iter_rows(values_only=True)
        _h = [str(h).strip() if h is not None else '' for h in next(_it)]
        _ia = find_arrive_col(_h)
        for _r in _it:
            if _r[_h.index('상품이름')] not in (None, ''): _dates[_arrive_of(_r, _ia)] = 1
    if len(_dates) > 1:
        import subprocess
        base = out[:-5] if out.endswith('.xlsx') else out
        print(f"입고예정일이 {len(_dates)}개라 날짜별로 나눠 만듭니다: " + ', '.join(_dates))
        for _d in sorted(_dates):
            _tmp = tempfile.mkdtemp(); _files = []
            for _k, _s in enumerate(srcs):
                _wb = openpyxl.load_workbook(_s); _ws = _wb['상품목록']
                _h = [str(c.value).strip() if c.value is not None else '' for c in _ws[1]]
                _ia = find_arrive_col(_h); _ia = None if _ia is None else _ia + 1
                for _i in range(_ws.max_row, 1, -1):
                    _v = _ws.cell(_i, _ia).value if _ia else None
                    if norm_date(_v) != _d: _ws.delete_rows(_i)
                _f = os.path.join(_tmp, f'src{_k}.xlsx'); _wb.save(_f); _files.append(_f)
            _lab = f'{_d[4:6]}/{_d[6:8]}' if len(_d) == 8 and _d.isdigit() else (_d or ARRIVE)
            _suf = (_d[4:] if len(_d) == 8 and _d.isdigit() else 'x')
            _cmd = [sys.executable, os.path.abspath(__file__), f'{base}_입고{_suf}.xlsx', ORDER_DATE, _lab] + _files + (['--moves', MOVES] if MOVES else []) + (['--stock', STOCK] if STOCK else [])
            print(f'--- 입고 {_lab} ---'); sys.stdout.flush()
            _rc = subprocess.run(_cmd, env=dict(os.environ, BUILD_CHILD='1')).returncode
            shutil.rmtree(_tmp, ignore_errors=True)          # 임시 폴더 지우기
            if _rc: raise SystemExit(f'입고 {_lab} 만들기 실패')
        raise SystemExit(0)
REG_MODE = ORDER_DATE in ('등록일', 'reg')     # 블록 앞 날짜 = 발주등록일 (여러 개면 가장 빠른 날, 사용자 12/18)
row_reg = {}
if ORDER_DATE in ('auto', '오늘'):                  # 발주일을 안 정하면 받은 날(오늘) MMDD
    import datetime; ORDER_DATE = datetime.date.today().strftime('%m%d')
HEAD = ['발주번호','물류센터','상품번호','상품바코드','상품이름','발주수량','원단','나염','옷','사이즈','색상','확인필요']
rows, hidden, seen = [], [], set()
row_date = {}                               # id(row) -> 입고예정일 (예: 20261222)
box_spec = {}                               # --edit: id(row) -> [(박스번호, 장수)], 옮김 표시
moved_mark = set()
ship_mark = {}                              # --edit: id(row) -> '트럭' (원본데이터 '배송' 칸)
orig_qty = {}                               # (발주번호, 바코드) -> 원본 수량 (점검 시트 대조용)
def parse_box(v, qty, where):
    t = str(v).strip() if v is not None else ''
    if t == '': raise SystemExit(f'박스번호가 비어 있음: {where}')
    out_ = []
    for part in t.replace(' ', '').split(','):
        if ':' in part:
            b, q = part.split(':'); out_.append((int(float(b)), int(float(q))))
        else:
            out_.append((int(float(part)), None))
    if len(out_) == 1 and out_[0][1] is None: return [(out_[0][0], qty)]
    if any(q is None for _, q in out_): raise SystemExit(f'박스를 나눌 때는 "1:30,2:10"처럼 장수까지 적어야 함: {where} -> {t}')
    if sum(q for _, q in out_) != qty: raise SystemExit(f'나눈 장수 합이 발주수량({qty})과 다름: {where} -> {t}')
    return out_
if EDIT:
    wb_e = openpyxl.load_workbook(EDIT)
    ws_e = wb_e['원본데이터']
    it = ws_e.iter_rows(values_only=True)
    hdr = [str(h).strip() if h is not None else '' for h in next(it)]
    if '박스' not in hdr: raise SystemExit("원본데이터 시트에 '박스' 칸이 없음 (새 도구로 만든 파일이어야 함)")
    ib, im = hdr.index('박스'), (hdr.index('옮김') if '옮김' in hdr else None)
    ish = hdr.index('배송') if '배송' in hdr else None
    iad = find_arrive_col(hdr)
    irg = hdr.index('발주등록일시') if '발주등록일시' in hdr else None
    for n, r in enumerate(it, start=2):
        if r[4] in (None, ''): continue
        row = [str(r[i]) for i in range(5)] + [to_qty(r[5], f'원본데이터 {n}행')] + [('' if r[i] is None else str(r[i])) for i in range(6, 12)]
        rows.append(row)
        row_date[id(row)] = norm_date(r[iad]) if iad is not None and len(r) > iad else ''
        if irg is not None and len(r) > irg and norm_date(r[irg])[:8].isdigit(): row_reg[id(row)] = norm_date(r[irg])[:8]
        key = (row[0], row[3])
        if key in seen: raise SystemExit(f'중복 행: {key}')
        seen.add(key)
        box_spec[id(row)] = parse_box(r[ib], row[5], f'원본데이터 {n}행 {row[1]} {row[4]}')
        if im is not None and str(r[im] or '').strip().upper() in ('O', 'Y', '1', 'V'): moved_mark.add(id(row))
        if ish is not None and str(r[ish] or '').strip(): ship_mark[id(row)] = str(r[ish]).strip()   # '택배', '택배(꽉)', '택배(트럭기준)', '트럭'
    if '점검' in wb_e.sheetnames:            # 처음 만들 때 적어 둔 원본 수량과 대조 (수량을 실수로 고치지 않았는지)
        ws_c = wb_e['점검']; start = None
        for y, r in enumerate(ws_c.iter_rows(values_only=True), start=1):
            if r and r[0] == '발주번호' and len(r) > 3 and r[3] == '원본 수량': start = y; continue
            if start and r and r[0]: orig_qty[(str(r[0]), str(r[2]))] = to_qty(r[3], '점검 시트 원본 수량')
        cur = {(r[0], r[3]): r[5] for r in rows}
        bad = [k for k in set(orig_qty) | set(cur) if orig_qty.get(k) != cur.get(k)]
        if orig_qty and bad: raise SystemExit('원본 수량과 다른 줄이 있음 (수량은 고치면 안 됨): ' + ', '.join(f'{k}: 원본 {orig_qty.get(k)} / 지금 {cur.get(k)}' for k in bad))
    if 'hiddenSheet' in wb_e.sheetnames:
        hidden = [r[0] for r in wb_e['hiddenSheet'].iter_rows(values_only=True)]
for src in ([] if EDIT else srcs):
    wb_in = openpyxl.load_workbook(src)
    if '상품목록' not in wb_in.sheetnames: raise SystemExit(f"쿠팡 발주 파일이 아닌 것 같습니다: '상품목록' 시트가 없음 ({os.path.basename(src)})")
    ws_in = wb_in['상품목록']
    if not hidden and 'hiddenSheet' in wb_in.sheetnames:
        hidden = [r[0] for r in wb_in['hiddenSheet'].iter_rows(values_only=True)]
    it = ws_in.iter_rows(values_only=True)
    hdr = [str(h).strip() if h is not None else '' for h in next(it)]
    ia_ = find_arrive_col(hdr)
    if ia_ is None: print(f"경고: 입고예정일 칸이 없음 -> 모든 줄을 같은 입고일로 봄 ({os.path.basename(src)})")
    _miss = [h for h in HEAD[:6] if h not in hdr]
    if _miss: raise SystemExit(f"쿠팡 발주 파일이 아닌 것 같습니다: 머리글에 {', '.join(_miss)} 칸이 없음 ({os.path.basename(src)})")
    ix = {h: hdr.index(h) for h in HEAD[:6]}           # 열 위치는 머리글 이름으로 찾음 (쿠팡 양식이 달라도 됨)
    for r in it:
        name = r[ix['상품이름']]
        if name in (None, ''): continue
        key = (str(r[ix['발주번호']]), str(r[ix['상품바코드']]))
        if key in seen: raise SystemExit(f'중복 행: {key} — 같은 발주가 두 파일에 있음')
        seen.add(key)
        qty = to_qty(r[ix['발주수량']], f'{os.path.basename(src)} {key}')
        rows.append([str(r[ix[h]]) for h in HEAD[:5]] + [qty] + list(parse(str(name))))
        row_date[id(rows[-1])] = norm_date(r[ia_]) if ia_ is not None else ''
        if '발주등록일시' in hdr:
            _d = norm_date(r[hdr.index('발주등록일시')])[:8]
            if _d.isdigit() and len(_d) == 8: row_reg[id(rows[-1])] = _d      # YYYYMMDD로 두고, 정렬 뒤 MMDD만 씀 (연도 경계)
        orig_qty[key] = qty
def arr_label(d): return f'{d[4:6]}/{d[6:8]}' if len(d) == 8 and d.isdigit() else ARRIVE
DATES = list(OrderedDict.fromkeys(row_date[id(r)] for r in rows))
# 입고예정일이 2개 이상이면 날짜 칸을 날짜마다 다른 색으로 (사용자 12/18). 상품 칸 색과 겹치지 않는 색, 빠른 날짜부터
DATE_COLORS = ['FFD1D1', 'CCF2F2', 'E8DCF7', 'F0E2D0', 'E3F4C8', 'FFE0EF', 'E7E7E7', 'FFE3C2', 'D3E4FF', 'D5F2E3', 'F6F0B8', 'F2D9E6']   # 연한 색 (사용자 12/18), 상품 칸 색과 같은 색은 쓰지 않음
DATE_FILL = {d: PatternFill('solid', fgColor=DATE_COLORS[k % len(DATE_COLORS)])
             for k, d in enumerate(sorted(DATES))} if len(DATES) > 1 else {}
def paint_date(c, d):
    """날짜 칸 색칠 (입고일이 여러 개일 때만). 색 위에서 잘 보이게 글자는 검정 굵게"""
    if d in DATE_FILL:
        c.fill = DATE_FILL[d]; c.font = Font(name=c.font.name, size=c.font.sz, bold=True, color='000000')
    return c
ARRIVE_ALL = ', '.join(arr_label(d) for d in DATES) if len(DATES) > 1 else ARRIVE
ckey = lambda r: (r[1], row_date[id(r)])     # 같은 센터라도 입고일이 다르면 다른 쉽먼트
# 블록 순서: 파일 순서대로 (추가발주 파일은 기존 블록 뒤에 붙음), 파일 안에서는 쿠팡 원본 순서

if not orig_qty: orig_qty = {(r[0], r[3]): r[5] for r in rows}

# ---------- 정렬 규칙 ----------
SIZE_ORDER = ['XS','S','M','L','XL','2XL','3XL','4XL','5XL']
def size_key(s): return (0, SIZE_ORDER.index(s)) if s in SIZE_ORDER else (1, s)
# 피벗 색상 순서: 재고 파일(완성품입출고현황) 칼라 순서 (사용자 12/22). 3M·3H·기모M·기모H만 맞춤, 나머지 품목은 상관없음
# 피벗은 표 하나에 색상 순서가 하나라 두 줄을 합친 순서를 씀. 파스텔블루는 블루 자리 (사용자 12/22)
COLOR_BY_FAB = {
    '3M': ['블랙','아이보리','네이비','모카','피치핑크','코발트블루','레드','그레이','퍼플'],
    '기모M': ['블랙','아이보리','네이비','블루','파스텔블루','카키','다크그레이','레드','그레이','베이지','퍼플'],
    '반팔': ['블랙','화이트','네이비','블루','파스텔블루','카키','다크그레이','레드','그레이','베이지','핑크'],   # 재고 파일 반팔티 (사용자 12/22: 쿠팡엔 파스텔블루로 옴)
}
COLOR_BY_FAB['3H'], COLOR_BY_FAB['기모H'] = COLOR_BY_FAB['3M'], COLOR_BY_FAB['기모M']
COLOR_SEQ = ['블랙','아이보리','화이트','네이비','모카','피치핑크','코발트블루','블루','파스텔블루','카키','다크그레이','레드','그레이','베이지','핑크','퍼플']
assert all([COLOR_SEQ.index(c) for c in l] == sorted(COLOR_SEQ.index(c) for c in l) for l in COLOR_BY_FAB.values())
def color_key(c): return (0, COLOR_SEQ.index(c)) if c in COLOR_SEQ else (1, c)
for r in rows:     # 순서가 정해지지 않은 새 색은 물어보고 정하기 (사용자 12/22)
    if r[6] in COLOR_BY_FAB and r[10] and r[10] not in COLOR_BY_FAB[r[6]]:
        r[11] = (r[11] + ', ' if r[11] else '') + f"색상 순서 미정: '{r[10]}'은 재고 파일 {r[6]} 칼라에 없음"
def plain_key(v): return (1, v) if v.startswith('(') else (0, v)
FAB_FIRST = ['반팔', '3M', '3H', '기모M', '기모H']      # 원단 순서 (사용자 12/22). 나머지는 뒤에 가나다순
def fab_key(f): return (0, FAB_FIRST.index(f)) if f in FAB_FIRST else (1, plain_key(f))
ORDER = {1: plain_key, 6: fab_key, 7: plain_key, 8: plain_key, 9: size_key, 10: color_key}
AXIS = [1, 6, 7, 8, 9, 10]          # 공유항목으로 둘 필드(피벗에 쓰는 필드)
# 발주 안 들어온 색도 '옷' 피벗에 빈칸 줄로 보이게 (사용자 12/22): 반팔·3M·3H·기모M·기모H, 센터마다.
# 빈 줄(발주수량 없음)은 숨긴 '피벗데이터' 시트에만 넣고 '옷' 피벗만 그 시트를 씀. 원본데이터·나염 피벗은 그대로
SHOW_COLORS = {f: ['파스텔블루' if c == '블루' else c for c in l if c != '파스텔블루'] for f, l in COLOR_BY_FAB.items()}   # 기모는 쿠팡 이름(파스텔블루)으로 보임
FILL_ROWS = []
for _ctr, _fab, _gar in OrderedDict.fromkeys((r[1], r[6], r[8]) for r in rows if r[6] in SHOW_COLORS):
    _grp = [r for r in rows if (r[1], r[6], r[8]) == (_ctr, _fab, _gar)]
    _have = {r[10] for r in _grp}
    if '블루' in _have: _have.add('파스텔블루')
    for _c in SHOW_COLORS[_fab]:
        if _c not in _have: FILL_ROWS.append(['', _ctr, '', '', '', None, _fab, _grp[0][7], _gar, _grp[0][9], _c, ''])
PROWS = rows + FILL_ROWS
shared = {f: sorted({r[f] for r in PROWS}, key=ORDER[f]) for f in AXIS}
idx = {f: {v: i for i, v in enumerate(shared[f])} for f in AXIS}

# ---------- 시트 작성 ----------
F = '맑은 고딕'
font, bold = Font(name=F, size=10), Font(name=F, size=10, bold=True)
thin = Side(style='thin', color='BFBFBF'); thin_k = Side(style='thin')
hdr_fill = PatternFill('solid', fgColor='DDEBF7'); auto_fill = PatternFill('solid', fgColor='FFF2CC')
wb = openpyxl.Workbook(); wb.remove(wb.active)
ws_o, ws_n, ws_po, ws_d = wb.create_sheet('옷'), wb.create_sheet('나염'), wb.create_sheet('상품목록'), wb.create_sheet('원본데이터')
ws_bc = wb.create_sheet('바코드', 3)

ws_d.append(HEAD + ['박스', '옮김'])
for r in rows: ws_d.append(r)
for c in ws_d[1]:
    c.font = bold; c.alignment = Alignment(horizontal='center')
    c.fill = auto_fill if c.column >= 7 else hdr_fill
for row in ws_d.iter_rows(min_row=2):
    for c in row:
        c.font = font
        if c.column == 12 and c.value: c.font = Font(name=F, size=10, color='C00000', bold=True)
for col, w in zip('ABCDEFGHIJKLMNO', [11,11,11,16,44,9,10,16,9,8,11,28,9,7,7]):
    ws_d.column_dimensions[col].width = w
ws_d.freeze_panes = 'A2'; ws_d.auto_filter.ref = f'A1:P{len(rows)+1}'
# hiddenSheet(쿠팡 원본의 숨김 시트)는 결과 파일에 복사하지 않음 (사용자 지시 12/18)

def cellfmt(c, b=False, fill=None, num=False):
    c.font = bold if b else font
    if fill: c.fill = fill
    if num: c.number_format = '#,##0'

total = sum(r[5] for r in rows)
# --- 피벗1 '옷': 행=원단>옷>색상, 열=사이즈, 필터=물류센터
tree = OrderedDict()
for fab in shared[6]:
    g = OrderedDict()
    for gar in shared[8]:
        cols = [c for c in shared[10] if any(r[6]==fab and r[8]==gar and r[10]==c for r in PROWS)]
        if cols: g[gar] = cols
    if g: tree[fab] = g
sizes = shared[9]
def s(fn): return sum(r[5] for r in rows if fn(r))
ws_o['A1'], ws_o['B1'] = '물류센터', '(모두)'
ws_o['A3'], ws_o['B3'] = '합계 : 발주수량', '열 레이블'
ws_o['A4'] = '행 레이블'
for j, sz in enumerate(sizes): ws_o.cell(4, 2+j, sz)
ws_o.cell(4, 2+len(sizes), '총합계')
row_items, r_ = [], 5
def put_vals(rr, fn, b=False, fill=None):
    for j, sz in enumerate(sizes):
        v = s(lambda x: fn(x) and x[9]==sz); c = ws_o.cell(rr, 2+j, v or None); cellfmt(c, b, fill, True)
    c = ws_o.cell(rr, 2+len(sizes), s(fn) or None); cellfmt(c, True, fill, True)
fab_fill = PatternFill('solid', fgColor='DDEBF7')
SUB_FILL = PatternFill('solid', fgColor='FFFFE699', bgColor='FFFFE699')  # 원단·나염 줄 노랑 (사용자 12/21: FFF2CC는 너무 연함)
gar_fill = PatternFill('solid', fgColor='F2F2F2')
for fab, g in tree.items():
    c = ws_o.cell(r_, 1, fab); cellfmt(c, True, SUB_FILL)
    for j in range(len(sizes)+1): ws_o.cell(r_, 2+j).fill = SUB_FILL
    row_items.append(f'<i><x v="{idx[6][fab]}"/></i>'); r_ += 1
    for gar, cols in g.items():
        c = ws_o.cell(r_, 1, gar); cellfmt(c, True, gar_fill); c.alignment = Alignment(indent=1)
        put_vals(r_, lambda x, fab=fab, gar=gar: x[6]==fab and x[8]==gar, True, gar_fill)
        row_items.append(f'<i r="1"><x v="{idx[8][gar]}"/></i>'); r_ += 1
        for col in cols:
            c = ws_o.cell(r_, 1, col); cellfmt(c); c.alignment = Alignment(indent=2)
            put_vals(r_, lambda x, fab=fab, gar=gar, col=col: x[6]==fab and x[8]==gar and x[10]==col)
            row_items.append(f'<i r="2"><x v="{idx[10][col]}"/></i>'); r_ += 1
ws_o.cell(r_, 1, '총합계'); put_vals(r_, lambda x: True, True, fab_fill); cellfmt(ws_o.cell(r_,1), True, fab_fill)
TOT_O = f"'옷'!{openpyxl.utils.get_column_letter(2+len(sizes))}{r_}"
row_items.append('<i t="grand"><x/></i>')
last1 = openpyxl.utils.get_column_letter(2+len(sizes))
ref1 = f'A3:{last1}{r_}'
for rr in (3, 4):
    for j in range(len(sizes)+2): cellfmt(ws_o.cell(rr, 1+j), True, fab_fill)
cellfmt(ws_o['A1'], True); cellfmt(ws_o['B1'])
ws_o.column_dimensions['A'].width = 18
for j in range(len(sizes)+1): ws_o.column_dimensions[openpyxl.utils.get_column_letter(2+j)].width = 8
ws_o.freeze_panes = 'B5'

# --- 피벗2 '나염': 행=나염>색상, 필터=물류센터
ws_n['A1'], ws_n['B1'] = '물류센터', '(모두)'
ws_n['A3'], ws_n['B3'] = '행 레이블', '합계 : 발주수량'
cellfmt(ws_n['A1'], True); cellfmt(ws_n['B1'])
for c in (ws_n['A3'], ws_n['B3']): cellfmt(c, True, fab_fill)
row_items2, r_ = [], 4
for pr in shared[7]:
    cols = [c for c in shared[10] if any(x[7]==pr and x[10]==c for x in rows)]
    if not cols: continue
    cellfmt(ws_n.cell(r_, 1, pr), True, SUB_FILL); ws_n.cell(r_, 2).fill = SUB_FILL
    row_items2.append(f'<i><x v="{idx[7][pr]}"/></i>'); r_ += 1
    for col in cols:
        c = ws_n.cell(r_, 1, col); cellfmt(c); c.alignment = Alignment(indent=1)
        cellfmt(ws_n.cell(r_, 2, s(lambda x: x[7]==pr and x[10]==col)), num=True)
        row_items2.append(f'<i r="1"><x v="{idx[10][col]}"/></i>'); r_ += 1
cellfmt(ws_n.cell(r_, 1, '총합계'), True, fab_fill); cellfmt(ws_n.cell(r_, 2, total), True, fab_fill, True)
TOT_N = f"'나염'!B{r_}"
row_items2.append('<i t="grand"><x/></i>')
ref2 = f'A3:B{r_}'
# 피벗 칸마다 테두리 (사용자 12/18: 선이 없으니 잘 안 보임). 셀에 직접 + 피벗 서식(dxf)에도 넣어 엑셀이 새로고침해도 유지
_TB = Side(style='thin', color='FF000000'); GRID = Border(left=_TB, right=_TB, top=_TB, bottom=_TB)
for _ws, _ref in ((ws_o, ref1), (ws_n, ref2)):
    for _row in _ws[_ref]:
        for _c in _row: _c.border = GRID
    for _c in (_ws['A1'], _ws['B1']): _c.border = GRID
from openpyxl.styles.differential import DifferentialStyle
GRID_DXF = wb._differential_styles.add(DifferentialStyle(border=GRID))
# 엑셀은 열 때 피벗을 새로 고치며 칸 테두리를 지움 (사용자 12/18: 선이 또 안 나옴) -> 조건부 서식 테두리는 새로 고쳐도 남음
from openpyxl.formatting.rule import FormulaRule as _FR
for _ws, _ref in ((ws_o, ref1), (ws_n, ref2)):
    _ws.conditional_formatting.add(_ref, _FR(formula=['TRUE'], border=GRID))
    _ws.conditional_formatting.add('A1:B1', _FR(formula=['TRUE'], border=GRID))
# 위 두 방법(칸 테두리, 조건부 서식)도 엑셀이 열 때 피벗을 새로 고치면 사라짐 (사용자 12/21: 아직도 선이 없음)
# -> 피벗 스타일 자체를 테두리 있는 스타일로 만듦. 엑셀은 새로 고칠 때마다 스타일을 다시 입히므로 선이 남음
#    모양은 기존 PivotStyleLight16처럼 머리글·총합계는 연한 파랑, 중간 합계 줄은 굵게
from openpyxl.styles.table import TableStyle, TableStyleElement, TableStyleList
_IN = Border(left=_TB, right=_TB, top=_TB, bottom=_TB, vertical=_TB, horizontal=_TB)
_HEAD = PatternFill('solid', fgColor='FFDCE6F1', bgColor='FFDCE6F1')
def _dx(**kw): return wb._differential_styles.add(DifferentialStyle(**kw))
_els = [('wholeTable', _dx(border=_IN)),
        ('headerRow', _dx(font=Font(b=True), fill=_HEAD, border=_IN)),
        ('totalRow', _dx(font=Font(b=True), fill=_HEAD, border=_IN)),
        ('firstRowSubheading', _dx(font=Font(b=True), fill=SUB_FILL)),  # 옷: 원단 줄, 나염: 나염 종류 줄 (한 줄 전체)
        ('secondRowSubheading', _dx(font=Font(b=True))),
        ('firstSubtotalRow', _dx(font=Font(b=True))), ('secondSubtotalRow', _dx(font=Font(b=True))),
        ('pageFieldLabels', _dx(border=GRID)), ('pageFieldValues', _dx(border=GRID))]
PIVOT_STYLE = 'PivotGridLines'
wb._table_styles = TableStyleList(defaultTableStyle='TableStyleMedium9', defaultPivotStyle='PivotStyleLight16', tableStyle=[
    TableStyle(name=PIVOT_STYLE, table=False, pivot=True, tableStyleElement=[TableStyleElement(type=t, dxfId=d) for t, d in _els])])
ws_n.column_dimensions['A'].width = 22; ws_n.column_dimensions['B'].width = 16
ws_n.freeze_panes = 'A4'
# ---------- 발주서: 물류센터(발주번호)별 블록, 박스 적재량 기준으로 나누기 ----------
from collections import OrderedDict as OD
from openpyxl.styles import Border
PF, PB = Font(name='나눔고딕', size=12), Side(style='medium')
T_FONT = Font(name='맑은 고딕', size=11)
groups = OD()
# 같은 물류센터 + 같은 입고예정일이면 발주번호가 달라도 한 쉽먼트로 합침 (매뉴얼 12쪽, 사용자 지시 2026-12-08)
for r in rows: groups.setdefault(ckey(r), []).append(r)
ctr = Alignment(horizontal='center', vertical='center')
title_fill, head_fill = PatternFill('solid', fgColor='FFFFCC'), PatternFill('solid', fgColor='C0C0C0')
box_log = []
blocks = []
binfo = {}          # 블록 제목 -> (센터, 배송방식, 센터 안 박스 순번, 파레트-박스 표시)
cmode = OD()        # 센터 -> (배송방식, 파레트 수)
def add_blocks(center, tag, mode, boxes):
    """boxes: [[(row, qty, moved)]] -> blocks. 트럭은 파레트(9박스)마다 -1~-9, -2-1~-2-9 (마장1 방식, 사용자 지시 12/15)"""
    n = len(boxes)
    for k, box in enumerate(boxes):
        p_, j = k // MAX_BOX + 1, k % MAX_BOX + 1
        if mode == '트럭':
            title = tag + (f"-{j}" if p_ == 1 else f"-{p_}-{j}"); lab = f"{p_}-{j}"
        else:
            title = tag + (f"-{k+1}" if n > 1 else ''); lab = None
        blocks.append((title, box)); binfo[title] = (center, mode, k + 1, lab)
def _tag_of(center, items):
    pos = list(OD.fromkeys(r[0] for r in items))           # 발주번호 (들어온 순서)
    _od = ORDER_DATE
    if REG_MODE:
        _regs = sorted(row_reg[id(r)] for r in items if id(r) in row_reg)    # YYYYMMDD로 정렬 (12월 -> 1월 연도 경계)
        if not _regs: raise SystemExit(f'발주등록일시가 없음: {center}')
        _od = _regs[0][4:8]
    return f"{_od}_{center[0]}_" + '_'.join(p[-4:] for p in pos)
_tags = {c: _tag_of(c, it_) for c, it_ in groups.items()}
_dup = {t for t in _tags.values() if list(_tags.values()).count(t) > 1}
for c in _tags:                                # 같은 센터·다른 입고일인데 발주번호 끝 4자리가 겹치면 제목 뒤에 _입고MMDD
    if _tags[c] in _dup: _tags[c] += f"_입고{c[1][4:8] if len(c[1]) == 8 else c[1]}"
for center, items in groups.items():          # center = (센터, 입고일)
    tag = _tags[center]
    if EDIT:                                   # 사용자가 고친 '박스' 칸대로 (박스 안은 발주 순서, 옮김 O 줄은 맨 아래)
        bx = OD()
        for r in items:
            for b, q in box_spec[id(r)]: bx.setdefault(b, []).append((r, q, id(r) in moved_mark))
        _ms = [ship_mark.get(id(r)) for r in items if ship_mark.get(id(r))]
        mode = '트럭' if '트럭' in _ms else (_ms[0] if _ms else '택배')      # 세부 배송모드('택배(꽉)' 등) 유지
        cmode[center] = (mode, 0)
        boxes = [[x for x in bx[b] if not x[2]] + [x for x in bx[b] if x[2]] for b in sorted(bx)]   # 옮긴 줄은 맨 아래
        cmode[center] = (mode, -(-len(boxes) // MAX_BOX) if mode == '트럭' else 0)
        add_blocks(center, tag, '트럭' if mode == '트럭' else '택배', boxes)
        continue
    plan = plan_center(items, lambda r: capacity(r[6], r[8], r[9], r[4]), lambda r: truck_capacity(r[6], r[8], r[9], r[4]),
                       lambda r: capacity(r[6], r[8], r[9], r[4], tight=True))
    boxes = plan['boxes']                       # [[(row, qty, moved)]]; moved = 옮긴 줄 (하늘색)
    cmode[center] = (plan['mode'], plan['pallets'])
    add_blocks(center, tag, '트럭' if plan['mode'] == '트럭' else '택배', boxes)
    for msg in plan['log']: print(f"  {center[0]} {arr_label(center[1])}: {msg}")

# 택배 입고 한도 (협력사 매뉴얼 9쪽): 입고예정일 기준 한 물류센터 최대 9박스. 발주번호가 달라도 센터 합계로 셈. 트럭은 파레트당 9박스
cnt = OD()
for title, _ in blocks:
    center = binfo[title][0]
    cnt[center] = cnt.get(center, 0) + 1
over = {c[0] + ' ' + arr_label(c[1]): n for c, n in cnt.items() if cmode[c][0] != '트럭' and n > MAX_BOX}
if over:   # 파일은 만들고 점검 시트에 빨간색으로 표시 (박스번호를 고쳐서 다시 만들 수 있게)
    print('!! 택배 9박스 초과 (회송 위험): ' + ', '.join(f'{c} {n}박스' for c, n in over.items()))
print('센터별 박스 수 (입고 ' + ARRIVE_ALL + '): ' + ', '.join(f'{c[0]}' + (f' {arr_label(c[1])}' if len(DATES) > 1 else '') + f' {n}' + (f'(트럭 {cmode[c][1]}파레트)' if cmode[c][0] == '트럭' else '') for c, n in cnt.items()))

# 수동 조정 (사용자 지시): 조정.json = [{"from": 블록제목, "to": 블록제목, "barcode": 상품바코드, "qty": 장수}]
MOVED_FILL = PatternFill('solid', fgColor='BDD7EE')   # 하늘색: 옮긴 줄의 발주번호 칸
if MOVES:
    import json
    bt = {t: b for t, b in blocks}
    for m in json.load(open(MOVES, encoding='utf8')):
        if m.get('from') not in bt or m.get('to') not in bt: raise SystemExit(f"없는 블록 이름: {m}")
        src, dst = bt[m['from']], bt[m['to']]
        mq = to_qty(m.get('qty'), f'조정 {m}')
        if mq <= 0: raise SystemExit(f"옮길 수량은 1장 이상이어야 함: {m}")
        hit = [i for i, (r, q, f) in enumerate(src) if r[3] == str(m['barcode']) and ('po' not in m or r[0] == str(m['po']))]
        if not hit: raise SystemExit(f"그 블록에 해당 바코드가 없음: {m}")
        if len(hit) > 1: raise SystemExit(f"같은 바코드가 여러 발주번호에 있음 -> \"po\": 발주번호를 같이 적어 주세요: {m}")
        i = hit[0]; r, q, f = src[i]
        if mq > q: raise SystemExit(f"옮길 수량이 많음: {m}")
        if mq == q: src.pop(i)
        else: src[i] = (r, q - mq, f)
        dst.append((r, mq, True))
        if not src: raise SystemExit(f"옮긴 뒤 빈 블록이 생김 (블록 수를 줄이려면 원본데이터 '박스' 칸을 고쳐 --edit 로): {m['from']}")
cap = lambda r: capacity(r[6], r[8], r[9], r[4])
cap_t = lambda r: capacity(r[6], r[8], r[9], r[4], tight=True)    # 택배(꽉): 26kg까지
tcap = lambda r: truck_capacity(r[6], r[8], r[9], r[4])
for title, box in blocks:
    _md = cmode[binfo[title][0]][0]
    cf = tcap if (binfo[title][1] == '트럭' or _md == '택배(트럭기준)') else (cap_t if _md == '택배(꽉)' else cap)   # 9박스 이하로 들어가면 트럭 기준표로 담아 택배 (사용자 12/18)       # 트럭은 26kg 대신 '박스에 다 들어가는지' 기준표
    box_log.append((title, sum(q for _, q, _ in box), sum(q / cf(r) for r, q, _ in box)))

# ---------- 원본데이터 '박스'·'옮김' 칸: 여기 숫자를 고쳐서 --edit 로 다시 만들 수 있음 ----------
where_box = defaultdict(list); where_mv = set()
for title, box in blocks:
    bno = binfo[title][2]                 # 센터 안 박스 순번 (트럭이면 10번 = 2-1)
    for r, q, moved in box:
        where_box[id(r)].append((bno, q))
        if moved: where_mv.add(id(r))
edit_fill = PatternFill('solid', fgColor='FCE4D6')
for i, r in enumerate(rows, start=2):
    wb_ = where_box[id(r)]
    v = wb_[0][0] if len(wb_) == 1 else ','.join(f'{b}:{q}' for b, q in wb_)
    for col, val in ((13, v), (14, 'O' if id(r) in where_mv else None), (15, cmode[ckey(r)][0])):
        c = ws_d.cell(i, col, val); c.font = Font(name=F, size=10, bold=True); c.fill = edit_fill
        c.alignment = Alignment(horizontal='center')
ws_d.cell(1, 15, '배송')
for i, r in enumerate(rows, start=2):
    c = ws_d.cell(i, 16, row_date[id(r)]); c.font = font; paint_date(c, row_date[id(r)])
c = ws_d.cell(1, 16, '입고예정일'); c.font = bold; c.fill = hdr_fill; c.alignment = Alignment(horizontal='center')
ws_d.column_dimensions['P'].width = 11
for i, r in enumerate(rows, start=2):
    c = ws_d.cell(i, 17, row_reg.get(id(r), '')); c.font = font
c = ws_d.cell(1, 17, '발주등록일시'); c.font = bold; c.fill = hdr_fill; c.alignment = Alignment(horizontal='center')
ws_d.column_dimensions['Q'].width = 12
ws_d.column_dimensions['O'].width = 14
for col in (13, 14, 15):
    c = ws_d.cell(1, col); c.fill = PatternFill('solid', fgColor='F8CBAD'); c.font = bold; c.alignment = Alignment(horizontal='center')

# ---------- 점검 시트: 합계 대조 + 박스 점검 + 줄별 대조 ----------
from openpyxl.formatting.rule import FormulaRule
CACHE = defaultdict(dict)      # 시트 -> {칸: 값}. 수식 칸에 미리 계산값을 넣어 엑셀 없이 미리보기에서도 숫자가 보이게
ws_c = wb.create_sheet('점검', 4)
RED = PatternFill('solid', fgColor='FFC7CE'); RED_F = Font(name=F, size=10, color='9C0006', bold=True)
def hcell(y, x, v):
    c = ws_c.cell(y, x, v); c.font = bold; c.fill = hdr_fill; c.alignment = Alignment(horizontal='center'); return c
def vcell(y, x, v, fmt=None):
    c = ws_c.cell(y, x, v); c.font = font; c.alignment = Alignment(horizontal='center')
    if fmt: c.number_format = fmt
    return c
ws_c['A1'] = f'{ORDER_DATE} 발주서 점검 (입고 {ARRIVE_ALL})'; ws_c['A1'].font = Font(name=F, size=13, bold=True)
from version import rule_version
RULE_VER = rule_version()
ws_c['H1'] = f'규칙 버전 {RULE_VER}'; ws_c['H1'].font = Font(name=F, size=9, color='595959')
ws_c['A2'] = '빨간 칸이 있으면 확인하세요. 박스는 원본데이터 시트의 \'박스\' 칸을 고친 뒤 파일을 다시 올려주시면 새로 만들어요.'
ws_c['A2'].font = Font(name=F, size=9, color='595959')
# 판정 미리 계산 (블록별 -> 센터별 요약에 씀)
_blk = dict(blocks); bad_of = {}; kg_of = {}; unk_of = {}
for title, q, f in box_log:
    center = binfo[title][0]; md, pl = cmode[center]; truck = md == '트럭'
    _bx = _blk[title]
    kg_of[title] = sum(q_ * weight_of(r[6], r[8], r[9], r[4]) for r, q_, _m in _bx if weight_of(r[6], r[8], r[9], r[4]))
    unk_of[title] = sum(q_ for r, q_, _m in _bx if not weight_of(r[6], r[8], r[9], r[4]))
    _bad = []
    if f > 1 + 1e-9: _bad.append('적재율 초과')
    if not truck and cnt[center] > MAX_BOX: _bad.append('택배 9박스 초과')
    if truck and cnt[center] > MAX_BOX * pl: _bad.append('파레트 초과')
    if not truck and kg_of[title] > 26 + 1e-9: _bad.append('택배 26kg 초과')
    bad_of[title] = _bad
flags = [(r[4], r[11]) for r in rows if r[11]]
# 0) 요약 (센터·입고일별 한 줄, 경고는 센터 단위로 한 번만)
y = 4
for x, h in enumerate(['0. 요약 — 물류센터', '입고일', '장수', '박스 수', '파레트', '판정', '배송'], start=1): hcell(y, x, h)
OKF = PatternFill('solid', fgColor='E2EFDA'); OK_F = Font(name=F, size=10, color='375623', bold=True)
n_warn = 0
for c_ in cnt:
    y += 1; md, pl = cmode[c_]
    probs = list(OD.fromkeys(b for t in _blk if binfo[t][0] == c_ for b in bad_of[t]))
    n_warn += bool(probs)
    vcell(y, 1, c_[0]).alignment = Alignment(horizontal='left'); paint_date(vcell(y, 2, arr_label(c_[1])), c_[1])
    vcell(y, 3, sum(r[5] for r in groups[c_]), '#,##0'); vcell(y, 4, cnt[c_]); vcell(y, 5, pl or None)
    j = vcell(y, 6, ', '.join(probs) if probs else 'OK')
    j.fill, j.font = (RED, RED_F) if probs else (OKF, OK_F)
    vcell(y, 7, f'트럭 {pl}파레트' if md == '트럭' else md)
y += 1
vcell(y, 1, '합계').font = bold; vcell(y, 3, sum(r[5] for r in rows), '#,##0').font = bold
vcell(y, 4, len(blocks)).font = bold
j = vcell(y, 6, f'경고 {n_warn}곳' if n_warn else 'OK'); j.fill, j.font = (RED, RED_F) if n_warn else (OKF, OK_F)
j = vcell(y, 7, f'상품 확인필요 {len(flags)}건 (원본데이터 L칸)' if flags else '상품 확인필요 없음')
if flags: j.fill, j.font = RED, RED_F
# 1) 합계 대조
y += 2; hcell(y, 1, '1. 합계 대조'); hcell(y, 2, '장수'); hcell(y, 3, '원본과 차이')
ORIG_SUM = sum(orig_qty.values())
checks = [('쿠팡 원본', ORIG_SUM), ('옷 피벗 총합계', f'={TOT_O}'), ('나염 피벗 총합계', f'={TOT_N}'),
          ('상품목록 합계', "=SUMIFS('상품목록'!F:F,'상품목록'!A:A,\"?*\")"),
          ('바코드 합계', "=SUMIFS('바코드'!D:D,'바코드'!A:A,\"?*\")"),
          ('원본데이터 합계', f"=SUM('원본데이터'!F2:F{len(rows)+1})")]
_blk_sum = sum(q for _, b in blocks for _, q, _ in b)
_calc = [ORIG_SUM, total, total, _blk_sum, _blk_sum, total]          # 각 수식이 나와야 할 값 (데이터에서 직접 셈)
for k, (lab, v) in enumerate(checks):
    yy = y + 1 + k
    vcell(yy, 1, lab).alignment = Alignment(horizontal='left'); vcell(yy, 2, v, '#,##0')
    vcell(yy, 3, f'=B{yy}-$B${y+1}', '#,##0;-#,##0;"OK"')
    if k: CACHE['점검'][f'B{yy}'] = _calc[k]
    CACHE['점검'][f'C{yy}'] = _calc[k] - ORIG_SUM
ws_c.conditional_formatting.add(f'B{y+1}:C{y+len(checks)}', FormulaRule(formula=[f'$C{y+1}<>0'], fill=RED, font=RED_F))
# 2) 박스 점검
y = y + len(checks) + 2
for x, h in enumerate(['2. 박스 점검 (블록)', '센터', '장수', '적재율', '센터 박스 수', '판정', '배송', '예상 무게(kg)', '무게 모르는 장수'], start=1): hcell(y, x, h)
ws_c.cell(y + 1, 1, '택배 적재율 = 26kg·테이핑 장수 기준표, 트럭 적재율 = 박스에 다 들어가는 장수 기준표. 100% 넘으면 빨강. 택배는 센터·입고일당 9박스 넘으면 빨강').font = Font(name=F, size=9, color='595959')
y0 = y + 2
for k, (title, q, f) in enumerate(box_log):
    yy = y0 + k; center = binfo[title][0]; md, pl = cmode[center]
    vcell(yy, 1, title).alignment = Alignment(horizontal='left'); vcell(yy, 2, center[0]); vcell(yy, 3, q, '#,##0')
    vcell(yy, 4, round(f, 4), '0%'); vcell(yy, 5, cnt[center])
    truck = md == '트럭'
    _kn, _un, _bad = kg_of[title], unk_of[title], bad_of[title]
    vcell(yy, 6, ', '.join(_bad) if _bad else 'OK')
    vcell(yy, 7, f'트럭 {pl}파레트 ({binfo[title][3]})' if truck else md)
    vcell(yy, 8, round(_kn, 2), '0.00'); vcell(yy, 9, _un or None, '#,##0')
y1 = y0 + len(box_log) - 1
ws_c.conditional_formatting.add(f'D{y0}:D{y1}', FormulaRule(formula=[f'$D{y0}>1'], fill=RED, font=RED_F))
ws_c.conditional_formatting.add(f'E{y0}:E{y1}', FormulaRule(formula=[f'AND($E{y0}>{MAX_BOX},LEFT($G{y0},2)="택배")'], fill=RED, font=RED_F))
ws_c.conditional_formatting.add(f'H{y0}:H{y1}', FormulaRule(formula=[f'AND($H{y0}>26,LEFT($G{y0},2)="택배")'], fill=RED, font=RED_F))
ws_c.conditional_formatting.add(f'F{y0}:F{y1}', FormulaRule(formula=[f'$F{y0}<>"OK"'], fill=RED, font=RED_F))
# 3) 줄별 대조 (발주번호 + 바코드)
y = y1 + 2
for x, h in enumerate(['발주번호', '물류센터', '상품바코드', '원본 수량', '상품목록', '바코드 시트', '상품이름'], start=1): hcell(y, x, h)
ws_c.cell(y - 1, 1, '3. 줄별 대조 (원본 수량은 쿠팡 원본 값)').font = bold
name_of = {(r[0], r[3]): (r[1], r[4]) for r in rows}
_line = defaultdict(int)
for _, b in blocks:
    for r, q, _m in b: _line[(r[0], r[3])] += q
for k, key in enumerate(orig_qty):
    yy = y + 1 + k; po, bc = key
    vcell(yy, 1, po); vcell(yy, 2, name_of.get(key, ('', ''))[0]); vcell(yy, 3, bc); vcell(yy, 4, orig_qty[key], '#,##0')
    vcell(yy, 5, f"=SUMIFS('상품목록'!F:F,'상품목록'!A:A,A{yy},'상품목록'!D:D,C{yy})", '#,##0')
    vcell(yy, 6, f"=SUMIFS('바코드'!D:D,'바코드'!A:A,A{yy},'바코드'!C:C,C{yy})", '#,##0')
    CACHE['점검'][f'E{yy}'] = CACHE['점검'][f'F{yy}'] = _line[key]
    vcell(yy, 7, name_of.get(key, ('', ''))[1]).alignment = Alignment(horizontal='left')
y2 = y + len(orig_qty)
ws_c.conditional_formatting.add(f'D{y+1}:F{y2}', FormulaRule(formula=[f'OR($E{y+1}<>$D{y+1},$F{y+1}<>$D{y+1})'], fill=RED, font=RED_F))
# 4) 재고 대조 (표시만, 대표 12/22)
if STOCK:
    import stock as _stock
    _pos = {}
    _sc = _stock.compare([(r[6] or '', r[7] or '', str(r[9] or '').upper(), r[10] or '', r[5]) for r in rows], _stock.read_stock(STOCK, _pos))
    y = y2 + 3
    ws_c.cell(y - 1, 1, f'4. 재고 대조 — 재고 파일 {os.path.basename(STOCK)} 완성품입출고현황 \'현 재고\' (발주서는 그대로, 표시만)').font = bold
    for x, h in enumerate(['품명', '칼라', '사이즈', '발주', '재고', '부족', '비고'], start=1): hcell(y, x, h)
    _lines = [(a, b, c, q, h, l, '나염 포함' if p else '') for a, b, c, q, h, l, p in _sc['short']] + [(a, b, c, q, None, None, '재고 파일에 없음') for a, b, c, q in _sc['missing']]
    for k, (a, b, c, q, h, l, note) in enumerate(_lines):
        yy = y + 1 + k
        for x, v in enumerate([a, b, c, q, h, l, note], start=1):
            cc = vcell(yy, x, v, '#,##0' if x in (4, 5, 6) else None)
            if x in (6, 7): cc.fill, cc.font = RED, RED_F
    if not _lines: j = vcell(y + 1, 1, '모자란 상품 없음'); j.fill, j.font = OKF, OK_F
    yy = y + 1 + max(len(_lines), 1)
    ws_c.cell(yy, 1, f"재고 충분 {_sc['ok']}개 상품" + (f" · 대조 안 함 {_sc['skipped']:,}장 ({', '.join(_sc['skipped_kinds'])})" if _sc['skipped'] else '')).font = Font(name=F, size=9, color='595959')
    print(_stock.report(_sc))
    _mk = (out[:-5] if out.endswith('.xlsx') else out) + '_재고표시.xlsx'      # 재고 파일 사본에 모자란 칸 표시
    if _stock.mark(STOCK, _sc, _mk, _pos): print(f'재고 표시 파일: {_mk}')
for col, w in zip('ABCDEFGHI', [30, 11, 16, 10, 12, 11, 40, 14, 16]): ws_c.column_dimensions[col].width = w
ws_c.freeze_panes = 'A4'

rr = 1
for title, box in blocks:
    if True:
        top = rr
        ws_po.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=6)
        c = ws_po.cell(rr, 1, title); c.font = T_FONT; c.alignment = ctr; c.fill = title_fill
        g = ws_po.cell(rr, 7, arr_label(binfo[title][0][1])); g.font = Font(name='맑은 고딕', size=11, color='FF0000'); g.alignment = ctr
        paint_date(g, binfo[title][0][1])
        ws_po.row_dimensions[rr].height = 17.25
        rr += 1
        for j, h in enumerate(['발주번호', '물류센터', '상품번호', '상품바코드', '상품이름', '발주수량']):
            c = ws_po.cell(rr, 1 + j, h); c.font = PF; c.alignment = ctr; c.fill = head_fill
        rr += 1; first = rr
        lab = binfo[title][3]
        if lab:                                   # 트럭: 첫 상품 줄 G칸에 파레트-박스 번호 (마장1 방식)
            g2 = ws_po.cell(rr, 7, lab); g2.font = Font(name='맑은 고딕', size=11, bold=True); g2.alignment = ctr
        for r, q, moved in box:
            vals = [r[0], r[1], r[2], r[3], display_name(r[4], r[6], r[8]), q]
            for j, v in enumerate(vals):
                c = ws_po.cell(rr, 1 + j, v); c.font = PF; c.alignment = ctr
            e = ws_po.cell(rr, 5)
            col = fill_color(r[4], r[6], r[8])
            if col: e.fill = PatternFill('solid', fgColor=col)
            if '무지' in r[4].split(): e.font = Font(name='나눔고딕', size=12, color='FF0000')
            if moved: ws_po.cell(rr, 1).fill = MOVED_FILL
            rr += 1
        if len(box) > 1:
            c = ws_po.cell(rr, 6, f'=SUM(F{first}:F{rr-1})'); c.font = PF; c.alignment = ctr
            CACHE['상품목록'][f'F{rr}'] = sum(q for _, q, _ in box)
            for j in range(1, 6): ws_po.cell(rr, j).font = PF
            rr += 1
        bottom = rr - 1
        for y in range(top, bottom + 1):          # 얇은 테두리 + 블록 바깥 굵은 테두리
            for x in range(1, 7):
                ws_po.cell(y, x).border = Border(left=PB if x == 1 else thin_k, right=PB if x == 6 else thin_k,
                                                 top=PB if y == top else thin_k, bottom=PB if y == bottom else thin_k)
for col, w in zip('ABCDEFG', [13.2, 10.5, 11.9, 18.9, 32.2, 9.2, 10.5]):
    ws_po.column_dimensions[col].width = w

# ---------- 바코드 시트: 발주서와 같은 블록, 바코드 프로그램 업로드용 ----------
BF = lambda **k: Font(name='나눔고딕', size=8, **k)
rr = 1
for title, box in blocks:
    top = rr
    ws_bc.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=4)
    c = ws_bc.cell(rr, 1, title); c.font = Font(name='맑은 고딕', size=8); c.alignment = ctr; c.fill = title_fill
    g = ws_bc.cell(rr, 5, arr_label(binfo[title][0][1])); g.font = Font(name='맑은 고딕', size=8, color='FF0000'); g.alignment = ctr
    paint_date(g, binfo[title][0][1])
    rr += 1
    for j, h in enumerate(['발주번호', '상품이름', '상품바코드', '발주수량']):
        c = ws_bc.cell(rr, 1 + j, h); c.font = BF(); c.alignment = ctr; c.fill = head_fill
    rr += 1; first = rr
    for r, q, moved in box:
        for j, v in enumerate([r[0], barcode_name(r[4]), r[3], q]):
            c = ws_bc.cell(rr, 1 + j, v); c.font = BF(); c.alignment = ctr
        b = ws_bc.cell(rr, 2)
        col = fill_color(r[4], r[6], r[8])
        if col: b.fill = PatternFill('solid', fgColor=col)
        if '무지' in r[4].split(): b.font = BF(color='FF0000')
        if moved: ws_bc.cell(rr, 1).fill = MOVED_FILL
        rr += 1
    if len(box) > 1:
        c = ws_bc.cell(rr, 4, f'=SUM(D{first}:D{rr-1})'); c.font = BF(); c.alignment = ctr
        CACHE['바코드'][f'D{rr}'] = sum(q for _, q, _ in box)
        rr += 1
    bottom = rr - 1
    for y in range(top, bottom + 1):
        for x in range(1, 5):
            ws_bc.cell(y, x).border = Border(left=PB if x == 1 else thin_k, right=PB if x == 4 else thin_k,
                                             top=PB if y == top else thin_k, bottom=PB if y == bottom else thin_k)
for col, w in zip('ABCDE', [9.4, 26.2, 13.1, 6.5, 7.1]):
    ws_bc.column_dimensions[col].width = w

ws_pd = wb.create_sheet('피벗데이터'); ws_pd.sheet_state = 'hidden'     # '옷' 피벗 원본: 원본데이터 A~L + 빈 색 줄
ws_pd.append(HEAD)
for r in PROWS: ws_pd.append([v if v != '' else None for v in r[:12]])
tmp = tempfile.mkdtemp(); base = os.path.join(tmp, 'base.xlsx'); wb.save(base)

# ---------- 피벗 XML ----------
N = len(rows)
def cache_field(f, R=rows):
    name = HEAD[f]
    if f in AXIS:
        items = ''.join(f'<s v="{escape(v, {chr(34):"&quot;"})}"/>' for v in shared[f])
        return f'<cacheField name="{name}" numFmtId="0"><sharedItems count="{len(shared[f])}">{items}</sharedItems></cacheField>'
    if f == 5:
        q = [r[5] for r in R if r[5] is not None]; nb = len(q) < len(R)
        return (f'<cacheField name="{name}" numFmtId="0"><sharedItems{" containsBlank=\"1\"" if nb else ""} containsSemiMixedTypes="0" containsString="0" '
                f'containsNumber="1" containsInteger="1" minValue="{min(q)}" maxValue="{max(q)}"/></cacheField>')
    blank = any(r[f] == '' for r in R)
    return f'<cacheField name="{name}" numFmtId="0"><sharedItems{" containsBlank=\"1\"" if blank else ""}/></cacheField>'
NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
def cdef_xml(R, sheet):
    return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<pivotCacheDefinition {NS} r:id="rId1" '
        f'refreshOnLoad="1" refreshedBy="Claude" createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="{len(R)}">'
        f'<cacheSource type="worksheet"><worksheetSource ref="A1:L{len(R)+1}" sheet="{sheet}"/></cacheSource>'
        f'<cacheFields count="12">{"".join(cache_field(f, R) for f in range(12))}</cacheFields></pivotCacheDefinition>')
def rec_val(r, f):
    if f in AXIS: return f'<x v="{idx[f][r[f]]}"/>'
    if f == 5: return '<m/>' if r[5] is None else f'<n v="{r[5]}"/>'
    return '<m/>' if r[f] == '' else f'<s v="{escape(r[f], {chr(34):"&quot;"})}"/>'
def crec_xml(R):
    return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<pivotCacheRecords {NS} count="{len(R)}">'
        + ''.join('<r>' + ''.join(rec_val(r, f) for f in range(12)) + '</r>' for r in R) + '</pivotCacheRecords>')
# 캐시1: 원본데이터 (나염 피벗), 캐시2: 피벗데이터 (옷 피벗, 빈 색 줄 포함)
CACHES = {1: (cdef_xml(rows, '원본데이터'), crec_xml(rows)), 2: (cdef_xml(PROWS, '피벗데이터'), crec_xml(PROWS))}

def pfield(f, axis_map, sub0=()):
    if f == 5: return '<pivotField dataField="1" showAll="0"/>'
    if f not in axis_map: return '<pivotField showAll="0"/>'
    items = ''.join(f'<item x="{i}"/>' for i in range(len(shared[f])))
    if f in sub0:
        return f'<pivotField axis="{axis_map[f]}" showAll="0" defaultSubtotal="0"><items count="{len(shared[f])}">{items}</items></pivotField>'
    return f'<pivotField axis="{axis_map[f]}" showAll="0"><items count="{len(shared[f])+1}">{items}<item t="default"/></items></pivotField>'

STYLE = f'<pivotTableStyleInfo name="{PIVOT_STYLE}" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/>'
def pformats(fields):
    """피벗 테두리 서식. 전체(all)만 주면 엑셀이 행 레이블(색상)에만 선을 남겨서 (사용자 12/18: 사이즈 칸 선 없음)
    값 칸, 머리글, 각 행·열 항목, 총합계 행·열을 하나씩 따로 지정함"""
    A = ['<pivotArea type="all" dataOnly="0" outline="0" fieldPosition="0"/>',
         '<pivotArea outline="0" collapsedLevelsAreSubtotals="1" fieldPosition="0"/>',                 # 값 칸 전체
         '<pivotArea type="origin" dataOnly="0" labelOnly="1" outline="0" fieldPosition="0"/>',        # 왼쪽 위 머리글
         '<pivotArea type="topRight" dataOnly="0" labelOnly="1" outline="0" fieldPosition="0"/>',
         '<pivotArea dataOnly="0" labelOnly="1" grandRow="1" outline="0" fieldPosition="0"/>',          # 총합계 행
         '<pivotArea dataOnly="0" labelOnly="1" grandCol="1" outline="0" fieldPosition="0"/>']          # 총합계 열
    A += [f'<pivotArea dataOnly="0" labelOnly="1" fieldPosition="0"><references count="1"><reference field="{f}" count="0"/></references></pivotArea>' for f in fields]
    return f'<formats count="{len(A)}">' + ''.join(f'<format dxfId="{GRID_DXF}">{a}</format>' for a in A) + '</formats>'
def ptable(name, ref, fdr, fields_xml, rowf, ri, colf, ci, cid):
    return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<pivotTableDefinition {NS} name="{name}" cacheId="{cid}" '
            'applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" '
            'applyWidthHeightFormats="1" dataCaption="값" grandTotalCaption="총합계" updatedVersion="6" minRefreshableVersion="3" useAutoFormatting="1" '
            'itemPrintTitles="1" createdVersion="6" indent="0" outline="1" outlineData="1" multipleFieldFilters="0" rowHeaderCaption="행 레이블" colHeaderCaption="열 레이블">'
            f'<location ref="{ref}" firstHeaderRow="1" firstDataRow="{fdr}" firstDataCol="1" rowPageCount="1" colPageCount="1"/>'
            f'<pivotFields count="12">{fields_xml}</pivotFields>'
            f'<rowFields count="{len(rowf)}">{"".join(f"<field x=\"{x}\"/>" for x in rowf)}</rowFields>'
            f'<rowItems count="{len(ri)}">{"".join(ri)}</rowItems>'
            + (f'<colFields count="{len(colf)}">{"".join(f"<field x=\"{x}\"/>" for x in colf)}</colFields>' if colf else '')
            + f'<colItems count="{len(ci)}">{"".join(ci)}</colItems>'
            '<pageFields count="1"><pageField fld="1" hier="-1"/></pageFields>'
            '<dataFields count="1"><dataField name="합계 : 발주수량" fld="5" baseField="0" baseItem="0" numFmtId="3"/></dataFields>'
            + pformats(rowf + colf)
            + f'{STYLE}</pivotTableDefinition>')
am1 = {1: 'axisPage', 6: 'axisRow', 8: 'axisRow', 10: 'axisRow', 9: 'axisCol'}
pt1 = ptable('피벗 테이블1', ref1, 2, ''.join(pfield(f, am1, sub0=(6,)) for f in range(12)), [6, 8, 10], row_items,
             [9], [f'<i><x v="{idx[9][sz]}"/></i>' for sz in sizes] + ['<i t="grand"><x/></i>'], 2)
am2 = {1: 'axisPage', 7: 'axisRow', 10: 'axisRow'}
pt2 = ptable('피벗 테이블2', ref2, 1, ''.join(pfield(f, am2, sub0=(7,)) for f in range(12)), [7, 10], row_items2, [], ['<i/>'], 1)

# ---------- zip 재조립 ----------
z = zipfile.ZipFile(base); files = {n: z.read(n) for n in z.namelist()}; z.close()
RT = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
for k, (cd, cr) in CACHES.items():
    files[f'xl/pivotCache/pivotCacheDefinition{k}.xml'] = cd.encode()
    files[f'xl/pivotCache/pivotCacheRecords{k}.xml'] = cr.encode()
    files[f'xl/pivotCache/_rels/pivotCacheDefinition{k}.xml.rels'] = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f'<Relationship Id="rId1" Type="{RT}/pivotCacheRecords" Target="pivotCacheRecords{k}.xml"/></Relationships>').encode()
PT_CACHE = {1: 2, 2: 1}        # 피벗1(옷) -> 캐시2, 피벗2(나염) -> 캐시1
for i, pt in ((1, pt1), (2, pt2)):
    files[f'xl/pivotTables/pivotTable{i}.xml'] = pt.encode()
    files[f'xl/pivotTables/_rels/pivotTable{i}.xml.rels'] = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f'<Relationship Id="rId1" Type="{RT}/pivotCacheDefinition" Target="../pivotCache/pivotCacheDefinition{PT_CACHE[i]}.xml"/></Relationships>').encode()
    sr = f'xl/worksheets/_rels/sheet{i}.xml.rels'
    rel = f'<Relationship Id="rIdPT{i}" Type="{RT}/pivotTable" Target="../pivotTables/pivotTable{i}.xml"/>'
    if sr in files: files[sr] = files[sr].replace(b'</Relationships>', rel.encode() + b'</Relationships>')
    else: files[sr] = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{rel}</Relationships>').encode()
files['xl/_rels/workbook.xml.rels'] = files['xl/_rels/workbook.xml.rels'].replace(b'</Relationships>',
    ''.join(f'<Relationship Id="rIdPC{k}" Type="{RT}/pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition{k}.xml"/>' for k in CACHES).encode() + b'</Relationships>')
wx = files['xl/workbook.xml'].decode()
pc = '<pivotCaches>' + ''.join(f'<pivotCache cacheId="{k}" r:id="rIdPC{k}"/>' for k in CACHES) + '</pivotCaches>'
pc = pc.replace('<pivotCache ', f'<pivotCache xmlns:r="{RT}" ')
wx = re.sub(r'(<calcPr[^>]*/>)', lambda m: m.group(1) + pc, wx, count=1) if '<calcPr' in wx else wx.replace('</sheets>', '</sheets>' + pc)
files['xl/workbook.xml'] = wx.encode()
# 수식 칸에 계산값 채우기 (<v></v> -> <v>값</v>). 엑셀은 열 때 다시 계산함 (fullCalcOnLoad)
_rels = dict(re.findall(r'Id="([^"]+)"[^>]*Target="([^"]+)"', files['xl/_rels/workbook.xml.rels'].decode()))
_rels.update({a: b for b, a in re.findall(r'Target="([^"]+)"[^>]*Id="([^"]+)"', files['xl/_rels/workbook.xml.rels'].decode())})
for _nm, _rid in re.findall(r'<sheet [^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wx):
    if _nm not in CACHE: continue
    _fp = 'xl/' + _rels[_rid].lstrip('/').replace('xl/', '', 1)
    _x = files[_fp].decode(); _miss = set(CACHE[_nm])
    def _fillv2(m):
        ref = m.group(2)
        if ref not in CACHE[_nm]: return m.group(0)
        _miss.discard(ref)
        return m.group(1) + f'<v>{CACHE[_nm][ref]}</v></c>'
    _x = re.sub(r'(<c r="([A-Z]+[0-9]+)"[^>]*><f>[^<]*</f>)(?:<v></v>|<v ?/>)?</c>', lambda m: _fillv2(m), _x)
    if _miss: raise SystemExit(f'계산값을 넣을 수식 칸을 못 찾음: {_nm} {sorted(_miss)[:5]}')
    files[_fp] = _x.encode()
ct = files['[Content_Types].xml'].decode()
M = 'application/vnd.openxmlformats-officedocument.spreadsheetml'
ct = ct.replace('</Types>', ''
    + ''.join(f'<Override PartName="/xl/pivotCache/pivotCacheDefinition{k}.xml" ContentType="{M}.pivotCacheDefinition+xml"/>'
              f'<Override PartName="/xl/pivotCache/pivotCacheRecords{k}.xml" ContentType="{M}.pivotCacheRecords+xml"/>' for k in CACHES) +
    f'<Override PartName="/xl/pivotTables/pivotTable1.xml" ContentType="{M}.pivotTable+xml"/>'
    f'<Override PartName="/xl/pivotTables/pivotTable2.xml" ContentType="{M}.pivotTable+xml"/></Types>')
files['[Content_Types].xml'] = ct.encode()
with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as zo:
    order = ['[Content_Types].xml'] + [n for n in files if n != '[Content_Types].xml']
    for n in order: zo.writestr(n, files[n])
shutil.rmtree(tmp)
for t, q, f in box_log: print(f'  {t:<26}{q:>4}장  박스 적재 {f*100:5.1f}%')
print(f'행 {N}개, 총 발주수량 {total}, 확인필요 {len(flags)}건')
import items as _items
for _p in _items.PROBLEMS: print('!! ' + _p)     # 품목표가 망가졌으면 사이트에 빨간 글씨로
# 사이트 파일 이름용: 발주등록일(가장 빠른, YYMMDD) | 입고일 MMDD (빠른 순). 예: 261228_쿠팡발주서(1231입고)
import datetime as _dtn
_reg0 = min(row_reg.values()) if row_reg else _dtn.date.today().strftime('%Y%m%d')
_arr = sorted(d for d in DATES if len(d) == 8 and d.isdigit())
print(f'규칙버전: {RULE_VER}')
print(f"파일이름: {_reg0[2:8]}|{'·'.join(d[4:8] for d in _arr)}")
for f in flags: print('  -', f[0], '|', f[1])

# ---------- 바코드 업로드용 파일 (사용자 예시 '쿠팡_바코드_예시.xls' 양식 그대로, barcode_xls.py) ----------
from barcode_xls import write_barcode_file
BARCODE_OUT = write_barcode_file(blocks, (out[:-5] if out.endswith('.xlsx') else out) + '_바코드.xls', fill_color, barcode_name)
print('바코드 파일:', BARCODE_OUT)
