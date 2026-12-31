"""청바지 재고 (대표 요청 12/29)
셀메이트에서 받은 택배 배송 파일(CSV·xlsx, 여러 개)을 재고 엑셀 '완성품입출고현황' 시트의
그날 출고 칸에 더하고, 마이너스 현재고는 0으로 맞춘 새 엑셀을 만든다.
사용자가 그동안 정한 규칙 그대로:
  - 그날 칸에 이미 숫자가 있으면 더하기 / 송장번호가 같은 여러 줄은 다 세기
  - 다른 배송 파일에 똑같이 든 줄(상품·옵션·수량·송장 같음)은 한 번만
  - 청바지가 아닌 줄(엘라모·# 의 후드·기모 등)은 빼기
  - 마이너스 현재고는 기초재고를 고쳐 0으로 (수식은 그대로라 이후 입고가 더해짐)
  - 표에 없는 상품·색은 추측하지 않고 멈춤
재고 엑셀에는 고객 이름·주소가 없음. 배송 파일의 주문자·주소·연락처는 읽지 않음.

사용: python3 jeans.py 재고.xlsx 일 결과.xlsx 배송1.csv [배송2.xlsx …]
사이트(index.html)는 analyze()·make()를 바로 불러 씀."""
import collections, csv, io, re, sys
import openpyxl
from openpyxl.utils import get_column_letter as gl, column_index_from_string as ci

SHEET, INSHEET = '완성품입출고현황', '청바지입고'
SIZES = ['S', 'M', 'L', 'XL', '2XL', '3XL']
MEN_COLOR = {'연청': '502-1', '중청': '502-2', '옐로우틴': '502-3', '흑청': '502-4'}
R0, R1 = 5, 63
H, N, T, Z = ci('H'), ci('N'), ci('T'), ci('Z')
AF, HI, HJ, OM = ci('AF'), ci('HI'), ci('HJ'), ci('OM')
LINK_OFF = ci('IJ') - AF  # 212
OP = ci('OP')   # 재고조정 S~3XL (실제와 차이). 있으면 현재고 = 기초 + 입고 - 출고 + 조정


# ---------------- 배송 파일 ----------------
def _clean(v):
    """엑셀 내보내기의 '="6080..."' 같은 값을 그냥 글자로."""
    if v is None: return ''
    if isinstance(v, float) and v == int(v): v = int(v)
    s = str(v).strip()
    m = re.fullmatch(r'="?(.*?)"?', s)
    return m.group(1) if m else s


def _load_rows(path, name):
    if name.lower().endswith(('.xlsx', '.xlsm')):
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        rows = [[_clean(c) for c in r] for r in wb.worksheets[0].iter_rows(values_only=True)]
        wb.close()
        return rows
    if name.lower().endswith('.xls'):
        from xls_read import read_xls     # 브라우저에 xlrd가 없어서 직접 읽음
        try: sheets = read_xls(path)
        except Exception: raise ValueError(f'{name}: 옛 엑셀(.xls)을 읽지 못했습니다. 엑셀에서 연 뒤 .xlsx로 저장해서 올려 주세요.')
        return [[_clean(c) for c in r] for r in sheets[0][1]] if sheets else []
    raw = open(path, 'rb').read()
    for enc in ('utf-8-sig', 'cp949'):
        try:
            text = raw.decode(enc); break
        except UnicodeDecodeError:
            continue
    else:
        raise ValueError(f'{name}: 글자를 읽지 못했습니다 (CSV 인코딩).')
    return [[_clean(c) for c in r] for r in csv.reader(io.StringIO(text))]


def _read_one(path, name):
    rows = _load_rows(path, name)
    hi = next((i for i, r in enumerate(rows[:5]) if any('상품명' in c for c in r)), None)
    if hi is None:
        raise ValueError(f'{name}: 배송 파일이 아닌 것 같습니다 (상품명 칸이 없음).')
    head = rows[hi]
    def col(*names):
        for n in names:
            for i, h in enumerate(head):
                if n in h.strip(): return i
        raise ValueError(f'{name}: {"/".join(names)} 칸을 찾지 못했습니다.')
    ix = [col('상품명'), col('상품옵션', '옵션'), col('수량'), col('송장')]
    body = []
    for r in rows[hi + 1:]:
        if not any(c.strip() for c in r): continue
        r = r + [''] * (max(ix) + 1 - len(r))
        body.append([r[i].strip() for i in ix])
    return body


def is_stock(path):
    """첫 시트가 완성품입출고현황이면 재고 엑셀"""
    try:
        wb = openpyxl.load_workbook(path, read_only=True)
        ok = SHEET in wb.sheetnames
        wb.close()
        return ok
    except Exception:
        return False


def file_day(name):
    """파일 이름의 날짜(261228, 20261228) -> (월, 일). 없으면 None"""
    m = re.search(r'(?<!\d)(?:20)?(\d{2})(\d{2})(\d{2})(?!\d)', name)
    if m and 1 <= int(m.group(2)) <= 12 and 1 <= int(m.group(3)) <= 31:
        return int(m.group(2)), int(m.group(3))
    return None


# ---------------- 상품 매칭 (사용자가 확인해 준 규칙) ----------------
def parse_option(opt):
    """'흑청 : 숏_M' / '흑청 / S / 롱' / 엘라모식 '옵션명 1:80_남성와이드데님팬츠,옵션명 2:옐로우틴,옵션명 3:숏2XL-1개 (+..원)'
    -> (색, 종류, 사이즈)"""
    if '옵션명' in opt:
        parts = dict(re.findall(r'옵션명\s*(\d)\s*:\s*([^,]+)', opt))
        m = re.match(r'\s*(숏|기본|롱)\s*([0-9]*X*[SML]L?)', parts.get('3', ''), re.I)
        if '2' in parts and m:
            return parts['2'].strip(), m.group(1), m.group(2).upper()
        return None
    m = re.match(r'\s*(.+?)\s*:\s*(\S+?)_(\S+)\s*$', opt)
    if m:
        return m.group(1), m.group(2), m.group(3).upper()
    parts = [p.strip() for p in opt.split('/')]
    if len(parts) == 3:
        color, a, b = parts
        size, kind = (a, b) if a.upper() in SIZES else (b, a)
        return color, kind, size.upper()
    return None


def split_pack(opt):
    """'[2PACK]' 옵션 '중청 : 롱_L : 옐로우틴(+0),롱_L(+0)' -> ['중청 : 롱_L', '옐로우틴 : 롱_L']"""
    m = re.fullmatch(r'\s*(.+?)\s*:\s*(\S+?_\S+?)\s*:\s*(.+?)\(\+\d+\)\s*,\s*(\S+?_\S+?)\(\+\d+\)\s*', opt)
    if not m: return None
    return [f'{m.group(1)} : {m.group(2)}', f'{m.group(3).strip()} : {m.group(4)}']


TOPS = ('반팔', '긴팔', '후드', '맨투맨', '티셔츠', '니트', '기모')


def is_nonjeans(name, opt):
    """청바지가 아닌 상품: 엘라모·# 등 판매처 이름만 있고 옵션에 남성와이드데님팬츠가 없는 것(후드·기모 등),
    또는 상품명에 반팔·후드 같은 윗옷 말이 있고 데님·청바지·팬츠는 없는 것 (12/29 실제 파일: 엘라모 반팔, 남성 머슬핏 반팔)"""
    n = name.strip()
    if '남성와이드데님팬츠' in opt or any(w in n for w in ('데님', '청바지', '팬츠')): return False
    return n in ('엘라모', '#') or n.startswith('엘라모') or any(w in n for w in TOPS)


def line_code(name, opt=''):
    if name.strip().startswith('남성'): return '502'
    if '옵션명' in opt:  # 엘라모 등: 상품명엔 판매처 이름만 있고 옵션명 1에 상품 종류가 있음
        first = re.search(r'옵션명\s*1\s*:\s*([^,]+)', opt)
        return '502' if first and '남성' in first.group(1) else None
    m = re.search(r'(?:^|[^0-9])P?5(\d)(?:[_\s]|$)', name) or re.search(r'P5(\d)', name)
    return f'500{m.group(1)}' if m else None


def _rowmap(ws):
    rows, color = {}, None
    for r in range(R0, ws.max_row + 1):
        lab = ws.cell(r, 2).value
        if lab is None: continue
        if ws.cell(r, 3).value: color = str(ws.cell(r, 3).value).strip()
        rows[(str(lab).strip(), color)] = r
    return rows


def _target(code, color, kind, rowmap):
    if code == '502':
        if color not in MEN_COLOR or kind not in ('숏', '기본'): return None
        return MEN_COLOR[color] + (' SH' if kind == '숏' else '')
    c = [k[0] for k in rowmap if k[1] == color and k[0].startswith(code + '-') and k[0].endswith(f'({kind})')]
    return c[0] if len(c) == 1 else None


def _day_col(ws, day):
    """출고 구역에서 그날 칸. 머리글의 '몇 월'은 틀에서 남은 이름이라 '며칠'만 봄"""
    for c in range(1, ws.max_column + 1):
        v = ws.cell(2, c).value
        if v and '출고' in str(v):
            for c2 in range(c, ws.max_column + 1):
                m = re.search(r'(\d+)\s*월\s*(\d+)\s*일', str(ws.cell(3, c2).value or ''))
                if m and int(m.group(2)) == day: return c2
            raise ValueError(f'출고 구역에서 {day}일 칸을 찾지 못했습니다.')
    raise ValueError('재고 엑셀 2행에서 "출고" 머리글을 찾지 못했습니다. 재고 엑셀이 맞는지 확인해 주세요.')


# ---------------- 현재고 수식 ----------------
def _num(v): return v if isinstance(v, (int, float)) and not isinstance(v, bool) else 0
def _isf(v): return isinstance(v, str) and v.startswith('=')
def _lab(ws, r): return str(ws.cell(r, 2).value).strip()


def has_adj(ws):
    return any('재고조정' in str(ws.cell(r, OP).value or '') for r in (2, 3))


def expected(r, c, adj=True):
    """행 r, 열 c 에 원래 있어야 할 수식 (기초재고 H~M, 출고 HJ~OM, 재고조정 OP~OU 는 입력칸이라 None)"""
    if c == 4: return f'=SUM(H{r}:M{r})'
    if c == 5: return f'=SUM(AF{r}:HI{r})'
    if c == 6: return f'=SUM(HJ{r}:OM{r})'
    if c == 7: return f'=D{r}+E{r}-F{r}' + (f'+SUM(OP{r}:OU{r})' if adj else '')
    if N <= c < N + 6: return '=SUM(' + ','.join(f'{gl(AF + 6 * d + c - N)}{r}' for d in range(31)) + ')'
    if T <= c < T + 6: return '=SUM(' + ','.join(f'{gl(HJ + 6 * d + c - T)}{r}' for d in range(31)) + ')'
    if Z <= c < Z + 6: return f'={gl(H + c - Z)}{r}+{gl(N + c - Z)}{r}-{gl(T + c - Z)}{r}' + (f'+{gl(OP + c - Z)}{r}' if adj else '')
    if AF <= c <= HI: return f'={INSHEET}!{gl(c + LINK_OFF)}{r + 1}'
    return None


def _calc(ws, ins, r, k):
    """수식이 살아 있으면 나올 현재고 = 기초 + 입고(청바지입고 시트) - 출고"""
    inbound = sum(_num(ins.cell(r + 1, AF + 6 * d + k + LINK_OFF).value) for d in range(31))
    out = sum(_num(ws.cell(r, HJ + 6 * d + k).value) for d in range(31))
    adj = _num(ws.cell(r, OP + k).value) if has_adj(ws) else 0
    return _num(ws.cell(r, H + k).value) + inbound - out + adj


def _broken(ws):
    """수식이 깨진 칸 -> [(행, 열, 값, 종류)]
    종류: stock 현재고 칸에 숫자가 적힘 / noadj 현재고 수식에 재고조정이 빠짐 / formula 합계·입고 연결 칸이 깨짐
          odd 현재고 칸에 처음 보는 수식 (건드리지 않고 알리기만)"""
    adj, out = has_adj(ws), []
    for r in range(R0, R1 + 1):
        for c in list(range(4, 8)) + list(range(N, Z + 6)) + list(range(AF, HI + 1)):
            exp, v = expected(r, c, adj), ws.cell(r, c).value
            if not exp or v == exp: continue
            if Z <= c < Z + 6:
                if not _isf(v): out.append((r, c, v, 'stock'))
                elif adj and v == expected(r, c, False): out.append((r, c, v, 'noadj'))
                else: out.append((r, c, v, 'odd'))
            elif c >= AF or not _isf(v) or (c == 7 and adj and v == expected(r, c, False)):
                out.append((r, c, v, 'formula'))
    return out


def _set_stock(ws, ins, r, k, target):
    """현재고 칸 수식을 살리고, 현재고가 target이 되게 기초재고(H~M)만 고침"""
    ws.cell(r, Z + k).value = expected(r, Z + k, has_adj(ws))
    now = _calc(ws, ins, r, k)
    bc = ws.cell(r, H + k)
    old = bc.value
    bc.value = _num(old) + (target - now)
    return {'label': _lab(ws, r), 'size': SIZES[k], 'stock_old': now, 'stock_new': target,
            'base_cell': bc.coordinate, 'base_old': old, 'base_new': bc.value}


# ---------------- 계산 ----------------
def _apply(wb, ships, day):
    """배송 줄을 그날 출고 칸에 더함 (wb를 바꿈). 매칭 못 한 줄이 있으면 bad에 담고 칸은 안 바꿈"""
    ws = wb[SHEET]
    body, notes = [], {'cross': [], 'nonjeans': [], 'packs': [], 'notrack': []}
    for fi, (path, name) in enumerate(ships):
        rows = _read_one(path, name)
        if rows and not any(r[3] for r in rows): notes['notrack'].append(name)
        body += [r + [fi] for r in rows]
    first = {}
    for r in body: first.setdefault(tuple(r[:4]), r[4])
    keep, seen = [], set()
    for r in body:                       # 다른 파일에 똑같이 든 줄은 한 번만 (송장번호가 있는 줄만 견줄 수 있음)
        k = tuple(r[:4])
        if r[3] and first[k] != r[4]:
            if k not in seen: notes['cross'].append(f'{r[0]} | {r[1]} | 수량 {r[2]} | 송장 {r[3]}')
            seen.add(k); continue
        keep.append(r)
    body = []
    for r in keep:                       # 청바지 아닌 줄은 빼기
        if is_nonjeans(r[0], r[1]): notes['nonjeans'].append(f'{r[0]} | {r[1]} | 수량 {r[2]}'); continue
        parts = split_pack(r[1]) if 'PACK' in r[0].upper() else None
        if parts:                        # 2PACK 1줄 = 두 색 각 1장
            notes['packs'].append(f'{r[0]} | {r[1]} → {" / ".join(parts)}')
            body += [[r[0], p, r[2], r[3], r[4]] for p in parts]
        else:
            body.append(r)
    rowmap = _rowmap(ws)
    base = _day_col(ws, day)
    add, bad, total = collections.Counter(), [], 0
    for r in body:
        name, opt = r[0], r[1]
        try: q = int(float(r[2] or 0))
        except ValueError: bad.append(f'수량을 읽지 못함 ({r[2]}) | {name} | {opt}'); continue
        total += q
        cnt = re.search(r'-\s*(\d+)\s*개', opt)
        if cnt and int(cnt.group(1)) != q:
            bad.append(f'옵션의 개수({cnt.group(1)}개)와 수량({q})이 다름 | {name} | {opt}'); continue
        p, code, lab = parse_option(opt), line_code(name, opt), None
        if p and code:
            color, kind, size = p
            lab = _target(code, color, kind, rowmap)
        if not lab or size not in SIZES or (lab, color) not in rowmap:
            bad.append(f'{name} | {opt}'); continue
        add[(rowmap[(lab, color)], lab, color, size)] += q
    tracks = collections.Counter(r[3] for r in body if r[3])
    existing = [{'cell': gl(base + i) + str(rr), 'label': _lab(ws, rr), 'size': SIZES[i], 'v': ws.cell(rr, base + i).value}
                for rr in sorted(set(rowmap.values())) for i in range(6) if ws.cell(rr, base + i).value not in (None, 0, '')]
    rows = []
    for (rr, lab, color, size), q in sorted(add.items()):
        c = ws.cell(rr, base + SIZES.index(size))
        old = c.value
        if old not in (None, '') and not isinstance(old, (int, float)):
            raise ValueError(f'{c.coordinate}({lab} {size}) 출고 칸에 숫자가 아닌 값이 있습니다: {old!r}')
        if not bad: c.value = _num(old) + q
        rows.append({'cell': c.coordinate, 'r': rr, 'k': SIZES.index(size), 'label': lab, 'color': color, 'size': size,
                     'old': old, 'add': q, 'new': _num(old) + q})
    return {'header': str(ws.cell(3, base).value), 'adds': rows, 'bad': bad, 'total': total,
            'matched': sum(add.values()), 'notes': notes, 'existing': existing,
            'tracks': sorted(tracks), 'multi_track': sum(1 for c in tracks.values() if c > 1)}


def _open(stock):
    wb = openpyxl.load_workbook(stock)
    if SHEET not in wb.sheetnames or INSHEET not in wb.sheetnames:
        raise ValueError(f'재고 엑셀에 {SHEET}·{INSHEET} 시트가 없습니다. 재고 엑셀이 맞는지 확인해 주세요.')
    return wb, wb[SHEET], wb[INSHEET]


def analyze(stock, ships, day):
    """미리보기: 저장하지 않음. ships = [(경로, 파일 이름), …]"""
    wb, ws, ins = _open(stock)
    pre = _broken(ws)                    # 출고를 넣기 전 상태로 점검
    res = _apply(wb, ships, day)
    today = {(a['r'], a['k']): a['add'] for a in res['adds']}
    res['stock_cells'], res['noadj'], res['formula_cells'], res['odd'] = [], [], [], []
    for r, c, v, kind in pre:
        k = c - Z
        if kind == 'stock':
            res['stock_cells'].append({'cell': f'{gl(c)}{r}', 'label': _lab(ws, r), 'size': SIZES[k], 'written': v,
                                       'calc': _calc(ws, ins, r, k), 'today': today.get((r, k), 0)})
        elif kind == 'noadj':
            res['noadj'].append({'cell': f'{gl(c)}{r}', 'label': _lab(ws, r), 'size': SIZES[k],
                                 'adj': ws.cell(r, OP + k).value, 'adj_cell': f'{gl(OP + k)}{r}'})
        elif kind == 'odd':
            res['odd'].append(f'{gl(c)}{r} {_lab(ws, r)} {SIZES[k]}: {v}')
        else:
            res['formula_cells'].append(f'{gl(c)}{r} {_lab(ws, r)}')
    res['mismatch'] = [f'{r}행 {_lab(ws, r)} ↔ 청바지입고 {r + 1}행 {ins.cell(r + 1, 3).value}'
                       for r in range(R0, R1 + 1) if _lab(ws, r) != str(ins.cell(r + 1, 3).value).strip()]
    return res


def make(stock, ships, day, out, choices=None):
    """출고를 넣고 저장. choices = {'Z12': 'restore' | 'actual' | 숫자}: 숫자가 적힌 현재고 칸을 어떻게 할지 (사용자가 고름)
    'restore' 수식만 되살리기 / 'actual' 적힌 숫자에서 오늘 출고만 빼기 / 숫자 그 숫자로 맞추기
    현재고 수식에 재고조정이 빠진 칸은 그 재고조정 숫자를 지우고 수식을 맞춤 (대표 결정 12/29)"""
    choices = choices or {}
    wb, ws, ins = _open(stock)
    adj = has_adj(ws)
    pre = _broken(ws)
    res = _apply(wb, ships, day)
    if res['bad']:
        raise ValueError('표에 없는 상품이 있어서 만들지 않았습니다: ' + ' / '.join(res['bad'][:5]))
    today = {(a['r'], a['k']): a['add'] for a in res['adds']}
    restored, fixed, cleared = [], [], []
    for r, c, v, kind in pre:
        k, cell = c - Z, f'{gl(c)}{r}'
        if kind == 'stock':
            ch = choices.get(cell)
            if ch is None: raise ValueError(f'{cell} {_lab(ws, r)} {SIZES[k]} 현재고 칸을 어떻게 할지 골라 주세요.')
            if ch == 'restore':
                ws.cell(r, c).value = expected(r, c, adj); restored.append(f'{cell} {_lab(ws, r)} {SIZES[k]}')
            else:
                target = _num(v) - today.get((r, k), 0) if ch == 'actual' else int(ch)
                fixed.append(_set_stock(ws, ins, r, k, target))
        elif kind == 'noadj':
            ac = ws.cell(r, OP + k)
            if ac.value not in (None, 0, ''): cleared.append({'cell': ac.coordinate, 'label': _lab(ws, r), 'size': SIZES[k], 'old': ac.value})
            ac.value = None
            ws.cell(r, c).value = expected(r, c, adj)
        elif kind == 'formula':        # 합계·입고 연결 칸은 원래 수식으로
            ws.cell(r, c).value = expected(r, c, adj); restored.append(f'{cell} {_lab(ws, r)}')
    zeroed = []
    for r in range(R0, R1 + 1):          # 마이너스 현재고 -> 0 (사용자 고정 규칙 12/1)
        for k in range(6):
            if _calc(ws, ins, r, k) < 0: zeroed.append(_set_stock(ws, ins, r, k, 0))
    left = [x for x in _broken(ws) if x[3] != 'odd']
    if left: raise ValueError(f'현재고 수식 점검에 실패했습니다 ({gl(left[0][1])}{left[0][0]}). 담당자에게 알려 주세요.')
    wb.calculation.fullCalcOnLoad = True  # 엑셀에서 열 때 다시 계산
    wb.save(out)
    res.update({'restored': restored, 'fixed': fixed, 'zeroed': zeroed, 'cleared': cleared})
    return res



# ---------------- 새 달 시작 (대표 요청 12/30) ----------------
# 현재고는 그대로 두고 기초재고(H~M)에 옮김 (마이너스는 0, 재고조정은 기초재고에 넣고 지움),
# 출고 1~31일(HJ~OM)·재고조정(OP~OU)·청바지입고 시트 재단 출고(AA~II)·봉제품 입고(IJ~PM) 숫자를 지우고
# 두 시트 1~4행의 'N월' 글자를 새 달로 바꿈. 수식은 건드리지 않음. 짧은 달도 29~31일 글자는 그대로 (대표 답 12/31)
_MON = re.compile(r'(\d+)(\s*)월')


def _month_of(ws):
    """출고 1일 칸 머리글의 '몇 월' (없으면 None)"""
    m = _MON.search(str(ws.cell(3, HJ).value or ''))
    return int(m.group(1)) if m else None


def _roll(wb, ws, ins, month):
    if _broken(ws) and [x for x in _broken(ws) if x[3] != 'odd']:
        raise ValueError('현재고 수식이 깨진 칸이 있어서 새 달을 시작하지 않았습니다. 먼저 출고를 넣으면서 현재고 칸을 고쳐 주세요.')
    num = lambda v: isinstance(v, (int, float)) and not isinstance(v, bool)
    res = {'base': [], 'neg': [], 'labels': 0, 'old_month': _month_of(ws), 'month': month}
    cur = {(r, k): _calc(ws, ins, r, k) for r in range(R0, R1 + 1) for k in range(6)}
    res['stock'] = sum(max(v, 0) for v in cur.values())
    for (r, k), v in cur.items():
        new = max(v, 0)
        if v < 0: res['neg'].append({'label': _lab(ws, r), 'size': SIZES[k], 'stock': v})
        c = ws.cell(r, H + k)
        if (c.value if num(c.value) else None) != new and not (c.value is None and new == 0):
            res['base'].append({'label': _lab(ws, r), 'size': SIZES[k], 'old': c.value, 'new': new}); c.value = new

    def clear(sh, c1, c2, r1, r2):
        n = s = 0
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                v = sh.cell(r, c).value
                if num(v): n += 1; s += v; sh.cell(r, c).value = None
        return {'cells': n, 'qty': s}
    res['out'] = clear(ws, HJ, OM, R0, R1)
    res['adj'] = clear(ws, OP, OP + 5, R0, R1)
    res['cut'] = clear(ins, ci('AA'), ci('II'), R0 + 1, R1 + 1)
    res['in'] = clear(ins, ci('IJ'), ci('PM'), R0 + 1, R1 + 1)
    for sh in (ws, ins):
        for r in range(1, 5):
            for cell in sh[r]:
                v = cell.value
                if isinstance(v, str) and not v.startswith('=') and _MON.search(v):
                    cell.value = _MON.sub(lambda m: f'{month}{m.group(2)}월', v, count=1); res['labels'] += 1
    return res


def month_preview(stock, month):
    """새 달 시작 미리보기: 저장하지 않음"""
    wb, ws, ins = _open(stock)
    return _roll(wb, ws, ins, int(month))


def month_make(stock, month, out):
    wb, ws, ins = _open(stock)
    res = _roll(wb, ws, ins, int(month))
    after = sum(_calc(ws, ins, r, k) for r in range(R0, R1 + 1) for k in range(6))
    if after != res['stock']: raise ValueError(f'현재고가 맞지 않아 저장하지 않았습니다 ({res["stock"]} -> {after}). 담당자에게 알려 주세요.')
    wb.calculation.fullCalcOnLoad = True
    wb.save(out)
    return res

if __name__ == '__main__':
    if len(sys.argv) < 5: sys.exit(__doc__)
    stock, day, out, *ships = sys.argv[1:]
    import os
    r = make(stock, [(p, os.path.basename(p)) for p in ships], int(day), out)
    print(f"{r['header']} 칸에 {r['matched']}장 기입 (배송 파일 {r['total']}장)")
    for a in r['adds']: print(f"  {a['cell']} {a['label']} {a['size']}: {a['old']} -> {a['new']}")
    for z in r['zeroed']: print(f"  0으로: {z['label']} {z['size']} {z['stock_old']} -> 0 (기초재고 {z['base_old']} -> {z['base_new']})")
    print('저장:', out)
