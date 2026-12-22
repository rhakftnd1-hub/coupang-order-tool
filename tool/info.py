"""사이트용: 올린 쿠팡 발주 파일을 빨리 훑어서 요약만 돌려줌 (발주서는 만들지 않음)
사용: python3 info.py 원본.xlsx  ->  JSON 한 줄
  reg: 가장 빠른 발주등록일(YYYYMMDD), centers: 센터 수, qty: 발주수량 합계,
  dates: 입고예정일 목록, pos: 발주번호 목록, pairs: '센터|입고일' 목록, error: 문제 있으면 이유
매입가·회송담당자 칸은 읽지도 돌려주지도 않음."""
import sys, os, json, re, datetime as _dt
import openpyxl

NEED = ['발주번호', '물류센터', '상품바코드', '상품이름', '발주수량']


def norm_date(v):
    """날짜 -> 'YYYYMMDD' (build.py의 norm_date와 같은 규칙)"""
    if v in (None, ''): return ''
    if isinstance(v, (_dt.datetime, _dt.date)): return v.strftime('%Y%m%d')
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        n = int(v)
        if 19000101 <= n <= 29991231: return str(n)
        if 20000 < n < 80000: return (_dt.date(1899, 12, 30) + _dt.timedelta(days=n)).strftime('%Y%m%d')
        return str(v).strip()
    t = str(v).strip()
    if t.endswith('.0') and t[:-2].isdigit(): t = t[:-2]
    m = re.match(r'^(\d{4})[-./ ]?(\d{1,2})[-./ ]?(\d{1,2})', t)
    if m: return f'{int(m.group(1)):04d}{int(m.group(2)):02d}{int(m.group(3)):02d}'
    return t


def info(path):
    name = os.path.basename(path)
    try:
        wb = openpyxl.load_workbook(path, read_only=True)
    except Exception:
        return {'error': '엑셀 파일을 열 수 없습니다'}
    if '완성품입출고현황' in wb.sheetnames and '상품목록' not in wb.sheetnames:
        wb.close(); return {'stock': True}             # 재고 파일 (재고 대조용, stock.py)
    if '상품목록' not in wb.sheetnames:
        return {'error': "쿠팡 발주 파일이 아닌 것 같습니다 ('상품목록' 시트가 없음)"}
    ws = wb['상품목록']; ws.reset_dimensions()          # 파일에 적힌 크기가 틀린 경우가 있어서 다시 셈
    it = ws.iter_rows(values_only=True)
    hdr = [str(h).strip() if h is not None else '' for h in (next(it, None) or [])]
    miss = [h for h in NEED if h not in hdr]
    if miss:
        return {'error': f"쿠팡 발주 파일이 아닌 것 같습니다 (머리글에 {', '.join(miss)} 칸이 없음)"}
    ix = {h: hdr.index(h) for h in NEED}
    ia = next((i for i, h in enumerate(hdr) if h.replace(' ', '').startswith('입고예정')), None)
    irg = hdr.index('발주등록일시') if '발주등록일시' in hdr else None
    pos, centers, dates, pairs, regs, qty = set(), set(), set(), set(), [], 0
    for r in it:
        if r is None or len(r) <= max(ix.values()) or r[ix['상품이름']] in (None, ''): continue
        c = str(r[ix['물류센터']]); d = norm_date(r[ia]) if ia is not None and len(r) > ia else ''
        pos.add(str(r[ix['발주번호']])); centers.add(c); dates.add(d); pairs.add(f'{c}|{d}')
        try: qty += int(round(float(str(r[ix['발주수량']] or 0).replace(',', ''))))
        except ValueError: pass
        if irg is not None and len(r) > irg:
            g = norm_date(r[irg])[:8]
            if len(g) == 8 and g.isdigit(): regs.append(g)
    wb.close()
    if not pos:
        return {'error': '발주 줄이 하나도 없습니다'}
    return {'reg': min(regs) if regs else '', 'centers': len(centers), 'qty': qty,
            'dates': sorted(dates), 'pos': sorted(pos), 'pairs': sorted(pairs)}


if __name__ == '__main__':
    print(json.dumps(info(sys.argv[1]), ensure_ascii=False))
