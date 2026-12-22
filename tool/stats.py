"""발주 통계용 요약 (사용자 12/22). 완성된 발주서 xlsx의 '원본데이터' 시트에서 통계에 쓸 칸만 뽑음.
매입가·회송담당자 같은 칸은 원본데이터에 원래 없고, 여기서도 읽지 않음.
한 줄 = [발주번호, 상품바코드, 발주등록일(YYYYMMDD 또는 ''), 물류센터, 원단, 옷, 사이즈, 색상, 발주수량]
사용: python3 tool/stats.py 결과.xlsx  -> JSON"""
import sys, json, re
import openpyxl

COLS = ['발주번호', '상품바코드', '발주등록일시', '물류센터', '원단', '옷', '사이즈', '색상', '발주수량']


def _s(v): return '' if v is None else str(v).strip()


def _date(v):
    if hasattr(v, 'strftime'): return v.strftime('%Y%m%d')
    m = re.match(r'^(\d{4})[-./ ]?(\d{1,2})[-./ ]?(\d{1,2})', _s(v))
    return f'{int(m.group(1)):04d}{int(m.group(2)):02d}{int(m.group(3)):02d}' if m else ''


def summarize(path):
    ws = openpyxl.load_workbook(path, read_only=True)['원본데이터']
    it = ws.iter_rows(values_only=True)
    hdr = [_s(h) for h in next(it)]
    idx = [hdr.index(c) if c in hdr else None for c in COLS]
    out = []
    for r in it:
        g = lambda k: r[idx[k]] if idx[k] is not None and idx[k] < len(r) else None
        if not _s(g(0)) or not _s(g(1)): continue
        try: q = int(round(float(_s(g(8)).replace(',', '') or 0)))
        except ValueError: q = 0
        out.append([_s(g(0)), _s(g(1)), _date(g(2)), _s(g(3)), _s(g(4)) or '(모름)', _s(g(5)) or '(모름)', _s(g(6)), _s(g(7)), q])
    return out


if __name__ == '__main__':
    print(json.dumps(summarize(sys.argv[1]), ensure_ascii=False))
