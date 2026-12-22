"""재고 대조 (대표 결정 12/22): 발주 수량과 재고 파일 '완성품입출고현황' 시트의 '현 재고'(사이즈별)를 비교해서 모자란 상품을 보여 줌.
발주서는 그대로 다 만들고 표시만 함. 재고 파일은 매번 발주 파일과 같이 올림 (저장하지 않음).
  품목 짝 (대표 확인 12/22): 3M -> 맨투맨, 3H -> 후드티, 기모M -> 맨투맨 기모, 기모H -> 후드티 기모, 반팔 -> 반팔티
  나염 상품도 같은 품목·색·사이즈 무지 재고에서 찍으므로 무지와 합쳐서 셈
사용: python3 tool/stock.py 재고.xlsx 결과.xlsx   (결과.xlsx의 '원본데이터' 시트로 비교)"""
import sys, os
from collections import OrderedDict
import openpyxl

SHEET = '완성품입출고현황'
FAB_TO_ITEM = {'3M': '맨투맨', '3H': '후드티', '기모M': '맨투맨 기모', '기모H': '후드티 기모', '반팔': '반팔티'}
COLOR_ALIAS = {('반팔티', '파스텔블루'): '블루'}      # 재고 파일 반팔티 '블루' = 쿠팡 '파스텔블루' (대표 12/22)


def _s(v): return '' if v is None else str(v).strip()


def is_stock_file(path):
    try: return SHEET in openpyxl.load_workbook(path, read_only=True).sheetnames
    except Exception: return False


def read_stock(path):
    """-> {(품명, 칼라, 사이즈): 수량 또는 None(칸이 비었거나 숫자가 아님)}"""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    if SHEET not in wb.sheetnames: raise ValueError(f"재고 파일에 '{SHEET}' 시트가 없습니다")
    rows = [list(r) for r in wb[SHEET].iter_rows(values_only=True)]
    hy = next((i for i, r in enumerate(rows[:20]) if '품명' in [_s(x) for x in r] and '칼라' in [_s(x) for x in r]), None)
    if hy is None or hy == 0: raise ValueError("재고 파일에서 '품명·칼라' 머리글을 못 찾았습니다")
    hdr, grp = [_s(x) for x in rows[hy]], [_s(x) for x in rows[hy - 1]]
    ip, ic = hdr.index('품명'), hdr.index('칼라')
    g = next((i for i, x in enumerate(grp) if x.replace(' ', '') == '현재고'), None)       # 사이즈별 '현 재고' 묶음 시작 칸
    if g is None: raise ValueError("재고 파일에서 사이즈별 '현 재고' 칸을 못 찾았습니다")
    cols = OrderedDict()
    for j in range(g, len(hdr)):
        if j > g and grp[j]: break                    # 다음 묶음(날짜 등) 시작
        if hdr[j]: cols[hdr[j].upper()] = j
    st, empty = {}, 0
    for r in rows[hy + 1:]:
        item, col = _s(r[ip] if ip < len(r) else None), _s(r[ic] if ic < len(r) else None)
        if not item or not col: continue
        for sz, j in cols.items():
            v = r[j] if j < len(r) else None
            if isinstance(v, (int, float)): st[(item, col, sz)] = int(round(v))
            else: st[(item, col, sz)] = None; empty += 1
    if st and all(v is None for v in st.values()):
        raise ValueError("재고 숫자가 모두 비어 있습니다. 재고 파일을 엑셀에서 한 번 열어 저장한 뒤 올려 주세요")
    return st


def order_lines(result):
    """결과 파일 '원본데이터' 시트 -> [(원단, 나염, 사이즈, 색상, 수량)]"""
    ws = openpyxl.load_workbook(result, read_only=True)['원본데이터']
    it = ws.iter_rows(values_only=True); h = [_s(x) for x in next(it)]
    ix = {k: h.index(k) for k in ('원단', '나염', '사이즈', '색상', '발주수량')}
    out = []
    for r in it:
        if r[ix['발주수량']] in (None, ''): continue
        out.append((_s(r[ix['원단']]), _s(r[ix['나염']]), _s(r[ix['사이즈']]).upper(), _s(r[ix['색상']]), int(r[ix['발주수량']])))
    return out


def compare(lines, st):
    """-> dict(short=[(품명, 칼라, 사이즈, 발주, 재고, 부족, 나염 포함 여부)], missing=[(품명, 칼라, 사이즈, 발주)],
               ok=맞는 상품 수, skipped=대조 안 한 장수, skipped_kinds=[원단 …])"""
    need, prt, skip, kinds = OrderedDict(), set(), 0, OrderedDict()
    for fab, nam, sz, col, q in lines:
        item = FAB_TO_ITEM.get(fab)
        if not item: skip += q; kinds[fab or '(미분류)'] = 1; continue
        k = (item, COLOR_ALIAS.get((item, col), col), sz)
        need[k] = need.get(k, 0) + q
        if nam and nam != '무지': prt.add(k)
    short, missing, ok = [], [], 0
    for k, q in need.items():
        have = st.get(k)
        if have is None: missing.append(k + (q,))
        elif have < q: short.append(k + (q, have, q - have, k in prt))
        else: ok += 1
    SZ = ['XS', 'S', 'M', 'L', 'XL', '2XL', '3XL', '4XL', '5XL']
    key = lambda x: (list(FAB_TO_ITEM.values()).index(x[0]), x[1], SZ.index(x[2]) if x[2] in SZ else 99, x[2])
    short.sort(key=key); missing.sort(key=key)
    return dict(short=short, missing=missing, ok=ok, skipped=skip, skipped_kinds=list(kinds))


def check(stock_path, result):
    return compare(order_lines(result), read_stock(stock_path))


def report(c):
    out = [f"재고 대조: 모자람 {len(c['short'])}개 상품 ({sum(x[5] for x in c['short']):,}장) · 재고 파일에 없음 {len(c['missing'])}개 · 충분 {c['ok']}개"]
    for it, col, sz, q, have, lack, p in c['short']: out.append(f'  모자람 {it} {col} {sz}: 발주 {q} / 재고 {have} -> {lack}장 부족' + (' (나염 포함)' if p else ''))
    for it, col, sz, q in c['missing']: out.append(f'  재고 파일에 없음 {it} {col} {sz}: 발주 {q}장')
    if c['skipped']: out.append(f"  대조 안 함 {c['skipped']:,}장 ({', '.join(c['skipped_kinds'])}: 재고 파일 품목과 짝이 안 정해짐)")
    return '\n'.join(out)


if __name__ == '__main__':
    if len(sys.argv) < 3: raise SystemExit(__doc__)
    print(report(check(sys.argv[1], sys.argv[2])))
