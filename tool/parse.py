import re
FABRICS = ['기모M','기모H','3M','3H','쭈리']
GARMENT = {'맨투맨':'맨투맨','후드티':'후드','후드':'후드','스웻팬츠':'스웻팬츠','반팔티셔츠':'반팔티','반팔티':'반팔티'}
SIZE_RE = re.compile(r'^(S|M|L|XL|\dXL|XS|FREE|F|롱\w+|기본\w+|숏\w+|\d+)$', re.I)
LEN_WORDS = ('기본', '롱', '숏')   # 바지 기장: '기본 흑청 XL'처럼 떨어져 있으면 사이즈 앞에 붙임
DEFAULT_FABRIC = {'맨투맨':'3M','후드':'3H'}

def parse(name):
    """상품이름 -> (원단, 나염, 옷, 사이즈, 색상, 확인필요메모)"""
    note = []
    t = name.split()
    if t and t[0] == '엘라모':
        t = t[1:]
    # '반팔 에이블 티셔츠 XL 블랙' / '반팔 무지 티셔츠 L 화이트' (2026-12-15 트럭 발주에서 확인)
    if t and t[0] == '반팔' and '티셔츠' in t:
        k = t.index('티셔츠'); tail = t[k+1:]
        size = next((w for w in tail if SIZE_RE.match(w)), '')
        return ('반팔', ''.join(t[1:k]) or '무지', '반팔티', size, ''.join(w for w in tail if w != size),
                '' if size else '사이즈 확인')
    # '남성 워싱 와이드 밴딩 데님 팬츠 연청 기본XL' / '여성 반밴딩 데님 기본 흑청 XL'
    if '데님' in t:
        k = t.index('데님'); head = t[:k]
        tail = t[k+1:]
        if tail and tail[0] == '팬츠': tail = tail[1:]
        ln = ''.join(w for w in tail if w in LEN_WORDS)
        tail = [w for w in tail if w not in LEN_WORDS]
        size = next((w for w in tail if SIZE_RE.match(w)), '')
        color = ''.join(w for w in tail if w != size)
        return ('데님', ''.join(head) or '데님', '데님팬츠', ln + size, color, '' if size else '사이즈 확인')
    # '청바지 L.LM2003 와이드 28 연청' -> 데님 (사용자 12/18: 데님 30장 기준)
    if t and t[0] == '청바지':
        tail = t[1:]
        size = next((w for w in tail if SIZE_RE.match(w)), '')
        k = tail.index(size) if size else len(tail)
        return ('데님', ''.join(tail[:k]) or '청바지', '데님팬츠', size, ''.join(tail[k+1:]), '' if size else '사이즈 확인')
    # '기본 독수리 트레이닝팬츠 L 블랙' / '7부 무지 트레이닝팬츠 M 그레이' / '조거 무지 …' (사용자 12/18: 기본·조거 40장, 7부 90장)
    # '엘라모 머슬핏 반바지 L 네이비' (사용자 12/18: 부피 작아 한 박스 70~80장)
    for gw, fab_ in (('트레이닝팬츠', '트레이닝'), ('반바지', '반바지')):
        if gw in t:
            k = t.index(gw); tail = t[k+1:]
            size = next((w for w in tail if SIZE_RE.match(w)), '')
            return (fab_, ''.join(t[:k]) or '무지', gw, size, ''.join(w for w in tail if w != size), '' if size else '사이즈 확인')
    gi = next((i for i, w in enumerate(t) if w in GARMENT), None)
    if gi is None:
        return ('(미분류)', '', '', '', '', '옷 종류를 못 찾음')
    garment = GARMENT[t[gi]]
    tail = t[gi+1:]
    size = next((w for w in tail if SIZE_RE.match(w)), '')
    color = ''.join(w for w in tail if w != size)
    if not size: note.append('사이즈 확인')
    head = t[:gi]
    joined = ''.join(head)
    if garment == '스웻팬츠':           # 바지류: 모델명이 곧 원단/나염 구분
        model = '사이드패널' if '사이드패널' in joined else ('와이드원턱' if '와이드원턱' in joined else joined)
        return (model, model, garment, size, color, ' / '.join(note))
    if garment == '반팔티':
        return ('반팔', ''.join(head) or '무지', garment, size, color, ' / '.join(note))
    if '반집업' in head:                  # 반집업/트랙 카라 맨투맨: 별도 품목
        return ('반집업카라', ''.join(head), garment, size, color, ' / '.join(note))
    fabric = next((w for w in head if w in FABRICS), None)
    if fabric:
        head = [w for w in head if w != fabric]
    else:
        fabric = DEFAULT_FABRIC.get(garment)
        if fabric is None:
            fabric = '(미분류)'; note.append('원단 표기 없음')

    if fabric == '쭈리':
        head = [w for w in head if w not in ('컴포트', '오버핏')]
    print_ = ''.join(head) or '무지'
    return (fabric, print_, garment, size, color, ' / '.join(note))
