import re
import items as _items   # 사이트에서 등록한 새 품목 (items.json)
FABRICS = ['기모M','기모H','3M','3H','쭈리']
GARMENT = {'맨투맨':'맨투맨','후드티':'후드','후드':'후드','스웻팬츠':'스웻팬츠','반팔티셔츠':'반팔티','반팔티':'반팔티'}
# 숫자 사이즈는 1~2자리만 (데님 28, 솔트워싱 1~4). 'L.LM2003'의 2003 같은 모델번호를 사이즈로 잡지 않게
SIZE_RE = re.compile(r'^(S|M|L|XL|\dXL|XS|FREE|F|롱\w+|기본\w+|숏\w+|\d{1,2})$', re.I)
LEN_WORDS = ('기본', '롱', '숏')   # 바지 기장: '기본 흑청 XL'처럼 떨어져 있으면 사이즈 앞에 붙임 (모든 품목)
DEFAULT_FABRIC = {'맨투맨':'3M','후드':'3H'}
UNKNOWN_FABRIC = ('양기모', '기모', '피그먼트')   # 등록 안 된 원단: 3M/3H로 덮지 않고 확인필요
EN_COLOR = {'Charcoal': '차콜', 'Olive': '올리브', 'Black': '블랙', 'Navy': '네이비', 'Navi': '네이비', 'Grey': '그레이', 'Gray': '그레이',
            'Ivory': '아이보리', 'Oatmeal': '오트밀', 'Khaki': '카키', 'Brown': '브라운', 'Beige': '베이지', 'White': '화이트', 'Blue': '블루'}

def _size_color(tail):
    """꼬리 단어들 -> (사이즈, 색상). 떨어진 기장('기본 L')은 사이즈 앞에 붙이고, 사이즈는 대문자, 영문 색은 한글로"""
    ln = ''.join(w for w in tail if w in LEN_WORDS)
    tail = [w for w in tail if w not in LEN_WORDS]
    size = next((w for w in tail if SIZE_RE.match(w)), '')
    color = ''.join(EN_COLOR.get(w, w) for w in tail if w != size)
    size = size.upper()
    if ln and size and not size.startswith(LEN_WORDS): size = ln + size
    return size, color

def parse(name):
    """상품이름 -> (원단, 나염, 옷, 사이즈, 색상, 확인필요메모)"""
    note = []
    t = [w for w in name.split() if w != 'SW']
    if t and t[0] == '엘라모':
        t = t[1:]
    # '엘라모 머슬핏 반바지 L 네이비' (사용자 12/18: 부피 작아 한 박스 70~80장). '데님 반바지'도 반바지로 (데님보다 먼저)
    if '반바지' in t:
        k = t.index('반바지'); size, color = _size_color(t[k+1:])
        return ('반바지', ''.join(t[:k]) or '무지', '반바지', size, color, '' if size else '사이즈 확인')
    # '반팔 에이블 티셔츠 XL 블랙' / '오버핏 반팔 티셔츠 L 화이트' (반팔이 맨 앞이 아니어도)
    if '반팔' in t and '티셔츠' in t:
        k = t.index('티셔츠'); size, color = _size_color(t[k+1:])
        return ('반팔', ''.join(w for w in t[:k] if w != '반팔') or '무지', '반팔티', size, color,
                '' if size else '사이즈 확인')
    # '남성 워싱 와이드 밴딩 데님 팬츠 연청 기본XL' / '여성 반밴딩 데님 기본 흑청 XL'
    if '데님' in t:
        k = t.index('데님'); head = [w for w in t[:k] if w != '여성']   # 피벗 이름에서 '여성' 빼기 (사용자 12/21)
        tail = t[k+1:]
        if tail and tail[0] == '팬츠': tail = tail[1:]
        size, color = _size_color(tail)
        return ('데님', ''.join(head) or '데님', '데님팬츠', size, color, '' if size else '사이즈 확인')
    # '청바지 L.LM2003 와이드 28 연청' -> 데님 (사용자 12/18: 데님 30장 기준)
    if t and t[0] == '청바지':
        tail = t[1:]
        size = next((w for w in tail if SIZE_RE.match(w)), '')
        k = tail.index(size) if size else len(tail)
        return ('데님', ''.join(tail[:k]) or '청바지', '데님팬츠', size.upper(), ''.join(EN_COLOR.get(w, w) for w in tail[k+1:]), '' if size else '사이즈 확인')
    # '기본 독수리 트레이닝팬츠 L 블랙' / '7부 무지 트레이닝팬츠 M 그레이' / '조거 무지 …' (사용자 12/18: 기본·조거 40장, 7부 90장)
    if '트레이닝팬츠' in t:
        k = t.index('트레이닝팬츠'); size, color = _size_color(t[k+1:])
        return ('트레이닝', ''.join(t[:k]) or '무지', '트레이닝팬츠', size, color, '' if size else '사이즈 확인')
    gi = next((i for i, w in enumerate(t) if w in GARMENT), None)
    if gi is None:
        m = _items.match(t)          # 기존 규칙으로 못 찾은 상품만 등록 품목에서 찾음
        if m:
            it, a, b = m; size, color = _size_color(t[b:])
            return (it['name'], ''.join(t[:a]) or '무지', it['name'], size, color, '' if size else '사이즈 확인')
        return ('(미분류)', '', '', '', '', '옷 종류를 못 찾음')
    garment = GARMENT[t[gi]]
    size, color = _size_color(t[gi+1:])
    if not size: note.append('사이즈 확인')
    head = t[:gi]
    joined = ''.join(head)
    if garment == '스웻팬츠':           # 바지류: 모델명이 곧 원단/나염 구분
        model = '사이드패널' if '사이드패널' in joined else ('와이드원턱' if '와이드원턱' in joined else joined)
        return (model, model, garment, size, color, ' / '.join(note))
    if garment == '반팔티':
        return ('반팔', ''.join(head) or '무지', garment, size, color, ' / '.join(note))
    if '반집업' in head or '트랙' in head:      # 반집업/트랙 카라 맨투맨: 별도 품목
        return ('반집업카라', ''.join(head), garment, size, color, ' / '.join(note))
    fabric = next((w for w in head if w in FABRICS), None)
    if fabric:
        head = [w for w in head if w != fabric]
    elif '솔트워싱' in head or '컴포트' in head:  # '쭈리'가 빠져도 컴포트·솔트워싱은 쭈리 원단
        fabric = '쭈리'
    elif any(w in UNKNOWN_FABRIC for w in head):  # 양기모·기모·피그먼트 등: 3M/3H로 덮지 않음
        fabric = '(미분류)'; note.append('원단 확인 (' + next(w for w in head if w in UNKNOWN_FABRIC) + ')')
    else:
        fabric = DEFAULT_FABRIC.get(garment)
        if fabric is None:
            fabric = '(미분류)'; note.append('원단 표기 없음')

    if fabric == '쭈리':
        head = [w for w in head if w not in ('컴포트', '오버핏')]
    print_ = ''.join(head) or '무지'
    return (fabric, print_, garment, size, color, ' / '.join(note))
