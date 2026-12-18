"""사이트에서 등록한 새 품목 (tool/items.json).
기존 규칙으로 '옷 종류를 못 찾음'이 된 상품에만 씀. 기존 품목의 규칙은 바꾸지 않음.

items.json 모양 (사이트 [새 품목 등록]이 씀):
{"items": [{"name": "카라티",            품목 이름 (발주서 '옷'·'원단' 칸)
            "keyword": "카라티셔츠",      상품이름에 이 단어(띄어쓰기 단위, 여러 단어 가능)가 있으면 이 품목
            "box": {"기본": 50, "2XL": 45},   택배 한 박스 최대 장수. 사이즈별로 다르면 그 사이즈만 적음
            "truck": 60,                 트럭(파레트) 박스 최대 장수
            "weight": {"M": 0.2},        한 장 무게 kg (안 잰 사이즈는 빼 둠 -> 장수로만 나눔)
            "volume": 1,                 '약 40장' 박스를 셀 때 한 장을 몇 장으로 칠지 (맨투맨 1, 반팔 0)
            "rename": [["엘라모 ", ""]],  발주서·바코드 이름에서 바꿀 말 [원래, 새] (새가 ""이면 빼기)
            "color": "FBB1FB",           칸 색
            "added": "2026-12-18"}]}
"""
import json, os

PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'items.json')
ITEMS, PROBLEMS = [], []


def _ok(it):
    """한 품목이 쓸 수 있는 모양인지. 문제가 있으면 이유(문자열), 없으면 ''"""
    if not isinstance(it, dict): return '모양이 잘못됨'
    if not str(it.get('name', '')).strip(): return '품목 이름 없음'
    if not str(it.get('keyword', '')).split(): return '알아보는 단어 없음'
    box = it.get('box')
    if not isinstance(box, dict) or not all(isinstance(v, int) and v > 0 for v in box.values()) or '기본' not in box:
        return '택배 박스 장수가 잘못됨'
    if not isinstance(it.get('truck'), int) or it['truck'] <= 0: return '트럭 박스 장수가 잘못됨'
    w = it.get('weight', {})
    if not isinstance(w, dict) or not all(isinstance(v, (int, float)) and v > 0 for v in w.values()): return '무게가 잘못됨'
    if not isinstance(it.get('volume'), (int, float)) or it['volume'] < 0: return '부피가 잘못됨'
    rn = it.get('rename', [])
    if not isinstance(rn, list) or not all(isinstance(p, list) and len(p) == 2 and all(isinstance(s, str) for s in p) and p[0] for p in rn):
        return '이름 바꾸기가 잘못됨'
    return ''


def load_raw(path=PATH):
    """items.json의 품목 목록 그대로 (없으면 [])"""
    if not os.path.exists(path): return []
    with open(path, encoding='utf-8') as f: return json.load(f).get('items', [])


def use(raw):
    """품목 목록을 검사해서 쓸 수 있는 것만 ITEMS로"""
    global ITEMS
    ITEMS, PROBLEMS[:] = [], []
    for it in raw:
        why = _ok(it)
        if why: PROBLEMS.append(f"등록 품목 '{it.get('name', '?') if isinstance(it, dict) else '?'}' 건너뜀: {why}"); continue
        it = dict(it); it['name'] = str(it['name']).strip(); it['kw'] = str(it['keyword']).split()
        it['box'] = {str(k).upper() if k != '기본' else k: v for k, v in it['box'].items()}
        it['weight'] = {str(k).upper(): float(v) for k, v in it.get('weight', {}).items()}
        it.setdefault('rename', []); it.setdefault('color', None)
        ITEMS.append(it)
    ITEMS.sort(key=lambda it: -len(it['kw']))      # 긴 단어부터 (예: '7부 티셔츠'가 '티셔츠'보다 먼저)


def load(path=PATH):
    try:
        raw = load_raw(path)
    except Exception as e:
        use([]); PROBLEMS.append(f'품목표(items.json)를 읽지 못해 등록 품목을 쓰지 않았습니다: {e}'); return
    use(raw)


def match(words):
    """단어 목록에서 등록 품목 찾기 -> (품목, 시작, 끝) 또는 None"""
    for it in ITEMS:
        n = len(it['kw'])
        for i in range(len(words) - n + 1):
            if words[i:i + n] == it['kw']: return it, i, i + n
    return None


def by_gar(gar):
    """parse()가 돌려준 '옷' 값으로 등록 품목 찾기"""
    for it in ITEMS:
        if it['name'] == gar: return it
    return None


def rename(name, it):
    s = ' ' + name + ' '
    for a, b in it['rename']:
        s = s.replace(a, b)
    return ' '.join(s.split())


load()
