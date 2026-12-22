"""발주서(물류센터별 블록) 규칙: 박스 적재량, 상품이름 표기, 칸 색상"""
import math, colorsys
BIG = {'2XL', '3XL', '4XL', '5XL'}

from weights import weight_of
import items as _items   # 사이트에서 등록한 새 품목 (items.json)
from parse import parse as _parse
WEIGHT_LIMIT = 26.0   # 택배 박스 한도 kg

WEIGHT_MARGIN = 1.25  # 평소에는 26kg보다 1~1.5kg 덜 담아 여유 (사용자 12/18). 꽉 채워야 할 때(tight)만 26kg까지

def capacity(fab, gar, size, name, tight=False):
    """한 박스 최대 장수 = 박스가 닫히는 장수(기준표)와 '무게 한도 / 한 장 무게' 중 작은 쪽 (무게를 잰 옷만).
    tight=False: 24.75kg 기준 (여유), tight=True: 26kg 기준 (안 그러면 10박스가 될 때만, 사용자 12/18)"""
    c = _capacity_table(fab, gar, size, name)
    w = weight_of(fab, gar, size, name)
    lim = WEIGHT_LIMIT - (0 if tight else WEIGHT_MARGIN)
    return min(c, int(lim / w + 1e-9)) if w else c

_GIMO_M_ONE = False   # plan_center가 박스 줄이기를 시험할 때만 True

def count_weight(row):
    """택배 '약 40장'을 셀 때 한 장을 몇 장으로 칠지 (사용자 12/18: 기모는 부피가 커서 섞이면 안 닫힘).
    반팔 0 (장수에 안 셈), 기모M 1.1, 기모H 1.5, 나머지 1"""
    fab, gar, name = row[6], row[8], row[4]
    it = _items.by_gar(gar)
    if it: return it['volume']
    if gar == '반팔티' or '반팔' in name: return 0
    if fab == '기모M': return 1.0 if _GIMO_M_ONE else 1.1     # 1.25였다가 1215 대구2(기모M 18·기모H 6 섞인 35장) 한 박스 닫힘 -> 1.1 (사용자 12/18)
    if fab == '기모H': return 1.5
    if '반바지' in name: return 40 / 75                     # 반바지는 75장이 한 박스 (부피 비율, 사용자 12/18)
    if '트레이닝팬츠' in name and '7부' in name: return 40 / 90   # 7부 트레이닝팬츠는 90장이 한 박스
    return 1

def _capacity_table(fab, gar, size, name):
    """한 박스 최대 장수 (사용자 기준, 2026-12-08)"""
    it = _items.by_gar(gar)
    if it: return it['box'].get(str(size).upper(), it['box']['기본'])
    if gar == '반팔티' or '반팔' in name: return 100
    if '반바지' in name: return 75                                               # 머슬핏 반바지 한 박스 70~80장 (사용자 12/18)
    if '트레이닝팬츠' in name: return 90 if '7부' in name else 40                 # 기본·조거 40, 7부 90 (사용자 12/18)
    if fab == '기모M': return {'2XL': 43, '3XL': 42, '4XL': 40, '5XL': 40}.get(size, 50)    # XL까지 50, 2XL 43, 3XL 42, 4·5XL 40 (사용자 12/18)
    if fab == '기모H': return {'S': 33, 'M': 33, 'L': 33, 'XL': 32, '2XL': 32, '3XL': 30, '4XL': 30}.get(size, 30)
    if '반집업' in name or '트랙' in name: return 45 if size in BIG else 50      # 3M과 같음
    if '컴포트' in name or '솔트워싱' in name: return 33 if gar == '후드' else 35   # 부피로는 맨투맨 35·후드 33장 닫힘, 무게는 무게표로 따로 (사용자 12/18)
    if gar == '스웻팬츠': return 35                                                 # 사이드패널·와이드원턱 (사용자 12/18: 40 -> 35, 부피 커서 닫힘 애매)
    if '데님' in name or '청바지' in name: return 30                              # 데님 (사용자 기준 2026-12-08)
    if fab == '쭈리': return 45 if size in BIG else 50                            # 3M과 같은 무게
    if gar == '맨투맨' and fab in ('3M', None, '(미분류)'): return 43 if size in ('3XL', '4XL', '5XL') else 50   # 2XL까지 50, 3·4XL 43 (사용자 12/18)
    if fab == '3H' or gar == '후드': return 43                                   # 부피로는 43장 닫힘, 무게(무게표)로 더 줄어듦 (사용자 12/18)
    return 40

BOX_TARGET = 40    # 한 박스 약 40장 (사용자 발주서 방식, 2026-12-08)
LOOKAHEAD = 6      # 40장을 맞추려고 건너뛰어 볼 수 있는 줄 수 (순서를 크게 흐트러뜨리지 않게)

def _fill(b, cap):
    """박스 채움 정도: 40장 기준(기모는 1.25·1.5장으로 셈, 반팔은 안 셈)과 무게(적재율) 기준 중 큰 쪽"""
    return max(sum(q * count_weight(r) for r, q in b) / BOX_TARGET, sum(q / cap(r) for r, q in b))

def truck_capacity(fab, gar, size, name):
    """트럭(파레트) 박스 최대 장수: 26kg 상관없이 박스에 다 들어가는 만큼 (사용자 예시 기준, 2026-12-15)"""
    it = _items.by_gar(gar)
    if it: return it['truck']
    if gar == '반팔티' or '반팔' in name: return 100
    if '컴포트' in name or '솔트워싱' in name: return 30
    if '반바지' in name: return 75
    if '트레이닝팬츠' in name: return 90 if '7부' in name else 40
    if gar == '스웻팬츠': return 40
    if '데님' in name or '청바지' in name: return 30
    if fab == '기모H': return 36
    if fab == '3H' or gar == '후드': return 40
    return 50                                     # 3M·기모M·쭈리·반집업 맨투맨

SPLIT_MIN = 5      # 트럭: 나눌 때 한 조각이 5장보다 작아지지 않게

def pack(lines, count_limit=None, load_max=1.0, allow_split=False, lookahead=LOOKAHEAD, big_lookahead=LOOKAHEAD, weighted=True):
    """발주 순서대로 박스에 담기.
    lines: [(row, qty, cap)] -> 박스별 [(row, qty)]
    count_limit: 박스당 최대 장수 (None이면 장수 제한 없음), load_max: 적재율 한도 (1.0 = 기준표 꽉 채움)
    allow_split: True면 박스에 남는 자리만큼 다음 상품을 나눠 담음 (트럭·꽉 채우기용)
    바로 뒤 lookahead 줄 안에서 통째로 들어가는 상품을 당겨 와 빈자리를 채움 (None이면 끝까지 찾음).
    나누는 건 '많은 수량'(반 박스 이상)만, 조각은 SPLIT_MIN장 이상. 소량 상품은 통째로 (사용자 트럭 예시)."""
    LA = lookahead if lookahead is not None else 10 ** 9
    CL = count_limit if count_limit else 10 ** 9
    # 장수 셈: 반팔은 안 셈 (90~100장, 사용자 12/15), weighted면 기모M 1.25·기모H 1.5장 (사용자 12/18)
    cw = lambda c, row=None: 0 if c >= 100 else (count_weight(row) if (weighted and row is not None) else 1)
    rem = []
    for idx, (row, q, c) in enumerate(lines):
        # 혼자 한 박스를 넘는 상품은 나눔 (안 나누는 모드에서는 무게 기준만 봄: 45장 한 줄은 그대로 한 박스)
        unit = max(1, min(int(CL / cw(c, row)) if cw(c, row) else 10 ** 9, int(load_max * c + 1e-9))) if allow_split else max(1, int(load_max * c + 1e-9))
        if q > unit and allow_split:                  # 고르게 나눔 (185장 -> 47/46/46/46, 자투리 안 생기게)
            k = math.ceil(q / unit)
            for j in range(k): rem.append([idx, row, q // k + (1 if j < q % k else 0), c, True])
            continue
        while q > unit:
            rem.append([idx, row, unit, c, True]); q -= unit
        if q > 0: rem.append([idx, row, q, c, False])
    boxes = []
    while rem:
        first = rem.pop(0)
        box = [first[:4]]; cnt, f = first[2] * cw(first[3], first[1]), first[2] / first[3]
        i = skipped = 0
        split_done = False
        while i < len(rem) and f < load_max - 1e-9:
            idx, row, q, c, chunk = rem[i]
            big = chunk or q / c >= load_max / 2        # 나눈 조각이거나 반 박스 이상 = 많은 수량
            if skipped >= ((big_lookahead if big_lookahead is not None else 10 ** 9) if big else LA):   # 멀리서 당겨 오는 건 소량 상품만 (큰 상품은 순서 유지)
                i += 1; continue
            if cnt + q * cw(c, row) <= CL + 1e-9 and f + q / c <= load_max + 1e-9:
                box.append(rem.pop(i)[:4]); cnt += q * cw(c, row); f += q / c
                continue
            if allow_split and big and not split_done:  # 많은 수량은 남는 자리만큼 나눠 담음 (가장 앞의 큰 상품 하나만)
                m = min(int((CL - cnt) / cw(c, row) + 1e-9) if cw(c, row) else 10 ** 9, int((load_max - f) * c + 1e-9))
                if m >= max(SPLIT_MIN, 0.2 * load_max * c) and q - m >= SPLIT_MIN:   # 자리가 박스의 20% 이상 남았을 때만
                    box.append([idx, row, m, c]); rem[i][2] -= m; cnt += m * cw(c, row); f += m / c
                    split_done = True
                    continue
            i += 1; skipped += 1
        box.sort(key=lambda x: x[0])                 # 박스 안은 발주 순서대로
        merged = []
        for idx, row, q, c in box:
            if merged and merged[-1][0] is row: merged[-1][1] += q
            else: merged.append([row, q])
        boxes.append([(r, q) for r, q in merged])
    return boxes

def split_boxes(lines):
    """택배 기본: 약 40장씩, 한 상품은 한 박스에만 (사용자 방식, 2026-12-08)"""
    boxes = pack(lines, BOX_TARGET, 1.0, False)
    caps = {id(r): c for r, _, c in lines}
    return boxes, [sum(q / caps[id(r)] for r, q in b) for b in boxes]

MAX_BOX = 9          # 택배: 한 센터·입고일 9박스 / 트럭: 파레트 하나에 9박스
STRAGGLER = 0.45    # 트럭: 적재율이 이보다 낮은 짤짤이 박스는 다른 박스(최대 STRAGGLER_TO까지)에 합침 (사용자 지시 12/18)
STRAGGLER_TO = 0.9
TRUCK_LIGHT = 0.7    # 트럭은 파레트 수만 지키면 가볍게 (3M 50장 기준 35장)

def eliminate(boxes, cap, limit, count_limit, allow_split, weight, only_below=None, weighted=True, soft=None):
    """박스 줄이기 (사용자 지시 2026-12-15: 박스 하나 약 2,000원, 줄일 수 있으면 줄임).
    가장 가벼운 박스부터, 그 안의 상품을 다른 박스 빈자리(적재율 limit, 장수 count_limit 이하)로 나눠 넣어
    박스 하나를 통째로 없앨 수 있으면 없앰. 넣을 곳은 같은 상품이 있는 박스 -> 무게가 가벼운 박스(맨투맨·반팔) 순.
    boxes: [[(row, qty, moved)]] -> 같은 모양. 옮긴 줄은 moved=True (하늘색), 받은 박스 맨 아래에 붙음.
    soft: 먼저 박스마다 이 장수까지만 채워 보고, 모자라면 count_limit·기준표까지 (택배 40장 -> 기준표, 사용자 12/22)"""
    CL0 = count_limit if count_limit else 10 ** 9
    cw = lambda r: 0 if cap(r) >= 100 else (count_weight(r) if weighted else 1)
    ld = lambda b: sum(x[1] / cap(x[0]) for x in b)
    ct = lambda b: sum(x[1] * cw(x[0]) for x in b)
    boxes = [[list(x) for x in b] for b in boxes]
    while len(boxes) > 1:
        done = False
        for k in sorted(range(len(boxes)), key=lambda k: ld(boxes[k])):
            if only_below is not None and ld(boxes[k]) >= only_below: break      # 짤짤이(적재율 낮은) 박스만 없앰
            trial = [[list(x) for x in b] for b in boxes]
            others = [j for j in range(len(trial)) if j != k]
            ok = True
            for r, q, mv in sorted(trial[k], key=lambda x: -x[1]):
                left = q
                for CL in ([min(soft, CL0)] if soft else []) + [CL0]:
                  if not left: break
                  # 같은 상품 있는 박스 -> 이 상품이 통째로 들어가는 박스 중 가벼운 곳 -> 빈자리 큰 곳 (조각 적게)
                  room_of = lambda j: min((limit - ld(trial[j])) * cap(r), (CL - ct(trial[j])) / cw(r) if cw(r) else 10 ** 9) if soft else (limit - ld(trial[j])) * cap(r)
                  tg = sorted(others, key=lambda j: (not any(x[0] is r for x in trial[j]), room_of(j) < left,
                                                     weight(trial[j]) if room_of(j) >= left else -room_of(j)))
                  for j in tg:
                      room = int((limit - ld(trial[j])) * cap(r) + 1e-9)
                      if cw(r): room = min(room, int((CL - ct(trial[j])) / cw(r) + 1e-9))
                      m = min(left, room)
                      if m <= 0: continue
                      if m < left and (not allow_split or m < SPLIT_MIN): continue   # 통째로, 또는 5장 이상 조각만
                      if m < left and left - m < SPLIT_MIN:                          # 남는 조각도 5장 이상
                          m = left - SPLIT_MIN
                          if m < SPLIT_MIN: continue
                      ex = next((x for x in trial[j] if x[0] is r), None)
                      if ex: ex[1] += m; ex[2] = True
                      else: trial[j].append([r, m, True])
                      left -= m
                      if left == 0: break
                if left: ok = False; break
            if ok:
                del trial[k]; boxes = trial; done = True; break
        if not done: break
    return [[tuple(x) for x in b] for b in boxes]

def level_boxes(boxes, cap):
    """박스 줄이기 뒤 고르게 (사용자 12/22: 다른 박스가 40장인데 혼자 50장이면 안 됨).
    40장 넘는 박스에서 가장 가벼운 박스(적재율, 같으면 무게)로 장수 차이의 절반을 옮김. 조각은 5장 이상, 기준표 안에서만.
    boxes: [[(row, qty, moved)]] -> (같은 모양, 옮긴 장수)"""
    cw = lambda r: 0 if cap(r) >= 100 else count_weight(r)
    ld = lambda b: sum(x[1] / cap(x[0]) for x in b)
    ct = lambda b: sum(x[1] * cw(x[0]) for x in b)
    kg = lambda b: box_weight([(x[0], x[1]) for x in b])
    boxes = [[list(x) for x in b] for b in boxes]; moved = 0
    for _ in range(50):
        done = False
        for a in sorted(range(len(boxes)), key=lambda k: -ct(boxes[k])):
            if ct(boxes[a]) <= BOX_TARGET: break
            for t in sorted((j for j in range(len(boxes)) if j != a), key=lambda j: (round(ld(boxes[j]), 3), kg(boxes[j]))):
                for line in sorted(boxes[a], key=lambda x: -x[1]):
                    r = line[0]
                    if not cw(r): continue
                    m = int((ct(boxes[a]) - ct(boxes[t])) / 2 / cw(r) + 1e-9)
                    m = min(m, line[1] - SPLIT_MIN if line[1] > SPLIT_MIN else 0, int((1.0 - ld(boxes[t])) * cap(r) + 1e-9))
                    if line[1] - m == 0: m = line[1]
                    if m < SPLIT_MIN: continue
                    line[1] -= m
                    ex = next((x for x in boxes[t] if x[0] is r), None)
                    if ex: ex[1] += m; ex[2] = True
                    else: boxes[t].append([r, m, True])
                    moved += m; done = True; break
                if done: break
            if done: break
        if not done: break
    return [[tuple(x) for x in b if x[1] > 0] for b in boxes], moved

def plan_center(items, cap_fn, truck_cap_fn, tight_cap_fn=None):
    """한 물류센터의 박스 계획 (사용자 지시 2026-12-15).
    1) 택배 40장씩(반팔은 100장까지), 한 상품 한 박스 -> 박스 줄이기 -> 9박스 이하면 끝 (마지막 박스 보정 포함)
    2) 9박스 넘으면 26kg 기준표 안에서 꽉꽉 눌러 담아 9박스 맞추기 (예: 3M 432장 -> 48장 x 9)
    3) 그래도 넘으면 트럭: 파레트 수 최소. 박스 수 = min(파레트 칸, 짐 분량 / 70%), 그 박스 수에 고르게.
       남는 박스는 다른 박스 빈자리로 흡수, 그래도 파레트를 넘으면 꽉 채워서라도 맞춤.
    -> dict(mode, boxes=[[(row, qty, moved)]], log=[문자열], pallets, per)"""
    W = lambda b: sum(x[1] / cap_fn(x[0]) for x in b)          # 실제 무게 비교용 (택배 26kg 기준표)
    flag = lambda bs: [[(r, q, False) for r, q in b] for b in bs]
    lines = [(r, r[5], cap_fn(r)) for r in items]
    global _GIMO_M_ONE
    # 박스 줄이기: 40장까지 먼저 채우고, 모자라면 기준표(무게·부피)까지, 한 상품을 5장 이상 조각으로 나눠도 됨 (사용자 12/22: 박스 비용)
    boxes = pack(lines, BOX_TARGET, 1.0, False)
    b3 = eliminate(flag(boxes), cap_fn, 1.0, None, True, W, soft=BOX_TARGET)
    # 기모M을 1장으로 세서(기모H는 그대로 1.5) 박스가 하나라도 줄면 그쪽 (사용자 12/18: 용인1 8박스 -> 7박스, 박스 비용).
    # 10박스 -> 9박스 경계에서도 먼저 시험해서 택배로 갈 수 있게 함
    _GIMO_M_ONE = True
    try:
        bx = pack(lines, BOX_TARGET, 1.0, False)
        alt = eliminate(flag(bx), cap_fn, 1.0, None, True, W, soft=BOX_TARGET)
    finally:
        _GIMO_M_ONE = False
    one = len(alt) < len(b3)
    if one: b3, boxes = alt, bx
    if len(b3) <= MAX_BOX:
        # 박스 줄이기 뒤 마지막 박스가 가벼우면 보정 (12/18 '40장 넘겨 합치지 않음'은 12/22에 바뀜: 박스를 줄일 수 있으면 기준표까지)
        _GIMO_M_ONE = one                       # 기모M 1장 기준을 골랐으면 마지막 박스 보정도 같은 기준으로
        try:
            b3, nlv = level_boxes(b3, cap_fn)
            b3, moves = rebalance_last(b3, cap_fn)
        finally:
            _GIMO_M_ONE = False
        log = [f'박스 줄이기: {len(boxes)} -> {len(b3)}박스'] if len(b3) < len(boxes) else []
        if nlv: log.append(f'고르게: 40장 넘는 박스에서 가벼운 박스로 {nlv}장 옮김')
        log += [f'마지막 박스 보정: {h+1}번 -> {len(b3)}번 {r[4]} {m}장' for h, r, m in moves]
        if len(b3) == 1: b3 = [[(r, q, False) for r, q, _ in b3[0]]]   # 한 박스면 옮긴 표시(하늘색) 안 함: 비교할 다른 박스가 없음 (사용자 12/22, 창원1)
        return dict(mode='택배', boxes=b3, log=log, pallets=0, per=BOX_TARGET)
    # 꽉 채우기: 26kg까지, 박스가 닫히는 최대(기준표)까지, 장수는 그냥 셈 (사용자 12/18)
    tcf = tight_cap_fn or cap_fn
    tlines = [(r, r[5], tcf(r)) for r in items]
    WT = lambda b: sum(x[1] / tcf(x[0]) for x in b)
    for allow_split in (False, True):
        for t in range(BOX_TARGET + 1, 91):          # 7부 트레이닝 90장·반바지 75장까지 (12/18)
            b = pack(tlines, t, 1.0, allow_split, weighted=False)
            b3 = eliminate(flag(b), tcf, 1.0, t, allow_split, WT, weighted=False)
            if len(b3) <= MAX_BOX:
                return dict(mode='택배(꽉)', boxes=b3, log=[f'40장씩이면 9박스 초과 -> 박스당 최대 {t}장으로 꽉 채워 택배 {len(b3)}박스'], pallets=0, per=t)
    TW = lambda b: sum(x[1] / cap_fn(x[0]) for x in b)
    tl = [(r, r[5], truck_cap_fn(r)) for r in items]
    # 트럭 기준표(박스에 다 들어가는 만큼)로 담아서 9박스 이하면 택배로 보냄 (사용자 12/18: 9박스까지 택배, 10박스부터 트럭)
    # 단 무게를 아는 상품만 더해서 26kg을 넘는 박스가 있으면 안 됨. 마지막 박스는 많이 든 박스에서 덜어 채움.
    for lv_ in [x / 100 for x in range(70, 101, 2)]:
        bt = eliminate(flag(pack(tl, None, lv_, True, None)), truck_cap_fn, lv_, None, True, TW)
        if len(bt) <= MAX_BOX:
            bt, nmv = level_last(bt, truck_cap_fn)
            if all(box_weight(b) <= WEIGHT_LIMIT for b in bt):
                lg = [f'꽉 채워도 9박스 초과 -> 트럭 기준표로 담으니 {len(bt)}박스라 택배 (트럭 기준표의 약 {lv_*100:.0f}%)']
                if nmv: lg.append(f'마지막 박스 채움: 많이 든 박스에서 {nmv}장 옮김')
                return dict(mode='택배(트럭기준)', boxes=bt, log=lg, pallets=0, per=round(lv_, 2))
            break
    load = sum(q / c for _, q, c in tl)
    n_min = math.ceil(load - 1e-9)                              # 이론상 최소 박스 수 (꽉 채웠을 때)
    pallets = math.ceil(n_min / MAX_BOX)                        # 파레트 수는 비용이라 최소로
    N = min(MAX_BOX * pallets, max(n_min, math.ceil(load / TRUCK_LIGHT - 1e-9)))   # 목표 박스 수
    lv = max(TRUCK_LIGHT, load / N)
    b = None
    while True:
        b = pack(tl, None, lv, True, None)
        if len(b) <= N or lv >= 1.0 - 1e-9: break
        lv = min(1.0, lv + 0.02)                  # 0.98 다음 1.02로 건너뛰지 않고 1.0을 꼭 시험
    if len(b) > N:                                # 그래도 넘치면 큰 상품도 끝까지 찾아 빈자리 채우기
        b2 = pack(tl, None, lv, True, None, big_lookahead=None)
        if len(b2) < len(b): b = b2
    b3 = eliminate(flag(b), truck_cap_fn, lv, None, True, TW)    # 가볍게 담은 수준 안에서 남는 박스 흡수
    log = []
    nb = len(b3)
    b3 = eliminate(b3, truck_cap_fn, max(lv, STRAGGLER_TO), None, True, TW, only_below=STRAGGLER)
    if len(b3) < nb: log.append(f'짤짤이 박스 {nb - len(b3)}개를 다른 박스에 합침')
    if len(b3) > MAX_BOX * pallets:                             # 파레트를 넘으면 꽉 채워서라도 흡수 (파레트 비용 우선)
        b3 = eliminate(b3, truck_cap_fn, 1.0, None, True, TW)
        log.append('최소 파레트에 맞추려고 일부 박스를 꽉 채움')
    if len(b3) > MAX_BOX * pallets:
        pallets = math.ceil(len(b3) / MAX_BOX)
        log.append(f'꽉 채워도 안 들어가서 {pallets}파레트')
    log.insert(0, f'꽉 채워도 9박스 초과 -> 트럭 {pallets}파레트 {len(b3)}박스 (트럭 기준표의 약 {lv*100:.0f}%로 담음)')
    return dict(mode='트럭', boxes=b3, log=log, pallets=pallets, per=round(lv, 2))

def box_weight(b):
    """박스 예상 무게(kg): 무게표에 있는 상품만 더함"""
    from weights import weight_of
    t = 0.0
    for x in b:
        r = x[0]; w = weight_of(r[6], r[8], r[9], r[4])
        if w: t += w * x[1]
    return t

def level_last(boxes, cap):
    """마지막 박스에 자리가 남으면 가장 많이 든 박스에서 한 장씩 덜어 와 고르게 (사용자 12/18, 인천36 -9).
    같은 상품이 마지막 박스에 있으면 그것부터, 없으면 출발 박스 맨 아래 줄. -> (boxes, 옮긴 장수)"""
    boxes = [list(b) for b in boxes]; n = 0
    F = lambda b: sum(x[1] / cap(x[0]) for x in b)
    while len(boxes) > 1:
        L = [F(b) for b in boxes]
        h = max(range(len(boxes) - 1), key=lambda k: L[k])
        last = boxes[-1]
        ids = {id(x[0]) for x in last}
        cand = [i for i, x in enumerate(boxes[h]) if id(x[0]) in ids] or [len(boxes[h]) - 1]
        i = cand[-1]; r, q = boxes[h][i][0], boxes[h][i][1]
        u = 1 / cap(r)
        if L[-1] + u > L[h] - u + 1e-9 or L[-1] + u > 1 + 1e-9: break   # 옮기면 오히려 뒤집히거나 넘치면 멈춤
        w1 = weight_of(r[6], r[8], r[9], r[4]) or 0
        if box_weight(last) + w1 > WEIGHT_LIMIT + 1e-9: break          # 마지막 박스가 26kg 넘으면 멈춤
        if q > 1: boxes[h][i] = (r, q - 1, boxes[h][i][2])
        else: boxes[h].pop(i)
        j = next((k for k, x in enumerate(last) if id(x[0]) == id(r)), None)
        if j is None: last.append((r, 1, True))
        else: last[j] = (r, last[j][1] + 1, True)
        n += 1
    return boxes, n

LIGHT_RATIO = 0.8  # 마지막 박스가 다른 박스 평균의 80% 미만이면 꽉 찬 박스에서 상품 줄째로 옮김 (사용자 12/18: 60%->80%, 박스 수는 그대로)

def rebalance_last(boxes, cap):
    """마지막 박스가 너무 가벼우면 다른 박스에서 상품 한 줄을 통째로 마지막 박스로 옮김 (상품은 쪼개지 않음).
    boxes: [[(row, qty)]] -> (boxes, moves[(출발 박스 번호, row, 장수)]). 옮긴 줄은 마지막 박스 맨 아래에 붙음."""
    boxes = [[(x[0], x[1], x[2] if len(x) > 2 else False) for x in b] for b in boxes]; moves = []
    F = lambda b: _fill([(x[0], x[1]) for x in b], cap)
    for _ in range(3):
        if len(boxes) < 2: break
        L = [F(b) for b in boxes]
        avg = sum(L[:-1]) / (len(L) - 1)
        if L[-1] >= avg * LIGHT_RATIO: break
        best = None
        for h in range(len(boxes) - 1):
            if len(boxes[h]) < 2: continue          # 한 줄짜리 박스는 비우지 않음
            for i, (r, q, _m) in enumerate(boxes[h]):
                src = boxes[h][:i] + boxes[h][i+1:]; dst = boxes[-1] + [(r, q, True)]
                if F(dst) > 1 + 1e-9: continue
                new = [F(src) if k == h else L[k] for k in range(len(boxes) - 1)] + [F(dst)]
                spread = max(new) - min(new)
                if spread >= max(L) - min(L) - 1e-9: continue   # 나아지지 않으면 안 옮김
                key = (spread, -h, -i)                # 가장 고르게, 같으면 뒤쪽 박스·뒤쪽 상품
                if best is None or key < best[0]: best = (key, h, i)
        if best is None: break
        _, h, i = best
        r, q, _m = boxes[h].pop(i)
        boxes[-1].append((r, q, True)); moves.append((h, r, q))
    return boxes, moves

EN_COLOR = {'Charcoal': '차콜', 'Olive': '올리브', 'Black': '블랙', 'Navy': '네이비', 'Grey': '그레이', 'Gray': '그레이',
            'Ivory': '아이보리', 'Oatmeal': '오트밀', 'Khaki': '카키', 'Brown': '브라운', 'Beige': '베이지', 'White': '화이트'}

def display_name(name, fab, gar):
    """사용자 발주서처럼 짧게 (2026-12-08): '엘라모'·'남녀공용'·'쭈리'·'오버핏'·'SW'·'여성' 빼기 (옆핀턱은 '데님'도),
    후드티->후드, 반팔티셔츠->반팔, 영어 색상->한글, 솔트워싱은 '컴포트'도 뺌,
    3M/3H/기모M/기모H는 맨투맨·후드 단어 생략"""
    it = _items.by_gar(gar)
    if it: name = _items.rename(name, it)
    t = (' ' + name + ' ').replace(' 사이드 패널 와이드 원턱 ', ' 사이드 패널 ')
    t = t.replace(' 남성 워싱 와이드 밴딩 데님 팬츠 ', ' 남성 워싱 와이드 팬츠 ').split()    # 사용자 12/18
    t = (' ' + ' '.join(t) + ' ').replace(' 옆핀턱 와이드 데님 팬츠 ', ' 옆핀턱 와이드 팬츠 ').split()   # 데님은 옆핀턱만 뺌 (사용자 12/21)
    t = [w for w in t if w not in ('엘라모', '남녀공용', '쭈리', '오버핏', 'SW', '여성')]   # 여성: 사용자 12/21
    t = [{'후드티': '후드', '반팔티셔츠': '반팔'}.get(w, EN_COLOR.get(w, w)) for w in t]
    if '솔트워싱' in t: t = [w for w in t if w != '컴포트']
    if t and t[0] in ('3M', '3H', '기모M', '기모H'):
        t = [w for w in t if w not in ('맨투맨', '후드', '후드티')]
    return ' '.join(t)

def _tint(hexrgb, tint):
    r, g, b = (int(hexrgb[i:i+2], 16) / 255 for i in (0, 2, 4))
    h, l, s = colorsys.rgb_to_hls(r, g, b)
    l = l * (1 + tint) if tint < 0 else l * (1 - tint) + tint
    r, g, b = colorsys.hls_to_rgb(h, l, s)
    return ''.join(f'{round(x * 255):02X}' for x in (r, g, b))
# 샘플 파일 테마색(Office) + 밝기
ACC4, ACC6, LT2, ACC1, DK2, ACC2 = 'FFC000', '70AD47', 'E7E6E6', '5B9BD5', '44546A', 'ED7D31'
def fill_color(name, fab, gar):
    it = _items.by_gar(gar)
    if it: return it['color']
    # 판별 순서: 스웻팬츠 -> 반팔 -> 트레이닝 -> 데님·반바지 -> 기모 -> 쭈리 -> 반집업·트랙 -> 3M/3H
    if gar == '스웻팬츠':     # 다른 품목과 안 겹치는 색 (사용자 12/18). '사이드 패널 와이드 원턱'은 사이드패널
        return {'사이드패널': 'C9B8E6', '와이드원턱': 'F4C2D7'}.get(fab)   # 연보라 / 연분홍
    if gar == '반팔티' or '반팔' in name: return _tint(ACC1, 0.8)
    if '트레이닝팬츠' in name: return _tint(LT2, -0.1)
    if '데님' in name or '청바지' in name or '반바지' in name: return None
    if fab == '기모M': return _tint(ACC4, 0.4)
    if fab == '기모H': return _tint(ACC6, 0.4)
    if fab == '쭈리' or '쭈리' in name or '컴포트' in name or '솔트워싱' in name:
        salt = '솔트워싱' in name
        if gar == '맨투맨' and not salt and '컴포트' in name and '무지' in name.split():
            return 'BFE6E3'                     # 컴포트 무지 맨투맨: 연청록 (사용자 12/18: 연하게, 다른 상품과 다른 색)
        base = DK2 if gar == '맨투맨' else ACC2
        return _tint(base, 0.8 if salt else 0.4)
    if '반집업' in name or '트랙' in name: return None
    if fab == '(미분류)': return None              # 원단 확인 필요한 상품은 색 없음
    if gar == '맨투맨': return _tint(ACC4, 0.8)      # 3M, 원단 표기 없는 맨투맨
    if gar == '후드': return _tint(ACC6, 0.8)        # 3H, 원단 표기 없는 후드
    return None

def barcode_name(name):
    """바코드 시트 상품이름: 원본 이름에서 엘라모·쭈리 제거(솔트워싱이면 컴포트도 제거), 띄어쓰기 제거.
    맨투맨·후드 단어는 남김 (바코드 샘플 기준)"""
    it = _items.by_gar(_parse(name)[2])
    if it: name = _items.rename(name, it)
    s = ' ' + name + ' '
    s = s.replace(' 사이드 패널 와이드 원턱 ', ' 사이드패널 ').replace(' 여성 옆핀턱 와이드 데님 ', ' 옆핀턱 데님 ')
    s = s.replace(' 남성 워싱 와이드 밴딩 데님 팬츠 ', ' 남성 워싱 와이드 팬츠 ').replace(' 남성 워싱 와이드 밴딩 데님 ', ' 남성 워싱 와이드 팬츠 ')   # 사용자 12/18
    t = [w for w in s.split() if w not in ('엘라모', '쭈리')]
    if '솔트워싱' in t: t = [w for w in t if w != '컴포트']
    t = ['후드' if w == '후드티' else w for w in t]     # 후드티 -> 후드 (사용자 12/18, 바코드 글자가 길면 잘려서)
    return ''.join(t)
