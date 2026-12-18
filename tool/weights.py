"""옷 한 장 무게(kg). 사용자 파일 '엘라모_옷_무게.docx' (2026-12-18). 무게가 비어 있는 옷은 아직 안 잰 것 -> None."""
SIZES = ['S', 'M', 'L', 'XL', '2XL', '3XL', '4XL']
def _tab(*v): return dict(zip(SIZES, v))
W_3H = _tab(None, .56, .6, .62, .64, .7, .72)
W_3M = _tab(.36, .38, .40, .42, .44, .46, .48)
W_BANPAL = _tab(.14, .16, .16, .18, .20, .20, .22)      # 반팔
W_NUM = {   # 컴포트·솔트워싱 (사이즈 1~4)
    ('컴포트', '맨투맨'): {'1': .46, '2': .50, '3': .54, '4': .58},
    ('컴포트', '후드'): {'1': .70, '2': .74, '3': .78, '4': .82},
    ('솔트워싱', '맨투맨'): {'1': .54, '2': .58, '3': .62, '4': .66},
    ('솔트워싱', '후드'): {'1': .80, '2': .84, '3': .88, '4': .92},
}
W_SWEAT = {   # 스웻팬츠 (길이, 모델)
    ('사이드패널', '기본'): {'S': .52, 'M': .54, 'L': .56, 'XL': .58},
    ('사이드패널', '롱'): {'S': .64, 'M': .66, 'L': .68, 'XL': .70},
    ('와이드원턱', '기본'): {'S': .52, 'M': .54, 'L': .58, 'XL': .60},
    ('와이드원턱', '롱'): {'S': .64, 'M': .66, 'L': .68, 'XL': .70},
}
def weight_of(fab, gar, size, name):
    """한 장 무게(kg) 또는 None(안 잼). '사이드 패널 와이드 원턱 스웻팬츠'는 사이드패널 칸으로 봄."""
    size = str(size)
    if gar == '반팔티' or '반팔' in name: return W_BANPAL.get(size)
    if '컴포트' in name or '솔트워싱' in name:
        kind = '솔트워싱' if '솔트워싱' in name else '컴포트'
        return W_NUM.get((kind, gar), {}).get(size)
    if gar == '스웻팬츠':
        model = '사이드패널' if ('사이드' in name and '패널' in name) else ('와이드원턱' if '원턱' in name else None)
        ln = '롱' if size.startswith('롱') else '기본'
        return W_SWEAT.get((model, ln), {}).get(size.replace('롱', '').replace('기본', ''))
    if '기모' in name or fab in ('기모M', '기모H', '쭈리') or '반집업' in name or '트랙' in name or '데님' in name or '트레이닝' in name: return None
    if gar == '맨투맨' and fab in ('3M', None, '(미분류)'): return W_3M.get(size)
    if gar == '후드' and fab in ('3H', None, '(미분류)'): return W_3H.get(size)
    return None
