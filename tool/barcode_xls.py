"""바코드 업로드용 파일 (사용자 예시 '쿠팡_바코드_예시.xls'와 같은 양식: 글꼴·색·칸 크기·정렬·테두리 전부 같게).
블록 하나 = 시트 하나. 시트 이름 = 블록 제목. 열 = 품번 / 바코드 / 수량. 맨 끝에 [제목,'',1], ['','',2].
xls는 xlwt로 바로 씀 (변환 프로그램 없이, 웹사이트에서도 돌아감. 12/18: 변환하면 '맑은 고딕'·굵게가 깨졌음)."""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

NAVY = '003366'
# 예시 파일 값 (xlrd로 읽음): 열 너비(1/256글자), 행 높이(1/20pt)
COL_W = {0: 13952, 1: 5280, 2: 5280}; COL_W_REST = 2304
ROW_H_HEAD = 675; ROW_H = 330

def _xls(blocks, path, fill_color, barcode_name):
    import xlwt
    wb = xlwt.Workbook(encoding='utf-8')
    pal = {}                                   # RGB -> 팔레트 번호 (8~63 중 남는 칸에 실제 색을 넣음)
    free = iter([i for i in range(12, 64) if i not in (0x3E,)])
    def cidx(rgb):
        if rgb not in pal:
            i = next(free); pal[rgb] = i
            xlwt.add_palette_colour(f'c{rgb}', i); wb.set_colour_RGB(i, *(int(rgb[k:k+2], 16) for k in (0, 2, 4)))
        return pal[rgb]
    wb.set_colour_RGB(0x3E, 0x00, 0x33, 0x66); NAVY_I = 0x3E
    cache = {}
    def st(font, size, bold, color_i, wrap, fill=None, border='box'):
        key = (font, size, bold, color_i, wrap, fill, border)
        if key in cache: return cache[key]
        s = xlwt.XFStyle()
        f = xlwt.Font(); f.name = font; f.height = size; f.bold = bold; f.colour_index = color_i; f.charset = 0x81
        s.font = f
        a = xlwt.Alignment(); a.horz = a.HORZ_CENTER; a.vert = a.VERT_CENTER; a.wrap = 1 if wrap else 0
        s.alignment = a
        b = xlwt.Borders()
        if border == 'box': b.left = b.right = b.top = b.bottom = b.THIN
        elif border == 'tb': b.top = b.bottom = b.THIN
        elif border == 'tbr': b.top = b.bottom = b.right = b.THIN
        s.borders = b
        if fill:
            p = xlwt.Pattern(); p.pattern = p.SOLID_PATTERN; p.pattern_fore_colour = cidx(fill); s.pattern = p
        cache[key] = s; return s
    H = lambda: st('맑은 고딕', 180, True, NAVY_I, False)
    T = lambda: st('맑은 고딕', 180, False, NAVY_I, False)
    used = set()
    for title, box in blocks:
        name = title[:31]; k = 2
        while name in used: name = title[:31 - len(f'~{k}')] + f'~{k}'; k += 1
        used.add(name)
        ws = wb.add_sheet(name, cell_overwrite_ok=True)
        for c in range(256): ws.col(c).width = COL_W.get(c, COL_W_REST)
        ws.set_row_default_height(ROW_H)
        for j, v in enumerate(['품번', '바코드', '수량']): ws.write(0, j, v, H())
        y = 1
        for r, q, moved in box:
            fill = fill_color(r[4], r[6], r[8])        # 발주서(상품목록)와 같은 색 (사용자 12/18)
            red = '무지' in r[4].split()
            ws.write(y, 0, barcode_name(r[4]), st('나눔고딕', 160, False, 0x0A if red else 0x08, True, fill))
            ws.write(y, 1, r[3], st('나눔고딕', 160, False, 0x08, True))
            ws.write(y, 2, q, st('나눔고딕', 160, False, 0x08, True))
            y += 1
        ws.write(y, 0, title, T()); ws.write(y, 1, '', T()); ws.write(y, 2, 1, T())
        L = st('맑은 고딕', 180, True, NAVY_I, False, border='tb')
        ws.write(y + 1, 0, '', L); ws.write(y + 1, 1, '', L); ws.write(y + 1, 2, 2, st('맑은 고딕', 180, True, NAVY_I, False, border='tbr'))
        for i in range(y + 2):
            row = ws.row(i); row.height = ROW_H_HEAD if i <= 1 else ROW_H; row.height_mismatch = True
    wb.save(path); return path

def _xlsx(blocks, path, fill_color, barcode_name):
    """블록이 255개를 넘으면 xls 한도라서 같은 모양의 xlsx"""
    THIN = Side(style='thin'); BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
    CEN = Alignment(horizontal='center', vertical='center'); CW = Alignment(horizontal='center', vertical='center', wrap_text=True)
    HF = Font(name='맑은 고딕', size=9, bold=True, color='FF' + NAVY); TF = Font(name='맑은 고딕', size=9, color='FF' + NAVY)
    DF = Font(name='나눔고딕', size=8, color='FF000000'); DR = Font(name='나눔고딕', size=8, color='FFFF0000')
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    used = set()
    for title, box in blocks:
        name = title[:31]; k = 2
        while name in used: name = title[:31 - len(f'~{k}')] + f'~{k}'; k += 1      # 31자에서 잘려 이름이 겹치면 ~2, ~3 (_xls와 같게)
        used.add(name)
        ws = wb.create_sheet(name)
        ws.column_dimensions['A'].width = 54.49; ws.column_dimensions['B'].width = 20.62; ws.column_dimensions['C'].width = 20.62
        ws.sheet_format.defaultRowHeight = 16.5; ws.sheet_format.defaultColWidth = 8.99
        ws.append(['품번', '바코드', '수량'])
        for c in ws[1]: c.font = HF; c.alignment = CEN; c.border = BOX
        y = 2
        for r, q, moved in box:
            ws.append([barcode_name(r[4]), r[3], q])
            col = fill_color(r[4], r[6], r[8])
            if col: ws.cell(y, 1).fill = PatternFill('solid', fgColor='FF' + col)
            for x in (1, 2, 3):
                c = ws.cell(y, x); c.alignment = CW; c.border = BOX
                c.font = DR if (x == 1 and '무지' in r[4].split()) else DF
            y += 1
        ws.append([title, None, 1])
        for c in ws[y]: c.font = TF; c.alignment = CEN; c.border = BOX
        ws.append([None, None, 2])
        for x in (1, 2, 3):
            c = ws.cell(y + 1, x); c.font = HF; c.alignment = CEN
            c.border = Border(right=THIN if x == 3 else None, top=THIN, bottom=THIN)
        for i in range(1, y + 2): ws.row_dimensions[i].height = 33.75 if i <= 2 else 16.5
    wb.save(path); return path

def write_barcode_file(blocks, path, fill_color, barcode_name):
    """blocks: [(제목, [(row, qty, moved)])]. row[3]=바코드, row[4]=상품이름, row[6]=원단, row[8]=옷.
    블록이 255개를 넘으면 같은 모양의 xlsx로 만들고 그 경로를 돌려줌."""
    if len(blocks) > 255: return _xlsx(blocks, path[:-4] + '.xlsx', fill_color, barcode_name)
    return _xls(blocks, path, fill_color, barcode_name)
