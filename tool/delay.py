"""배송 지연건(.xls, 주문 목록) -> 품목 > 상품 > 색상 피벗 + 원본데이터.
사용: python3 delay.py 입력.xls 암호 출력.xlsx"""
import sys, re, os, io, zipfile, tempfile, shutil
from collections import OrderedDict, Counter
from xml.sax.saxutils import escape
import msoffcrypto, xlrd, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

src, pw, out = sys.argv[1:4]
buf = io.BytesIO()
f = msoffcrypto.OfficeFile(open(src, 'rb'))
if f.is_encrypted(): f.load_key(password=pw); f.decrypt(buf); data = buf.getvalue()
else: data = open(src, 'rb').read()
sh = xlrd.open_workbook(file_contents=data).sheet_by_index(0)
H = sh.row_values(0)
iM, iQ, iS = H.index('상품명(상품매칭)'), H.index('주문수량'), H.index('판매처상품명')

NONE = '(옵션 미표기)'
COLORS = {'블랙', '화이트', '아이보리', '그레이', '네이비', '차콜', '챠콜', '올리브', '오트밀', '카키', '브라운', '멜란지', '베이지',
          '모카', '레드', '퍼플', '흑청', '연청', '중청', '옐로우틴', '다크그레이', '파스텔블루', '코발트블루'}
def color_of(m, s):
    if m.strip() in ('엘라모', '엘라모 반팔'): return NONE                 # 기획전 묶음 상품: 대괄호는 할인 문구
    for t in (m, s):
        b = [x.strip() for x in re.findall(r'\[([^\]]+)\]', t) if x.strip() in COLORS]
        if b: return b[-1]
    if '_' in s and s.rsplit('_', 1)[1].strip() in COLORS: return s.rsplit('_', 1)[1].strip()
    for t in (s, m):
        w = t.split()
        if w and w[-1] in COLORS: return w[-1]
    return NONE
def product_of(m, s):
    if m.strip() == '엘라모': return '엘라모 기획전 상품 (상품명·옵션 미표기)'
    if m.strip() == '엘라모 반팔': return '반팔티 (상품명·옵션 미표기)'
    if m.startswith('53_'): return '여성 뒷밑단 워싱 와이드 데님 팬츠'
    p = re.sub(r'\[[^\]]*\]', '', m).replace('스?팬츠', '스웻팬츠')
    p = re.sub(r'남녀공용.*$', '', p)
    t = [w for w in p.split() if w != '엘라모']
    while t and t[-1] in COLORS: t = t[:-1]                               # 상품명 끝에 붙은 색상은 색상 칸으로
    if '솔트워싱' in t and '컴포트' not in t: t = ['컴포트', '쭈리'] + t   # 판매처명엔 '컴포트 쭈리'가 붙어 있음
    return ' '.join(t)
def group_of(p):
    if '기획전' in p: return '엘라모 기획전 (옵션 미표기)'
    if '반팔' in p: return '반팔'
    if '데님' in p: return '데님'
    if '스웻팬츠' in p: return '스웻팬츠'
    if '반집업' in p: return '쭈리 반집업'
    if '베이직' in p: return '쭈리 베이직'
    if '솔트워싱' in p: return '컴포트 솔트워싱'
    if '컴포트' in p: return '컴포트 쭈리'
    for k in ('기모H', '3H', '3M'):
        if p.startswith(k): return k
    return '기타'

rows = []
for i in range(1, sh.nrows):
    r = sh.row_values(i); m, s, q = str(r[iM]).strip(), str(r[iS]).strip(), int(r[iQ])
    p = product_of(m, s)
    rows.append([group_of(p), p, color_of(m, s), q, m, s])
N, total = len(rows), sum(r[3] for r in rows)

GROUP_ORDER = ['쭈리 반집업', '쭈리 베이직', '컴포트 쭈리', '컴포트 솔트워싱', '3M', '3H', '기모H', '반팔', '데님', '스웻팬츠', '기타', '엘라모 기획전 (옵션 미표기)']
sumq = lambda fn: sum(r[3] for r in rows if fn(r))
groups = sorted({r[0] for r in rows}, key=GROUP_ORDER.index)
tree = OrderedDict()
for g in groups:
    prods = sorted({r[1] for r in rows if r[0] == g}, key=lambda p: -sumq(lambda r: r[1] == p))
    tree[g] = OrderedDict((p, sorted({r[2] for r in rows if r[1] == p}, key=lambda c: (c == NONE, -sumq(lambda r: r[1] == p and r[2] == c)))) for p in prods)

HEAD = ['품목', '상품', '색상', '주문수량', '상품명(상품매칭)', '판매처상품명']
AX = (0, 1, 2)
shared = {0: groups, 1: [p for g in tree for p in tree[g]], 2: sorted({r[2] for r in rows})}
idx = {f: {v: i for i, v in enumerate(shared[f])} for f in AX}

wb = openpyxl.Workbook(); ws = wb.active; ws.title = '피벗'
wr = wb.create_sheet('원본데이터')
wr.append(HEAD)
for r in rows: wr.append(r)
for c, w in zip('ABCDEF', [22, 40, 14, 9, 45, 60]): wr.column_dimensions[c].width = w
B = Font(bold=True)
G_FILL, P_FILL = PatternFill('solid', fgColor='D9E1F2'), PatternFill('solid', fgColor='F2F2F2')
ws.cell(1, 1, f'배송 지연건 수량 (원본 {N}줄, 총 {total}장)').font = Font(bold=True, size=12)
ws.cell(3, 1, '행 레이블').font = B; ws.cell(3, 2, '합계 : 주문수량').font = B
rr, ri = 4, []
for g in tree:
    a = ws.cell(rr, 1, g); b = ws.cell(rr, 2, sumq(lambda r: r[0] == g))
    for c in (a, b): c.font = B; c.fill = G_FILL
    ri.append(f'<i><x v="{idx[0][g]}"/></i>'); rr += 1
    for p, cols in tree[g].items():
        a = ws.cell(rr, 1, '  ' + p); b = ws.cell(rr, 2, sumq(lambda r: r[1] == p))
        for c in (a, b): c.font = B; c.fill = P_FILL
        ri.append(f'<i r="1"><x v="{idx[1][p]}"/></i>'); rr += 1
        for col in cols:
            ws.cell(rr, 1, '    ' + col); ws.cell(rr, 2, sumq(lambda r: r[1] == p and r[2] == col))
            if col == NONE: ws.cell(rr, 1).font = Font(color='FF0000')
            ri.append(f'<i r="2"><x v="{idx[2][col]}"/></i>'); rr += 1
ws.cell(rr, 1, '총합계').font = B; ws.cell(rr, 2, total).font = B
ri.append('<i t="grand"><x/></i>')
ref = f'A3:B{rr}'
ws.column_dimensions['A'].width = 46; ws.column_dimensions['B'].width = 16
ws.freeze_panes = 'A4'

tmp = tempfile.mkdtemp(); base = os.path.join(tmp, 'b.xlsx'); wb.save(base)
NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
e = lambda v: escape(str(v), {'"': '&quot;'})
def cfield(f):
    if f in AX: return f'<cacheField name="{HEAD[f]}" numFmtId="0"><sharedItems count="{len(shared[f])}">' + ''.join(f'<s v="{e(v)}"/>' for v in shared[f]) + '</sharedItems></cacheField>'
    if f == 3:
        q = [r[3] for r in rows]
        return f'<cacheField name="{HEAD[f]}" numFmtId="0"><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" containsInteger="1" minValue="{min(q)}" maxValue="{max(q)}"/></cacheField>'
    return f'<cacheField name="{HEAD[f]}" numFmtId="0"><sharedItems/></cacheField>'
cdef = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<pivotCacheDefinition {NS} r:id="rId1" refreshOnLoad="1" createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="{N}">'
        f'<cacheSource type="worksheet"><worksheetSource ref="A1:F{N+1}" sheet="원본데이터"/></cacheSource>'
        f'<cacheFields count="6">{"".join(cfield(f) for f in range(6))}</cacheFields></pivotCacheDefinition>')
def rv(r, f):
    if f in AX: return f'<x v="{idx[f][r[f]]}"/>'
    if f == 3: return f'<n v="{r[3]}"/>'
    return f'<s v="{e(r[f])}"/>'
crec = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<pivotCacheRecords {NS} count="{N}">' + ''.join('<r>' + ''.join(rv(r, f) for f in range(6)) + '</r>' for r in rows) + '</pivotCacheRecords>'
def pf(f):
    if f == 3: return '<pivotField dataField="1" showAll="0"/>'
    if f not in AX: return '<pivotField showAll="0"/>'
    it = ''.join(f'<item x="{i}"/>' for i in range(len(shared[f])))
    return f'<pivotField axis="axisRow" showAll="0"><items count="{len(shared[f])+1}">{it}<item t="default"/></items></pivotField>'
pt = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<pivotTableDefinition {NS} name="피벗 테이블1" cacheId="1" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1" dataCaption="값" grandTotalCaption="총합계" updatedVersion="6" minRefreshableVersion="3" useAutoFormatting="1" itemPrintTitles="1" createdVersion="6" indent="0" outline="1" outlineData="1" multipleFieldFilters="0" rowHeaderCaption="행 레이블">'
      f'<location ref="{ref}" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/>'
      f'<pivotFields count="6">{"".join(pf(f) for f in range(6))}</pivotFields>'
      '<rowFields count="3"><field x="0"/><field x="1"/><field x="2"/></rowFields>'
      f'<rowItems count="{len(ri)}">{"".join(ri)}</rowItems><colItems count="1"><i/></colItems>'
      '<dataFields count="1"><dataField name="합계 : 주문수량" fld="3" baseField="0" baseItem="0" numFmtId="3"/></dataFields>'
      '<pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/></pivotTableDefinition>')
z = zipfile.ZipFile(base); files = {n: z.read(n) for n in z.namelist()}; z.close()
RT = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PR = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
files['xl/pivotCache/pivotCacheDefinition1.xml'] = cdef.encode()
files['xl/pivotCache/pivotCacheRecords1.xml'] = crec.encode()
files['xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels'] = (PR + f'<Relationship Id="rId1" Type="{RT}/pivotCacheRecords" Target="pivotCacheRecords1.xml"/></Relationships>').encode()
files['xl/pivotTables/pivotTable1.xml'] = pt.encode()
files['xl/pivotTables/_rels/pivotTable1.xml.rels'] = (PR + f'<Relationship Id="rId1" Type="{RT}/pivotCacheDefinition" Target="../pivotCache/pivotCacheDefinition1.xml"/></Relationships>').encode()
files['xl/worksheets/_rels/sheet1.xml.rels'] = (PR + f'<Relationship Id="rIdPT1" Type="{RT}/pivotTable" Target="../pivotTables/pivotTable1.xml"/></Relationships>').encode()
files['xl/_rels/workbook.xml.rels'] = files['xl/_rels/workbook.xml.rels'].replace(b'</Relationships>', f'<Relationship Id="rIdPC1" Type="{RT}/pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition1.xml"/></Relationships>'.encode())
wx = files['xl/workbook.xml'].decode()
pc = f'<pivotCaches><pivotCache xmlns:r="{RT}" cacheId="1" r:id="rIdPC1"/></pivotCaches>'
wx = re.sub(r'(<calcPr[^>]*/>)', lambda m: m.group(1) + pc, wx, count=1) if '<calcPr' in wx else wx.replace('</sheets>', '</sheets>' + pc)
files['xl/workbook.xml'] = wx.encode()
M = 'application/vnd.openxmlformats-officedocument.spreadsheetml'
files['[Content_Types].xml'] = files['[Content_Types].xml'].decode().replace('</Types>',
    f'<Override PartName="/xl/pivotCache/pivotCacheDefinition1.xml" ContentType="{M}.pivotCacheDefinition+xml"/>'
    f'<Override PartName="/xl/pivotCache/pivotCacheRecords1.xml" ContentType="{M}.pivotCacheRecords+xml"/>'
    f'<Override PartName="/xl/pivotTables/pivotTable1.xml" ContentType="{M}.pivotTable+xml"/></Types>').encode()
with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as zo:
    zo.writestr('[Content_Types].xml', files.pop('[Content_Types].xml'))
    for n, d in files.items(): zo.writestr(n, d)
shutil.rmtree(tmp)
print(f'{N}줄 {total}장')
for g in tree:
    print(f'[{g}] {sumq(lambda r: r[0] == g)}')
    for p, cols in tree[g].items():
        print(f'   {p} {sumq(lambda r: r[1] == p)} :', ', '.join(f'{c} {sumq(lambda r: r[1] == p and r[2] == c)}' for c in cols))
