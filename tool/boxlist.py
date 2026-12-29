"""쿠팡 박스 적재리스트 (.pptx) — 트럭(파레트)으로 나가는 센터만 (대표 요청 12/29)

발주서 결과 엑셀(상품목록·원본데이터 시트)을 읽어 트럭 박스마다 슬라이드 1장을 만든다.
양식은 대표가 준 샘플(부천1)과 똑같이: 제목, 입고예정일자·입고처·업체명·발주번호 글상자, 박스 번호(1-1…),
그리고 엑셀 워크시트 개체(NO / SKU NO. / SKU NAME / 수량, 25줄).
- SKU NO. = 상품번호, SKU NAME = 원본 상품이름 그대로, 칸 색 = 발주서 상품목록 칸 색 (대표 답 12/29)
- 센터(입고일)당 파일 1개. 발주번호가 여럿이면 쉼표로 나란히 (대표 답 12/29)
- 파일 이름: 샘플처럼 YYMMDD_박스_적재리스트_센터.pptx (날짜 = 발주등록일, 발주서 파일 이름과 같음)

틀(template.pptx)에는 업체명과 쿠팡 양식이 들어 있어서 이 공개 저장소에 넣지 않고
비공개 저장소 coupang-order-history 의 box/template.pptx 에 둔다. 틀은 `template` 명령으로 샘플에서 만든다.

  python3 tool/boxlist.py 발주서.xlsx template.pptx 저장폴더
  python3 tool/boxlist.py template 샘플.pptx template.pptx   (틀 만들기, 처음 한 번)
"""
import io, re, sys, json, struct, zipfile
from xml.sax.saxutils import escape

ROWS = 25                      # 표 줄 수 (샘플: NO 1~25)
ROW_PX = 22                    # 표 한 줄 높이 (16.5pt)
LABEL = re.compile(r'^(\d+)-(\d+)$')
EMU_PX = 9525                  # 96dpi
C_MIN = 48.875                 # SKU NAME 칸 너비 (샘플 부천1). 이름이 길면 넓힘 (엘라모 샘플들처럼)
C_PAD = 15                     # 이름 좌우 여백(px)이 이보다 작으면 칸을 넓힘 (샘플 최소 15px)


# ---------------------------------------------------------------- 발주서 결과 읽기
def read_result(src):
    """발주서 결과 → [{center, arrive 'MM/DD', date 'YYMMDD', orders, boxes:[(label, [(sku, name, qty, fill, red)])]}]"""
    import openpyxl
    wb = openpyxl.load_workbook(src)
    od = wb['원본데이터']
    hd = [c.value for c in od[1]]
    ix = {h: i for i, h in enumerate(hd)}
    names, reg = {}, {}
    for r in od.iter_rows(min_row=2, values_only=True):
        if not r[ix['발주번호']]: continue
        names[(str(r[ix['발주번호']]), str(r[ix['상품번호']]))] = str(r[ix['상품이름']])
        reg[str(r[ix['발주번호']])] = str(r[ix['발주등록일시']] or '')
    ws = wb['상품목록']
    blocks, cur = [], None
    for row in ws.iter_rows(min_row=1):
        a = row[0].value
        if a and row[1].value is None and re.match(r'^\d{4}_', str(a)):
            cur = {'title': str(a), 'arrive': str(row[6].value or ''), 'items': []}; blocks.append(cur); continue
        if cur is None or a in (None, '발주번호') or not re.match(r'^\d+$', str(a)): continue
        e = row[4]
        fill = e.fill.fgColor.rgb[-6:] if e.fill and e.fill.fill_type == 'solid' and isinstance(e.fill.fgColor.rgb, str) else None
        red = bool(e.font and e.font.color is not None and isinstance(e.font.color.rgb, str) and e.font.color.rgb[-6:].upper() == 'FF0000')
        cur['items'].append({'order': str(a), 'center': str(row[1].value), 'sku': str(row[2].value), 'qty': int(row[5].value),
                             'label': str(row[6].value or ''), 'fill': fill, 'red': red})
    groups = {}
    for b in blocks:
        if not b['items'] or not LABEL.match(b['items'][0]['label']): continue      # 트럭 박스만 (첫 줄 G칸에 1-1 같은 번호)
        it0 = b['items'][0]
        key = (it0['center'], b['arrive'])
        g = groups.setdefault(key, {'center': it0['center'], 'arrive': b['arrive'], 'orders': [], 'boxes': []})
        rows = []
        for it in b['items']:
            if it['order'] not in g['orders']: g['orders'].append(it['order'])
            nm = names.get((it['order'], it['sku']))
            if nm is None: raise ValueError(f"원본데이터에 없는 상품: 발주번호 {it['order']} 상품번호 {it['sku']}")
            rows.append((it['sku'], nm, it['qty'], it['fill'], it['red']))
        if len(rows) > ROWS: raise ValueError(f"{b['title']}: 한 박스에 상품 {len(rows)}줄 (양식은 {ROWS}줄까지)")
        g['boxes'].append((it0['label'], rows))
    out = []
    for g in groups.values():
        g['boxes'].sort(key=lambda x: tuple(int(v) for v in LABEL.match(x[0]).groups()))
        # 파일 날짜 = 발주등록일 (샘플: 인천14 9/30 등록 → 260930, 마장1 → 261104). 섞이면 가장 빠른 날
        ds = sorted(re.sub(r'\D', '', reg.get(o) or '')[:8] for o in g['orders'])
        if not ds or not re.match(r'^\d{8}$', ds[0]): raise ValueError('발주등록일시를 못 읽음')
        g['date'] = ds[0][2:]
        out.append(g)
    return out


def file_names(groups):
    names, seen = [], {}
    for g in groups:
        seen[g['center']] = seen.get(g['center'], 0) + 1
    for g in groups:
        tail = g['center'] + (f"_{g['arrive'].replace('/', '')}입고" if seen[g['center']] > 1 else '')
        names.append(f"{g['date']}_박스_적재리스트_{tail}.pptx")
    return names


# ---------------------------------------------------------------- 글자 너비 (샘플 그림에서 잰 값)
def _w(ch, tab, big):
    if ch in tab: return tab[ch]
    if '가' <= ch <= '힣': return 15 if big else 12
    if ch.isdigit(): return 10 if big else 7
    if ch.isupper(): return 11 if big else 9
    if ch.islower(): return 9 if big else 7
    return 8 if big else 6


def text_px(s, tab, big=True):
    return sum(_w(c, tab, big) for c in s)


# ---------------------------------------------------------------- EMF (PowerPoint가 보여 주는 표 그림)
def _rec(t, body):
    return struct.pack('<II', t, 8 + len(body)) + body


def _brush(ih, rgb):
    r, g, b = int(rgb[0:2], 16), int(rgb[2:4], 16), int(rgb[4:6], 16)
    return _rec(39, struct.pack('<IIBBBBI', ih, 0, r, g, b, 0, 0))


def _blt(x, y, w, h):
    return _rec(76, struct.pack('<4i4iI2i6fIIIIII', x, y, x + w - 1, y + h - 1, x, y, w, h, 0x00F00021, 0, 0,
                                1.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0, 0, 0, 0, 0, 0))


def _sel(ih): return _rec(37, struct.pack('<I', ih))
def _del(ih): return _rec(40, struct.pack('<I', ih))
def _color(rgb): return _rec(24, struct.pack('<BBBB', int(rgb[0:2], 16), int(rgb[2:4], 16), int(rgb[4:6], 16), 0))


def _text(x, y, s, tab, big):
    n = len(s)
    dx = [_w(c, tab, big) for c in s]
    sb = s.encode('utf-16-le')
    sb += b'\0' * ((4 - len(sb) % 4) % 4)
    off_s = 8 + 16 + 12 + 40
    off_dx = off_s + len(sb)
    h = 18 if big else 14
    body = struct.pack('<4iIff', x, y, x + sum(dx) - 1, y + h, 2, 0.0, 0.0)
    body += struct.pack('<2iIII4iI', x, y, n, off_s, 0, 0, 0, -1, -1, off_dx)
    body += sb + struct.pack(f'<{n}I', *dx)
    return _rec(84, body)


def make_emf(rows, cols, tab, fonts, header):
    """rows: [(sku, name, qty, fill, red)], cols: 칸 너비 px [A,B,C,D]"""
    xs = [0]
    for c in cols: xs.append(xs[-1] + c)
    W, H = xs[-1], ROW_PX * (ROWS + 1)
    tn, tb = tab['n'], tab['b']
    R = []
    R.append(_rec(18, struct.pack('<I', 1)))                     # 글자 뒤 투명
    # 칸 색
    for i, (sku, name, qty, fill, red) in enumerate(rows, start=1):
        if fill:
            R += [_brush(2, fill), _sel(2), _blt(xs[2], ROW_PX * i, cols[2] + 1, ROW_PX + 1), _sel(0x80000000), _del(2)]
    # 머리글·NO (맑은 고딕 9 굵게, 남색)
    R += [fonts['b'](1), _sel(1), _color('002060')]
    for j, s in enumerate(['NO', 'SKU NO.', 'SKU NAME', '수량']):
        R.append(_text(xs[j] + (cols[j] - text_px(s, tb, False) + 1) // 2, 4, s, tb, False))
    for i in range(1, ROWS + 1):
        s = str(i)
        R.append(_text(xs[0] + (cols[0] - text_px(s, tb, False) + 1) // 2, ROW_PX * i + 4, s, tb, False))
    # 내용 (나눔고딕 12)
    R += [fonts['n'](3), _sel(3)]
    for i, (sku, name, qty, fill, red) in enumerate(rows, start=1):
        for j, (s, rd) in enumerate([(sku, False), (name, red), (str(qty), False)], start=1):
            R.append(_color('FF0000' if rd else '000000'))
            R.append(_text(xs[j] + (cols[j] - text_px(s, tn) + 1) // 2, ROW_PX * i + 1, s, tn, True))
    R += [_sel(0x8000000D), _del(1), _del(3)]
    # 테두리 (가는 검은 선)
    R += [_brush(2, '000000'), _sel(2)]
    for i in range(ROWS + 2):
        R.append(_blt(0, ROW_PX * i, W + 1, 1))
    for x in xs:
        R.append(_blt(x, 0, 1, H + 1))
    R += [_sel(0x80000000), _del(2)]
    R.append(_rec(14, struct.pack('<III', 0, 16, 20)))           # EOF
    body = b''.join(R)
    hd = bytearray(header)
    struct.pack_into('<4i', hd, 8, 0, 0, W, H)
    fr = (round((W + 1) * 53000 / 1920), round((H + 1) * 29000 / 1080))
    struct.pack_into('<4i', hd, 24, 0, 0, fr[0], fr[1])
    struct.pack_into('<II', hd, 48, len(hd) + len(body), len(R) + 1)
    struct.pack_into('<H', hd, 56, 4)
    return bytes(hd) + body, W + 1


# ---------------------------------------------------------------- 엑셀 워크시트 (개체 안)
def make_xlsx(tpl, rows, c_width):
    z = zipfile.ZipFile(io.BytesIO(tpl))
    files = {n: z.read(n) for n in z.namelist()}
    st = files['xl/styles.xml'].decode('utf8')
    # 칸 색마다 fill, '무지' 빨강은 font 7 (샘플 styles 그대로)
    fills = re.search(r'<fills count="(\d+)">(.*?)</fills>', st, re.S)
    nfill = int(fills.group(1)); fill_xml = fills.group(2); fid = {}
    for _, _, _, f, _ in rows:
        if f and f not in fid:
            fid[f] = nfill; nfill += 1
            fill_xml += f'<fill><patternFill patternType="solid"><fgColor rgb="FF{f}"/><bgColor indexed="64"/></patternFill></fill>'
    st = st.replace(fills.group(0), f'<fills count="{nfill}">{fill_xml}</fills>')
    xfs = re.search(r'<cellXfs count="(\d+)">(.*?)</cellXfs>', st, re.S)
    nxf = int(xfs.group(1)); xf_xml = xfs.group(2); xid = {}
    for _, _, _, f, red in rows:
        k = (f, red)
        if k in xid: continue
        if k == (None, True): xid[k] = 9; continue          # 샘플: 빨강 글자, 색 없음
        if k == (None, False): xid[k] = 7; continue         # 샘플: 검은 글자, 색 없음
        xid[k] = nxf; nxf += 1
        xf_xml += (f'<xf numFmtId="0" fontId="{7 if red else 6}" fillId="{fid[f]}" borderId="1" xfId="0" applyFont="1" applyFill="1" '
                   f'applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>')
    st = st.replace(xfs.group(0), f'<cellXfs count="{nxf}">{xf_xml}</cellXfs>')
    files['xl/styles.xml'] = st.encode('utf8')
    # 공유 문자열: 머리글 4개는 틀 그대로, 뒤에 내용
    ss = files['xl/sharedStrings.xml'].decode('utf8')
    head = re.findall(r'<si>.*?</si>', ss, re.S)[:4]
    strs = list(head); idx = {}
    def si(s):
        if s not in idx:
            idx[s] = len(strs)
            sp = ' xml:space="preserve"' if s != s.strip() else ''
            strs.append(f'<si><t{sp}>{escape(s)}</t></si>')
        return idx[s]
    sh = files['xl/worksheets/sheet1.xml'].decode('utf8')
    rowattr = 'spans="1:4" s="2" customFormat="1" ht="16.5" customHeight="1" x14ac:dyDescent="0.3"'
    out = [re.search(r'<row r="1" .*?</row>', sh, re.S).group(0)]
    nstr = 4
    for i in range(1, ROWS + 1):
        r = i + 1
        if i <= len(rows):
            sku, name, qty, f, red = rows[i - 1]
            a, b = si(sku), si(name); nstr += 2
            cells = (f'<c r="A{r}" s="1"><v>{i}</v></c><c r="B{r}" s="7" t="s"><v>{a}</v></c>'
                     f'<c r="C{r}" s="{xid[(f, red)]}" t="s"><v>{b}</v></c><c r="D{r}" s="8"><v>{qty}</v></c>')
        else:
            cells = f'<c r="A{r}" s="1"><v>{i}</v></c><c r="B{r}" s="3"/><c r="C{r}" s="3"/><c r="D{r}" s="4"/>'
        out.append(f'<row r="{r}" {rowattr}>{cells}</row>')
    tail = re.findall(r'<row r="(?:2[7-9]|[3-9]\d)" [^>]*/>', sh)
    sh = re.sub(r'<sheetData>.*</sheetData>', lambda m: '<sheetData>' + ''.join(out) + ''.join(tail) + '</sheetData>', sh, flags=re.S)
    sh = sh.replace('<selection activeCell="D3" sqref="D3"/>', '<selection activeCell="D2" sqref="D2"/>')
    sh = re.sub(r'<col min="3" max="3" width="[\d.]+"', f'<col min="3" max="3" width="{c_width:g}"', sh)
    files['xl/worksheets/sheet1.xml'] = sh.encode('utf8')
    files['xl/sharedStrings.xml'] = (re.sub(r'<sst ([^>]*?)count="\d+" uniqueCount="\d+">.*</sst>',
                                            lambda m: f'<sst {m.group(1)}count="{nstr}" uniqueCount="{len(strs)}">' + ''.join(strs) + '</sst>',
                                            ss, flags=re.S)).encode('utf8')
    return _zip(files)


def _zip(files):
    b = io.BytesIO()
    with zipfile.ZipFile(b, 'w', zipfile.ZIP_DEFLATED) as z:
        for n, d in files.items(): z.writestr(n, d)
    return b.getvalue()


# ---------------------------------------------------------------- pptx 만들기
def make_pptx(tpl_bytes, g):
    z = zipfile.ZipFile(io.BytesIO(tpl_bytes))
    T = {n: z.read(n) for n in z.namelist()}
    tab = json.loads(T.pop('boxlist/widths.json'))
    emf_header = T.pop('boxlist/emf_header.bin')
    fonts_raw = {'n': T.pop('boxlist/font_n.bin'), 'b': T.pop('boxlist/font_b.bin')}
    fonts = {k: (lambda raw: (lambda ih: raw[:8] + struct.pack('<I', ih) + raw[12:]))(v) for k, v in fonts_raw.items()}
    slide_tpl = T.pop('ppt/slides/slide1.xml').decode('utf8')
    slide_rels = T.pop('ppt/slides/_rels/slide1.xml.rels').decode('utf8')
    vml_tpl = T.pop('ppt/drawings/vmlDrawing1.vml').decode('utf8')
    vml_rels = T.pop('ppt/drawings/_rels/vmlDrawing1.vml.rels').decode('utf8')
    xlsx_tpl = T.pop('ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx')
    mm, dd = g['arrive'].split('/')
    out = dict(T)
    sld_ids, prels = [], []
    for i, (label, rows) in enumerate(g['boxes'], start=1):
        # 이름이 칸보다 길면 SKU NAME 칸을 넓힘
        need = max([text_px(r[1], tab['n']) for r in rows] + [0]) + C_PAD
        cw = C_MIN
        while round(cw * 8) < need: cw += 0.125
        cols = [99, 99, round(cw * 8), 72]
        emf, wpx = make_emf(rows, cols, tab, fonts, emf_header)
        cx = wpx * EMU_PX
        data = 8 + i - 1
        spid = f'_x0000_s{data * 1024 + 26}'
        s = slide_tpl
        for k, v in {'{MM}': mm, '{DD}': dd, '{CENTER}': g['center'], '{ORDERS}': ', '.join(g['orders']), '{LABEL}': label,
                     '{CX}': str(cx), '{SPID}': spid}.items():
            s = s.replace(k, escape(v))
        out[f'ppt/slides/slide{i}.xml'] = s.encode('utf8')
        out[f'ppt/slides/_rels/slide{i}.xml.rels'] = (slide_rels.replace('vmlDrawing1.vml', f'vmlDrawing{i}.vml')
                                                     .replace('Microsoft_Excel_Worksheet1.xlsx', f'Microsoft_Excel_Worksheet{i}.xlsx')
                                                     .replace('image1.emf', f'image{i}.emf')).encode('utf8')
        out[f'ppt/drawings/vmlDrawing{i}.vml'] = (vml_tpl.replace('{DATA}', str(data)).replace('{SPID}', spid)
                                                  .replace('{WPT}', f'{wpx * 0.75:g}')).encode('utf8')
        out[f'ppt/drawings/_rels/vmlDrawing{i}.vml.rels'] = vml_rels.replace('image1.emf', f'image{i}.emf').encode('utf8')
        out[f'ppt/media/image{i}.emf'] = emf
        out[f'ppt/embeddings/Microsoft_Excel_Worksheet{i}.xlsx'] = make_xlsx(xlsx_tpl, rows, cw)
        sld_ids.append(f'<p:sldId id="{255 + i}" r:id="rId{1000 + i}"/>')
        prels.append(f'<Relationship Id="rId{1000 + i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{i}.xml"/>')
    p = out['ppt/presentation.xml'].decode('utf8')
    out['ppt/presentation.xml'] = re.sub(r'<p:sldIdLst>.*?</p:sldIdLst>', '<p:sldIdLst>' + ''.join(sld_ids) + '</p:sldIdLst>', p, flags=re.S).encode('utf8')
    pr = out['ppt/_rels/presentation.xml.rels'].decode('utf8')
    out['ppt/_rels/presentation.xml.rels'] = pr.replace('</Relationships>', ''.join(prels) + '</Relationships>').encode('utf8')
    ct = out['[Content_Types].xml'].decode('utf8')
    ov = ''.join(f'<Override PartName="/ppt/slides/slide{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
                 for i in range(1, len(g['boxes']) + 1))
    out['[Content_Types].xml'] = ct.replace('</Types>', ov + '</Types>').encode('utf8')
    app = out['docProps/app.xml'].decode('utf8')
    out['docProps/app.xml'] = re.sub(r'<Slides>\d+</Slides>', f'<Slides>{len(g["boxes"])}</Slides>', app).encode('utf8')
    order = ['[Content_Types].xml'] + [n for n in out if n != '[Content_Types].xml']
    return _zip({n: out[n] for n in order})


def make_all(result, tpl_bytes):
    """→ [(파일이름, bytes, 요약)]"""
    gs = read_result(result)
    res = []
    for g, fn in zip(gs, file_names(gs)):
        res.append((fn, make_pptx(tpl_bytes, g), {'center': g['center'], 'arrive': g['arrive'], 'orders': g['orders'],
                                                   'boxes': len(g['boxes']), 'qty': sum(q for _, rows in g['boxes'] for _, _, q, _, _ in rows)}))
    return res


# ---------------------------------------------------------------- 틀 만들기 (샘플 pptx → template.pptx)
def build_template(sample, dst):
    import olefile
    z = zipfile.ZipFile(sample)
    F = {n: z.read(n) for n in z.namelist()}
    rel = F['ppt/slides/_rels/slide1.xml.rels'].decode('utf8')
    ole = re.search(r'embeddings/(oleObject\d+\.bin)', rel).group(1)
    img = re.search(r'media/(image\d+\.emf)', rel).group(1)
    vml = re.search(r'drawings/(vmlDrawing\d+\.vml)', rel).group(1)
    # 슬라이드: 바뀌는 곳만 {자리표}
    s = F['ppt/slides/slide1.xml'].decode('utf8')
    runs = re.findall(r'<a:t>([^<]*)</a:t>', s)
    def sub_run(old, new, nth=0):
        nonlocal s
        pat = f'<a:t>{old}</a:t>'
        pos = -1
        for _ in range(nth + 1): pos = s.index(pat, pos + 1)
        s = s[:pos] + f'<a:t>{new}</a:t>' + s[pos + len(pat):]
    i_center = runs.index('입고처')
    center_runs = runs[i_center + 3: runs.index('센터', i_center)]           # 예: ['부천', '1 ']
    i_date = runs.index('입고예정일자 ')
    mm, dd = runs[i_date + 3], runs[i_date + 8]
    i_ord = runs.index('발주번호')
    ordr = next(r for r in runs[i_ord + 1:] if re.match(r'^\d{6,}', r))
    sub_run(mm, '{MM}'); sub_run(dd, '{DD}')
    sub_run(center_runs[0], '{CENTER}')
    for r in center_runs[1:]: sub_run(r, ' ' if r.endswith(' ') else '')
    sub_run(ordr, '{ORDERS}' + ordr[len(re.match(r'^\d+', ordr).group(0)):])
    sub_run(runs[-1], '{LABEL}')
    s = re.sub(r'(<p:xfrm><a:off x="\d+" y="\d+"/><a:ext cx=")\d+', r'\g<1>{CX}', s)
    s = re.sub(r'(<a:xfrm><a:off x="\d+" y="\d+"/><a:ext cx=")\d+(" cy="\d+"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>)', r'\g<1>{CX}\2', s)
    s = re.sub(r'imgW="\d+"', 'imgW="{CX}"', s)
    s = re.sub(r'spid="[^"]+"', 'spid="{SPID}"', s)
    rel2 = re.sub(r'<Relationship Id="(rId\d+)" Type="[^"]*/oleObject" Target="[^"]*"/>',
                  r'<Relationship Id="\1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="../embeddings/Microsoft_Excel_Worksheet1.xlsx"/>', rel)
    rel2 = rel2.replace(vml, 'vmlDrawing1.vml').replace(img, 'image1.emf')
    v = F[f'ppt/drawings/{vml}'].decode('utf8')
    v = re.sub(r'data="\d+"', 'data="{DATA}"', v)
    v = re.sub(r'id="_x0000_s\d+"', 'id="{SPID}"', v)
    v = re.sub(r'width:[\d.]+pt', 'width:{WPT}pt', v)
    vrel = F[f'ppt/drawings/_rels/{vml}.rels'].decode('utf8').replace(img, 'image1.emf')
    # 개체 안 엑셀
    x = olefile.OleFileIO(F[f'ppt/embeddings/{ole}']).openstream('Package').read()
    # EMF 머리말·글꼴 (샘플 그림에서)
    emf = F[f'ppt/media/{img}']
    hsize = struct.unpack('<I', emf[4:8])[0]
    fonts, i = {}, 0
    while i < len(emf):
        t, n = struct.unpack('<II', emf[i:i + 8])
        if t == 82:
            h = struct.unpack('<i', emf[i + 12:i + 16])[0]
            fonts.setdefault('n' if h == -16 else 'b', emf[i:i + n])
        i += n
    # 너비표: 샘플들 그림 글자 너비
    widths = json.load(open(sys.argv[4])) if len(sys.argv) > 4 else {'n': {}, 'b': {}}
    keep = {}
    for n, d in F.items():
        if n.startswith(('ppt/slides/', 'ppt/embeddings/', 'ppt/media/', 'ppt/drawings/')) or n == 'docProps/thumbnail.jpeg': continue
        keep[n] = d
    p = keep['ppt/presentation.xml'].decode('utf8')
    keep['ppt/presentation.xml'] = re.sub(r'<p:sldIdLst>.*?</p:sldIdLst>', '<p:sldIdLst></p:sldIdLst>', p, flags=re.S).encode('utf8')
    pr = keep['ppt/_rels/presentation.xml.rels'].decode('utf8')
    keep['ppt/_rels/presentation.xml.rels'] = re.sub(r'<Relationship Id="rId\d+" Type="[^"]*/slide" Target="slides/slide\d+\.xml"/>', '', pr).encode('utf8')
    r0 = keep['_rels/.rels'].decode('utf8')
    keep['_rels/.rels'] = re.sub(r'<Relationship Id="rId\d+" Type="[^"]*/thumbnail" Target="docProps/thumbnail.jpeg"/>', '', r0).encode('utf8')
    ct = keep['[Content_Types].xml'].decode('utf8')
    ct = re.sub(r'<Override PartName="/ppt/slides/slide\d+\.xml"[^>]*/>', '', ct)
    ct = ct.replace('<Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.oleObject"/>',
                    '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>')
    keep['[Content_Types].xml'] = ct.encode('utf8')
    keep['ppt/slides/slide1.xml'] = s.encode('utf8')
    keep['ppt/slides/_rels/slide1.xml.rels'] = rel2.encode('utf8')
    keep['ppt/drawings/vmlDrawing1.vml'] = v.encode('utf8')
    keep['ppt/drawings/_rels/vmlDrawing1.vml.rels'] = vrel.encode('utf8')
    keep['ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx'] = x
    keep['boxlist/widths.json'] = json.dumps(widths, ensure_ascii=False).encode('utf8')
    keep['boxlist/emf_header.bin'] = emf[:hsize]
    keep['boxlist/font_n.bin'] = fonts['n']
    keep['boxlist/font_b.bin'] = fonts['b']
    open(dst, 'wb').write(_zip(keep))


if __name__ == '__main__':
    if sys.argv[1] == 'template':
        build_template(sys.argv[2], sys.argv[3]); print('틀 저장:', sys.argv[3])
    else:
        import os
        src, tpl, dst = sys.argv[1:4]
        os.makedirs(dst, exist_ok=True)
        res = make_all(src, open(tpl, 'rb').read())
        if not res: print('트럭(파레트) 센터 없음 — 박스 적재리스트 안 만듦')
        for fn, data, info in res:
            open(os.path.join(dst, fn), 'wb').write(data)
            print(fn, f"{info['center']} 입고 {info['arrive']} 박스 {info['boxes']} 장수 {info['qty']} 발주번호 {', '.join(info['orders'])}")
