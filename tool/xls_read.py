"""바코드 .xls(엑셀 97-2003) 파일에서 시트 이름과 칸 값만 읽음. 검사(verify.py)용.
사이트(브라우저)에는 xlrd가 없어서 직접 읽음: OLE2 묶음 파일 -> Workbook 흐름 -> BIFF8 기록(글자·숫자)."""
import struct

ENDCHAIN = 0xFFFFFFFE


def _streams(data):
    if data[:8] != b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1':
        raise ValueError('xls 파일이 아님')
    ssz = 1 << struct.unpack_from('<H', data, 30)[0]
    msz = 1 << struct.unpack_from('<H', data, 32)[0]
    n_fat, dir_start = struct.unpack_from('<I', data, 44)[0], struct.unpack_from('<I', data, 48)[0]
    cutoff, mfat_start, n_mfat, difat_start, n_difat = struct.unpack_from('<IIIII', data, 56)
    sec = lambda i: data[512 + i * ssz: 512 + (i + 1) * ssz]
    difat = list(struct.unpack_from('<109I', data, 76))
    d = difat_start
    for _ in range(n_difat):
        s = sec(d); difat += struct.unpack_from(f'<{ssz // 4 - 1}I', s); d = struct.unpack_from('<I', s, ssz - 4)[0]
    fat = []
    for i in difat[:n_fat]:
        fat += struct.unpack(f'<{ssz // 4}I', sec(i))

    def chain(start, table):
        out, seen = [], set()
        while start < 0xFFFFFFFA and start not in seen:
            seen.add(start); out.append(start); start = table[start]
        return out

    def read(start, size=None):
        b = b''.join(sec(i) for i in chain(start, fat))
        return b if size is None else b[:size]

    dirs = read(dir_start)
    ents = []
    for k in range(len(dirs) // 128):
        e = dirs[k * 128:(k + 1) * 128]
        nl = struct.unpack_from('<H', e, 64)[0]
        name = e[:max(0, nl - 2)].decode('utf-16-le', 'replace')
        typ = e[66]; start, size = struct.unpack_from('<II', e, 116)
        ents.append((name, typ, start, size))
    root = next(e for e in ents if e[1] == 5)
    mini = read(root[2], root[3]) if root[3] else b''
    mfat = []
    if n_mfat:
        mb = read(mfat_start); mfat = list(struct.unpack(f'<{len(mb) // 4}I', mb))
    out = {}
    for name, typ, start, size in ents:
        if typ != 2: continue
        if size < cutoff:
            out[name] = b''.join(mini[i * msz:(i + 1) * msz] for i in chain(start, mfat))[:size]
        else:
            out[name] = read(start, size)
    return out


def _records(buf, pos=0):
    while pos + 4 <= len(buf):
        t, n = struct.unpack_from('<HH', buf, pos)
        yield t, buf[pos + 4:pos + 4 + n], pos
        pos += 4 + n


def _sst(parts):
    """SST + CONTINUE 조각 -> 글자 목록. 글자가 조각 경계에서 끊기면 다음 조각 첫 바이트가 글자 폭(1바이트/2바이트)"""
    strs = []
    total = struct.unpack_from('<I', parts[0], 4)[0]
    pi, p, buf = 0, 8, parts[0]

    def need(k):
        nonlocal pi, p, buf
        if p + k <= len(buf): return
        raise IndexError

    def nxt():
        nonlocal pi, p, buf
        pi += 1; buf = parts[pi]; p = 0

    for _ in range(total):
        if p >= len(buf): nxt()
        cch = struct.unpack_from('<H', buf, p)[0]; flg = buf[p + 2]; p += 3
        wide, rich, ext = flg & 1, flg & 8, flg & 4
        nrun = next_ext = 0
        if rich: nrun = struct.unpack_from('<H', buf, p)[0]; p += 2
        if ext: next_ext = struct.unpack_from('<I', buf, p)[0]; p += 4
        s, left = [], cch
        while left:
            if p >= len(buf):
                nxt(); wide = buf[0] & 1; p = 1
            w = 2 if wide else 1
            take = min(left, (len(buf) - p) // w)
            chunk = buf[p:p + take * w]
            s.append(chunk.decode('utf-16-le') if wide else chunk.decode('latin-1'))
            p += take * w; left -= take
        skip = nrun * 4 + next_ext
        while skip:
            if p >= len(buf): nxt()
            t = min(skip, len(buf) - p); p += t; skip -= t
        strs.append(''.join(s))
    return strs


def _rk(v):
    x = struct.unpack('<d', struct.pack('<Q', (v & 0xFFFFFFFC) << 32))[0] if not v & 2 else (v >> 2) - ((v >> 31 & 1) << 30)
    return x / 100 if v & 1 else x


def read_xls(path):
    """-> [(시트 이름, [[칸 값, ...], ...])]. 값은 글자 또는 숫자(float), 빈칸은 ''"""
    with open(path, 'rb') as f: data = f.read()
    st = _streams(data)
    wb = st.get('Workbook') or st.get('Book')
    if wb is None: raise ValueError('xls 안에 Workbook이 없음')
    sheets, sst_parts, in_sst = [], [], False
    for t, b, pos in _records(wb):
        if t == 0x0085:                       # BOUNDSHEET
            off = struct.unpack_from('<I', b, 0)[0]; cch, fl = b[6], b[7]
            name = b[8:8 + cch * 2].decode('utf-16-le') if fl & 1 else b[8:8 + cch].decode('latin-1')
            sheets.append((name, off))
        if t == 0x00FC: sst_parts = [b]; in_sst = True; continue
        if t == 0x003C and in_sst: sst_parts.append(b); continue
        in_sst = False
        if t == 0x000A: break                 # 통합문서 부분 끝
    sst = _sst(sst_parts) if sst_parts else []
    out = []
    for name, off in sheets:
        cells, fcell = {}, None
        for t, b, pos in _records(wb, off):
            if t == 0x000A and pos > off: break
            if t == 0x0006:                       # FORMULA: 계산된 값을 씀 (CSV의 ="6080..."를 엑셀이 xls로 저장하면 수식이 됨)
                r, c = struct.unpack_from('<HH', b); res = b[6:14]; fcell = None
                if res[6:8] == b'\xff\xff':
                    if res[0] == 0: fcell = (r, c)        # 글자: 바로 다음 STRING에 있음
                    elif res[0] == 1: cells[(r, c)] = float(res[2])
                else: cells[(r, c)] = struct.unpack('<d', res)[0]
                continue
            if t == 0x0207 and fcell:                 # STRING (수식 결과 글자)
                n, fl = struct.unpack_from('<H', b)[0], b[2]
                cells[fcell] = b[3:3 + n * 2].decode('utf-16-le') if fl & 1 else b[3:3 + n].decode('latin-1'); fcell = None
                continue
            if t == 0x00FD:  r, c, _, i = struct.unpack_from('<HHHI', b); cells[(r, c)] = sst[i]
            elif t == 0x0203: r, c, _, v = struct.unpack_from('<HHHd', b); cells[(r, c)] = v
            elif t == 0x027E: r, c, _, v = struct.unpack_from('<HHHI', b); cells[(r, c)] = _rk(v)
            elif t == 0x00BD:
                r, c0 = struct.unpack_from('<HH', b)
                for k in range((len(b) - 6) // 6): cells[(r, c0 + k)] = _rk(struct.unpack_from('<I', b, 6 + k * 6)[0])
            elif t == 0x0204:
                r, c, _, n = struct.unpack_from('<HHHH', b); fl = b[8]
                cells[(r, c)] = b[9:9 + n * 2].decode('utf-16-le') if fl & 1 else b[9:9 + n].decode('latin-1')
        nr = max([r for r, _ in cells] + [-1]) + 1; nc = max([c for _, c in cells] + [-1]) + 1
        out.append((name, [[cells.get((r, c), '') for c in range(nc)] for r in range(nr)]))
    return out
