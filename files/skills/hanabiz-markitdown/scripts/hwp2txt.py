"""HWP(한글 5.x) 본문 텍스트 추출. 사용법: python hwp2txt.py <파일.hwp> [출력.txt]
의존성: olefile (pip install --user olefile)"""
import sys, zlib, struct, site
sys.path.append(site.getusersitepackages())
import olefile
CHAR_CTRL = {0, 10, 13, 24, 25, 26, 27, 28, 29, 30, 31}  # 1 WCHAR
def para_text(b):
    u = struct.unpack(f'<{len(b)//2}H', b[:len(b)//2*2]); out=[]; i=0
    while i < len(u):
        c = u[i]
        if c < 32:
            if c in CHAR_CTRL:
                if c in (10, 13): out.append('\n')
                elif c == 9: out.append('\t')
                i += 1
            else:
                if c == 9: out.append('\t')
                i += 8
        else:
            out.append(chr(c)); i += 1
    return ''.join(out)
def hwp_text(path):
    ole = olefile.OleFileIO(path)
    compressed = ole.openstream('FileHeader').read()[36] & 1
    secs = sorted([e for e in ole.listdir() if e[0] == 'BodyText'], key=lambda e: int(e[1][7:]))
    out = []
    for s in secs:
        data = ole.openstream(s).read()
        if compressed: data = zlib.decompress(data, -15)
        i = 0
        while i + 4 <= len(data):
            h = struct.unpack_from('<I', data, i)[0]; i += 4
            tag, size = h & 0x3FF, (h >> 20) & 0xFFF
            if size == 0xFFF: size = struct.unpack_from('<I', data, i)[0]; i += 4
            if tag == 67: out.append(para_text(data[i:i+size]).rstrip())
            i += size
    return '\n'.join(out)
if __name__ == '__main__':
    t = hwp_text(sys.argv[1])
    if len(sys.argv) > 2: open(sys.argv[2], 'w', encoding='utf-8').write(t); print(len(t), 'chars')
    else: sys.stdout.reconfigure(encoding='utf-8'); print(t)
