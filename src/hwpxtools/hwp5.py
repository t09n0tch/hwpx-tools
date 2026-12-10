"""Read HWP 5.0 binary files (.hwp, or .hwpx files that are really HWP 5.0) without Hangul.

Only what is needed to check a file: paragraph text (body, tables, captions in document
order) and embedded images. No dependencies: a small OLE compound-file reader plus the
BodyText record parser (HWP 5.0 spec: PARA_TEXT = tag 67, deflate-compressed streams).
"""
import struct
import zlib

def cfb_streams(path):
    d = open(path, "rb").read()
    ss = 1 << struct.unpack_from("<H", d, 30)[0]
    mss = 1 << struct.unpack_from("<H", d, 32)[0]
    nfat, dir1 = struct.unpack_from("<II", d, 44)
    cutoff, minifat1, nminifat, difat1, ndifat = struct.unpack_from("<IIIII", d, 56)
    sec = lambda i: d[512 + i * ss: 512 + (i + 1) * ss]
    difat = list(struct.unpack_from("<109I", d, 76))
    s = difat1
    for _ in range(ndifat):
        b = sec(s); difat += struct.unpack_from("<%dI" % (ss // 4 - 1), b); s = struct.unpack_from("<I", b, ss - 4)[0]
    fat = []
    for i in difat[:nfat]:
        fat += struct.unpack("<%dI" % (ss // 4), sec(i))
    def chain(s):
        out = []
        while s < 0xFFFFFFFA:
            out.append(s); s = fat[s]
        return out
    rd = lambda s: b"".join(sec(i) for i in chain(s))
    dird = rd(dir1)
    ents = []
    for o in range(0, len(dird), 128):
        e = dird[o:o + 128]
        nl = struct.unpack_from("<H", e, 64)[0]
        name = e[:max(nl - 2, 0)].decode("utf-16le")
        typ = e[66]
        l, r, c = struct.unpack_from("<III", e, 68)
        start, size = struct.unpack_from("<IQ", e, 116)
        ents.append((name, typ, l, r, c, start, size))
    root = ents[0]
    ministream = rd(root[5])
    minifat = []
    for i in chain(minifat1):
        minifat += struct.unpack("<%dI" % (ss // 4), sec(i))
    def rdmini(s, size):
        out = b""
        while s < 0xFFFFFFFA:
            out += ministream[s * mss:(s + 1) * mss]; s = minifat[s]
        return out[:size]
    res = {}
    def walk(i, prefix):
        if i == 0xFFFFFFFF: return
        name, typ, l, r, c, start, size = ents[i]
        walk(l, prefix); walk(r, prefix)
        p = prefix + name
        if typ == 2:
            res[p] = rdmini(start, size) if size < cutoff else rd(start)[:size]
        elif typ == 1:
            walk(c, p + "/")
    walk(root[4], "")
    return res

EXT = {1, 2, 3, 11, 12, 14, 15, 16, 17, 18, 21, 22, 23, 4, 5, 6, 7, 8, 9, 19, 20}

def records(b):
    o = 0
    while o + 4 <= len(b):
        h = struct.unpack_from("<I", b, o)[0]; o += 4
        tag, lvl, size = h & 0x3FF, (h >> 10) & 0x3FF, h >> 20
        if size == 0xFFF:
            size = struct.unpack_from("<I", b, o)[0]; o += 4
        yield tag, lvl, b[o:o + size]; o += size

def para_text(p):
    out, i = [], 0
    n = len(p) // 2
    while i < n:
        c = struct.unpack_from("<H", p, i * 2)[0]
        if c < 32:
            if c in EXT:
                if c == 9: out.append("\t")
                i += 8; continue
            if c in (10, 13): out.append("\n" if c == 10 else "")
            i += 1; continue
        out.append(chr(c)); i += 1
    return "".join(out)



def open_streams(path):
    st = cfb_streams(path)
    if "FileHeader" not in st or not st["FileHeader"].startswith(b"HWP Document File"):
        raise ValueError(f"{path}: not an HWP 5.0 file")
    compressed = struct.unpack_from("<I", st["FileHeader"], 36)[0] & 1
    if struct.unpack_from("<I", st["FileHeader"], 36)[0] & 2:
        raise ValueError(f"{path}: password-protected HWP")
    return st, compressed


def paragraphs(path):
    """List of paragraph strings in document order (all BodyText sections)."""
    st, comp = open_streams(path)
    secs = sorted([k for k in st if k.startswith("BodyText/Section")], key=lambda k: int(k[16:]))
    out = []
    for k in secs:
        b = zlib.decompress(st[k], -15) if comp else st[k]
        for tag, lvl, data in records(b):
            if tag == 67:
                out.append(para_text(data))
    return out


def images(path):
    """{name: bytes} of embedded images (BinData storage)."""
    st, comp = open_streams(path)
    out = {}
    for k, v in st.items():
        if k.startswith("BinData/"):
            try:
                v = zlib.decompress(v, -15)
            except zlib.error:
                pass
            out[k.split("/", 1)[1]] = v
    return out
