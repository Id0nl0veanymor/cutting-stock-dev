import struct, pefile

P = r"F:\desk\Project1.exe"
pe = pefile.PE(P, fast_load=False)
RVA, SIZE = 0xF627C, 6190
data = pe.get_data(RVA, SIZE)

class R:
    def __init__(s, b): s.b, s.p = b, 0
    def eof(s): return s.p >= len(s.b)
    def u8(s):
        v = s.b[s.p]; s.p += 1; return v
    def raw(s, n):
        v = s.b[s.p:s.p + n]; s.p += n; return v
    def sstr(s):
        n = s.u8(); return s.raw(n).decode("latin1", "replace")
    def u32(s):
        v = struct.unpack_from("<I", s.b, s.p)[0]; s.p += 4; return v
    def num(s, fmt):
        v = struct.unpack_from(fmt, s.b, s.p)[0]; s.p += struct.calcsize(fmt); return v

def read_value(r):
    t = r.u8()
    if t == 0:  return None
    if t == 1:
        out = []
        while r.b[r.p] != 0:
            out.append(read_value(r))
        r.p += 1
        return out
    if t == 2:  return r.num("<b")
    if t == 3:  return r.num("<h")
    if t == 4:  return r.num("<i")
    if t == 5:  return round(r.num("<d") if False else (struct.unpack_from("<d", r.b, r.p)[0], setattr(r, "p", r.p + 10))[0], 6)
    if t == 6:
        n = r.u8(); return r.raw(n).decode("gbk", "replace")
    if t == 7:  return r.sstr()
    if t == 8:  return False
    if t == 9:  return True
    if t == 10:
        n = r.u32(); r.raw(n); return f"<binary {n}B>"
    if t == 11:
        it = []
        while True:
            v = r.sstr()
            if v == "": break
            it.append(v)
        return "[" + ",".join(it) + "]"
    if t == 12:
        n = r.u32(); return r.raw(n).decode("gbk", "replace")
    if t == 13: return "nil"
    if t == 14:
        it = []
        while r.b[r.p] != 0:
            r.p += 1
            props = []
            while r.b[r.p] != 0:
                pn = r.sstr(); props.append(f"{pn}={fmt(read_value(r))}")
            r.p += 1
            it.append("{" + "; ".join(props) + "}")
        r.p += 1
        return "<collection " + " ".join(it) + ">"
    if t == 15: return round(r.num("<f"), 6)
    if t == 16: r.raw(8); return "currency"
    if t == 17: r.raw(8); return "date"
    if t == 18:
        n = r.u32(); return r.raw(n * 2).decode("utf-16-le", "replace")
    if t == 19: return r.num("<q")
    if t == 20:
        n = r.u32(); return r.raw(n).decode("utf-8", "replace")
    if t == 21: return round(r.num("<d"), 6)
    return f"<unk{t}>"

def fmt(v):
    return "'" + str(v).replace("'", "''") + "'" if isinstance(v, str) else str(v)

LOG = []
def read_object(r, depth=0):
    cls = r.sstr()
    name = r.sstr()
    ind = "  " * depth
    LOG.append(f"{ind}object {name}: {cls}")
    while r.b[r.p] != 0:
        pn = r.sstr()
        pv = read_value(r)
        LOG.append(f"{ind}  {pn} = {fmt(pv)}")
    r.p += 1
    while r.b[r.p] != 0:
        read_object(r, depth + 1)
    r.p += 1
    LOG.append(f"{ind}end")

r = R(data)
sig = r.raw(4)
print("signature:", sig.decode("latin1", "replace"))
read_object(r)
print(f"consumed {r.p} / {SIZE} bytes  ({'OK' if r.p == SIZE else 'MISMATCH'})\n")
open("TFORM1.dfm", "w", encoding="utf-8").write("\n".join(LOG))
print("\n".join(LOG))
