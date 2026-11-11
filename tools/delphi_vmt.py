import pefile, struct

P = r"F:\desk\Project1.exe"
pe = pefile.PE(P, fast_load=False)
raw = open(P, "rb").read()
IB = pe.OPTIONAL_HEADER.ImageBase
SIZE_IMG = pe.OPTIONAL_HEADER.SizeOfImage

def va2off(va):
    try:
        rva = va - IB
        if rva < 0 or rva >= SIZE_IMG:
            return None
        return pe.get_offset_from_rva(rva)
    except Exception:
        return None

def dword(off):
    return struct.unpack_from("<I", raw, off)[0]

def word(off):
    return struct.unpack_from("<H", raw, off)[0]

def sstr(off):
    n = raw[off]
    return raw[off + 1:off + 1 + n].decode("latin1", "replace")

# ---------- 1. 全盘扫描候选 VMT ----------
cands = set()
for off in range(0, len(raw) - 4, 4):
    v = dword(off)
    if IB <= v < IB + SIZE_IMG:
        cands.add(v)

vmts = []
for va in cands:
    off_self = va2off(va - 76)
    if off_self is None or off_self + 4 > len(raw):
        continue
    if dword(off_self) == va:
        vmts.append(va)

print(f"=== 发现 {len(vmts)} 个 VMT ===")

found = {}
for vmt in vmts:
    off_cls = va2off(vmt - 44)
    if off_cls is None:
        continue
    pname = dword(off_cls)
    off_name = va2off(pname)
    if off_name is None or off_name >= len(raw):
        continue
    try:
        cls = sstr(off_name)
    except Exception:
        continue
    if not cls or not cls[0].isalpha():
        continue
    found.setdefault(cls, vmt)

print("类名抽样:", ", ".join(list(found)[:20]))
print("总类数:", len(found))

# ---------- 2. 解析方法表 ----------
def parse_methods(vmt):
    off_mt = va2off(vmt - 52)
    if off_mt is None:
        return []
    pmt = dword(off_mt)
    off = va2off(pmt)
    if off is None or off + 2 > len(raw):
        return []
    cnt = word(off)
    if cnt == 0 or cnt > 500:
        return []
    cur = off + 2
    out = []
    for _ in range(cnt):
        try:
            entry_size = word(cur)
            code = dword(cur + 2)
            nm = sstr(cur + 6)
        except Exception:
            break
        out.append((nm, code, entry_size))
        if entry_size == 0:
            break
        cur += entry_size
    return out

print("\n=== 具有 published 方法的类 ===")
target = None
for cls, vmt in found.items():
    ms = parse_methods(vmt)
    if ms:
        print(f"  {cls}: {len(ms)} 个方法  (VMT=0x{vmt:x})")
        if cls == "TForm1":
            target = ms

if target:
    print("\n=== TForm1 方法名 -> 地址 ===")
    rows = []
    for nm, code, _ in target:
        off = va2off(code)
        rows.append((nm, code, off))
        print(f"  {nm:48s} VA=0x{code:08x}  file=0x{off:06x}" if off is not None
              else f"  {nm:48s} VA=0x{code:08x}  file=<n/a>")
    with open("TForm1_methods.csv", "w", encoding="utf-8") as f:
        f.write("name,va,file_offset\n")
        for nm, code, off in rows:
            f.write(f"{nm},0x{code:08x},{'' if off is None else hex(off)}\n")
    print("\n已写出 TForm1_methods.csv")
