import pefile

P = r"F:\desk\Project1.exe"
pe = pefile.PE(P, fast_load=False)
pe.parse_data_directories()
raw = open(P, "rb").read()

def walk(entries, path=""):
    out = []
    for e in entries:
        if e.name:
            name = str(e.name)
        else:
            nm = pefile.RESOURCE_TYPE.get(e.struct.Id)
            name = nm if nm else f"type#{e.struct.Id}"
        if hasattr(e, "directory"):
            out += walk(e.directory.entries, f"{path}/{name}")
        else:
            d = e.data.struct
            blob = raw[d.OffsetToData:d.OffsetToData + d.Size]
            out.append((f"{path}/{name}", blob, d.OffsetToData))
    return out

items = walk(pe.DIRECTORY_ENTRY_RESOURCE.entries)
print(f"=== 资源条目共 {len(items)} 项 ===")
for pathname, blob, off in items:
    print(f"  {pathname:34s} offset=0x{off:06x}  size={len(blob)}")

print("\n=== RCDATA (Delphi 窗体/包信息) ===")
for pathname, blob, off in items:
    if "RCDATA" in pathname:
        print(f"\n[{pathname.split('/')[-1]}] {len(blob)} bytes @0x{off:06x}")
        print("  head:", blob[:80].hex(" "))
        print("  ascii:", "".join(chr(b) if 32 <= b < 127 else "." for b in blob[:80]))
