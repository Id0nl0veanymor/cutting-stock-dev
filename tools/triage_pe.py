import pefile, math, sys, collections

P = r"F:\desk\Project1.exe"
pe = pefile.PE(P, fast_load=False)
pe.parse_data_directories()

print("=== 基本信息 ===")
print("Machine:", hex(pe.FILE_HEADER.Machine), pefile.MACHINE_TYPE.get(pe.FILE_HEADER.Machine))
print("TimeDateStamp:", pe.FILE_HEADER.TimeDateStamp)
import datetime
print("  编译时间:", datetime.datetime.utcfromtimestamp(pe.FILE_HEADER.TimeDateStamp).isoformat(), "UTC")
print("Characteristics:", hex(pe.FILE_HEADER.Characteristics))
print("Subsystem:", pe.OPTIONAL_HEADER.Subsystem)
print("Magic:", hex(pe.OPTIONAL_HEADER.Magic), "PE32+" if pe.OPTIONAL_HEADER.Magic == 0x20b else "PE32")

print("\n=== 节表 (名称/虚拟大小/原始大小/熵) ===")
for s in pe.sections:
    name = s.Name.rstrip(b"\x00").decode("latin1", "replace")
    data = s.get_data()
    ent = 0.0
    if data:
        c = collections.Counter(data)
        n = len(data)
        ent = -sum((v / n) * math.log2(v / n) for v in c.values())
    print(f"  {name:10s} vsize={s.Misc_VirtualSize:>9d} raw={s.SizeOfRawData:>9d} "
          f"entropy={ent:5.3f} flags={hex(s.Characteristics)}")

print("\n=== 导入 DLL ===")
if hasattr(pe, "DIRECTORY_ENTRY_IMPORT"):
    for d in pe.DIRECTORY_ENTRY_IMPORT:
        dll = d.dll.decode("latin1", "replace")
        funcs = [imp.name.decode("latin1", "replace") if imp.name else f"ord{imp.ordinal}" for imp in d.imports]
        print(f"  {dll}  ({len(funcs)})")
else:
    print("  <无导入表>")

print("\n=== 导出 ===")
if hasattr(pe, "DIRECTORY_ENTRY_EXPORT"):
    for e in pe.DIRECTORY_ENTRY_EXPORT.symbols[:30]:
        print("  ", e.name, e.ordinal)
else:
    print("  <无导出>")

print("\n=== 资源类型 ===")
if hasattr(pe, "DIRECTORY_ENTRY_RESOURCE"):
    seen = []
    for r in pe.DIRECTORY_ENTRY_RESOURCE.entries:
        nm = pefile.RESOURCE_TYPE.get(r.struct.Id, r.struct.Id)
        if r.name:
            nm = str(r.name)
        seen.append(nm)
        cnt = 0
        if hasattr(r, "directory"):
            for sub in r.directory.entries:
                if hasattr(sub, "directory"):
                    cnt += len(sub.directory.entries)
                else:
                    cnt += 1
        print(f"  {nm}  ({cnt})")
else:
    print("  <无资源>")

print("\n=== Rich Header (编译器版本指纹) ===")
try:
    rich = pe.parse_rich_header()
    if rich:
        print("  xor key:", hex(rich.get("key", 0)))
        for prod, cnt in rich.get("values", [])[:12]:
            print(f"    prod_id={prod:>6d} count={cnt}")
except Exception as ex:
    print("  <无法解析>", ex)

print("\n=== 关键字符串标记 ===")
raw = open(P, "rb").read()
marks = [b"BSJB", b"mscoree", b"_CorExeMain", b"v2.0.50727", b"v4.0.30319",
         b"UPX", b"VMProtect", b"Themida", b"ASPack", b"MPRESS", b"Enigma",
         b"Delphi", b"Borland", b"Embarcadero", b"TCC", b"MinGW", b"GCC:",
         b"Microsoft Visual C", b"MSVC", b"Python", b"AutoIt", b"NSIS", b"Inno Setup",
         b"dotnet", b".NET", b"Qt", b"MFC", b"Rich", b"PyInstaller", b"py2exe",
         b"Lua", b"JScript", b"VBScript", b"WinRAR", b"7-Zip", b"Electron"]
for m in marks:
    c = raw.count(m)
    if c:
        print(f"  {m.decode('latin1'):24s} x{c}")
