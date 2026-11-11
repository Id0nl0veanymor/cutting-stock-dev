import pefile, re, struct

P = r"F:\desk\Project1.exe"
pe = pefile.PE(P, fast_load=False)
pe.parse_data_directories()
raw = open(P, "rb").read()

# ---------- 1. 自定义类名（排除 VCL 标准类） ----------
strings = [x.decode("latin1") for x in re.findall(rb"[\x20-\x7e]{4,}", raw)]
cls = [s for s in strings if re.fullmatch(r"T[A-Za-z0-9_]{2,40}", s)]
uniq = list(dict.fromkeys(cls))
vcl_prefix = ("TObject","TPersistent","TComponent","TControl","TWinControl","TGraphic",
              "TStream","TStrings","TString","TList","TCollection","TInterfaced",
              "TCustom","TForm","TThread","TReader","TWriter","TFiler","TClass",
              "TProp","TIdent","TReg","TInt","TBasic","TAlign","TBiDi","TShift",
              "THelp","TShort","TNotify","TFont","TCanvas","TPen","TBrush","TBitmap",
              "TMenuItem","TMenu","TDateTime","TVariant","TOle","TException","TError",
              "TExcept","TSync","TCritical","TMulti","TChunk","THandle","TMemory",
              "TResource","TFile","TStream","TField","TDataSet","TDataSource")
custom = [c for c in uniq if not c.startswith(vcl_prefix)]
print("=== 疑似自定义类（非标准 VCL 前缀） ===")
for c in custom[:40]:
    print("  ", c)
print(f"  (共 {len(custom)} 个 / 全部类名 {len(uniq)} 个)")

# ---------- 2. RCDATA 资源 ----------
print("\n=== RCDATA 资源内容 ===")
if hasattr(pe, "DIRECTORY_ENTRY_RESOURCE"):
    for r in pe.DIRECTORY_ENTRY_RESOURCE.entries:
        if pefile.RESOURCE_TYPE.get(r.struct.Id) == "RT_RCDATA" or r.struct.Id == 10:
            for sub in getattr(r, "directory", []) and r.directory.entries or []:
                for lang in getattr(sub, "directory", []) and sub.directory.entries or []:
                    d = lang.data.struct
                    blob = raw[d.OffsetToData: d.OffsetToData + d.Size]
                    nm = str(sub.name) if sub.name else f"id={sub.struct.Id}"
                    print(f"  [{nm}] size={len(blob)}")
                    print("    head:", blob[:120])
                    print("    tail:", blob[-60:])

# ---------- 3. 中文 GBK 字符串 ----------
print("\n=== 中文 (GBK) 字符串 ===")
found = []
for m in re.finditer(rb"(?:[\xb0-\xf7][\xa1-\xfe]){3,}", raw):
    try:
        t = m.group().decode("gbk")
        if 2 <= len(t) <= 40:
            found.append((m.start(), t))
    except Exception:
        pass
for off, t in found[:35]:
    print(f"  0x{off:06x}  {t}")
print(f"  (共 {len(found)} 条)")

# ---------- 4. 版本信息 ----------
print("\n=== VS_VERSIONINFO ===")
if hasattr(pe, "FileInfo"):
    for fi_list in pe.FileInfo:
        for fi in fi_list:
            if hasattr(fi, "StringTable"):
                for st in fi.StringTable:
                    for k, v in st.entries.items():
                        print(f"  {k.decode('latin1','replace')}: {v.decode('latin1','replace')}")
