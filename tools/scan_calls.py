import pefile, struct, capstone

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

md = capstone.Cs(capstone.CS_ARCH_X86, capstone.CS_MODE_32)
md.detail = False

def disasm_at(va, max_insn=400):
    off = va2off(va)
    if off is None:
        return []
    code = raw[off:off + max_insn * 7]
    out = []
    for ins in md.disasm(code, va):
        out.append(ins)
        if len(out) >= max_insn:
            break
        # 函数结束启发式
        if ins.mnemonic in ("ret", "retn") or (ins.mnemonic == "jmp" and ins.op_str.startswith("0x")):
            if ins.mnemonic.startswith("ret"):
                break
    return out

TARGETS = {
    "Button1Click  (计算)": 0x0046EED4,
    "BeispielClick (例子1)": 0x00471F3C,
    "Beispiel2Click(例子2)": 0x004727B8,
}

for label, va in TARGETS.items():
    ins = disasm_at(va)
    print(f"\n{'='*72}\n{label}  @0x{va:08x}   ({len(ins)} 条指令)\n{'='*72}")
    calls = []
    for i in ins:
        if i.mnemonic == "call":
            tgt = i.op_str
            calls.append((i.address, tgt))
    print(f"前 12 条指令:")
    for i in ins[:12]:
        print(f"  0x{i.address:08x}  {i.mnemonic:8s} {i.op_str}")
    print(f"\n调用点 ({len(calls)} 个):")
    for addr, tgt in calls:
        print(f"  0x{addr:08x}  -> {tgt}")
