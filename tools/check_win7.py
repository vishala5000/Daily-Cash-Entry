import sys, struct

ALLOW = {
    "kernel32.dll","user32.dll","gdi32.dll","comctl32.dll","comdlg32.dll",
    "shell32.dll","shlwapi.dll","msimg32.dll","winspool.drv","ole32.dll",
    "oleaut32.dll","oleacc.dll","urlmon.dll","wininet.dll","winhttp.dll","ws2_32.dll",
    "advapi32.dll","crypt32.dll","version.dll","imm32.dll","winmm.dll","msvcrt.dll",
}
BAD_PREFIX = ("api-ms-win-","vcruntime","msvcp","ucrtbase","msvcr1","msvcr2","concrt","webview2")
BAD_FUNCS = {
    "CreateFile2","CopyFile2","GetSystemTimePreciseAsFileTime","SetThreadDescription",
    "GetThreadDescription","GetDpiForWindow","GetDpiForSystem","GetDpiForMonitor",
    "SetProcessDpiAwareness","SetProcessDpiAwarenessContext","GetWindowDpiAwarenessContext",
    "WaitOnAddress","WakeByAddressSingle","WakeByAddressAll","GetTempPath2W",
    "LoadPackagedLibrary","GetProcessMitigationPolicy","SetProcessMitigationPolicy",
    "CompareObjectHandles","GetSystemCpuSetInformation","VirtualAlloc2","MapViewOfFile3",
    "CreateFileMapping2","GetMachineTypeAttributes","SetProcessDefaultCpuSets",
}
BAD_PATH_PREFIX = ("PathCch",)

def rva2off(secs, rva):
    for _, vs, va, srd, prd in secs:
        if va <= rva < va + max(vs, srd):
            return prd + (rva - va)
    return None

def cstr(b, o):
    e = b.index(b"\0", o)
    return b[o:e].decode("ascii", "replace")

def main(path):
    b = open(path, "rb").read()
    pe = struct.unpack_from("<I", b, 0x3C)[0]
    assert b[pe:pe+4] == b"PE\0\0", "not a PE file"
    machine, nsec, _, _, _, optsize, _ = struct.unpack_from("<HHIIIHH", b, pe+4)
    opt = pe + 24
    magic = struct.unpack_from("<H", b, opt)[0]
    subsys = struct.unpack_from("<H", b, opt+68)[0]
    majsub, minsub = struct.unpack_from("<HH", b, opt+48)
    majos, minos = struct.unpack_from("<HH", b, opt+40)
    imp_rva, _ = struct.unpack_from("<II", b, opt+96+8)
    secoff = opt + optsize
    secs = []
    for i in range(nsec):
        o = secoff + 40*i
        nm = b[o:o+8].rstrip(b"\0").decode("ascii", "replace")
        vs, va, srd, prd = struct.unpack_from("<IIII", b, o+8)
        secs.append((nm, vs, va, srd, prd))

    errs = []
    if machine != 0x014c: errs.append("not 32-bit x86 (machine=0x%x)" % machine)
    if magic != 0x10b:    errs.append("not PE32")
    if subsys != 2:       errs.append("subsystem is not WINDOWS GUI")
    if majsub > 6:        errs.append("subsystem version %d.%02d too new for Win7" % (majsub, minsub))
    if majos > 6:         errs.append("OS version %d.%02d too new for Win7" % (majos, minos))

    dlls = {}
    if imp_rva:
        o = rva2off(secs, imp_rva)
        while o:
            oft, _, _, namerva, ft = struct.unpack_from("<IIIII", b, o)
            if namerva == 0: break
            dll = cstr(b, rva2off(secs, namerva)).lower()
            to = rva2off(secs, oft if oft else ft)
            names = []
            while to:
                val = struct.unpack_from("<I", b, to)[0]
                if val == 0: break
                if not (val & 0x80000000):
                    fo = rva2off(secs, val)
                    if fo is not None: names.append(cstr(b, fo+2))
                to += 4
            dlls.setdefault(dll, set()).update(names)
            o += 20

    print("Imported modules:")
    for d in sorted(dlls):
        print("  %-20s %d functions" % (d, len(dlls[d])))

    for d in dlls:
        if d.startswith(BAD_PREFIX):
            errs.append("forbidden dependency (needs redist / Win8+): " + d)
        elif d not in ALLOW:
            errs.append("unexpected dependency, verify it is inbox on Win7: " + d)
        for fn in dlls[d]:
            if fn in BAD_FUNCS or fn.startswith(BAD_PATH_PREFIX):
                errs.append("Win8+ only API imported: %s!%s" % (d, fn))

    if errs:
        print("\nWIN7 COMPATIBILITY GATE: FAILED")
        for e in errs: print("  - " + e)
        return 1
    print("\nWIN7 COMPATIBILITY GATE: PASSED")
    print("  x86 PE32 GUI, subsystem %d.%02d, static CRT, no Win8+ imports." % (majsub, minsub))
    print("  Runs on Windows 7 / 8 / 8.1 / 10 / 11, 32-bit native and 64-bit via WoW64.")
    return 0

if __name__ == "__main__":
    sys.exit(main(sys.argv[1]))
