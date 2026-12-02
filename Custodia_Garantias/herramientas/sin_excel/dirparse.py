"""Lector de registros del flujo VBA/dir (MS-OVBA 2.3.4.2) para inspección y validación."""
import struct

def parse(d):
    p = 0
    out = []
    def u16():
        nonlocal p; v = struct.unpack_from('<H', d, p)[0]; p += 2; return v
    def u32():
        nonlocal p; v = struct.unpack_from('<I', d, p)[0]; p += 4; return v
    def raw(n):
        nonlocal p; v = d[p:p+n]; p += n; return v
    def rec(name, **kw): out.append((p, name, kw))
    # --- información del proyecto
    def sized(idexp, name):
        i = u16(); assert i == idexp, (hex(i), name, p)
        n = u32(); v = raw(n); return v
    start = p
    assert u16() == 1; assert u32() == 4; out.append((start, 'SYSKIND', {'v': u32()}))
    if struct.unpack_from('<H', d, p)[0] == 0x4A:
        u16(); u32(); out.append((p, 'COMPATVERSION', {'v': u32()}))
    assert u16() == 2; u32(); out.append((p, 'LCID', {'v': u32()}))
    assert u16() == 0x14; u32(); out.append((p, 'LCIDINVOKE', {'v': u32()}))
    assert u16() == 3; u32(); out.append((p, 'CODEPAGE', {'v': u16()}))
    out.append((p, 'NAME', {'v': sized(4, 'name')}))
    out.append((p, 'DOCSTRING', {'a': sized(5, 'doc'), 'b': sized(0x40, 'docu')}))
    out.append((p, 'HELPFILE', {'a': sized(6, 'help'), 'b': sized(0x3D, 'help2')}))
    assert u16() == 7; u32(); out.append((p, 'HELPCONTEXT', {'v': u32()}))
    assert u16() == 8; u32(); out.append((p, 'LIBFLAGS', {'v': u32()}))
    assert u16() == 9; assert u32() == 4; out.append((p, 'VERSION', {'major': u32(), 'minor': u16()}))
    out.append((p, 'CONSTANTS', {'a': sized(0x0C, 'const'), 'b': sized(0x3C, 'constu')}))
    # --- referencias
    inicio_refs = p
    while struct.unpack_from('<H', d, p)[0] != 0x0F:
        i = struct.unpack_from('<H', d, p)[0]
        if i == 0x16:
            a = sized(0x16, 'refname'); b = sized(0x3E, 'refnameu'); out.append((p, 'REFNAME', {'a': a}))
        elif i == 0x0D:
            u16(); sz = u32(); body = raw(sz)
            out.append((p, 'REF_REGISTERED', {'libid': body[4:4+struct.unpack_from('<I', body, 0)[0]]}))
        elif i == 0x0E:
            u16(); sz = u32(); body = raw(sz); out.append((p, 'REF_PROJECT', {'size': sz}))
        elif i == 0x33:
            u16(); sz = u32(); body = raw(sz); out.append((p, 'REF_ORIGINAL', {'size': sz}))
        elif i == 0x2F:
            u16(); sz = u32(); body = raw(sz); out.append((p, 'REF_CONTROL', {'size': sz}))
        else:
            raise AssertionError(('registro desconocido', hex(i), p))
    fin_refs = p
    # --- módulos
    assert u16() == 0x0F; assert u32() == 2; n = u16(); out.append((p, 'MODULES', {'count': n}))
    assert u16() == 0x13; assert u32() == 2; out.append((p, 'COOKIE', {'v': u16()}))
    for _ in range(n):
        m = {}
        m['name'] = sized(0x19, 'modname')
        m['nameu'] = sized(0x47, 'modnameu')
        m['stream'] = sized(0x1A, 'streamname'); m['streamu'] = sized(0x32, 'streamnameu')
        m['doc'] = sized(0x1C, 'moddoc'); m['docu'] = sized(0x48, 'moddocu')
        assert u16() == 0x31; assert u32() == 4; m['textoffset'] = u32()
        assert u16() == 0x1E; assert u32() == 4; m['helpctx'] = u32()
        assert u16() == 0x2C; assert u32() == 2; m['cookie'] = u16()
        t = u16(); assert t in (0x21, 0x22), hex(t); assert u32() == 0; m['type'] = t
        while struct.unpack_from('<H', d, p)[0] in (0x25, 0x28):
            e = u16(); assert u32() == 0; m.setdefault('flags', []).append(e)
        assert u16() == 0x2B; assert u32() == 0
        out.append((p, 'MODULE', m))
    assert u16() == 0x10; assert u32() == 0
    assert p == len(d), (p, len(d))
    return out, inicio_refs, fin_refs

if __name__ == '__main__':
    import sys; sys.path.insert(0, '.'); sys.path.insert(0, '../pipt/lib')
    import olefile, ovba
    o = olefile.OleFileIO(sys.argv[1])
    d = ovba.decompress(o.openstream('VBA/dir').read())
    regs, a, b = parse(d)
    for pos, name, kw in regs:
        print(f'{pos:5d} {name:14s}', {k: (v if not isinstance(v, bytes) else v[:90]) for k, v in kw.items()})
    print('referencias ocupan bytes', a, 'a', b)
