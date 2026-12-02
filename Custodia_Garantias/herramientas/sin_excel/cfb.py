"""Escritor mínimo de archivos OLE/CFB (versión 3, sectores de 512 bytes) para vbaProject.bin.
tree: dict nombre -> bytes (flujo) | dict (almacén). Devuelve bytes del archivo.
"""
import struct

ENDOFCHAIN, FREESECT, FATSECT, NOSTREAM = 0xFFFFFFFE, 0xFFFFFFFF, 0xFFFFFFFD, 0xFFFFFFFF
SECT, MINI, CUTOFF = 512, 64, 4096


def build(tree, root_clsid=b"\x00" * 16):
    entries = []

    def add(name, typ, data=None):
        entries.append(dict(name=name, type=typ, data=data, left=NOSTREAM, right=NOSTREAM, child=NOSTREAM,
                            start=ENDOFCHAIN, size=0, clsid=b"\x00" * 16))
        return len(entries) - 1

    def bst(ids):
        if not ids:
            return NOSTREAM
        mid = len(ids) // 2
        r = ids[mid]
        entries[r]["left"] = bst(ids[:mid])
        entries[r]["right"] = bst(ids[mid + 1:])
        return r

    def walk(parent, d):
        ids = []
        for name, v in d.items():
            if isinstance(v, dict):
                i = add(name, 1)
                walk(i, v)
            else:
                i = add(name, 2, bytes(v))
            ids.append(i)
        ids.sort(key=lambda i: (len(entries[i]["name"]), entries[i]["name"].upper()))
        entries[parent]["child"] = bst(ids)

    root = add("Root Entry", 5)
    entries[root]["clsid"] = root_clsid
    walk(root, tree)

    # --- mini stream y flujos grandes
    mini_buf, mini_fat = bytearray(), []
    grandes = []
    for e in entries:
        if e["type"] != 2:
            continue
        n = len(e["data"])
        e["size"] = n
        if n == 0:
            e["start"] = ENDOFCHAIN
        elif n < CUTOFF:
            first = len(mini_buf) // MINI
            k = -(-n // MINI)
            e["start"] = first
            mini_buf += e["data"] + b"\x00" * (k * MINI - n)
            mini_fat += list(range(first + 1, first + k)) + [ENDOFCHAIN]
        else:
            grandes.append(e)

    n_dir = -(-len(entries) // 4)
    n_minifat = -(-len(mini_fat) // 128) if mini_fat else 0
    n_minicont = -(-len(mini_buf) // SECT) if mini_buf else 0
    sizes_grandes = [-(-len(e["data"]) // SECT) for e in grandes]
    no_fat = n_dir + n_minifat + n_minicont + sum(sizes_grandes)
    n_fat = 1
    while n_fat * 128 < no_fat + n_fat:
        n_fat += 1
    assert n_fat <= 109, "archivo demasiado grande para este escritor"

    fat = [FREESECT] * (n_fat * 128)
    cur = 0

    def chain(count):
        nonlocal cur
        first = cur
        for i in range(count):
            fat[cur] = cur + 1 if i < count - 1 else ENDOFCHAIN
            cur += 1
        return first

    first_dir = chain(n_dir)
    first_minifat = chain(n_minifat) if n_minifat else ENDOFCHAIN
    first_minicont = chain(n_minicont) if n_minicont else ENDOFCHAIN
    for e, k in zip(grandes, sizes_grandes):
        e["start"] = chain(k)
    fat_sectors = []
    for _ in range(n_fat):
        fat[cur] = FATSECT
        fat_sectors.append(cur)
        cur += 1
    total = cur

    entries[root]["start"] = first_minicont
    entries[root]["size"] = len(mini_buf)

    # --- armar sectores
    sectores = [b""] * total

    def poner(first, data):
        s = first
        for off in range(0, len(data), SECT):
            sectores[s] = data[off:off + SECT].ljust(SECT, b"\x00")
            s += 1

    dir_bytes = bytearray()
    for e in entries:
        nm = e["name"].encode("utf-16-le")
        assert len(nm) <= 62
        dir_bytes += nm.ljust(64, b"\x00")
        dir_bytes += struct.pack("<HBB", len(nm) + 2, e["type"], 1)
        dir_bytes += struct.pack("<III", e["left"], e["right"], e["child"])
        dir_bytes += e["clsid"] + struct.pack("<I", 0) + struct.pack("<QQ", 0, 0)
        dir_bytes += struct.pack("<IQ", e["start"], e["size"])
    while len(dir_bytes) < n_dir * SECT:
        dir_bytes += b"\x00" * 64 + struct.pack("<HBB", 0, 0, 0) + struct.pack("<III", NOSTREAM, NOSTREAM, NOSTREAM) + b"\x00" * 48
    poner(first_dir, bytes(dir_bytes))
    if n_minifat:
        mf = struct.pack("<%dI" % (n_minifat * 128), *(mini_fat + [FREESECT] * (n_minifat * 128 - len(mini_fat))))
        poner(first_minifat, mf)
    if n_minicont:
        poner(first_minicont, bytes(mini_buf))
    for e in grandes:
        poner(e["start"], e["data"])
    ff = struct.pack("<%dI" % len(fat), *fat)
    for i, s in enumerate(fat_sectors):
        sectores[s] = ff[i * SECT:(i + 1) * SECT]

    difat = fat_sectors + [FREESECT] * (109 - len(fat_sectors))
    header = (b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1" + b"\x00" * 16 +
              struct.pack("<HHHHH", 0x003E, 3, 0xFFFE, 9, 6) + b"\x00" * 6 +
              struct.pack("<IIIIIIIII", 0, n_fat, first_dir, 0, CUTOFF, first_minifat, n_minifat, ENDOFCHAIN, 0) +
              struct.pack("<109I", *difat))
    assert len(header) == 512
    return header + b"".join(sectores)


if __name__ == "__main__":
    import io
    import sys
    sys.path.insert(0, "../pipt/lib")
    import olefile
    chico, grande = b"hola" * 10, bytes(range(256)) * 40
    t = {"PROJECT": chico, "VBA": {"dir": grande, "_VBA_PROJECT": b"\xcc\x61\xff\xff\x00\x00\x00", "Mod1": chico * 50}, "PROJECTwm": b"x"}
    data = build(t)
    o = olefile.OleFileIO(io.BytesIO(data))
    assert o.openstream("PROJECT").read() == chico
    assert o.openstream("VBA/dir").read() == grande
    assert o.openstream("VBA/Mod1").read() == chico * 50
    assert o.openstream("VBA/_VBA_PROJECT").read() == b"\xcc\x61\xff\xff\x00\x00\x00"
    assert o.openstream("PROJECTwm").read() == b"x"
    print("CFB ida y vuelta OK:", len(data), "bytes;", sorted("/".join(e) for e in o.listdir()))
