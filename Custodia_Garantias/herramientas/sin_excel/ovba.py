"""Utilidades MS-OVBA: compresión/descompresión de código VBA (sección 2.4.1 de [MS-OVBA])."""


def _copy_help(diff):
    bit_count = max((diff - 1).bit_length(), 4)
    length_mask = 0xFFFF >> bit_count
    offset_mask = (~length_mask) & 0xFFFF
    max_len = (0xFFFF >> bit_count) + 3
    return bit_count, length_mask, offset_mask, max_len


def decompress(data: bytes) -> bytes:
    assert data[0] == 1, "firma de contenedor inválida"
    pos, out = 1, bytearray()
    while pos < len(data):
        header = int.from_bytes(data[pos:pos + 2], "little")
        size = (header & 0x0FFF) + 3
        assert (header >> 12) & 7 == 3, "firma de chunk inválida"
        compressed = bool(header & 0x8000)
        end = min(pos + size, len(data))
        pos += 2
        chunk_start = len(out)
        if not compressed:
            out += data[pos:pos + 4096]
            pos = end
            continue
        while pos < end:
            flags = data[pos]
            pos += 1
            for bit in range(8):
                if pos >= end:
                    break
                if not (flags >> bit) & 1:
                    out.append(data[pos])
                    pos += 1
                else:
                    token = int.from_bytes(data[pos:pos + 2], "little")
                    pos += 2
                    bit_count, lmask, omask, _ = _copy_help(len(out) - chunk_start)
                    length = (token & lmask) + 3
                    offset = ((token & omask) >> (16 - bit_count)) + 1
                    for _ in range(length):
                        out.append(out[-offset])
        pos = end
    return bytes(out)


def _compress_chunk(chunk: bytes) -> bytes:
    """Comprime un chunk de hasta 4096 bytes (devuelve solo los tokens, sin cabecera)."""
    n = len(chunk)
    index = {}
    out = bytearray()
    i = 0
    while i < n:
        flags, grupo = 0, bytearray()
        for bit in range(8):
            if i >= n:
                break
            best_len, best_off = 0, 0
            if i >= 1:
                bit_count, lmask, omask, max_len = _copy_help(i)
                key = chunk[i:i + 3]
                if len(key) == 3:
                    for j in reversed(index.get(key, [])[-48:]):
                        l = 0
                        lim = min(max_len, n - i)
                        while l < lim and chunk[j + l] == chunk[i + l]:
                            l += 1
                        if l > best_len:
                            best_len, best_off = l, i - j
                            if l == lim:
                                break
            if best_len >= 3:
                token = ((best_off - 1) << (16 - bit_count)) | (best_len - 3)
                grupo += token.to_bytes(2, "little")
                flags |= 1 << bit
                step = best_len
            else:
                grupo.append(chunk[i])
                step = 1
            for k in range(i, min(i + step, n - 2)):
                index.setdefault(chunk[k:k + 3], []).append(k)
            i += step
        out.append(flags)
        out += grupo
    return bytes(out)


def compress(data: bytes) -> bytes:
    out = bytearray([1])
    for start in range(0, len(data), 4096):
        chunk = data[start:start + 4096]
        comp = _compress_chunk(chunk)
        if len(comp) + 2 > 4098 and len(chunk) == 4096:      # no cabe comprimido: chunk sin comprimir
            out += (0x3000 | 4095).to_bytes(2, "little") + chunk
        else:
            out += ((0xB000 | (len(comp) + 2 - 3))).to_bytes(2, "little") + comp
    return bytes(out)


if __name__ == "__main__":
    import os
    import random
    rnd = random.Random(1)
    for muestra in (b"", b"a", b"abcabcabcabcabc" * 400, bytes(rnd.getrandbits(8) for _ in range(9000)),
                    open(__file__, "rb").read() * 3):
        assert decompress(compress(muestra)) == muestra, len(muestra)
    print("compress/decompress: ida y vuelta OK")
