"""MS-OVBA 2.4.1 compression (the inverse of oletools' decompress_stream)."""
import math

def _compress_chunk(chunk: bytes) -> bytes:
    out = bytearray()
    pos = 0
    n = len(chunk)
    index = {}
    while pos < n:
        flag_idx = len(out)
        out.append(0)
        flags = 0
        for bit in range(8):
            if pos >= n:
                break
            # CopyToken help
            diff = pos
            if diff == 0:
                bitcount = 4
            else:
                bitcount = max(math.ceil(math.log2(diff)), 4) if diff > 1 else 4
            lenmask = 0xFFFF >> bitcount
            maxlen = lenmask + 3
            best_len, best_off = 0, 0
            if pos + 3 <= n:
                key = chunk[pos:pos + 3]
                lim = max(0, pos - (1 << bitcount))
                for cand in reversed(index.get(key, ())):
                    if cand < lim:
                        break
                    l = 3
                    while pos + l < n and l < maxlen and chunk[cand + l] == chunk[pos + l]:
                        l += 1
                    if l > best_len:
                        best_len, best_off = l, pos - cand
                        if l == maxlen:
                            break
            if best_len >= 3:
                token = ((best_off - 1) << (16 - bitcount)) | (best_len - 3)
                out += token.to_bytes(2, 'little')
                flags |= (1 << bit)
                step = best_len
            else:
                out.append(chunk[pos])
                step = 1
            for p in range(pos, pos + step):
                if p + 3 <= n:
                    index.setdefault(chunk[p:p + 3], []).append(p)
            pos += step
        out[flag_idx] = flags
    return bytes(out)

def compress(data: bytes) -> bytes:
    out = bytearray(b'\x01')
    for i in range(0, max(len(data), 1), 4096):
        chunk = data[i:i + 4096]
        comp = _compress_chunk(chunk)
        if len(comp) > 4096:
            raise ValueError('chunk does not compress; raw chunks not supported')
        header = 0x8000 | 0x3000 | (len(comp) + 2 - 3)
        out += header.to_bytes(2, 'little') + comp
    return bytes(out)
