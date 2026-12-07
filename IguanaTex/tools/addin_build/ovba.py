"""MS-OVBA helpers: compression and the dir stream."""
import struct

def decompress(data):
    assert data[0] == 1, "bad signature"
    out = bytearray(); pos = 1
    while pos < len(data):
        header = struct.unpack_from('<H', data, pos)[0]; pos += 2
        size = (header & 0x0FFF) + 3
        compressed = header & 0x8000
        end = min(pos + size - 2, len(data))
        chunk_start = len(out)
        if not compressed:
            out += data[pos:pos + 4096]; pos += 4096; continue
        while pos < end:
            flags = data[pos]; pos += 1
            for bit in range(8):
                if pos >= end: break
                if not (flags >> bit) & 1:
                    out.append(data[pos]); pos += 1
                else:
                    token = struct.unpack_from('<H', data, pos)[0]; pos += 2
                    d = len(out) - chunk_start
                    bc = max((d - 1).bit_length(), 4)
                    length_mask = 0xFFFF >> bc
                    offset = (token >> (16 - bc)) + 1
                    length = (token & length_mask) + 3
                    for _ in range(length):
                        out.append(out[-offset])
    return bytes(out)

def compress(data):
    out = bytearray(b'\x01')
    for cstart in range(0, len(data), 4096) if data else [0]:
        chunk = data[cstart:cstart + 4096]
        body = bytearray(); i = 0
        while i < len(chunk):
            flag_pos = len(body); body.append(0); flags = 0
            for bit in range(8):
                if i >= len(chunk): break
                bc = max((i - 1).bit_length(), 4) if i > 0 else 4
                max_len = (0xFFFF >> bc) + 3
                max_off = 1 << bc
                best_len, best_off = 0, 0
                for off in range(1, min(i, max_off) + 1):
                    l = 0
                    while l < max_len and i + l < len(chunk) and chunk[i + l - off] == chunk[i + l]:
                        l += 1
                    if l > best_len:
                        best_len, best_off = l, off
                if best_len >= 3:
                    token = ((best_off - 1) << (16 - bc)) | (best_len - 3)
                    body += struct.pack('<H', token); flags |= 1 << bit; i += best_len
                else:
                    body.append(chunk[i]); i += 1
            body[flag_pos] = flags
        if len(body) + 2 <= 4098 and len(chunk) > 0:
            out += struct.pack('<H', 0xB000 | (len(body) + 2 - 3)) + body
        else:  # raw chunk (must be padded to 4096)
            out += struct.pack('<H', 0x3FFF) + chunk.ljust(4096, b'\x00')
    return bytes(out)

def parse_dir(d):
    """Return list of (id, payload) records, handling the odd-sized ones."""
    recs = []; pos = 0
    while pos < len(d):
        rid, size = struct.unpack_from('<HI', d, pos)
        if rid == 0x0009:  # PROJECTVERSION: size field is 4 but payload is 6
            size = 6
        payload = d[pos + 6:pos + 6 + size]
        recs.append((rid, payload)); pos += 6 + size
    return recs

def build_dir(recs):
    out = bytearray()
    for rid, payload in recs:
        size = 4 if rid == 0x0009 else len(payload)
        out += struct.pack('<HI', rid, size) + payload
    return bytes(out)
