"""MS-OVBA compression (MS-OVBA 2.4.1.3), written from the spec.

The ms_ovba_compression package corrupts some inputs, so ms_ovba is patched to use this.
"""
import struct


def _copy_token_help(difference: int):
    bit_count = 4
    while (1 << bit_count) < difference:
        bit_count += 1
    length_mask = 0xFFFF >> bit_count
    offset_mask = (~length_mask) & 0xFFFF
    maximum_length = length_mask + 3
    return length_mask, offset_mask, bit_count, maximum_length


def _compress_chunk(data: bytes, start: int, end: int) -> bytes:
    out = bytearray()
    current = start
    while current < end:
        flag_index = len(out)
        out.append(0)
        flags = 0
        for bit in range(8):
            if current >= end:
                break
            difference = current - start
            best_len, best_off = 0, 0
            if difference > 0:
                _, _, bit_count, max_len = _copy_token_help(difference)
                limit = min(max_len, end - current)
                cand = current - 1
                while cand >= start:
                    length = 0
                    while length < limit and data[cand + length] == data[current + length]:
                        length += 1
                    if length > best_len:
                        best_len, best_off = length, current - cand
                        if length == limit:
                            break
                    cand -= 1
            if best_len >= 3:
                _, _, bit_count, _ = _copy_token_help(difference)
                token = ((best_off - 1) << (16 - bit_count)) | (best_len - 3)
                out += struct.pack('<H', token)
                flags |= 1 << bit
                current += best_len
            else:
                out.append(data[current])
                current += 1
        out[flag_index] = flags
    return bytes(out)


def compress(data: bytes) -> bytes:
    data = bytes(data)
    out = bytearray(b'\x01')
    if not data:
        return bytes(out)
    pos = 0
    while pos < len(data):
        end = min(pos + 4096, len(data))
        body = _compress_chunk(data, pos, end)
        if len(body) > 4096:
            raw = data[pos:end].ljust(4096, b'\x00')
            header = 0x3000 | (4096 + 2 - 3)
            out += struct.pack('<H', header) + raw
        else:
            header = 0x8000 | 0x3000 | (len(body) + 2 - 3)
            out += struct.pack('<H', header) + body
        pos = end
    return bytes(out)


def patch_ms_ovba():
    from ms_ovba_compression.ms_ovba import MsOvba
    MsOvba.compress = lambda self, data: compress(data)
