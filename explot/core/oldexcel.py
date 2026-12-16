"""Old Excel files (BIFF2-4, Excel 2.x-4.0) that pandas and xlrd do not open.

Some instruments still write this format, e.g. Analytik Jena qPCRsoft (qTOWER) and Berthold MikroWin:
a plain stream of records with no OLE container.  xlrd rejects the qPCRsoft files ("Can't determine
file's BIFF version": their BOF record gives version 1), so the few records that hold cell values
are read here directly.  Formatting, formulas' text and further sheets are ignored.
"""

import struct

BOF = (0x0009, 0x0209, 0x0409, 0x0809)
EOF = 0x000A


def is_biff(head):
    """True for the start of a bare BIFF2-5 stream (not OLE, not zip)."""
    return len(head) >= 4 and struct.unpack("<H", head[:2])[0] in BOF


def _rk(v):
    """An RK number: 30 bits of an integer or of a double's high bits, maybe divided by 100."""
    if v & 2:
        x = float(v >> 2) if not v & 0x80000000 else float((v >> 2) - (1 << 30))
    else:
        x = struct.unpack("<d", struct.pack("<Q", (v & 0xFFFFFFFC) << 32))[0]
    return x / 100 if v & 1 else x


def cells(data, encoding="cp1252"):
    """{(row, col): value} of the first sheet of a BIFF2-4 stream: numbers as float, text as str."""
    out, i, n = {}, 0, len(data)
    while i + 4 <= n:
        rt, ln = struct.unpack("<HH", data[i:i + 4])
        d = data[i + 4:i + 4 + ln]
        i += 4 + ln
        try:
            if rt == EOF:
                break
            if rt == 0x0004 and ln >= 8:                       # LABEL (BIFF2): row, col, 3 attr bytes, len
                r, c = struct.unpack("<HH", d[:4])
                out[(r, c)] = d[8:8 + d[7]].decode(encoding, errors="replace")
            elif rt == 0x0003 and ln >= 15:                    # NUMBER (BIFF2)
                r, c = struct.unpack("<HH", d[:4])
                out[(r, c)] = struct.unpack("<d", d[7:15])[0]
            elif rt == 0x0002 and ln >= 9:                     # INTEGER (BIFF2)
                r, c = struct.unpack("<HH", d[:4])
                out[(r, c)] = float(struct.unpack("<H", d[7:9])[0])
            elif rt == 0x0006 and ln >= 15:                    # FORMULA (BIFF2): its cached number
                r, c = struct.unpack("<HH", d[:4])
                out[(r, c)] = struct.unpack("<d", d[7:15])[0]
            elif rt == 0x0204 and ln >= 8:                     # LABEL (BIFF3-5): row, col, xf, 16-bit len
                r, c, _xf, k = struct.unpack("<HHHH", d[:8])
                out[(r, c)] = d[8:8 + k].decode(encoding, errors="replace")
            elif rt == 0x0203 and ln >= 14:                    # NUMBER (BIFF3-5)
                r, c = struct.unpack("<HH", d[:4])
                out[(r, c)] = struct.unpack("<d", d[6:14])[0]
            elif rt == 0x027E and ln >= 10:                    # RK
                r, c = struct.unpack("<HH", d[:4])
                out[(r, c)] = _rk(struct.unpack("<I", d[6:10])[0])
            elif rt == 0x00BD and ln >= 6:                     # MULRK: several RK cells in one row
                r, c0 = struct.unpack("<HH", d[:4])
                for k in range((ln - 6) // 6):
                    out[(r, c0 + k)] = _rk(struct.unpack("<I", d[4 + 6 * k + 2:4 + 6 * k + 6])[0])
        except (struct.error, IndexError):
            continue
    return out


def rows(data, encoding="cp1252"):
    """The first sheet as a list of rows (None for empty cells)."""
    found = cells(data, encoding)
    if not found:
        return []
    n_r = max(r for r, _ in found) + 1
    n_c = max(c for _, c in found) + 1
    out = [[None] * n_c for _ in range(n_r)]
    for (r, c), v in found.items():
        out[r][c] = None if v == "" else v
    return out


def read(path, encoding="cp1252"):
    """[(sheet name, rows)] of an old Excel file: one sheet."""
    import os
    with open(path, "rb") as f:
        data = f.read()
    return [(os.path.splitext(os.path.basename(path))[0], rows(data, encoding))]


# ------------------------------------------------------------------------------------------ writing
def write(path, table, encoding="cp1252"):
    """A BIFF2 file of ``table`` (rows of str / float / None), as qPCRsoft writes them: for example
    files and tests."""
    out = [struct.pack("<HHHH", 0x0009, 4, 2, 0x10)]
    for r, row in enumerate(table):
        for c, v in enumerate(row):
            if v is None or v == "":
                continue
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                out.append(struct.pack("<HHHH3sd", 0x0003, 15, r, c, b"\0\0\0", float(v)))
            else:
                b = str(v).encode(encoding, errors="replace")[:255]
                out.append(struct.pack("<HHHH3sB", 0x0004, 8 + len(b), r, c, b"\0\0\0", len(b)) + b)
    out.append(struct.pack("<HH", EOF, 0))
    with open(path, "wb") as f:
        f.write(b"".join(out))
