"""Draws the Blood Sheet app icon (our own design: a white grid sheet and a red drop
on a deep red tile) and writes a 1024x1024 PNG with only the standard library.

Usage: python3 scripts/make_icon.py out.png
"""
import math
import struct
import sys
import zlib

N = 1024
SS = 2  # samples per axis per pixel


def rounded(x, y, x0, y0, x1, y1, r):
    if x < x0 or x > x1 or y < y0 or y > y1:
        return False
    cx = min(max(x, x0 + r), x1 - r)
    cy = min(max(y, y0 + r), y1 - r)
    return (x - cx) ** 2 + (y - cy) ** 2 <= r * r


def sample(x, y):
    """RGBA of the point (x, y) in 0..1 coordinates, or None outside the tile."""
    if not rounded(x, y, 0.06, 0.06, 0.94, 0.94, 0.2):
        return None
    t = (y - 0.06) / 0.88
    bg = (int(196 - 80 * t), int(28 - 14 * t), int(52 - 22 * t))
    col = bg
    # Sheet with a soft shadow.
    if rounded(x, y, 0.215, 0.215, 0.795, 0.815, 0.045) and not rounded(x, y, 0.2, 0.19, 0.78, 0.79, 0.045):
        col = tuple(int(c * 0.72) for c in bg)
    if rounded(x, y, 0.2, 0.19, 0.78, 0.79, 0.045):
        col = (255, 255, 255)
        if y < 0.3:
            col = (251, 226, 230)
        if x < 0.3 and y >= 0.3:
            col = (246, 240, 241)
        lines_x = [0.3, 0.46, 0.62]
        lines_y = [0.3, 0.42, 0.54, 0.66]
        w = 0.006
        if any(abs(x - lx) < w for lx in lines_x) or any(abs(y - ly) < w for ly in lines_y):
            col = (214, 200, 204)
    # The drop, with a white rim, over the sheet's lower right corner.
    cx, cy, r, tip = 0.69, 0.71, 0.13, 0.39
    if inside_drop(x, y, cx, cy, r + 0.022, tip - 0.035):
        col = (255, 255, 255)
    if inside_drop(x, y, cx, cy, r, tip):
        shade = max(0.0, min(1.0, (y - tip) / (cy + r - tip)))
        col = (int(232 - 60 * shade), int(36 - 18 * shade), int(64 - 30 * shade))
        if (x - (cx - 0.05)) ** 2 + (y - (cy - 0.04)) ** 2 <= 0.028 ** 2:
            col = (255, 170, 182)
    return col


def inside_drop(x, y, cx, cy, r, tip):
    if (x - cx) ** 2 + (y - cy) ** 2 <= r * r:
        return True
    if y < tip or y > cy:
        return False
    # Tangent lines from the tip to the circle bound the pointed part.
    d = cy - tip
    half = math.asin(min(1.0, r / d))
    ang = abs(math.atan2(x - cx, y - tip))
    reach = d * d - r * r
    return ang <= half and (x - cx) ** 2 + (y - tip) ** 2 <= reach


def main(path):
    rows = []
    for py in range(N):
        row = bytearray([0])
        for px in range(N):
            acc = [0, 0, 0, 0]
            for sy in range(SS):
                for sx in range(SS):
                    c = sample((px + (sx + 0.5) / SS) / N, (py + (sy + 0.5) / SS) / N)
                    if c is not None:
                        acc[0] += c[0]; acc[1] += c[1]; acc[2] += c[2]; acc[3] += 255
            k = SS * SS
            a = acc[3] // k
            if a:
                n = acc[3] // 255
                row += bytes([acc[0] // n, acc[1] // n, acc[2] // n, a])
            else:
                row += b"\0\0\0\0"
        rows.append(bytes(row))
    raw = b"".join(rows)

    def chunk(tag, data):
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF)

    png = b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", N, N, 8, 6, 0, 0, 0))
    png += chunk(b"IDAT", zlib.compress(raw, 9)) + chunk(b"IEND", b"")
    open(path, "wb").write(png)


if __name__ == "__main__":
    main(sys.argv[1])
