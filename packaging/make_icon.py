"""Generate a crisp multi-resolution AttainmentPro.ico app icon using only Python stdlib."""
import math
import struct
import zlib
from pathlib import Path


def _make_png(size):
    pixels = bytearray()
    cx, cy = size * 0.5, size * 0.5
    radius = size * 0.22

    for y in range(size):
        pixels.append(0)  # filter type 0
        for x in range(size):
            # Rounded square mask
            dx = max(0.0, abs(x + 0.5 - cx) - (cx - radius))
            dy = max(0.0, abs(y + 0.5 - cy) - (cy - radius))
            dist = math.hypot(dx, dy)
            if dist > radius:
                pixels.extend((0, 0, 0, 0))
                continue

            # Blue gradient (#2563EB -> #1E3A8A)
            t = (x + y) / (2.0 * size)
            r = int(37 * (1 - t) + 30 * t)
            g = int(99 * (1 - t) + 58 * t)
            b = int(235 * (1 - t) + 138 * t)
            a = 255 if dist <= radius - 1.0 else int(max(0.0, min(1.0, radius - dist)) * 255)

            # White rising chart bars + graduation diamond accent inside
            nx = (x + 0.5) / size
            ny = (y + 0.5) / size
            in_bar1 = (0.24 <= nx <= 0.36) and (0.55 <= ny <= 0.78)
            in_bar2 = (0.44 <= nx <= 0.56) and (0.42 <= ny <= 0.78)
            in_bar3 = (0.64 <= nx <= 0.76) and (0.26 <= ny <= 0.78)
            # Small diamond cap top-left
            in_cap = (abs(nx - 0.35) / 0.16 + abs(ny - 0.31) / 0.09) <= 1.0
            if in_bar1 or in_bar2 or in_bar3 or in_cap:
                r, g, b = (255, 255, 255) if not in_cap else (147, 197, 253)

            pixels.extend((r, g, b, a))

    def _chunk(tag, data):
        return struct.pack('>I', len(data)) + tag + data + struct.pack('>I', zlib.crc32(tag + data) & 0xFFFFFFFF)

    ihdr = struct.pack('>IIBBBBB', size, size, 8, 6, 0, 0, 0)
    idat = zlib.compress(bytes(pixels), level=9)
    return b'\x89PNG\r\n\x1a\n' + _chunk(b'IHDR', ihdr) + _chunk(b'IDAT', idat) + _chunk(b'IEND', b'')


def build_ico(out_path):
    sizes = [16, 32, 48, 64, 128, 256]
    images = [_make_png(s) for s in sizes]
    header = struct.pack('<HHH', 0, 1, len(sizes))
    offset = 6 + 16 * len(sizes)
    entries = []
    for s, img in zip(sizes, images):
        dim = 0 if s == 256 else s
        entries.append(struct.pack('<BBBBHHII', dim, dim, 0, 0, 1, 32, len(img), offset))
        offset += len(img)
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_bytes(header + b''.join(entries) + b''.join(images))
    print(f'Generated icon: {out} ({out.stat().st_size} bytes)')


if __name__ == '__main__':
    build_ico(Path(__file__).parent / 'attainmentpro.ico')
