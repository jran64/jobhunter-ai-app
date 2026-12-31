import os
import re
import struct
import zlib

APP_FILE = "26dec_1150.py"
PATCH_IMPORT = (
    "from pwa_twa_patch import (\n"
    "    PWA_HEAD_SNIPPET,\n"
    "    register_flask_pwa_routes,\n"
    "    try_handle_pwa_http_handler,\n"
    ")\n"
)

def make_png(path: str, size: int, rgb=(15, 23, 42)):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    r, g, b = rgb
    raw = bytearray()
    for _ in range(size):
        raw.append(0)
        for _ in range(size):
            raw.extend((r, g, b, 255))
    def chunk(tag: bytes, data: bytes) -> bytes:
        crc = zlib.crc32(tag + data) & 0xFFFFFFFF
        return struct.pack("!I", len(data)) + tag + data + struct.pack("!I", crc)
    ihdr = struct.pack("!IIBBBBB", size, size, 8, 6, 0, 0, 0)
    idat = zlib.compress(bytes(raw), level=9)
    png = b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", ihdr) + chunk(b"IDAT", idat) + chunk(b"IEND", b"")
    with open(path, "wb") as f:
        f.write(png)

def main():
    if not os.path.exists("static/icon-192.png"):
        make_png("static/icon-192.png", 192)
    if not os.path.exists("static/icon-512.png"):
        make_png("static/icon-512.png", 512)

    with open(APP_FILE, "r", encoding="utf-8") as f:
        src = f.read()

    if "from pwa_twa_patch import" not in src:
        lines = src.splitlines(keepends=True)
        insert_at = 0
        for i, line in enumerate(lines):
            if line.startswith(("import ", "from ")):
                insert_at = i + 1
        lines.insert(insert_at, "\n" + PATCH_IMPORT)
        src = "".join(lines)

    # Wire Flask app if present
    if "register_flask_pwa_routes(" not in src and re.search(r"^\s*app\s*=\s*Flask\(", src, re.M):
        src = re.sub(
            r"(^\s*app\s*=\s*Flask\([^\n]*\)\s*$)",
            r"\1\nregister_flask_pwa_routes(app)",
            src,
            count=1,
            flags=re.M,
        )

    # Wire stdlib BaseHTTPRequestHandler do_GET if present
    if "try_handle_pwa_http_handler(" not in src and "def do_GET(self" in src:
        src = re.sub(
            r"(def do_GET\(self[^\)]*\):\s*\n)",
            r"\1        if try_handle_pwa_http_handler(self):\n            return\n",
            src,
            count=1,
        )

    # Inject PWA_HEAD_SNIPPET before </head> in HTML templates/strings
    if "PWA_HEAD_SNIPPET" in src and "/manifest.json" not in src:
        src = src.replace(
            "</head>",
            "{PWA_HEAD_SNIPPET}</head>",
        )
    elif "</head>" in src and 'href="/manifest.json"' not in src:
        src = src.replace(
            "</head>",
            '<link rel="manifest" href="/manifest.json"><meta name="theme-color" content="#0f172a"></head>',
        )

    with open(APP_FILE, "w", encoding="utf-8") as f:
        f.write(src)
    print(f"Patched {APP_FILE} and ensured static icons exist.")

if __name__ == "__main__":
    main()
