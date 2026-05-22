"""Generate pptx2tiff/_icon_embedded.py from icon5_2.ico."""

from __future__ import annotations

import base64
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
ICO_SRC = ROOT / "icon5_2.ico"
OUT = ROOT / "pptx2tiff" / "_icon_embedded.py"


def main() -> None:
    if not ICO_SRC.is_file():
        raise SystemExit(f"Missing icon: {ICO_SRC}")
    data = ICO_SRC.read_bytes()
    b64 = base64.b64encode(data).decode("ascii")
    # Split into 76-char lines for readable source
    lines = [b64[i : i + 76] for i in range(0, len(b64), 76)]
    body = "\n".join(f'    "{line}"' for line in lines)
    OUT.write_text(
        f'"""Auto-generated from icon5_2.ico. Do not edit by hand."""\n\n'
        f"ICON_ICO_B64 = (\n{body}\n)\n",
        encoding="utf-8",
    )
    print(f"Wrote {OUT} ({len(data)} bytes)")


if __name__ == "__main__":
    main()
