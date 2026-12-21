# -*- coding: utf-8 -*-
"""Render logic_charts/*.mmd to white-background PNGs."""
from __future__ import annotations

import json
import shutil
import urllib.request
from pathlib import Path

from PIL import Image

HERE = Path(__file__).resolve().parent


def kroki_png(mermaid_text: str) -> bytes:
    data = json.dumps(
        {
            "diagram_source": mermaid_text,
            "diagram_type": "mermaid",
            "output_format": "png",
        }
    ).encode("utf-8")
    req = urllib.request.Request(
        "https://kroki.io/",
        data=data,
        headers={
            "Content-Type": "application/json",
            "User-Agent": "Testing-pipeline-docs/1.0",
        },
    )
    with urllib.request.urlopen(req, timeout=180) as resp:
        return resp.read()


def flatten_white(src: Path, dest: Path | None = None) -> None:
    im = Image.open(src).convert("RGBA")
    bg = Image.new("RGB", im.size, (255, 255, 255))
    bg.paste(im, mask=im.split()[-1])
    out = dest or src
    bg.save(out, format="PNG", optimize=True)


def main() -> None:
    for mmd in sorted(HERE.glob("*.mmd")):
        png = mmd.with_suffix(".png")
        try:
            png.write_bytes(kroki_png(mmd.read_text(encoding="utf-8")))
            flatten_white(png)
            print("ok", png.name)
        except Exception as exc:
            print("skip", png.name, "-", exc)

    src = HERE.parent / "What_to_do_first_bucket.png"
    dest = HERE / "03_bucket_all_cases.png"
    mmd = HERE / "03_bucket_all_cases.mmd"
    if src.is_file() and not mmd.is_file():
        shutil.copy2(src, dest)
        flatten_white(dest)
        print("copied", dest.name)


if __name__ == "__main__":
    main()
