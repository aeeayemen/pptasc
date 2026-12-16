"""Assemble the full 24-slide editable bilingual presentation."""

from __future__ import annotations

import sys
from pathlib import Path

ROOT_DIR = Path(__file__).resolve().parent.parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

from work.common import create_presentation
from work.slides_1_6 import build_slides as build_slides_1_6
from work.slides_7_12 import build_slides as build_slides_7_12
from work.slides_13_18 import build_slides as build_slides_13_18
from work.slides_19_24 import build_slides as build_slides_19_24

OUTPUT_PATH = ROOT_DIR / "باللغتين عربي انجليزي - editable.pptx"


def main() -> None:
    prs = create_presentation()
    build_slides_1_6(prs)
    build_slides_7_12(prs)
    build_slides_13_18(prs)
    build_slides_19_24(prs)

    prs.save(str(OUTPUT_PATH))
    print(f"Saved {len(prs.slides)} slides to {OUTPUT_PATH}")


if __name__ == "__main__":
    main()
