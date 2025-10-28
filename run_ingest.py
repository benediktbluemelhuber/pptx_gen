"""
Editable script to ingest slides from a PPTX into a local library.
Open this file in VSCode, tweak the variables below, then Run.
"""
from __future__ import annotations
import os
from typing import Optional, List
from dotenv import load_dotenv

from slidegen.library import TemplateLibrary

# Load environment variables from .env file
load_dotenv()


# ====== Edit me ======
PPTX_PATH: str = r"input2.pptx"
LIB_DIR: str = "library"
SLIDE_INDICES: Optional[List[int]] = None  # e.g., [0, 2]
TAGS: Optional[List[str]] = ["executive", "summary"]
DESCRIPTION: Optional[str] = None  # leave None to auto-generate a description and examples
MODEL: str = "gpt-4o-mini"
# =====================


def main():
    print("[run] ingest start")
    # Ensure API key is present
    if not os.getenv("OPENAI_API_KEY"):
        print("[warn] OPENAI_API_KEY is not set. Set it in your terminal/session.")

    if not os.path.exists(PPTX_PATH):
        raise FileNotFoundError(os.path.abspath(PPTX_PATH))

    print(f"[run] source: {os.path.abspath(PPTX_PATH)}")
    if SLIDE_INDICES:
        print(f"[run] slides: {SLIDE_INDICES}")
    print(f"[run] library dir: {os.path.abspath(LIB_DIR)}")

    lib = TemplateLibrary(LIB_DIR)
    records = lib.ingest_pptx(
        PPTX_PATH,
        model=MODEL,
        tags=TAGS,
        slide_indices=SLIDE_INDICES,
        description_hint=DESCRIPTION,
    )
    ids = [r.id for r in records]
    print("[run] ingested slide ids:", ids)
    print("[run] library index:", os.path.abspath(os.path.join(LIB_DIR, "index.json")))


if __name__ == "__main__":
    main()
