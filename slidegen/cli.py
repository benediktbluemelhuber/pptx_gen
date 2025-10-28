from __future__ import annotations
import argparse
import json

from slidegen.library import TemplateLibrary
from slidegen.generator import generate_single_slide


def _build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(description="Slide generator: ingest templates and generate slides from prompts.")
    sub = p.add_subparsers(dest="cmd", required=True)

    # ingest
    p_ing = sub.add_parser("ingest", help="Ingest a PPTX into the library with per-field metadata")
    p_ing.add_argument("pptx", help="Path to a PPTX file")
    p_ing.add_argument("--model", default="gpt-4o-mini")
    p_ing.add_argument("--library", default="library")
    p_ing.add_argument("--tags", default=None, help="Comma-separated tags to add to all slides")
    p_ing.add_argument("--slides", default=None, help="Comma-separated slide indices to ingest (0-based)")
    p_ing.add_argument("--description", default=None, help="Optional description to store with each slide")

    # generate
    p_gen = sub.add_parser("generate", help="Generate a single slide from a prompt using a chosen template")
    p_gen.add_argument("--prompt", required=True)
    p_gen.add_argument("--template-id", default=None, help="Library template id; if omitted, auto-select by tags")
    p_gen.add_argument("--library", default="library")
    p_gen.add_argument("--output", default="output_mapped.pptx")
    p_gen.add_argument("--model", default="gpt-4o-mini")
    p_gen.add_argument("--strict-length", action="store_true")
    p_gen.add_argument("--vision", action="store_true")
    p_gen.add_argument("--vision-dir", default=None)

    return p


def main():
    p = _build_parser()
    a = p.parse_args()

    if a.cmd == "ingest":
        lib = TemplateLibrary(a.library)
        tags = [t.strip() for t in a.tags.split(",")] if a.tags else None
        slides = [int(s.strip()) for s in a.slides.split(",")] if a.slides else None
        recs = lib.ingest_pptx(
            a.pptx, model=a.model, tags=tags, slide_indices=slides, description_hint=a.description
        )
        print(json.dumps([r.id for r in recs], indent=2))
        return

    if a.cmd == "generate":
        info = generate_single_slide(
            a.prompt,
            library_dir=a.library,
            template_id=a.template_id,
            output_path=a.output,
            model=a.model,
            strict_length=a.strict_length,
            vision=a.vision,
            vision_dir=a.vision_dir,
        )
        print(json.dumps(info, indent=2, ensure_ascii=False))
        return


if __name__ == "__main__":
    main()

