from __future__ import annotations
import os
import re
from typing import Dict, Any, Optional, List

from slidegen.library import TemplateLibrary
from slidegen.engine import process_pptx
import os

def _log(msg: str) -> None:
    try:
        if os.getenv("SLIDEGEN_VERBOSE", "1").lower() not in ("0", "false", "no"):
            print(f"[generate] {msg}")
    except Exception:
        pass


def _tokenize(s: str) -> List[str]:
    return [t for t in re.split(r"[^a-z0-9]+", s.lower()) if t]


def _select_template_by_prompt(lib: TemplateLibrary, prompt: str) -> Optional[Dict[str, Any]]:
    tokens = set(_tokenize(prompt))
    best = None
    best_score = -1
    for it in lib.list():
        tags = set([t.lower() for t in it.get("tags", [])])
        score = len(tokens & tags)
        # Prefer slides that at least have a title/content tag
        if "title" in tags and "content" in tags:
            score += 1
        if score > best_score:
            best_score = score
            best = it
    return best


def generate_single_slide(
    prompt: str,
    *,
    library_dir: str = "library",
    template_id: Optional[str] = None,
    output_path: str = "output_mapped.pptx",
    model: str = "gpt-4o-mini",
    strict_length: bool = True,
    debug_dir: Optional[str] = None,
) -> Dict[str, Any]:
    """
    Create a single slide using a chosen template from the ingested library and
    fill it with content based on the prompt using the existing two-pass mapper.

    If `template_id` is omitted, a best-effort selection is made using tag overlap
    with the prompt text.
    """
    _log(f"library: {os.path.abspath(library_dir)}")
    lib = TemplateLibrary(library_dir)
    chosen: Optional[Dict[str, Any]]
    if template_id:
        _log(f"using template id: {template_id}")
        chosen = lib.get(template_id)
        if not chosen:
            raise ValueError(f"Template id not found: {template_id}")
    else:
        chosen_min = _select_template_by_prompt(lib, prompt)
        if not chosen_min:
            raise RuntimeError("No templates in library. Ingest a PPTX first.")
        # Load full record to access per-field metadata (placeholder hints)
        chosen = lib.get(chosen_min.get("id")) or chosen_min
        _log(f"auto-selected template: {chosen_min.get('id')}")

    src = chosen["source_pptx"]
    si = int(chosen["slide_index"]) if chosen.get("slide_index") is not None else None

    # Build a prompt that incorporates placeholder-derived constraints (if available)
    aug_prompt = str(prompt or "").strip()
    try:
        fields: List[Dict[str, Any]] = chosen.get("fields") or []
        def _compose_constraints_from_fields(fields: List[Dict[str, Any]]) -> Optional[str]:
            if not fields:
                return None
            labels_1_4 = 0
            labels_1_3 = 0
            bullets_pref = 0
            brief_cues = 0
            relates_any = 0
            has_title = any((f.get("role") == "title") for f in fields)

            for f in fields:
                hints = f.get("placeholder_hints") or {}
                try:
                    wmax = hints.get("words_max")
                    if isinstance(wmax, int):
                        if wmax <= 3:
                            labels_1_3 += 1
                        if wmax <= 4:
                            labels_1_4 += 1
                except Exception:
                    pass
                if hints.get("bullets"):
                    bullets_pref += 1
                if hints.get("brief"):
                    brief_cues += 1
                if hints.get("relates_to_category") is not None:
                    relates_any += 1

            rules: List[str] = []
            if has_title:
                rules.append("Use an action-oriented title (conclusion, not topic).")
            if labels_1_3 > 0:
                rules.append("Keep some labels to 1–3 words.")
            elif labels_1_4 > 0:
                rules.append("Keep labels to 1–4 words where indicated.")
            if bullets_pref > 0:
                rules.append("Use brief bullet points for cause/description boxes.")
            if relates_any > 0:
                rules.append("Match each cause/description to its corresponding category.")
            if brief_cues > 0 or (labels_1_4 + labels_1_3 + bullets_pref) > 0:
                rules.append("Prefer short, slide-ready phrases over sentences.")

            if not rules:
                return None
            return "Slide-specific constraints:\n- " + "\n- ".join(rules)

        constraints = _compose_constraints_from_fields(fields)
        if constraints:
            aug_prompt = (aug_prompt + "\n\n" + constraints).strip()
    except Exception:
        pass

    # Delegate to pptx-mapper’s two-pass pipeline for planning and writing
    _log("run two-pass mapping")
    info = process_pptx(
        input_path=src,
        output_path=output_path,
        user_prompt=aug_prompt,
        slide_index=si,
        model=model,
        strict_length=strict_length,
        debug_dir=debug_dir,
    )
    _log("mapping complete")
    info.update({
        "template_id": chosen.get("id"),
        "source_pptx": src,
        "slide_index": si,
        "output_path": os.path.abspath(output_path),
    })
    return info
