from __future__ import annotations
import os
import json
import uuid
from dataclasses import asdict, dataclass
from typing import Any, Dict, List, Optional

# Reuse the existing extraction and light LLM classification utilities
from slidegen.engine import (
    extract_fields,
    build_classify_messages,
    merge_classification,
    chat_json,
    FieldInfo,
    _coerce_json,
)

def _log(msg: str) -> None:
    import os
    try:
        if os.getenv("SLIDEGEN_VERBOSE", "1").lower() not in ("0", "false", "no"):
            print(f"[ingest] {msg}")
    except Exception:
        pass


@dataclass
class SlideRecord:
    id: str
    source_pptx: str
    slide_index: int
    tags: List[str]
    description: str
    rationale: Optional[str]
    fields: List[Dict[str, Any]]
    examples: List[str]


class TemplateLibrary:
    def __init__(self, root: str = "library"):
        self.root = root
        self.index_path = os.path.join(self.root, "index.json")
        os.makedirs(self.root, exist_ok=True)
        self._index: List[Dict[str, Any]] = []
        if os.path.exists(self.index_path):
            try:
                with open(self.index_path, "r", encoding="utf-8") as f:
                    self._index = json.load(f) or []
            except Exception:
                self._index = []

    def list(self) -> List[Dict[str, Any]]:
        return list(self._index)

    def get(self, slide_id: str) -> Optional[Dict[str, Any]]:
        for it in self._index:
            if it.get("id") == slide_id:
                # load full record file if present
                rec_path = os.path.join(self.root, f"{slide_id}.json")
                if os.path.exists(rec_path):
                    with open(rec_path, "r", encoding="utf-8") as f:
                        return json.load(f)
                return it
        return None

    def _save_record(self, rec: SlideRecord) -> None:
        rec_path = os.path.join(self.root, f"{rec.id}.json")
        with open(rec_path, "w", encoding="utf-8") as f:
            json.dump(asdict(rec), f, indent=2, ensure_ascii=False)

    def _save_index(self) -> None:
        # keep a compact index (without full fields for quick browse)
        index_min: List[Dict[str, Any]] = []
        for it in self._index:
            index_min.append({
                "id": it["id"],
                "source_pptx": it["source_pptx"],
                "slide_index": it["slide_index"],
                "tags": it.get("tags", []),
                "description": it.get("description", ""),
            })
        with open(self.index_path, "w", encoding="utf-8") as f:
            json.dump(index_min, f, indent=2, ensure_ascii=False)

    def _infer_tags(self, fields: List[FieldInfo]) -> List[str]:
        roles = {f.role for f in fields}
        tags: List[str] = []
        if "title" in roles:
            tags.append("title")
        if "body" in roles or any("table_cell" == f.role for f in fields):
            tags.append("content")
        if any("table_cell" == f.role for f in fields):
            tags.append("table")
        # Note: native CHART shapes are not extracted by extract_fields();
        # they’re recorded as non-text elsewhere. For now, tags are text-centric.
        if "subtitle" in roles:
            tags.append("subtitle")
        if any(f.role == "notes" for f in fields):
            tags.append("notes")
        return sorted(list(set(tags)))

    def _build_describe_messages(self, fields: List[FieldInfo], tags: List[str]) -> List[Dict[str, Any]]:
        payload = {
            "tags": tags,
            "fields": [
                {
                    "shape_key": f.shape_key,
                    "role": f.role,
                    "name": f.name,
                    "path": f.path,
                    "text_preview": f.text_preview,
                    "preferred_style": f.preferred_style,
                }
                for f in fields
            ],
        }
        system = (
            "You are a presentation template librarian.\n"
            "Summarize what this slide template is good for and give concise examples.\n"
            "Return only JSON with keys: description (<=40 words), example_action_titles (2-4 strings), suggested_tags (2-6 lowercase single-word tags)."
        )
        return [
            {"role": "system", "content": system},
            {"role": "user", "content": json.dumps(payload, ensure_ascii=False)},
        ]

    # --- Placeholder hint extraction ---
    def _parse_placeholder_hints(self, text: Optional[str]) -> Dict[str, Any]:
        """
        Extract lightweight guidance from placeholder preview text such as
        word-count ranges, bullet hints, and brevity hints.

        Examples handled:
          - "Category 1 (1-4 words)" -> {words_min:1, words_max:4}
          - "Result (1-3 words)"     -> {words_min:1, words_max:3}
          - "Brief description, maybe some bullets" -> {brief:true, bullets:true}
        """
        import re
        t = (text or "").strip()
        hints: Dict[str, Any] = {}

        # Word range like "1-4 words" or using en dash
        m = re.search(r"(\d+)\s*[-–]\s*(\d+)\s*words?", t, flags=re.IGNORECASE)
        if m:
            try:
                hints["words_min"] = int(m.group(1))
                hints["words_max"] = int(m.group(2))
            except Exception:
                pass
        else:
            # Single count "(3 words)" or "1 word"
            m2 = re.search(r"(\d+)\s*words?", t, flags=re.IGNORECASE)
            if m2:
                try:
                    v = int(m2.group(1))
                    hints["words_min"] = v
                    hints["words_max"] = v
                except Exception:
                    pass

        # Bullet preference
        if re.search(r"\bbullets?\b", t, flags=re.IGNORECASE):
            hints["bullets"] = True

        # Brevity cue
        if re.search(r"\bbrief\b|\bshort\b|\bsuccinct\b|\bconcise\b", t, flags=re.IGNORECASE):
            hints["brief"] = True

        # Relational cue to categories (e.g., "relate to category 1")
        m3 = re.search(r"category\s*(\d+)", t, flags=re.IGNORECASE)
        if m3:
            try:
                hints["relates_to_category"] = int(m3.group(1))
            except Exception:
                pass

        return hints

    def ingest_pptx(
        self,
        pptx_path: str,
        *,
        model: str = "gpt-4o-mini",
        tags: Optional[List[str]] = None,
        slide_indices: Optional[List[int]] = None,
        description_hint: Optional[str] = None,
    ) -> List[SlideRecord]:
        """
        Ingest slides from a PPTX into the library by extracting editable fields,
        classifying them with the LLM, and saving per-slide JSON metadata.

        Produces per-slide files under `library/<id>.json` and updates `library/index.json`.

        Limitations:
        - think-cell charts cannot be introspected without think-cell APIs; not included here.
        - Native charts (non-text) are not labeled for editing by this step.
        """
        if not os.path.exists(pptx_path):
            raise FileNotFoundError(os.path.abspath(pptx_path))

        _log(f"source: {os.path.abspath(pptx_path)}")
        # Extract textual fields (including tables)
        fields_all = extract_fields(pptx_path, indices=slide_indices)
        # Group by slide
        by_slide: Dict[int, List[FieldInfo]] = {}
        for f in fields_all:
            by_slide.setdefault(f.slide_index, []).append(f)

        records: List[SlideRecord] = []
        for si, fields in sorted(by_slide.items()):
            _log(f"classify: slide {si}")
            # Classify roles/styles via LLM
            messages = build_classify_messages(fields)
            classify = chat_json(model, messages)
            merge_classification(fields, classify)

            # Summarize description based on roles and optional hint
            auto_tags = self._infer_tags(fields)
            final_tags = sorted(list(set((tags or []) + auto_tags)))
            # Auto-generate description and examples if not provided
            examples: List[str] = []
            if description_hint is None:
                try:
                    msgs = self._build_describe_messages(fields, final_tags)
                    desc_json = chat_json(model, msgs)
                    dj = _coerce_json(desc_json) or {}
                    desc = dj.get("description") or "Slide template for common consulting patterns."
                    ex = dj.get("example_action_titles") or []
                    if isinstance(ex, list):
                        examples = [str(x) for x in ex if isinstance(x, (str, int, float))][:4]
                    sugg = dj.get("suggested_tags") or []
                    if isinstance(sugg, list):
                        final_tags = sorted(list(set(final_tags + [str(s) for s in sugg if isinstance(s, (str, int, float))])))
                except Exception:
                    desc = "Slide template ingested; auto-classified fields stored."
            else:
                desc = description_hint

            # Generate a stable id
            base = os.path.splitext(os.path.basename(pptx_path))[0]
            slide_id = f"{base}_s{si}_{uuid.uuid4().hex[:6]}"

            # Prepare serializable field dicts
            fields_ser: List[Dict[str, Any]] = []
            for f in fields:
                ph_hints = self._parse_placeholder_hints(f.text_preview)
                fields_ser.append({
                    "shape_key": f.shape_key,
                    "slide_index": f.slide_index,
                    "shape_id": f.shape_id,
                    "role": f.role,
                    "placeholder": f.placeholder,
                    "name": f.name,
                    "path": f.path,
                    "text_preview": f.text_preview,
                    "char_capacity": f.char_capacity,
                    "line_capacity": f.line_capacity,
                    "preferred_style": f.preferred_style,
                    "do_not_edit": f.do_not_edit,
                    "coherence_group": f.coherence_group,
                    "extra": f.extra,
                    "placeholder_hints": ph_hints,
                })

            rec = SlideRecord(
                id=slide_id,
                source_pptx=pptx_path,
                slide_index=si,
                tags=final_tags,
                description=desc,
                rationale=classify.get("rationale"),
                fields=fields_ser,
                examples=examples,
            )
            # Persist
            self._save_record(rec)
            _log(f"saved record: {slide_id}")
            self._index.append({
                "id": rec.id,
                "source_pptx": rec.source_pptx,
                "slide_index": rec.slide_index,
                "tags": rec.tags,
                "description": rec.description,
            })
            records.append(rec)

        self._save_index()
        _log(f"index updated: {os.path.abspath(self.index_path)}")
        return records
