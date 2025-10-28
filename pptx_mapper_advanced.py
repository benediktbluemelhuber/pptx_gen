#!/usr/bin/env python3
"""
pptx_mapper_advanced.py

Map new content onto an existing PPTX using an OpenAI model with upgraded quality:
- Enriched field schema (role, style, capacity, coherence groups)
- Two-pass flow: PLAN (field intents) -> WRITE (final text)
- Optional vision: export slide images via PowerPoint COM (Windows) and attach to the model
- Few-shot examples baked in for "consulting-style" output
- Post-generation "strict-length" enforcement
- Debug dumps for prompts and responses

CLI:
  python pptx_mapper_advanced.py \
    --input deck.pptx \
    --output deck_mapped.pptx \
    --prompt "Portfolio optimization of door closers; emphasize modularization -> automation ROI; consulting style." \
    --slide-index 0 \
    --debug --strict-length --vision

Or call process_pptx(...) from Python.
"""

from __future__ import annotations
import os
import io
import json
import base64
import argparse
from dataclasses import dataclass
from typing import List, Dict, Any, Optional, Tuple
from datetime import datetime

# Load environment variables from .env file if available
try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass  # dotenv not required if environment variable is set directly

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.shapes.base import BaseShape
from pptx.table import Table  # correct module
# Optional Windows COM for slide-to-PNG export
try:
    import win32com.client as win32  # only used if --vision
    _HAS_WIN32 = True
except Exception:
    _HAS_WIN32 = False
    

# ---- OpenAI SDK ----
try:
    from openai import OpenAI
except Exception:
    OpenAI = None  # checked at runtime


from pptx.oxml.xmlchemy import OxmlElement
from pptx.oxml.ns import qn

def _set_paragraph_bullets(paragraph, on: bool, level: int = 1, char: str = "•", typeface: str = "Arial"):
    pPr = paragraph._p.get_or_add_pPr()
    for tag in ("a:buNone","a:buAutoNum","a:buChar","a:buFont","a:buSzPct"):
        el = pPr.find(qn(tag))
        if el is not None:
            pPr.remove(el)
    if on:
        # bullet glyph settings so it always renders
        buFont = OxmlElement("a:buFont"); buFont.set("typeface", typeface); pPr.append(buFont)
        buSz   = OxmlElement("a:buSzPct"); buSz.set("val","100000"); pPr.append(buSz)  # 100%
        buChar = OxmlElement("a:buChar");  buChar.set("char", char);        pPr.append(buChar)
        paragraph.level = level
        pPr.set("lvl", str(level))  # reinforce level at XML layer
    else:
        pPr.append(OxmlElement("a:buNone"))
        paragraph.level = 0
        pPr.set("lvl", "0")

def _set_bullet_indents(paragraph, left_pt=24, gap_pt=10):
    """
    left_pt: distance from textbox edge to the BULLET (dot)
    gap_pt : distance from bullet to TEXT (space after the dot)
    We DO NOT use hanging indent here (indent=0). We use a tab stop to place text.
    Units: 1/100 pt for DrawingML.
    """
    pPr = paragraph._p.get_or_add_pPr()

    # Bullet position
    pPr.set("marL", str(int(left_pt * 100)))
    # No hanging indent (avoid conflicts)
    pPr.set("indent", "0")

    # Single tab stop at text-start = bullet position + desired gap
    tabLst = pPr.find(qn("a:tabLst"))
    if tabLst is not None:
        pPr.remove(tabLst)
    tabLst = OxmlElement("a:tabLst")
    tab = OxmlElement("a:tab")
    tab.set("pos", str(int((left_pt + gap_pt) * 100)))  # where text jumps to
    tabLst.append(tab)
    pPr.append(tabLst)
# =========================
# Utilities & Data classes
# =========================

EMU_PER_INCH = 914400

@dataclass
class FieldInfo:
    shape_key: str
    slide_index: int
    shape_id: int
    role: str
    placeholder: Optional[str]
    name: Optional[str]
    path: str
    text_preview: str
    # Enriched attributes used by the LLM and post-processor
    char_capacity: int
    line_capacity: int
    preferred_style: str
    do_not_edit: bool
    coherence_group: int
    extra: Dict[str, Any]


def _ensure_dir(path: str):
    if path and not os.path.isdir(path):
        os.makedirs(path, exist_ok=True)


def _b64_data_uri(path: str) -> str:
    """
    Convert a local image path to a data: URI (base64), so we can attach it
    to a vision-capable model without needing to host it somewhere.
    """
    with open(path, "rb") as f:
        raw = f.read()
    b64 = base64.b64encode(raw).decode("ascii")
    # PowerPoint Export creates PNGs -> use image/png
    return f"data:image/png;base64,{b64}"


# =========================
# PPTX shape extraction
# =========================

def _shape_bbox_path(shp: BaseShape) -> str:
    """
    Create a coarse location descriptor (left/center/right, top/mid/bottom).
    """
    try:
        left, top, width, height = shp.left, shp.top, shp.width, shp.height

        def bucket(v, total):
            if total == 0:
                return 1
            r = v / total
            if r < 0.34:
                return 0
            if r < 0.67:
                return 1
            return 2

        col = bucket(left, left + width)
        row = bucket(top, top + height)
        col_name = ["left", "center", "right"][min(col, 2)]
        row_name = ["top", "mid", "bottom"][min(row, 2)]
        return f"{col_name}-{row_name}"
    except Exception:
        return "unknown"


def _shape_role(shp: BaseShape) -> Tuple[str, Optional[str]]:
    """
    Infer a role from placeholder metadata or shape name (title, subtitle, body, footer, etc.)
    """
    placeholder = None
    try:
        if getattr(shp, "is_placeholder", False) and getattr(shp, "placeholder_format", None):
            phf = shp.placeholder_format
            placeholder = str(getattr(phf, "type", None))
            if placeholder and "TITLE" in placeholder:
                return "title", placeholder
            if placeholder and "SUBTITLE" in placeholder:
                return "subtitle", placeholder
            # if placeholder and "BODY" in placeholder:
            #     return "body", placeholder
            if placeholder and "FOOTER" in placeholder:
                return "footer", placeholder
        nm = (getattr(shp, "name", "") or "").lower()
        if "title" in nm:
            return "title", placeholder
        if "subtitle" in nm:
            return "subtitle", placeholder
        if "footer" in nm:
            return "footer", placeholder
        # if any(k in nm for k in ["content", "text", "body"]):
        #     return "body", placeholder
    except Exception:
        pass
    return "unknown", placeholder


def _iter_text_shapes(container):
    """
    Yield shapes with text_frame or tables; also recurse into group shapes.
    """
    for shp in container.shapes:
        if shp.shape_type == MSO_SHAPE_TYPE.GROUP:
            for sub in _iter_text_shapes(shp):
                yield sub
        elif hasattr(shp, "has_text_frame") and shp.has_text_frame:
            yield shp
        elif shp.shape_type == MSO_SHAPE_TYPE.TABLE:
            yield shp


def _estimate_capacity(shp: BaseShape) -> Tuple[int, int]:
    """
    Heuristic estimation of text capacity based on shape area.
    Tuned to produce conservative lengths for consulting slides.
    """
    try:
        in2 = (shp.width / EMU_PER_INCH) * (shp.height / EMU_PER_INCH)
        # ~55 chars per square inch is a good starting point for typical slide fonts
        char_capacity = max(20, int(55 * in2))
        # ~40 chars per line -> lines estimate
        line_capacity = max(1, int(char_capacity / 40))
        return char_capacity, line_capacity
    except Exception:
        return 120, 4  # safe defaults


def _preferred_style(role: str, name: Optional[str]) -> str:
    """
    Map shape role/name to a desired text style instruction for the model.
    """
    nm = (name or "").lower()
    if role == "title":
        return "action_title"
    if role == "subtitle":
        return "caption"
    if role == "table_cell":
        if "header" in nm:
            return "table_header"
        return "table_cell"
    if role == "notes":
        return "notes"
    # default for generic text boxes
    return "textfield"


def _extract_fields_from_slide(slide, slide_index: int) -> List[FieldInfo]:
    """
    Extract FieldInfo entries for all text-bearing shapes and table cells on a slide.
    """
    fields: List[FieldInfo] = []

    # 1) Text boxes / placeholders / groups
    for shp in _iter_text_shapes(slide):
        if shp.shape_type == MSO_SHAPE_TYPE.TABLE:
            # 2) Table cells (each cell becomes its own field)
            tbl: Table = shp.table  # type: ignore
            role, placeholder = "table_cell", None
            for r, row in enumerate(tbl.rows):
                for c, cell in enumerate(row.cells):
                    text = cell.text or ""
                    char_cap, line_cap = _estimate_capacity(shp)  # same area for all cells (conservative)
                    shape_key = f"s{slide_index}_{shp.shape_id}_c({r},{c})"
                    fields.append(FieldInfo(
                        shape_key=shape_key,
                        slide_index=slide_index,
                        shape_id=shp.shape_id,
                        role=role,
                        placeholder=placeholder,
                        name=getattr(shp, "name", None),
                        path=_shape_bbox_path(shp),
                        text_preview=text[:140],
                        char_capacity=char_cap,
                        line_capacity=line_cap,
                        preferred_style=_preferred_style(role, getattr(shp, "name", None)),
                        do_not_edit=False,
                        coherence_group=2,  # typically secondary to title/subtitle
                        extra={"row": r, "col": c}
                    ))
        else:
            role, placeholder = _shape_role(shp)
            text = shp.text_frame.text if shp.has_text_frame else ""
            char_cap, line_cap = _estimate_capacity(shp)
            fields.append(FieldInfo(
                shape_key=f"s{slide_index}_{shp.shape_id}",
                slide_index=slide_index,
                shape_id=shp.shape_id,
                role=role,
                placeholder=placeholder,
                name=getattr(shp, "name", None),
                path=_shape_bbox_path(shp),
                text_preview=(text or "")[:140],
                char_capacity=char_cap,
                line_capacity=line_cap,
                preferred_style=_preferred_style(role, getattr(shp, "name", None)),
                do_not_edit=(role == "footer"),
                coherence_group=(1 if role in ("title", "subtitle") else 2),
                extra={}
            ))

    # 3) Notes (optional but useful for speaker script generation)
    try:
        notes = slide.notes_slide.notes_text_frame.text  # type: ignore
        if notes and notes.strip():
            fields.append(FieldInfo(
                shape_key=f"s{slide_index}_notes",
                slide_index=slide_index,
                shape_id=-1,
                role="notes",
                placeholder=None,
                name="notes",
                path="off-slide",
                text_preview=notes[:200],
                char_capacity=2000,
                line_capacity=50,
                preferred_style="notes",
                do_not_edit=False,
                coherence_group=3,
                extra={}
            ))
    except Exception:
        pass

    return fields


# =========================
# LLM prompts & calls
# =========================


SYSTEM_CLASSIFY = """You are a slide layout analyst.
Infer per-field metadata from preview text and geometry.

For each field, produce:
- role: one of [title, subtitle, body, table_header, table_cell, caption, notes, footer, other]
- preferred_style: one of [action_title, bullets, category, description, caption, table_header, table_cell, notes, other]
- do_not_edit: true if legal/footer/branding or serial/page number or non-content
- coherence_group: 1 for primary message (usually top/large title/subtitle),
                   2 for supporting text (bodies/tables/captions),
                   3 for speaker notes,
                   0 if unclear.

Use hints:
- Titles: very short, top/center, large area, decisive wording.
- Subtitles/captions: short supportive line under/near title or chart.
- Table headers: top row/first row of table; very short.
- Footers: bottom area; page numbers, legal text, confidentiality notes.
- Notes: off-slide 'notes' field.

Return ONLY JSON:
{"classification":[{"shape_key":"...","role":"...","preferred_style":"...","do_not_edit":false,"coherence_group":2}], "rationale":"one short sentence"}
"""

FEW_SHOT_CLASSIFY_INPUT = {
  "fields": [
    {"shape_key":"cx_s0_t","name":"Title 1","placeholder":"TITLE","path":"center-top",
     "current_text_preview":"Optimize portfolio to unlock automation ROI","extra":{"area_in2":12.0,"shape_type":"textbox"}},
    {"shape_key":"cx_s0_b","name":"Content Placeholder 2","placeholder":"BODY","path":"center-mid",
     "current_text_preview":"\nReduce variants\nStandardize modules","extra":{"area_in2":20.0,"shape_type":"textbox"}},
    {"shape_key":"cx_s0_f","name":"Footer","placeholder":None,"path":"center-bottom",
     "current_text_preview":"Confidential – ACME 2025","extra":{"area_in2":4.0,"shape_type":"textbox"}}
  ]
}

FEW_SHOT_CLASSIFY_OUTPUT = {
  "classification": [
    {"shape_key":"cx_s0_t","role":"title","preferred_style":"action_title","do_not_edit":False,"coherence_group":1},
    {"shape_key":"cx_s0_b","role":"body","preferred_style":"bullets","do_not_edit":False,"coherence_group":2},
    {"shape_key":"cx_s0_f","role":"footer","preferred_style":"other","do_not_edit":True,"coherence_group":0}
  ],
  "rationale":"Title top/short; bullets mid; footer bottom with confidentiality."
}


# ---- Few-shot (minimized) ----
FEW_SHOT_SCHEMA = {
  "task": "Plan and then write content for fields.",
  "slide_scope": "single-slide",
  "user_prompt": "Emphasize cost reduction via variant consolidation and automation readiness. Keep tone crisp, consulting-style.",
  "fields": [
    {
      "shape_key": "exA_s0_title",
      "role": "title",
      "name": "Title 1",
      "placeholder": "TITLE",
      "path": "center-top",
      "current_text_preview": "Cut costs & speed up with consolidation",
      "char_capacity": 80,
      "line_capacity": 1,
      "preferred_style": "action_title",
      "do_not_edit": False,
      "coherence_group": 1
    },
    {
      "shape_key": "exA_s0_body",
      "role": "body",
      "name": "Content Placeholder 2",
      "placeholder": "BODY",
      "path": "center-mid",
      "current_text_preview": "\nToo many variants\nLong changeovers\nNon-standard parts",
      "char_capacity": 280,
      "line_capacity": 6,
      "preferred_style": "bullets",
      "do_not_edit": False,
      "coherence_group": 2
    },
    {
      "shape_key": "exA_s0_cell",
      "role": "table_cell",
      "name": "Header",
      "placeholder": None,
      "path": "right-mid",
      "current_text_preview": "Impact",
      "char_capacity": 24,
      "line_capacity": 1,
      "preferred_style": "table_header",
      "do_not_edit": False,
      "coherence_group": 2
    }
  ]
}


FEW_SHOT_PLAN = {
  "field_labels": [
    {"shape_key": "exA_s0_title", "label": "ActionTitle"},
    {"shape_key": "exA_s0_body",  "label": "KeyDriversBullets"},
    {"shape_key": "exA_s0_cell",  "label": "SummaryHeader"}
  ],
  "per_field_intent": [
    {
      "shape_key": "exA_s0_title",
      "purpose": "State the net effect in a punchy action title",
      "content_outline": ["cost reduction", "faster delivery", "via consolidation"],
      "style": "action_title",
      "length_plan": {"lines": 1, "chars": 70},
      "reuse_decision": "lightly_edit",
      "must_keep_phrases": ["consolidation"]
    },
    {
      "shape_key": "exA_s0_body",
      "purpose": "Explain primary levers enabling cost and speed",
      "content_outline": [
        "reduce variants",
        "standardize modules",
        "shorter changeovers",
        "automation-ready design",
        "fewer supplier parts"
      ],
      "style": "bullets",
      "length_plan": {"lines": 5, "chars": 260},
      "reuse_decision": "lightly_edit",
      "must_keep_phrases": ["variants", "changeovers"]
    },
    {
      "shape_key": "exA_s0_cell",
      "purpose": "Short table header for impact column",
      "content_outline": ["Impact"],
      "style": "table_header",
      "length_plan": {"lines": 1, "chars": 20},
      "reuse_decision": "keep",
      "must_keep_phrases": ["Impact"]
    }
  ],
  "global_story_flow": "Title communicates the net effect; bullets explain the consolidation and standardization levers; table header summarizes the quantitative impact."
}


FEW_SHOT_WRITE = {
    "mapping": [
        {"shape_key": "ex_s0_title", "new_text": "The client must cut costs and speed delivery via consolidation."},
        {"shape_key": "ex_s0_body", "new_text": "\nReduce variants\nStandardize modules\nShorter changeovers\nFewer errors\nAutomation-ready design"},
        {"shape_key": "ex_s0_cell", "new_text": "Impact"}
    ]
}

# ---- System messages ----
SYSTEM_PLAN = """You are a presentation content architect.
GOAL: First PLAN ideal content per field; do not write final text yet.

CONSIDER EXISTING TEXT:
- For each field, read current_text_preview.
- Decide reuse_decision: one of ["keep", "lightly_edit", "replace"].
- If keep: the preview is already fit-for-purpose; only minor polish later.
- If lightly_edit: preserve key phrases but improve brevity/tone.
- If replace: the preview conflicts with the story or exceeds capacity.

EXTRACT MUST-KEEP ITEMS:
- From preview, extract must_keep_phrases (terms, numbers, names) that MUST remain if edit/replace.

CAPACITIES & STYLES:
- Respect char_capacity and line_capacity.
- Styles:
  * action_title: one or two sentence, ≤20 words, sentence case, no colon. Focuses on the main message of the slide.
  * bullets: 3–6 bullets, each ≤9 words, no trailing punctuation.
  * category_header: 3–6 words.
  * description: 2–5 sentences.
  * caption: ≤12 words, sentence case.
  * table_header: ≤3–4 words, Title Case.
  * table_cell: ≤4–6 words, terse.
  * notes: 2–5 sentences.

COHERENCE:
- Use coherence_group: group 1 (title/subtitle) drives group 2 (bodies/tables).
- If do_not_edit=true, exclude from plan.

Return ONLY JSON:
{
  "field_labels": [{"shape_key":"...","label":"..."}],
  "per_field_intent": [{
    "shape_key":"...",
    "purpose":"...",
    "content_outline":[...],
    "style":"...",
    "length_plan":{"lines":X,"chars":Y},
    "reuse_decision":"keep|lightly_edit|replace",
    "must_keep_phrases":["...", "..."]
  }],
  "global_story_flow":"..."
}
"""


SYSTEM_WRITE = """You are a presentation writer.
GOAL: Write final text for each field based on the PLAN, the schema (including current_text_preview), and capacities.

REUSE RULES:
- If plan.reuse_decision == "keep": return current_text_preview unchanged (new_text == preview).
- If "lightly_edit": keep must_keep_phrases; tighten wording to fit capacities and style.
- If "replace": write fresh text consistent with plan.content_outline and must_keep_phrases (if sensible).

CAPACITY RULES:
- Never exceed char_capacity by >15% or line_capacity by >1 line.
- Bullets: 3–6 bullets, ≤9 words, no trailing punctuation.
- Action title: one or two sentence, ≤20 words, sentence case, no colon. Focuses on the main message of the slide and the results of the analysis (content, and not just high level header).
- Table headers/cells: ≤4–6 words, terse.
- If capacity is too small, compress; avoid ellipses.
- If a field must be skipped, set new_text="" (rare).

Return ONLY JSON:
{"mapping":[{"shape_key":"...","new_text":"..."}]}
"""

import re
from pptx.util import Pt
from pptx.dml.color import RGBColor

# tokens we’ll recognize inside a paragraph
_TOKEN = re.compile(
    r'(\*\*.+?\*\*|\*.+?\*|__.+?__|\[color=#(?:[0-9A-Fa-f]{6})\].+?\[/color\]|\[size=\d+\].+?\[/size\])'
)

def _strip_markup(text: str) -> str:
    # quick “is there any markup?” check
    return _TOKEN.sub(lambda m: m.group(0), text)

def _emit_runs_with_markup(paragraph, text: str, base_font):
    """
    Replace paragraph's runs with runs that apply inline markup.
    Supported: **bold**, *italic*, __underline__, [color=#RRGGBB]...[/color], [size=NN]...[/size]
    """
    # clear existing runs
    for _ in range(len(paragraph.runs)):
        r = paragraph.runs[-1]
        r._r.getparent().remove(r._r)

    parts = _TOKEN.split(text)  # split keeps the delimiters
    for part in parts:
        if not part:
            continue

        # defaults
        run = paragraph.add_run()
        _apply_font(run, base_font)
        t = part

        # styles
        if t.startswith('**') and t.endswith('**'):
            run.text = t[2:-2]
            run.font.bold = True
        elif t.startswith('*') and t.endswith('*'):
            run.text = t[1:-1]
            run.font.italic = True
        elif t.startswith('__') and t.endswith('__'):
            run.text = t[2:-2]
            run.font.underline = True
        elif t.startswith('[color=#') and t.endswith('[/color]'):
            m = re.match(r'\[color=#([0-9A-Fa-f]{6})\](.+)\[/color\]$', t)
            if m:
                hexcol, inner = m.groups()
                run.text = inner
                rgb = RGBColor(int(hexcol[0:2],16), int(hexcol[2:4],16), int(hexcol[4:6],16))
                run.font.color.rgb = rgb
            else:
                run.text = t
        elif t.startswith('[size=') and t.endswith('[/size]'):
            m = re.match(r'\[size=(\d+)\](.+)\[/size\]$', t)
            if m:
                pts, inner = m.groups()
                run.text = inner
                run.font.size = Pt(int(pts))
            else:
                run.text = t
        else:
            # plain chunk
            run.text = t

def _client_or_raise() -> Any:
    if OpenAI is None:
        raise RuntimeError("openai SDK not available. Install with: pip install openai")
    if not os.getenv("OPENAI_API_KEY"):
        raise RuntimeError("OPENAI_API_KEY is not set.")
    return OpenAI(api_key=os.getenv("OPENAI_API_KEY"))


def _call_openai_json(model: str, messages: List[Dict[str, Any]], temperature: float = 0.2) -> Dict[str, Any]:
    client = _client_or_raise()
    resp = client.chat.completions.create(
        model=model,
        temperature=temperature,
        response_format={"type": "json_object"},
        messages=messages,
    )
    return json.loads(resp.choices[0].message.content)


def _build_classify_payload(fields: List[FieldInfo]) -> Dict[str, Any]:
    items = []
    for f in fields:
        items.append({
            "shape_key": f.shape_key,
            "name": f.name,
            "placeholder": f.placeholder,
            "path": f.path,
            "current_text_preview": f.text_preview,
            "extra": f.extra  # includes area_in2, table coords, shape_type, word_count
        })
    return {"fields": items}

def _messages_for_classify(classify_payload: Dict[str, Any]) -> List[Dict[str, Any]]:
    return [
        {"role":"system","content": SYSTEM_CLASSIFY},
        {"role":"user","content": json.dumps(FEW_SHOT_CLASSIFY_INPUT, ensure_ascii=False, indent=2)},
        {"role":"assistant","content": json.dumps(FEW_SHOT_CLASSIFY_OUTPUT, ensure_ascii=False, indent=2)},
        {"role":"user","content": json.dumps(classify_payload, ensure_ascii=False, indent=2)}
    ]

def _merge_classification(fields: List[FieldInfo], classify_json: Dict[str, Any]) -> None:
    by_key = {f.shape_key: f for f in fields}
    for item in classify_json.get("classification", []):
        sk = item.get("shape_key")
        f = by_key.get(sk)
        if not f:
            continue
        f.role = item.get("role", f.role)
        f.preferred_style = item.get("preferred_style", f.preferred_style)
        f.do_not_edit = bool(item.get("do_not_edit", f.do_not_edit))
        f.coherence_group = int(item.get("coherence_group", f.coherence_group))

def _build_schema_payload(user_prompt: str, fields: List[FieldInfo], slide_scope: str) -> Dict[str, Any]:
    """
    Build the enriched schema payload that the model will see.
    """
    flist = []
    for f in fields:
        flist.append({
            "shape_key": f.shape_key,
            "role": f.role,
            "name": f.name,
            "placeholder": f.placeholder,
            "path": f.path,
            "current_text_preview": f.text_preview,
            "char_capacity": f.char_capacity,
            "line_capacity": f.line_capacity,
            "preferred_style": f.preferred_style,
            "do_not_edit": f.do_not_edit,
            "coherence_group": f.coherence_group
        })
    return {
        "task": "Plan and then write content for fields.",
        "slide_scope": slide_scope,
        "user_prompt": user_prompt,
        "fields": flist
    }


def _messages_for_plan(schema_payload: Dict[str, Any], vision_uris: Optional[List[str]], model_supports_vision: bool) -> List[Dict[str, Any]]:
    """
    Build messages for the PLANNING pass.
    Optionally attach slide image(s) to help infer hierarchy.
    """
    msgs: List[Dict[str, Any]] = [
        {"role": "system", "content": SYSTEM_PLAN},
        # Few-shot example: schema + plan
        {"role": "user", "content": json.dumps(FEW_SHOT_SCHEMA, ensure_ascii=False, indent=2)},
        {"role": "assistant", "content": json.dumps(FEW_SHOT_PLAN, ensure_ascii=False, indent=2)},
    ]
    # Primary prompt (with optional vision attachments if model supports & provided)
    if model_supports_vision and vision_uris:
        # Use the new multi-part content format: list of text + image_url parts
        msgs.append({
            "role": "user",
            "content": [
                {"type": "text", "text": json.dumps(schema_payload, ensure_ascii=False, indent=2)},
                *[{"type": "image_url", "image_url": {"url": uri}} for uri in vision_uris]
            ]
        })
    else:
        msgs.append({"role": "user", "content": json.dumps(schema_payload, ensure_ascii=False, indent=2)})
    return msgs


def _messages_for_write(schema_payload: Dict[str, Any], plan_payload: Dict[str, Any],
                        vision_uris: Optional[List[str]], model_supports_vision: bool) -> List[Dict[str, Any]]:
    """
    Build messages for the WRITING pass.
    """
    msgs: List[Dict[str, Any]] = [
        {"role": "system", "content": SYSTEM_WRITE},
        # Few-shot: schema + write result (keep tiny)
        {"role": "user", "content": json.dumps(FEW_SHOT_SCHEMA, ensure_ascii=False, indent=2)},
        {"role": "assistant", "content": json.dumps(FEW_SHOT_WRITE, ensure_ascii=False, indent=2)},
    ]
    user_combo = {
    "schema": schema_payload,  # includes current_text_preview
    "plan": plan_payload       # includes reuse_decision, must_keep_phrases
    }
    if model_supports_vision and vision_uris:
        msgs.append({
            "role": "user",
            "content": [
                {"type": "text", "text": json.dumps(user_combo, ensure_ascii=False, indent=2)},
                *[{"type": "image_url", "image_url": {"url": uri}} for uri in vision_uris]
            ]
        })
    else:
        msgs.append({"role": "user", "content": json.dumps(user_combo, ensure_ascii=False, indent=2)})
    return msgs


# =========================
# Strict length post-processing
# =========================

def _normalize_bullets(text: str) -> str:
    """
    Ensure one bullet per line; remove trailing punctuation; strip whitespace.
    If it looks like a paragraph, leave it as-is.
    """
    lines = text.splitlines()
    if len(lines) <= 1:
        return text.strip()
    norm = []
    for ln in lines:
        s = ln.strip()
        # Remove leading bullet symbols to unify, then re-add a standard bullet
        s = s.lstrip("-•* \t")
        # Drop trailing punctuation for bullets
        if s.endswith((".", ";", ",")):
            s = s[:-1]
        norm.append("• " + s.strip())
    return "\n".join(norm)


def _truncate_lines(text: str, max_lines: int) -> str:
    lines = text.splitlines()
    if len(lines) <= max_lines:
        return text
    return "\n".join(lines[:max_lines])


def _truncate_chars(text: str, max_chars: int) -> str:
    if len(text) <= max_chars:
        return text
    # Try hard-cut at whitespace near the boundary
    cut = max_chars
    for back in range(0, min(20, max_chars)):
        if text[max_chars - back:max_chars - back + 1].isspace():
            cut = max_chars - back
            break
    return text[:cut].rstrip()


def enforce_capacities(mapping_items: List[Dict[str, str]], fields_by_key: Dict[str, FieldInfo]) -> List[Dict[str, str]]:
    """
    Trim and normalize texts to fit declared capacities.
    """
    out = []
    for item in mapping_items:
        sk = item.get("shape_key")
        txt = item.get("new_text", "")
        f = fields_by_key.get(sk)
        if not f:
            out.append(item)
            continue

        # Normalize bullets if appropriate
        if f.preferred_style in ("table_cell", "table_header"):
            txt = _normalize_bullets(txt)

        elif f.preferred_style == "bullets":
            lines = [ln.strip().rstrip(";,.") for ln in txt.splitlines() if ln.strip()]
            txt = "\n".join(lines)

        # Apply conservative caps (allow slight overflow per system rule)
        max_chars = int(f.char_capacity * 1.15)
        max_lines = f.line_capacity + 1

        txt = _truncate_lines(txt, max_lines)
        txt = _truncate_chars(txt, max_chars)
        out.append({"shape_key": sk, "new_text": txt})
    return out


# =========================
# Apply mapping to PPTX
# =========================

from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_COLOR_TYPE

def _get_font_sample(paragraph):
    """
    Safely capture font settings from the paragraph/runs without assuming RGB color.
    """
    f = paragraph.runs[0].font if paragraph.runs else paragraph.font

    # Determine safe color info
    color_rgb = None
    theme_color = None
    try:
        c = f.color
        # c.type can be: MSO_COLOR_TYPE.RGB, SCHEME, AUTO, etc., or None
        ctype = getattr(c, "type", None)
        if ctype == MSO_COLOR_TYPE.RGB and getattr(c, "rgb", None) is not None:
            color_rgb = c.rgb
        elif ctype == MSO_COLOR_TYPE.SCHEME and getattr(c, "theme_color", None) is not None:
            theme_color = c.theme_color
        # else: leave both None (AUTO/None/other)
    except Exception:
        pass

    return {
        "name": getattr(f, "name", None),
        "size": getattr(f, "size", None),          # Pt or None
        "bold": getattr(f, "bold", None),
        "italic": getattr(f, "italic", None),
        "underline": getattr(f, "underline", None),
        "color_rgb": color_rgb,                    # bytes or None
        "theme_color": theme_color,                # MSO_THEME_COLOR enum or None
    }


def _apply_font(run, sample):
    """
    Apply captured font settings back to a run. Only set what we have.
    """
    rf = run.font
    if sample.get("name") is not None:
        rf.name = sample["name"]
    if sample.get("size") is not None:
        rf.size = sample["size"]
    if sample.get("bold") is not None:
        rf.bold = sample["bold"]
    if sample.get("italic") is not None:
        rf.italic = sample["italic"]
    if sample.get("underline") is not None:
        rf.underline = sample["underline"]

    # Color: prefer explicit RGB, else theme color, else leave as-is
    try:
        if sample.get("color_rgb") is not None:
            rf.color.rgb = sample["color_rgb"]
        elif sample.get("theme_color") is not None:
            # theme_color is an MSO_THEME_COLOR enum value
            rf.color.theme_color = sample["theme_color"]
    except Exception:
        # Some shapes/table styles lock color; ignore silently
        pass

from pptx.enum.text import MSO_AUTO_SIZE


def _disable_autofit(text_frame):
    try:
        text_frame.auto_size = MSO_AUTO_SIZE.NONE
    except Exception:
        pass

def _set_shape_text(shp, new_text: str, use_bullets: bool = False, bullet_level: int = 1):
    if not hasattr(shp, "text_frame") or not shp.text_frame:
        return

    tf = shp.text_frame
    _disable_autofit(tf)

    # base font from first paragraph
    tpl_p = tf.paragraphs[0] if tf.paragraphs else tf.add_paragraph()
    font_sample = _get_font_sample(tpl_p)

    # keep exactly one paragraph, drop the rest
    while len(tf.paragraphs) > 1:
        p = tf.paragraphs[-1]
        tf._element.remove(p._p)

    lines = [ln.strip() for ln in new_text.splitlines()] or [""]

    # first paragraph
    p0 = tf.paragraphs[0]
    # first line
    txt0 = lines[0]
    if use_bullets and not txt0.startswith("\t"):
        txt0 = "  " + txt0
    _emit_runs_with_markup(p0, txt0, font_sample)
    _set_paragraph_bullets(p0, on=use_bullets, level=1)
    _set_bullet_indents(p0, left_pt=24, gap_pt=2)

    # remaining lines
    for ln in lines[1:]:
        if use_bullets and not ln.startswith("\t"):
            ln = "  " + ln
        p = tf.add_paragraph()
        _emit_runs_with_markup(p, ln, font_sample)
        _set_paragraph_bullets(p, on=use_bullets, level=1)
        _set_bullet_indents(p, left_pt=24, gap_pt=100)


def apply_mapping_to_slide(slide, mapping: Dict[str, str], slide_index: int, fields_by_key: Dict[str, FieldInfo]):
    """
    Apply shape_key -> text mapping to a single slide.
    Supports text boxes, table cells, and notes.
    """
    shp_by_id: Dict[int, BaseShape] = {}
    tables: Dict[int, Table] = {}

    def collect(container):
        for shp in container.shapes:
            if shp.shape_type == MSO_SHAPE_TYPE.GROUP:
                collect(shp)
            else:
                shp_by_id[shp.shape_id] = shp
                if shp.shape_type == MSO_SHAPE_TYPE.TABLE:
                    tables[shp.shape_id] = shp.table

    collect(slide)

    for shape_key, text in mapping.items():
        if shape_key == f"s{slide_index}_notes":
            try:
                slide.notes_slide.notes_text_frame.text = text
            except Exception:
                pass
            continue

        if not shape_key.startswith(f"s{slide_index}_"):
            continue

        if "_c(" in shape_key:
            # Table cell: s{slide_index}_{shape_id}_c(r,c)
            try:
                prefix, cell = shape_key.split("_c(")
                cell = cell.rstrip(")")
                r, c = map(int, cell.split(","))
                shp_id = int(prefix.split("_")[1])
                tbl = tables.get(shp_id)
                if tbl is None:
                    continue
                tbl.cell(r, c).text = text
            except Exception:
                continue
        else:
            # Text box / placeholder
            try:
                shp_id = int(shape_key.split("_")[1])
            except Exception:
                continue
            shp = shp_by_id.get(shp_id)
            if shp is None:
                continue
            if hasattr(shp, "has_text_frame") and shp.has_text_frame:
                fi = fields_by_key.get(shape_key)
                use_bullets = bool(fi and fi.preferred_style == "bullets")
                _set_shape_text(shp, text, use_bullets=use_bullets, bullet_level=1)
            # if hasattr(shp, "has_text_frame") and shp.has_text_frame:
            #     _set_shape_text(shp, text)


# =========================
# Vision: Export slide PNGs
# =========================

def export_slide_images_with_com(pptx_path: str, out_dir: str) -> List[str]:
    """
    Use PowerPoint COM to export each slide as PNG.
    - Avoids Application.Visible changes (causes COM error in PP).
    - Minimizes window and disables alerts.
    - Returns ordered list of exported PNG paths.
    """
    if not _HAS_WIN32:
        raise RuntimeError("win32com is not available; install pywin32 or disable --vision.")

    _ensure_dir(out_dir)
    import win32com.client as win32
    from pywintypes import com_error

    # PowerPoint constants (avoid early-binding): 2 == ppWindowMinimized, 0 == msoFalse
    PP_WINDOW_MINIMIZED = 2

    app = win32.Dispatch("PowerPoint.Application")
    try:
        # DO NOT set app.Visible = False (causes the error)
        app.DisplayAlerts = 0  # suppress prompts
        app.WindowState = PP_WINDOW_MINIMIZED

        pres = app.Presentations.Open(
            os.path.abspath(pptx_path),
            ReadOnly=True,
            Untitled=False,
            WithWindow=False,  # headless
        )
        try:
            pres.Export(os.path.abspath(out_dir), "PNG")
        finally:
            pres.Close()

        # Collect exported files (Slide1.PNG, Slide2.PNG, ...)
        paths = []
        # We don't rely on pres.Slides.Count after close; glob instead.
        for name in sorted(os.listdir(out_dir)):
            if name.lower().startswith("slide") and name.lower().endswith(".png"):
                paths.append(os.path.join(out_dir, name))
        return paths

    except com_error as e:
        # Re-raise with a clearer hint
        raise RuntimeError(
            f"PowerPoint export failed: {e}. "
            "Tip: keep Application.Visible untouched; ensure Office is installed."
        )
    finally:
        # Always quit the app
        try:
            app.Quit()
        except Exception:
            pass



# =========================
# Orchestration
# =========================

def process_pptx(
    input_path: str,
    output_path: str,
    user_prompt: str,
    slide_index: Optional[int],
    model: str = "gpt-4o-mini",
    debug: bool = False,
    debug_dir: Optional[str] = None,
    strict_length: bool = True,
    vision: bool = False,
    vision_dir: Optional[str] = None,
) -> Dict[str, Any]:
    """
    Main entry point. Returns a dict with metadata, prompt/response objects (if debug),
    and the final field mapping.
    """
    prs = Presentation(input_path)
    indices = [slide_index] if slide_index is not None else list(range(len(prs.slides)))

    # Extract (neutral) fields
    all_fields = []
    for si in indices:
        all_fields.extend(_extract_fields_from_slide(prs.slides[si], si))

    # --- PASS 0: CLASSIFY ---
    classify_payload = _build_classify_payload(all_fields)
    classify_msgs = _messages_for_classify(classify_payload)
    classify_json = _call_openai_json(model=model, messages=classify_msgs, temperature=0.1)

    # Merge inferred role/style/do_not_edit/coherence_group into FieldInfo
    _merge_classification(all_fields, classify_json)

    # Proceed to PLAN/WRITE with inferred metadata
    fields_by_key = {f.shape_key: f for f in all_fields}
    schema_payload = _build_schema_payload(
        user_prompt=user_prompt,
        fields=all_fields,
            slide_scope=("single-slide" if slide_index is not None else "multi-slide")
    )

    # Optional: export slide PNG(s) and make data URIs for a vision-capable model
    vision_uris: Optional[List[str]] = None
    model_supports_vision = "gpt-4o" in model or "gpt-4.1" in model or "omni" in model  # heuristic
    if vision and model_supports_vision:
        # Export images
        out_dir = vision_dir or os.path.join(os.path.dirname(os.path.abspath(output_path)) or ".", "_vision")
        _ensure_dir(out_dir)
        pngs = export_slide_images_with_com(input_path, out_dir)
        # If specific slide only, select that one
        if slide_index is not None:
            idx = slide_index + 1  # PowerPoint names start at 1
            pngs = [p for p in pngs if os.path.basename(p).lower() == f"slide{idx}.png".lower()]
        # Convert to data URIs for embedding
        vision_uris = [_b64_data_uri(p) for p in pngs] if pngs else None

    # Debug setup
    dd = debug_dir or os.path.dirname(os.path.abspath(output_path)) or "."
    if debug:
        _ensure_dir(dd)
        with open(os.path.join(dd, "schema_payload.json"), "w", encoding="utf-8") as f:
            json.dump(schema_payload, f, indent=2, ensure_ascii=False)

    # -------- PASS A: PLAN --------
    plan_messages = _messages_for_plan(schema_payload, vision_uris, model_supports_vision)
    plan_json = _call_openai_json(model=model, messages=plan_messages, temperature=0.2)
    if debug:
        with open(os.path.join(dd, "plan_response.json"), "w", encoding="utf-8") as f:
            json.dump(plan_json, f, indent=2, ensure_ascii=False)

    # -------- PASS B: WRITE --------
    write_messages = _messages_for_write(schema_payload, plan_json, vision_uris, model_supports_vision)
    write_json = _call_openai_json(model=model, messages=write_messages, temperature=0.2)
    # After `write_json` and before post-processing
    plan_by_key = {p["shape_key"]: p for p in plan_json.get("per_field_intent", [])}
    mapping_items = write_json.get("mapping", [])

    # Fill in "keep" cases if the model didn’t
    final_items = []
    for item in mapping_items:
        sk = item.get("shape_key")
        txt = item.get("new_text", "")
        plan = plan_by_key.get(sk)
        if plan and plan.get("reuse_decision") == "keep":
            # inject preview if writer didn’t return it
            preview = next((f["current_text_preview"]
                            for f in schema_payload["fields"] if f["shape_key"] == sk), "")
            if preview:
                txt = preview
        final_items.append({"shape_key": sk, "new_text": txt})

    mapping_items = final_items

    # -------- Post-processing (strict length) --------
    if strict_length:
        mapping_items = enforce_capacities(mapping_items, fields_by_key)

    # Group by slide and apply
    map_by_slide: Dict[int, Dict[str, str]] = {}
    for item in mapping_items:
        sk = item.get("shape_key", "")
        txt = item.get("new_text", "")
        try:
            si = int(sk.split("_")[0].lstrip("s"))
        except Exception:
            continue
        map_by_slide.setdefault(si, {})[sk] = txt

    for si in indices:
        apply_mapping_to_slide(prs.slides[si], map_by_slide.get(si, {}), si, fields_by_key)

    prs.save(output_path)

    result = {
        "output_path": output_path,
        "slides_processed": indices,
        "fields_count": len(all_fields),
        "mapping": mapping_items,
        "used_vision": bool(vision_uris),
    }
    if debug:
        result.update({
            "schema_payload": schema_payload,
            "plan_response": plan_json,
            "write_response": write_json,
            "vision_images": vision_uris,
        })
    return result


# =========================
# CLI
# =========================

def parse_args():
    p = argparse.ArgumentParser(description="Map new content onto PPTX using a two-pass LLM with optional vision and strict length control.")
    p.add_argument("--input", required=True, help="Path to input .pptx")
    p.add_argument("--output", required=True, help="Path to save updated .pptx")
    p.add_argument("--prompt", required=True, help="Story/prompt to map (quoted)")
    p.add_argument("--slide-index", type=int, default=None, help="Slide index (0-based). Omit for all slides.")
    p.add_argument("--model", default="gpt-4o-mini", help="OpenAI model (vision-capable models work best)")
    p.add_argument("--debug", action="store_true", help="Dump schema/plan/write JSON payloads")
    p.add_argument("--debug-dir", default=None, help="Directory for debug files (defaults next to --output)")
    p.add_argument("--strict-length", action="store_true", help="Enforce capacities post-generation")
    p.add_argument("--vision", action="store_true", help="Export slide PNG(s) via PowerPoint and attach to the model (Windows only)")
    p.add_argument("--vision-dir", default=None, help="Directory for exported PNGs")
    return p.parse_args()


def main():
    import sys
    args = parse_args() if len(sys.argv) > 1 else None

    if args:  # normal CLI usage
        info = process_pptx(
            input_path=args.input,
            output_path=args.output,
            user_prompt=args.prompt,
            slide_index=args.slide_index,
            model=args.model,
            debug=args.debug,
            debug_dir=args.debug_dir,
            strict_length=args.strict_length,
            vision=args.vision,
            vision_dir=args.vision_dir,
        )
    else:  # 🚀 direct example run if no CLI args are provided
        info = process_pptx(
            input_path="input2.pptx",
            output_path="output_mapped.pptx",
            user_prompt="Perform a SWOT analysis of the door closer portfolio of dormakaba; incorporate modularization as an opportunity",
            slide_index=0,            # pick the first slide
            model="gpt-4o-mini",      # or "gpt-4o" if you want vision support
            debug=True,
            strict_length=True,
            vision=False              # set True if you want to attach slide PNGs (Windows only)
        )

    print(json.dumps(info, indent=2, ensure_ascii=False))


if __name__ == "__main__":
    main()
