from __future__ import annotations
import os, json
from dataclasses import dataclass
from typing import Any, Dict, List, Optional, Tuple

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.shapes.base import BaseShape
from pptx.table import Table
from pptx.enum.text import MSO_AUTO_SIZE
from pptx.enum.dml import MSO_COLOR_TYPE

# ---- Logging ----
def _log(msg: str) -> None:
    try:
        if os.getenv("SLIDEGEN_VERBOSE", "1").lower() not in ("0", "false", "no"):
            print(f"[engine] {msg}")
    except Exception:
        pass

# ---- Data model ----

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
    char_capacity: int
    line_capacity: int
    preferred_style: str
    do_not_edit: bool
    coherence_group: int
    extra: Dict[str, Any]


# ---- Extraction helpers ----

def _shape_bbox_path(shp: BaseShape) -> str:
    try:
        left, top, width, height = shp.left, shp.top, shp.width, shp.height

        def bucket(v, total):
            r = v / total if total else 0
            return 0 if r < 0.34 else (1 if r < 0.67 else 2)

        col = bucket(left, left + width)
        row = bucket(top, top + height)
        return f"{['left','center','right'][col]}-{['top','mid','bottom'][row]}"
    except Exception:
        return "unknown"


def _shape_role(shp: BaseShape) -> Tuple[str, Optional[str]]:
    placeholder = None
    try:
        if getattr(shp, "is_placeholder", False) and getattr(shp, "placeholder_format", None):
            phf = shp.placeholder_format
            placeholder = str(getattr(phf, "type", None))
            if placeholder and "TITLE" in placeholder:
                return "title", placeholder
            if placeholder and "SUBTITLE" in placeholder:
                return "subtitle", placeholder
            if placeholder and "FOOTER" in placeholder:
                return "footer", placeholder
        nm = (getattr(shp, "name", "") or "").lower()
        if "title" in nm:
            return "title", placeholder
        if "subtitle" in nm:
            return "subtitle", placeholder
        if "footer" in nm:
            return "footer", placeholder
    except Exception:
        pass
    return "unknown", placeholder


def _iter_text_shapes(container):
    for shp in container.shapes:
        if shp.shape_type == MSO_SHAPE_TYPE.GROUP:
            for sub in _iter_text_shapes(shp):
                yield sub
        elif hasattr(shp, "has_text_frame") and shp.has_text_frame:
            yield shp
        elif shp.shape_type == MSO_SHAPE_TYPE.TABLE:
            yield shp


def _estimate_capacity(shp: BaseShape) -> Tuple[int, int]:
    try:
        in2 = (shp.width / EMU_PER_INCH) * (shp.height / EMU_PER_INCH)
        char_capacity = max(20, int(55 * in2))
        line_capacity = max(1, int(char_capacity / 40))
        return char_capacity, line_capacity
    except Exception:
        return 120, 4


def _preferred_style(role: str, name: Optional[str]) -> str:
    nm = (name or "").lower()
    if role == "title":
        return "action_title"
    if role == "subtitle":
        return "caption"
    if role == "table_cell":
        return "table_header" if "header" in nm else "table_cell"
    if role == "notes":
        return "notes"
    return "textfield"


def extract_fields(input_pptx: str, indices: Optional[List[int]] = None) -> List[FieldInfo]:
    prs = Presentation(input_pptx)
    indices = indices or list(range(len(prs.slides)))
    out: List[FieldInfo] = []
    for si in indices:
        slide = prs.slides[si]
        for shp in _iter_text_shapes(slide):
            if shp.shape_type == MSO_SHAPE_TYPE.TABLE:
                tbl: Table = shp.table
                for r, row in enumerate(tbl.rows):
                    for c, cell in enumerate(row.cells):
                        # Only catalogue cells that already have visible text
                        cell_text = cell.text or ""
                        if not cell_text.strip():
                            continue
                        char_cap, line_cap = _estimate_capacity(shp)
                        out.append(
                            FieldInfo(
                                shape_key=f"s{si}_{shp.shape_id}_c({r},{c})",
                                slide_index=si,
                                shape_id=shp.shape_id,
                                role="table_cell",
                                placeholder=None,
                                name=getattr(shp, "name", None),
                                path=_shape_bbox_path(shp),
                                text_preview=cell_text[:140],
                                char_capacity=char_cap,
                                line_capacity=line_cap,
                                preferred_style=_preferred_style(
                                    "table_cell", getattr(shp, "name", None)
                                ),
                                do_not_edit=False,
                                coherence_group=2,
                                extra={"row": r, "col": c},
                            )
                        )
            else:
                role, placeholder = _shape_role(shp)
                text = shp.text_frame.text if shp.has_text_frame else ""
                # Only catalogue shapes that already have placeholder/content text
                if not (text or "").strip():
                    continue
                char_cap, line_cap = _estimate_capacity(shp)
                out.append(
                    FieldInfo(
                        shape_key=f"s{si}_{shp.shape_id}",
                        slide_index=si,
                        shape_id=shp.shape_id,
                        role=role,
                        placeholder=placeholder,
                        name=getattr(shp, "name", None),
                        path=_shape_bbox_path(shp),
                        text_preview=text[:140],
                        char_capacity=char_cap,
                        line_capacity=line_cap,
                        preferred_style=_preferred_style(
                            role, getattr(shp, "name", None)
                        ),
                        do_not_edit=(role == "footer"),
                        coherence_group=(1 if role in ("title", "subtitle") else 2),
                        extra={},
                    )
                )
        try:
            notes = slide.notes_slide.notes_text_frame.text
            if notes and notes.strip():
                out.append(
                    FieldInfo(
                        shape_key=f"s{si}_notes",
                        slide_index=si,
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
                        extra={},
                    )
                )
        except Exception:
            pass
    return out


# ---- OpenAI glue ----

def _openai_client():
    try:
        from openai import OpenAI
    except Exception:
        raise RuntimeError("openai SDK missing. pip install openai")
    key = os.getenv("OPENAI_API_KEY")
    if not key:
        raise RuntimeError("OPENAI_API_KEY is not set.")
    return OpenAI(api_key=key)


def chat_json(model: str, messages: List[Dict[str, Any]], temperature: float = 0.2) -> Dict[str, Any]:
    """Call OpenAI with json_object response_format, ensuring 'json' is in messages.

    Some API deployments require the literal word 'json' in the messages when
    using response_format={"type":"json_object"}. We prepend a system preamble
    to satisfy this requirement without changing upstream prompts.
    """
    client = _openai_client()
    preamble = {
        "role": "system",
        "content": "Respond with a single json object only. No prose. Return JSON.",
    }
    msgs = [preamble] + list(messages or [])
    resp = client.chat.completions.create(
        model=model,
        temperature=temperature,
        response_format={"type": "json_object"},
        messages=msgs,
    )
    return json.loads(resp.choices[0].message.content)


# ---- Prompts ----

SYSTEM_CLASSIFY = (
    "You are a slide layout analyst.\n"
    "Infer per-field metadata from preview text and geometry. Return ONLY JSON as {\"classification\":[...]}."
)

SYSTEM_PLAN = (
    "You are a presentation content architect. Plan content per field and provide per_field_intent and field_labels."
)

SYSTEM_WRITE = (
    "You are a presentation writer. Write final text per field based on plan and schema. Return ONLY {\"mapping\":[...]}."
)


def build_classify_messages(fields: List[FieldInfo]) -> List[Dict[str, Any]]:
    payload = {
        "fields": [
            {
                "shape_key": f.shape_key,
                "name": f.name,
                "placeholder": f.placeholder,
                "path": f.path,
                "current_text_preview": f.text_preview,
                "extra": f.extra,
            }
            for f in fields
        ]
    }
    return [
        {"role": "system", "content": SYSTEM_CLASSIFY},
        {"role": "user", "content": json.dumps(payload, ensure_ascii=False)},
    ]


def _coerce_json(val: Any) -> Any:
    if isinstance(val, str):
        try:
            import json as _json
            return _json.loads(val)
        except Exception:
            return val
    return val


def merge_classification(fields: List[FieldInfo], classify_json: Dict[str, Any]) -> None:
    by_key = {f.shape_key: f for f in fields}
    cj = _coerce_json(classify_json) or {}
    classification = cj.get("classification") if isinstance(cj, dict) else None
    classification = _coerce_json(classification)
    if isinstance(classification, dict):
        classification = [classification]
    if not isinstance(classification, list):
        return
    for item in classification:
        if not isinstance(item, dict):
            # Skip unexpected items like strings
            continue
        sk = item.get("shape_key")
        if not sk:
            continue
        f = by_key.get(sk)
        if not f:
            continue
        f.role = item.get("role", f.role)
        f.preferred_style = item.get("preferred_style", f.preferred_style)
        try:
            f.do_not_edit = bool(item.get("do_not_edit", f.do_not_edit))
        except Exception:
            pass
        try:
            f.coherence_group = int(item.get("coherence_group", f.coherence_group))
        except Exception:
            pass


def _ensure_list_of_dicts(val: Any) -> List[Dict[str, Any]]:
    v = _coerce_json(val)
    if isinstance(v, dict):
        return [v]
    if isinstance(v, list):
        return [x for x in v if isinstance(_coerce_json(x), dict)]
    return []


def _build_schema_payload(user_prompt: str, fields: List[FieldInfo], slide_scope: str) -> Dict[str, Any]:
    flist = []
    for f in fields:
        flist.append(
            {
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
                "coherence_group": f.coherence_group,
            }
        )
    return {
        "task": "Plan and then write content for fields.",
        "slide_scope": slide_scope,
        "user_prompt": user_prompt,
        "fields": flist,
    }


def _dump_fields_debug(fields: List[FieldInfo]) -> None:
    try:
        _log(f"template fields: {len(fields)}")
        for f in fields:
            _log(
                " ".join(
                    [
                        f"key={f.shape_key}",
                        f"role={f.role}",
                        f"name={str(f.name) if f.name is not None else '-'}",
                        f"ph={str(f.placeholder) if f.placeholder is not None else '-'}",
                        f"path={f.path}",
                        f"cap={f.char_capacity}/{f.line_capacity}",
                    ]
                )
            )
    except Exception:
        pass


def _messages_for_plan(schema_payload: Dict[str, Any]) -> List[Dict[str, Any]]:
    return [
        {"role": "system", "content": SYSTEM_PLAN},
        {"role": "user", "content": json.dumps(schema_payload, ensure_ascii=False)},
    ]


def _messages_for_write(
    schema_payload: Dict[str, Any], plan_payload: Dict[str, Any]
) -> List[Dict[str, Any]]:
    combo = {"schema": schema_payload, "plan": plan_payload}
    return [
        {"role": "system", "content": SYSTEM_WRITE},
        {"role": "user", "content": json.dumps(combo, ensure_ascii=False)},
    ]


# ---- Post-processing (strict-length) ----

def _normalize_bullets(text: str) -> str:
    lines = text.splitlines()
    if len(lines) <= 1:
        return text.strip()
    out = []
    for ln in lines:
        s = ln.strip().lstrip("-â€¢* \t")
        if s.endswith((".", ";", ",")):
            s = s[:-1]
        out.append("â€¢ " + s.strip())
    return "\n".join(out)


def _truncate_lines(text: str, max_lines: int) -> str:
    lines = text.splitlines()
    return "\n".join(lines[:max_lines]) if len(lines) > max_lines else text


def _truncate_chars(text: str, max_chars: int) -> str:
    if len(text) <= max_chars:
        return text
    cut = max_chars
    for back in range(0, min(20, max_chars)):
        if text[max_chars - back : max_chars - back + 1].isspace():
            cut = max_chars - back
            break
    return text[:cut].rstrip()


def enforce_capacities(
    mapping: List[Dict[str, str]], schema_payload: Dict[str, Any]
) -> List[Dict[str, str]]:
    by_key = {f["shape_key"]: f for f in schema_payload["fields"]}
    out: List[Dict[str, str]] = []
    for item in mapping:
        sk = item["shape_key"]
        txt = item.get("new_text", "")
        f = by_key.get(sk)
        if not f:
            out.append(item)
            continue
        if f["preferred_style"] in ("bullets", "table_cell", "table_header"):
            txt = _normalize_bullets(txt)
        max_chars = int(f["char_capacity"] * 1.15)
        max_lines = f["line_capacity"] + 1
        txt = _truncate_lines(txt, max_lines)
        txt = _truncate_chars(txt, max_chars)
        out.append({"shape_key": sk, "new_text": txt})
    return out


# ---- Apply mapping ----

def _get_font_sample(paragraph):
    f = paragraph.runs[0].font if paragraph.runs else paragraph.font
    color_rgb = None
    theme_color = None
    try:
        c = f.color
        ctype = getattr(c, "type", None)
        if ctype == MSO_COLOR_TYPE.RGB and getattr(c, "rgb", None) is not None:
            color_rgb = c.rgb
        elif ctype == MSO_COLOR_TYPE.SCHEME and getattr(c, "theme_color", None) is not None:
            theme_color = c.theme_color
    except Exception:
        pass
    return {
        "name": getattr(f, "name", None),
        "size": getattr(f, "size", None),
        "bold": getattr(f, "bold", None),
        "italic": getattr(f, "italic", None),
        "underline": getattr(f, "underline", None),
        "color_rgb": color_rgb,
        "theme_color": theme_color,
    }


def _apply_font(run, sample):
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
    try:
        if sample.get("color_rgb") is not None:
            rf.color.rgb = sample["color_rgb"]
        elif sample.get("theme_color") is not None:
            rf.color.theme_color = sample["theme_color"]
    except Exception:
        pass


def _disable_autofit(tf):
    try:
        tf.auto_size = MSO_AUTO_SIZE.NONE
    except Exception:
        pass


def _set_shape_text(shp, new_text: str):
    if not hasattr(shp, "text_frame") or not shp.text_frame:
        return
    tf = shp.text_frame
    _disable_autofit(tf)
    tpl_p = tf.paragraphs[0] if tf.paragraphs else tf.add_paragraph()
    font_sample = _get_font_sample(tpl_p)
    original_level = tpl_p.level
    while len(tf.paragraphs) > 1:
        p = tf.paragraphs[-1]
        tf._element.remove(p._p)
    lines = new_text.splitlines() or [""]
    p0 = tf.paragraphs[0]
    p0.level = original_level
    for _ in range(len(p0.runs)):
        r = p0.runs[-1]
        r._r.getparent().remove(r._r)
    r0 = p0.add_run()
    _apply_font(r0, font_sample)
    r0.text = lines[0]
    for ln in lines[1:]:
        p = tf.add_paragraph()
        p.level = original_level
        r = p.add_run()
        _apply_font(r, font_sample)
        r.text = ln


def apply_mapping_to_slide(slide, mapping: Dict[str, str], slide_index: int):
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
            try:
                shp_id = int(shape_key.split("_")[1])
            except Exception:
                continue
            shp = shp_by_id.get(shp_id)
            if shp is None:
                continue
            if hasattr(shp, "has_text_frame") and shp.has_text_frame:
                _set_shape_text(shp, text)

def _collect_text_shapes(container):
    shapes: List[BaseShape] = []
    for shp in container.shapes:
        if shp.shape_type == MSO_SHAPE_TYPE.GROUP:
            shapes.extend(_collect_text_shapes(shp))
        elif hasattr(shp, "has_text_frame") and shp.has_text_frame:
            shapes.append(shp)
    return shapes

def apply_mapping_or_fallback(slide, mapping: Dict[str, str], slide_index: int, fallback_texts: List[str]) -> int:
    # First, check how many mapping entries actually match shapes on this slide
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

    matches = 0
    for shape_key in mapping.keys():
        if shape_key == f"s{slide_index}_notes":
            matches += 1
            continue
        if not shape_key.startswith(f"s{slide_index}_"):
            continue
        if "_c(" in shape_key:
            try:
                prefix, _ = shape_key.split("_c(")
                shp_id = int(prefix.split("_")[1])
                if shp_id in tables:
                    matches += 1
            except Exception:
                continue
        else:
            try:
                shp_id = int(shape_key.split("_")[1])
            except Exception:
                continue
            if shp_id in shp_by_id:
                matches += 1

    if matches > 0:
        apply_mapping_to_slide(slide, mapping, slide_index)
        return matches

    # Fallback: sequentially fill visible text shapes with provided texts
    txts = [t for t in (fallback_texts or []) if isinstance(t, str) and t.strip()]
    if not txts:
        return 0
    tshapes = _collect_text_shapes(slide)
    applied = 0
    idx = 0
    for shp in tshapes:
        _set_shape_text(shp, txts[min(idx, len(txts)-1)])
        idx += 1
        applied += 1
    return applied


# ---- End-to-end ----

def process_pptx(
    input_path: str,
    output_path: str,
    user_prompt: str,
    slide_index: Optional[int] = None,
    model: str = "gpt-4o-mini",
    strict_length: bool = True,
    vision: bool = False,
    vision_dir: Optional[str] = None,
    *,
    debug_dir: Optional[str] = None,
    skip_empty: bool = True,
    fallback_on_empty: bool = False,
) -> Dict[str, Any]:
    _log(f"open: {os.path.abspath(input_path)}")
    prs = Presentation(input_path)
    indices = [slide_index] if slide_index is not None else list(range(len(prs.slides)))
    all_fields: List[FieldInfo] = []
    for si in indices:
        _log(f"extract fields: slide {si}")
        all_fields.extend(extract_fields(input_path, indices=[si]))
    # Debug dump of fields discovered in the selected template
    _dump_fields_debug(all_fields)

    _log("classify fields")
    classify_payload_msgs = build_classify_messages(all_fields)
    classify_json = None
    # Try OpenAI first
    try:
        classify_json = chat_json(model, classify_payload_msgs)
    except Exception as e:
        _log(f"classify failed, considering debug fallback: {e}")
        if debug_dir:
            try:
                dbg_path = os.path.join(debug_dir, "classify_response.json")
                if os.path.exists(dbg_path):
                    with open(dbg_path, "r", encoding="utf-8") as f:
                        classify_json = json.load(f)
                        _log("using debug classify_response.json (fallback)")
            except Exception:
                pass
        if classify_json is None:
            classify_json = {"classification": []}
    if debug_dir:
        try:
            os.makedirs(debug_dir, exist_ok=True)
            with open(os.path.join(debug_dir, "classify_messages.json"), "w", encoding="utf-8") as f:
                import json as _json
                _json.dump(classify_payload_msgs, f, indent=2, ensure_ascii=False)
            with open(os.path.join(debug_dir, "classify_response.json"), "w", encoding="utf-8") as f:
                import json as _json
                _json.dump(classify_json, f, indent=2, ensure_ascii=False)
        except Exception:
            pass
    merge_classification(all_fields, classify_json)

    fields_by_key = {f.shape_key: f for f in all_fields}
    schema_payload = _build_schema_payload(
        user_prompt, all_fields, "single-slide" if slide_index is not None else "multi-slide"
    )
    if debug_dir:
        try:
            with open(os.path.join(debug_dir, "schema_payload.json"), "w", encoding="utf-8") as f:
                import json as _json
                _json.dump(schema_payload, f, indent=2, ensure_ascii=False)
        except Exception:
            pass

    _log("plan content")
    plan_msgs = _messages_for_plan(schema_payload)
    plan_json = None
    try:
        plan_json = chat_json(model, plan_msgs)
    except Exception as e:
        _log(f"plan failed, considering debug fallback: {e}")
        if debug_dir:
            try:
                dbg_path = os.path.join(debug_dir, "plan_response.json")
                if os.path.exists(dbg_path):
                    with open(dbg_path, "r", encoding="utf-8") as f:
                        plan_json = json.load(f)
                        _log("using debug plan_response.json (fallback)")
            except Exception:
                pass
        if plan_json is None:
            plan_json = {"per_field_intent": []}
    if debug_dir:
        try:
            with open(os.path.join(debug_dir, "plan_messages.json"), "w", encoding="utf-8") as f:
                import json as _json
                _json.dump(plan_msgs, f, indent=2, ensure_ascii=False)
            with open(os.path.join(debug_dir, "plan_response.json"), "w", encoding="utf-8") as f:
                import json as _json
                _json.dump(plan_json, f, indent=2, ensure_ascii=False)
        except Exception:
            pass

    _log("write mapping")
    write_msgs = _messages_for_write(schema_payload, plan_json)
    write_json = None
    try:
        write_json = chat_json(model, write_msgs)
    except Exception as e:
        _log(f"write failed, considering debug fallback: {e}")
        if debug_dir:
            try:
                dbg_path = os.path.join(debug_dir, "write_response.json")
                if os.path.exists(dbg_path):
                    with open(dbg_path, "r", encoding="utf-8") as f:
                        write_json = json.load(f)
                        _log("using debug write_response.json (fallback)")
            except Exception:
                pass
        if write_json is None:
            write_json = {"mapping": []}
    if debug_dir:
        try:
            with open(os.path.join(debug_dir, "write_messages.json"), "w", encoding="utf-8") as f:
                import json as _json
                _json.dump(write_msgs, f, indent=2, ensure_ascii=False)
            with open(os.path.join(debug_dir, "write_response.json"), "w", encoding="utf-8") as f:
                import json as _json
                _json.dump(write_json, f, indent=2, ensure_ascii=False)
        except Exception:
            pass

    plan_items = _ensure_list_of_dicts(_coerce_json(plan_json).get("per_field_intent") if isinstance(_coerce_json(plan_json), dict) else None)
    plan_by_key = {p.get("shape_key"): p for p in plan_items if isinstance(p, dict)}

    # Normalize writer mapping: support either [{"shape_key":"...","new_text":"..."}, ...]
    # or [{"s0_5":"Text"}, {"s0_7":"Text"}, ...] as seen in write_response.json
    raw_mapping = _coerce_json(write_json).get("mapping") if isinstance(_coerce_json(write_json), dict) else None
    writer_items_raw = raw_mapping if isinstance(raw_mapping, list) else []
    writer_items: List[Dict[str, Any]] = []
    for it in writer_items_raw:
        if not isinstance(it, dict):
            continue
        # Support multiple common keys for text payload from different prompt shapes
        if "shape_key" in it:
            txt = None
            for key in ("new_text", "text", "value", "content", "current_text"):
                if key in it:
                    txt = it.get(key)
                    break
            if txt is None:
                # Some models might nest as {"shape_key":"...","payload":{"text":"..."}}
                payload = it.get("payload")
                if isinstance(payload, dict):
                    for key in ("new_text", "text", "value", "content", "current_text"):
                        if key in payload:
                            txt = payload.get(key)
                            break
            writer_items.append({"shape_key": it.get("shape_key"), "new_text": txt if isinstance(txt, str) else str(txt) if txt is not None else ""})
            continue
        # single-entry dict variant {"s0_5": "Text"}
        if len(it) == 1:
            k = next(iter(it.keys()))
            v = it[k]
            if isinstance(k, str) and k.startswith("s") and "_" in k:
                writer_items.append({"shape_key": k, "new_text": v})

    # Direct mapping with optional empty handling
    mapping_items: List[Dict[str, str]] = []
    for it in writer_items:
        sk = it.get("shape_key")
        txt = it.get("new_text", "")
        if not isinstance(sk, str):
            continue
        if not (isinstance(txt, str) and txt.strip()):
            if skip_empty:
                # drop this item so we don't blank content
                continue
            if fallback_on_empty:
                txt = user_prompt
        mapping_items.append({"shape_key": sk, "new_text": str(txt)})

    # Apply mapping by shape_key; if nothing matches on a slide, fallback to sequential fill
    if strict_length:
        _log("enforce capacities")
        mapping_items = enforce_capacities(mapping_items, schema_payload)

    # Log mapping preview
    try:
        _log(f"writer mapping items (normalized): {len(mapping_items)}")
        for it in mapping_items[: min(10, len(mapping_items))]:
            prev = str(it['new_text'])[:60].replace('\n', ' / ')
            _log(f" map {it['shape_key']} -> {prev}")
    except Exception:
        pass

    # Build a dict for fast lookup per slide
    mapping_by_slide: Dict[int, Dict[str, str]] = {}
    fallback_texts_by_slide: Dict[int, List[str]] = {}
    for it in mapping_items:
        sk = it["shape_key"]
        try:
            s_idx = int(sk.split("_")[0].lstrip("s"))
        except Exception:
            continue
        mapping_by_slide.setdefault(s_idx, {})[sk] = it["new_text"]
        fallback_texts_by_slide.setdefault(s_idx, []).append(it["new_text"])

    for si in indices:
        slide = prs.slides[si]
        applied = apply_mapping_or_fallback(
            slide,
            mapping_by_slide.get(si, {}),
            si,
            fallback_texts_by_slide.get(si, []),
        )
        _log(f"applied items on slide {si}: {applied}")

    _log(f"save: {os.path.abspath(output_path)}")
    prs.save(output_path)
    return {
        "output_path": output_path,
        "slides_processed": indices,
        "fields_count": len(all_fields),
        "mapping": mapping_items,
        "used_vision": False,
    }


