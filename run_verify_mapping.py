"""
Verify that a mapping's shape_keys match shapes in a given PPTX, and report coverage.
Use this to diagnose why text may not be applied.
"""
from __future__ import annotations
import json, os
from typing import Dict, Set
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

# ====== Edit me ======
PPTX_PATH: str = r"output_mapped.pptx"   # or the source template path
MAPPING_JSON: str = r"_dbg\final_mapping.json"  # or _dbg\write_response.json (set key to 'mapping')
MAPPING_KEY: str = "mapping"  # for write_response.json use "mapping"
# =====================


def collect_shape_ids(slide) -> Set[int]:
    out: Set[int] = set()
    def walk(container):
        for shp in container.shapes:
            if shp.shape_type == MSO_SHAPE_TYPE.GROUP:
                walk(shp)
            else:
                out.add(shp.shape_id)
    walk(slide)
    return out


def main():
    if not os.path.exists(PPTX_PATH):
        raise FileNotFoundError(os.path.abspath(PPTX_PATH))
    if not os.path.exists(MAPPING_JSON):
        raise FileNotFoundError(os.path.abspath(MAPPING_JSON))

    with open(MAPPING_JSON, "r", encoding="utf-8") as f:
        data = json.load(f)
    raw = data if isinstance(data, list) else data.get(MAPPING_KEY, [])
    mapping_list = raw if isinstance(raw, list) else []
    # Normalize mapping list to [{"shape_key":..., "new_text":...}, ...]
    mapping: list[dict] = []
    for it in mapping_list:
        if not isinstance(it, dict):
            continue
        if "shape_key" in it and "new_text" in it:
            mapping.append({"shape_key": it.get("shape_key"), "new_text": it.get("new_text", "")})
        elif len(it) == 1:
            k = next(iter(it.keys()))
            v = it[k]
            if isinstance(k, str) and k.startswith("s") and "_" in k:
                mapping.append({"shape_key": k, "new_text": v})
    if not mapping:
        print("[verify] mapping empty or invalid")
        return

    prs = Presentation(PPTX_PATH)
    # Build per-slide id sets
    ids_by_slide = {i: collect_shape_ids(sl) for i, sl in enumerate(prs.slides)}

    total = 0
    matched = 0
    missing: Dict[str, str] = {}
    for item in mapping:
        if not isinstance(item, dict):
            continue
        sk = item.get("shape_key")
        if not isinstance(sk, str):
            continue
        try:
            si_str, rest = sk.split("_", 1)
            si = int(si_str.lstrip("s"))
            shp_id = int(rest.split("_c(")[0])
        except Exception:
            continue
        total += 1
        idset = ids_by_slide.get(si, set())
        if shp_id in idset:
            matched += 1
        else:
            missing[sk] = f"slide {si} id {shp_id} not found"

    print(f"[verify] items: {total}, matched: {matched}, missing: {len(missing)}")
    for k, v in list(missing.items())[:10]:
        print("[verify]  -", k, "->", v)


if __name__ == "__main__":
    main()
