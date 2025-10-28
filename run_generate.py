"""
Editable script to generate a single slide from a prompt using an ingested template.
Open this file in VSCode, tweak the variables below, then Run.
"""
from __future__ import annotations
import os
from typing import Optional
from dotenv import load_dotenv

from slidegen.generator import generate_single_slide

# Load environment variables from .env file
load_dotenv()


# ====== Edit me ======
PROMPT: str = """Generate a SWOT analysis slide about the following results. 

GEA SWOT

Strengths
Global Scale and Integration

Evidence: 150+ countries, DairyNet syncs feeding/milking (GEA Report 2023).
Impact: Enables 20-30% efficiency, high retention.
Sustainability Edge

Evidence: F4500 ecolabel, 48% less water (Sustainability Report 2023).
Impact: Aligns with EU Green Deal, attracts premium buyers.


Weaknesses

Cost Barriers

Evidence: €150K+ entry, limits small farms (Dairy Industries 2024).
Risk: Slower market penetration in emerging regions.

Digital Dependency

Evidence: Wi-Fi required for full ops (Product Docs 2024).
Risk: Downtime in remote areas, 5-10% adoption hurdle.
Opportunities
Asia-Pacific Expansion

Rationale: Urbanization driving large herds (MarketsandMarkets 2024).
Potential: 4% revenue growth via pilots.
AI Partnerships

Rationale: CattleEye acquisition for predictive health (2024 news).
Potential: 10-15% yield uplift integration.
Threats
Intense Competition

Source: DeLaval/Lely ecosystems (Grand View 2024).
Severity: Share erosion if integration lags.
Supply Chain Volatility

Source: Inflation, chip shortages (GEA Investor 2024).
Severity: Margin pressure to 14.5%.

"""
LIB_DIR: str = "library"
TEMPLATE_ID: Optional[str] = None  # set to a specific id from library/index.json or leave None to auto-select
OUTPUT_PATH: str = "output_mapped.pptx"
MODEL: str = "gpt-4o-mini"
STRICT_LENGTH: bool = True
# Debug and behavior controls
DEBUG_DIR: Optional[str] = "_dbg"  # set to None to disable artifact dumps
# =====================
# =====================


def main():
    print("[run] generate start")
    if not os.getenv("OPENAI_API_KEY"):
        print("[warn] OPENAI_API_KEY is not set. Set it in your terminal/session.")

    info = generate_single_slide(
        PROMPT,
        library_dir=LIB_DIR,
        template_id=TEMPLATE_ID,
        output_path=OUTPUT_PATH,
        model=MODEL,
        strict_length=STRICT_LENGTH,
        debug_dir=DEBUG_DIR,
    )
    print("[run] output deck:", info["output_path"])
    print("[run] used template:", info.get("template_id"))
    print("[run] slides processed:", info.get("slides_processed"))
    mapping = info.get("mapping", [])
    print("[run] mapping items:", len(mapping))
    for it in mapping[:]:
        print("[run] result", it)
    if DEBUG_DIR:
        print("[run] debug dir:", os.path.abspath(DEBUG_DIR))


if __name__ == "__main__":
    main()
