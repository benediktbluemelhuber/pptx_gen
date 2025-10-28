from __future__ import annotations
from dataclasses import dataclass
from typing import List


@dataclass
class PlannedSlide:
    title: str
    objective: str
    key_points: List[str]


@dataclass
class Storyline:
    slides: List[PlannedSlide]


def simple_storyline_from_prompt(prompt: str) -> Storyline:
    """
    Minimal placeholder: wraps a single planned slide derived from the prompt.
    This exists to keep the generator API future-proof without hard-depending
    on LLM planning. For multi-slide planning, integrate v02/slide_orchestrator.
    """
    title = "Action title based on: " + prompt[:60]
    obj = "Convey the key message succinctly; support with 3 bullets."
    bullets = [
        "Context in one line",
        "Key insight or finding",
        "Implication / next step",
    ]
    return Storyline(slides=[PlannedSlide(title=title, objective=obj, key_points=bullets)])

