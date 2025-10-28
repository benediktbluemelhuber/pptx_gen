"""
slidegen: Minimal utilities for building a slide template library and generating
slides from a prompt by leveraging the existing pptx-mapper pipeline.

Modules:
- library: ingest PPTX templates into a JSON library with per-shape metadata
- planner: simple storyline planner (placeholder for future expansion)
- generator: map prompts to a chosen template and render via pptx-mapper
"""

__all__ = ["library", "planner", "generator"]

