"""Post-build OOXML/visual critic and ground-truth slide renderer."""
from __future__ import annotations

from .auditor import audit_and_repair_package
from .quality_scorer import score_presentation
from .renderer import render_pptx_to_pngs

__all__ = ["audit_and_repair_package", "render_pptx_to_pngs", "score_presentation"]
