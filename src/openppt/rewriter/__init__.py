"""Slot contract extraction, lossless in-place OOXML rewriting, auditing, and semantic autobinding."""
from .faithful_rewriter import (
    FORBIDDEN_PATTERNS,
    VERIFIED_WIN_FONTS,
    apply_slot_spec,
    audit_faithful_pptx,
    replace_picture_in_place,
    rewrite_deck_in_place,
    update_chart_in_place,
    update_table_in_place,
)
from .semantic_autobinder import compile_brief_via_templates
from .slot_contract import cjk_units, extract_slot_contract, norm_key
from .spec_validator import validate_and_autofix_rewrite_spec

__all__ = [
    "FORBIDDEN_PATTERNS",
    "VERIFIED_WIN_FONTS",
    "cjk_units",
    "norm_key",
    "extract_slot_contract",
    "validate_and_autofix_rewrite_spec",
    "apply_slot_spec",
    "update_chart_in_place",
    "update_table_in_place",
    "replace_picture_in_place",
    "rewrite_deck_in_place",
    "audit_faithful_pptx",
    "compile_brief_via_templates",
]
