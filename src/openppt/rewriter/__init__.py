"""Slot contract extraction, lossless in-place OOXML rewriting, auditing, and semantic autobinding."""
from .char_clusters import (
    detect_char_clusters,
    expand_and_merge_cluster_in_slide_xml,
    resolve_cluster_rewrite_plan,
    set_shape_world_box_pt,
    strip_slot_template_prefix,
)
from .slot_contract import build_spec_template, cjk_units, extract_slot_contract, norm_key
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

__all__ = [
    "FORBIDDEN_PATTERNS",
    "VERIFIED_WIN_FONTS",
    "cjk_units",
    "norm_key",
    "detect_char_clusters",
    "resolve_cluster_rewrite_plan",
    "set_shape_world_box_pt",
    "expand_and_merge_cluster_in_slide_xml",
    "strip_slot_template_prefix",
    "extract_slot_contract",
    "build_spec_template",
    "apply_slot_spec",
    "update_chart_in_place",
    "update_table_in_place",
    "replace_picture_in_place",
    "rewrite_deck_in_place",
    "audit_faithful_pptx",
    "compile_brief_via_templates",
]
