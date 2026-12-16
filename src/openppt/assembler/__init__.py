"""Lossless cross-deck OOXML assembly, shell harmonization, and 4-layer palette recoloring."""
from .full_stack_recolor import (
    ALL_RECOLOR_PRESETS,
    SOURCE_BANDS,
    align_donor_slides_to_anchor_hue,
    infer_source_band,
    recolor_media_blob,
    recolor_pptx_full_stack,
    recolor_xml_bytes,
)
from .ooxml_splicer import (
    compose_pure_ooxml,
    extract_inherited_bg_or_backdrops,
    graft_native_chart_or_table,
    optimize_raster_blob,
    strip_audio_video_and_broken_slide_links,
)
from .shell_harmonizer import (
    auto_build_harmonize_spec,
    auto_detect_anchor_header_chrome,
    auto_detect_anchor_shell,
    harmonize_assembled_shell,
)

__all__ = [
    "ALL_RECOLOR_PRESETS",
    "SOURCE_BANDS",
    "align_donor_slides_to_anchor_hue",
    "infer_source_band",
    "recolor_media_blob",
    "recolor_pptx_full_stack",
    "recolor_xml_bytes",
    "compose_pure_ooxml",
    "extract_inherited_bg_or_backdrops",
    "graft_native_chart_or_table",
    "optimize_raster_blob",
    "strip_audio_video_and_broken_slide_links",
    "auto_build_harmonize_spec",
    "auto_detect_anchor_header_chrome",
    "auto_detect_anchor_shell",
    "harmonize_assembled_shell",
]
