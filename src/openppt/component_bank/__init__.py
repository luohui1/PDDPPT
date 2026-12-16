"""StageShell and multi-asset Craft Motif extraction, storage, and recolored instantiation."""
from .media_recolor import (
    M0_STAGE_BACKGROUND,
    M1_BRAND_LOGO,
    M2_ALIEN_CUTOUT,
    M3_REPLACEABLE_PHOTO_SLOT,
    M4_ALPHA_FEATHER_SCRIM,
    M5_DECORATIVE_ICON,
    classify_slide_media,
    deck_consensus_logo_hashes,
    element_box_in,
    inspect_media_blob,
    recolor_opaque_wallpaper_blob,
    recolor_rgba_decoration_blob,
    recolor_xml_subtrees,
    strip_embedded_fonts_and_master_leaks,
)
from .motif_bank import (
    build_component_bank,
    instantiate_rich_motif_grid,
    mine_rich_motifs_from_pptx,
    retrieve_rich_motifs,
)
from .shell_miner import (
    apply_stage_shell_to_slide,
    extract_stage_shell_bundle,
    resolve_stage_wallpaper,
)

__all__ = [
    "M0_STAGE_BACKGROUND",
    "M1_BRAND_LOGO",
    "M2_ALIEN_CUTOUT",
    "M3_REPLACEABLE_PHOTO_SLOT",
    "M4_ALPHA_FEATHER_SCRIM",
    "M5_DECORATIVE_ICON",
    "apply_stage_shell_to_slide",
    "build_component_bank",
    "classify_slide_media",
    "deck_consensus_logo_hashes",
    "element_box_in",
    "extract_stage_shell_bundle",
    "inspect_media_blob",
    "instantiate_rich_motif_grid",
    "mine_rich_motifs_from_pptx",
    "recolor_opaque_wallpaper_blob",
    "recolor_rgba_decoration_blob",
    "recolor_xml_subtrees",
    "resolve_stage_wallpaper",
    "retrieve_rich_motifs",
    "strip_embedded_fonts_and_master_leaks",
]
