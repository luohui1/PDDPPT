"""High-DPI 2x-supersampled domain artwork, 3D holographic HUD assets, and scientific composite figures."""
from .domain_artists import (
    render_3d_card_vignette,
    render_3d_hero_illustration,
    render_3d_trend_arrow_rgba,
    render_cyber_stage_wallpaper,
    render_holo_stage_pedestal_rgba,
    render_holographic_pedestal_rgba,
    render_hud_chart_header_rgba,
    render_hud_edge_flare_rgba,
    render_scientific_card_vignette,
    render_scientific_composite_figure,
    render_scientific_cover_banner,
    render_scientific_stage_wallpaper,
)

from .studio_assets import render_studio_photo_pack
from .visual_constraints import (
    classify_visual_domain,
    compile_visual_constraints,
    compute_dhash_64,
    hamming_distance_64,
    verify_visual_assets,
)

__all__ = [
    "classify_visual_domain",
    "compile_visual_constraints",
    "compute_dhash_64",
    "hamming_distance_64",
    "render_3d_card_vignette",
    "render_3d_hero_illustration",
    "render_3d_trend_arrow_rgba",
    "render_cyber_stage_wallpaper",
    "render_holo_stage_pedestal_rgba",
    "render_holographic_pedestal_rgba",
    "render_hud_chart_header_rgba",
    "render_hud_edge_flare_rgba",
    "render_scientific_card_vignette",
    "render_scientific_composite_figure",
    "render_scientific_cover_banner",
    "render_scientific_stage_wallpaper",
    "render_studio_photo_pack",
    "verify_visual_assets",
]
