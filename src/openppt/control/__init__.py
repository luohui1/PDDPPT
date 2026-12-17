"""User-controlled template catalog, BYOT onboarding, instant SVG previews, and Pin-or-Auto recipe composition."""
from .catalog import (
    list_catalog_decks,
    list_catalog_fonts,
    list_catalog_palettes,
    register_custom_template,
    register_uploaded_template_bytes,
    render_slide_wireframe_svg,
    search_catalog_slides,
)
from .recipe_composer import (
    compose_from_controllable_recipe,
    draft_controllable_recipe,
    inspect_template_deck,
    swap_deck_slide,
)

__all__ = [
    "list_catalog_decks",
    "search_catalog_slides",
    "list_catalog_fonts",
    "list_catalog_palettes",
    "register_custom_template",
    "register_uploaded_template_bytes",
    "render_slide_wireframe_svg",
    "inspect_template_deck",
    "draft_controllable_recipe",
    "compose_from_controllable_recipe",
    "swap_deck_slide",
]
