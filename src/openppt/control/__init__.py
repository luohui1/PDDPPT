"""User-controlled template catalog, BYOT onboarding, instant SVG previews, and Pin-or-Auto recipe composition."""
from .agent_bridge import (
    complete_agent_request,
    detect_local_cli_agents,
    enqueue_agent_request,
    load_studio_session,
    pull_agent_inbox,
    push_agent_state,
    resolve_session_dir,
    sync_browser_session,
)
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
    "complete_agent_request",
    "detect_local_cli_agents",
    "enqueue_agent_request",
    "load_studio_session",
    "pull_agent_inbox",
    "push_agent_state",
    "resolve_session_dir",
    "sync_browser_session",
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
