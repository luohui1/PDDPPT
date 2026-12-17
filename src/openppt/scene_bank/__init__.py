"""Scene-level template banks, multi-deck planners, and cloud materializers for OpenPPT."""
from .cool_bank import (
    COMPATIBLE_FAMILIES,
    DEFAULT_FLAGSHIP_SCENES,
    SCENE_LABELS_ZH,
    infer_flagship_style,
    load_cool_bank,
    materialize_flagship_plan,
    plan_flagship_deck,
    recommend_flagship_catalog,
    search_flagship_decks,
    search_flagship_slides,
)
from .custom_template import (
    inspect_custom_template,
    plan_and_materialize_custom_template,
)
from .scene_validator import (
    slide_meta_satisfies_scene,
    swap_single_slide_in_assembled,
    verify_contract_scene_structures,
)
from .scientific_bank import (
    DEFAULT_SCIENTIFIC_SCENES,
    build_or_load_scientific_bank,
    infer_scientific_palette,
    materialize_scientific_plan,
    plan_scientific_deck,
    recommend_scientific_catalog,
    search_scientific_decks,
    search_scientific_slides,
)

__all__ = [
    "COMPATIBLE_FAMILIES",
    "DEFAULT_FLAGSHIP_SCENES",
    "DEFAULT_SCIENTIFIC_SCENES",
    "SCENE_LABELS_ZH",
    "infer_flagship_style",
    "infer_scientific_palette",
    "load_cool_bank",
    "plan_flagship_deck",
    "recommend_flagship_catalog",
    "search_flagship_decks",
    "search_flagship_slides",
    "materialize_flagship_plan",
    "build_or_load_scientific_bank",
    "plan_scientific_deck",
    "recommend_scientific_catalog",
    "search_scientific_decks",
    "search_scientific_slides",
    "inspect_custom_template",
    "materialize_scientific_plan",
    "plan_and_materialize_custom_template",
    "slide_meta_satisfies_scene",
    "swap_single_slide_in_assembled",
    "verify_contract_scene_structures",
]
