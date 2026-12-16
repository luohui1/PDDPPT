"""Scene-level template banks, multi-deck planners, and cloud materializers for OpenPPT."""
from .cool_bank import (
    COMPATIBLE_FAMILIES,
    DEFAULT_FLAGSHIP_SCENES,
    SCENE_LABELS_ZH,
    infer_flagship_style,
    load_cool_bank,
    materialize_flagship_plan,
    plan_flagship_deck,
    search_flagship_decks,
    search_flagship_slides,
)
from .scientific_bank import (
    DEFAULT_SCIENTIFIC_SCENES,
    SCIENTIFIC_FONT_PROFILES,
    build_or_load_scientific_bank,
    infer_scientific_style,
    materialize_scientific_plan,
    plan_scientific_deck,
    search_scientific_decks,
    search_scientific_slides,
)

__all__ = [
    "COMPATIBLE_FAMILIES",
    "DEFAULT_FLAGSHIP_SCENES",
    "DEFAULT_SCIENTIFIC_SCENES",
    "SCIENTIFIC_FONT_PROFILES",
    "SCENE_LABELS_ZH",
    "infer_flagship_style",
    "infer_scientific_style",
    "load_cool_bank",
    "plan_flagship_deck",
    "search_flagship_decks",
    "search_flagship_slides",
    "materialize_flagship_plan",
    "build_or_load_scientific_bank",
    "plan_scientific_deck",
    "search_scientific_decks",
    "search_scientific_slides",
    "materialize_scientific_plan",
]
