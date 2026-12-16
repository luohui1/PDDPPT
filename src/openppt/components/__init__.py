"""Universal Component Registry and 2x-supersampled declarative visual cards."""
from __future__ import annotations

from .registry import (
    get_component_schema,
    instantiate_motif_component,
    list_components,
    render_visual_component,
)
from .visual_cards import (
    render_arch_blueprint,
    render_metric_spotlight,
    render_ui_dashboard,
    render_workflow_loop,
    sanitize_middle_dots,
    sanitize_props,
)

__all__ = [
    "list_components",
    "get_component_schema",
    "render_visual_component",
    "instantiate_motif_component",
    "render_ui_dashboard",
    "render_arch_blueprint",
    "render_workflow_loop",
    "render_metric_spotlight",
    "sanitize_middle_dots",
    "sanitize_props",
]
