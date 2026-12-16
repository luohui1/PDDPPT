"""Empirical corpus analysis and pure-vector Craft Motif distillation."""
from __future__ import annotations

from .corpus_analyzer import analyze_pptx_anatomy, summarize_domain_priors
from .motif_distiller import mine_pure_vector_motifs, run_distillation

__all__ = [
    "analyze_pptx_anatomy",
    "summarize_domain_priors",
    "mine_pure_vector_motifs",
    "run_distillation",
]
