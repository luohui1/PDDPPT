"""Template vault connectors and credential utilities."""
from __future__ import annotations

from .connectors import HFScientificVault, LocalFolderVault, MSCoolVault
from .credentials import get_cache_root, get_repo_root, get_secret, load_dotenv_into_env
from .fonts import ensure_windows_user_fonts_registered

__all__ = [
    "HFScientificVault",
    "MSCoolVault",
    "LocalFolderVault",
    "ensure_windows_user_fonts_registered",
    "get_cache_root",
    "get_repo_root",
    "get_secret",
    "load_dotenv_into_env",
]
