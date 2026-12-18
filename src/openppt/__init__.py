"""OpenPPT: Corpus-distilled dual-flagship native editable PPTX generation engine."""
from __future__ import annotations

__version__ = "0.6.0"

from .errors import LayoutOverflowError, OpenPPTError, PackageError, VaultError

__all__ = [
    "__version__",
    "OpenPPTError",
    "VaultError",
    "PackageError",
    "LayoutOverflowError",
]
