"""Error hierarchy for OpenPPT."""
from __future__ import annotations


class OpenPPTError(Exception):
    """Structured error carrying machine-readable code and diagnostic context."""

    def __init__(self, code: str, message: str, **context: object) -> None:
        self.code = code
        self.message = message
        self.context = context
        super().__init__(f"[{code}] {message}")


class VaultError(OpenPPTError):
    """Raised when remote or local template vault access fails."""


class PackageError(OpenPPTError):
    """Raised on unsafe or malformed OPC/OOXML packages."""


class LayoutOverflowError(OpenPPTError):
    """Raised when text cannot fit inside available bounds even after shrinking."""
