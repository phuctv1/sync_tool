"""Base interface for all file format synchronizers."""

from abc import ABC, abstractmethod
from pathlib import Path

from core.models import SyncOptions


class BaseFormatter(ABC):
    """Abstract base class for format-specific synchronizers."""

    extensions: tuple[str, ...] = ()
    display_name: str = ""

    @classmethod
    def supports_extension(cls, ext: str) -> bool:
        """Return True if this formatter handles the given lowercase extension (with leading dot)."""
        return ext.lower() in cls.extensions

    @abstractmethod
    def sync(
        self,
        template_path: Path,
        target_path: Path,
        output_path: Path,
        options: SyncOptions,
    ) -> str:
        """Synchronize format from ``template_path`` to ``target_path`` and write to ``output_path``.

        Returns:
            A concise human-readable summary of applied formatting changes.
        """
