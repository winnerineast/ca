"""Project state persistence, hard-stop gates, and English ConsultingLinter."""

from ca.state.linter import ConsultingLinter
from ca.state.store import GateLockedError, ProjectStore

__all__ = [
    "ConsultingLinter",
    "GateLockedError",
    "ProjectStore",
]
