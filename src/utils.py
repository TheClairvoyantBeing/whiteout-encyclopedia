"""Shared utility helpers for Whiteout Survival Encyclopedia."""

from __future__ import annotations

import sys


def safe_print(msg: str) -> None:
    """Print Unicode text safely even on non-UTF-8 Windows consoles."""
    try:
        print(msg)
    except UnicodeEncodeError:
        enc = getattr(sys.stdout, "encoding", None) or "ascii"
        print(msg.encode(enc, errors="replace").decode(enc, errors="replace"))
