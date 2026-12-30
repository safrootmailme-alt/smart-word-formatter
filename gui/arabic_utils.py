"""Arabic text helper for Tkinter/CustomTkinter.

Windows 11 Tk renders Arabic natively with proper shaping and bidi.
On Linux/X11 builds without HarfBuzz, optional arabic-reshaper + python-bidi
can be used without affecting Windows 11 behavior.
"""

from __future__ import annotations

import sys

_RESHAPER = None
_BIDI = None

if sys.platform != "win32":
    try:
        import arabic_reshaper  # type: ignore
        from bidi.algorithm import get_display  # type: ignore
        _RESHAPER = arabic_reshaper
        _BIDI = get_display
    except Exception:
        _RESHAPER = None
        _BIDI = None


def ar(text: str) -> str:
    """Return display-safe Arabic text for the current OS."""
    if not text:
        return text
    if sys.platform == "win32" or _RESHAPER is None or _BIDI is None:
        return text
    try:
        return "\n".join(_BIDI(_RESHAPER.reshape(line)) for line in text.split("\n"))
    except Exception:
        return text
