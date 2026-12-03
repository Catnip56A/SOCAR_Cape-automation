"""
common/last_dir.py

The folder a file dialog was last used in, remembered per dialog in the native QSettings store
(`paths/last_dir/<name>`), so each dialog opens where the user left it.
"""

from __future__ import annotations

from pathlib import Path

from PySide6.QtCore import QSettings

_PREFIX = "paths/last_dir/"


def start_dir(name: str) -> str:
    """The remembered folder of dialog `name` ("" when none, or it no longer exists)."""
    d = str(QSettings("SOCAR", "CTRGenerator").value(_PREFIX + name, "") or "")
    return d if d and Path(d).is_dir() else ""


def remember(name: str, chosen) -> None:
    """Remembers the folder of the chosen file (or the chosen folder). `chosen` may be a list of files; empty = no-op."""
    if isinstance(chosen, (list, tuple)):
        chosen = chosen[0] if chosen else ""
    if not chosen:
        return
    p = Path(chosen)
    folder = p if p.is_dir() else p.parent
    if folder.is_dir():
        QSettings("SOCAR", "CTRGenerator").setValue(_PREFIX + name, str(folder))


def all_dirs() -> dict[str, str]:
    """{dialog name: remembered folder} of every dialog that has one."""
    st = QSettings("SOCAR", "CTRGenerator")
    st.beginGroup(_PREFIX.rstrip("/"))
    try:
        return {k: str(st.value(k, "")) for k in st.childKeys() if st.value(k, "")}
    finally:
        st.endGroup()


def forget_all() -> None:
    """Forgets every remembered dialog folder (the dialogs then open where Windows chooses)."""
    st = QSettings("SOCAR", "CTRGenerator")
    st.beginGroup(_PREFIX.rstrip("/"))
    st.remove("")
    st.endGroup()
