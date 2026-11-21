"""Version history store for Parchi AI.

Purpose: record which application versions were declared, when, and what changed in
each one. A version is only ever created by an explicit human action in the Version
History tab — no code path increments a version automatically.

How to extend:
- New changelog category: add it to ``CATEGORIES`` and to the CHECK constraint in
  ``VERSION_SCHEMA`` (existing databases need the table recreated, so prefer reusing
  the three categories).
- New stage (for example "rc"): add it to ``STAGES`` and to the stage CHECK.
- The baseline row is seeded once by ``ensure_baseline``; edit it in the UI, not here,
  unless the starting point itself changes.
"""
from __future__ import annotations

import re
import sqlite3
import uuid
from datetime import datetime, timezone
from typing import Dict, List, Optional, Sequence, Union

CATEGORIES: tuple[str, ...] = ("Added", "Fixed", "Removed")
STAGES: tuple[str, ...] = ("beta", "release")

# The application starts here. `ensure_baseline` writes this row only when the
# version table is empty, so an edited baseline is never overwritten.
BASELINE_VERSION = "v0"
BASELINE_STAGE = "beta"
BASELINE_CHANGELOG: Dict[str, List[str]] = {
    "Added": [
        "Multi-document dockets with a live per-document extraction queue.",
        "Pooled Gemini extraction into the four-field Main Metadata "
        "(document name, label, value, confidence score).",
        "Editable Review Metadata with approvals, undo-able edit history and "
        "Green/Yellow/Red validation bands.",
        "Client templates, manual value grouping and label mapping.",
        "Export Center for JSON, PSV and XLSX with integrity checks.",
        "Path-based navigation (/docket, /workspace, /organization, /validation, "
        "/export, /settings).",
    ],
}

MAX_ITEM_LENGTH = 300

VERSION_SCHEMA = """
CREATE TABLE IF NOT EXISTS versions (
    id TEXT PRIMARY KEY,
    version TEXT NOT NULL,
    stage TEXT NOT NULL CHECK(stage IN ('beta', 'release')),
    declared_at TEXT NOT NULL,
    is_current INTEGER NOT NULL DEFAULT 0 CHECK(is_current IN (0, 1)),
    created_at TEXT NOT NULL,
    updated_at TEXT NOT NULL,
    UNIQUE(version, stage)
);
CREATE TABLE IF NOT EXISTS version_changes (
    id TEXT PRIMARY KEY,
    version_id TEXT NOT NULL REFERENCES versions(id) ON DELETE CASCADE,
    category TEXT NOT NULL CHECK(category IN ('Added', 'Fixed', 'Removed')),
    body TEXT NOT NULL,
    position INTEGER NOT NULL,
    created_at TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_version_changes_version ON version_changes(version_id);
"""

_VERSION_RE = re.compile(r"^v?\d+(?:\.\d+){0,3}$", re.IGNORECASE)
_BULLET_RE = re.compile(r"^[-*\u2022]+\s*")

ChangeInput = Union[str, Sequence[str], None]


class VersionError(ValueError):
    """Raised for invalid or conflicting version entries (shown to the user as-is)."""


def _now() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def normalize_label(text: object) -> str:
    """Return a canonical version label such as ``v0.1.0``.

    Accepts ``0.1.0``, ``V0.1.0`` and ``v0``; raises VersionError for anything else so
    labels stay sortable and display consistently.
    """
    clean = str(text or "").strip()
    if not clean:
        raise VersionError("Enter a version, for example v0.1.0.")
    if not _VERSION_RE.match(clean):
        raise VersionError("Use a version like v0, v0.1 or v0.1.0.")
    return f"v{clean[1:] if clean[:1].lower() == 'v' else clean}".lower()


def normalize_stage(text: object) -> str:
    """Return one of ``STAGES``; raises VersionError otherwise."""
    clean = str(text or "").strip().lower()
    if clean not in STAGES:
        raise VersionError("Choose a stage: " + " or ".join(STAGES) + ".")
    return clean


def changelog_items(text: object) -> List[str]:
    """Split a textarea into changelog items: one per line, blanks dropped.

    Leading bullet characters are stripped so pasted lists stay clean, and every item
    is capped at MAX_ITEM_LENGTH characters to keep the tab readable.
    """
    items: List[str] = []
    for line in str(text or "").splitlines():
        body = _BULLET_RE.sub("", line.strip()).strip()
        if body:
            items.append(body[:MAX_ITEM_LENGTH])
    return items


def tag(row: sqlite3.Row) -> str:
    """Display label for a version row, for example ``v0.1.0 beta``."""
    return f"{row['version']} {row['stage']}"


def _clean_changes(changes: Optional[Dict[str, ChangeInput]]) -> Dict[str, List[str]]:
    cleaned: Dict[str, List[str]] = {category: [] for category in CATEGORIES}
    for category, raw in (changes or {}).items():
        if category not in CATEGORIES:
            continue
        items = changelog_items(raw) if isinstance(raw, str) or raw is None else [
            str(item).strip()[:MAX_ITEM_LENGTH] for item in raw if str(item).strip()
        ]
        cleaned[category] = items
    return cleaned


def _replace_changes(connection: sqlite3.Connection, version_id: str,
                     changes: Dict[str, ChangeInput]) -> None:
    """Rewrite a version's changelog rows so the saved text is exactly what is shown."""
    connection.execute("DELETE FROM version_changes WHERE version_id = ?", (version_id,))
    cleaned = _clean_changes(changes)
    now = _now()
    for category in CATEGORIES:
        for position, body in enumerate(cleaned[category]):
            connection.execute(
                "INSERT INTO version_changes (id, version_id, category, body, position, created_at)"
                " VALUES (?, ?, ?, ?, ?, ?)",
                (str(uuid.uuid4()), version_id, category, body, position, now),
            )


def _require_unique(connection: sqlite3.Connection, version: str, stage: str,
                    exclude_id: Optional[str] = None) -> None:
    row = connection.execute(
        "SELECT id FROM versions WHERE version = ? AND stage = ?", (version, stage)
    ).fetchone()
    if row is not None and row["id"] != exclude_id:
        raise VersionError(f"{version} {stage} is already recorded.")


def ensure_baseline(connection: sqlite3.Connection) -> None:
    """Seed the starting version (v0 beta) exactly once, on an empty history."""
    if connection.execute("SELECT COUNT(*) AS n FROM versions").fetchone()["n"]:
        return
    declare_version(connection, BASELINE_VERSION, BASELINE_STAGE, BASELINE_CHANGELOG)


def declare_version(connection: sqlite3.Connection, version: str, stage: str,
                    changes: Optional[Dict[str, ChangeInput]] = None) -> str:
    """Record a new version and make it the current one. Returns its id."""
    clean_version = normalize_label(version)
    clean_stage = normalize_stage(stage)
    _require_unique(connection, clean_version, clean_stage)
    version_id = str(uuid.uuid4())
    now = _now()
    connection.execute(
        "UPDATE versions SET is_current = 0, updated_at = ? WHERE is_current = 1", (now,)
    )
    connection.execute(
        "INSERT INTO versions (id, version, stage, declared_at, is_current, created_at, updated_at)"
        " VALUES (?, ?, ?, ?, 1, ?, ?)",
        (version_id, clean_version, clean_stage, now, now, now),
    )
    _replace_changes(connection, version_id, changes or {})
    return version_id


def update_version(connection: sqlite3.Connection, version_id: str, version: str,
                   stage: str, changes: Optional[Dict[str, ChangeInput]] = None) -> None:
    """Edit one version in place.

    Which version is current is deliberately untouched: editing history must never
    promote or demote a release.
    """
    row = connection.execute("SELECT id FROM versions WHERE id = ?", (version_id,)).fetchone()
    if row is None:
        raise VersionError("That version no longer exists.")
    clean_version = normalize_label(version)
    clean_stage = normalize_stage(stage)
    _require_unique(connection, clean_version, clean_stage, exclude_id=version_id)
    connection.execute(
        "UPDATE versions SET version = ?, stage = ?, updated_at = ? WHERE id = ?",
        (clean_version, clean_stage, _now(), version_id),
    )
    _replace_changes(connection, version_id, changes or {})


def delete_version(connection: sqlite3.Connection, version_id: str) -> None:
    """Remove a non-current version. The current version can never be deleted."""
    row = connection.execute(
        "SELECT is_current FROM versions WHERE id = ?", (version_id,)
    ).fetchone()
    if row is None:
        raise VersionError("That version no longer exists.")
    if row["is_current"]:
        raise VersionError("The current version cannot be deleted. Declare a newer "
                           "version first, or edit this one.")
    connection.execute("DELETE FROM versions WHERE id = ?", (version_id,))


def list_versions(connection: sqlite3.Connection) -> List[sqlite3.Row]:
    """All versions, current first, then newest declaration first."""
    return connection.execute(
        "SELECT id, version, stage, declared_at, is_current, created_at, updated_at"
        " FROM versions"
        " ORDER BY is_current DESC, declared_at DESC, created_at DESC"
    ).fetchall()


def current_version(connection: sqlite3.Connection) -> Optional[sqlite3.Row]:
    """The single version declared most recently, or None on an empty database."""
    return connection.execute(
        "SELECT id, version, stage, declared_at, is_current, created_at, updated_at"
        " FROM versions WHERE is_current = 1 ORDER BY declared_at DESC LIMIT 1"
    ).fetchone()


def load_changes(connection: sqlite3.Connection, version_id: str) -> List[sqlite3.Row]:
    """Changelog rows for one version, in recorded order."""
    return connection.execute(
        "SELECT id, category, body FROM version_changes WHERE version_id = ?"
        " ORDER BY category, position",
        (version_id,),
    ).fetchall()


def grouped_changes(connection: sqlite3.Connection,
                    version_id: str) -> Dict[str, List[str]]:
    """Changelog rows grouped into every CATEGORY (empty lists included)."""
    grouped: Dict[str, List[str]] = {category: [] for category in CATEGORIES}
    for row in load_changes(connection, version_id):
        grouped.setdefault(row["category"], []).append(row["body"])
    return grouped
