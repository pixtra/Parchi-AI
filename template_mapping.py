"""Per-docket mapping of saved Grouped Values onto client-template labels.

Purpose: a client template lists the destinations it exports (`templates.labels_json`)
and, optionally, which live sources feed them (`template_fields`). That wiring is
workspace-wide, so editing it from one docket would silently change every other
docket. The Apply tab still needs "send this Grouped Value to that template label",
so this module stores exactly that as a docket-scoped override.

Label mappings already work this way (`label_mappings` has a `docket_id`); this is the
same idea for groups. Nothing here writes Main Metadata (`facts`) or the group tables.

How to extend:
- Another source kind: widen the table and resolve it in `app.client_template_records`.
- Keep every read scoped by (docket_id, template_id); never trust an id from the
  request body without checking it exists for that template.
- Deleting a template or docket cascades (the foreign key does that). Deleting a group
  does not, so `load_group_mappings` joins `value_groups` and ignores stale rows, and
  `prune_group_mappings` runs when a template drops labels.
"""
from __future__ import annotations

import sqlite3
import uuid
from datetime import datetime, timezone
from typing import Dict, Iterable, List

TEMPLATE_MAPPING_SCHEMA = """
CREATE TABLE IF NOT EXISTS template_group_mappings (
    id TEXT PRIMARY KEY,
    docket_id TEXT NOT NULL REFERENCES dockets(id) ON DELETE CASCADE,
    template_id TEXT NOT NULL REFERENCES templates(id) ON DELETE CASCADE,
    group_id TEXT NOT NULL,
    requested_label TEXT NOT NULL,
    created_at TEXT NOT NULL,
    UNIQUE(docket_id, template_id, group_id)
);
CREATE INDEX IF NOT EXISTS idx_template_group_mappings_lookup
    ON template_group_mappings(docket_id, template_id);
"""


def _now() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def _key(label: object) -> str:
    """Comparison form, identical to app.normalize_label: trimmed and case-insensitive."""
    return str(label or "").strip().casefold()


def load_group_mappings(connection: sqlite3.Connection, docket_id: str,
                        template_id: str) -> Dict[str, str]:
    """Grouped Values mapped in this docket for one template: {group_id: template label}.

    Stale rows for groups that no longer exist are ignored here, so a deleted group can
    never resurrect an old mapping.
    """
    rows = connection.execute(
        """SELECT m.group_id, m.requested_label
           FROM template_group_mappings m
           JOIN value_groups g ON g.id = m.group_id
           WHERE m.docket_id = ? AND m.template_id = ?
           ORDER BY m.created_at, m.id""",
        (docket_id, template_id),
    ).fetchall()
    return {str(row["group_id"]): str(row["requested_label"]) for row in rows}


def map_group(connection: sqlite3.Connection, docket_id: str, template_id: str,
              group_id: str, requested_label: str) -> None:
    """Point one group's records at one template label, replacing its previous target."""
    group_id = str(group_id or "").strip()
    requested_label = str(requested_label or "").strip()
    if not group_id or not requested_label:
        raise ValueError("Choose a Grouped Value and a template label.")
    if connection.execute("SELECT 1 FROM value_groups WHERE id = ?", (group_id,)).fetchone() is None:
        raise ValueError("That Grouped Value no longer exists. Refresh the page.")
    connection.execute(
        """INSERT INTO template_group_mappings
               (id, docket_id, template_id, group_id, requested_label, created_at)
           VALUES (?, ?, ?, ?, ?, ?)
           ON CONFLICT(docket_id, template_id, group_id)
           DO UPDATE SET requested_label = excluded.requested_label""",
        (str(uuid.uuid4()), docket_id, template_id, group_id, requested_label, _now()),
    )


def unmap_group(connection: sqlite3.Connection, docket_id: str, template_id: str,
                group_id: str) -> None:
    """Drop one override; the template's own source (if any) applies again."""
    connection.execute(
        "DELETE FROM template_group_mappings"
        " WHERE docket_id = ? AND template_id = ? AND group_id = ?",
        (docket_id, template_id, str(group_id or "").strip()),
    )


def clear_target(connection: sqlite3.Connection, docket_id: str, template_id: str,
                 requested_label: str) -> int:
    """Remove every source feeding one destination in this docket + template.

    One board slot holds one source, so dropping a pill on an occupied slot replaces what
    was there. Only this docket's mappings change; the template and other dockets keep
    their own state. Returns the number of rows removed.
    """
    target = _key(requested_label)
    if not target:
        return 0
    removed = 0
    for table in ("label_mappings", "template_group_mappings"):
        rows = connection.execute(
            f"SELECT id, requested_label FROM {table} WHERE docket_id = ? AND template_id = ?",
            (docket_id, template_id),
        ).fetchall()
        doomed = [row["id"] for row in rows if _key(row["requested_label"]) == target]
        if doomed:
            connection.executemany(f"DELETE FROM {table} WHERE id = ?",
                                   [(row_id,) for row_id in doomed])
            removed += len(doomed)
    return removed


def prune_group_mappings(connection: sqlite3.Connection, template_id: str,
                         removed_labels: Iterable[str]) -> int:
    """Delete overrides pointing at labels a template no longer offers (all dockets)."""
    targets = {_key(label) for label in removed_labels if _key(label)}
    if not targets:
        return 0
    rows = connection.execute(
        "SELECT id, requested_label FROM template_group_mappings WHERE template_id = ?",
        (template_id,),
    ).fetchall()
    doomed = [row["id"] for row in rows if _key(row["requested_label"]) in targets]
    connection.executemany("DELETE FROM template_group_mappings WHERE id = ?",
                           [(row_id,) for row_id in doomed])
    return len(doomed)
