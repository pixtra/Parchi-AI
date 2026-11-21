"""Tests for the manual version history store (version_history.py)."""
import sqlite3
import unittest

import version_history as versions


class VersionLabelTests(unittest.TestCase):
    def test_accepts_expected_labels(self) -> None:
        self.assertEqual(versions.normalize_label("v0"), "v0")
        self.assertEqual(versions.normalize_label("V0.1.0"), "v0.1.0")
        self.assertEqual(versions.normalize_label(" 0.1 "), "v0.1")
        self.assertEqual(versions.normalize_label("v1.2.3.4"), "v1.2.3.4")

    def test_rejects_bad_labels(self) -> None:
        for bad in ("", "banana", "v", "v0 beta", "1.0-beta", "v0..1"):
            with self.assertRaises(versions.VersionError, msg=bad):
                versions.normalize_label(bad)

    def test_stage_must_be_known(self) -> None:
        self.assertEqual(versions.normalize_stage(" Beta "), "beta")
        with self.assertRaises(versions.VersionError):
            versions.normalize_stage("rc")

    def test_changelog_items_split_strip_and_cap(self) -> None:
        items = versions.changelog_items("- One\n\n* Two\n  \u2022 Three  \n")
        self.assertEqual(items, ["One", "Two", "Three"])
        self.assertEqual(len(versions.changelog_items("x" * 400)[0]),
                         versions.MAX_ITEM_LENGTH)


class VersionStoreTests(unittest.TestCase):
    def setUp(self) -> None:
        self.connection = sqlite3.connect(":memory:")
        self.connection.row_factory = sqlite3.Row
        self.connection.executescript(versions.VERSION_SCHEMA)

    def tearDown(self) -> None:
        self.connection.close()

    def test_baseline_seeds_v0_beta_once(self) -> None:
        versions.ensure_baseline(self.connection)
        versions.ensure_baseline(self.connection)
        rows = versions.list_versions(self.connection)
        self.assertEqual([versions.tag(row) for row in rows], ["v0 beta"])
        self.assertTrue(rows[0]["is_current"])

    def test_declaring_moves_current_and_keeps_history(self) -> None:
        versions.ensure_baseline(self.connection)
        versions.declare_version(self.connection, "v0.1.0", "beta", {"Added": "First patch"})
        rows = versions.list_versions(self.connection)
        self.assertEqual([versions.tag(row) for row in rows], ["v0.1.0 beta", "v0 beta"])
        self.assertEqual([bool(row["is_current"]) for row in rows], [True, False])
        current = versions.current_version(self.connection)
        self.assertIsNotNone(current)
        self.assertEqual(versions.tag(current), "v0.1.0 beta")

    def test_changelog_is_grouped_by_category(self) -> None:
        version_id = versions.declare_version(
            self.connection, "v0.2.0", "beta",
            {"Added": ["Export XLSX", "Keyboard shortcuts"],
             "Fixed": "Crash on an empty page",
             "Removed": ["Legacy PSV column"]})
        grouped = versions.grouped_changes(self.connection, version_id)
        self.assertEqual(grouped["Added"], ["Export XLSX", "Keyboard shortcuts"])
        self.assertEqual(grouped["Fixed"], ["Crash on an empty page"])
        self.assertEqual(grouped["Removed"], ["Legacy PSV column"])

    def test_duplicate_label_and_stage_is_rejected(self) -> None:
        versions.declare_version(self.connection, "v0", "beta")
        with self.assertRaises(versions.VersionError):
            versions.declare_version(self.connection, "V0", "beta")

    def test_editing_does_not_change_which_version_is_current(self) -> None:
        old = versions.declare_version(self.connection, "v0", "beta")
        versions.declare_version(self.connection, "v0.1.0", "beta")
        versions.update_version(self.connection, old, "v0.0.0", "beta", {"Fixed": "Typo"})
        current = versions.current_version(self.connection)
        self.assertEqual(versions.tag(current), "v0.1.0 beta")
        self.assertEqual(versions.grouped_changes(self.connection, old)["Fixed"], ["Typo"])

    def test_current_version_cannot_be_deleted(self) -> None:
        first = versions.declare_version(self.connection, "v0", "beta")
        second = versions.declare_version(self.connection, "v0.1.0", "beta")
        with self.assertRaises(versions.VersionError):
            versions.delete_version(self.connection, second)
        versions.delete_version(self.connection, first)
        self.assertEqual(len(versions.list_versions(self.connection)), 1)

    def test_missing_version_is_reported(self) -> None:
        with self.assertRaises(versions.VersionError):
            versions.update_version(self.connection, "nope", "v0", "beta")
        with self.assertRaises(versions.VersionError):
            versions.delete_version(self.connection, "nope")


if __name__ == "__main__":
    unittest.main()
