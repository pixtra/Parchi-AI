"""Tests for per-docket group mappings and the Apply-template board payload."""
import sqlite3
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import app
from template_mapping import (
    TEMPLATE_MAPPING_SCHEMA,
    clear_target,
    load_group_mappings,
    map_group,
    prune_group_mappings,
    unmap_group,
)
from value_groups import VALUE_GROUP_SCHEMA


class GroupMappingStoreTests(unittest.TestCase):
    """The store only touches its own table and per-docket label mappings."""

    def setUp(self) -> None:
        self.db = sqlite3.connect(":memory:")
        self.db.row_factory = sqlite3.Row
        self.db.executescript("""
            CREATE TABLE dockets (id TEXT PRIMARY KEY);
            CREATE TABLE templates (id TEXT PRIMARY KEY);
            CREATE TABLE value_groups (id TEXT PRIMARY KEY, name TEXT NOT NULL);
            CREATE TABLE label_mappings (
                id TEXT PRIMARY KEY, docket_id TEXT, template_id TEXT,
                source_label TEXT, requested_label TEXT
            );
        """)
        self.db.executescript(TEMPLATE_MAPPING_SCHEMA)
        self.db.executemany("INSERT INTO value_groups VALUES (?, ?)",
                            [("g1", "Supplier Details"), ("g2", "Driver")])
        self.db.executemany("INSERT INTO templates VALUES (?)", [("t1",), ("t2",)])

    def tearDown(self) -> None:
        self.db.close()

    def test_one_target_per_group(self) -> None:
        map_group(self.db, "dock", "t1", "g1", "Supplier Name")
        map_group(self.db, "dock", "t1", "g1", "Buyer")
        self.assertEqual(load_group_mappings(self.db, "dock", "t1"), {"g1": "Buyer"})
        self.assertEqual(self.db.execute(
            "SELECT COUNT(*) FROM template_group_mappings").fetchone()[0], 1)

    def test_unknown_group_is_rejected(self) -> None:
        with self.assertRaises(ValueError):
            map_group(self.db, "dock", "t1", "missing", "Supplier Name")

    def test_deleted_group_is_ignored(self) -> None:
        map_group(self.db, "dock", "t1", "g1", "Supplier Name")
        self.db.execute("DELETE FROM value_groups WHERE id = 'g1'")
        self.assertEqual(load_group_mappings(self.db, "dock", "t1"), {})

    def test_unmap_only_removes_that_groups_override(self) -> None:
        map_group(self.db, "dock", "t1", "g1", "Supplier Name")
        map_group(self.db, "dock", "t1", "g2", "Driver Name")
        unmap_group(self.db, "dock", "t1", "g1")
        self.assertEqual(load_group_mappings(self.db, "dock", "t1"), {"g2": "Driver Name"})

    def test_clear_target_is_docket_scoped(self) -> None:
        self.db.executemany(
            "INSERT INTO label_mappings VALUES (?, ?, ?, ?, ?)",
            [("m1", "dock", "t1", "Vendor", "Supplier Name"),
             ("m2", "dock", "t1", "Bill Number", "Invoice Number"),
             ("m3", "other", "t1", "Vendor", "Supplier Name")])
        map_group(self.db, "dock", "t1", "g1", "Supplier Name")
        map_group(self.db, "other", "t1", "g1", "Supplier Name")
        self.assertEqual(clear_target(self.db, "dock", "t1", "supplier name"), 2)
        self.assertEqual(
            [tuple(row) for row in self.db.execute(
                "SELECT id, docket_id FROM label_mappings ORDER BY id")],
            [("m2", "dock"), ("m3", "other")])
        self.assertEqual(load_group_mappings(self.db, "other", "t1"), {"g1": "Supplier Name"})

    def test_prune_removes_overrides_for_dropped_labels(self) -> None:
        map_group(self.db, "dock", "t1", "g1", "Supplier Name")
        map_group(self.db, "other", "t1", "g2", "Driver Name")
        self.assertEqual(prune_group_mappings(self.db, "t1", ["supplier name"]), 1)
        self.assertEqual(load_group_mappings(self.db, "other", "t1"), {"g2": "Driver Name"})


class ApplyBoardTests(unittest.TestCase):
    """End-to-end checks against a real SQLite file: board state and exported labels."""

    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory(prefix="parchi-mapping-")
        self.path = Path(self.tmp.name) / "parchi.db"
        self._seed()
        self.patch = patch.object(app, "DB_PATH", self.path)
        self.patch.start()
        self.template = next(row for row in app.list_templates("dock") if row["id"] == "t1")
        self.records = self._records()

    def tearDown(self) -> None:
        self.patch.stop()
        self.tmp.cleanup()

    def _seed(self) -> None:
        connection = sqlite3.connect(self.path)
        connection.row_factory = sqlite3.Row
        connection.execute("PRAGMA foreign_keys = ON")
        connection.executescript(app.SCHEMA)
        connection.executescript(VALUE_GROUP_SCHEMA)
        connection.executescript(TEMPLATE_MAPPING_SCHEMA)
        connection.execute("INSERT INTO dockets VALUES ('dock','D','Miscellaneous','1','1')")
        connection.executemany(
            "INSERT INTO documents VALUES (?, 'dock', ?, 'application/pdf', ?, 1, 'p', 1,"
            " 'Invoice', 'processed', 'digital', 0, 0, 'pending', '', '1')",
            [("d1", "first.pdf", "sha1"), ("d2", "second.pdf", "sha2")])
        connection.executemany(
            "INSERT INTO facts (id, docket_id, document_id, page_number, label, concept,"
            " value, original_value, source_evidence, confidence_band, confidence_score,"
            " confidence_reasons, review_status, corrected, created_at, updated_at)"
            " VALUES (?, 'dock', ?, 1, ?, 'concept', ?, ?, 'evidence', 'Green', ?, '[]',"
            " 'pending', 0, '1', '1')",
            [("f1", "d1", "Supplier", "ACME", "ACME", 92),
             ("f2", "d2", "Vendor", "XYZ Traders", "XYZ Traders", 88),
             ("f3", "d1", "Invoice Number", "INV-1", "INV-1", 90),
             ("f4", "d2", "Bill Number", "B-9", "B-9", 85)])
        connection.executemany("INSERT INTO templates VALUES (?, 'dock', ?, ?, '1', '1')", [
            ("t1", "Client A", '["Supplier Name","Invoice Number","Vehicle Number"]'),
            ("t2", "Client B", '["Supplier Name","Invoice Number"]')])
        connection.executemany(
            "INSERT INTO template_fields VALUES (?, ?, 'label', ?, ?, ?, ?)",
            [("a1", "t1", "Supplier", "Supplier", "Supplier Name", 0),
             ("a2", "t1", "Invoice Number", "Invoice Number", "Invoice Number", 1),
             ("b2", "t2", "Invoice Number", "Invoice Number", "Invoice Number", 1)])
        connection.execute(
            "INSERT INTO template_fields VALUES ('b1', 't2', 'group', 'g1', 'Supplier Details',"
            " 'Supplier Name', 0)")
        connection.execute(
            "INSERT INTO value_groups VALUES ('g1', 'Supplier Details', 'f1', '1', '1')")
        connection.executemany("INSERT INTO value_group_members VALUES ('g1', ?, ?)",
                               [("f1", 0), ("f4", 1)])
        connection.commit()
        connection.close()

    @staticmethod
    def _records() -> list:
        return [
            {"document_name": "first.pdf", "label": "Supplier", "value": "ACME",
             "confidence_score": 92, "record_id": "f1", "document_id": "d1"},
            {"document_name": "second.pdf", "label": "Vendor", "value": "XYZ Traders",
             "confidence_score": 88, "record_id": "f2", "document_id": "d2"},
            {"document_name": "first.pdf", "label": "Invoice Number", "value": "INV-1",
             "confidence_score": 90, "record_id": "f3", "document_id": "d1"},
            {"document_name": "second.pdf", "label": "Bill Number", "value": "B-9",
             "confidence_score": 85, "record_id": "f4", "document_id": "d2"},
        ]

    def test_template_sources_fill_slots_before_any_mapping(self) -> None:
        board = app._template_apply_board("dock", self.template, self.records)
        self.assertEqual(board["labels"],
                         ["Supplier Name", "Invoice Number", "Vehicle Number"])
        supplier = board["mappings"]["Supplier Name"]
        self.assertEqual(supplier["source_type"], "label")
        self.assertEqual(supplier["source_label"], "Supplier")
        self.assertTrue(supplier["locked"])
        self.assertEqual(supplier["extras"], 0)
        # Every occurrence stays available for dragging, in its own document section.
        self.assertEqual(len(board["documents"]), 2)
        self.assertEqual([item["label"] for item in board["documents"]["first.pdf · d1"]],
                         ["Supplier", "Invoice Number"])
        self.assertEqual([group["name"] for group in board["groups"]], ["Supplier Details"])

    def test_label_drop_replaces_the_slot_without_touching_the_template(self) -> None:
        app._apply_board_map("dock", self.template, {
            "target_label": "Supplier Name", "source_type": "label",
            "source_id": "Vendor", "source_label": "Vendor"})
        board = app._template_apply_board("dock", self.template, self.records)
        slot = board["mappings"]["Supplier Name"]
        self.assertEqual(slot["source_label"], "Vendor")
        self.assertFalse(slot["locked"])
        self.assertEqual(slot["extras"], 1)          # the template's own "Supplier" source
        self.assertEqual(slot["extra_sources"], ["Supplier"])
        self.assertEqual(app.approved_mappings("dock", "t1"), {"Vendor": "Supplier Name"})
        # The template's own source wiring is workspace-wide and must stay untouched.
        self.assertEqual(
            [(row["source_type"], row["source_id"], row["destination_label"])
             for row in app.template_field_rows("t1")],
            [("label", "Supplier", "Supplier Name"),
             ("label", "Invoice Number", "Invoice Number")])

    def test_group_drop_overrides_the_template_destination_for_this_docket(self) -> None:
        client_b = next(row for row in app.list_templates("dock") if row["id"] == "t2")
        before, _ = app.client_template_records("dock", client_b)
        self.assertEqual([(row["label"], row["record_id"]) for row in before],
                         [("Supplier Name", "f1"), ("Invoice Number", "f3")])
        app._apply_board_map("dock", client_b, {
            "target_label": "Invoice Number", "source_type": "group",
            "source_id": "g1", "source_label": "Supplier Details"})
        after, missing = app.client_template_records("dock", client_b)
        self.assertIn(("Invoice Number", "f1"), [(row["label"], row["record_id"]) for row in after])
        self.assertNotIn(("Supplier Name", "f1"),
                         [(row["label"], row["record_id"]) for row in after])
        self.assertEqual(missing, ["Supplier Name"])
        settings = app._template_apply_board("dock", client_b, self.records)
        self.assertEqual(settings["mappings"]["Invoice Number"]["source_label"], "Supplier Details")
        self.assertTrue(settings["mappings"]["Invoice Number"]["locked"] is False)
        self.assertNotIn("Supplier Name", settings["mappings"])

    def test_group_drop_on_a_label_without_a_template_source_exports_its_primary(self) -> None:
        client_a = next(row for row in app.list_templates("dock") if row["id"] == "t1")
        self.assertEqual(app.client_template_records("dock", client_a)[1], ["Vehicle Number"])
        app._apply_board_map("dock", client_a, {
            "target_label": "Vehicle Number", "source_type": "group",
            "source_id": "g1", "source_label": "Supplier Details"})
        records, missing = app.client_template_records("dock", client_a)
        self.assertIn(("Vehicle Number", "f1"),
                      [(row["label"], row["record_id"]) for row in records])
        self.assertEqual(missing, [])

    def test_unmap_restores_the_templates_own_destination(self) -> None:
        map_group_result = app._apply_board_map("dock", self.template, {
            "target_label": "Supplier Name", "source_type": "label",
            "source_id": "Vendor", "source_label": "Vendor"})
        self.assertIn("Supplier Name", map_group_result)
        message = app._apply_board_unmap("dock", self.template, {
            "target_label": "Supplier Name", "source_type": "label",
            "source_id": "Vendor", "source_label": "Vendor"})
        self.assertIn("no longer mapped", message)
        board = app._template_apply_board("dock", self.template, self.records)
        self.assertEqual(board["mappings"]["Supplier Name"]["source_label"], "Supplier")

    def test_unmapping_a_namesake_label_is_remembered_as_a_rejection(self) -> None:
        # The Apply tab auto-approves namesake labels on every rerun, so removing one must
        # record the "no"; otherwise the pill would come straight back.
        app._apply_board_map("dock", self.template, {
            "target_label": "Invoice Number", "source_type": "label",
            "source_id": "Invoice Number", "source_label": "Invoice Number"})
        self.assertIn("Invoice Number", app.approved_mappings("dock", "t1"))
        message = app._apply_board_unmap("dock", self.template, {
            "target_label": "Invoice Number", "source_type": "label",
            "source_id": "Invoice Number", "source_label": "Invoice Number"})
        self.assertIn("no longer mapped", message)
        self.assertNotIn("Invoice Number", app.approved_mappings("dock", "t1"))
        self.assertIn(("Invoice Number", "Invoice Number"),
                      app.rejected_suggestions("dock", "t1"))

    def test_unknown_target_and_source_are_rejected(self) -> None:
        with self.assertRaises(ValueError):
            app._apply_board_map("dock", self.template, {
                "target_label": "Nope", "source_type": "label",
                "source_id": "Vendor", "source_label": "Vendor"})
        with self.assertRaises(ValueError):
            app._apply_board_map("dock", self.template, {
                "target_label": "Supplier Name", "source_type": "label",
                "source_id": "Ghost", "source_label": "Ghost"})
        with self.assertRaises(ValueError):
            app._apply_board_map("dock", self.template, {
                "target_label": "Supplier Name", "source_type": "group",
                "source_id": "g-missing", "source_label": "Ghost"})

    def test_occurrences_are_never_removed_by_mapping(self) -> None:
        before = self.db_fact_snapshot()
        app._apply_board_map("dock", self.template, {
            "target_label": "Supplier Name", "source_type": "group",
            "source_id": "g1", "source_label": "Supplier Details"})
        self.assertEqual(self.db_fact_snapshot(), before)

    def db_fact_snapshot(self) -> list:
        connection = sqlite3.connect(self.path)
        try:
            return [tuple(row) for row in connection.execute(
                "SELECT id, label, value, confidence_score FROM facts ORDER BY id")]
        finally:
            connection.close()


if __name__ == "__main__":
    unittest.main()
