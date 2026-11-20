"""Regression tests for the extraction request shape: image size, prompt fields, parsing."""

import io
import json
import unittest

from PIL import Image

import app


def _jpeg(width: int, height: int) -> bytes:
    buffer = io.BytesIO()
    Image.new("RGB", (width, height), "white").save(buffer, format="JPEG", quality=90)
    return buffer.getvalue()


class DownscaleTests(unittest.TestCase):
    """Images above the pixel cap are shrunk; everything else is left alone."""

    def test_image_under_the_cap_is_returned_byte_for_byte(self):
        data = _jpeg(900, 700)
        blob, mime = app.downscale_image(data, "image/jpeg")
        self.assertEqual(blob, data)
        self.assertEqual(mime, "image/jpeg")

    def test_large_scan_is_capped_on_its_long_edge(self):
        data = _jpeg(2550, 1913)
        blob, mime = app.downscale_image(data, "image/jpeg")
        width, height = Image.open(io.BytesIO(blob)).size
        self.assertEqual(max(width, height), app.MAX_IMAGE_EDGE)
        self.assertEqual(mime, "image/jpeg")
        self.assertLess(len(blob), len(data))

    def test_non_image_payload_is_untouched(self):
        data = b"a,b,c\n1,2,3\n"
        self.assertEqual(app.downscale_image(data, "text/csv"), (data, "text/csv"))

    def test_unreadable_image_falls_back_to_the_original_bytes(self):
        data = b"\xff\xd8not really a jpeg"
        self.assertEqual(app.downscale_image(data, "image/jpeg"), (data, "image/jpeg"))


class UnitTests(unittest.TestCase):
    """make_units must carry the shrunken request copy, not the stored original."""

    def test_units_for_a_large_photo_carry_the_downscaled_copy(self):
        data = _jpeg(2550, 1913)
        doc = {"id": "d", "filename": "slip.jpg", "data": data, "mime": "image/jpeg",
               "page_count": 1, "pages": [{"page_number": 1, "text": ""}], "units": []}
        units = app.make_units(doc)
        self.assertEqual(len(units), 1)
        self.assertLess(len(units[0]["data"]), len(data))
        self.assertEqual(doc["data"], data)  # stored bytes are never modified


class PayloadTests(unittest.TestCase):
    """Bounding boxes were dropped from the prompt; parsing must not require them."""

    def test_facts_parse_without_box_2d_and_no_box_key_is_recorded(self):
        payload = {
            "documents": [{
                "document": "P1 | slip.jpg",
                "document_type": "weighment_slip",
                "facts": [{
                    "page_number": 1, "label": "Supplier Name", "value": "ACME",
                    "confidence_score": 90, "legibility": "CLEAR",
                }],
            }],
            "cross_references": [],
        }
        by_label, _ = app.parse_batch_payload(json.dumps(payload), ["slip.jpg"])
        facts = by_label["slip.jpg"]["facts"]
        self.assertEqual(len(facts), 1)
        self.assertEqual(facts[0]["value"], "ACME")
        self.assertNotIn("_box_2d", facts[0])

    def test_box_2d_returned_by_an_old_prompt_is_ignored(self):
        payload = {"documents": [{
            "document": "slip.jpg", "document_type": "weighment_slip",
            "facts": [{"page_number": 1, "label": "Supplier Name", "value": "ACME",
                       "confidence_score": 90, "box_2d": [1, 2, 3, 4]}],
        }], "cross_references": []}
        by_label, _ = app.parse_batch_payload(json.dumps(payload), ["slip.jpg"])
        self.assertNotIn("_box_2d", by_label["slip.jpg"]["facts"][0])


if __name__ == "__main__":
    unittest.main()
