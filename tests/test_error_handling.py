"""Regression tests for transient-error classification and payload repair."""

import unittest
from types import SimpleNamespace
from unittest.mock import patch

import app

PAYLOAD = ('{"documents":[{"document":"doc.pdf","document_type":"Invoice",'
           '"facts":[{"label":"Invoice Number","value":"INV-1",'
           '"evidence":"INV-1","confidence_score":90}]}],"cross_references":[]}')


class ClassifyErrorTests(unittest.TestCase):
    """503/504 are model-side availability faults and must cooldown, not fail fast."""

    def test_503_high_demand_gets_a_short_model_cooldown(self):
        exc = RuntimeError(
            "503 UNAVAILABLE. {'error': {'code': 503, 'message': "
            "'This model is currently experiencing high demand.'}}"
        )
        self.assertEqual(app.classify_error(exc), app.AVAILABILITY_COOLDOWN_SECONDS)

    def test_504_deadline_exceeded_gets_a_short_model_cooldown(self):
        self.assertEqual(app.classify_error(RuntimeError("504 DEADLINE_EXCEEDED")),
                         app.AVAILABILITY_COOLDOWN_SECONDS)

    def test_quota_and_auth_classification_is_unchanged(self):
        self.assertEqual(app.classify_error(RuntimeError("429 RESOURCE_EXHAUSTED quota")),
                         app.KEY_COOLDOWN_SECONDS)
        self.assertEqual(app.classify_error(RuntimeError("401 API_KEY_INVALID")),
                         app.AUTH_COOLDOWN_SECONDS)

    def test_client_side_errors_still_get_no_cooldown(self):
        self.assertIsNone(app.classify_error(RuntimeError("400 INVALID_ARGUMENT bad request")))


class AvailabilityFailoverTests(unittest.TestCase):
    """A busy model must drop to the next ladder rung instead of failing the batch."""

    def _keys(self):
        return [dict(id=key, key=key, masked=f"mask-{key}") for key in ("a", "b")]

    def _unit(self):
        return {"label": "doc.pdf", "data": b"%PDF-1.4 fake", "mime": "application/pdf",
                "pages": 1}

    def test_503_on_first_model_falls_through_to_the_next(self):
        class Client:
            def __init__(self):
                self.calls = []
                self.models = self

            def generate_content(self, **kwargs):
                model = kwargs.get("model")
                self.calls.append(model)
                if model == "busy-model":
                    raise RuntimeError("503 UNAVAILABLE high demand")
                return SimpleNamespace(text=PAYLOAD,
                                       candidates=[SimpleNamespace(finish_reason="STOP")])

        clients = {key: Client() for key in ("a", "b")}
        with patch.object(app, "GEMINI_MODELS", ["busy-model", "good-model"]), \
             patch.object(app, "make_client", side_effect=lambda key: clients[key]), \
             patch.object(app.types, "GenerateContentConfig",
                          side_effect=lambda **kwargs: kwargs), \
             patch.object(app, "cooldown_remaining", return_value=0), \
             patch.object(app, "set_cooldown"):
            parsed, used = app.call_gemini_batch([self._unit()], self._keys())

        self.assertEqual(parsed[0]["doc.pdf"]["facts"][0]["value"], "INV-1")
        self.assertIn("good-model", used)
        # The busy model is tried once on the first key only, then skipped: the
        # remaining keys must not be hammered against a model that just said 503.
        self.assertEqual(clients["a"].calls, ["busy-model", "good-model"])
        self.assertEqual(clients["b"].calls, [])  # success on key a ends the search

    def test_all_models_unavailable_fails_fast_without_sleeping(self):
        class Client:
            def __init__(self):
                self.calls = 0
                self.models = self

            def generate_content(self, **kwargs):
                self.calls += 1
                raise RuntimeError("503 UNAVAILABLE high demand")

        client = Client()
        with patch.object(app, "GEMINI_MODELS", ["m1", "m2"]), \
             patch.object(app, "make_client", side_effect=lambda key: client), \
             patch.object(app.types, "GenerateContentConfig",
                          side_effect=lambda **kwargs: kwargs), \
             patch.object(app, "cooldown_remaining", return_value=0), \
             patch.object(app, "set_cooldown"), \
             patch.object(app.time, "sleep") as sleeper:
            with self.assertRaises(RuntimeError):
                app.call_gemini_batch([self._unit()], self._keys())
        # One attempt per model, then out: no tight hammering loop, no sleeps.
        self.assertEqual(client.calls, 2)
        sleeper.assert_not_called()


class PayloadRepairTests(unittest.TestCase):
    """A trailing comma must not cost the whole document's facts."""

    def test_trailing_comma_inside_facts_array_is_rescued(self):
        payload = ('{"documents":[{"document":"doc.pdf","document_type":"Invoice",'
                   '"facts":[{"label":"Invoice Number","value":"INV-1",'
                   '"confidence_score":90},]}],"cross_references":[]}')
        by_label, _ = app.parse_batch_payload(payload, ["doc.pdf"])
        self.assertEqual(by_label["doc.pdf"]["facts"][0]["value"], "INV-1")

    def test_trailing_comma_after_last_property_is_rescued(self):
        payload = ('{"documents":[{"document":"doc.pdf","facts":[]}],'
                   '"cross_references":[],}')
        by_label, _ = app.parse_batch_payload(payload, ["doc.pdf"])
        self.assertEqual(by_label["doc.pdf"]["facts"], [])

    def test_genuinely_malformed_payload_still_raises(self):
        with self.assertRaises(ValueError):
            app.parse_batch_payload('{"documents": [oops}', ["doc.pdf"])


if __name__ == "__main__":
    unittest.main()
