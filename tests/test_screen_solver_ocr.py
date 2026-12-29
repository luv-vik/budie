"""Regression tests for TechGig-style OCR option parsing, noise filtering, and Vision fallback."""

from __future__ import annotations

import importlib.util
import sys
import types
import unittest
from pathlib import Path
from unittest import mock

ROOT_DIR = Path(__file__).resolve().parents[1]
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

# Allow importing src.screen_solver even in environments without PyQt6 / httpx installed.
if importlib.util.find_spec("PyQt6") is None:
    pyqt6 = types.ModuleType("PyQt6")
    qtcore = types.ModuleType("PyQt6.QtCore")

    class _DummySignal:
        def __init__(self, *args, **kwargs):
            pass

    class _DummyQThread:
        def __init__(self, *args, **kwargs):
            pass

    qtcore.QThread = _DummyQThread
    qtcore.pyqtSignal = _DummySignal
    pyqt6.QtCore = qtcore
    sys.modules["PyQt6"] = pyqt6
    sys.modules["PyQt6.QtCore"] = qtcore

if importlib.util.find_spec("httpx") is None:
    httpx_stub = types.ModuleType("httpx")
    sys.modules["httpx"] = httpx_stub

from src.screen_solver import (
    OPTION_REGEX,
    _ocr_extraction_looks_broken,
    extract_test_question_and_options,
    sort_ocr_boxes_topologically,
)


class TestScreenSolverOCRRegressions(unittest.TestCase):
    def test_bare_digit_does_not_match_as_option_six(self) -> None:
        # Regression for row 1443: "6 warnings" parsed as "Option 6: warnings"
        self.assertIsNone(OPTION_REGEX.match("6 warnings"))
        self.assertIsNone(OPTION_REGEX.match("4 marks"))
        # Punctuated numeric options still work
        m = OPTION_REGEX.match("2. Enable MFA")
        self.assertIsNotNone(m)

    def test_noise_sidebar_and_footer_filtered(self) -> None:
        raw = "\n".join([
            "Question 3 · CyberSecurity · 4 marks",
            "What is the most effective remediation step for Golden SAML?",
            "Select your answer",
            "A) Rotate the KRBTGT password twice.",
            "B) Generate a new Token Signing Certificate on AD FS.",
            "C) Implement Conditional Access policies.",
            "D) Revoke all refresh tokens in Entra ID.",
            "Save & next >",
            "ACTIVITY",
            "8 warnings",
            "Copy blocked",
            "Right-click blocked",
            "11:01:16 PM",
        ])
        q, opts, _ = extract_test_question_and_options(raw)
        self.assertIn("Golden SAML", q)
        self.assertEqual(len(opts), 4)
        joined = " ".join(opts).lower()
        self.assertNotIn("save & next", joined)
        self.assertNotIn("copy blocked", joined)
        self.assertNotIn("right-click blocked", joined)
        self.assertNotIn("8 warnings", joined)

    def test_detects_merged_option_and_letter_gap_for_vision_fallback(self) -> None:
        # Regression for row 1448: Option A and B merged; B missing
        broken_merged = [
            "Option A: Rotate the KRBTGT account password twice on the on-premises Domain Controllers to invalidate all Kerberos Ticket Granting Tickets (TGTs) and clear the ticket cache. Generate a new Token Signing Certificate on the AD FS server and update the federation metadata in Entra ID, ensuring the old compromised certificate is fully decommissioned.",
            "Option C: Implement Conditional Access policies.",
            "Option D: Revoke all refresh tokens.",
        ]
        is_broken, reason = _ocr_extraction_looks_broken(
            "What is the most effective remediation step?", broken_merged
        )
        self.assertTrue(is_broken, reason)

        # Missing options on a '?' question
        is_broken2, _ = _ocr_extraction_looks_broken(
            "What is the most effective remediation step to invalidate persistent access?",
            [],
        )
        self.assertTrue(is_broken2)

        # Clean 4-option MCQ should NOT trigger broken flag
        clean_opts = [
            "Option A: Rotate the KRBTGT account password twice.",
            "Option B: Generate a new Token Signing Certificate on AD FS.",
            "Option C: Implement Conditional Access policies.",
            "Option D: Revoke all refresh tokens.",
        ]
        is_broken3, reason3 = _ocr_extraction_looks_broken(
            "What is the most effective remediation step?", clean_opts
        )
        self.assertFalse(is_broken3, reason3)

    def test_right_activity_sidebar_excluded_from_main_question_column(self) -> None:
        # Simulate two-column TechGig layout: question on left, ACTIVITY sidebar on right
        boxes = [
            ([[100, 120], [580, 120], [580, 145], [100, 145]], "Which remediation invalidates Golden SAML?"),
            ([[100, 190], [560, 190], [560, 215], [100, 215]], "A) Rotate KRBTGT twice"),
            ([[100, 240], [580, 240], [580, 265], [100, 265]], "B) Rotate AD FS Token Signing Certificate"),
            ([[100, 290], [560, 290], [560, 315], [100, 315]], "C) Enable Conditional Access"),
            ([[820, 120], [960, 120], [960, 145], [820, 145]], "ACTIVITY"),
            ([[820, 155], [960, 155], [960, 180], [820, 180]], "8 warnings"),
            ([[820, 190], [980, 190], [980, 215], [820, 215]], "Copy blocked"),
            ([[820, 240], [990, 240], [990, 265], [820, 265]], "Right-click blocked"),
            ([[820, 290], [960, 290], [960, 315], [820, 315]], "Verified Active"),
        ]
        lines = sort_ocr_boxes_topologically(boxes)
        joined = " ".join(lines).lower()
        self.assertIn("golden saml", joined)
        self.assertIn("token signing certificate", joined)
        self.assertNotIn("copy blocked", joined)
        self.assertNotIn("right-click blocked", joined)

    def test_vision_error_does_not_emit_fake_cap_theorem_mock(self) -> None:
        from src.screen_solver import ScreenSolverWorker

        worker = ScreenSolverWorker.__new__(ScreenSolverWorker)
        worker._mock_mode = False
        worker.vision_provider = "nvidia"
        worker.vision_base_url = "https://example.invalid/v1"
        worker.vision_api_key = "test-key"
        worker.vision_model = "nvidia/nemotron-3.5-super-vl-120b-a12b"
        worker.system_prompt = "sys"
        worker.solver_mode = "brief"
        worker.concise_answer = True
        worker.max_tokens = 256
        worker._detected_content_kind = "question"
        worker._current_is_multi_select = False
        worker._force_auto_vision_prompt = True

        emitted_errors: list[str] = []
        emitted_answers: list[str] = []
        worker.error = types.SimpleNamespace(emit=emitted_errors.append)
        worker.solved = types.SimpleNamespace(emit=emitted_answers.append)
        worker._emit_answer = emitted_answers.append

        with mock.patch("src.screen_solver.httpx") as mock_httpx:
            mock_httpx.Client.side_effect = RuntimeError("timeout")
            worker._solve_with_openai("ZmFrZQ==")

        self.assertTrue(emitted_errors)
        self.assertEqual(emitted_answers, [])


if __name__ == "__main__":
    unittest.main()
