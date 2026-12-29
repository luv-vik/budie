"""Tests for gaze-optics physics simulator, speaker voiceprint, keyword cue tracker, and UI."""

from __future__ import annotations

import math
import tempfile
import unittest
from pathlib import Path

import numpy as np
from PyQt6.QtWidgets import QApplication

from src.config_loader import AppConfig, UIConfig
from src.ui_overlay import CareerContextDialog, OverlayWindow
from src.voice_cue_engine import (
    CueTracker,
    VoiceProfile,
    compare_display_layouts,
    delete_voice_profile,
    extract_keyword_cues,
    extract_voiceprint,
    load_voice_profile,
    save_voice_profile,
    voiceprint_similarity,
)


def _synth_voice(f0_hz: float, formant_scale: float = 1.0, duration_s: float = 1.8, sr: int = 16000, seed: int = 0) -> np.ndarray:
    """Synthesize a voiced speech-like harmonic signal with formant shaping & amplitude modulation."""
    rng = np.random.default_rng(seed)
    t = np.arange(int(sr * duration_s), dtype=np.float64) / float(sr)
    # Slow pitch drift simulating natural intonation
    f_inst = f0_hz * (1.0 + 0.04 * np.sin(2.0 * math.pi * 1.9 * t))
    phase = 2.0 * math.pi * np.cumsum(f_inst) / float(sr)
    sig = np.zeros_like(t)
    formants = [520.0 * formant_scale, 1450.0 * formant_scale, 2600.0 * formant_scale]
    max_h = min(22, int((sr * 0.45) / f0_hz))
    for h in range(1, max_h + 1):
        freq = h * f0_hz
        gain = sum(math.exp(-((freq - fm) / 280.0) ** 2) for fm in formants) + 0.06
        sig += (gain / float(h ** 0.5)) * np.sin(h * phase)
    # Syllable-rate amplitude envelope
    env = 0.55 + 0.45 * np.maximum(0.0, np.sin(2.0 * math.pi * 3.8 * t))
    noise = rng.normal(0.0, 0.008, size=t.shape)
    out = (sig * env) / max(1e-6, np.max(np.abs(sig))) * 0.35 + noise
    return out.astype(np.float32)


class TestVoiceCueEngine(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.app = QApplication.instance() or QApplication([])

    def test_gaze_physics_simulation(self) -> None:
        results = compare_display_layouts(viewing_distance_cm=60.0, screen_width_cm=34.4, camera_offset_cm=1.2, cue_words=3)
        self.assertEqual(len(results), 3)
        full_hud, wide_strip, foveal = results
        self.assertFalse(full_hud.within_eye_contact_cone)
        self.assertFalse(wide_strip.within_eye_contact_cone)
        self.assertTrue(foveal.within_eye_contact_cone)
        self.assertEqual(foveal.return_sweeps_per_min, 0.0)
        self.assertLess(foveal.theta_horizontal_half_deg, 4.0)
        self.assertLess(foveal.theta_vertical_deg, 5.0)
        self.assertGreater(foveal.naturalness_score, wide_strip.naturalness_score)
        self.assertGreater(wide_strip.naturalness_score, full_hud.naturalness_score)

    def test_voiceprint_distinguishes_speakers_and_persists(self) -> None:
        s1_a = extract_voiceprint(_synth_voice(125.0, formant_scale=0.90, seed=1))
        s1_b = extract_voiceprint(_synth_voice(130.0, formant_scale=0.92, seed=2))
        s2 = extract_voiceprint(_synth_voice(235.0, formant_scale=1.28, seed=3))
        self.assertIsNotNone(s1_a)
        self.assertIsNotNone(s1_b)
        self.assertIsNotNone(s2)

        sim_same = voiceprint_similarity(s1_a, s1_b)
        sim_diff = voiceprint_similarity(s1_a, s2)
        self.assertGreater(sim_same, 0.85)
        self.assertLess(sim_diff, sim_same - 0.15)

        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "voice_profile.json"
            prof = VoiceProfile(speaker_label="Vimal")
            prof.update_with_sample(s1_a)
            prof.update_with_sample(s1_b)
            self.assertEqual(prof.sample_count, 2)
            self.assertTrue(save_voice_profile(prof, path))

            loaded = load_voice_profile(path)
            self.assertIsNotNone(loaded)
            self.assertTrue(loaded.is_enrolled)
            self.assertEqual(loaded.sample_count, 2)
            self.assertGreater(voiceprint_similarity(loaded.to_dict(), s1_b), 0.85)
            self.assertTrue(delete_voice_profile(path))
            self.assertIsNone(load_voice_profile(path))

    def test_keyword_cue_extraction_and_speech_sync(self) -> None:
        answer = (
            "**Direct Architecture:** Use a sliding-window counter backed by Redis Cluster "
            "with atomic Lua scripts to enforce rate limits cleanly.\n\n"
            "```python\n"
            "def allow(key):\n"
            "    return True\n"
            "```\n"
        )
        cues3 = extract_keyword_cues(answer, chunk_size=3)
        self.assertTrue(len(cues3) >= 3)
        for c in cues3:
            self.assertGreaterEqual(len(c.split()), 2)
            self.assertLessEqual(len(c.split()), 3)

        tracker = CueTracker(chunk_size=3)
        tracker.set_answer(answer)
        self.assertEqual(tracker.index, 0)
        # Simulate saying keywords from the first cue
        first_words = tracker.current_cue
        nxt = tracker.process_spoken_text(f"So basically we use a {first_words}", now=100.0)
        self.assertEqual(nxt, 1)
        # Lookahead jump if speaker paraphrases past cue 1 into cue 2
        cue2_words = tracker.cues[2] if len(tracker.cues) > 2 else tracker.current_cue
        if len(tracker.cues) > 2:
            jumped = tracker.process_spoken_text(f"implemented with {cue2_words}", now=102.0)
            self.assertIsNotNone(jumped)
            self.assertGreaterEqual(jumped, 2)

        # Cadence fallback advances after sustained verified speech
        tracker.reset()
        self.assertIsNone(tracker.process_cadence(0.6, seconds_per_cue=1.5))
        self.assertEqual(tracker.process_cadence(1.1, seconds_per_cue=1.5), 1)

    def test_overlay_cue_mode_and_settings_voice_tab(self) -> None:
        ov = OverlayWindow(UIConfig(theme="dark", width=560, height=580, stealth=False))
        ov.show()
        self.app.processEvents()
        self.assertTrue(hasattr(ov, "btn_cue_mode"))
        self.assertTrue(hasattr(ov, "btn_strip_cue"))

        ov.set_cue_mode_active(True)
        ov.set_cue_display("Redis Cluster Lua", index=1, total=6)
        ov.set_cue_voice_state("matched", 0.89)
        self.app.processEvents()
        self.assertTrue(ov.cue_mode_card.isVisible())
        self.assertLessEqual(ov.width(), 320)
        self.assertEqual(ov.lbl_cue_text.text(), "Redis Cluster Lua")
        self.assertEqual(ov.lbl_cue_counter.text(), "2/6")
        ov.set_cue_mode_active(False)
        ov.close()

        cfg = AppConfig()
        with tempfile.TemporaryDirectory() as tmp:
            cfg.root_dir = Path(tmp)
            cfg.update_voice_cue_settings(chunk_size=2, sync_mode="voice_cadence", similarity_threshold=0.78)
            dlg = CareerContextDialog(cfg, parent=None, theme="dark")
            dlg.show()
            self.app.processEvents()
            self.assertEqual(dlg.tabs.count(), 7)
            self.assertIn("Voice Cue", dlg.tabs.tabText(6))
            self.assertIn("Foveal Camera Cue", dlg.lbl_gaze_sim_table.text())
            self.assertEqual(dlg.combo_vc_chunk.currentData(), 2)
            self.assertEqual(dlg.combo_vc_sync_mode.currentData(), "voice_cadence")
            dlg.close()


if __name__ == "__main__":
    unittest.main()
