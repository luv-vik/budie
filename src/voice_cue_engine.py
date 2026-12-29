"""Gaze-optics physics simulator, speaker voiceprint engine, and voice-synced keyword cue tracker.

Helps candidates deliver natural, unscripted-sounding answers by:
1. Modeling the optics & eye-saccade physics of webcam eye contact vs. reading cues
   (vertical/horizontal gaze angles, return-sweep rate, foveal span).
2. Enrolling and persisting the user's own voiceprint (pure NumPy MFCC + CMN + pitch
   + spectral fingerprint, zero heavy ML downloads) so cue sync locks to *your* voice
   and ignores the interviewer or background audio.
3. Distilling full markdown/STAR answers into crisp 2-3 word keyword cue chunks.
4. Advancing one 2-3 word cue at a time as you speak those words (or smoothly on
   verified-voice cadence when paraphrasing).
"""

from __future__ import annotations

import json
import logging
import math
import re
import threading
import time
from dataclasses import asdict, dataclass, field
from datetime import datetime
from difflib import SequenceMatcher
from pathlib import Path
from typing import Callable, List, Optional, Sequence, Tuple

import numpy as np
from PyQt6.QtCore import QThread, pyqtSignal

try:
    import soundcard as sc
except Exception:  # pragma: no cover - optional hardware dependency
    sc = None

try:
    from .transcriber import WhisperModel, preprocess_call_audio, transcribe_float_audio
except ImportError:  # pragma: no cover
    from src.transcriber import WhisperModel, preprocess_call_audio, transcribe_float_audio

logger = logging.getLogger(__name__)

# ---------------------------------------------------------------------------
# 1. Gaze-Optics & Reading-Cue Physics Simulator
# ---------------------------------------------------------------------------


@dataclass
class GazeSimulationResult:
    """Computed ocular-kinematics metrics for a given HUD layout geometry."""

    layout_name: str
    width_cm: float
    vertical_offset_cm: float
    words_per_chunk: int
    theta_vertical_deg: float       # Downward angle from webcam lens to cue center
    theta_horizontal_half_deg: float  # Half-width horizontal saccade angle
    theta_total_peak_deg: float     # Worst-case corner deflection angle from lens
    return_sweeps_per_min: float    # Left-to-right line-return eye jumps per minute
    fixations_per_chunk: float      # Eye fixations needed to read one chunk
    smooth_pursuit_risk: float      # 0..1 risk from continuous scrolling text
    reading_cue_score: float        # 0..100 (higher = more obviously reading)
    naturalness_score: float        # 0..100 (higher = more natural eye contact)
    within_eye_contact_cone: bool   # True when <= 5 deg vertical & <= 4 deg horiz half-angle
    summary: str


def simulate_gaze_physics(
    layout_name: str,
    width_cm: float,
    vertical_offset_cm: float,
    words_per_chunk: int,
    viewing_distance_cm: float = 60.0,
    speaking_wpm: float = 140.0,
    scrolling: bool = False,
) -> GazeSimulationResult:
    """Simulate eye-gaze geometry and saccade kinematics relative to a top-bezel webcam.

    Grounds angles in exact pinhole/viewing-triangle optics:
      theta_v = atan(vertical_offset / distance)
      theta_h_half = atan((width / 2) / distance)
      theta_peak = atan(hypot(vertical_offset, width / 2) / distance)

    Uses classic human gaze-perception thresholds (Chen 2002 / Vertegaal):
    vertical downward gaze <= ~5 deg and horizontal excursion <= ~4 deg keep
    perceived eye contact inside the natural webcam cone.
    """
    d = max(25.0, float(viewing_distance_cm))
    w = max(1.0, float(width_cm))
    h = max(0.0, float(vertical_offset_cm))
    wpc = max(1, int(words_per_chunk))
    wpm = max(60.0, float(speaking_wpm))

    theta_v = math.degrees(math.atan2(h, d))
    theta_h_half = math.degrees(math.atan2(w * 0.5, d))
    theta_peak = math.degrees(math.atan2(math.hypot(h, w * 0.5), d))

    # Foveal + useful parafoveal word span at typical font sizes (~2.5 words / ~4.5 deg)
    avg_word_deg = (theta_h_half * 2.0) / max(1.0, wpc)
    # Single fixation comfortably covers ~4.5 deg (about 2-3 short words centered).
    fixations = max(1.0, (theta_h_half * 2.0) / 4.8) if wpc > 3 else max(1.0, wpc / 3.0)

    # Return sweeps occur whenever a reader jumps back across > 4 deg horizontal span.
    chunks_per_min = wpm / float(wpc)
    return_sweeps = chunks_per_min if (theta_h_half * 2.0) > 6.0 and wpc >= 5 else 0.0
    if scrolling:
        smooth_pursuit_risk = 0.85
    elif wpc >= 6:
        smooth_pursuit_risk = 0.35
    else:
        smooth_pursuit_risk = 0.0

    # Composite reading-cue visibility index (0 = indistinguishable from natural gaze, 100 = blatant reading)
    v_penalty = min(40.0, max(0.0, (theta_v - 1.5) * 4.2))
    h_penalty = min(35.0, max(0.0, (theta_h_half - 2.0) * 2.2))
    sweep_penalty = min(15.0, return_sweeps * 0.75)
    scroll_penalty = 10.0 * smooth_pursuit_risk

    cue_score = max(0.0, min(100.0, v_penalty + h_penalty + sweep_penalty + scroll_penalty))
    nat_score = round(100.0 - cue_score, 1)
    within_cone = (theta_v <= 5.0) and (theta_h_half <= 4.0)

    if within_cone and not scrolling and wpc <= 3:
        summary = "Single-fixation camera-line cue (minimal eye travel, zero return sweeps)"
    elif theta_v <= 5.0:
        summary = "Near webcam height, but horizontal span triggers scanning saccades"
    else:
        summary = "Below eye-contact cone; downward deflection & line scans are noticeable"

    return GazeSimulationResult(
        layout_name=layout_name,
        width_cm=round(w, 1),
        vertical_offset_cm=round(h, 1),
        words_per_chunk=wpc,
        theta_vertical_deg=round(theta_v, 2),
        theta_horizontal_half_deg=round(theta_h_half, 2),
        theta_total_peak_deg=round(theta_peak, 2),
        return_sweeps_per_min=round(return_sweeps, 1),
        fixations_per_chunk=round(fixations, 2),
        smooth_pursuit_risk=round(smooth_pursuit_risk, 2),
        reading_cue_score=round(cue_score, 1),
        naturalness_score=nat_score,
        within_eye_contact_cone=within_cone,
        summary=summary,
    )


def compare_display_layouts(
    viewing_distance_cm: float = 60.0,
    screen_width_cm: float = 34.4,
    camera_offset_cm: float = 1.2,
    cue_words: int = 3,
    speaking_wpm: float = 140.0,
) -> list[GazeSimulationResult]:
    """Compare standard overlay layouts vs. foveal camera-line 2-3 word cue mode."""
    # Foveal cue slot width scales gently with 2 vs 3 words (~5.8 cm for 2w, ~7.4 cm for 3w)
    foveal_w_cm = 5.8 if cue_words <= 2 else 7.4
    return [
        simulate_gaze_physics(
            layout_name="Full HUD Window (center-lower)",
            width_cm=max(16.0, screen_width_cm * 0.45),
            vertical_offset_cm=11.0,
            words_per_chunk=12,
            viewing_distance_cm=viewing_distance_cm,
            speaking_wpm=speaking_wpm,
            scrolling=True,
        ),
        simulate_gaze_physics(
            layout_name="Wide Top Bar Strip (90% width)",
            width_cm=max(18.0, screen_width_cm * 0.90),
            vertical_offset_cm=1.8,
            words_per_chunk=14,
            viewing_distance_cm=viewing_distance_cm,
            speaking_wpm=speaking_wpm,
            scrolling=False,
        ),
        simulate_gaze_physics(
            layout_name=f"Foveal Camera Cue ({cue_words} words)",
            width_cm=foveal_w_cm,
            vertical_offset_cm=max(0.5, camera_offset_cm),
            words_per_chunk=max(2, min(3, cue_words)),
            viewing_distance_cm=viewing_distance_cm,
            speaking_wpm=speaking_wpm,
            scrolling=False,
        ),
    ]


# ---------------------------------------------------------------------------
# 2. Pure-NumPy Speaker Voiceprint Enrollment & Verification
# ---------------------------------------------------------------------------


def _hz_to_mel(hz: np.ndarray | float) -> np.ndarray | float:
    return 2595.0 * np.log10(1.0 + np.asarray(hz, dtype=np.float64) / 700.0)


def _mel_to_hz(mel: np.ndarray | float) -> np.ndarray | float:
    return 700.0 * (10.0 ** (np.asarray(mel, dtype=np.float64) / 2595.0) - 1.0)


def _mel_filterbank(num_filters: int, n_fft: int, sample_rate: int, f_min: float = 80.0, f_max: float = 7600.0) -> np.ndarray:
    """Build triangular Mel filterbank matrix of shape (num_filters, n_fft//2 + 1)."""
    f_max = min(float(f_max), sample_rate * 0.5 - 50.0)
    mel_pts = np.linspace(_hz_to_mel(f_min), _hz_to_mel(f_max), num_filters + 2)
    hz_pts = _mel_to_hz(mel_pts)
    bins = np.floor((n_fft + 1) * hz_pts / float(sample_rate)).astype(int)
    n_bins = n_fft // 2 + 1
    fb = np.zeros((num_filters, n_bins), dtype=np.float64)
    for m in range(1, num_filters + 1):
        left, center, right = int(bins[m - 1]), int(bins[m]), int(bins[m + 1])
        center = max(left + 1, min(center, n_bins - 2))
        right = max(center + 1, min(right, n_bins - 1))
        for k in range(left, center):
            if 0 <= k < n_bins:
                fb[m - 1, k] = (k - left) / float(max(1, center - left))
        for k in range(center, right + 1):
            if 0 <= k < n_bins:
                fb[m - 1, k] = (right - k) / float(max(1, right - center))
    return fb


def _dct_matrix(n_mfcc: int, num_filters: int) -> np.ndarray:
    """Orthonormal Type-II DCT projection matrix."""
    n = np.arange(num_filters, dtype=np.float64)
    k = np.arange(n_mfcc, dtype=np.float64)[:, None]
    mat = np.cos(math.pi * k * (n + 0.5) / float(num_filters))
    mat[0] *= 1.0 / math.sqrt(num_filters)
    if n_mfcc > 1:
        mat[1:] *= math.sqrt(2.0 / num_filters)
    return mat


_FB_CACHE: dict[tuple[int, int, int], np.ndarray] = {}
_DCT_CACHE: dict[tuple[int, int], np.ndarray] = {}


def _estimate_frame_pitches(frames: np.ndarray, sample_rate: int, f_min: float = 65.0, f_max: float = 360.0) -> np.ndarray:
    """Fast autocorrelation pitch (F0 Hz) estimate over voiced frames."""
    if frames.shape[0] == 0:
        return np.zeros(0, dtype=np.float64)
    min_lag = max(2, int(sample_rate / f_max))
    max_lag = min(frames.shape[1] - 2, int(sample_rate / f_min))
    if max_lag <= min_lag:
        return np.zeros(0, dtype=np.float64)
    pitches: list[float] = []
    for frm in frames:
        energy = float(np.dot(frm, frm))
        if energy < 1e-6:
            continue
        x = frm - float(np.mean(frm))
        corr = np.correlate(x, x, mode="full")[len(x) - 1 :]
        if corr[0] <= 1e-8:
            continue
        seg = corr[min_lag : max_lag + 1]
        if seg.size == 0:
            continue
        lag_rel = int(np.argmax(seg))
        peak = float(seg[lag_rel] / corr[0])
        if peak >= 0.32:
            pitches.append(float(sample_rate) / float(min_lag + lag_rel))
    return np.asarray(pitches, dtype=np.float64)


def extract_voiceprint(float_audio: np.ndarray, sample_rate: int = 16000) -> Optional[dict]:
    """Compute a compact 43-dim speaker voiceprint + acoustic stats from float32 audio.

    Returns dict with keys: ``embedding`` (list[float]), ``pitch_hz``, ``pitch_iqr``,
    ``spectral_centroid_hz``, ``duration_s``, ``voiced_ratio``. Returns ``None`` if
    audio is too short or silent.
    """
    if float_audio is None:
        return None
    arr = np.asarray(float_audio, dtype=np.float64).ravel()
    min_samples = int(sample_rate * 0.40)
    if arr.size < min_samples:
        return None

    arr = arr - float(np.mean(arr))
    rms_all = float(np.sqrt(np.mean(arr * arr)))
    if rms_all < 0.0025:
        return None

    # Pre-emphasis sharpens vocal-tract formants
    emph = np.empty_like(arr)
    emph[0] = arr[0]
    emph[1:] = arr[1:] - 0.97 * arr[:-1]

    frame_len = int(sample_rate * 0.025)  # 25 ms
    hop = int(sample_rate * 0.010)        # 10 ms
    if emph.size < frame_len:
        return None
    n_frames = 1 + (emph.size - frame_len) // hop
    if n_frames < 8:
        return None

    idx = np.arange(frame_len)[None, :] + (np.arange(n_frames) * hop)[:, None]
    raw_frames = arr[idx]
    frames = emph[idx]
    frame_rms = np.sqrt(np.mean(raw_frames * raw_frames, axis=1))
    noise_est = float(np.percentile(frame_rms, 20))
    speech_thresh = max(0.003, noise_est * 2.1, rms_all * 0.45)
    voiced_mask = frame_rms >= speech_thresh
    if int(np.sum(voiced_mask)) < 6:
        voiced_mask = frame_rms >= max(0.002, float(np.percentile(frame_rms, 60)))
    voiced_ratio = float(np.mean(voiced_mask))
    v_frames = frames[voiced_mask]
    v_raw = raw_frames[voiced_mask]
    if v_frames.shape[0] < 6:
        return None

    window = np.hamming(frame_len)
    n_fft = 512
    spec = np.abs(np.fft.rfft(v_frames * window[None, :], n=n_fft, axis=1))
    power = (spec * spec) / float(n_fft)

    fb_key = (26, n_fft, int(sample_rate))
    fb = _FB_CACHE.get(fb_key)
    if fb is None:
        fb = _mel_filterbank(26, n_fft, int(sample_rate))
        _FB_CACHE[fb_key] = fb
    dct_key = (13, 26)
    dct = _DCT_CACHE.get(dct_key)
    if dct is None:
        dct = _dct_matrix(13, 26)
        _DCT_CACHE[dct_key] = dct

    mel_e = np.maximum(power @ fb.T, 1e-10)
    log_mel = np.log(mel_e)
    mfcc = log_mel @ dct.T  # (T, 13)
    # Remove c0 (overall volume) & apply mild per-utterance weighting on vocal-tract shape (c1..c12)
    mfcc_stat_mean = np.mean(mfcc[:, 1:], axis=0)          # 12 dims (timbre mean)
    mfcc_cmn = mfcc[:, 1:] - mfcc_stat_mean[None, :]
    mfcc_stat_std = np.std(mfcc_cmn, axis=0)               # 12 dims (timbre spread)
    if mfcc_cmn.shape[0] >= 3:
        delta = np.diff(mfcc_cmn, axis=0)
        delta_std = np.std(delta, axis=0)                  # 12 dims (speaking dynamics)
    else:
        delta_std = np.zeros(12, dtype=np.float64)

    # Pitch distribution (F0 median & IQR)
    pitches = _estimate_frame_pitches(v_raw[: min(len(v_raw), 180)], int(sample_rate))
    if pitches.size >= 3:
        pitch_hz = float(np.median(pitches))
        pitch_iqr = float(np.percentile(pitches, 75) - np.percentile(pitches, 25))
    else:
        pitch_hz = 0.0
        pitch_iqr = 0.0

    # Spectral centroid & 85% rolloff
    freqs = np.fft.rfftfreq(n_fft, d=1.0 / float(sample_rate))
    mag_sum = np.maximum(np.sum(spec, axis=1), 1e-10)
    centroids = (spec @ freqs) / mag_sum
    centroid_hz = float(np.median(centroids))
    cum = np.cumsum(power, axis=1)
    tot = np.maximum(cum[:, -1:], 1e-10)
    rolloff_idx = np.argmax(cum >= 0.85 * tot, axis=1)
    rolloff_hz = float(np.median(freqs[rolloff_idx]))

    # Assemble balanced 40-dim speaker vector:
    # Emphasize timbre (c1..c12 mean) + dynamics + normalized pitch/spectral features
    feat = np.concatenate([
        mfcc_stat_mean * 1.0,                                    # 12
        mfcc_stat_std * 0.45,                                    # 12
        delta_std * 0.35,                                        # 12
        np.asarray([
            math.log(max(pitch_hz, 60.0) / 150.0) * 2.5 if pitch_hz > 0 else 0.0,
            min(pitch_iqr / 120.0, 2.0),
            (centroid_hz - 1400.0) / 1200.0,
            (rolloff_hz - 3200.0) / 2200.0,
        ], dtype=np.float64),                                    # 4
    ])
    norm = float(np.linalg.norm(feat))
    if norm < 1e-8 or not np.isfinite(norm):
        return None
    emb = (feat / norm).astype(np.float64)

    return {
        "embedding": [round(float(x), 6) for x in emb],
        "pitch_hz": round(pitch_hz, 1),
        "pitch_iqr": round(pitch_iqr, 1),
        "spectral_centroid_hz": round(centroid_hz, 1),
        "duration_s": round(float(arr.size) / float(sample_rate), 2),
        "voiced_ratio": round(voiced_ratio, 3),
    }


def voiceprint_similarity(enrolled: dict, candidate: dict) -> float:
    """Compute calibrated speaker similarity in [0.0, 1.0] combining timbre cosine & pitch."""
    if not enrolled or not candidate:
        return 0.0
    e_vec = np.asarray(enrolled.get("embedding", []), dtype=np.float64)
    c_vec = np.asarray(candidate.get("embedding", []), dtype=np.float64)
    if e_vec.size == 0 or e_vec.size != c_vec.size:
        return 0.0
    e_n = float(np.linalg.norm(e_vec))
    c_n = float(np.linalg.norm(c_vec))
    if e_n < 1e-8 or c_n < 1e-8:
        return 0.0
    cos = float(np.dot(e_vec / e_n, c_vec / c_n))
    # Combine cosine similarity with soft pitch compatibility bonus/penalty when both voiced
    ep = float(enrolled.get("pitch_hz", 0.0) or 0.0)
    cp = float(candidate.get("pitch_hz", 0.0) or 0.0)
    if ep > 50.0 and cp > 50.0:
        semitone_diff = abs(12.0 * math.log2(cp / ep))
        # Natural within-speaker variation is ~0-5 semitones; >9 semitones strongly suggests different speaker
        if semitone_diff <= 4.5:
            pitch_adj = 0.04
        elif semitone_diff <= 8.0:
            pitch_adj = -0.04 * ((semitone_diff - 4.5) / 3.5)
        else:
            pitch_adj = -min(0.28, 0.04 + 0.04 * (semitone_diff - 8.0))
    else:
        pitch_adj = 0.0
    return max(0.0, min(1.0, cos + pitch_adj))


@dataclass
class VoiceProfile:
    """Persisted speaker voiceprint remembered across sessions."""

    speaker_label: str = "My Voice"
    embedding: List[float] = field(default_factory=list)
    pitch_hz: float = 0.0
    pitch_iqr: float = 0.0
    spectral_centroid_hz: float = 0.0
    sample_count: int = 0
    total_duration_s: float = 0.0
    updated_at: str = ""

    @property
    def is_enrolled(self) -> bool:
        return bool(self.embedding) and self.sample_count > 0

    def update_with_sample(self, sample: dict) -> None:
        """Blend a new voice sample into the rolling speaker voiceprint."""
        vec = np.asarray(sample["embedding"], dtype=np.float64)
        n = int(self.sample_count)
        if n <= 0 or len(self.embedding) != vec.size:
            merged = vec
            self.pitch_hz = float(sample.get("pitch_hz", 0.0))
            self.pitch_iqr = float(sample.get("pitch_iqr", 0.0))
            self.spectral_centroid_hz = float(sample.get("spectral_centroid_hz", 0.0))
            self.sample_count = 1
            self.total_duration_s = float(sample.get("duration_s", 0.0))
        else:
            prev = np.asarray(self.embedding, dtype=np.float64)
            merged = (prev * n + vec) / float(n + 1)
            norm = float(np.linalg.norm(merged))
            if norm > 1e-8:
                merged = merged / norm
            self.pitch_hz = round((self.pitch_hz * n + float(sample.get("pitch_hz", 0.0))) / float(n + 1), 1)
            self.pitch_iqr = round((self.pitch_iqr * n + float(sample.get("pitch_iqr", 0.0))) / float(n + 1), 1)
            self.spectral_centroid_hz = round(
                (self.spectral_centroid_hz * n + float(sample.get("spectral_centroid_hz", 0.0))) / float(n + 1),
                1,
            )
            self.sample_count = n + 1
            self.total_duration_s = round(self.total_duration_s + float(sample.get("duration_s", 0.0)), 2)

        norm = float(np.linalg.norm(merged))
        if norm > 1e-8:
            merged = merged / norm
        self.embedding = [round(float(x), 6) for x in merged]
        self.updated_at = datetime.now().strftime("%Y-%m-%d %H:%M")

    def to_dict(self) -> dict:
        return asdict(self)


def load_voice_profile(path: Path) -> Optional[VoiceProfile]:
    """Load a persisted speaker voiceprint from JSON, returning None if absent/invalid."""
    try:
        p = Path(path)
        if not p.is_file():
            return None
        data = json.loads(p.read_text(encoding="utf-8"))
        if not isinstance(data, dict) or not data.get("embedding"):
            return None
        return VoiceProfile(
            speaker_label=str(data.get("speaker_label", "My Voice")),
            embedding=[float(x) for x in data.get("embedding", [])],
            pitch_hz=float(data.get("pitch_hz", 0.0)),
            pitch_iqr=float(data.get("pitch_iqr", 0.0)),
            spectral_centroid_hz=float(data.get("spectral_centroid_hz", 0.0)),
            sample_count=int(data.get("sample_count", 0)),
            total_duration_s=float(data.get("total_duration_s", 0.0)),
            updated_at=str(data.get("updated_at", "")),
        )
    except Exception as exc:
        logger.warning("Failed to load voice profile from %s: %s", path, exc)
        return None


def save_voice_profile(profile: VoiceProfile, path: Path) -> bool:
    """Persist speaker voiceprint cleanly to JSON."""
    try:
        p = Path(path)
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text(json.dumps(profile.to_dict(), indent=2), encoding="utf-8")
        return True
    except Exception as exc:
        logger.warning("Failed to save voice profile to %s: %s", path, exc)
        return False


def delete_voice_profile(path: Path) -> bool:
    """Remove saved voiceprint from disk."""
    try:
        p = Path(path)
        if p.exists():
            p.unlink()
        return True
    except Exception as exc:
        logger.warning("Failed to delete voice profile %s: %s", path, exc)
        return False


# ---------------------------------------------------------------------------
# 3. Keyword Cue Extraction & Real-Time Speech-Sync Tracker
# ---------------------------------------------------------------------------

_CUE_STOPWORDS = frozenset({
    "a", "an", "and", "are", "as", "at", "be", "been", "being", "but", "by", "can",
    "could", "did", "do", "does", "for", "from", "had", "has", "have", "he", "her",
    "here", "him", "his", "how", "i", "if", "in", "into", "is", "it", "its", "just",
    "like", "may", "me", "might", "my", "no", "not", "of", "on", "or", "our", "out",
    "she", "should", "so", "some", "such", "than", "that", "the", "their", "them",
    "then", "there", "these", "they", "this", "those", "through", "to", "too", "up",
    "very", "was", "we", "were", "what", "when", "where", "which", "while", "who",
    "will", "with", "would", "you", "your",
})

_HEADER_PREFIX_RE = re.compile(
    r"^\s*(?:direct answer|direct architecture|situation|task|action|result(?:\s*&\s*reflection)?|"
    r"approach|optimal approach|problem summary|complexity|key edge cases|rationale|confidence|"
    r"why it'?s correct|core definition|key technical pillars|real-world example)\s*:?\s*",
    re.IGNORECASE,
)


def _normalize_word(word: str) -> str:
    return re.sub(r"[^a-z0-9]+", "", word.lower())


def _token_matches(spoken_tok: str, cue_tok: str) -> bool:
    """Fuzzy token match tolerant of plurals, gerunds, and minor Whisper typos."""
    if not spoken_tok or not cue_tok:
        return False
    if spoken_tok == cue_tok:
        return True
    if len(cue_tok) >= 4 and len(spoken_tok) >= 4:
        if spoken_tok.startswith(cue_tok[:4]) or cue_tok.startswith(spoken_tok[:4]):
            return True
    if len(cue_tok) >= 5 and SequenceMatcher(None, spoken_tok, cue_tok).ratio() >= 0.78:
        return True
    return False


def extract_keyword_cues(answer_text: str, chunk_size: int = 3, max_cues: int = 36) -> list[str]:
    """Distill a full markdown/STAR answer into short 2-3 word speaking keyword cues.

    Strips fenced code bodies, markdown formatting, and filler stopwords while
    keeping technical identifiers, acronyms, numbers, and key action verbs.
    """
    if not answer_text or not answer_text.strip():
        return []
    size = max(2, min(3, int(chunk_size)))

    # Replace fenced code blocks with concise spoken label so code doesn't spam cues
    cleaned = re.sub(
        r"```([A-Za-z0-9_+#.-]*)\n.*?```",
        lambda m: f" {m.group(1) or 'code'} snippet ",
        answer_text,
        flags=re.DOTALL,
    )
    cleaned = re.sub(r"`([^`]+)`", r" \1 ", cleaned)

    keywords: list[str] = []
    seen_recent: list[str] = []

    for raw_line in cleaned.splitlines():
        line = raw_line.strip()
        if not line:
            continue
        # Remove bullet/heading/bold markers
        line = re.sub(r"^(?:[-*•]+|\d+\.)\s+", "", line)
        line = re.sub(r"^#+\s+", "", line)
        line = line.replace("**", "").replace("__", "")
        line = _HEADER_PREFIX_RE.sub("", line).strip()
        if not line:
            continue

        # Tokenize preserving technical tokens like O(log n), Redis-Cluster, GlideAjax, 99.9%
        raw_tokens = re.findall(r"[A-Za-z0-9][A-Za-z0-9_./+#%-]*", line)
        for tok in raw_tokens:
            disp = tok.strip(".,;:!?()[]{}'\"")
            if not disp:
                continue
            low = disp.lower()
            if low in _CUE_STOPWORDS and not (len(disp) >= 2 and disp.isupper()):
                continue
            if len(low) == 1 and not low.isdigit():
                continue
            # Avoid immediate duplicate word spam
            if seen_recent and seen_recent[-1] == low:
                continue
            keywords.append(disp)
            seen_recent.append(low)
            if len(keywords) >= max_cues * size:
                break
        if len(keywords) >= max_cues * size:
            break

    if not keywords:
        # Fallback if answer was ultra-short stopwords
        words = [w.strip(".,;:!?*()[]`") for w in answer_text.split() if w.strip(".,;:!?*()[]`")]
        keywords = words[: max_cues * size]

    cues: list[str] = []
    i = 0
    while i < len(keywords) and len(cues) < max_cues:
        remaining = len(keywords) - i
        # Avoid a dangling 1-word tail by folding it into the previous cue when possible
        if remaining == 1 and cues and len(cues[-1].split()) < 3:
            cues[-1] = f"{cues[-1]} {keywords[i]}"
            break
        take = size
        if remaining == size + 1 and size == 3:
            # Split 4 trailing words cleanly as 2 + 2 instead of 3 + 1
            take = 2
        cues.append(" ".join(keywords[i : i + take]))
        i += take
    return cues


class CueTracker:
    """State machine that tracks the active 2-3 word cue and advances on spoken matches."""

    def __init__(self, chunk_size: int = 3) -> None:
        self.chunk_size = max(2, min(3, int(chunk_size)))
        self.cues: list[str] = []
        self._cue_tokens: list[list[str]] = []
        self.index: int = 0
        self._last_advance_at: float = 0.0
        self._speech_on_cue_s: float = 0.0
        self._matched_in_current: set[str] = set()

    def set_answer(self, answer_text: str, chunk_size: Optional[int] = None) -> list[str]:
        if chunk_size is not None:
            self.chunk_size = max(2, min(3, int(chunk_size)))
        self.cues = extract_keyword_cues(answer_text, chunk_size=self.chunk_size)
        self._cue_tokens = [
            [_normalize_word(w) for w in c.split() if _normalize_word(w)]
            for c in self.cues
        ]
        self.index = 0
        self._last_advance_at = 0.0
        self._speech_on_cue_s = 0.0
        self._matched_in_current.clear()
        return list(self.cues)

    @property
    def total(self) -> int:
        return len(self.cues)

    @property
    def current_cue(self) -> str:
        if not self.cues:
            return ""
        idx = max(0, min(self.index, len(self.cues) - 1))
        return self.cues[idx]

    @property
    def next_cue(self) -> str:
        if self.index + 1 < len(self.cues):
            return self.cues[self.index + 1]
        return ""

    @property
    def is_done(self) -> bool:
        return bool(self.cues) and self.index >= len(self.cues) - 1

    def step(self, delta: int) -> bool:
        if not self.cues:
            return False
        new_idx = max(0, min(len(self.cues) - 1, self.index + int(delta)))
        if new_idx != self.index:
            self.index = new_idx
            self._last_advance_at = time.monotonic()
            self._speech_on_cue_s = 0.0
            self._matched_in_current.clear()
            return True
        return False

    def reset(self) -> None:
        self.index = 0
        self._last_advance_at = time.monotonic()
        self._speech_on_cue_s = 0.0
        self._matched_in_current.clear()

    def process_spoken_text(self, spoken_text: str, now: Optional[float] = None) -> Optional[int]:
        """Advance cue index when *spoken_text* covers the current cue or jumps ahead.

        Returns the new index if advanced, else ``None``.
        """
        if not self.cues or self.index >= len(self.cues) - 1:
            return None
        ts = time.monotonic() if now is None else float(now)
        if self._last_advance_at > 0.0 and 0.0 <= (ts - self._last_advance_at) < 0.35:
            return None

        spoken_toks = [
            _normalize_word(w)
            for w in re.findall(r"[A-Za-z0-9_]+", spoken_text or "")
            if _normalize_word(w) and w.lower() not in _CUE_STOPWORDS
        ]
        if not spoken_toks:
            return None

        # 1. Accumulate matches on the current cue
        cur_toks = self._cue_tokens[self.index]
        for ct in cur_toks:
            if any(_token_matches(st, ct) for st in spoken_toks):
                self._matched_in_current.add(ct)

        needed = 1 if len(cur_toks) <= 2 else 2
        if cur_toks and len(self._matched_in_current) >= needed:
            self.step(1)
            self._last_advance_at = ts
            return self.index

        # 2. Lookahead jump if the speaker already moved into cue +1 or +2
        for look in (1, 2):
            nxt_idx = self.index + look
            if nxt_idx >= len(self._cue_tokens):
                break
            nxt_toks = self._cue_tokens[nxt_idx]
            if not nxt_toks:
                continue
            hits = sum(1 for nt in nxt_toks if any(_token_matches(st, nt) for st in spoken_toks))
            if hits >= (1 if len(nxt_toks) == 1 else min(2, len(nxt_toks))):
                self.index = min(len(self.cues) - 1, nxt_idx + (1 if hits == len(nxt_toks) and nxt_idx + 1 < len(self.cues) else 0))
                self._last_advance_at = ts
                self._speech_on_cue_s = 0.0
                self._matched_in_current.clear()
                return self.index

        return None

    def process_cadence(self, speech_seconds: float, seconds_per_cue: float = 1.55) -> Optional[int]:
        """Gentle paraphrase fallback: advance after sustained *verified* speaker talk time."""
        if not self.cues or self.index >= len(self.cues) - 1:
            return None
        self._speech_on_cue_s += max(0.0, float(speech_seconds))
        if self._speech_on_cue_s >= max(0.9, float(seconds_per_cue)):
            self.step(1)
            return self.index
        return None


# ---------------------------------------------------------------------------
# 4. Microphone Enrollment & Live Voice-Sync Workers
# ---------------------------------------------------------------------------


class MicEnrollWorker(QThread):
    """Records a short sample from the user's microphone and builds a voiceprint."""

    progress = pyqtSignal(float, float)      # elapsed_s, rms
    enrolled = pyqtSignal(dict)              # voiceprint sample dict
    failed = pyqtSignal(str)

    def __init__(self, duration_s: float = 5.0, sample_rate: int = 16000, parent=None) -> None:
        super().__init__(parent)
        self.duration_s = max(2.5, float(duration_s))
        self.sample_rate = int(sample_rate)
        self._stop = threading.Event()

    def stop(self) -> None:
        self._stop.set()

    def run(self) -> None:  # pragma: no cover - hardware-dependent
        if sc is None:
            self.failed.emit("Microphone capture unavailable ('soundcard' package missing).")
            return
        chunks: list[np.ndarray] = []
        block = max(512, int(self.sample_rate * 0.10))
        start = time.monotonic()
        try:
            mic = sc.default_microphone()
            if mic is None or getattr(mic, "isloopback", False):
                self.failed.emit("No physical microphone found. Connect a mic and try again.")
                return
            with mic.recorder(samplerate=self.sample_rate, channels=1) as rec:
                while not self._stop.is_set():
                    elapsed = time.monotonic() - start
                    if elapsed >= self.duration_s:
                        break
                    data = rec.record(numframes=block)
                    arr = np.asarray(data, dtype=np.float32)
                    if arr.ndim > 1:
                        arr = arr.mean(axis=1)
                    chunks.append(arr)
                    rms = float(np.sqrt(np.mean(arr * arr))) if arr.size else 0.0
                    self.progress.emit(min(elapsed, self.duration_s), rms)
        except Exception as exc:
            self.failed.emit(f"Microphone error: {exc}")
            return

        if not chunks:
            self.failed.emit("No audio recorded.")
            return
        full = np.concatenate(chunks)
        sample = extract_voiceprint(full, sample_rate=self.sample_rate)
        if sample is None:
            self.failed.emit("Audio was too quiet or short. Speak clearly at normal volume for ~5 seconds.")
            return
        self.enrolled.emit(sample)


class VoiceCueSyncWorker(QThread):
    """Matches live microphone speech against the user's enrolled voiceprint and emits spoken words.

    Can receive shared frames from ``AudioCaptureWorker`` via :meth:`push_mic_frame`
    (zero WASAPI device contention during Call Mode) or capture directly when no
    shared mic stream is active.
    """

    voice_state = pyqtSignal(str, float)    # state ("matched" | "unmatched" | "idle" | "no_profile"), similarity
    spoken_words = pyqtSignal(str, float)   # transcript snippet, similarity
    cadence_tick = pyqtSignal(float)        # active enrolled speech duration (seconds)

    def __init__(
        self,
        profile_getter: Callable[[], Optional[VoiceProfile]],
        sync_mode: str = "voice_keyword",
        similarity_threshold: float = 0.72,
        cadence_fallback: bool = True,
        whisper_model: str = "base",
        sample_rate: int = 16000,
        parent=None,
    ) -> None:
        super().__init__(parent)
        self._profile_getter = profile_getter
        self.sync_mode = sync_mode
        self.similarity_threshold = float(similarity_threshold)
        self.cadence_fallback = bool(cadence_fallback)
        self.whisper_model = whisper_model
        self.sample_rate = int(sample_rate)

        self._stop = threading.Event()
        self._active = threading.Event()
        self._use_external_frames = False
        self._buf_lock = threading.Lock()
        self._ring: list[np.ndarray] = []
        self._ring_samples = 0
        self._last_verify_at = 0.0
        self._last_stt_at = 0.0
        self._last_external_frame_at = 0.0
        self._noise_floor = 0.004
        self._last_state = ""

    def set_active(self, active: bool) -> None:
        if active:
            self._active.set()
        else:
            self._active.clear()
            with self._buf_lock:
                self._ring.clear()
                self._ring_samples = 0
            self._emit_state("idle", 0.0)

    def set_external_feed_enabled(self, enabled: bool) -> None:
        self._use_external_frames = bool(enabled)

    def update_settings(
        self,
        sync_mode: Optional[str] = None,
        similarity_threshold: Optional[float] = None,
        cadence_fallback: Optional[bool] = None,
    ) -> None:
        if sync_mode is not None:
            self.sync_mode = sync_mode
        if similarity_threshold is not None:
            self.similarity_threshold = float(similarity_threshold)
        if cadence_fallback is not None:
            self.cadence_fallback = bool(cadence_fallback)

    def stop(self) -> None:
        self._stop.set()
        self._active.clear()

    def push_mic_frame(self, samples: np.ndarray, rms: float) -> None:
        """Accept a float32 mic frame from AudioCaptureWorker's existing mic monitor."""
        self._last_external_frame_at = time.monotonic()
        if not self._active.is_set() or self.sync_mode == "manual":
            return
        self._ingest_frame(samples, rms)

    def _emit_state(self, state: str, sim: float) -> None:
        if state != self._last_state or abs(sim) > 0.0:
            self._last_state = state
            self.voice_state.emit(state, round(float(sim), 2))

    def _ingest_frame(self, samples: np.ndarray, rms: float) -> None:
        arr = np.asarray(samples, dtype=np.float32).ravel()
        if arr.size == 0:
            return
        # Update adaptive mic noise floor during quiet moments
        if 0.0 < rms < max(0.012, self._noise_floor * 2.2):
            self._noise_floor = 0.90 * self._noise_floor + 0.10 * min(rms, 0.012)
        speech_gate = max(0.006, self._noise_floor * 2.6)
        if rms < speech_gate:
            return
        with self._buf_lock:
            self._ring.append(arr)
            self._ring_samples += arr.size
            max_keep = int(self.sample_rate * 2.8)
            while self._ring_samples > max_keep and len(self._ring) > 1:
                dropped = self._ring.pop(0)
                self._ring_samples -= dropped.size

    def _drain_window(self, min_seconds: float = 0.55) -> Optional[np.ndarray]:
        with self._buf_lock:
            if self._ring_samples < int(self.sample_rate * min_seconds):
                return None
            audio = np.concatenate(self._ring)
            # Keep last 0.45s overlap so split words across chunks still match smoothly
            overlap = int(self.sample_rate * 0.45)
            if audio.size > overlap:
                tail = audio[-overlap:].copy()
                self._ring = [tail]
                self._ring_samples = tail.size
            else:
                self._ring.clear()
                self._ring_samples = 0
            return audio

    def _process_segment(self) -> None:
        if not self._active.is_set() or self.sync_mode == "manual":
            return
        now = time.monotonic()
        if (now - self._last_verify_at) < 0.50:
            return
        audio = self._drain_window(min_seconds=0.55)
        if audio is None:
            return
        self._last_verify_at = now
        dur_s = float(audio.size) / float(self.sample_rate)

        profile = self._profile_getter()
        if profile is not None and profile.is_enrolled:
            cand = extract_voiceprint(audio, sample_rate=self.sample_rate)
            if cand is None:
                return
            sim = voiceprint_similarity(profile.to_dict(), cand)
            if sim < self.similarity_threshold:
                self._emit_state("unmatched", sim)
                return
            self._emit_state("matched", sim)
        else:
            sim = 1.0
            self._emit_state("no_profile", 0.0)

        # Cadence-only mode or keyword+cadence fallback
        if self.sync_mode == "voice_cadence":
            self.cadence_tick.emit(dur_s)
            return

        # Keyword match via shared Whisper model (rate-limited to keep CPU light)
        if WhisperModel is not None and (now - self._last_stt_at) >= 0.70:
            self._last_stt_at = now
            try:
                text = transcribe_float_audio(audio, model_name=self.whisper_model, beam_size=1, sample_rate=self.sample_rate)
                if text and text.strip():
                    self.spoken_words.emit(text.strip(), sim)
                    return
            except Exception as exc:
                logger.debug("Voice cue STT step failed: %s", exc)

        if self.cadence_fallback:
            self.cadence_tick.emit(dur_s * 0.65)

    def run(self) -> None:  # pragma: no cover - hardware-dependent
        block = max(512, int(self.sample_rate * 0.12))
        while not self._stop.is_set():
            if not self._active.is_set() or self.sync_mode == "manual":
                time.sleep(0.12)
                continue
            now = time.monotonic()
            # Prefer shared frames from AudioCaptureWorker whenever active
            if self._use_external_frames and (now - self._last_external_frame_at) < 2.0:
                self._process_segment()
                time.sleep(0.08)
                continue

            if sc is None:
                time.sleep(0.25)
                continue
            try:
                mic = sc.default_microphone()
                if mic is None or getattr(mic, "isloopback", False):
                    time.sleep(1.0)
                    continue
                with mic.recorder(samplerate=self.sample_rate, channels=1) as rec:
                    while not self._stop.is_set() and self._active.is_set() and self.sync_mode != "manual":
                        if self._use_external_frames and (time.monotonic() - self._last_external_frame_at) < 1.2:
                            break
                        data = rec.record(numframes=block)
                        arr = np.asarray(data, dtype=np.float32)
                        if arr.ndim > 1:
                            arr = arr.mean(axis=1)
                        rms = float(np.sqrt(np.mean(arr * arr))) if arr.size else 0.0
                        self._ingest_frame(arr, rms)
                        self._process_segment()
            except Exception as exc:
                logger.debug("VoiceCueSyncWorker mic error: %s", exc)
                time.sleep(0.6)
