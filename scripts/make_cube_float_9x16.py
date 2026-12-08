#!/usr/bin/env python3
"""
9:16 movie: four ~600 px FILLED lattice-cubes floating and tumbling on a black
1080 x 1920 screen.  Finer lattice (FLOAT_GRID, default 4) = smaller circles.

Each cube has a fixed 3-hue family (one colour per face).  Overlapping face circles
blend in HSL (shortest-path hue mix, averaged S/L) so overlaps become a third hue
instead of white; edges are fixed grey and never blend.

Motion theme — selected formations from formation_targets_16.json, one every
FLOAT_CYCLE seconds (default 4 bars @ bpm): scatter → swoop approach → solid
hold → release. Default approach is beat-stepped; FLOAT_SMOOTH=1 uses one
continuous eased swoop with livelier arcs/spin (sync accents modulate energy,
not position stairs). Complementary pairs (0↔1, 2↔3) move as L/R mirrors
(or 180° mates). Soundtrack RMS/onset drives wander energy; holds stay still.

Usage:  python3 scripts/make_cube_float_9x16.py [--test] [out_dir [name]]
"""
import colorsys
import math
import os
import subprocess
import sys
import wave

for k, v in (("CUBE_GRID_SCALE", os.environ.get("FLOAT_GRID", "4")), ("CUBE_SIZE", "1.36"),
             ("CUBE_FRONT", "1"), ("CUBE_NO_GROUND", "1")):
    os.environ.setdefault(k, v)
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import multiprocessing as mp  # noqa: E402
import numpy as np  # noqa: E402
from PIL import Image, ImageDraw  # noqa: E402

import make_cube as mc  # noqa: E402
import make_cube_dance_9x16 as b  # noqa: E402

W, H = b.W, b.H
FPS = int(os.environ.get("FLOAT_FPS", str(b.FPS)))
# Goldberg Var.5 sync defaults: 150 bpm, 3/4 → bar=1.2s; 4 bars/form × 16 = 76.8s
BPM = float(os.environ.get("FLOAT_BPM", "150"))
BEAT_SEC = 60.0 / BPM
BAR_SEC = 3.0 * BEAT_SEC                                # 3/4
SECONDS = float(os.environ.get("FLOAT_SECONDS", f"{16 * 4 * BAR_SEC}"))
b.SECONDS = SECONDS
N_FRAMES = int(round(SECONDS * FPS))
b.N_FRAMES = N_FRAMES
DT = 1.0 / FPS
BEAT = b.BEAT                                           # legacy dance beat (unused for Bach sync)
DIAM = float(os.environ.get("FLOAT_DIAM", 600))
DRAW_R = float(mc.RADIUS) * b.SCALE
CSIZE = b.CSIZE * (DIAM / (2 * b.CUBE_R + 2 * DRAW_R))
CUBE_R = 313.2 * b.SCALE * CSIZE
# Vertical: use most of the phone. Horizontal: same + ≥2 lattice columns of side pad.
COL_PITCH = float(mc.DX) * b.SCALE
PAD_COLS = float(os.environ.get("FLOAT_PAD_COLS", "2.5"))
MARGIN_Y = max(DRAW_R + 4, CUBE_R * float(os.environ.get("FLOAT_MARGIN_FRAC", "0.48")) + DRAW_R)
MARGIN_X = MARGIN_Y + PAD_COLS * COL_PITCH
MARGIN = MARGIN_Y                                       # legacy alias (vertical / start poses)
SPACE_SCALE = float(os.environ.get("FLOAT_SPACE", "1.15"))  # expand formations from center
EDGE_THR = max(b.EDGE_THR * (CSIZE / b.CSIZE), DRAW_R * 0.9)
EDGE_STEP = max(b.EDGE_STEP * (CSIZE / b.CSIZE), 2.0)

# Cycle / formation timing — default one formation every 4 bars @ FLOAT_BPM
CYCLE = float(os.environ.get("FLOAT_CYCLE", f"{4 * BAR_SEC}"))
FORM_IDS = [int(x) for x in os.environ.get(
    "FLOAT_FORMS", "1,2,3,4,5,6,7,8,9,10,11,12,13,14,15,16").split(",") if x.strip()]
N_CYCLES = len(FORM_IDS)
# Hold = 2 beats; scatter = 1 bar; leftover → approach/release (hold lands on bar 4).
HOLD_SEC = float(os.environ.get("FLOAT_HOLD_SEC", f"{2 * BEAT_SEC}"))
SCATTER_SEC = float(os.environ.get("FLOAT_SCATTER_SEC", f"{1 * BAR_SEC}"))
T_HOLD = min(0.85, max(0.05, HOLD_SEC / CYCLE))
T_SCATTER = min(0.85 - T_HOLD, max(0.05, SCATTER_SEC / CYCLE))
_rest = max(0.05, 1.0 - T_HOLD - T_SCATTER)
T_APPROACH, T_RELEASE = _rest * 0.85, _rest * 0.15

# FLOAT_SMOOTH=1: continuous eased swoops + livelier kinetics (same bar grid).
SMOOTH = os.environ.get("FLOAT_SMOOTH", "0") == "1"

# Physics knobs
WALL_DAMP = 0.92
CRUISE = 70.0 * (1.28 if SMOOTH else 1.0)
DAMP = 0.35
SPIN_BASE = (1.0 / 42.0) * (1.35 if SMOOTH else 1.0)
SPIN_PER_SPEED = (1.0 / 1000.0) * (1.25 if SMOOTH else 1.0)
APPROACH_K = 180.0                                      # pull toward formation slots
HOLD_K = 320.0                                          # hard snap so symmetry reads
SCATTER_NOISE = 28.0 * (1.35 if SMOOTH else 1.0)
REPULSE_R = 0.75 * DIAM
REPULSE_K = 260.0
HOLD_REV = 0.0                                          # shared lattice-aligned pose in holds

# Fixed face colours — two complementary pairs on the 16-step RYB wheel (±8 steps):
#   cube1 reds  ↔  cube2 greens     (Red↔Green)
#   cube3 yellows ↔ cube4 violets   (Yellow↔Violet)
FACE_SETS = [
    [(0xE6, 0x26, 0x1F), (0xEB, 0x51, 0x21), (0xF2, 0x76, 0x1D)],   # 1 Red / Vermilion / Deep Orange
    [(0xB5, 0xD9, 0x26), (0x6A, 0xC7, 0x34), (0x2E, 0xB3, 0x4B)],   # 2 Chartreuse / Lime / Green
    [(0xF7, 0x9B, 0x1B), (0xFB, 0xC0, 0x1A), (0xF7, 0xE3, 0x1C)],   # 3 Amber / Marigold / Yellow
    [(0x2E, 0x5C, 0xC4), (0x53, 0x3E, 0xC2), (0x7C, 0x32, 0xB8)],   # 4 Blue / Indigo / Violet
]
EDGE = (128, 128, 128)
FACE_POLYS = [names for names, _ in mc.FACES]


def _clamp_slots(slots):
    cx, cy = W * 0.5, H * 0.5
    out = []
    for x, y in slots:
        x = cx + (x - cx) * SPACE_SCALE
        y = cy + (y - cy) * SPACE_SCALE
        out.append((
            max(MARGIN_X, min(W - MARGIN_X, x)),
            max(MARGIN_Y, min(H - MARGIN_Y, y)),
        ))
    return out


def _formations():
    """Load selected targets from formation_targets_16.json (1-based ids)."""
    import json
    here = os.path.dirname(os.path.abspath(__file__))
    root = os.path.dirname(here)
    path = os.path.join(root, "animations", "cube_float_9x16", "formation_targets_16.json")
    if not os.path.isfile(path):
        path = os.path.join("animations", "cube_float_9x16", "formation_targets_16.json")
    data = json.load(open(path))
    forms, names = [], []
    for i in FORM_IDS:
        entry = data[i - 1]
        forms.append(_clamp_slots([tuple(p) for p in entry["slots"]]))
        names.append(entry["name"])
    return forms, names


FORMS, FORM_NAMES = _formations()

EIGHTH_SEC = BEAT_SEC / 2.0
WAV_PATH = os.environ.get(
    "CUBE_WAV",
    os.path.join("animations", "audio_tests", "goldberg_var5_120bpm.wav"),
)


def _cycle_phase(t):
    """(cycle_index, phase 0..1, stage, stage_u 0..1) with stage in scatter/approach/hold/release."""
    c = int(min(N_CYCLES - 1, math.floor(t / CYCLE + 1e-9)))
    u = (t - c * CYCLE) / CYCLE
    # Last formation: stay in hold through release and past the cycle end (no extra beat).
    if c == N_CYCLES - 1 and u >= T_SCATTER + T_APPROACH - 1e-12:
        return c, u, "hold", 1.0
    edges = [0.0, T_SCATTER, T_SCATTER + T_APPROACH, T_SCATTER + T_APPROACH + T_HOLD, 1.0]
    names = ["scatter", "approach", "hold", "release"]
    for i, name in enumerate(names):
        if u < edges[i + 1] - 1e-12 or i == 3:
            span = edges[i + 1] - edges[i]
            su = 0.0 if span < 1e-9 else (u - edges[i]) / span
            return c, u, name, min(1.0, max(0.0, su))
    return c, u, "release", 1.0


def _smooth(u):
    u = max(0.0, min(1.0, u))
    return u * u * (3 - 2 * u)


def _smootherstep(u):
    """Ken Perlin smootherstep — continuous ease-in-out for approach progress."""
    u = max(0.0, min(1.0, u))
    return u * u * u * (u * (u * 6.0 - 15.0) + 10.0)


def _load_audio_mono(path):
    """Return (samples float64 -1..1, sample_rate)."""
    if not os.path.isfile(path):
        return None, None
    try:
        with wave.open(path, "rb") as w:
            sr = w.getframerate()
            nch = w.getnchannels()
            sw = w.getsampwidth()
            raw = w.readframes(w.getnframes())
        if sw == 2:
            data = np.frombuffer(raw, dtype=np.int16).astype(np.float64) / 32768.0
        elif sw == 4:
            data = np.frombuffer(raw, dtype=np.int32).astype(np.float64) / 2147483648.0
        else:
            raise ValueError(f"unsupported sampwidth {sw}")
        if nch > 1:
            data = data.reshape(-1, nch).mean(axis=1)
        return data, sr
    except Exception:
        # fallback via ffmpeg
        cmd = [
            "ffmpeg", "-v", "error", "-i", path,
            "-ac", "1", "-f", "f32le", "-acodec", "pcm_f32le", "-",
        ]
        raw = subprocess.check_output(cmd)
        return np.frombuffer(raw, dtype=np.float32).astype(np.float64), 44100


def _audio_envelope(n_frames, fps, path=WAV_PATH):
    """Per-frame RMS (0..1) and onset (0..1) aligned to the movie timeline."""
    samples, sr = _load_audio_mono(path)
    rms = np.zeros(n_frames, dtype=np.float64)
    onset = np.zeros(n_frames, dtype=np.float64)
    if samples is None or len(samples) < sr // 10:
        print(f"audio envelope: missing/short {path}; using flat drive", flush=True)
        rms[:] = 0.55
        return rms, onset
    hop = max(1, int(round(sr / fps)))
    win = max(hop, int(round(sr * 0.02)))
    vals = []
    for i in range(n_frames):
        a = i * hop
        chunk = samples[a:a + win]
        if chunk.size == 0:
            vals.append(0.0)
        else:
            vals.append(float(np.sqrt(np.mean(chunk * chunk))))
    vals = np.asarray(vals, dtype=np.float64)
    # smooth + normalize
    kernel = np.ones(5) / 5.0
    vals = np.convolve(vals, kernel, mode="same")
    p95 = np.percentile(vals, 95) + 1e-9
    rms[:] = np.clip(vals / p95, 0.0, 1.0)
    d = np.diff(rms, prepend=rms[0])
    onset[:] = np.clip(d * 4.0, 0.0, 1.0)
    onset = np.convolve(onset, np.ones(3) / 3.0, mode="same")
    print(f"audio envelope from {path}: mean_rms={rms.mean():.3f} peak_onset={onset.max():.3f}", flush=True)
    return rms, onset


def _rhythm(t):
    """8th-note tick and stronger beat accent in [0,1]."""
    eighth_phase = (t / EIGHTH_SEC) % 1.0
    beat_phase = (t / BEAT_SEC) % 1.0
    eighth = math.exp(-10.0 * eighth_phase)
    beat = math.exp(-12.0 * beat_phase)
    return eighth, beat


ENV_RMS, ENV_ONSET = _audio_envelope(N_FRAMES, FPS)

CX, CY = W * 0.5, H * 0.5
# Complementary colour pairs move as symmetry partners.
PAIRS = ((0, 1), (2, 3))
PRIMARIES = (0, 2)


def _rx(p):
    p = np.asarray(p, dtype=float)
    return np.array([2.0 * CX - p[0], p[1]])


def _r180(p):
    p = np.asarray(p, dtype=float)
    return np.array([2.0 * CX - p[0], 2.0 * CY - p[1]])


def _near(a, b, tol=4.0):
    return float(np.linalg.norm(np.asarray(a, float) - np.asarray(b, float))) <= tol


def _formation_mode(slots):
    slots = [np.asarray(s, float) for s in slots]
    mir = all(any(_near(_rx(s), t) for t in slots) for s in slots)
    rot = all(any(_near(_r180(s), t) for t in slots) for s in slots)
    # Prefer mirror when both apply (most of our sheet); rot180 for S/Z & parallelogram.
    if mir:
        return "mirror"
    if rot:
        return "rot180"
    return "mirror"


def _xf(p, mode):
    return _rx(p) if mode == "mirror" else _r180(p)


def _assign_targets(slots, mode, gather):
    """Symmetry-aware targets for cubes 0..3 (not shortest-path overall)."""
    slots = [np.asarray(s, float) for s in slots]
    used = [False] * len(slots)
    targets = np.zeros((4, 2), dtype=float)

    def take_nearest(pref, prefer_side=None):
        best_i, best_d = None, 1e18
        for i, s in enumerate(slots):
            if used[i]:
                continue
            d = float(np.linalg.norm(pref - s))
            if prefer_side == "left" and s[0] > CX + 2:
                d += 120.0
            if prefer_side == "right" and s[0] < CX - 2:
                d += 120.0
            if d < best_d:
                best_d, best_i = d, i
        used[best_i] = True
        return slots[best_i]

    for a, b in PAIRS:
        prim = a if gather[a, 0] <= gather[b, 0] else b
        part = b if prim == a else a
        side = "left" if mode == "mirror" else None
        targets[prim] = take_nearest(gather[prim], prefer_side=side)
        want = _xf(targets[prim], mode)
        targets[part] = take_nearest(want)
    return targets


def _swoop(p0, p1, u, bulge):
    """Quadratic bezier swoop; bulge > 0 bends path (not a straight lerp)."""
    p0 = np.asarray(p0, dtype=float)
    p1 = np.asarray(p1, dtype=float)
    u = max(0.0, min(1.0, u))
    mid = 0.5 * (p0 + p1)
    delta = p1 - p0
    span = float(np.linalg.norm(delta)) + 1e-9
    perp = np.array([-delta[1], delta[0]]) / span
    outward = mid - np.array([CX, CY])
    on = float(np.linalg.norm(outward)) + 1e-9
    outward = outward / on
    # long way: bend outward + perpendicular so paths arc around the center
    ctrl = mid + bulge * (0.55 * outward * span + 0.45 * perp * span)
    return (1 - u) ** 2 * p0 + 2 * (1 - u) * u * ctrl + u ** 2 * p1


def _enforce_symmetry(pos, vel, rev, sign, mode):
    """Keep partners exact mirrors / 180° mates after primary motion."""
    for a, b in PAIRS:
        pos[b] = _xf(pos[a], mode)
        if mode == "mirror":
            vel[b] = np.array([-vel[a, 0], vel[a, 1]])
            rev[b] = -rev[a]
            sign[b] = -sign[a]
        else:
            vel[b] = -vel[a]
            rev[b] = rev[a] + 0.5
            sign[b] = sign[a]
        pos[b, 0] = float(np.clip(pos[b, 0], MARGIN_X, W - MARGIN_X))
        pos[b, 1] = float(np.clip(pos[b, 1], MARGIN_Y, H - MARGIN_Y))


def _integrate():
    """Precompute (x, y, rev, scale) — symmetric swoops/spins + music drive."""
    rng = np.random.default_rng(7)
    # Start as two mirrored pairs (complementary colours face across the center).
    pos = np.zeros((4, 2), dtype=float)
    pos[0] = [MARGIN_X + 30, MARGIN_Y + 90]
    pos[2] = [MARGIN_X + 50, H - MARGIN_Y - 90]
    pos[1] = _rx(pos[0])
    pos[3] = _rx(pos[2])
    vel = np.zeros((4, 2), dtype=float)
    vel[0] = rng.normal(0, 50.0, 2)
    vel[2] = rng.normal(0, 50.0, 2)
    vel[1] = np.array([-vel[0, 0], vel[0, 1]])
    vel[3] = np.array([-vel[2, 0], vel[2, 1]])
    sign = np.array([1.0, -1.0, 1.0, -1.0])
    rev = np.array([0.15, -0.15, 0.35, -0.35])
    traj = []
    gather_pos = pos.copy()
    gather_rev = rev.copy()
    targets = np.array(FORMS[0], dtype=float)
    mode = "mirror"
    prev_stage = None
    prev_cyc = -1

    for n in range(N_FRAMES):
        t = n * DT
        cyc, _, stage, su = _cycle_phase(t)
        slots = np.array(FORMS[cyc], dtype=float)
        env = float(ENV_RMS[n])
        onset = float(ENV_ONSET[n])
        eighth, beat = _rhythm(t)
        drive = 0.35 + 0.65 * env
        pulse = 0.55 * eighth + 0.45 * beat

        if cyc != prev_cyc:
            mode = _formation_mode(slots)
            prev_cyc = cyc

        if stage != prev_stage:
            if stage == "approach":
                # Symmetrize gather, then plan partner targets (may take the long way).
                _enforce_symmetry(pos, vel, rev, sign, mode)
                gather_pos = pos.copy()
                gather_rev = rev.copy()
                targets = _assign_targets(slots, mode, gather_pos)
                # Flip bulge sign by cycle for variety (still mirrored via partner xf).
            prev_stage = stage

        scale = 1.0
        if stage in ("scatter", "release"):
            scale_amp = 0.055 if SMOOTH else 0.04
            onset_amp = 0.035 if SMOOTH else 0.025
            scale = 1.0 + scale_amp * pulse * drive + onset_amp * onset

        if stage == "approach":
            if SMOOTH:
                # Continuous eased progress — sync lands on hold; no beat stairs.
                w = _smootherstep(su)
                bulge = (
                    (1.55 + 0.55 * math.sin(cyc * 1.7))
                    * (0.90 + 0.40 * drive)
                    * (1.0 + 0.14 * pulse)
                )
                flourish = 0.85 * math.sin(math.pi * w) * (1.0 - w) * (1.0 + 0.30 * drive)
                pulse_spin = 0.14 * pulse
            else:
                n_steps = max(3, int(round((T_APPROACH * CYCLE) / BEAT_SEC)))
                step_f = min(float(n_steps), su * n_steps)
                if step_f >= n_steps - 1e-9:
                    w = 1.0
                else:
                    i0 = int(math.floor(step_f))
                    frac = step_f - i0
                    w_lo = i0 / n_steps
                    w_hi = (i0 + 1) / n_steps
                    ease = _smooth(min(1.0, frac / 0.62))
                    w = w_lo + (w_hi - w_lo) * ease
                bulge = (1.15 + 0.40 * math.sin(cyc * 1.7)) * (0.85 + 0.3 * drive)
                flourish = 0.50 * math.sin(math.pi * w) * (1.0 - w)
                pulse_spin = 0.08 * pulse
            for a in PRIMARIES:
                pos[a] = _swoop(gather_pos[a], targets[a], w, bulge)
                # Spin flourish mid-swoop (arcs away from a plain lerp), settles to HOLD_REV.
                # Beat/8th pulse modulates spin energy only — never position stairs.
                rev[a] = (
                    gather_rev[a] * (1.0 - w)
                    + HOLD_REV * w
                    + sign[a] * flourish
                    + sign[a] * (1.0 - w) * pulse_spin
                )
            _enforce_symmetry(pos, vel, rev, sign, mode)
            vel[:] = 0.0
            scale = 1.0
        elif stage == "hold":
            pos[:] = targets
            rev[:] = HOLD_REV
            vel[:] = 0.0
            scale = 1.0
        else:
            # Wander only primaries; partners are enforced mirrors.
            acc = np.zeros_like(pos)
            cen = slots.mean(axis=0)
            wander = 1.25 if SMOOTH else 1.0
            for a in PRIMARIES:
                if stage == "scatter":
                    acc[a] += (SCATTER_NOISE * drive) * (pos[a] - cen) / (0.6 * DIAM)
                    # deterministic mirrored "noise" (no asymmetric RNG)
                    phase = 0.7 * a + t * (1.3 + 0.4 * drive)
                    acc[a] += wander * (10.0 + 16.0 * drive) * np.array(
                        [math.cos(phase), math.sin(1.3 * phase)])
                    beat_push = 0.22 if SMOOTH else 0.15
                    acc[a] += (pos[a] - cen) * (beat_push * beat * drive)
                else:  # release
                    ww = 1.0 - _smooth(su)
                    acc[a] += APPROACH_K * 0.35 * ww * (targets[a] - pos[a]) / 200.0
                    phase = 1.1 * a + t * (1.6 + 0.5 * drive)
                    acc[a] += wander * (14.0 + 18.0 * drive) * np.array(
                        [math.cos(phase), math.sin(1.1 * phase)])
                    onset_kick = 48.0 if SMOOTH else 36.0
                    acc[a] += onset * onset_kick * np.array(
                        [math.cos(phase + 1.0), math.sin(phase)])

            # soft separation between primaries (partners follow)
            d = pos[0] - pos[2]
            dist = float(np.hypot(d[0], d[1])) + 1e-6
            if dist < REPULSE_R and stage == "scatter":
                push = REPULSE_K * (REPULSE_R - dist) / dist
                acc[0] += push * d / dist
                acc[2] -= push * d / dist

            speed_cap = 220.0 if SMOOTH else 180.0
            pulse_kick = 0.06 if SMOOTH else 0.04
            spin_pulse = 0.16 if SMOOTH else 0.11
            onset_spin = 0.022 if SMOOTH else 0.015
            for a in PRIMARIES:
                vel[a] += acc[a] * DT
                speed = float(np.linalg.norm(vel[a])) + 1e-6
                rel_cruise = (100.0 if SMOOTH else 80.0) * (0.8 + 0.5 * drive)
                cruise = {"scatter": CRUISE * (0.75 + 0.6 * drive), "release": rel_cruise}[stage]
                vel[a] *= (1.0 - DAMP * DT) + (DAMP * DT) * (cruise / speed)
                speed = float(np.linalg.norm(vel[a]))
                if speed > speed_cap:
                    vel[a] *= speed_cap / speed
                vel[a] *= 1.0 + pulse_kick * pulse * drive
                pos[a] += vel[a] * DT
                if pos[a, 0] < MARGIN_X:
                    pos[a, 0] = MARGIN_X; vel[a, 0] = abs(vel[a, 0]) * WALL_DAMP; sign[a] *= -1
                elif pos[a, 0] > W - MARGIN_X:
                    pos[a, 0] = W - MARGIN_X; vel[a, 0] = -abs(vel[a, 0]) * WALL_DAMP; sign[a] *= -1
                if pos[a, 1] < MARGIN_Y:
                    pos[a, 1] = MARGIN_Y; vel[a, 1] = abs(vel[a, 1]) * WALL_DAMP; sign[a] *= -1
                elif pos[a, 1] > H - MARGIN_Y:
                    pos[a, 1] = H - MARGIN_Y; vel[a, 1] = -abs(vel[a, 1]) * WALL_DAMP; sign[a] *= -1
                speed = float(np.linalg.norm(vel[a]))
                rev[a] += sign[a] * (
                    SPIN_BASE * (0.7 + 1.5 * drive) + SPIN_PER_SPEED * speed + spin_pulse * pulse
                ) * DT
                rev[a] += sign[a] * onset_spin * onset

            _enforce_symmetry(pos, vel, rev, sign, mode)

        pos[:, 0] = np.clip(pos[:, 0], MARGIN_X, W - MARGIN_X)
        pos[:, 1] = np.clip(pos[:, 1], MARGIN_Y, H - MARGIN_Y)
        if stage != "hold":
            _enforce_symmetry(pos, vel, rev, sign, mode)

        traj.append([
            (float(pos[i, 0]), float(pos[i, 1]), float(rev[i]), float(scale))
            for i in range(4)
        ])
    return traj


print(
    f"integrating symmetric swoop formation cycles"
    f"{' (FLOAT_SMOOTH continuous + lively)' if SMOOTH else ' (beat-stepped)'}…",
    flush=True,
)
TRAJ = _integrate()


def make_float_background():
    """Dark-grey unfilled lattice circles (black fill, GRAY37 ring)."""
    img = Image.new("RGB", (W * b.SS, H * b.SS), b.BLACK)
    d = ImageDraw.Draw(img)
    r = DRAW_R
    w = max(1, b.SS + 1)
    for _, _, x, y in b.NODES:
        d.ellipse(
            [x * b.SS - r * b.SS, y * b.SS - r * b.SS, x * b.SS + r * b.SS, y * b.SS + r * b.SS],
            fill=b.BLACK, outline=b.GRAY37, width=w,
        )
    return img


BG = make_float_background()


def cube_lit(rev, cx, cy, face_cols, size_mul=1.0):
    """({face_node: colour}, set(edge_nodes)) for a cube at (cx, cy)."""
    ang = 2 * math.pi * rev
    sz = CSIZE * size_mul
    pt = {}
    for name, v in mc.VERT.items():
        x, y = mc.rot(v, ang)
        pt[name] = (cx + b.SCALE * sz * x, cy + b.SCALE * sz * y)
    faces = {}
    for names, col in zip(FACE_POLYS, face_cols):
        poly = [pt[n] for n in names]
        for k in np.nonzero(b._inside(poly, b.NX, b.NY))[0]:
            faces[int(k)] = col
    edges = set()
    for a, c in mc.EDGES:
        (ax, ay), (bx, by) = pt[a], pt[c]
        n = max(1, int(math.hypot(bx - ax, by - ay) / EDGE_STEP))
        u = np.linspace(0, 1, n + 1)
        q = np.c_[ax + (bx - ax) * u, ay + (by - ay) * u]
        d, idx = b.TREE.query(q)
        for k in np.unique(idx[d <= EDGE_THR]):
            edges.add(int(k))
    for k in edges:
        faces.pop(k, None)
    return faces, edges


def blend_colors(c1, c2):
    """HSL hue blend: shortest-path hue average, mean saturation & lightness."""
    h1, s1, l1 = colorsys.rgb_to_hls(c1[0] / 255.0, c1[1] / 255.0, c1[2] / 255.0)
    h2, s2, l2 = colorsys.rgb_to_hls(c2[0] / 255.0, c2[1] / 255.0, c2[2] / 255.0)
    dh = ((h2 - h1 + 0.5) % 1.0) - 0.5                    # shortest arc in [-0.5, 0.5)
    h = (h1 + 0.5 * dh) % 1.0
    s = 0.5 * (s1 + s2)
    l = 0.5 * (l1 + l2)
    r, g, b_ = colorsys.hls_to_rgb(h, l, s)
    return (int(round(r * 255)), int(round(g * 255)), int(round(b_ * 255)))


def float_frame(n):
    img = BG.copy()
    d = ImageDraw.Draw(img)
    merged = {}
    edge_nodes = set()
    for i, row in enumerate(TRAJ[n]):
        cx, cy, rev = row[0], row[1], row[2]
        size_mul = row[3] if len(row) > 3 else 1.0
        faces, edges = cube_lit(rev, cx, cy, FACE_SETS[i], size_mul=size_mul)
        for k, col in faces.items():
            merged[k] = blend_colors(merged[k], col) if k in merged else col
        edge_nodes |= edges
    for k in edge_nodes:
        merged[k] = EDGE
    for k, col in merged.items():
        x, y = b.NODES[k][2], b.NODES[k][3]
        b._disc(d, x, y, DRAW_R, col)
    return img.reduce(b.SS)


def render_bytes(n):
    return float_frame(n).tobytes()


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    out_dir = args[0] if args else os.path.join("animations", "cube_float_9x16")
    name = args[1] if len(args) > 1 else "cube_float4_600_forms8_4s"
    os.makedirs(out_dir, exist_ok=True)
    silent = os.environ.get("FLOAT_SILENT", "0") == "1"
    print(f"4 FILLED cubes, diam≈{DIAM:.0f}px circ_r={DRAW_R:.1f} K={mc.K}; "
          f"forms {FORM_IDS} = {FORM_NAMES}; every {CYCLE:.3f}s ({CYCLE/BAR_SEC:.0f} bars @ {BPM:.0f}bpm); "
          f"hold {T_HOLD*CYCLE:.3f}s ({(T_HOLD*CYCLE)/BEAT_SEC:.0f} beats); "
          f"scatter {T_SCATTER*CYCLE:.3f}s; {SECONDS:.3f}s "
          f"{'silent' if silent else 'with audio'} @ {FPS}fps"
          f"{'; smooth+lively' if SMOOTH else ''}", flush=True)

    if "--test" in sys.argv:
        times = [1.5, 5.5, 9.5, 13.5, 21.5, 29.5, 45.5, 61.5]  # mid-hold of cycles 0..7
        ims = [float_frame(int(t * FPS)) for t in times]
        w, h = W // 4, H // 4
        sheet = Image.new("RGB", (w * 4, h * 2))
        for i, im in enumerate(ims):
            sheet.paste(im.resize((w, h)), ((i % 4) * w, (i // 4) * h))
        path = os.path.join(out_dir, "float_test_sheet.png")
        sheet.save(path)
        print("wrote", path)
        return

    mp4 = os.path.join(out_dir, f"{name}.mp4")
    tmp_mp4 = os.path.join(out_dir, f".{name}.tmp.mp4")
    float_frame(min(N_FRAMES - 1, int(2 * FPS))).save(os.path.join(out_dir, "poster_frame.png"))
    frame_bytes = W * H * 3
    # Encode to a temp file WITHOUT faststart (faststart + pipe has produced corrupt files).
    cmd = [
        "ffmpeg", "-y", "-loglevel", "error",
        "-f", "rawvideo", "-pix_fmt", "rgb24", "-s", f"{W}x{H}", "-framerate", str(FPS), "-i", "-",
    ]
    if not silent:
        wav = os.environ.get(
            "CUBE_WAV",
            os.path.join("animations", "audio_tests", "goldberg_var5_150bpm.wav"),
        )
        cmd += ["-i", wav]
    cmd += [
        "-pix_fmt", "yuv420p",
        "-c:v", "libx264", "-profile:v", "high", "-preset", "slow", "-crf", "17", "-tune", "animation",
        "-colorspace", "bt709", "-color_primaries", "bt709", "-color_trc", "bt709",
        "-frames:v", str(N_FRAMES),
    ]
    if silent:
        cmd += ["-an"]
    else:
        cmd += ["-c:a", "aac", "-b:a", "192k", "-ac", "2", "-ar", "48000", "-shortest"]
    cmd += [tmp_mp4]
    ff = subprocess.Popen(cmd, stdin=subprocess.PIPE)
    ctx = mp.get_context("fork")
    with ctx.Pool(max(1, (os.cpu_count() or 2) - 1)) as pool:
        for i, buf in enumerate(pool.imap(render_bytes, range(N_FRAMES), chunksize=4)):
            if len(buf) != frame_bytes:
                ff.kill()
                raise SystemExit(f"bad frame size {len(buf)} at {i}, expected {frame_bytes}")
            ff.stdin.write(buf)
            if i % 300 == 0:
                print(f"frame {i}/{N_FRAMES}", flush=True)
    ff.stdin.close()
    rc = ff.wait()
    if rc != 0:
        raise SystemExit(f"ffmpeg encode failed with code {rc}")
    # Remux with faststart, then verify the bitstream decodes cleanly.
    subprocess.check_call([
        "ffmpeg", "-y", "-loglevel", "error", "-i", tmp_mp4,
        "-c", "copy", "-movflags", "+faststart", mp4,
    ])
    os.remove(tmp_mp4)
    chk = subprocess.run(
        ["ffmpeg", "-v", "error", "-i", mp4, "-f", "null", "-"],
        capture_output=True, text=True)
    if chk.returncode != 0 or chk.stderr.strip():
        raise SystemExit(f"verify failed ({chk.returncode}): {chk.stderr.strip()[:500]}")
    print("wrote", mp4, "(verified)", flush=True)


if __name__ == "__main__":
    main()
