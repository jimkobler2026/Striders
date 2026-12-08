# Striders — handoff

**Date:** 2026-12-02  
**For:** Fresh agent — lattice-cube float / Goldberg soundtrack work; next = more audio options  
**Repo:** `/Users/jim/Development/projects/Striders` (branch `main`)  
**Day-to-day user guide:** `README.md`  
**Catalog / GIF notes:** still in this file under **Catalog & GIF (paused)**; sequence queue S1–S6 unchanged if that work resumes.

---

## Current state (read first)

### Lattice-cube float + Bach (2026-12-01 / 12-02)

Phone 9:16 films of four ~600px **filled** complementary lattice-cubes (HSL hue-blend overlaps, grey edges) that gather into 16 geometric formations.

| Piece | Path / notes |
|---|---|
| Generator | `scripts/make_cube_float_9x16.py` |
| Deps | `make_cube.py`, `make_cube_dance_9x16.py` (+ `make_cube_fm.py`, `make_jumping_jack.py`, `sprite_poses.py` imported by dance) |
| Formations | `animations/cube_float_9x16/formation_targets_16.json` (+ wire/filled contact sheets) |
| Favorite (stepped) | `animations/cube_float_9x16/cube_float4_600_forms16_bach_v5_stepped_120_pad.mp4` |
| Smooth cut | `…_smooth_120_pad.mp4` (1080·30) + `…_smooth_120_pad_web_720.mp4` (720·30·CRF22) |
| Soundtrack | `animations/audio_tests/goldberg_var5_120bpm.wav` (Mutopia BWV 988 Var.5, both repeats, harpsichord via FluidSynth) |
| Attribution | `animations/audio_tests/goldberg_var5_ATTRIBUTION.txt` |

**Env knobs (new):** `FLOAT_SMOOTH=1` continuous eased swoops + livelier kinetics; `FLOAT_FPS` (default 60 from dance). Default without `FLOAT_SMOOTH` stays beat-stepped.

**Not in git (local only):** `animations/audio_tests/sf2/FluidR3_GM.sf2` (~141MB); scratch check frames (`pad_check_*.png`, `end_frame_check.png`); older untracked animation experiment dirs.

### How the current cut behaves

- **Tempo:** `FLOAT_BPM=120` → bar = 1.5s (3/4); **1 formation = 4 bars (6s)**; 16 forms = **96s**.
- **Stages:** scatter (1 bar) → **swoop** approach → **solid hold** (2 beats) → release. **Last formation holds to the end** (no release beat).
- **Stepped vs smooth:** default approach is beat-stepped (can look laggy). `FLOAT_SMOOTH=1` uses one continuous smootherstep along `_swoop`, with larger bulge / stronger spin; beat/onset modulate energy, not position stairs.
- **Look:** dark-grey **unfilled** lattice rings; L/R pad ≈ **2.5 lattice columns** (`FLOAT_PAD_COLS`); formations expanded from center (`FLOAT_SPACE`).
- **Symmetry:** complementary pairs `(0,1)` and `(2,3)` move as L/R mirrors (or 180° for forms like parallelogram / S/Z).
- **Audio drive:** WAV RMS/onset scales wander energy; holds stay still.

### Rebuild smooth cut (current share favorite path)

```bash
FLOAT_BPM=120 FLOAT_SILENT=0 FLOAT_SMOOTH=1 FLOAT_FPS=30 \
  CUBE_WAV=animations/audio_tests/goldberg_var5_120bpm.wav \
  python3 scripts/make_cube_float_9x16.py \
  animations/cube_float_9x16 cube_float4_600_forms16_bach_v5_smooth_120_pad
```

Useful env knobs: `FLOAT_SMOOTH`, `FLOAT_FPS`, `FLOAT_PAD_COLS`, `FLOAT_SPACE`, `FLOAT_MARGIN_FRAC`, `FLOAT_HOLD_SEC`, `FLOAT_SCATTER_SEC`, `FLOAT_FORMS`, `FLOAT_CYCLE`, `FLOAT_SECONDS`.

Encode: temp mp4 → remux `+faststart` → decode verify (avoids prior greenscreen/NAL corruption). Phone delivery: scale to 720×1280, CRF 22, AAC 128k.

### Version ladder (keep; do not overwrite casually)

Older cuts under `animations/cube_float_9x16/` include silent/hueblend forms8–16, then Bach lineage:

`bach_v5` → `…_responsive` → `…_stepped` → `…_stepped_120` → `…_space` → **`…_pad`** (user favorite stepped) → `…_pad_sym` → **`…_smooth_120_pad`** (+ `_web_720`).

---

## Next step — a couple more audio track options

User ask: try **a couple more soundtrack options** (still syncable to the float grid). Keep video params; mux or re-time as needed. Prefer **new output names** (do not clobber `…_pad.mp4` / `…_smooth_120_pad.mp4`).

### Ideas to try (pick 2–3 with the user)

1. **Goldberg at another tempo** — e.g. 100 or 132 bpm MIDI→FluidSynth; retune `FLOAT_BPM` / cycle so holds still land on bar lines.
2. **Different Goldberg variation** — Mutopia/IMSLP MIDI for another variation (slower lyrical vs more motoric); same CC BY-SA attribution pattern.
3. **Canon + 40 Hz bed** (existing house audio) — `animations/audio_tests/canon_plus_40hz_plus6dB.wav` / 3min copy; may need cycle nudge so 8s-or-bar grid matches 40 bpm (beat = 1.5s).
4. **Stage-shaped pulse bed** — generate a 40 Hz (or soft drone) envelope that swells on approach and peaks on the 2-beat hold; optional hold stinger.
5. **Hold stinger over Bach** — keep Var.5 but accent hold downbeats (louder thwack / chord) so formations “click” audibly.

### Practical notes

- Re-render MIDI with FluidSynth + FluidR3 (local `animations/audio_tests/sf2/FluidR3_GM.sf2`) or stretch with `ffmpeg atempo` / rubberband if only timing changes.
- Video length must match audio (or `-shortest`); at 120 bpm / 16×4 bars = **96s**.
- Credit Mutopia / CC BY-SA when using those scores; don’t commit commercial recordings.

---

## Rules for the next agent

1. **New filenames** for experimental cuts; treat `…_pad.mp4` / `…_smooth_120_pad.mp4` as references unless the user picks a new favorite.
2. Prefer small diffs; match existing style in `make_cube_float_9x16.py`.
3. Never commit secrets (`.env`). Only commit / push when the user asks.
4. Don’t commit the 141MB `.sf2` unless explicitly requested.
5. After audio experiments: leave a short note under **Progress log**.
6. Catalog/GIF/sequence work is **paused** relative to this soundtrack pass; see below if the user switches back.

---

## Progress log

| Item | Date | Result | Notes |
|---|---|---|---|
| Float formations + hueblend + encode harden | 2026-12-01 | Done | Hold lock fix; verified H.264 pipeline |
| Bach Var.5 @ 150 then 120 + stepped approach | 2026-12-01 | Done | Mutopia MIDI; FluidSynth harpsichord |
| Lattice rings, end hold, L/R pad, symmetric swoops | 2026-12-02 | Done | `…_pad` / `…_pad_sym`; commit `8b79991` |
| Web size A/Bs from `…_pad` | 2026-12-02 | Done | CRF22 / 30fps / 720p delivery encodes |
| `FLOAT_SMOOTH` continuous + lively cut | 2026-12-02 | Done | `…_smooth_120_pad` + `_web_720`; `FLOAT_FPS` |
| More audio track options | 2026-12-02 | **Next** | Couple of alternatives; new mux/render names |

---

## Catalog & GIF (paused)

Prior focus (2026-11): media catalog VBA/helpers, dual-interval GIFs, sequence queue **S1–S6**. Details remain valid if work resumes:

- GIF script: `scripts/make_dual_interval_gif.py`; workflow: `GIF_WORKFLOW.md`
- Continuous list / middle frames under `~/Pictures/environmental caustics/purgatory_striders_11022026/…`
- Working catalog: `catalog/main catalog/Strider_Media_Catalog.xlsm`; blank template in `catalog/build/`
- After pull: `./scripts/install_mac_helpers.sh`; re-import `CatalogMacros.bas` if VBA changed
- Sequence queue S1–S6 (inventory → harden S → review helpers → filters → retag → JPEG+RAW) — start with user punch-list if revived

### Quick catalog shortcuts

| Shortcut | Macro |
|---|---|
| Q / I | Load photo Finder / Preview |
| W | Append photo + tag write-back |
| S | AppendPhotoSequence |
| Y | Caption column + embed |
| B / T | Batch import / copy tags |

API keys for captions: `../Virtual_Nexus/.env` (preferred), else repo `.env` (gitignored).
