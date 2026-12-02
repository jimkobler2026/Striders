#!/usr/bin/env python3
"""
Slow-spin cube with a 40 Hz pulse train whose rate is frequency-modulated at 6 Hz.

  * Instantaneous pulse rate  f(t) = 40 + 2 sin(2 pi 6 t) Hz   (38 .. 42 Hz, 6 Hz modulation).
  * Pulse phase  Phi(t) = integral f = 40 t + (2 / (2 pi 6)) (1 - cos(2 pi 6 t));
    a thwack fires whenever Phi crosses an integer (first one at t = 0).
  * Same sound as before: identical thwacks, band-passed at 423 Hz (3 cascaded biquads,
    80 Hz wide), rendered as a steady-state track so tails carry across the clip boundary.
  * Cube spin halved: 0.5556 rev/s (1.8 s per revolution), 60 fps, same pictures as
    make_cube_slow40.py.

Outputs (animations/cube_fm/):
  cube_fm_5periods.mp4 / .mov / .wav
      exactly 5 modulation periods = 5/6 s = 50 frames @ 60 fps (0.463 revolution).
      5 periods contain 33.33 pulses, so this clip cannot repeat seamlessly (the pulse
      spacing across the seam would be 1/3 of normal) - it is the clip as specified.
  cube_fm_loop9s.mp4 / .mov / .wav
      54 modulation periods = 9 s = exactly 5 revolutions and exactly 360 pulses, so
      audio and video both loop seamlessly (and the rate profile repeats exactly).
  fm_check.png   instantaneous rate, pulse times, envelope spectrum

Usage:  python3 scripts/make_cube_fm.py [out_dir]
"""
import math
import os
import shutil
import sys
import tempfile

import numpy as np
from PIL import Image
from scipy.signal import hilbert, sosfilt

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import make_cube as mc  # noqa: E402
import make_cube_40hz as m40  # noqa: E402
import make_cube_audio as ca  # noqa: E402
import make_cube_slow40 as slow  # noqa: E402

SR = m40.SR
FPS = slow.FPS
F0, DEV, FMOD = 40.0, 2.0, 6.0
PERIOD = 1.0 / FMOD                                # one modulation period (s)
SPIN_SLOWDOWN = 2                                   # relative to make_cube_slow40 (0.9 s/rev)
FRAMES_PER_REV = SPIN_SLOWDOWN * slow.FRAMES_PER_REV   # 108 frames/rev = 1.8 s/rev at 60 fps


def rate(t):
    return F0 + DEV * np.sin(2 * np.pi * FMOD * np.asarray(t))


def phase(t):
    t = np.asarray(t, dtype=float)
    return F0 * t + DEV / (2 * np.pi * FMOD) * (1 - np.cos(2 * np.pi * FMOD * t))


def pulse_times(seconds):
    """Times in [0, seconds) where the pulse phase crosses an integer."""
    n_max = int(math.floor(phase(seconds) - 1e-9)) + 1
    grid = np.linspace(0, seconds, int(seconds * 200000) + 1)
    ph = phase(grid)                                # monotonic (rate > 0)
    ks = np.arange(0, n_max)
    ts = np.interp(ks, ph, grid)
    return ts[ts < seconds - 1e-9]


def render_audio(times, seconds):
    hit = ca.thwack(np.random.default_rng(11), vel=1.0)
    period = int(round(seconds * SR))
    track = np.zeros(3 * period)
    for rep in range(3):
        for t in times:
            i = rep * period + int(round(t * SR))
            j = min(len(track), i + len(hit))
            track[i:j] += hit[: j - i]
    y = sosfilt(m40.bandpass_sos(m40.BANDPASS_HZ, m40.BANDPASS_BW, m40.BANDPASS_STAGES, SR), track)
    y = y[period:2 * period]
    return y * (0.9 / np.max(np.abs(y)))


def revolution_maps():
    states = mc.revolution_states()
    K = len(states)
    maps, j = [states[0]], 0
    for i in range(1, FRAMES_PER_REV):
        j = max(int(i * K / FRAMES_PER_REV), j + 1)
        while j < K - 1 and mc.diff(states[j], maps[-1]) == 0:
            j += 1
        maps.append(states[j])
    return maps


def build(tmp, out_dir, name, seconds, periods_label, maps, imgs):
    n_frames = int(round(seconds * FPS))
    full = os.path.join(tmp, name)
    os.makedirs(full)
    for n in range(n_frames):
        os.link(os.path.join(tmp, "period", f"f_{n % FRAMES_PER_REV:04d}.png"),
                os.path.join(full, f"f_{n:04d}.png"))
    times = pulse_times(seconds)
    y = render_audio(times, seconds)
    wav = os.path.join(out_dir, f"{name}.wav")
    m40.write_wav(wav, y)
    m40.encode(full, "f_%04d.png", wav, os.path.join(out_dir, f"{name}.mp4"), fps=FPS)
    m40.encode(full, "f_%04d.png", wav, os.path.join(out_dir, f"{name}.mov"),
               acodec=("pcm_s16le",), fps=FPS)
    return times, y, n_frames


def main():
    out_dir = sys.argv[1] if len(sys.argv) > 1 else os.path.join("animations", "cube_fm")
    os.makedirs(out_dir, exist_ok=True)
    tmp = tempfile.mkdtemp(prefix="cube_fm_")

    maps = revolution_maps()
    os.makedirs(os.path.join(tmp, "period"))
    for i, m in enumerate(maps):
        mc.render(m).save(os.path.join(tmp, "period", f"f_{i:04d}.png"))

    t5, y5, n5 = build(tmp, out_dir, "cube_fm_5periods", 5 * PERIOD, "5", maps, None)
    tL, yL, nL = build(tmp, out_dir, "cube_fm_loop9s", 54 * PERIOD, "54", maps, None)

    # ---- checks / figure ----
    for label, ts, secs in (("5 periods (0.833 s)", t5, 5 * PERIOD), ("loop (9 s)", tL, 54 * PERIOD)):
        gaps = np.diff(ts)
        inst = 1.0 / gaps
        print(f"{label}: {len(ts)} pulses; inter-pulse rate {inst.min():.2f}..{inst.max():.2f} Hz "
              f"(model {rate(np.linspace(0, secs, 100000)).min():.2f}..{rate(np.linspace(0, secs, 100000)).max():.2f}); "
              f"phase at the end {phase(secs):.3f} cycles")
    seam = (tL[0] + 54 * PERIOD) - tL[-1]
    print(f"loop seam: last pulse -> first pulse of the next loop = {seam*1000:.2f} ms "
          f"(rate there ~{1/seam:.1f} Hz); 5-period clip would give "
          f"{((t5[0] + 5*PERIOD) - t5[-1])*1000:.2f} ms")

    os.environ.setdefault("MPLCONFIGDIR", "/tmp/mplcfg")
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    fig, ax = plt.subplots(3, 1, figsize=(11, 10))
    tt = np.linspace(0, 5 * PERIOD, 2000)
    ax[0].plot(tt, rate(tt), 'b', lw=1, label='model f(t) = 40 + 2 sin(2π·6 t)')
    ax[0].plot((t5[:-1] + t5[1:]) / 2, 1 / np.diff(t5), 'k.', label='measured from pulse times')
    for k in range(6):
        ax[0].axvline(k * PERIOD, color='r', lw=0.5, alpha=0.5)
    ax[0].set_ylim(37, 43); ax[0].set_ylabel('pulse rate (Hz)'); ax[0].legend(loc='lower right')
    ax[0].set_title('5 modulation periods (red = period boundaries)')
    ax[1].plot(np.arange(len(y5)) / SR, y5, lw=0.5, color='k')
    ax[1].vlines(t5, -1, 1, color='r', lw=0.5, alpha=0.6); ax[1].set_xlabel('time (s)')
    ax[1].set_title('audio (red = scheduled pulse times)')
    env = np.abs(hilbert(yL)); env -= env.mean()
    fe = np.fft.rfftfreq(len(env), 1 / SR)
    Pe = np.abs(np.fft.rfft(env * np.hanning(len(env))))
    m = (fe > 0) & (fe < 130)
    ax[2].vlines(fe[m], 0, Pe[m] / Pe[m].max(), color='k', lw=0.8)
    for f0 in (40,):
        ax[2].axvline(f0, color='b', lw=0.6)
    ax[2].set_title('envelope spectrum of the 9 s loop: 40 Hz carrier of the pulse rate with sidebands every 6 Hz')
    ax[2].set_xlabel('Hz')
    fig.tight_layout(); fig.savefig(os.path.join(out_dir, "fm_check.png"), dpi=100)

    # spectral sidebands
    pk = fe[m][np.argsort(Pe[m])[::-1][:8]]
    print("strongest envelope-spectrum components (Hz):", np.round(np.sort(pk), 2))
    shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    main()
