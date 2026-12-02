#!/usr/bin/env python3
"""
9:16 (1080 x 1920) 48 s story: a cube already 1/3 of the way into the top of the frame slowly
DESCENDS toward a dancing WHITE sprite standing on a ground line of black circles; on beat 28
(42.0 s) the sprite crouches, jumps and strikes the cube, which then rises at TWICE its descent
speed until it touches the upper edge of the circle matrix, where it stops (still spinning) while
the sprite keeps dancing.

Same fine circle lattice (black background, 37 % gray circles), music = Canon (40 bpm) + 40 Hz
thwacks (+6 dB).  NOTE: the cube is 1/3 in at the start and resting at the top at the end, so the
video does not loop invisibly (the cube jumps back down at the seam); the music does loop.

  * Cube: 2.0 s per revolution; centre y goes from CUBE_Y_START (1/3 of the cube visible) down to
    CUBE_Y_STRIKE at T_STRIKE, then up at 2 x the descent speed to CUBE_Y_STOP and stays there.
    It is rasterised straight onto the canvas lattice at any height (faces = circles whose centre
    is inside the rhombus, edges = nearest circle to each point along the edge).
  * Ground: a zig-zag row of black (thin-ringed) circles right under the sprite's feet.
  * Sprite: continuous skeleton (scripts/sprite_poses.py), two-bone limbs, scaled up and sampled on
    the fine lattice; 32-beat choreography with poses on every beat and travel left/right/up.

Usage:  CUBE_GRID_SCALE=2 python3 scripts/make_cube_dance_9x16.py [--test] [out_dir [name]]
"""
import math
import multiprocessing as mp
import os
import subprocess
import sys

os.environ.setdefault("CUBE_GRID_SCALE", "2")

import numpy as np
from PIL import Image, ImageDraw, ImageFilter
from scipy.spatial import cKDTree

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import make_cube as mc  # noqa: E402
import make_cube_fm as fm  # noqa: E402
import make_jumping_jack as jj  # noqa: E402
import sprite_poses as sp  # noqa: E402

W, H = 1080, 1920
FPS = 60
SECONDS = int(os.environ.get("CUBE_SECONDS", 48))
FADE_OUT = float(os.environ.get("CUBE_FADE", 0))         # seconds of fade-out (video to black, audio to silence) at the end
SS = 2
BPM = 40.0
BEAT = 60.0 / BPM
SLOW = float(os.environ.get("CUBE_SLOW", 1))            # 1 = original motion; 2 = half speed (cube spin AND dance)
SPIN_SECONDS = 2.0 * SLOW
DANCE_BEAT = BEAT * SLOW                                # seconds per dance pose (audio stays at BEAT)
PHRASE = sp.PHRASE16 if SLOW == 2 else sp.PHRASE        # at half speed the 16-pose phrase fills 48 s
if SLOW == 2:
    sp.TRAVEL = list(sp.TRAVEL16)
    if SECONDS > 48:                                    # long clips: alternate the phrase with its mirror image
        sp.POSES["kickL"] = sp.mirror(sp.POSES["kick"])
        _m = {"point": "pointR", "pointR": "point", "kneeR": "kneeL", "kneeL": "kneeR",
              "airplane": "airplane2", "airplane2": "airplane", "kick": "kickL"}
        PHRASE = sp.PHRASE16 + [_m.get(n, n) for n in sp.PHRASE16]
        sp.TRAVEL = list(sp.TRAVEL16) + [(-x, y) for x, y in sp.TRAVEL16]
        sp.STRIKE_BEAT = 10 ** 6                        # (no finale: keep the bounce on everywhere)
FRAMES_PER_REV = int(round(SPIN_SECONDS * FPS))        # 120
N_FRAMES = SECONDS * FPS                                # 2880

YELLOW = (255, 255, 0)
GRAY37 = (94, 94, 94)
RED = (255, 0, 0)
WHITE = (255, 255, 255)
BLACK = (0, 0, 0)
RADIUS = 14.0 * (W / mc.WIDTH)                          # circle radius (px)

# ----------------------------------------------------------------- lattice ----
SCALE = W / mc.WIDTH
CSIZE = float(os.environ.get("CUBE_SIZE", 1.0))                # cube size multiplier (1.36 -> vertices reach the screen edges)
CUBE_R = 313.2 * SCALE * CSIZE                          # circumscribed radius of the cube hexagon
CUBE_CY = 120 + 313.2 * SCALE                                  # cube centre y on the canvas
CUBE_X = mc.X0 + mc.DX * mc.CENTER_COL
CUBE_Y = mc.Y0 + mc.DY * mc.CENTER_S
SHIFT_X = W / 2 - CUBE_X * SCALE
SHIFT_Y = CUBE_CY - CUBE_Y * SCALE

DXS, DYS = mc.DX * SCALE, mc.DY * SCALE
C_MIN = int(np.floor((-RADIUS - SHIFT_X - mc.X0 * SCALE) / DXS)) - 1
C_MAX = int(np.ceil((W + RADIUS - SHIFT_X - mc.X0 * SCALE) / DXS)) + 1
S_MIN = int(np.floor((-RADIUS - SHIFT_Y - mc.Y0 * SCALE) / DYS)) - 1
S_MAX = int(np.ceil((H + RADIUS - SHIFT_Y - mc.Y0 * SCALE) / DYS)) + 1
NODES = []
for _c in range(C_MIN, C_MAX + 1):
    for _s in range(S_MIN, S_MAX + 1):
        if (_s - _c) % 2:
            continue
        _x = (mc.X0 + mc.DX * _c) * SCALE + SHIFT_X
        _y = (mc.Y0 + mc.DY * _s) * SCALE + SHIFT_Y
        if -RADIUS <= _x <= W + RADIUS and -RADIUS <= _y <= H + RADIUS:
            NODES.append((_c, _s, _x, _y))
POS = {(c, s): (x, y) for c, s, x, y in NODES}

# ------------------------------------------------------------------ sprite ----
SPRITE_TOP = 985.0                                      # canvas y of the top of the sprite
SPRITE_SCALE_SRC = float(os.environ.get("SPRITE_SCALE", 0.60))                                 # sprite px -> source-lattice px
F = SPRITE_SCALE_SRC * SCALE                            # sprite px -> canvas px
PADX, PADY = 420, 220                                   # mask margins (sprite px): room for the sprite's travel
MW, MH = 540 + 2 * PADX, 908 + 2 * PADY                   # sprite is 540 x 908 sprite-px (10 x DX, 29 x DY)
OX = W / 2 - 270 * F                                    # canvas x of sprite x = 0
OY = SPRITE_TOP + 31 * F                                # canvas y of sprite y = 0
R_BODY, R_LIMB, R_DETAIL = 32.0, 40.0, 26.0
BLUR = 11.0                                             # sprite px (footprint of one lattice circle ~ 22)
THRESH = 0.5

_sx = [(x - OX) / F + PADX for c, s, x, y in NODES]
_sy = [(y - OY) / F + PADY for c, s, x, y in NODES]
SPR_IDX, SPR_U, SPR_V = [], [], []
for k, (u, v) in enumerate(zip(_sx, _sy)):
    if 0 <= u < MW and 0 <= v < MH:
        SPR_IDX.append(k)
        SPR_U.append(int(round(u)))
        SPR_V.append(int(round(v)))
SPR_IDX, SPR_U, SPR_V = np.array(SPR_IDX), np.array(SPR_U), np.array(SPR_V)

def sprite_mask(bones, discs, mirror):
    img = Image.new("L", (MW, MH), 0)
    d = ImageDraw.Draw(img)
    for (ax, ay), (bx, by) in bones:
        ax, ay, bx, by = ax + PADX, ay + PADY, bx + PADX, by + PADY
        d.line([ax, ay, bx, by], fill=255, width=int(round(2 * R_LIMB)))
        for x, y in ((ax, ay), (bx, by)):
            d.ellipse([x - R_LIMB, y - R_LIMB, x + R_LIMB, y + R_LIMB], fill=255)
    for x, y, r in discs:
        d.ellipse([x + PADX - r, y + PADY - r, x + PADX + r, y + PADY + r], fill=255)
    img = img.filter(ImageFilter.GaussianBlur(BLUR))
    arr = np.asarray(img, dtype=np.float32) / 255.0
    return arr[:, ::-1] if mirror else arr


def sprite_nodes(t):
    """Indices into NODES of the red sprite circles at time t (s)."""
    bones, discs = sp.shapes(sp.pose_at(t, DANCE_BEAT, PHRASE), R_BODY)
    arr = sprite_mask(bones, discs, False)
    on = arr[SPR_V, SPR_U] >= THRESH
    return SPR_IDX[on]


# ------------------------------------------------------------------- cube ----
NX = np.array([n[2] for n in NODES])
NY = np.array([n[3] for n in NODES])
TREE = cKDTree(np.c_[NX, NY])
CUBE_Y_START = -140.0                                   # centre y at t = 0: about 1/3 of the cube is in the frame
CUBE_Y_STRIKE = 540.0                                   # centre y when the sprite hits it
T_STRIKE = sp.STRIKE_BEAT * BEAT                        # 27.0 s
V_DOWN = (CUBE_Y_STRIKE - CUBE_Y_START) / T_STRIKE      # descent speed (px / s)
V_UP = 2.0 * V_DOWN                                     # rises at twice that
TOP_ROW_Y = float(NY[NY >= RADIUS].min())               # first circle row that is fully inside the frame (the matrix's upper edge)
CUBE_Y_STOP = TOP_ROW_Y + CUBE_R                        # the highest lit circle (vertex up) sits on that row
EDGE_THR = 36.0 / mc.K * SCALE                          # a circle lights up if within this of the edge line
EDGE_STEP = 6.0 / mc.K * SCALE


STAND = os.environ.get("CUBE_STAND") == "1"             # sprite stands ON TOP of the spinning cube (a foot always touches it)
FRONT = STAND or os.environ.get("CUBE_FRONT") == "1"              # sprite dances IN FRONT of a cube spinning in place
FRONT_Y = float(os.environ.get("CUBE_FRONT_Y", 1300))    # cube centre y in that mode (cube sits just above the ground)


def cube_y(t):
    if FRONT:
        return FRONT_Y
    if t <= T_STRIKE:
        return CUBE_Y_START + V_DOWN * t
    return max(CUBE_Y_STOP, CUBE_Y_STRIKE - V_UP * (t - T_STRIKE))     # stops at the top edge of the matrix


def cube_rev(t):
    """Revolutions completed: steady 1 / SPIN_SECONDS."""
    return t / SPIN_SECONDS


def _inside(poly, X, Y):
    sign = None
    ok = np.ones(len(X), bool)
    for i in range(len(poly)):
        (ax, ay), (bx, by) = poly[i], poly[(i + 1) % len(poly)]
        cr = (bx - ax) * (Y - ay) - (by - ay) * (X - ax)
        sg = cr > 0
        sign = sg if sign is None else sign
        ok &= (sg == sign) | (cr == 0)
    return ok


def cube_colors(rev, yc):
    """{node index: colour} of the cube with its centre at (W/2, yc), rotated by rev revolutions."""
    ang = 2 * math.pi * rev
    pt = {}
    for name, v in mc.VERT.items():
        x, y = mc.rot(v, ang)
        pt[name] = (W / 2 + SCALE * CSIZE * x, yc + SCALE * CSIZE * y)
    if yc - CUBE_R - 40 > H or yc + CUBE_R + 40 < 0:
        return {}
    colors = {}
    for names, col in mc.FACES:
        poly = [pt[n] for n in names]
        for k in np.nonzero(_inside(poly, NX, NY))[0]:
            colors[int(k)] = col
    for a, b in mc.EDGES:
        (ax, ay), (bx, by) = pt[a], pt[b]
        n = max(1, int(math.hypot(bx - ax, by - ay) / EDGE_STEP))
        u = np.linspace(0, 1, n + 1)
        q = np.c_[ax + (bx - ax) * u, ay + (by - ay) * u]
        d, idx = TREE.query(q)
        for k in np.unique(idx[d <= EDGE_THR]):
            colors[int(k)] = YELLOW
    return colors


# --------------------------------------------------------------- rendering ----
def _disc(d, x, y, r, fill):
    d.ellipse([x * SS - r * SS, y * SS - r * SS, x * SS + r * SS, y * SS + r * SS], fill=fill)


GROUND_Y = 1716.7                                       # just under the sprite's feet (lowest sprite circles: y = 1688)
GROUND = set()
for _c in sorted({n[0] for n in NODES}):                # per column, the circle closest to GROUND_Y -> zig-zag row
    _col = [(abs(n[3] - GROUND_Y), k) for k, n in enumerate(NODES) if n[0] == _c]
    GROUND.add(min(_col)[1])
if os.environ.get("CUBE_NO_GROUND") == "1":             # no black ground line
    GROUND = set()


def make_background():
    img = Image.new("RGB", (W * SS, H * SS), BLACK)
    d = ImageDraw.Draw(img)
    for k, (c, s, x, y) in enumerate(NODES):
        if k in GROUND:                                 # black circle with a thin gray ring
            d.ellipse([x * SS - RADIUS * SS, y * SS - RADIUS * SS, x * SS + RADIUS * SS, y * SS + RADIUS * SS],
                      fill=BLACK, outline=GRAY37, width=SS + 1)
        else:
            _disc(d, x, y, RADIUS, GRAY37)
    return img


BG = None


# ---- sprite standing on the cube ------------------------------------------------------------------
_UI = np.rint((NX - OX) / F + PADX).astype(int)
_UOK = (_UI >= 0) & (_UI < MW)
_UIc = np.clip(_UI, 0, MW - 1)
RF = R_LIMB * F + 8.0                                   # canvas px: nodes this close to an ankle count as "foot"
S_LO, S_HI, S_STEP = -1300.0, -300.0, 12.0              # search range of the sprite's vertical shift (canvas px)
if STAND:
    sp.TRAVEL = [(0.5 * x, y) for x, y in sp.TRAVEL]    # stay over the top of the cube


def stand_nodes(t, lit):
    """(sprite node indices, shift): the sprite is lowered until a foot circle would land on a lit cube circle."""
    bones, discs = sp.shapes(sp.pose_at(t, DANCE_BEAT, PHRASE), R_BODY)
    arr = sprite_mask(bones, discs, False)
    feet = [bones[3][1], bones[7][1]]
    fx = [OX + F * f[0] for f in feet]
    fy = [OY + F * f[1] for f in feet]

    def ev(shift):
        v = np.rint((NY - OY - shift) / F + PADY).astype(int)
        ok = _UOK & (v >= 0) & (v < MH)
        on = np.zeros(len(NX), bool)
        on[ok] = arr[v[ok], _UIc[ok]] >= THRESH
        foot = np.zeros(len(NX), bool)
        for x0, y0 in zip(fx, fy):
            foot |= (np.hypot(NX - x0, NY - (y0 + shift)) <= RF) & on
        return on, foot

    s = S_LO
    while s < S_HI and not (ev(s)[1] & lit).any():
        s += S_STEP
    lo, hi = s - S_STEP, s                              # no overlap at lo, overlap at hi
    for _ in range(14):
        mid = 0.5 * (lo + hi)
        if (ev(mid)[1] & lit).any():
            hi = mid
        else:
            lo = mid
    on, foot = ev(lo)
    return np.nonzero(on)[0], lo, foot


def render_frame(n):
    t = n / FPS
    img = BG.copy()
    d = ImageDraw.Draw(img)
    cube = cube_colors(cube_rev(t), cube_y(t))
    for k, col in cube.items():
        _disc(d, NODES[k][2], NODES[k][3], RADIUS, col)
    if STAND:
        lit = np.zeros(len(NX), bool)
        lit[list(cube)] = True
        spr = stand_nodes(t, lit)[0]
    else:
        spr = sprite_nodes(t)
    for k in spr:
        _disc(d, NODES[k][2], NODES[k][3], RADIUS, WHITE)
    return img.reduce(SS)


def render_bytes(n):
    return render_frame(n).tobytes()


def init():
    global BG
    BG = make_background()


def test(out_dir):
    init()
    times = [0.0, 14.0, 30.0, 40.0, 41.5, 42.0, 43.0, 44.5, 46.0, 46.8, 47.9]
    ims = [render_frame(int(round(t * FPS))) for t in times]
    w, h = W // 4, H // 4
    cols = 6
    sheet = Image.new("RGB", (w * cols, h * 2))
    for i, im in enumerate(ims):
        sheet.paste(im.resize((w, h), Image.LANCZOS), ((i % cols) * w, (i // cols) * h))
    sheet.save(os.path.join(out_dir, "finale_test_sheet.png"))
    t_stop = T_STRIKE + (CUBE_Y_STRIKE - CUBE_Y_STOP) / V_UP
    tops = []
    for k in range(240):                                    # one full revolution at rest
        col = cube_colors(k / 240, CUBE_Y_STOP)
        tops.append(min(NY[i] for i in col))
    print(f"descent {V_DOWN:.1f} px/s for {T_STRIKE:.0f} s; rise {V_UP:.1f} px/s, stops at t = {t_stop:.1f} s at y = "
          f"{CUBE_Y_STOP:.0f}; top row y = {TOP_ROW_Y:.1f}; highest lit circle over a revolution at rest: "
          f"{min(tops):.1f} .. {max(tops):.1f}")
    t = T_STRIKE
    idx = sprite_nodes(t)
    cube = cube_colors(cube_rev(t), cube_y(t))
    cp = np.array([(NX[k], NY[k]) for k in cube])
    sp_pts = np.c_[NX[idx], NY[idx]]
    dmin = np.sqrt(((sp_pts[:, None, :] - cp[None, :, :]) ** 2).sum(-1)).min()
    print(f"at strike t={t}: lowest lit cube circle y {max(NY[k] for k in cube):.0f}; highest sprite circle "
          f"y {NY[idx].min():.0f}; min centre distance {dmin:.1f} px (adjacent circles ~ 33-38; 0 = same circle)")


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    out_dir = args[0] if args else os.path.join("animations", "cube_dance_9x16")
    name = args[1] if len(args) > 1 else "cube_dance_thwack40_plus6dB_9x16_loop"
    os.makedirs(out_dir, exist_ok=True)
    if "--test" in sys.argv:
        test(out_dir)
        return

    wav = os.environ.get("CUBE_WAV", os.path.join("animations", "audio_tests", "canon_plus_40hz_plus6dB.wav"))
    mp4 = os.path.join(out_dir, f"{name}.mp4")
    init()
    render_frame(int(20 * FPS)).save(os.path.join(out_dir, "poster_frame_t20s.png"))
    ff = subprocess.Popen([
        "ffmpeg", "-y", "-loglevel", "error", "-f", "rawvideo", "-pix_fmt", "rgb24",
        "-s", f"{W}x{H}", "-framerate", str(FPS), "-i", "-", "-i", wav,
        "-vf", "scale=out_color_matrix=bt709:out_range=tv,format=yuv420p" +
               (f",fade=t=out:st={SECONDS - FADE_OUT}:d={FADE_OUT}" if FADE_OUT else ""),
        "-c:v", "libx264", "-profile:v", "high", "-level", "4.2", "-preset", "slow",
        "-crf", "17", "-tune", "animation", "-maxrate", "14M", "-bufsize", "28M",
        "-colorspace", "bt709", "-color_primaries", "bt709", "-color_trc", "bt709",
        "-c:a", "aac", "-b:a", "192k"] + (["-af", f"afade=t=out:st={SECONDS - FADE_OUT}:d={FADE_OUT}"] if FADE_OUT else []) + [ "-ac", "2", "-ar", "48000",
        "-movflags", "+faststart", "-shortest", mp4], stdin=subprocess.PIPE)
    ctx = mp.get_context("fork")
    with ctx.Pool(max(1, (os.cpu_count() or 2) - 1)) as pool:
        for i, b in enumerate(pool.imap(render_bytes, range(N_FRAMES), chunksize=4)):
            ff.stdin.write(b)
            if i % 300 == 0:
                print(f"frame {i}/{N_FRAMES}", flush=True)
    ff.stdin.close()
    ff.wait()
    print("wrote", mp4)


if __name__ == "__main__":
    main()
