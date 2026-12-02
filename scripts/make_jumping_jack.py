#!/usr/bin/env python3
"""
Jumping-jack animation built on the offset circle grid of the "hombre" character.

  * 20 frames, 20 fps  ->  exactly 1.0 s per loop (GIF delay = 5 cs = 50 ms)
  * Frame 10 is the original design (arms up, legs wide) = the "open" pose.
  * Frame 0 / 20 is the "closed" pose (arms down, feet together).
  * Head + torso come straight from the original design; arms and legs are
    two-bone limbs whose joints move, and every circle whose centre falls
    inside a limb (a "capsule" around the bones) is filled red.
  * The grid is exactly the original 11 x 15 circles (matches the physical model).
    The open pose already fills every row, so the "hop" is shown by tucking the
    feet up while airborne; the head and torso never move.

Usage:  python3 scripts/make_jumping_jack.py [out_dir]
Writes: <out_dir>/frames/frame_00.png ... frame_19.png
        <out_dir>/jumping_jack.gif   (+ jumping_jack.mp4 if ffmpeg exists)
        <out_dir>/contact_sheet.png
"""
import math
import os
import shutil
import subprocess
import sys

from PIL import Image, ImageDraw

# ----------------------------------------------------------------- grid ----
N_FRAMES = 20
FPS = 20

COLS = 11
DX = 54.0           # horizontal spacing between neighbouring columns (px)
DY = 31.3           # half-row step (odd columns are offset by one half-row)
X0, Y0 = 59.0, 44.0  # centre of circle (col 0, half-row 0) in the original art
RADIUS = 29
STROKE = 2

S_ROWS = 30          # half-rows in the original design (0..29)
HEAD_ROWS = 0        # no extra rows: grid size must match the physical model
S_TOTAL = S_ROWS + HEAD_ROWS
WIDTH = 667
HEIGHT = 1024 + int(round(HEAD_ROWS * DY))

RED = (255, 0, 0)
WHITE = (255, 255, 255)
BLACK = (0, 0, 0)

# Original design, open pose: red circles per half-row s (read from the image).
ORIGINAL = {
    0: [0, 2, 8, 10], 1: [1, 5, 9], 2: [0, 4, 6, 10], 3: [1, 3, 5, 7],
    4: [0, 10], 5: [1, 3, 5, 7, 9], 6: [0, 4, 6, 10], 7: [1, 5, 9],
    8: [0, 2, 8, 10], 9: [1, 3, 5, 7, 9], 10: [2, 4, 6, 8], 11: [3, 5, 7],
    12: [4, 6], 13: [3, 5], 14: [4, 6], 15: [3, 5], 16: [4, 6],
    17: [3, 5, 7], 18: [2, 4, 6, 8], 19: [1, 3, 7, 9], 20: [2, 8],
    21: [1, 9], 22: [2, 8], 23: [1, 9], 24: [2, 8], 25: [1, 9],
    26: [2, 8], 27: [1, 3, 7, 9], 28: [0, 2, 8, 10], 29: [1, 9],
}
RED_CELLS = {(c, s) for s, cs in ORIGINAL.items() for c in cs}

# --- limb cells of the left side in the original (the right side is mirrored)
ARM_L = {(2, 8), (1, 9), (3, 9), (2, 10),                      # shoulder bar
         (0, 0), (1, 1), (0, 2), (1, 3), (0, 4), (1, 5), (0, 6), (1, 7), (0, 8)}  # forearm
HAND_L = {(2, 0)}
LEG_L = {(2, 18), (1, 19), (3, 19), (2, 20),                   # thigh bar
         (1, 21), (2, 22), (1, 23), (2, 24), (1, 25), (2, 26), (1, 27), (2, 28), (1, 29)}  # shin
FOOT_L = {(3, 27), (0, 28)}


def mirror(cells):
    return {(COLS - 1 - c, s) for c, s in cells}


LIMB_CELLS = (ARM_L | mirror(ARM_L) | HAND_L | mirror(HAND_L)
              | LEG_L | mirror(LEG_L) | FOOT_L | mirror(FOOT_L))
BODY = RED_CELLS - LIMB_CELLS   # head + torso, never moves relative to the hop

# ------------------------------------------------------------ geometry ----
# Work in "grid pixels": circle (c, s) has centre (DX*c, DY*s).  Y of the
# original art is measured from the top of the ORIGINAL 30 half-rows.
R_LIMB = 34.0        # capsule radius: just over one half-row step (31.3)


def cell_xy(c, s):
    return DX * c, DY * s


def seg_dist(px, py, ax, ay, bx, by):
    vx, vy = bx - ax, by - ay
    L2 = vx * vx + vy * vy
    t = 0.0 if L2 == 0 else max(0.0, min(1.0, ((px - ax) * vx + (py - ay) * vy) / L2))
    return math.hypot(px - (ax + t * vx), py - (ay + t * vy))


def lerp(a, b, t):
    return a + (b - a) * t


def smooth(t):
    t = max(0.0, min(1.0, t))
    return t * t * (3 - 2 * t)


def openness(p):
    """0 = closed, 1 = open.  p is the cycle phase (0..1); open at p = 0.5."""
    return 0.5 - 0.5 * math.cos(2 * math.pi * p)


# Joint positions (left side, grid px, in ORIGINAL coordinates) -------------
SHOULDER = (135.0, DY * 9)               # where the shoulder bar meets the torso
ELBOW_OPEN = (27.0, DY * 9)              # open: shoulder bar is horizontal
ELBOW_CLOSED = (27.0, DY * 9 + 56.0)     # closed: shoulder droops a little
FOREARM = DY * 9                         # forearm length (open: wrist at y = 0)
SWING = 0.45                             # inward bulge of the wrist while it swings

HIP = (189.0, DY * 19)                   # fixed hip joint
KNEE_OPEN, KNEE_CLOSED = 81.0, 189.0     # x of the knee / foot, open vs closed
FOOT_Y = DY * 29


def left_limbs(p, lift=0.0):
    """Return the bones (list of ((ax, ay), (bx, by))) for the left arm + leg
    plus the 'hand' and 'foot' anchor points, at cycle phase p."""
    ua = smooth(openness(p + 0.02))   # arm openness
    ul = openness(p)                  # knee openness
    uf = smooth(openness(p + 0.05))   # foot leads the knee a little

    elbow = (lerp(ELBOW_CLOSED[0], ELBOW_OPEN[0], ua), lerp(ELBOW_CLOSED[1], ELBOW_OPEN[1], ua))
    # the wrist sweeps down -> up along a flattened ellipse that bulges inward
    wrist = (elbow[0] + SWING * FOREARM * math.sin(math.pi * ua),
             elbow[1] + FOREARM * math.cos(math.pi * ua))
    arm = [(SHOULDER, elbow), (elbow, wrist)]

    knee = (lerp(KNEE_CLOSED, KNEE_OPEN, ul), HIP[1])
    foot = (lerp(KNEE_CLOSED, KNEE_OPEN, uf), FOOT_Y - lift)
    leg = [(HIP, knee), (knee, foot)]
    return arm, leg, wrist, foot


def mirror_pt(pt):
    return ((COLS - 1) * DX - pt[0], pt[1])


def foot_lift(p):
    """Whole rows (62.6 px) the feet are tucked up while airborne."""
    return int(round(1.6 * abs(math.sin(2 * math.pi * p)))) * 2 * DY


def frame_cells(i):
    """Set of (col, s') red circles for frame i, s' indexes the tall grid."""
    p = i / N_FRAMES
    lift = foot_lift(p)
    dy_cells = HEAD_ROWS                    # body never moves
    dy_px = DY * dy_cells

    red = {(c, s + dy_cells) for c, s in BODY}

    arm, leg, wrist, foot = left_limbs(p, lift)
    bones = []
    for side in (0, 1):
        for a, b in arm + leg:
            if side:
                a, b = mirror_pt(a), mirror_pt(b)
            bones.append(((a[0], a[1] + dy_px), (b[0], b[1] + dy_px)))

    for c in range(COLS):
        for s in range(c % 2, S_TOTAL, 2):
            x, y = cell_xy(c, s)
            if any(seg_dist(x, y, a[0], a[1], b[0], b[1]) <= R_LIMB for a, b in bones):
                red.add((c, s))

    # Little "detail" circles: a thumb next to each hand and a toe next to each foot.
    def nearest(x, y):
        best = None
        for c in range(COLS):
            for s in range(c % 2, S_TOTAL, 2):
                cx, cy = cell_xy(c, s)
                d = math.hypot(cx - x, cy - y)
                if best is None or d < best[0]:
                    best = (d, (c, s))
        return best[1]

    for side in (0, 1):
        w, f = (wrist, foot) if not side else (mirror_pt(wrist), mirror_pt(foot))
        sgn = 1 if not side else -1
        red.add(nearest(w[0] + sgn * 81.0, w[1] + dy_px))             # thumb (inward)
        red.add(nearest(f[0] + sgn * 81.0, f[1] - 63.0 + dy_px))      # toe (inward)
        red.add(nearest(f[0] - sgn * 81.0, f[1] - 31.0 + dy_px))      # heel (outward)
    return red


# ------------------------------------------------------------ rendering ----
def render(red, scale=2):
    img = Image.new("RGB", (WIDTH * scale, HEIGHT * scale), WHITE)
    d = ImageDraw.Draw(img)
    r = RADIUS * scale
    for c in range(COLS):
        for s in range(c % 2, S_TOTAL, 2):
            cx = (X0 + DX * c) * scale
            cy = (Y0 + DY * s) * scale
            d.ellipse([cx - r, cy - r, cx + r, cy + r],
                      fill=RED if (c, s) in red else WHITE,
                      outline=BLACK, width=STROKE * scale)
    return img.resize((WIDTH, HEIGHT), Image.LANCZOS)


def ascii_frame(red):
    out = []
    for s in range(S_TOTAL):
        out.append("".join(("#" if (c, s) in red else ".") if (c % 2 == s % 2) else " "
                           for c in range(COLS)))
    return "\n".join(out)


def main():
    out_dir = sys.argv[1] if len(sys.argv) > 1 else os.path.join("animations", "jumping_jack")
    frames_dir = os.path.join(out_dir, "frames")
    os.makedirs(frames_dir, exist_ok=True)

    frames, sets = [], []
    for i in range(N_FRAMES):
        red = frame_cells(i)
        sets.append(red)
        img = render(red)
        img.save(os.path.join(frames_dir, f"frame_{i:02d}.png"))
        frames.append(img)

    # Sanity check: frame 10 must be the original design (shifted down by the headroom rows)
    orig = {(c, s + HEAD_ROWS) for c, s in RED_CELLS}
    diff = sorted(sets[N_FRAMES // 2] ^ orig)
    print("frame 10 vs original design - differing circles:", diff)

    # GIF: delay in 1/100 s -> 5 cs = 50 ms = 20 fps
    pal = [f.convert("P", palette=Image.ADAPTIVE, colors=16) for f in frames]
    pal[0].save(os.path.join(out_dir, "jumping_jack.gif"), save_all=True,
                append_images=pal[1:], duration=1000 // FPS, loop=0, disposal=1)

    if shutil.which("ffmpeg"):
        subprocess.run(["ffmpeg", "-y", "-loglevel", "error", "-framerate", str(FPS),
                        "-i", os.path.join(frames_dir, "frame_%02d.png"),
                        "-vf", "scale=trunc(iw/2)*2:trunc(ih/2)*2", "-c:v", "libx264",
                        "-pix_fmt", "yuv420p", os.path.join(out_dir, "jumping_jack.mp4")],
                       check=False)

    # Contact sheet (5 x 4) for quick review
    tw, th = WIDTH // 3, HEIGHT // 3
    sheet = Image.new("RGB", (tw * 5, th * 4), WHITE)
    for i, f in enumerate(frames):
        sheet.paste(f.resize((tw, th), Image.LANCZOS), ((i % 5) * tw, (i // 5) * th))
    sheet.save(os.path.join(out_dir, "contact_sheet.png"))

    if "--ascii" in sys.argv:
        for i, red in enumerate(sets):
            print(f"--- frame {i}\n{ascii_frame(red)}")


if __name__ == "__main__":
    main()
