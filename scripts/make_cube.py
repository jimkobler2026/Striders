#!/usr/bin/env python3
"""
Solid cube on the 11 x 15 offset circle grid, seen straight down a body diagonal.

  * Grid: the original 11 columns plus EXTRA_COLS = 2 on each side = 15 columns x 15 rows
    (the extra columns keep the same half-row offset pattern), so the whole cube now fits
    inside the grid at every angle.  Setting the environment variable CUBE_GRID_SCALE=2
    doubles rows and columns (30 x 30, edges 11 circles long) on the same canvas.
  * Start pose: the near corner is the centre circle (col 7 of 15, half-row 15); the three
    visible edges leave it straight up and at 30 deg below horizontal, i.e. exactly along
    the grid's own lattice directions, so each edge is exactly 6 circles.  The hexagonal
    outline is 11 columns wide at this angle.
  * Edges = white circles, the three visible faces = red / blue / green circles,
    everything else = black circles.  Faces are opaque (a cube seen down its diagonal
    always shows exactly three faces).
  * 10 s @ 20 fps = 200 frames: one full revolution about the central corner (the
    viewing axis), ending exactly where it started, so the GIF loops seamlessly.
  * Circles are snapped to the grid, so the picture stays identical for several degrees
    around every lattice-aligned angle (the rotation would visibly stall there).  To
    avoid that, the revolution is scanned at 0.05 deg, all DISTINCT pictures are
    collected (about 535), and the 200 frames are evenly spaced through that sequence.
    Every frame differs from the one before it, and frame 0 is the exact start pose.

Usage:  python3 scripts/make_cube.py [out_dir]
"""
import math
import os
import shutil
import subprocess
import sys
import tempfile

from PIL import Image, ImageDraw

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import make_jumping_jack as jj  # noqa: E402

SECONDS = 10
FPS = 20
N_FRAMES = SECONDS * FPS

# GRID_SCALE = 2 : same canvas, circles half the diameter and spacing -> 30 columns x 30 rows,
#                  cube edges 11 circles long instead of 6 (same size on screen).
GRID_SCALE = int(os.environ.get("CUBE_GRID_SCALE", "1"))
K = GRID_SCALE

EXTRA_COLS = 2                         # extra original-size columns on EACH side of the original 11
COLS, S_TOTAL = (jj.COLS + 2 * EXTRA_COLS) * K, jj.S_TOTAL * K
_w = jj.WIDTH + int(round(2 * EXTRA_COLS * jj.DX))
WIDTH, HEIGHT = _w + (_w % 2), jj.HEIGHT                   # even width for video encoders
DX, DY = jj.DX / K, jj.DY / K
RADIUS, STROKE = jj.RADIUS / K, max(1, jj.STROKE // K)
X0, Y0 = jj.X0, jj.Y0
STEP_V = 2 * DY                       # vertical distance between circles in a column
EDGE_CIRCLES = 5 * K + 1              # circles per cube edge (6 at K=1, 11 at K=2)
N = EDGE_CIRCLES - 1                  # spacings per edge

CENTER_COL, CENTER_S = (5 + EXTRA_COLS) * K, 15 * K   # near corner = this circle
CX, CY = DX * CENTER_COL, DY * CENTER_S

RED = (255, 0, 0)
BLUE = (0, 80, 255)
GREEN = (0, 190, 0)
BLACK = jj.BLACK
WHITE = jj.WHITE

# Cube outline at angle 0, relative to the near corner (screen coords, y down).
# Edge vectors follow lattice steps so each edge lands on exactly 6 circles.
UP = (0.0, -N * STEP_V)               # edge going straight up
LEFT = (-N * DX, N * DY)              # edge going down-left  (30 deg below horizontal)
RIGHT = (N * DX, N * DY)              # edge going down-right


def add(p, q):
    return (p[0] + q[0], p[1] + q[1])


ORIGIN = (0.0, 0.0)
VERT = {
    "C": ORIGIN, "U": UP, "L": LEFT, "R": RIGHT,
    "UL": add(UP, LEFT), "UR": add(UP, RIGHT), "LR": add(LEFT, RIGHT),
}
# The 9 visible edges (3 inner + 6 silhouette)
EDGES = [("C", "U"), ("C", "L"), ("C", "R"),
         ("U", "UL"), ("L", "UL"), ("L", "LR"), ("R", "LR"), ("U", "UR"), ("R", "UR")]
# Faces (rhombi), counter-clockwise or clockwise - the test below handles either
FACES = [(["C", "U", "UL", "L"], RED),      # upper-left
         (["C", "U", "UR", "R"], BLUE),     # upper-right
         (["C", "L", "LR", "R"], GREEN)]    # bottom


def rot(p, ang):
    c, s = math.cos(ang), math.sin(ang)
    return (c * p[0] - s * p[1], s * p[0] + c * p[1])


def placed(name, ang):
    x, y = rot(VERT[name], ang)
    return (CX + x, CY + y)


def nearest_cell(x, y):
    """Circle (col, half-row) closest to (x, y), or None if no circle is near."""
    best = None
    c0 = int(round(x / DX))
    for c in (c0 - 1, c0, c0 + 1):
        if not 0 <= c < COLS:
            continue
        s0 = int(round((y / DY - c % 2) / 2)) * 2 + c % 2
        for s in (s0 - 2, s0, s0 + 2):
            if not 0 <= s < S_TOTAL:
                continue
            d = math.hypot(x - DX * c, y - DY * s)
            if best is None or d < best[0]:
                best = (d, (c, s))
    return best[1] if best and best[0] <= 36.0 / K else None


def inside(poly, x, y):
    """Point-in-convex-polygon (works for either winding)."""
    sign = 0
    for i in range(len(poly)):
        (ax, ay), (bx, by) = poly[i], poly[(i + 1) % len(poly)]
        cr = (bx - ax) * (y - ay) - (by - ay) * (x - ax)
        if cr != 0:
            if sign == 0:
                sign = 1 if cr > 0 else -1
            elif (cr > 0) != (sign > 0):
                return False
    return True


def frame_colors(t):
    """Map circle (col, half-row) -> RGB for the cube rotated by 2*pi*t about the corner."""
    ang = 2 * math.pi * t
    colors = {}

    # faces: circles whose centre lies inside the (rotated) rhombus
    for names, colour in FACES:
        poly = [placed(n, ang) for n in names]
        for c in range(COLS):
            for s in range(c % 2, S_TOTAL, 2):
                if inside(poly, DX * c, DY * s):
                    colors[(c, s)] = colour

    # edges: trace each edge and light the nearest circle to every sample (1 circle wide)
    for a, b in EDGES:
        (ax, ay), (bx, by) = placed(a, ang), placed(b, ang)
        n = max(1, int(math.hypot(bx - ax, by - ay) / (6.0 / K)))
        for k in range(n + 1):
            u = k / n
            cell = nearest_cell(ax + (bx - ax) * u, ay + (by - ay) * u)
            if cell:
                colors[cell] = WHITE
    return colors


def render(colors, scale=2):
    img = Image.new("RGB", (WIDTH * scale, HEIGHT * scale), WHITE)
    d = ImageDraw.Draw(img)
    r = RADIUS * scale
    for c in range(COLS):
        for s in range(c % 2, S_TOTAL, 2):
            cx = (X0 + DX * c) * scale
            cy = (Y0 + DY * s) * scale
            d.ellipse([cx - r, cy - r, cx + r, cy + r],
                      fill=colors.get((c, s), BLACK), outline=BLACK, width=STROKE * scale)
    return img.resize((WIDTH, HEIGHT), Image.LANCZOS)


def revolution_states_indexed(steps=7200):
    """All distinct pictures of one revolution, in order, starting at angle 0.

    Returns (pictures, first_scan_step) where first_scan_step[i] is the scan step
    (angle = step / steps * 360 deg) at which picture i first appears.
    """
    states, starts, prev = [], [], None
    for k in range(steps):
        m = frame_colors(k / steps)
        key = frozenset(m.items())
        if key != prev:
            states.append((key, m))
            starts.append(k)
            prev = key
    if states[0][0] == states[-1][0]:       # last picture is the start pose again
        states.pop()
        starts.pop()
    return [m for _, m in states], starts


def revolution_states(steps=7200):
    return revolution_states_indexed(steps)[0]


def diff(a, b):
    return sum(1 for k in set(a) | set(b) if a.get(k) != b.get(k))


def main():
    out_dir = sys.argv[1] if len(sys.argv) > 1 else os.path.join("animations", "cube")
    os.makedirs(out_dir, exist_ok=True)
    tmp = tempfile.mkdtemp(prefix="cube_frames_")

    states = revolution_states()
    K = len(states)
    maps, j = [states[0]], 0
    for i in range(1, N_FRAMES):
        j = max(int(i * K / N_FRAMES), j + 1)
        while j < K - 1 and diff(states[j], maps[-1]) == 0:   # a circle flipped back: skip ahead
            j += 1
        maps.append(states[j])

    frames = []
    for i, m in enumerate(maps):
        img = render(m)
        img.save(os.path.join(tmp, f"frame_{i:03d}.png"))
        frames.append(img)

    pal = [f.convert("P", palette=Image.ADAPTIVE, colors=32) for f in frames]
    pal[0].save(os.path.join(out_dir, "cube.gif"), save_all=True, append_images=pal[1:],
                duration=1000 // FPS, loop=0, optimize=True)

    if shutil.which("ffmpeg"):
        subprocess.run(["ffmpeg", "-y", "-loglevel", "error", "-framerate", str(FPS),
                        "-i", os.path.join(tmp, "frame_%03d.png"),
                        "-vf", "scale=trunc(iw/2)*2:trunc(ih/2)*2", "-c:v", "libx264",
                        "-pix_fmt", "yuv420p", os.path.join(out_dir, "cube.mp4")], check=False)

    # Contact sheet: 10 frames, one per second (frame 0 follows frame 199 in the loop)
    idx = list(range(0, N_FRAMES, 20))
    tw, th = WIDTH // 3, HEIGHT // 3
    sheet = Image.new("RGB", (tw * 5, th * 2), WHITE)
    for k, i in enumerate(idx):
        sheet.paste(frames[i].resize((tw, th), Image.LANCZOS), ((k % 5) * tw, (k // 5) * th))
    sheet.save(os.path.join(out_dir, "contact_sheet.png"))

    shutil.rmtree(tmp, ignore_errors=True)
    steps = [diff(maps[i], maps[(i + 1) % N_FRAMES]) for i in range(N_FRAMES)]
    print(f"{K} distinct pictures per revolution -> {N_FRAMES} frames; "
          f"circles changing per step: avg {sum(steps)/N_FRAMES:.1f}, min {min(steps)}, "
          f"max {max(steps)}, wrap {steps[-1]}; start pose is frame 0: "
          f"{maps[0] == frame_colors(0.0)}")


if __name__ == "__main__":
    main()
