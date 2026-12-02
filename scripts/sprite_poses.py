#!/usr/bin/env python3
"""
Pose library + choreography for the red sprite (continuous skeleton, sprite pixels).

Sprite coordinates (same as make_jumping_jack.py): x 0..540 (centre 270), y 0..908 (feet on
the ground at y = 908).  Shoulders (135, 282) / (405, 282), hips (189, 595) / (351, 595).
Arms and legs are two-bone limbs driven by hand / foot TARGETS (inverse kinematics); the elbow
or knee bends "out", "in", "up" or "down".  Head + torso come from the original design
(jj.BODY circles) and can lean, sway, squat / jump (dx, dy, lean) and pop the hips.

Poses are inspired by the user-supplied dance-pose sheet (stick figures): goalpost arms with
bent knees, airplane arms + crossed legs, arms-up V, knee lifts, a kick, a tucked jump, and
the original jumping jack and Travolta point.

Choreography: 16 beats (24 s at 40 bpm), one pose HIT exactly on each beat with a short hold,
smooth transitions in between, a small bounce on every eighth note, and the whole figure
gliding left / right and up / down between per-beat stage positions (TRAVEL).
"""
import math

import make_jumping_jack as jj

CX = 270.0
G = 908.0                       # ground
SH = {"L": (135.0, 282.0), "R": (405.0, 282.0)}
HIP = {"L": (189.0, 595.0), "R": (351.0, 595.0)}
ARM = (140.0, 150.0)            # upper arm, forearm
LEG = (160.0, 160.0)            # thigh, shin
HIP_ROWS = range(13, 19)
HIP_Y = 595.0
BODY_CELLS = sorted(jj.BODY)


def pose(HL, HR, FL, FR, bl="out", br="out", kl="out", kr="out", dx=0.0, dy=0.0, lean=0.0, hip=0.0):
    return dict(HL=HL, HR=HR, FL=FL, FR=FR, bl=bl, br=br, kl=kl, kr=kr, dx=dx, dy=dy, lean=lean, hip=hip)


def mirror(p):
    m = lambda pt: (2 * CX - pt[0], pt[1])
    return pose(m(p["HR"]), m(p["HL"]), m(p["FR"]), m(p["FL"]), p["br"], p["bl"], p["kr"], p["kl"],
                -p["dx"], p["dy"], -p["lean"], -p["hip"])


POSES = {
    # arms hanging, feet together-ish (the "closed" jack)
    "stand": pose((100, 555), (440, 555), (189, G), (351, G)),
    # jumping jack, open: arms up and out, feet wide, a little hop
    "jack": pose((45, 15), (495, 15), (85, G - 30), (455, G - 30), dy=-20),
    # goalpost arms (elbows out, hands up), knees bent: the squat
    "goalpost": pose((120, 20), (420, 20), (95, G), (445, G), dy=34),
    # airplane: one arm up-left, the other down-right, legs crossed
    "airplane": pose((-70, 135), (610, 440), (318, G), (222, G), dx=0, lean=-10),
    # arms in a V straight up, legs crossed
    "crossup": pose((70, -10), (470, -10), (318, G), (222, G)),
    # right knee up, left hand to the head, right arm out
    "kneeR": pose((115, 120), (505, 420), (189, G), (400, 760), kr="out", dy=-6),
    # kick: right shin kicks out and up, left arm out, right arm across the chest
    "kick": pose((10, 330), (310, 360), (189, G), (535, 735), br="down", kr="down", lean=-18),
    # hooray jump: hands up, feet tucked
    "hooray": pose((150, 70), (390, 70), (150, G - 75), (390, G - 75), dy=-38),
    # Travolta point: left arm up on a diagonal, right hand on the hip, hips popped
    "point": pose((12, 40), (392, 560), (92, G), (405, G), hip=26),
}
# finale: crouch under the cube, then jump with both arms overhead to strike it
POSES["load"] = pose((150, 610), (390, 610), (105, G), (435, G), dy=62)
POSES["strike"] = pose((228, -50), (312, -50), (212, G - 170), (328, G - 150), br="out", bl="out", dy=-110)
POSES["kneeL"] = mirror(POSES["kneeR"])
POSES["airplane2"] = mirror(POSES["airplane"])
POSES["pointR"] = mirror(POSES["point"])

PHRASE16 = ["jack", "stand", "jack", "stand",
            "point", "pointR", "point", "pointR",
            "kneeR", "kneeL", "airplane", "airplane2",
            "goalpost", "crossup", "kick", "hooray"]
# 32 beats = 48 s: the 16-beat phrase, 10 more beats, then the finale (beat 26 arms-up V, 27 crouch,
# 28 STRIKE = the jump that hits the cube, 29 landing / hooray) and two celebration beats.
PHRASE = PHRASE16 + PHRASE16[:10] + ["crossup", "load", "strike", "hooray", "jack", "stand"]
STRIKE_BEAT = 28

# Where the sprite stands on each beat of the phrase: (tx, ty) in sprite px; +x = viewer-right,
# +y = down.  The sprite glides between these with the same easing as the poses.  16 entries,
# periodic (beat 16 = beat 0).
TRAVEL16 = [(0, 0), (0, 0), (0, 0), (0, 0),               # jacks: centre stage
            (-130, 0), (130, 0), (-130, 0), (130, 0),     # points: swing left / right
            (190, -25), (70, -30), (-60, -50), (-180, -20),   # knee lifts, airplane: drift right -> up -> left
            (-100, 0), (0, 0), (120, 0), (60, -40)]     # squat down, crossed V, kick, hooray jump
TRAVEL = TRAVEL16 + TRAVEL16[:10] + [(50, 0), (0, 0), (0, -10), (0, 0), (0, 0), (0, 0)]
BEAT_HOLD = 0.10                # fraction of a beat held at each end of a transition
BOUNCE = 11.0                   # sprite px, dip on every eighth note


def smooth(t):
    t = max(0.0, min(1.0, t))
    return t * t * (3 - 2 * t)


def lerp(a, b, t):
    return a + (b - a) * t


def lerp2(p, q, t):
    return (lerp(p[0], q[0], t), lerp(p[1], q[1], t))


def ik(S, T, l1, l2, bend):
    """Two-bone IK: returns (mid joint, end point) for shoulder/hip S and target T."""
    dx, dy = T[0] - S[0], T[1] - S[1]
    d = max(math.hypot(dx, dy), 1e-6)
    dc = min(max(d, abs(l1 - l2) + 1e-3), l1 + l2 - 1e-3)
    ux, uy = dx / d, dy / d
    a = (dc * dc + l1 * l1 - l2 * l2) / (2 * dc)
    h = math.sqrt(max(l1 * l1 - a * a, 0.0))
    px, py = S[0] + ux * a, S[1] + uy * a
    cands = [(px - uy * h, py + ux * h), (px + uy * h, py - ux * h)]
    side = 1.0 if S[0] > CX else -1.0
    key = {"down": lambda e: e[1], "up": lambda e: -e[1],
           "out": lambda e: (e[0] - CX) * side, "in": lambda e: -(e[0] - CX) * side}[bend]
    mid = max(cands, key=key)
    return mid, (S[0] + ux * dc, S[1] + uy * dc)


def blend(pa, pb, u):
    out = {}
    for k in ("HL", "HR", "FL", "FR"):
        out[k] = lerp2(pa[k], pb[k], u)
    for k in ("dx", "dy", "lean", "hip"):
        out[k] = lerp(pa[k], pb[k], u)
    out["A"], out["B"], out["u"] = pa, pb, u
    return out


def pose_at(t, beat, phrase=PHRASE):
    """Blended pose parameters at time t (s)."""
    x = t / beat
    k = int(math.floor(x + 1e-9))
    frac = x - math.floor(x + 1e-9)
    u = smooth((frac - BEAT_HOLD) / (1 - 2 * BEAT_HOLD))
    pa, pb = POSES[phrase[k % len(phrase)]], POSES[phrase[(k + 1) % len(phrase)]]
    p = blend(pa, pb, u)
    ta, tb = TRAVEL[k % len(TRAVEL)], TRAVEL[(k + 1) % len(TRAVEL)]
    tx, ty = lerp2(ta, tb, u)
    for key in ("HL", "HR", "FL", "FR"):                  # the whole figure travels
        p[key] = (p[key][0] + tx, p[key][1] + ty)
    p["dx"] += tx
    xm = x % len(phrase)
    damp = 1 - smooth((xm - (STRIKE_BEAT - 2.0)) / 1.0) + smooth((xm - (STRIKE_BEAT + 1.0)) / 0.5)   # no bounce while crouching / striking
    p["dy"] += ty + damp * BOUNCE * (0.5 + 0.5 * math.cos(4 * math.pi * x))
    return p


def shapes(p, r_body, r_detail=None):
    """(bones, discs) in sprite px for blended pose p."""
    dx, dy, lean, hip = p["dx"], p["dy"], p["lean"], p["hip"]

    def lean_w(y):
        return max(0.0, min(1.0, (HIP_Y - y) / (HIP_Y - 60.0)))

    discs = []
    for c, s in BODY_CELLS:
        x, y = jj.cell_xy(c, s)
        x += dx + lean * lean_w(y)
        y += dy
        if s in HIP_ROWS:
            x += hip
            y += 0.58 * hip
        discs.append((x, y, r_body))

    bones = []
    for side, hk, fk in (("L", "HL", "FL"), ("R", "HR", "FR")):
        sx, sy = SH[side]
        S = (sx + dx + lean * lean_w(sy), sy + dy)
        Hp = (HIP[side][0] + dx + hip, HIP[side][1] + dy + 0.58 * hip)
        bend_a, bend_b = p["A"]["b" + side.lower()], p["B"]["b" + side.lower()]
        kend_a, kend_b = p["A"]["k" + side.lower()], p["B"]["k" + side.lower()]
        # elbow / knee solved for both ends' bend styles, blended -> continuous
        ea, hand = ik(S, p[hk], *ARM, bend_a)
        eb, _ = ik(S, p[hk], *ARM, bend_b)
        elbow = lerp2(ea, eb, p["u"])
        ka, foot = ik(Hp, p[fk], *LEG, kend_a)
        kb, _ = ik(Hp, p[fk], *LEG, kend_b)
        knee = lerp2(ka, kb, p["u"])
        bones += [(S, elbow), (elbow, hand), (Hp, knee), (knee, foot)]
    return bones, discs
