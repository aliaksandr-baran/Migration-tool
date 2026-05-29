"""
Creates coordinate_mapping_animation.gif showing HTM→PDIX coordinate transform.
640×300 px, 24 frames at 100ms/frame.
Uses only Pillow (PIL).
"""
import os, math
from PIL import Image, ImageDraw, ImageFont

# ── Constants ──────────────────────────────────────────────────────────────────
W, H = 640, 300
FRAMES = 24
MS = 100  # ms per frame

BG       = (15,  23,  42)   # dark navy
PANEL_BG = (24,  37,  65)
RED_DOT  = (239,  68,  68)
BLUE_DOT = (59, 130, 246)
ARROW_C  = (100, 116, 139)
TEXT_C   = (226, 232, 240)
LABEL_C  = (148, 163, 184)
CYAN_C   = (34, 211, 238)
GREEN_C  = (52, 211, 153)

HTM_W, HTM_H = 1280, 1024
PDIX_W, PDIX_H = 1668, 709
R_SCALE = round(min(PDIX_W / HTM_W, PDIX_H / HTM_H), 3)  # ~0.693

SRC_X, SRC_Y = 600, 512
DST_X = round(SRC_X * R_SCALE)
DST_Y = round(SRC_Y * R_SCALE)

# Panel layout
LEFT_X1, LEFT_X2 = 30, 295
RIGHT_X1, RIGHT_X2 = 345, 610
PY1, PY2 = 40, 260

# Try to load a font; fall back to PIL default
def get_font(size):
    for name in ["calibri.ttf", "arial.ttf", "DejaVuSans.ttf"]:
        for base in [
            "C:/Windows/Fonts/",
            os.path.expanduser("~") + "/.fonts/",
            "/usr/share/fonts/truetype/dejavu/",
        ]:
            path = base + name
            if os.path.exists(path):
                try:
                    return ImageFont.truetype(path, size)
                except Exception:
                    pass
    return ImageFont.load_default()

font_sm  = get_font(10)
font_med = get_font(12)
font_big = get_font(14)
font_lbl = get_font(11)


def draw_panel(d, x1, x2, y1, y2, title, dim_str, accent):
    """Draw a labelled canvas panel."""
    d.rectangle([x1, y1, x2, y2], fill=PANEL_BG, outline=accent, width=2)
    d.text((x1 + 6, y1 + 4), title, font=font_big, fill=accent)
    d.text((x1 + 6, y2 - 18), dim_str, font=font_sm, fill=LABEL_C)


def lerp(a, b, t):
    return a + (b - a) * t


def ease(t):
    return t * t * (3 - 2 * t)


def make_frame(n):
    img = Image.new("RGB", (W, H), BG)
    d   = ImageDraw.Draw(img)

    # ── Left panel (HTM canvas) ────────────────────────────────────────────────
    draw_panel(d, LEFT_X1, LEFT_X2, PY1, PY2,
               "HTM canvas", f"{HTM_W} × {HTM_H} px", CYAN_C)

    # Crosshair marker on left panel: always visible, pulses in frames 0-5
    lx = LEFT_X1 + (LEFT_X2 - LEFT_X1) * SRC_X // HTM_W
    ly = PY1     + (PY2 - PY1)         * SRC_Y // HTM_H
    r = 6 + (3 if n < 6 and (n % 2 == 0) else 0)
    d.rectangle([lx - r, ly - r, lx + r, ly + r], outline=RED_DOT, width=2)
    d.line([lx - r - 5, ly, lx + r + 5, ly], fill=RED_DOT, width=1)
    d.line([lx, ly - r - 5, lx, ly + r + 5], fill=RED_DOT, width=1)
    d.text((lx - 30, ly + r + 4), f"({SRC_X}, {SRC_Y})", font=font_sm, fill=TEXT_C)

    # ── Arrow between panels ───────────────────────────────────────────────────
    t_arrow = ease(max(0, min(1, (n - 6) / 8)))  # frames 6-13: arrow grows
    ax1 = LEFT_X2 + 8
    ax2 = int(lerp(ax1, RIGHT_X1 - 8, t_arrow))
    ay  = (PY1 + PY2) // 2
    if ax2 > ax1:
        d.line([(ax1, ay), (ax2, ay)], fill=ARROW_C, width=2)
        if t_arrow > 0.8:
            # arrowhead
            d.polygon([(ax2, ay), (ax2 - 8, ay - 5), (ax2 - 8, ay + 5)], fill=ARROW_C)

    # Scale label appears at frame 9
    if n >= 9:
        alpha = min(1.0, (n - 9) / 5)
        mid_x = (ax1 + RIGHT_X1 - 8) // 2 - 20
        scale_txt = f"× r = {R_SCALE}"
        d.text((mid_x, ay - 18), scale_txt, font=font_med, fill=CYAN_C)

    # ── Right panel (PDIX canvas) ──────────────────────────────────────────────
    draw_panel(d, RIGHT_X1, RIGHT_X2, PY1, PY2,
               "PDIX canvas", f"{PDIX_W} × {PDIX_H} px", GREEN_C)

    # Crosshair marker on right panel, fades in from frame 15
    t_dot = ease(max(0, min(1, (n - 14) / 9)))
    if t_dot > 0:
        rx = RIGHT_X1 + (RIGHT_X2 - RIGHT_X1) * DST_X // PDIX_W
        ry = PY1      + (PY2 - PY1)            * DST_Y // PDIX_H
        r2 = max(1, int(round(6 * t_dot)))
        d.rectangle([rx - r2, ry - r2, rx + r2, ry + r2], outline=BLUE_DOT, width=2)
        d.line([rx - r2 - 5, ry, rx + r2 + 5, ry], fill=BLUE_DOT, width=1)
        d.line([rx, ry - r2 - 5, rx, ry + r2 + 5], fill=BLUE_DOT, width=1)
        if n >= 17:
            d.text((rx - 35, ry + r2 + 4), f"({DST_X}, {DST_Y})", font=font_sm, fill=TEXT_C)

    # ── Bottom formula ─────────────────────────────────────────────────────────
    if n >= 12:
        t_form = min(1.0, (n - 12) / 6)
        formula = "X_piv = PIV_LEFT + (offset + left) × r"
        d.text((20, H - 30), formula, font=font_lbl, fill=(int(180 * t_form),) * 3)

    return img


# ── Build GIF ─────────────────────────────────────────────────────────────────
here = os.path.dirname(os.path.abspath(__file__))
out_path = os.path.normpath(os.path.join(here, "..", "coordinate_mapping_animation.gif"))

frames = [make_frame(i) for i in range(FRAMES)]
frames[0].save(
    out_path,
    save_all=True,
    append_images=frames[1:],
    loop=0,
    duration=MS,
    optimize=False,
)
print(f"Saved: {out_path}")
print(f"  {FRAMES} frames @ {MS}ms  |  {W}×{H} px  |  r = {R_SCALE}")
