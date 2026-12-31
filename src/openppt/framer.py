"""Pure-Python CleanShot-style screenshot framing (zero external API, 100% lossless text)."""

from __future__ import annotations

from pathlib import Path
import random
from PIL import Image, ImageDraw, ImageFilter

RATIO_CANVAS: dict[str, tuple[int, int]] = {
    "21:9": (1680, 720),
    "16:10": (1600, 1000),
    "16:9": (1600, 900),
    "4:3": (1440, 1080),
    "1:1": (1200, 1200),
}

PADDING_RATIO: dict[str, float] = {
    "compact": 0.055,
    "standard": 0.085,
    "spacious": 0.125,
}

STYLE_PRESETS: dict[str, dict[str, str]] = {
    "swiss-grid": {"bg": "#FAFAF8", "dot": "#D4D4D2", "border": "#D4D4D2", "default_shadow": "0"},
    "swiss-ikb": {"bg": "#FAFAF8", "dot": "#CBD5F0", "border": "#C7D2EE", "default_shadow": "0"},
    "editorial-paper": {"bg": "#F1EFEA", "dot": "", "border": "#CFC9BD", "default_shadow": "1"},
    "dark-subtle": {"bg": "#111827", "dot": "#1F2937", "border": "#334155", "default_shadow": "1"},
    "solid": {"bg": "#F8FAFC", "dot": "", "border": "#CBD5E1", "default_shadow": "1"},
}


def frame_screenshot(
    src: str | Path,
    output: str | Path,
    *,
    ratio: str = "16:10",
    style: str = "swiss-grid",
    padding: str = "standard",
    alignment: str = "center",
    bg_color: str | None = None,
    shadow: bool | None = None,
) -> Path:
    """Place a raw screenshot losslessly onto a style-aware, ratio-locked presentation canvas."""
    src_path = Path(src).expanduser().resolve()
    out_path = Path(output).expanduser().resolve()
    cw, ch = RATIO_CANVAS.get(ratio, RATIO_CANVAS["16:10"])
    pad_frac = PADDING_RATIO.get(padding, PADDING_RATIO["standard"])
    preset = STYLE_PRESETS.get(style, STYLE_PRESETS["swiss-grid"])
    canvas_bg = bg_color or preset["bg"]
    use_shadow = (preset.get("default_shadow") == "1") if shadow is None else bool(shadow)

    canvas = Image.new("RGBA", (cw, ch), canvas_bg)
    draw = ImageDraw.Draw(canvas)

    # Style-aware texture: quiet dot-matrix for Swiss, subtle procedural paper grain for Editorial
    if preset.get("dot") and style in ("swiss-grid", "swiss-ikb", "dark-subtle"):
        step = 36
        dc = preset["dot"]
        for gx in range(step, cw, step):
            for gy in range(step, ch, step):
                draw.ellipse([gx - 1, gy - 1, gx + 1, gy + 1], fill=dc)
    elif style == "editorial-paper":
        rng = random.Random(42)
        for _ in range(int(cw * ch * 0.008)):
            gx = rng.randrange(0, cw)
            gy = rng.randrange(0, ch)
            draw.point((gx, gy), fill=(180, 172, 158, 34))

    with Image.open(src_path) as raw:
        fg = raw.convert("RGBA")

    pad_x = int(cw * pad_frac)
    pad_y = int(ch * pad_frac)
    max_w = max(64, cw - 2 * pad_x)
    max_h = max(64, ch - 2 * pad_y)
    scale = min(max_w / max(1, fg.width), max_h / max(1, fg.height))
    nw = max(1, int(round(fg.width * scale)))
    nh = max(1, int(round(fg.height * scale)))
    resized = fg.resize((nw, nh), Image.Resampling.LANCZOS)

    if alignment == "top-left":
        px, py = pad_x, pad_y
    elif alignment == "bottom-right":
        px, py = cw - nw - pad_x, ch - nh - pad_y
    else:
        px, py = (cw - nw) // 2, (ch - nh) // 2

    if use_shadow:
        sh_layer = Image.new("RGBA", (cw, ch), (0, 0, 0, 0))
        sh_draw = ImageDraw.Draw(sh_layer)
        sh_alpha = 46 if style != "dark-subtle" else 88
        sh_draw.rounded_rectangle([px + 3, py + 10, px + nw + 3, py + nh + 10], radius=6, fill=(15, 23, 42, sh_alpha))
        sh_layer = sh_layer.filter(ImageFilter.GaussianBlur(radius=14))
        canvas = Image.alpha_composite(canvas, sh_layer)

    canvas.alpha_composite(resized, (px, py))
    border_col = preset.get("border") or "#CBD5E1"
    draw2 = ImageDraw.Draw(canvas)
    draw2.rectangle([px, py, px + nw - 1, py + nh - 1], outline=border_col, width=1)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    canvas.convert("RGB").save(out_path, format="PNG")
    return out_path
