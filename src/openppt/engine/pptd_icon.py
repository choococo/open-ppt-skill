"""
Font Awesome 7.x Free 离线矢量图标引擎。
从 scripts/assets/fa_icons.json.gz 加载 SVG Path 与 viewBox，
直接以原生 OOXML a:custGeom 矢量形状写入 PPTX（无损缩放、可在 PowerPoint 中改色）。

图标路径数据来源于 Font Awesome Free (CC BY 4.0, https://fontawesome.com/license/free)。
"""

import gzip
import json
import os
from functools import lru_cache

ASSET_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets", "fa_icons.json.gz")


@lru_cache(maxsize=1)
def _load_icon_db():
    if not os.path.isfile(ASSET_PATH):
        return {}, {}
    with gzip.open(ASSET_PATH, "rb") as fh:
        data = json.loads(fh.read().decode("utf-8"))
    return data.get("icons") or {}, data.get("aliases") or {}


def resolve_icon(icon_name):
    """解析 'fas:lightbulb' / 'far:heart' / 'fab:github' -> (width, height, svg_path) 或 None。"""
    if not icon_name or not isinstance(icon_name, str):
        return None
    raw = icon_name.strip().lower()
    icons, aliases = _load_icon_db()
    if raw in icons:
        return tuple(icons[raw])
    if raw in aliases and aliases[raw] in icons:
        return tuple(icons[aliases[raw]])

    # 容错：未带前缀时依次尝试 fas / far / fab；带前缀未找到时跨样式回退
    if ":" in raw:
        _, name = raw.split(":", 1)
    else:
        name = raw
    for prefix in ("fas", "far", "fab"):
        cand = f"{prefix}:{name}"
        if cand in icons:
            return tuple(icons[cand])
        if cand in aliases and aliases[cand] in icons:
            return tuple(icons[aliases[cand]])
    return None


def add_icon(slide, el, theme, ctx, add_shape_fn):
    """将 PPTD Icon 元素渲染为保持纵横比的原生矢量 Shape。"""
    icon_name = el.get("iconName")
    resolved = resolve_icon(icon_name)
    if resolved is None:
        ctx.warn(f"icon {icon_name!r} not found in offline Font Awesome 7.x index; using fallback circle")
        if ctx.strict_elements:
            raise ValueError(f"unknown iconName {icon_name!r}")
        proxy = dict(el)
        proxy["shapeName"] = "ellipse"
        if not proxy.get("fill"):
            proxy["fill"] = {"type": "solid", "color": "#000000"}
        return add_shape_fn(slide, proxy, theme, ctx)

    vw, vh, path_d = resolved
    x, y, w, h = [float(v) for v in el["bounds"]]
    ar_icon = float(vw) / float(max(1, vh))
    ar_box = float(w) / float(max(1e-6, h))
    if ar_icon > ar_box:
        nw, nh = w, w / ar_icon
    else:
        nh, nw = h, h * ar_icon
    nx = x + (w - nw) / 2.0
    ny = y + (h - nh) / 2.0

    proxy = dict(el)
    proxy["bounds"] = [nx, ny, nw, nh]
    proxy["shapeName"] = "custom"
    proxy["viewBox"] = [vw, vh]
    proxy["path"] = path_d
    if not proxy.get("fill"):
        proxy["fill"] = {"type": "solid", "color": el.get("color") or "#000000"}
    return add_shape_fn(slide, proxy, theme, ctx)
