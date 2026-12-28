"""Shared placement of raster images for PPTX export and contrast checks."""


def compute_image_src_rect(img_w, img_h, box_w, box_h, fit_mode="cover", crop=None):
    """计算 OOXML a:srcRect 的 (l, t, r, b) 比例（0..1，可为负值）。"""
    crop = crop or {}
    cl = float(crop.get("left", 0) or 0)
    cr = float(crop.get("right", 0) or 0)
    ct = float(crop.get("top", 0) or 0)
    cb = float(crop.get("bottom", 0) or 0)

    eff_w = img_w * max(1e-6, 1.0 - cl - cr)
    eff_h = img_h * max(1e-6, 1.0 - ct - cb)
    ar_img = float(eff_w) / float(eff_h)
    ar_box = float(box_w) / float(max(1e-6, box_h))

    if fit_mode == "cover":
        if ar_img > ar_box:
            extra = (1.0 - ar_box / ar_img) / 2.0 * (1.0 - cl - cr)
            cl += extra
            cr += extra
        elif ar_img < ar_box:
            extra = (1.0 - ar_img / ar_box) / 2.0 * (1.0 - ct - cb)
            ct += extra
            cb += extra
    return cl, ct, cr, cb


def image_placement(size, bounds, fit, crop):
    """Return the drawn frame and source crop after applying the requested fit."""
    iw, ih = size
    x, y, w, h = bounds
    mode = fit if fit in ("contain", "fill") else "cover"
    left, top, right, bottom = compute_image_src_rect(iw, ih, w, h, mode, crop)
    if mode == "contain":
        ratio = iw * max(1e-6, 1 - left - right) / (ih * max(1e-6, 1 - top - bottom))
        if ratio > w / max(1e-6, h):
            nw, nh = w, w / ratio
        else:
            nh, nw = h, h * ratio
        bounds = (x + (w - nw) / 2, y + (h - nh) / 2, nw, nh)
    return bounds, (left, top, right, bottom)
