"""
PPTD / .page 声明式幻灯片 DSL -> 原生可编辑 PPTX 确定性转换器

坐标映射：1 px = 1 pt = 12700 EMU
- 960x540 px -> 960pt x 540pt (13.333in x 7.5in)
- 720x405 px -> 720pt x 405pt (10.000in x 5.625in)

支持特性：
- 页面背景：solid（支持主题变量/透明色）、gradient（线性/径向）、image（fill/cover/contain + crop）
- 颜色系统：#RGB / #RRGGBB / #RRGGBBAA（OOXML a:alpha）/ rgb() / rgba() / $themeToken
- 元素类型：text、shape（含全部 OOXML 预设几何 + adjustments + custom SVG path）、
  line（支持 viewBox 缩放、箭头、虚线、折线/贝塞尔曲线）、image（本地/远程 URL、crop、fit、cropShape 裁剪）、
  table（通用样式继承链、内联 style、rowSpan/colSpan、四边独立 BorderSpec、三线表兼容）、
  chart（基础柱/折/面/饼原生图表）、icon（降级/本地 SVG 支持）
- 富文本 HTML：<p>、<ul>/<ol>/<li>、<span>（color/font-size/font-weight/font-style/font-family/
  background-color/text-decoration）、<strong>/<b>、<em>/<i>、<u>、<s>、<sup>、<sub>、<a>、<br/> 与 LaTeX 公式
- 幻灯片切换动画：支持标准 CT_Slide 顺序的 fade 淡入淡出过渡
- 并发安全与跨平台：每次转换使用独立临时目录；自动探测 Windows/macOS/Linux 字体
"""

import argparse
import base64
import contextlib
import copy
import hashlib
import html
import math
import os
import re
import shutil
import subprocess
import sys
import tempfile
import urllib.request
from pathlib import Path

import yaml
from lxml import etree
from pptx import Presentation
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.util import Emu, Pt

_SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if _SCRIPT_DIR not in sys.path:
    sys.path.insert(0, _SCRIPT_DIR)

import pptd_chart  # noqa: E402
import pptd_icon  # noqa: E402

PX = 12700  # EMU per px (=pt)

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


# ---------------------------------------------------------------- XML / 基础工具


def E(v):
    return Emu(int(round(float(v) * PX)))


def OxmlElement(tag, ns=None):
    if ns is None:
        prefix = tag.split(":")[0] if ":" in tag else "a"
        ns = nsdecls(prefix)
    return parse_xml(f"<{tag} {ns}/>")


RPR_ORDER = [
    "a:ln",
    "a:noFill",
    "a:solidFill",
    "a:gradFill",
    "a:blipFill",
    "a:pattFill",
    "a:grpFill",
    "a:effectLst",
    "a:effectDag",
    "a:highlight",
    "a:uLnTx",
    "a:uLn",
    "a:uFillTx",
    "a:uFill",
    "a:latin",
    "a:ea",
    "a:cs",
    "a:sym",
    "a:hlinkClick",
    "a:hlinkMouseOver",
    "a:rtl",
    "a:extLst",
]

SPPR_ORDER = [
    "a:xfrm",
    "a:custGeom",
    "a:prstGeom",
    "a:noFill",
    "a:solidFill",
    "a:gradFill",
    "a:blipFill",
    "a:pattFill",
    "a:grpFill",
    "a:ln",
    "a:effectLst",
    "a:effectDag",
    "a:scene3d",
    "a:sp3d",
    "a:extLst",
]

TCPR_ORDER = [
    "a:lnL",
    "a:lnR",
    "a:lnT",
    "a:lnB",
    "a:lnTlToBr",
    "a:lnBlToTr",
    "a:cell3D",
    "a:noFill",
    "a:solidFill",
    "a:gradFill",
    "a:blipFill",
    "a:pattFill",
    "a:grpFill",
    "a:headers",
    "a:extLst",
]

LN_ORDER = [
    "a:noFill",
    "a:solidFill",
    "a:gradFill",
    "a:pattFill",
    "a:prstDash",
    "a:custDash",
    "a:round",
    "a:bevel",
    "a:miter",
    "a:headEnd",
    "a:tailEnd",
    "a:extLst",
]

FILL_TAGS = ("a:noFill", "a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill", "a:grpFill")


def _insert_ordered(parent, el, order):
    tag = etree.QName(el).localname
    ns = etree.QName(el).namespace
    prefix = "p:" if ns == P_NS else "a:"
    tagname = prefix + tag
    idx = order.index(tagname) if tagname in order else len(order)
    for child in parent:
        c_ns = etree.QName(child).namespace
        c_prefix = "p:" if c_ns == P_NS else "a:"
        cname = c_prefix + etree.QName(child).localname
        cidx = order.index(cname) if cname in order else len(order)
        if cidx > idx:
            child.addprevious(el)
            return
    parent.append(el)


def _remove_tags(parent, tags):
    for t in tags:
        for old in parent.findall(qn(t)):
            parent.remove(old)


def set_run_font(run, latin=None, ea=None, cs=None):
    rPr = run.font._rPr
    for tagname, val in (("a:latin", latin), ("a:ea", ea), ("a:cs", cs)):
        if not val:
            continue
        old = rPr.find(qn(tagname))
        if old is not None:
            rPr.remove(old)
        el = OxmlElement(tagname)
        el.set("typeface", str(val))
        _insert_ordered(rPr, el, RPR_ORDER)


def set_run_spacing(run, px_val):
    rPr = run.font._rPr
    rPr.set("spc", str(int(round(float(px_val) * 100))))


def set_run_baseline(run, permille):
    rPr = run.font._rPr
    rPr.set("baseline", str(int(permille)))


def set_run_strike(run, strike=True):
    rPr = run.font._rPr
    if strike:
        rPr.set("strike", "sngStrike")
    elif "strike" in rPr.attrib:
        del rPr.attrib["strike"]


def no_line(shape):
    shape.line.fill.background()


# ---------------------------------------------------------------- 颜色与透明通道


def parse_color(val, theme=None, opacity=1.0):
    """解析颜色为 (hex6_upper, alpha_0_to_1)。无法解析时返回 (None, 1.0)。"""
    if val is None:
        return None, 1.0
    if isinstance(val, str):
        s = val.strip()
        if not s or s.lower() in ("none", "transparent"):
            return ("000000", 0.0) if s.lower() == "transparent" else (None, 1.0)
        if s.startswith("$") and theme is not None:
            resolved = theme.color(s, required=False)
            if resolved is None:
                return None, 1.0
            return parse_color(resolved, theme=None, opacity=opacity)
        m_rgba = re.fullmatch(
            r"rgba?\(\s*([\d.]+)\s*,\s*([\d.]+)\s*,\s*([\d.]+)(?:\s*,\s*([\d.]+))?\s*\)",
            s,
            re.I,
        )
        if m_rgba:
            r = max(0, min(255, int(round(float(m_rgba.group(1))))))
            g = max(0, min(255, int(round(float(m_rgba.group(2))))))
            b = max(0, min(255, int(round(float(m_rgba.group(3))))))
            a = float(m_rgba.group(4)) if m_rgba.group(4) is not None else 1.0
            a = max(0.0, min(1.0, a * float(opacity)))
            return f"{r:02X}{g:02X}{b:02X}", a
        h = s.lstrip("#")
        if len(h) == 3 and re.fullmatch(r"[0-9A-Fa-f]{3}", h) or len(h) == 4 and re.fullmatch(r"[0-9A-Fa-f]{4}", h):
            h = "".join(ch * 2 for ch in h)
        if len(h) == 6 and re.fullmatch(r"[0-9A-Fa-f]{6}", h):
            return h.upper(), max(0.0, min(1.0, float(opacity)))
        if len(h) == 8 and re.fullmatch(r"[0-9A-Fa-f]{8}", h):
            rgb = h[:6].upper()
            aa = int(h[6:8], 16) / 255.0
            return rgb, max(0.0, min(1.0, aa * float(opacity)))
    return None, 1.0


def make_srgb_clr(rgb_hex6, alpha=1.0):
    clr = OxmlElement("a:srgbClr")
    clr.set("val", rgb_hex6.lstrip("#").upper()[:6])
    if alpha is not None and alpha < 0.9999:
        al = OxmlElement("a:alpha")
        al.set("val", str(max(0, min(100000, int(round(alpha * 100000))))))
        clr.append(al)
    return clr


def set_solid_fill_xml(parent, color_val, theme, order, opacity=1.0):
    rgb, alpha = parse_color(color_val, theme, opacity=opacity)
    _remove_tags(parent, FILL_TAGS)
    if rgb is None:
        _insert_ordered(parent, OxmlElement("a:noFill"), order)
        return
    sf = OxmlElement("a:solidFill")
    sf.append(make_srgb_clr(rgb, alpha))
    _insert_ordered(parent, sf, order)


def set_run_color(run, color_val, theme, opacity=1.0):
    rgb, alpha = parse_color(color_val, theme, opacity=opacity)
    if rgb is None:
        return
    rPr = run.font._rPr
    _remove_tags(rPr, FILL_TAGS)
    sf = OxmlElement("a:solidFill")
    sf.append(make_srgb_clr(rgb, alpha))
    _insert_ordered(rPr, sf, RPR_ORDER)


def set_run_highlight(run, color_val, theme):
    rgb, alpha = parse_color(color_val, theme)
    if rgb is None:
        return
    rPr = run.font._rPr
    _remove_tags(rPr, ("a:highlight",))
    hl = OxmlElement("a:highlight")
    hl.append(make_srgb_clr(rgb, alpha))
    _insert_ordered(rPr, hl, RPR_ORDER)


def set_gradient_fill_xml(parent, fill_cfg, theme, order, opacity=1.0):
    stops = fill_cfg.get("stops") or []
    if len(stops) < 2:
        _remove_tags(parent, FILL_TAGS)
        _insert_ordered(parent, OxmlElement("a:noFill"), order)
        return
    _remove_tags(parent, FILL_TAGS)
    gf = OxmlElement("a:gradFill")
    gf.set("rotWithShape", "1")
    gsLst = OxmlElement("a:gsLst")
    for st in stops:
        pos = max(0.0, min(1.0, float(st.get("position", 0))))
        rgb, alpha = parse_color(st.get("color"), theme, opacity=opacity)
        if rgb is None:
            rgb, alpha = "000000", 0.0
        gs = OxmlElement("a:gs")
        gs.set("pos", str(int(round(pos * 100000))))
        gs.append(make_srgb_clr(rgb, alpha))
        gsLst.append(gs)
    gf.append(gsLst)
    gtype = (fill_cfg.get("gradientType") or "linear").lower()
    if gtype == "radial":
        path_el = OxmlElement("a:path")
        path_el.set("path", "circle")
        ft = OxmlElement("a:fillToRect")
        ft.set("l", "50000")
        ft.set("t", "50000")
        ft.set("r", "50000")
        ft.set("b", "50000")
        path_el.append(ft)
        gf.append(path_el)
    else:
        ang = float(fill_cfg.get("angle", 0)) % 360.0
        lin = OxmlElement("a:lin")
        lin.set("ang", str(int(round(ang * 60000))))
        lin.set("scaled", "1")
        gf.append(lin)
    _insert_ordered(parent, gf, order)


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


def make_blip_fill_xml(slide, img_path, box_w, box_h, fit_mode="cover", crop=None, opacity=1.0):
    from PIL import Image

    with Image.open(img_path) as im:
        iw, ih = im.size
    _, rId = slide.part.get_or_add_image_part(img_path)
    bf = parse_xml("<a:blipFill {} {}/>".format(nsdecls("a"), nsdecls("r")))
    blip = parse_xml("<a:blip {} {}/>".format(nsdecls("a"), nsdecls("r")))
    blip.set(qn("r:embed"), rId)
    if opacity is not None and float(opacity) < 0.9999:
        am = OxmlElement("a:alphaModFix")
        am.set("amt", str(max(0, min(100000, int(round(float(opacity) * 100000))))))
        blip.append(am)
    bf.append(blip)

    cl, ct, cr, cb = compute_image_src_rect(iw, ih, box_w, box_h, fit_mode=fit_mode, crop=crop)
    if any(abs(v) > 1e-6 for v in (cl, ct, cr, cb)):
        sr = OxmlElement("a:srcRect")
        for attr, val in (("l", cl), ("t", ct), ("r", cr), ("b", cb)):
            if abs(val) > 1e-6:
                sr.set(attr, str(int(round(val * 100000))))
        bf.append(sr)

    stretch = OxmlElement("a:stretch")
    stretch.append(OxmlElement("a:fillRect"))
    bf.append(stretch)
    return bf


def apply_fill_xml(parent, fill_cfg, theme, order, slide=None, ctx=None, box_size=(100, 100), opacity=1.0):
    if not fill_cfg:
        _remove_tags(parent, FILL_TAGS)
        _insert_ordered(parent, OxmlElement("a:noFill"), order)
        return
    ftype = (fill_cfg.get("type") or ("solid" if "color" in fill_cfg else "")).lower()
    eff_op = float(fill_cfg.get("opacity", 1.0)) * float(opacity)
    if ftype == "solid":
        set_solid_fill_xml(parent, fill_cfg.get("color"), theme, order, opacity=eff_op)
    elif ftype == "gradient":
        set_gradient_fill_xml(parent, fill_cfg, theme, order, opacity=eff_op)
    elif ftype == "image" and slide is not None and ctx is not None:
        img_path = ctx.resolve_media(fill_cfg.get("src"))
        if img_path:
            _remove_tags(parent, FILL_TAGS)
            fit_mode = (fill_cfg.get("fit") or {}).get("mode", "cover")
            img_op = float(fill_cfg.get("opacity", 1.0)) * float(opacity)
            bf = make_blip_fill_xml(
                slide,
                img_path,
                box_size[0],
                box_size[1],
                fit_mode=fit_mode,
                crop=fill_cfg.get("crop"),
                opacity=img_op,
            )
            _insert_ordered(parent, bf, order)
        else:
            _remove_tags(parent, FILL_TAGS)
            _insert_ordered(parent, OxmlElement("a:noFill"), order)
    else:
        _remove_tags(parent, FILL_TAGS)
        _insert_ordered(parent, OxmlElement("a:noFill"), order)


def apply_border_xml(ln, border, theme, opacity=1.0):
    """在 <a:ln> 元素上应用 PPTD Border {style, width, color}。"""
    if not border:
        _remove_tags(ln, FILL_TAGS)
        _insert_ordered(ln, OxmlElement("a:noFill"), LN_ORDER)
        return
    width_pt = float(border.get("width", 1))
    ln.set("w", str(int(round(width_pt * PX))))
    col = border.get("color", "#000000")
    border_op = float(border.get("opacity", 1.0)) * float(opacity)
    set_solid_fill_xml(ln, col, theme, LN_ORDER, opacity=border_op)
    style = (border.get("style") or "solid").lower()
    dash_map = {
        "solid": "solid",
        "dash": "dash",
        "dashed": "dash",
        "dot": "sysDot",
        "dotted": "sysDot",
    }
    _remove_tags(ln, ("a:prstDash", "a:custDash"))
    pd = OxmlElement("a:prstDash")
    pd.set("val", dash_map.get(style, "solid"))
    _insert_ordered(ln, pd, LN_ORDER)


def apply_shadow_xml(parent_pr, shadow, theme, opacity=1.0, order=SPPR_ORDER):
    if not shadow:
        return
    blur = max(0.0, float(shadow.get("blur", 4)))
    ox, oy = shadow.get("offset") or [0, 0]
    ox, oy = float(ox), float(oy)
    dist = math.hypot(ox, oy)
    deg = math.degrees(math.atan2(oy, ox)) % 360.0 if dist > 1e-06 else 0.0
    rgb, alpha = parse_color(shadow.get("color", "#00000040"), theme, opacity=opacity)
    if rgb is None:
        return
    _remove_tags(parent_pr, ("a:effectLst",))
    eff = OxmlElement("a:effectLst")
    shdw = OxmlElement("a:outerShdw")
    shdw.set("blurRad", str(int(round(blur * PX))))
    shdw.set("dist", str(int(round(dist * PX))))
    shdw.set("dir", str(int(round(deg * 60000))))
    shdw.set("algn", "ctr")
    shdw.set("rotWithShape", "0")
    shdw.append(make_srgb_clr(rgb, alpha))
    eff.append(shdw)
    _insert_ordered(parent_pr, eff, order)


def apply_xfrm_transforms(shape, el):
    rot = el.get("rotation")
    if rot:
        shape.rotation = float(rot)
    flip = el.get("flip")
    if isinstance(flip, (list, tuple)) and len(flip) == 2:
        xfrm = shape._element.spPr.xfrm
        if xfrm is not None:
            if flip[0]:
                xfrm.set("flipH", "1")
            if flip[1]:
                xfrm.set("flipV", "1")


# ---------------------------------------------------------------- Theme & Context


BUILTIN_LAYER_STYLES = {
    "layerTitle": {"fontSize": 24, "bold": True, "color": "$text", "lineHeight": 1.2},
    "layerViewpoint": {"fontSize": 16, "bold": True, "color": "$primary", "lineHeight": 1.25},
    "layerLabel": {"fontSize": 13, "bold": True, "color": "$primary", "lineHeight": 1.25},
    "layerBody": {"fontSize": 12, "bold": False, "color": "$text", "lineHeight": 1.3},
    "layerNote": {"fontSize": 9.5, "bold": False, "color": "$muted", "lineHeight": 1.25},
}

ROLE_TO_LAYER_STYLE = {
    "title": "layerTitle",
    "viewpoint": "layerViewpoint",
    "label": "layerLabel",
    "body": "layerBody",
    "note": "layerNote",
}


class Theme:
    def __init__(self, d):
        self.raw = d or {}
        t = self.raw.get("theme") or {}
        self.colors = t.get("colors") or {}
        self.textStyles = t.get("textStyles") or {}
        self.tableStyles = t.get("tableStyles") or {}
        self.defaultFont = t.get("fontFamily") or self.raw.get("fontFamily")

    def color(self, v, required=False):
        if v is None:
            return None
        if isinstance(v, str) and v.startswith("$"):
            c = self.colors.get(v[1:])
            if c is None:
                if required:
                    raise KeyError(f"unknown color {v}")
                return None
            return c
        return v

    def text_style(self, name):
        if not name:
            return {}
        if isinstance(name, dict):
            return copy.deepcopy(name)
        key = name[1:] if isinstance(name, str) and name.startswith("$") else name
        base = copy.deepcopy(BUILTIN_LAYER_STYLES.get(key) or {})
        st = self.textStyles.get(key)
        if st:
            base.update(copy.deepcopy(st))
        return base

    def table_style(self, style_ref):
        if not style_ref:
            return {}
        if isinstance(style_ref, dict):
            return copy.deepcopy(style_ref)
        if isinstance(style_ref, str):
            key = style_ref[1:] if style_ref.startswith("$") else style_ref
            st = self.tableStyles.get(key)
            return copy.deepcopy(st) if st else {}
        return {}


MAX_REMOTE_IMAGE_BYTES = 20 * 1024 * 1024


def _is_within_dir(base_real, target_path):
    target_real = os.path.realpath(target_path)
    return target_real == base_real or target_real.startswith(base_real + os.sep)


class BuildContext:
    def __init__(self, base_dir, tmp_dir, strict_elements=False, offline=False, theme=None):
        self.base_dir = os.path.abspath(base_dir)
        self.real_base_dir = os.path.realpath(self.base_dir)
        self.tmp_dir = tmp_dir
        self.strict_elements = strict_elements
        self.offline = offline
        self.theme = theme
        self.warnings = []
        self._remote_cache = {}
        self._svg_cache = {}
        self._formula_seq = 0

    def warn(self, msg):
        self.warnings.append(msg)

    def next_formula_path(self, element_id):
        self._formula_seq += 1
        safe = re.sub(r"[^A-Za-z0-9_-]", "_", str(element_id or "f"))
        return os.path.join(self.tmp_dir, f"formula_{self._formula_seq:04d}_{safe}.png")

    def resolve_media(self, src):
        if not src or not isinstance(src, str):
            return None
        s = src.strip()
        if s.startswith("data:image/"):
            return self._materialize_data_uri(s)
        if re.match(r"^https?://", s, re.I):
            return self._download_remote(s)
        rel = s.replace("\\", "/")
        candidate = os.path.normpath(os.path.join(self.base_dir, rel.replace("/", os.sep)))
        if os.path.isfile(candidate):
            if not _is_within_dir(self.real_base_dir, candidate):
                self.warn(f"media path escapes project directory: {src}")
                return None
            return self._maybe_rasterize_svg(candidate)
        # 兼容相对路径前缀
        alt = os.path.normpath(os.path.join(self.base_dir, os.path.basename(rel)))
        if os.path.isfile(alt):
            if not _is_within_dir(self.real_base_dir, alt):
                self.warn(f"media path escapes project directory: {src}")
                return None
            return self._maybe_rasterize_svg(alt)
        self.warn(f"media not found: {src}")
        return None

    def _maybe_rasterize_svg(self, path):
        if not path.lower().endswith(".svg"):
            return path
        if path in self._svg_cache:
            return self._svg_cache[path]
        rsvg = shutil.which("rsvg-convert")
        if not rsvg:
            self.warn(f"rsvg-convert not found; cannot rasterize SVG diagram {os.path.basename(path)}")
            self._svg_cache[path] = None
            return None
        try:
            raw_svg = Path(path).read_text(encoding="utf-8")
            if self.theme is not None:
                def _sub_tok(match):
                    tok = match.group(0)
                    resolved = self.theme.color(tok, required=False)
                    return resolved if resolved else tok

                raw_svg = re.sub(r"\$[A-Za-z_][A-Za-z0-9_-]*", _sub_tok, raw_svg)
            digest = hashlib.sha1(raw_svg.encode("utf-8")).hexdigest()[:12]
            themed_svg = os.path.join(self.tmp_dir, f"diagram_{digest}.svg")
            out_png = os.path.join(self.tmp_dir, f"diagram_{digest}.png")
            Path(themed_svg).write_text(raw_svg, encoding="utf-8")
            proc = subprocess.run(
                [rsvg, "--zoom=2.0", themed_svg, "-o", out_png],
                check=False,
                capture_output=True,
                text=True,
                timeout=30,
            )
            if proc.returncode != 0 or not os.path.isfile(out_png):
                self.warn(f"SVG rasterization failed for {os.path.basename(path)}: {proc.stderr.strip()[:200]}")
                self._svg_cache[path] = None
                return None
            self._svg_cache[path] = out_png
            return out_png
        except Exception as exc:
            self.warn(f"SVG diagram processing failed for {os.path.basename(path)}: {exc}")
            self._svg_cache[path] = None
            return None

    def _materialize_data_uri(self, uri):
        m = re.match(r"data:image/([A-Za-z0-9+.-]+);base64,(.+)", uri, re.S)
        if not m:
            return None
        ext = m.group(1).lower().replace("jpeg", "jpg")
        digest = hashlib.sha1(uri.encode("utf-8")).hexdigest()[:12]
        out = os.path.join(self.tmp_dir, f"data_{digest}.{ext}")
        if not os.path.exists(out):
            with open(out, "wb") as fh:
                fh.write(base64.b64decode(m.group(2)))
        return out

    def _download_remote(self, url):
        if self.offline:
            self.warn(f"offline mode: skipped remote image {url}")
            return None
        if url in self._remote_cache:
            return self._remote_cache[url]
        digest = hashlib.sha1(url.encode("utf-8")).hexdigest()[:12]
        ext = os.path.splitext(url.split("?")[0])[1].lower()
        if ext not in (".png", ".jpg", ".jpeg", ".gif", ".webp", ".bmp"):
            ext = ".png"
        out = os.path.join(self.tmp_dir, f"remote_{digest}{ext}")
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "pptd-to-pptx/2.0"})
            with urllib.request.urlopen(req, timeout=15) as resp:
                data = resp.read(MAX_REMOTE_IMAGE_BYTES + 1)
            if len(data) > MAX_REMOTE_IMAGE_BYTES:
                self.warn(f"remote image exceeds {MAX_REMOTE_IMAGE_BYTES // (1024 * 1024)}MB limit: {url}")
                self._remote_cache[url] = None
                return None
            with open(out, "wb") as fh:
                fh.write(data)
            self._remote_cache[url] = out
            return out
        except Exception as exc:
            self.warn(f"failed to download image {url}: {exc}")
            self._remote_cache[url] = None
            return None


EA_MAP = {
    "思源宋体": "宋体",
    "Source Han Serif": "宋体",
    "Noto Serif CJK SC": "宋体",
}


def norm_ea(name):
    if not name:
        return "宋体"
    return EA_MAP.get(name, name)


def split_family(fam, default_fam=None):
    """返回 (latin, ea)。字符串字体名同时作用于 latin 与 ea。"""
    if fam is None:
        if default_fam is not None:
            return split_family(default_fam, None)
        return ("Arial", "微软雅黑")
    if isinstance(fam, dict):
        lat = fam.get("latin") or fam.get("ea") or "Arial"
        ea = norm_ea(fam.get("ea") or fam.get("latin"))
        return (lat, ea)
    if isinstance(fam, str):
        parts = [p.strip().strip("\"'") for p in fam.split(",") if p.strip()]
        if len(parts) >= 2:
            return (parts[0], norm_ea(parts[1]))
        f = parts[0] if parts else fam.strip()
        return (f, norm_ea(f))
    return ("Arial", "微软雅黑")


ALIGN_H = {
    "left": PP_ALIGN.LEFT,
    "center": PP_ALIGN.CENTER,
    "right": PP_ALIGN.RIGHT,
    "justify": PP_ALIGN.JUSTIFY,
    "distributed": PP_ALIGN.DISTRIBUTE,
}
ALIGN_V = {
    "top": MSO_ANCHOR.TOP,
    "middle": MSO_ANCHOR.MIDDLE,
    "bottom": MSO_ANCHOR.BOTTOM,
}


# ---------------------------------------------------------------- LaTeX

SYMBOLS = {
    "ell": "ℓ",
    "times": "×",
    "cdot": "·",
    "sum": "Σ",
    "prod": "∏",
    "int": "∫",
    "alpha": "α",
    "beta": "β",
    "gamma": "γ",
    "delta": "δ",
    "Delta": "Δ",
    "epsilon": "ε",
    "varepsilon": "ε",
    "zeta": "ζ",
    "eta": "η",
    "theta": "θ",
    "Theta": "Θ",
    "iota": "ι",
    "kappa": "κ",
    "lambda": "λ",
    "Lambda": "Λ",
    "mu": "μ",
    "nu": "ν",
    "xi": "ξ",
    "pi": "π",
    "Pi": "Π",
    "rho": "ρ",
    "sigma": "σ",
    "Sigma": "Σ",
    "tau": "τ",
    "upsilon": "υ",
    "phi": "φ",
    "Phi": "Φ",
    "chi": "χ",
    "psi": "ψ",
    "omega": "ω",
    "Omega": "Ω",
    "le": "≤",
    "ge": "≥",
    "neq": "≠",
    "approx": "≈",
    "pm": "±",
    "infty": "∞",
    "to": "→",
    "rightarrow": "→",
    "leftarrow": "←",
    "Rightarrow": "⇒",
    "in": "∈",
    "partial": "∂",
    "nabla": "∇",
    "prime": "′",
    "ldots": "…",
    "dots": "…",
}

SPACES = {
    "\\,": "",
    "\\;": "",
    "\\:": "",
    "\\!": "",
    "\\ ": " ",
    "\\qquad": "\u2003",
    "\\quad": "\u2002",
}


def _read_group(s, i):
    depth = 0
    for j in range(i, len(s)):
        if s[j] == "{":
            depth += 1
        elif s[j] == "}":
            depth -= 1
            if depth == 0:
                return s[i + 1 : j], j + 1
    return s[i + 1 :], len(s)


def latex_to_runs(s, italic=True, tight=False):
    out = []

    def push(text, **kw):
        if text == "":
            return
        d = {"text": text}
        d.update(kw)
        out.append(d)

    def last_ch():
        for r in reversed(out):
            if r.get("text"):
                return r["text"][-1]
        return None

    def push_op(op):
        prev = last_ch()
        if tight:
            push(op)
            return
        if prev is None or prev in "([{ =+−×·／,<≥≤":
            push(op)
        else:
            push(" " + op + " ")

    def push_runs(runs, sub=False, sup=False):
        for r in runs:
            d = dict(r)
            if sub:
                d["sub"] = True
            if sup:
                d["sup"] = True
            out.append(d)

    i = 0
    n = len(s)
    while i < n:
        c = s[i]
        if c == "\\":
            if s[i : i + 2] in SPACES:
                push(SPACES[s[i : i + 2]])
                i += 2
                continue
            m = re.match(r"\\([A-Za-z]+)", s[i:])
            if not m:
                i += 1
                continue
            cmd = m.group(1)
            i += 1 + len(cmd)
            if cmd in ("text", "mathrm", "mathbf", "mathit", "operatorname", "mathcal", "mathbb"):
                if i < n and s[i] == "{":
                    inner, i = _read_group(s, i)
                elif i < n:
                    inner = s[i]
                    i += 1
                else:
                    inner = ""
                inner = re.sub(r"\\([A-Za-z]+)", lambda mm: SYMBOLS.get(mm.group(1), mm.group(1)), inner)
                push(inner, bold=(cmd == "mathbf"), italic=(cmd in ("mathit", "mathcal")) and italic)
                continue
            if cmd == "sqrt":
                if i < n and s[i] == "{":
                    inner, i = _read_group(s, i)
                elif i < n:
                    inner = s[i]
                    i += 1
                else:
                    inner = ""
                push("√", italic=False)
                if len(inner) > 1:
                    push("(", italic=False)
                    push_runs(latex_to_runs(inner, italic, tight=True))
                    push(")", italic=False)
                else:
                    push_runs(latex_to_runs(inner, italic, tight=True))
                continue
            if cmd in ("frac", "dfrac", "tfrac"):
                num, i = _read_group(s, i)
                den, i = _read_group(s, i)
                nr = latex_to_runs(num, italic)
                dr = latex_to_runs(den, italic)
                if _needs_paren(num):
                    push("（")
                push_runs(nr)
                if _needs_paren(num):
                    push("）")
                push("／")
                if _needs_paren(den):
                    push("（")
                push_runs(dr)
                if _needs_paren(den):
                    push("）")
                continue
            if cmd in ("left", "right"):
                if i < n:
                    d = s[i]
                    i += 1
                    if d != ".":
                        push(d)
                continue
            if cmd == "bar":
                if i < n and s[i] == "{":
                    g, i = _read_group(s, i)
                elif i < n:
                    g = s[i]
                    i += 1
                else:
                    g = ""
                push_runs(latex_to_runs(g, italic))
                if out:
                    out[-1]["text"] = out[-1]["text"] + "\u0304"
                continue
            if cmd in ("hat", "tilde", "vec"):
                if i < n and s[i] == "{":
                    g, i = _read_group(s, i)
                elif i < n:
                    g = s[i]
                    i += 1
                else:
                    g = ""
                mark = {"hat": "\u0302", "tilde": "\u0303", "vec": "\u20d7"}[cmd]
                push_runs(latex_to_runs(g, italic))
                if out:
                    out[-1]["text"] = out[-1]["text"] + mark
                continue
            if cmd in SYMBOLS:
                if cmd in ("times", "cdot", "le", "ge", "neq", "approx", "pm"):
                    push_op(SYMBOLS[cmd])
                else:
                    push(SYMBOLS[cmd], italic=False)
                continue
            push(cmd)
            continue
        if c in "_^":
            sub = c == "_"
            i += 1
            if i < n and s[i] == "{":
                g, i = _read_group(s, i)
            elif i < n:
                g = s[i]
                i += 1
            else:
                g = ""
            push_runs(latex_to_runs(g, italic, tight=True), sub=sub, sup=not sub)
            continue
        if c == " ":
            push(" ")
            i += 1
            continue
        if c == "-":
            push_op("−")
            i += 1
            continue
        if c in "=<>":
            push_op(c)
            i += 1
            continue
        if c == "+":
            push_op("+")
            i += 1
            continue
        if c == "{":
            g, i = _read_group(s, i)
            push_runs(latex_to_runs(g, italic))
            continue
        if c == "}":
            i += 1
            continue
        m = re.match(r"[A-Za-z]+", s[i:])
        if m:
            push(m.group(0), italic=italic)
            i += len(m.group(0))
            continue
        m = re.match(r"[0-9]+", s[i:])
        if m:
            push(m.group(0), italic=False)
            i += len(m.group(0))
            continue
        push(c, italic=False)
        i += 1
    return out


def _needs_paren(latex):
    t = re.sub(r"\\(text|mathrm|mathbf|mathit|operatorname)\{([^{}]*)\}", r"\2", latex)
    t = re.sub(r"\\sum|\\prod|\\int", "S", t)
    return bool(re.search(r"(\s|\\,|\\;|\\times|\\cdot|\+|-|\\bar)", t))


# ---------------------------------------------------------------- 富文本 HTML 解析

INLINE_TOKEN_RE = re.compile(
    r"<(?P<close>/)?(?P<tag>span|strong|b|em|i|u|s|del|sub|sup|a|br)(?P<attrs>(?:\s+[^>]*)?)?\s*/?>|"
    r"(?P<math>\\\(.+?\\\))",
    re.S | re.I,
)

STYLE_RE = re.compile(r"([a-zA-Z-]+)\s*:\s*([^;]+)")


def parse_style_attr(attrs):
    if not attrs:
        return {}
    m = re.search(r'style\s*=\s*"([^"]*)"', attrs, re.I)
    if not m:
        m = re.search(r"style\s*=\s*'([^']*)'", attrs, re.I)
    if not m:
        return {}
    return {k.strip().lower(): v.strip() for k, v in STYLE_RE.findall(m.group(1))}


def parse_href_attr(attrs):
    if not attrs:
        return None
    m = re.search(r'href\s*=\s*"([^"]*)"', attrs, re.I)
    if not m:
        m = re.search(r"href\s*=\s*'([^']*)'", attrs, re.I)
    return html.unescape(m.group(1).strip()) if m else None


def _parse_px(val):
    if val is None:
        return None
    m = re.match(r"(-?[\d.]+)", str(val).strip())
    return float(m.group(1)) if m else None


def _is_bold_weight(val):
    if not val:
        return None
    v = str(val).strip().lower()
    if v in ("bold", "bolder"):
        return True
    if v in ("normal", "lighter"):
        return False
    try:
        return int(float(v)) >= 600
    except ValueError:
        return None


def parse_inline(inner, base, theme):
    """把行内 HTML + LaTeX 解析为 run 列表。支持嵌套标签栈。"""
    runs = []
    pos = 0
    cur = {
        "color": base.get("color"),
        "fontFamily": base.get("fontFamily"),
        "fontSize": base.get("fontSize"),
        "bold": bool(base.get("bold", False)),
        "italic": bool(base.get("italic", False)),
        "underline": bool(base.get("underline", False)),
        "strike": bool(base.get("strike", False)),
        "sub": False,
        "sup": False,
        "bgColor": base.get("backgroundColor"),
        "href": None,
    }
    stack = []  # (tag_name, saved_state)

    def add(text):
        if not text:
            return
        r = dict(cur)
        r["text"] = html.unescape(text)
        runs.append(r)

    for m in INLINE_TOKEN_RE.finditer(inner):
        add(inner[pos : m.start()])
        pos = m.end()
        if m.group("math") is not None:
            mruns = latex_to_runs(m.group("math")[2:-2], True)
            for mr in mruns:
                d = dict(cur)
                d.update(mr)
                d["fontFamily"] = {"latin": "Times New Roman", "ea": None}
                d["bold"] = cur["bold"] or mr.get("bold", False)
                d["math"] = True
                if cur["sub"]:
                    d["sub"] = True
                if cur["sup"]:
                    d["sup"] = True
                runs.append(d)
            continue

        tag = m.group("tag").lower()
        is_close = bool(m.group("close"))
        attrs = m.group("attrs") or ""

        if tag == "br":
            runs.append({"br": True})
            continue

        if is_close:
            for idx in range(len(stack) - 1, -1, -1):
                if stack[idx][0] == tag:
                    cur = stack[idx][1]
                    del stack[idx:]
                    break
            continue

        stack.append((tag, dict(cur)))
        cur = dict(cur)

        if tag in ("strong", "b"):
            cur["bold"] = True
        elif tag in ("em", "i"):
            cur["italic"] = True
        elif tag == "u":
            cur["underline"] = True
        elif tag in ("s", "del"):
            cur["strike"] = True
        elif tag == "sub":
            cur["sub"] = True
        elif tag == "sup":
            cur["sup"] = True
        elif tag == "a":
            href = parse_href_attr(attrs)
            if href:
                cur["href"] = href
                cur["underline"] = True
                cur["color"] = "#0563C1"

        st = parse_style_attr(attrs)
        if st:
            if "color" in st:
                cur["color"] = st["color"]
            if "font-family" in st:
                cur["fontFamily"] = st["font-family"]
            if "font-size" in st:
                fs = _parse_px(st["font-size"])
                if fs is not None:
                    cur["fontSize"] = fs
            if "font-weight" in st:
                bw = _is_bold_weight(st["font-weight"])
                if bw is not None:
                    cur["bold"] = bw
            if "font-style" in st:
                cur["italic"] = st["font-style"].lower() in ("italic", "oblique")
            if "background-color" in st:
                cur["bgColor"] = st["background-color"]
            if "text-decoration" in st:
                td = st["text-decoration"].lower()
                if "underline" in td:
                    cur["underline"] = True
                if "line-through" in td:
                    cur["strike"] = True

    add(inner[pos:])
    return runs


BLOCK_RE = re.compile(
    r"<(?P<tag>p|ul|ol)(?P<attrs>[^>]*)>(?P<inner>.*?)</(?P=tag)>",
    re.S | re.I,
)
LI_RE = re.compile(r"<li(?P<attrs>[^>]*)>(?P<inner>.*?)</li>", re.S | re.I)


def _para_from_attrs(attrs_str, inner_html, list_kind=None):
    st = parse_style_attr(attrs_str)
    lh_raw = st.get("line-height")
    lh_mult = None
    lh_px = None
    if lh_raw:
        if "px" in lh_raw.lower():
            lh_px = _parse_px(lh_raw)
        else:
            lh_mult = _parse_px(lh_raw)
    return {
        "attrs": st,
        "align": st.get("text-align"),
        "space_before": _parse_px(st.get("margin-top")),
        "margin_left": _parse_px(st.get("margin-left")),
        "margin_right": _parse_px(st.get("margin-right")),
        "line_height": lh_mult,
        "line_height_px": lh_px,
        "list_kind": list_kind,
        "html": inner_html,
    }


def parse_paragraphs(raw, theme):
    """将文本字段（HTML 片段或纯文本）解析为段落列表。"""
    if raw is None:
        return []
    raw_str = str(raw).strip("\n")
    blocks = list(BLOCK_RE.finditer(raw_str))
    if not blocks:
        return [_para_from_attrs("", raw_str)]
    out = []
    pos = 0
    for m in blocks:
        before = raw_str[pos : m.start()].strip()
        if before:
            out.append(_para_from_attrs("", before))
        pos = m.end()
        tag = m.group("tag").lower()
        if tag == "p":
            out.append(_para_from_attrs(m.group("attrs"), m.group("inner")))
        elif tag in ("ul", "ol"):
            for li in LI_RE.finditer(m.group("inner")):
                out.append(_para_from_attrs(li.group("attrs"), li.group("inner"), list_kind=tag))
    tail = raw_str[pos:].strip()
    if tail:
        out.append(_para_from_attrs("", tail))
    return out


def has_visible(p):
    txt = re.sub(r"<[^>]+>", "", p["html"])
    txt = re.sub(r"\\\((.*?)\\\)", r"\1", txt, flags=re.S).strip()
    return txt != ""


def _apply_list_bullet(para, list_kind):
    pPr = para._p.get_or_add_pPr()
    if list_kind == "ul":
        pPr.set("marL", str(int(round(14 * PX))))
        pPr.set("indent", str(int(round(-10 * PX))))
        bu = OxmlElement("a:buChar")
        bu.set("char", "•")
        pPr.append(bu)
    elif list_kind == "ol":
        pPr.set("marL", str(int(round(16 * PX))))
        pPr.set("indent", str(int(round(-12 * PX))))
        bu = OxmlElement("a:buAutoNum")
        bu.set("type", "arabicPeriod")
        pPr.append(bu)


def _populate_text_frame(tf, raw_text, merged, theme, opacity=1.0, skip_empty_multi=False):
    align_pair = merged.get("align") or ["left", "top"]
    elem_align = ALIGN_H.get(align_pair[0] if len(align_pair) > 0 else "left", PP_ALIGN.LEFT)
    tf.vertical_anchor = ALIGN_V.get(align_pair[1] if len(align_pair) > 1 else "top", MSO_ANCHOR.TOP)

    default_latin, default_ea = split_family(merged.get("fontFamily"), theme.defaultFont)
    base = {
        "color": merged.get("color"),
        "fontFamily": merged.get("fontFamily"),
        "fontSize": merged.get("fontSize", 14),
        "bold": bool(merged.get("bold", False)),
        "italic": bool(merged.get("italic", False)),
        "underline": bool(merged.get("underline", False)),
        "strike": bool(merged.get("strike", False)),
        "backgroundColor": merged.get("backgroundColor"),
    }

    paras = parse_paragraphs(raw_text, theme)
    if not paras:
        return

    first = True
    for p in paras:
        if skip_empty_multi and len(paras) > 1 and not has_visible(p):
            continue
        para = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        para.alignment = ALIGN_H.get(p["align"], elem_align) if p["align"] else elem_align

        if p["line_height_px"] is not None:
            para.line_spacing = Pt(p["line_height_px"])
        elif p["line_height"] is not None:
            para.line_spacing = p["line_height"]
        elif merged.get("lineHeightPx") is not None:
            para.line_spacing = Pt(float(merged["lineHeightPx"]))
        elif merged.get("lineHeight") is not None:
            para.line_spacing = float(merged["lineHeight"])

        if p["space_before"] is not None:
            para.space_before = Pt(p["space_before"])
        elif merged.get("marginTop") is not None and para is not tf.paragraphs[0]:
            para.space_before = Pt(float(merged["marginTop"]))

        if p["margin_left"] is not None or p["margin_right"] is not None:
            pPr = para._p.get_or_add_pPr()
            if p["margin_left"] is not None:
                pPr.set("marL", str(int(round(p["margin_left"] * PX))))
            if p["margin_right"] is not None:
                pPr.set("marR", str(int(round(p["margin_right"] * PX))))

        if p["list_kind"]:
            _apply_list_bullet(para, p["list_kind"])

        runs = parse_inline(p["html"], base, theme)
        for r in runs:
            if r.get("br"):
                para.add_line_break()
                continue
            run = para.add_run()
            run.text = r["text"]
            fs = r.get("fontSize") if r.get("fontSize") is not None else merged.get("fontSize", 14)
            run.font.size = Pt(float(fs))
            if r.get("bold"):
                run.font.bold = True
            if r.get("italic"):
                run.font.italic = True
            if r.get("underline"):
                run.font.underline = True
            if r.get("strike"):
                set_run_strike(run, True)

            col = r.get("color") if r.get("color") is not None else merged.get("color")
            if merged.get("gradient") and r.get("color") is None and not r.get("href"):
                set_gradient_fill_xml(run.font._rPr, merged["gradient"], theme, RPR_ORDER, opacity=opacity)
            elif col:
                set_run_color(run, col, theme, opacity=opacity)
            if merged.get("shadow"):
                apply_shadow_xml(run.font._rPr, merged["shadow"], theme, opacity=opacity, order=RPR_ORDER)
            if r.get("bgColor"):
                set_run_highlight(run, r["bgColor"], theme)

            fam = r.get("fontFamily")
            if isinstance(fam, dict) and fam.get("ea") is None:
                rl, re_ = "Times New Roman", default_ea
            else:
                rl, re_ = split_family(
                    fam if fam is not None else merged.get("fontFamily"),
                    theme.defaultFont,
                )
            set_run_font(run, rl, re_)

            if merged.get("letterSpacing"):
                set_run_spacing(run, merged["letterSpacing"])
            if r.get("sub"):
                set_run_baseline(run, -25000)
            if r.get("sup"):
                set_run_baseline(run, 30000)
            if r.get("href"):
                run.hyperlink.address = r["href"]


# ---------------------------------------------------------------- 文本元素


def add_text(slide, el, content, theme, ctx):
    x, y, w, h = el["bounds"]
    opacity = float(el.get("opacity", 1.0))
    merged = {}
    role = el.get("role") or content.get("role")
    if isinstance(role, str):
        layer_key = ROLE_TO_LAYER_STYLE.get(role.strip().lower())
        if layer_key:
            merged.update(theme.text_style(layer_key))
    for style_ref in (el.get("style"), content.get("style")):
        if style_ref:
            merged.update(theme.text_style(style_ref))
    for k in (
        "fontSize",
        "color",
        "bold",
        "italic",
        "underline",
        "strike",
        "lineHeight",
        "lineHeightPx",
        "letterSpacing",
        "marginTop",
        "fontFamily",
        "align",
        "wrap",
        "backgroundColor",
        "textDirection",
        "gradient",
        "shadow",
    ):
        if k in content and content[k] is not None:
            merged[k] = content[k]

    tb = slide.shapes.add_textbox(E(x), E(y), E(w), E(h))
    if el.get("elementId"):
        tb.name = str(el["elementId"])
    spPr = tb._element.spPr
    if el.get("fill"):
        apply_fill_xml(spPr, el["fill"], theme, SPPR_ORDER, slide=slide, ctx=ctx, box_size=(w, h), opacity=opacity)
    if el.get("border"):
        ln = tb.line._get_or_add_ln()
        apply_border_xml(ln, el["border"], theme, opacity=opacity)
    if el.get("shadow"):
        apply_shadow_xml(spPr, el["shadow"], theme, opacity=opacity)
    apply_xfrm_transforms(tb, el)

    tf = tb.text_frame
    tf.word_wrap = bool(merged.get("wrap", True))
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    if str(merged.get("textDirection") or "").lower() == "vertical":
        tf._txBody.bodyPr.set("vert", "eaVert")

    _populate_text_frame(tf, content.get("text", ""), merged, theme, opacity=opacity)
    return tb


# ---------------------------------------------------------------- 形状元素（全 OOXML 几何 + 自定义 SVG 路径）


def _arc_to_cubic_beziers(x1, y1, rx, ry, phi_deg, large_arc, sweep, x2, y2):
    """W3C SVG 1.1 F.6.5/F.6.6：将 SVG 椭圆弧 A 精确拆分为多段三次贝塞尔曲线。"""
    if abs(x1 - x2) < 1e-9 and abs(y1 - y2) < 1e-9:
        return []
    rx, ry = abs(rx), abs(ry)
    if rx < 1e-9 or ry < 1e-9:
        return [("L", x2, y2)]

    phi = math.radians(phi_deg % 360.0)
    cos_p, sin_p = math.cos(phi), math.sin(phi)
    dx2, dy2 = (x1 - x2) / 2.0, (y1 - y2) / 2.0
    x1p = cos_p * dx2 + sin_p * dy2
    y1p = -sin_p * dx2 + cos_p * dy2

    lam = (x1p * x1p) / (rx * rx) + (y1p * y1p) / (ry * ry)
    if lam > 1.0:
        s = math.sqrt(lam)
        rx *= s
        ry *= s

    rx2, ry2 = rx * rx, ry * ry
    x1p2, y1p2 = x1p * x1p, y1p * y1p
    num = max(0.0, rx2 * ry2 - rx2 * y1p2 - ry2 * x1p2)
    den = rx2 * y1p2 + ry2 * x1p2
    coef = math.sqrt(num / den) if den > 1e-12 else 0.0
    if bool(large_arc) == bool(sweep):
        coef = -coef
    cxp = coef * (rx * y1p / ry)
    cyp = coef * (-ry * x1p / rx)

    cx = cos_p * cxp - sin_p * cyp + (x1 + x2) / 2.0
    cy = sin_p * cxp + cos_p * cyp + (y1 + y2) / 2.0

    def _vec_angle(ux, uy, vx, vy):
        dot = ux * vx + uy * vy
        mag = math.hypot(ux, uy) * math.hypot(vx, vy)
        cos_v = max(-1.0, min(1.0, dot / mag)) if mag > 1e-12 else 1.0
        ang = math.acos(cos_v)
        return -ang if (ux * vy - uy * vx) < 0 else ang

    ux, uy = (x1p - cxp) / rx, (y1p - cyp) / ry
    vx, vy = (-x1p - cxp) / rx, (-y1p - cyp) / ry
    theta1 = _vec_angle(1.0, 0.0, ux, uy)
    dtheta = _vec_angle(ux, uy, vx, vy)
    if not sweep and dtheta > 0:
        dtheta -= 2.0 * math.pi
    elif sweep and dtheta < 0:
        dtheta += 2.0 * math.pi

    segs = max(1, int(math.ceil(abs(dtheta) / (math.pi / 2.0))))
    delta = dtheta / segs
    t = (4.0 / 3.0) * math.tan(delta / 4.0)

    def _pt(th):
        ct, st = math.cos(th), math.sin(th)
        px = cos_p * rx * ct - sin_p * ry * st + cx
        py = sin_p * rx * ct + cos_p * ry * st + cy
        return px, py

    def _deriv(th):
        ct, st = math.cos(th), math.sin(th)
        dx = -cos_p * rx * st - sin_p * ry * ct
        dy = -sin_p * rx * st + cos_p * ry * ct
        return dx, dy

    out = []
    for k in range(segs):
        a0 = theta1 + k * delta
        a1 = a0 + delta
        p0x, p0y = _pt(a0)
        p3x, p3y = _pt(a1)
        d0x, d0y = _deriv(a0)
        d1x, d1y = _deriv(a1)
        p1x, p1y = p0x + t * d0x, p0y + t * d0y
        p2x, p2y = p3x - t * d1x, p3y - t * d1y
        out.append(("C", p1x, p1y, p2x, p2y, p3x, p3y))
    return out


def _build_svg_cust_geom(path_str, view_box):
    """将完整 SVG path (M/L/H/V/C/S/Q/T/A/Z) 转为 OOXML a:custGeom。"""
    vw, vh = float(view_box[0]), float(view_box[1])
    scale = 1000.0
    gw = max(1, int(round(vw * scale)))
    gh = max(1, int(round(vh * scale)))

    tokens = re.findall(r"[MLHVCSQTAZmlhvcsqtaz]|[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?", path_str or "")
    cust = OxmlElement("a:custGeom")
    cust.append(OxmlElement("a:avLst"))
    cust.append(OxmlElement("a:gdLst"))
    cust.append(OxmlElement("a:ahLst"))
    cust.append(OxmlElement("a:cxnLst"))
    rect = OxmlElement("a:rect")
    rect.set("l", "l")
    rect.set("t", "t")
    rect.set("r", "r")
    rect.set("b", "b")
    cust.append(rect)
    pathLst = OxmlElement("a:pathLst")
    p_el = OxmlElement("a:path")
    p_el.set("w", str(gw))
    p_el.set("h", str(gh))

    def pt_el(px, py):
        pt = OxmlElement("a:pt")
        pt.set("x", str(int(round(px * scale))))
        pt.set("y", str(int(round(py * scale))))
        return pt

    cx = cy = sx = sy = 0.0
    last_c2 = None
    last_q1 = None
    prev_uc = None
    cmd = None
    i = 0
    n = len(tokens)
    while i < n:
        tok = tokens[i]
        if re.fullmatch(r"[A-Za-z]", tok):
            cmd = tok
            i += 1
            if cmd in ("Z", "z"):
                p_el.append(OxmlElement("a:close"))
                cx, cy = sx, sy
                last_c2 = last_q1 = None
                prev_uc = "Z"
            continue
        if cmd is None:
            i += 1
            continue
        rel = cmd.islower()
        uc = cmd.upper()
        try:
            if uc == "M":
                x, y = float(tokens[i]), float(tokens[i + 1])
                i += 2
                if rel:
                    x += cx
                    y += cy
                mt = OxmlElement("a:moveTo")
                mt.append(pt_el(x, y))
                p_el.append(mt)
                cx = sx = x
                cy = sy = y
                last_c2 = last_q1 = None
                prev_uc = "M"
                cmd = "l" if rel else "L"
            elif uc == "L":
                x, y = float(tokens[i]), float(tokens[i + 1])
                i += 2
                if rel:
                    x += cx
                    y += cy
                lt = OxmlElement("a:lnTo")
                lt.append(pt_el(x, y))
                p_el.append(lt)
                cx, cy = x, y
                last_c2 = last_q1 = None
                prev_uc = "L"
            elif uc == "H":
                x = float(tokens[i])
                i += 1
                if rel:
                    x += cx
                lt = OxmlElement("a:lnTo")
                lt.append(pt_el(x, cy))
                p_el.append(lt)
                cx = x
                last_c2 = last_q1 = None
                prev_uc = "H"
            elif uc == "V":
                y = float(tokens[i])
                i += 1
                if rel:
                    y += cy
                lt = OxmlElement("a:lnTo")
                lt.append(pt_el(cx, y))
                p_el.append(lt)
                cy = y
                last_c2 = last_q1 = None
                prev_uc = "V"
            elif uc == "C":
                x1, y1, x2, y2, x, y = [float(tokens[i + k]) for k in range(6)]
                i += 6
                if rel:
                    x1 += cx
                    y1 += cy
                    x2 += cx
                    y2 += cy
                    x += cx
                    y += cy
                cb = OxmlElement("a:cubicBezTo")
                cb.append(pt_el(x1, y1))
                cb.append(pt_el(x2, y2))
                cb.append(pt_el(x, y))
                p_el.append(cb)
                last_c2 = (x2, y2)
                last_q1 = None
                cx, cy = x, y
                prev_uc = "C"
            elif uc == "S":
                x2, y2, x, y = [float(tokens[i + k]) for k in range(4)]
                i += 4
                if rel:
                    x2 += cx
                    y2 += cy
                    x += cx
                    y += cy
                if prev_uc in ("C", "S") and last_c2 is not None:
                    x1, y1 = 2.0 * cx - last_c2[0], 2.0 * cy - last_c2[1]
                else:
                    x1, y1 = cx, cy
                cb = OxmlElement("a:cubicBezTo")
                cb.append(pt_el(x1, y1))
                cb.append(pt_el(x2, y2))
                cb.append(pt_el(x, y))
                p_el.append(cb)
                last_c2 = (x2, y2)
                last_q1 = None
                cx, cy = x, y
                prev_uc = "S"
            elif uc == "Q":
                x1, y1, x, y = [float(tokens[i + k]) for k in range(4)]
                i += 4
                if rel:
                    x1 += cx
                    y1 += cy
                    x += cx
                    y += cy
                qb = OxmlElement("a:quadBezTo")
                qb.append(pt_el(x1, y1))
                qb.append(pt_el(x, y))
                p_el.append(qb)
                last_q1 = (x1, y1)
                last_c2 = None
                cx, cy = x, y
                prev_uc = "Q"
            elif uc == "T":
                x, y = float(tokens[i]), float(tokens[i + 1])
                i += 2
                if rel:
                    x += cx
                    y += cy
                if prev_uc in ("Q", "T") and last_q1 is not None:
                    x1, y1 = 2.0 * cx - last_q1[0], 2.0 * cy - last_q1[1]
                else:
                    x1, y1 = cx, cy
                qb = OxmlElement("a:quadBezTo")
                qb.append(pt_el(x1, y1))
                qb.append(pt_el(x, y))
                p_el.append(qb)
                last_q1 = (x1, y1)
                last_c2 = None
                cx, cy = x, y
                prev_uc = "T"
            elif uc == "A":
                rx, ry, phi = float(tokens[i]), float(tokens[i + 1]), float(tokens[i + 2])
                large_arc, sweep = int(float(tokens[i + 3])), int(float(tokens[i + 4]))
                x, y = float(tokens[i + 5]), float(tokens[i + 6])
                i += 7
                if rel:
                    x += cx
                    y += cy
                for seg in _arc_to_cubic_beziers(cx, cy, rx, ry, phi, large_arc, sweep, x, y):
                    if seg[0] == "L":
                        lt = OxmlElement("a:lnTo")
                        lt.append(pt_el(seg[1], seg[2]))
                        p_el.append(lt)
                    else:
                        cb = OxmlElement("a:cubicBezTo")
                        cb.append(pt_el(seg[1], seg[2]))
                        cb.append(pt_el(seg[3], seg[4]))
                        cb.append(pt_el(seg[5], seg[6]))
                        p_el.append(cb)
                last_c2 = last_q1 = None
                cx, cy = x, y
                prev_uc = "A"
            else:
                i += 1
        except (IndexError, ValueError):
            break

    pathLst.append(p_el)
    cust.append(pathLst)
    return cust


def _apply_shape_geometry(spPr, shape_name, adjustments=None, view_box=None, path_str=None):
    """在 spPr 上直接写入 OOXML 预设几何（支持全部 177 种 PPTD shapeName）或自定义路径。"""
    _remove_tags(spPr, ("a:prstGeom", "a:custGeom"))
    if shape_name == "custom" and path_str and view_box:
        cust = _build_svg_cust_geom(path_str, view_box)
        _insert_ordered(spPr, cust, SPPR_ORDER)
        return
    prst = OxmlElement("a:prstGeom")
    prst.set("prst", str(shape_name or "rect"))
    avLst = OxmlElement("a:avLst")
    if adjustments:
        if len(adjustments) == 1:
            gd = OxmlElement("a:gd")
            gd.set("name", "adj")
            gd.set("fmla", f"val {int(round(float(adjustments[0])))}")
            avLst.append(gd)
        else:
            for idx, val in enumerate(adjustments, 1):
                gd = OxmlElement("a:gd")
                gd.set("name", f"adj{idx}")
                gd.set("fmla", f"val {int(round(float(val)))}")
                avLst.append(gd)
    prst.append(avLst)
    _insert_ordered(spPr, prst, SPPR_ORDER)


def _clear_default_shadow(elem):
    """清除 python-pptx/Office 主题样式默认的 effectRef idx='2' 重阴影，并写入空 effectLst。"""
    style_el = elem.find(qn("p:style"))
    if style_el is not None:
        eff_ref = style_el.find(qn("a:effectRef"))
        if eff_ref is not None:
            eff_ref.set("idx", "0")
    spPr = elem.find(qn("p:spPr"))
    if spPr is not None:
        _remove_tags(spPr, ("a:effectLst", "a:effectDag"))
        _insert_ordered(spPr, OxmlElement("a:effectLst"), SPPR_ORDER)


def add_shape(slide, el, theme, ctx):
    x, y, w, h = el["bounds"]
    opacity = float(el.get("opacity", 1.0))
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, E(x), E(y), E(w), E(h))
    if el.get("elementId"):
        shp.name = str(el["elementId"])
    shp.shadow.inherit = False
    spPr = shp._element.spPr

    shape_name = el.get("shapeName") or "rect"
    _apply_shape_geometry(
        spPr,
        shape_name,
        adjustments=el.get("adjustments"),
        view_box=el.get("viewBox"),
        path_str=el.get("path"),
    )

    apply_fill_xml(spPr, el.get("fill"), theme, SPPR_ORDER, slide=slide, ctx=ctx, box_size=(w, h), opacity=opacity)

    border = el.get("border")
    if border:
        ln = shp.line._get_or_add_ln()
        apply_border_xml(ln, border, theme, opacity=opacity)
    else:
        no_line(shp)

    if el.get("shadow"):
        apply_shadow_xml(spPr, el["shadow"], theme, opacity=opacity)
    else:
        _clear_default_shadow(shp._element)

    apply_xfrm_transforms(shp, el)
    shp.text_frame.text = ""
    return shp


# ---------------------------------------------------------------- 线条元素

ARROW_MAP = {
    "arrow": "triangle",
    "triangle": "triangle",
    "stealth": "stealth",
    "diamond": "diamond",
    "oval": "oval",
    "open": "arrow",
}


def _apply_line_arrows(ln, arrows):
    arrows = arrows or [None, None]
    _remove_tags(ln, ("a:headEnd", "a:tailEnd"))
    if len(arrows) > 0 and arrows[0]:
        he = OxmlElement("a:headEnd")
        he.set("type", ARROW_MAP.get(str(arrows[0]).lower(), "triangle"))
        he.set("w", "med")
        he.set("len", "med")
        _insert_ordered(ln, he, LN_ORDER)
    if len(arrows) > 1 and arrows[1]:
        te = OxmlElement("a:tailEnd")
        te.set("type", ARROW_MAP.get(str(arrows[1]).lower(), "triangle"))
        te.set("w", "med")
        te.set("len", "med")
        _insert_ordered(ln, te, LN_ORDER)


def add_line(slide, el, theme, ctx):
    x, y, w, h = el["bounds"]
    opacity = float(el.get("opacity", 1.0))
    raw_points = el.get("points")
    if raw_points:
        pts_raw = [tuple(float(v) for v in p.split(",")) for p in str(raw_points).split()]
        if len(pts_raw) < 2:
            pts_raw = [(0.0, 0.0), (float(w), 0.0)]
        vb = el.get("viewBox")
        if vb and len(vb) == 2 and float(vb[0]) > 0 and float(vb[1]) > 0:
            sx = float(w) / float(vb[0])
            sy = float(h) / float(vb[1])
        else:
            sx = sy = 1.0
        pts = [(px * sx, py * sy) for px, py in pts_raw]
    else:
        # Omit points -> infer clean horizontal or vertical line from bounds [x, y, w, h]
        if abs(float(w)) >= abs(float(h)):
            pts = [(0.0, float(h) / 2.0), (float(w), float(h) / 2.0)]
        else:
            pts = [(float(w) / 2.0, 0.0), (float(w) / 2.0, float(h))]

    border = el.get("border") or el.get("stroke") or {"style": "solid", "width": 1, "color": "#000000"}
    arrows = el.get("arrow")
    if arrows is None and (el.get("startArrow") or el.get("endArrow")):
        arrows = [el.get("startArrow"), el.get("endArrow")]

    if len(pts) == 2:
        (x1, y1), (x2, y2) = pts[0], pts[1]
        conn = slide.shapes.add_connector(
            MSO_CONNECTOR.STRAIGHT,
            E(x + x1),
            E(y + y1),
            E(x + x2),
            E(y + y2),
        )
        if el.get("elementId"):
            conn.name = str(el["elementId"])
        ln = conn.line._get_or_add_ln()
        apply_border_xml(ln, border, theme, opacity=opacity)
        _apply_line_arrows(ln, arrows)
        if el.get("shadow"):
            apply_shadow_xml(conn._element.spPr, el["shadow"], theme, opacity=opacity)
        else:
            _clear_default_shadow(conn._element)
        return conn

    # 多点折线或贝塞尔曲线 -> custGeom
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, E(x), E(y), E(max(w, 1)), E(max(h, 1)))
    if el.get("elementId"):
        shp.name = str(el["elementId"])
    shp.shadow.inherit = False
    if not el.get("shadow"):
        _clear_default_shadow(shp._element)
    spPr = shp._element.spPr
    _remove_tags(spPr, ("a:prstGeom", "a:custGeom"))
    scale = 1000.0
    gw = max(1, int(round(max(w, 1) * scale)))
    gh = max(1, int(round(max(h, 1) * scale)))

    cust = OxmlElement("a:custGeom")
    cust.append(OxmlElement("a:avLst"))
    cust.append(OxmlElement("a:gdLst"))
    cust.append(OxmlElement("a:ahLst"))
    cust.append(OxmlElement("a:cxnLst"))
    rect = OxmlElement("a:rect")
    rect.set("l", "l")
    rect.set("t", "t")
    rect.set("r", "r")
    rect.set("b", "b")
    cust.append(rect)
    pathLst = OxmlElement("a:pathLst")
    p_el = OxmlElement("a:path")
    p_el.set("w", str(gw))
    p_el.set("h", str(gh))
    p_el.set("fill", "none")

    def pt_el(px, py):
        pt = OxmlElement("a:pt")
        pt.set("x", str(int(round(px * scale))))
        pt.set("y", str(int(round(py * scale))))
        return pt

    mt = OxmlElement("a:moveTo")
    mt.append(pt_el(*pts[0]))
    p_el.append(mt)

    curve = (el.get("curve") or "round").lower()
    if curve == "smooth" and len(pts) == 4:
        cb = OxmlElement("a:cubicBezTo")
        for p in pts[1:]:
            cb.append(pt_el(*p))
        p_el.append(cb)
    elif curve == "smooth" and len(pts) == 3:
        qb = OxmlElement("a:quadBezTo")
        qb.append(pt_el(*pts[1]))
        qb.append(pt_el(*pts[2]))
        p_el.append(qb)
    elif curve == "smooth" and len(pts) > 4:
        # Catmull-Rom 样条转分段三次贝塞尔
        for idx in range(len(pts) - 1):
            p0 = pts[max(0, idx - 1)]
            p1 = pts[idx]
            p2 = pts[idx + 1]
            p3 = pts[min(len(pts) - 1, idx + 2)]
            c1 = (p1[0] + (p2[0] - p0[0]) / 6.0, p1[1] + (p2[1] - p0[1]) / 6.0)
            c2 = (p2[0] - (p3[0] - p1[0]) / 6.0, p2[1] - (p3[1] - p1[1]) / 6.0)
            cb = OxmlElement("a:cubicBezTo")
            cb.append(pt_el(*c1))
            cb.append(pt_el(*c2))
            cb.append(pt_el(*p2))
            p_el.append(cb)
    else:
        for p in pts[1:]:
            lt = OxmlElement("a:lnTo")
            lt.append(pt_el(*p))
            p_el.append(lt)

    pathLst.append(p_el)
    cust.append(pathLst)
    _insert_ordered(spPr, cust, SPPR_ORDER)

    _remove_tags(spPr, FILL_TAGS)
    _insert_ordered(spPr, OxmlElement("a:noFill"), SPPR_ORDER)
    ln = shp.line._get_or_add_ln()
    apply_border_xml(ln, border, theme, opacity=opacity)
    _apply_line_arrows(ln, el.get("arrow"))
    if el.get("shadow"):
        apply_shadow_xml(spPr, el["shadow"], theme, opacity=opacity)
    apply_xfrm_transforms(shp, el)
    shp.text_frame.text = ""
    return shp


# ---------------------------------------------------------------- 图片元素


def add_image(slide, el, theme, ctx):
    from PIL import Image

    x, y, w, h = el["bounds"]
    opacity = float(el.get("opacity", 1.0))
    path = ctx.resolve_media(el.get("src"))
    if not path:
        return None

    with Image.open(path) as im:
        iw, ih = im.size
    crop = el.get("crop") or {}
    cl = float(crop.get("left", 0) or 0)
    cr = float(crop.get("right", 0) or 0)
    ct = float(crop.get("top", 0) or 0)
    cb = float(crop.get("bottom", 0) or 0)

    eff_w = iw * max(1e-6, 1.0 - cl - cr)
    eff_h = ih * max(1e-6, 1.0 - ct - cb)
    ar_img = float(eff_w) / float(eff_h)
    ar_box = float(w) / float(max(1e-6, h))

    fit = (el.get("fit") or {}).get("mode", "cover")
    if fit == "contain":
        if ar_img > ar_box:
            nw, nh = w, w / ar_img
        else:
            nh, nw = h, h * ar_img
        pic = slide.shapes.add_picture(path, E(x + (w - nw) / 2.0), E(y + (h - nh) / 2.0), E(nw), E(nh))
        if cl:
            pic.crop_left = cl
        if cr:
            pic.crop_right = cr
        if ct:
            pic.crop_top = ct
        if cb:
            pic.crop_bottom = cb
    elif fit == "fill":
        pic = slide.shapes.add_picture(path, E(x), E(y), E(w), E(h))
        if cl:
            pic.crop_left = cl
        if cr:
            pic.crop_right = cr
        if ct:
            pic.crop_top = ct
        if cb:
            pic.crop_bottom = cb
    else:  # cover
        pic = slide.shapes.add_picture(path, E(x), E(y), E(w), E(h))
        cl2, ct2, cr2, cb2 = compute_image_src_rect(iw, ih, w, h, fit_mode="cover", crop=crop)
        if cl2:
            pic.crop_left = cl2
        if cr2:
            pic.crop_right = cr2
        if ct2:
            pic.crop_top = ct2
        if cb2:
            pic.crop_bottom = cb2

    if el.get("elementId"):
        pic.name = str(el["elementId"])

    if opacity < 0.9999:
        blip = pic._element.find(".//" + qn("a:blip"))
        if blip is not None:
            am = OxmlElement("a:alphaModFix")
            am.set("amt", str(max(0, min(100000, int(round(opacity * 100000))))))
            blip.append(am)

    spPr = pic._element.spPr
    crop_shape = el.get("cropShape")
    if isinstance(crop_shape, dict) and crop_shape.get("shapeName"):
        _apply_shape_geometry(
            spPr,
            crop_shape["shapeName"],
            adjustments=crop_shape.get("adjustments"),
            view_box=crop_shape.get("viewBox"),
            path_str=crop_shape.get("path"),
        )

    border = el.get("border")
    if border:
        ln = pic.line._get_or_add_ln()
        apply_border_xml(ln, border, theme, opacity=opacity)
    else:
        no_line(pic)

    if el.get("shadow"):
        apply_shadow_xml(spPr, el["shadow"], theme, opacity=opacity)
    apply_xfrm_transforms(pic, el)
    return pic


# ---------------------------------------------------------------- 表格元素


def _tcPr(cell):
    return cell._tc.get_or_add_tcPr()


def cell_border(cell, edge, border_spec, theme):
    tcPr = _tcPr(cell)
    tag = "a:" + edge
    for old in tcPr.findall(qn(tag)):
        tcPr.remove(old)
    ln = OxmlElement(tag)
    ln.set("cap", "flat")
    ln.set("cmpd", "sng")
    ln.set("algn", "ctr")
    if border_spec is None:
        ln.set("w", "0")
        ln.append(OxmlElement("a:noFill"))
    else:
        width_pt = float(border_spec.get("width", 1))
        ln.set("w", str(int(round(width_pt * PX))))
        apply_border_xml(ln, border_spec, theme)
    _insert_ordered(tcPr, ln, TCPR_ORDER)


def clear_cell_borders(cell):
    for e in ("lnL", "lnR", "lnT", "lnB", "lnTlToBr", "lnBlToTr"):
        cell_border(cell, e, None, None)


def _expand_border_spec(spec):
    """将 BorderSpec 归一化为 (top, right, bottom, left) 四元组。"""
    if spec is None:
        return (None, None, None, None)
    if isinstance(spec, dict):
        return (spec, spec, spec, spec)
    if isinstance(spec, (list, tuple)):
        if len(spec) == 2:
            return (spec[0], spec[1], spec[0], spec[1])
        if len(spec) == 4:
            return (spec[0], spec[1], spec[2], spec[3])
    return (None, None, None, None)


def set_table_style_none(table):
    tblPr = table._tbl.tblPr
    tblPr.set("firstRow", "0")
    tblPr.set("bandRow", "0")
    for el in tblPr.findall(qn("a:tableStyleId")):
        tblPr.remove(el)
    el = OxmlElement("a:tableStyleId")
    el.text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"
    tblPr.append(el)


def _normalize_cell_dict(raw_cell):
    """兼容标准 Cell（text 在顶层）和 content 嵌套写法（如 dji-pocket4/17_specs.page）。"""
    if not isinstance(raw_cell, dict):
        return {"text": str(raw_cell) if raw_cell is not None else ""}
    if "content" in raw_cell and isinstance(raw_cell["content"], dict):
        merged = dict(raw_cell["content"])
        for k, v in raw_cell.items():
            if k != "content":
                merged[k] = v
        return merged
    return raw_cell


def add_table(slide, el, theme, ctx):
    x, y, w, h = el["bounds"]
    rows = el.get("rows") or []
    if not rows:
        return None

    style_ref = el.get("style")
    is_three_line = isinstance(style_ref, str) and style_ref.lstrip("$") == "threeLine"
    tbl_style = theme.table_style(style_ref)

    # 先估算实际列数（考虑 columnWidths 与 colSpan）
    colfrac = el.get("columnWidths")
    if colfrac:
        ncol = len(colfrac)
    else:
        ncol = max(sum(int(_normalize_cell_dict(c).get("colSpan", 1) or 1) for c in r) for r in rows)
        colfrac = [1.0 / ncol] * ncol

    nrow = len(rows)
    rowfrac = el.get("rowHeights") or [1.0 / nrow] * nrow

    gf = slide.shapes.add_table(nrow, ncol, E(x), E(y), E(w), E(h))
    if el.get("elementId"):
        gf.name = str(el["elementId"])
    table = gf.table
    set_table_style_none(table)

    for i, f in enumerate(colfrac[:ncol]):
        table.columns[i].width = E(w * float(f))
    for i, f in enumerate(rowfrac[:nrow]):
        table.rows[i].height = E(h * float(f))

    # 建立网格（同时支持 rowSpan 和 colSpan）
    grid = [[None] * ncol for _ in range(nrow)]
    occupied = set()
    for r in range(nrow):
        cells = rows[r]
        idx = 0
        c = 0
        while idx < len(cells) and c < ncol:
            while c < ncol and (r, c) in occupied:
                c += 1
            if c >= ncol:
                break
            cell = _normalize_cell_dict(cells[idx])
            idx += 1
            rspan = max(1, int(cell.get("rowSpan", 1) or 1))
            cspan = max(1, int(cell.get("colSpan", 1) or 1))
            grid[r][c] = cell
            for rr in range(r, min(r + rspan, nrow)):
                for cc in range(c, min(c + cspan, ncol)):
                    if not (rr == r and cc == c):
                        occupied.add((rr, cc))
            c += cspan

    # 执行单元格合并
    for r in range(nrow):
        for c in range(ncol):
            cell = grid[r][c]
            if not cell:
                continue
            rspan = max(1, int(cell.get("rowSpan", 1) or 1))
            cspan = max(1, int(cell.get("colSpan", 1) or 1))
            if rspan > 1 or cspan > 1:
                r2 = min(r + rspan, nrow) - 1
                c2 = min(c + cspan, ncol) - 1
                table.cell(r, c).merge(table.cell(r2, c2))

    # 解析表级样式配置（完整遵循 PPTD v2 TableStyleConfig 规范，并兼容简写与三线表）
    base_cell_style = dict(tbl_style.get("cellStyle") or {})
    first_row_style = dict(tbl_style.get("firstRowStyle") or tbl_style.get("headerStyle") or {})
    last_row_style = dict(tbl_style.get("lastRowStyle") or {})
    first_col_style = dict(tbl_style.get("firstColumnStyle") or {})
    last_col_style = dict(tbl_style.get("lastColumnStyle") or {})
    body_styles = list(tbl_style.get("bodyStyles") or [])
    row_over_col = bool(tbl_style.get("rowOverColumn", True))

    # 兼容内联简写字段（如 dji-pocket4/17_specs.page 的 bodyColor/headerBold/firstColumnColor/border）
    if "fontSize" in tbl_style and "fontSize" not in base_cell_style:
        base_cell_style["fontSize"] = tbl_style["fontSize"]
    if "bodyColor" in tbl_style and "color" not in base_cell_style:
        base_cell_style["color"] = tbl_style["bodyColor"]
    if "border" in tbl_style and "border" not in base_cell_style:
        base_cell_style["border"] = tbl_style["border"]
    if "headerFill" in tbl_style and "fill" not in first_row_style:
        first_row_style["fill"] = tbl_style["headerFill"]
    if "headerColor" in tbl_style and "color" not in first_row_style:
        first_row_style["color"] = tbl_style["headerColor"]
    if "headerBold" in tbl_style and "bold" not in first_row_style:
        first_row_style["bold"] = tbl_style["headerBold"]
    if "firstColumnColor" in tbl_style and "color" not in first_col_style:
        first_col_style["color"] = tbl_style["firstColumnColor"]
    if tbl_style.get("stripedFill") or tbl_style.get("oddRowFill"):
        sf_fill = tbl_style.get("stripedFill") or tbl_style.get("oddRowFill")
        if not body_styles:
            body_styles = [{}, {"fill": sf_fill}]

    if is_three_line:
        first_row_style.setdefault("bold", True)
        if theme.color("$primary", required=False):
            first_row_style.setdefault("color", "$primary")

    default_text_color = base_cell_style.get("color") or theme.color("$text", required=False) or "#000000"
    default_fs = float(base_cell_style.get("fontSize") or el.get("styleFontSize") or 13)
    table_fill = el.get("fill") or tbl_style.get("fill")
    has_first_row = bool(first_row_style)
    has_last_row = bool(last_row_style)

    def _merge_style_layers(layers):
        acc = {}
        for layer in layers:
            if not layer:
                continue
            ts = layer.get("textStyle")
            if isinstance(ts, dict):
                for tk, tv in ts.items():
                    if tv is not None:
                        acc[tk] = tv
            for k, v in layer.items():
                if k == "textStyle":
                    continue
                if v is not None or k == "border":
                    acc[k] = v
        return acc

    for r in range(nrow):
        for c in range(ncol):
            tc = table.cell(r, c)
            tc.fill.background()
            clear_cell_borders(tc)
            tc.margin_left = Pt(4)
            tc.margin_right = Pt(4)
            tc.margin_top = Pt(2)
            tc.margin_bottom = Pt(2)
            tc.vertical_anchor = MSO_ANCHOR.MIDDLE

            cell = grid[r][c]
            if cell is None or cell.get("skip"):
                continue

            # 行样式层与列样式层按 rowOverColumn 优先级合并
            row_layer = {}
            if r == 0 and has_first_row:
                row_layer = first_row_style
            elif r == nrow - 1 and has_last_row and nrow > 1:
                row_layer = last_row_style
            elif body_styles:
                data_idx = r - (1 if has_first_row else 0)
                if data_idx >= 0:
                    row_layer = body_styles[data_idx % len(body_styles)] or {}

            col_layer = {}
            if c == 0 and first_col_style:
                col_layer = first_col_style
            elif c == ncol - 1 and last_col_style and ncol > 1:
                col_layer = last_col_style

            cat_layers = [col_layer, row_layer] if row_over_col else [row_layer, col_layer]
            text_style_layer = theme.text_style(cell["textStyle"]) if cell.get("textStyle") else {}
            merged = _merge_style_layers([base_cell_style] + cat_layers + [text_style_layer, cell])

            merged.setdefault("fontSize", default_fs)
            merged.setdefault("color", default_text_color)
            if "align" not in merged or not merged["align"]:
                merged["align"] = ["left" if c == 0 else "center", "middle"]

            # 单元格填充
            cfill = merged.get("fill") or table_fill
            if cfill:
                apply_fill_xml(_tcPr(tc), cfill, theme, TCPR_ORDER, slide=slide, ctx=ctx)

            # 单元格四边边框（允许显式 border: null 清除上层继承）
            if not is_three_line and "border" in merged and merged["border"] is not None:
                bt, br, bb, bl = _expand_border_spec(merged["border"])
                for edge_name, edge_spec in (("lnT", bt), ("lnR", br), ("lnB", bb), ("lnL", bl)):
                    if edge_spec is not None:
                        cell_border(tc, edge_name, edge_spec, theme)

            tf = tc.text_frame
            tf.word_wrap = True
            _populate_text_frame(tf, cell.get("text", ""), merged, theme, skip_empty_multi=True)

    # 学术三线表专用框线（完全保留原有高保真效果）
    if is_three_line:
        tcol = theme.color("$text", required=False) or "#000000"
        for c in range(ncol):
            cell_border(table.cell(0, c), "lnT", {"width": 1.5, "color": tcol}, theme)
            cell_border(table.cell(0, c), "lnB", {"width": 1.0, "color": tcol}, theme)
            cell_border(table.cell(nrow - 1, c), "lnB", {"width": 1.5, "color": tcol}, theme)

    return table


# ---------------------------------------------------------------- 图表与图标元素（委托独立模块）


def _chart_helpers():
    return {
        "E": E,
        "parse_color": parse_color,
        "OxmlElement": OxmlElement,
        "nsdecls": nsdecls,
        "detect_fonts": _detect_formula_fonts,
    }


def add_chart(slide, el, theme, ctx, bg_hex="FFFFFF"):
    return pptd_chart.add_chart(slide, el, theme, ctx, _chart_helpers(), bg_hex=bg_hex)


def add_icon(slide, el, theme, ctx):
    return pptd_icon.add_icon(slide, el, theme, ctx, add_shape)


# ---------------------------------------------------------------- 页面背景


def _bg_approx_hex(bg, theme):
    bg = bg or {}
    btype = (bg.get("type") or ("solid" if "color" in bg else "solid")).lower()
    if btype == "solid":
        rgb, _ = parse_color(bg.get("color", "#FFFFFF"), theme)
        return rgb or "FFFFFF"
    if btype == "gradient":
        stops = bg.get("stops") or []
        if stops:
            rgb, _ = parse_color(stops[0].get("color", "#FFFFFF"), theme)
            return rgb or "FFFFFF"
    return "FFFFFF"


def set_slide_background(slide, bg, theme, ctx, slide_size):
    bg = bg or {}
    btype = (bg.get("type") or ("solid" if "color" in bg else "solid")).lower()
    cSld = slide._element.cSld
    old_bg = cSld.find(qn("p:bg"))
    if old_bg is not None:
        cSld.remove(old_bg)

    p_bg = OxmlElement("p:bg", ns=nsdecls("p", "a", "r"))
    bgPr = OxmlElement("p:bgPr", ns=nsdecls("p", "a", "r"))

    if btype == "image":
        img_path = ctx.resolve_media(bg.get("src"))
        if img_path:
            fit_mode = (bg.get("fit") or {}).get("mode", "cover")
            bf = make_blip_fill_xml(
                slide,
                img_path,
                slide_size[0],
                slide_size[1],
                fit_mode=fit_mode,
                crop=bg.get("crop"),
                opacity=float(bg.get("opacity", 1.0)),
            )
            bgPr.append(bf)
        else:
            set_solid_fill_xml(bgPr, "#FFFFFF", theme, SPPR_ORDER)
    elif btype == "gradient":
        set_gradient_fill_xml(bgPr, bg, theme, SPPR_ORDER, opacity=float(bg.get("opacity", 1.0)))
    else:
        col = bg.get("color", "#FFFFFF")
        rgb, alpha = parse_color(col, theme)
        if rgb is None:
            rgb, alpha = "FFFFFF", 1.0
        sf = OxmlElement("a:solidFill")
        sf.append(make_srgb_clr(rgb, alpha))
        bgPr.append(sf)

    p_bg.append(bgPr)
    # CT_CommonSlideData 顺序：p:bg 必须位于 p:spTree 之前
    cSld.insert(0, p_bg)


# ---------------------------------------------------------------- 切换动画（CT_Slide 合规顺序）


def apply_slide_transition(slide, transition="fade"):
    if not transition or transition == "none":
        return
    sld = slide._element
    for old in sld.findall(qn("p:transition")):
        sld.remove(old)
    mc_ns = "http://schemas.openxmlformats.org/markup-compatibility/2006"
    for old_ac in list(sld.findall(f"{{{mc_ns}}}AlternateContent")):
        if old_ac.find(".//" + qn("p:transition")) is not None:
            sld.remove(old_ac)
    if transition == "fade":
        trans = parse_xml('<p:transition {} spd="fast" advClick="1"><p:fade/></p:transition>'.format(nsdecls("p")))
    elif transition == "morph":
        trans = parse_xml(
            '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
            'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
            'xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main">'
            '<mc:Choice Requires="p159">'
            '<p:transition spd="med" advClick="1"><p159:morph option="byObject"/></p:transition>'
            "</mc:Choice>"
            "<mc:Fallback>"
            '<p:transition spd="fast" advClick="1"><p:fade/></p:transition>'
            "</mc:Fallback>"
            "</mc:AlternateContent>"
        )
    else:
        return

    # CT_Slide 顺序：cSld -> clrMapOvr? -> transition? -> timing? -> extLst?
    insert_before = None
    for child in sld:
        local = etree.QName(child).localname
        if local in ("timing", "extLst"):
            insert_before = child
            break
    if insert_before is not None:
        insert_before.addprevious(trans)
    else:
        sld.append(trans)


# ---------------------------------------------------------------- 独立公式图片渲染（跨平台字体探测）


def _detect_formula_fonts():
    candidates_rm = [
        # Windows
        (r"C:\Windows\Fonts\simsun.ttc", "SimSun"),
        # macOS
        ("/System/Library/Fonts/Supplemental/Songti.ttc", "Songti SC"),
        ("/System/Library/Fonts/STHeiti Medium.ttc", "Heiti TC"),
        ("/System/Library/Fonts/PingFang.ttc", "PingFang SC"),
        # Linux
        ("/usr/share/fonts/opentype/noto/NotoSerifCJK-Regular.ttc", "Noto Serif CJK SC"),
        ("/usr/share/fonts/truetype/arphic/uming.ttc", "AR PL UMing CN"),
    ]
    candidates_it = [
        (r"C:\Windows\Fonts\times.ttf", "Times New Roman"),
        ("/System/Library/Fonts/Supplemental/Times New Roman.ttf", "Times New Roman"),
        ("/usr/share/fonts/truetype/liberation/LiberationSerif-Italic.ttf", "Liberation Serif"),
    ]
    rm_path, rm_name = None, None
    for p, n in candidates_rm:
        if os.path.isfile(p):
            rm_path, rm_name = p, n
            break
    it_path, it_name = None, None
    for p, n in candidates_it:
        if os.path.isfile(p):
            it_path, it_name = p, n
            break
    return rm_path, rm_name, it_path, it_name


def add_formula_image(slide, el, png_path):
    from PIL import Image

    x, y, w, h = el["bounds"]
    with Image.open(png_path) as im:
        iw, ih = im.size
    scale = 72.0 / 600.0
    lw, lh = iw * scale, ih * scale
    fit = min(1.0, w / lw, h / lh)
    nw, nh = lw * fit, lh * fit
    slide.shapes.add_picture(png_path, E(x + (w - nw) / 2.0), E(y + (h - nh) / 2.0), E(nw), E(nh))


def render_formula(latex, out_png, fontsize_pt, color_hex="#000000"):
    import matplotlib

    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib import font_manager

    rm_path, rm_name, it_path, it_name = _detect_formula_fonts()
    for fp in (rm_path, it_path):
        if fp:
            with contextlib.suppress(Exception):
                font_manager.fontManager.addfont(fp)
    if rm_name:
        plt.rcParams["mathtext.fontset"] = "custom"
        plt.rcParams["mathtext.rm"] = rm_name
        plt.rcParams["mathtext.bf"] = f"{rm_name}:bold"
        if it_name:
            plt.rcParams["mathtext.it"] = f"{it_name}:italic"
    tex = re.sub(r"\\text\{([^{}]*)\}", lambda m: f"\\mathrm{{{m.group(1)}}}", latex)
    fig = plt.figure(figsize=(20, 4), dpi=600)
    fig.text(0.5, 0.5, f"${tex}$", ha="center", va="center", fontsize=fontsize_pt, color=color_hex)
    fig.savefig(out_png, transparent=True, bbox_inches="tight", pad_inches=0.02)
    plt.close(fig)
    return out_png


# ---------------------------------------------------------------- 主流程


def locate_manifest(src_path):
    p = Path(src_path).expanduser().resolve()
    if p.is_file() and p.suffix.lower() == ".pptd":
        return str(p.parent), str(p)
    if p.is_dir():
        manifests = sorted(f for f in p.iterdir() if f.is_file() and f.suffix.lower() == ".pptd")
        if len(manifests) == 1:
            return str(p), str(manifests[0])
        if len(manifests) > 1:
            raise ValueError(f"multiple .pptd files found in {p}; pass the .pptd file path explicitly")
        raise FileNotFoundError(f"no .pptd manifest found in {p}")
    raise FileNotFoundError(f"input path does not exist: {src_path}")


def build(src_path, out_path, transition="fade", strict_elements=False, offline=False):
    src_dir, pptd_path = locate_manifest(src_path)
    src_real_dir = os.path.realpath(src_dir)
    with open(pptd_path, encoding="utf-8") as fh:
        pptd = yaml.safe_load(fh)
    theme = Theme(pptd)
    W, H = pptd.get("size", [960, 540])

    prs = Presentation()
    prs.slide_width = E(W)
    prs.slide_height = E(H)
    blank = prs.slide_layouts[6]

    stats = []
    with tempfile.TemporaryDirectory(prefix="pptd2pptx_") as tmp_dir:
        ctx = BuildContext(src_dir, tmp_dir, strict_elements=strict_elements, offline=offline, theme=theme)
        for rel in pptd.get("pages") or []:
            page_path = os.path.normpath(os.path.join(src_dir, str(rel).replace("/", os.sep)))
            if not _is_within_dir(src_real_dir, page_path):
                raise ValueError(f"page path escapes project directory: {rel}")
            with open(page_path, encoding="utf-8") as fh:
                page = yaml.safe_load(fh)
            slide = prs.slides.add_slide(blank)
            page_bg = page.get("background")
            set_slide_background(slide, page_bg, theme, ctx, (W, H))
            page_bg_hex = _bg_approx_hex(page_bg, theme)

            n_text = n_shape = n_img = n_tbl = n_line = n_chart = n_icon = 0
            for el in page.get("elements") or []:
                et = el.get("elementType")
                try:
                    if et == "text":
                        c = el.get("content") or {}
                        txt = str(c.get("text") or "").strip()
                        whole = re.fullmatch(r"<p[^>]*>\s*\\\((.*?)\\\)\s*</p>", txt, re.S)
                        if whole:
                            rgb, _ = parse_color(c.get("color", "#000000"), theme)
                            img = render_formula(
                                whole.group(1),
                                ctx.next_formula_path(el.get("elementId")),
                                float(c.get("fontSize", 15)),
                                color_hex=("#" + rgb) if rgb else "#000000",
                            )
                            if img:
                                add_formula_image(slide, el, img)
                                n_img += 1
                                continue
                        add_text(slide, el, c, theme, ctx)
                        n_text += 1
                    elif et == "shape":
                        add_shape(slide, el, theme, ctx)
                        n_shape += 1
                    elif et == "line":
                        add_line(slide, el, theme, ctx)
                        n_line += 1
                    elif et == "image":
                        if add_image(slide, el, theme, ctx) is not None:
                            n_img += 1
                    elif et == "table":
                        if add_table(slide, el, theme, ctx) is not None:
                            n_tbl += 1
                    elif et == "chart":
                        if add_chart(slide, el, theme, ctx, bg_hex=page_bg_hex) is not None:
                            n_chart += 1
                    elif et == "icon":
                        if add_icon(slide, el, theme, ctx) is not None:
                            n_icon += 1
                    else:
                        if strict_elements:
                            raise ValueError(f"unknown elementType {et!r}")
                        ctx.warn(
                            "page {} element {}: unknown elementType {!r} skipped".format(rel, el.get("elementId"), et)
                        )
                except Exception as ex:
                    raise RuntimeError("page {} element {}: {!r}".format(rel, el.get("elementId"), ex)) from ex

            notes_txt = page.get("notes")
            if notes_txt:
                slide.notes_slide.notes_text_frame.text = str(notes_txt)

            apply_slide_transition(slide, transition=transition)
            stats.append((rel, n_text, n_shape, n_line, n_img, n_tbl, n_chart, n_icon))

        out_p = Path(out_path).expanduser().resolve()
        out_p.parent.mkdir(parents=True, exist_ok=True)
        prs.save(str(out_p))
        warnings = list(ctx.warnings)

    return stats, warnings


def parse_args(argv=None):
    parser = argparse.ArgumentParser(description="Convert a PPTD project directory or .pptd manifest to editable PPTX.")
    parser.add_argument("src", help="PPTD project directory or .pptd file path")
    parser.add_argument("dst", help="Output .pptx file path")
    parser.add_argument(
        "--transition",
        choices=("fade", "morph", "none"),
        default="fade",
        help="Slide transition written to every slide (default: fade; morph writes OOXML p159:morph with fade fallback)",
    )
    parser.add_argument(
        "--strict",
        action="store_true",
        help="Fail on unsupported element types instead of warning/degrading",
    )
    parser.add_argument(
        "--offline",
        action="store_true",
        help="Disallow fetching remote http(s):// images during conversion",
    )
    parser.add_argument(
        "--stats-file",
        default=None,
        help="Optional path to write per-page element count stats",
    )
    return parser.parse_args(argv)


def main(argv=None):
    args = parse_args(argv)
    stats, warnings = build(
        args.src,
        args.dst,
        transition=args.transition,
        strict_elements=args.strict,
        offline=args.offline,
    )
    lines = [
        f"{rel:<28} text={n_t:<3} shape={n_s:<3} line={n_l:<2} image={n_i:<2} table={n_tb:<2} chart={n_c:<2} icon={n_ic}"
        for rel, n_t, n_s, n_l, n_i, n_tb, n_c, n_ic in stats
    ]
    if args.stats_file:
        with open(args.stats_file, "w", encoding="utf-8") as fh:
            fh.write("\n".join(lines) + "\n")
    for w in warnings:
        print("WARN:", w, file=sys.stderr)
    print(f"OK ({len(stats)} slides) -> {args.dst}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
