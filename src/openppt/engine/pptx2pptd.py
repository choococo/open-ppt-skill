"""
PPTX -> PPTD v2 反向提取与模板转换器（纯本地 Python 3.9+）。

用途：
- 将网上下载的免费 PPTX 模板（如 SlidesCarnival / Slidesgo）或企业品牌母版 PPTX，
  一键提取为标准可编辑的 PPTD v2 工程目录（*.pptd + pages/*.page + media/*），
  供 AI 智能体直接复刻版式、迁移主题风格或二次修改。

用法：
  python scripts/pptx2pptd.py <输入.pptx> <输出工程目录>
"""

import argparse
import hashlib
import html
import os
from collections import Counter
from pathlib import Path

import yaml
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn

PX = 12700.0
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

ALIGN_H_REV = {
    PP_ALIGN.LEFT: "left",
    PP_ALIGN.CENTER: "center",
    PP_ALIGN.RIGHT: "right",
    PP_ALIGN.JUSTIFY: "justify",
    PP_ALIGN.DISTRIBUTE: "distributed",
}
ALIGN_V_REV = {
    MSO_ANCHOR.TOP: "top",
    MSO_ANCHOR.MIDDLE: "middle",
    MSO_ANCHOR.BOTTOM: "bottom",
}

EXT_MAP = {
    "image/png": ".png",
    "image/jpeg": ".jpg",
    "image/jpg": ".jpg",
    "image/gif": ".gif",
    "image/webp": ".webp",
    "image/bmp": ".bmp",
    "image/svg+xml": ".svg",
}


def _pt(emu):
    return round(float(emu or 0) / PX, 2)


def _extract_color_from_xml(fill_parent):
    """从包含 a:srgbClr 的 XML 节点解析 #RRGGBB 或 #RRGGBBAA。"""
    if fill_parent is None:
        return None
    srgb = fill_parent.find(qn("a:srgbClr"))
    if srgb is None:
        return None
    val = (srgb.get("val") or "").upper()
    if len(val) != 6:
        return None
    al = srgb.find(qn("a:alpha"))
    if al is not None and al.get("val") is not None:
        try:
            a_int = max(0, min(255, int(round(int(al.get("val")) / 100000.0 * 255.0))))
            if a_int < 255:
                return f"#{val}{a_int:02X}"
        except ValueError:
            pass
    return "#" + val


def _extract_fill(spPr, slide, media_dir, media_cache):
    if spPr is None:
        return None
    if spPr.find(qn("a:noFill")) is not None:
        return None
    sf = spPr.find(qn("a:solidFill"))
    if sf is not None:
        col = _extract_color_from_xml(sf)
        if col:
            return {"type": "solid", "color": col}
    gf = spPr.find(qn("a:gradFill"))
    if gf is not None:
        stops = []
        gsLst = gf.find(qn("a:gsLst"))
        if gsLst is not None:
            for gs in gsLst.findall(qn("a:gs")):
                pos = round(int(gs.get("pos", "0")) / 100000.0, 3)
                col = _extract_color_from_xml(gs)
                if col:
                    stops.append({"position": pos, "color": col})
        if len(stops) >= 2:
            lin = gf.find(qn("a:lin"))
            if lin is not None:
                ang = round(int(lin.get("ang", "0")) / 60000.0, 1)
                return {"type": "gradient", "gradientType": "linear", "angle": ang, "stops": stops}
            return {"type": "gradient", "gradientType": "radial", "stops": stops}
    bf = spPr.find(qn("a:blipFill"))
    if bf is not None:
        blip = bf.find(qn("a:blip"))
        rId = blip.get(qn("r:embed")) if blip is not None else None
        if rId and rId in slide.part.rels:
            rel_part = slide.part.rels[rId].target_part
            rel_src = _save_media_blob(rel_part.blob, rel_part.content_type, media_dir, media_cache)
            out = {"type": "image", "src": rel_src, "fit": {"mode": "cover"}}
            sr = bf.find(qn("a:srcRect"))
            if sr is None:
                out["fit"] = {"mode": "fill"}
            return out
    return None


def _extract_border(spPr):
    if spPr is None:
        return None
    ln = spPr.find(qn("a:ln"))
    if ln is None or ln.find(qn("a:noFill")) is not None:
        return None
    sf = ln.find(qn("a:solidFill"))
    col = _extract_color_from_xml(sf)
    if not col:
        return None
    w_emu = ln.get("w")
    width = round(int(w_emu) / PX, 2) if w_emu else 1.0
    style = "solid"
    pd = ln.find(qn("a:prstDash"))
    if pd is not None:
        v = (pd.get("val") or "").lower()
        if "dash" in v:
            style = "dash"
        elif "dot" in v:
            style = "dot"
    return {"style": style, "width": width, "color": col}


def _save_media_blob(blob, content_type, media_dir, media_cache, prefix="img"):
    digest = hashlib.sha1(blob).hexdigest()[:12]
    if digest in media_cache:
        return media_cache[digest]
    ext = EXT_MAP.get((content_type or "").lower(), ".png")
    fname = f"{prefix}_{digest}{ext}"
    out_path = os.path.join(media_dir, fname)
    os.makedirs(media_dir, exist_ok=True)
    with open(out_path, "wb") as fh:
        fh.write(blob)
    rel = "media/" + fname
    media_cache[digest] = rel
    return rel


def _extract_run_style(run):
    rPr = run.font._rPr
    col = None
    sf = rPr.find(qn("a:solidFill")) if rPr is not None else None
    if sf is not None:
        col = _extract_color_from_xml(sf)
    fs = round(run.font.size.pt, 1) if run.font.size else None
    bold = bool(run.font.bold)
    italic = bool(run.font.italic)
    underline = bool(run.font.underline)
    strike = bool(rPr is not None and rPr.get("strike") in ("sngStrike", "dblStrike"))
    latin = None
    ea = None
    if rPr is not None:
        l_el = rPr.find(qn("a:latin"))
        e_el = rPr.find(qn("a:ea"))
        if l_el is not None:
            latin = l_el.get("typeface")
        if e_el is not None:
            ea = e_el.get("typeface")
    href = None
    try:
        if run.hyperlink and run.hyperlink.address:
            href = run.hyperlink.address
    except Exception:
        pass
    return {
        "color": col,
        "fontSize": fs,
        "bold": bold,
        "italic": italic,
        "underline": underline,
        "strike": strike,
        "latin": latin,
        "ea": ea,
        "href": href,
    }


def _extract_text_content(tf, color_counter):
    if tf is None:
        return None
    full_plain = tf.text or ""
    if not full_plain.strip():
        return None

    # 收集主导样式作为文本框基准
    first_st = None
    for p in tf.paragraphs:
        for r in p.runs:
            if r.text:
                first_st = _extract_run_style(r)
                break
        if first_st:
            break
    first_st = first_st or {}

    base_fs = first_st.get("fontSize") or 14.0
    base_col = first_st.get("color") or "#1F2937"
    base_bold = bool(first_st.get("bold", False))
    base_italic = bool(first_st.get("italic", False))
    fam_ea = first_st.get("ea") or first_st.get("latin")
    fam_lat = first_st.get("latin") or fam_ea
    color_counter[base_col] += 1

    h_align = "left"
    line_height = None
    for p in tf.paragraphs:
        if p.alignment in ALIGN_H_REV:
            h_align = ALIGN_H_REV[p.alignment]
        if p.line_spacing and isinstance(p.line_spacing, float):
            line_height = round(p.line_spacing, 2)
        break
    v_align = ALIGN_V_REV.get(tf.vertical_anchor, "top")

    # 构造精简富文本或纯文本
    para_htmls = []
    needs_html = len(tf.paragraphs) > 1
    for p in tf.paragraphs:
        p_al = ALIGN_H_REV.get(p.alignment)
        p_attr = f' style="text-align:{p_al}"' if (p_al and p_al != h_align) else ""
        if p_attr:
            needs_html = True
        chunks = []
        for r in p.runs:
            txt = html.escape(r.text or "")
            if not txt:
                continue
            st = _extract_run_style(r)
            if st["color"]:
                color_counter[st["color"]] += 1
            styles = []
            if st["color"] and st["color"] != base_col and not st["href"]:
                styles.append("color:{}".format(st["color"]))
            if st["fontSize"] and abs(st["fontSize"] - base_fs) > 0.3:
                styles.append("font-size:{:g}px".format(st["fontSize"]))
            chunk = txt
            if st["bold"] and not base_bold:
                chunk = f"<strong>{chunk}</strong>"
                needs_html = True
            if st["italic"] and not base_italic:
                chunk = f"<em>{chunk}</em>"
                needs_html = True
            if st["underline"] and not st["href"]:
                chunk = f"<u>{chunk}</u>"
                needs_html = True
            if st["strike"]:
                chunk = f"<s>{chunk}</s>"
                needs_html = True
            if styles:
                chunk = '<span style="{}">{}</span>'.format("; ".join(styles), chunk)
                needs_html = True
            if st["href"]:
                chunk = '<a href="{}">{}</a>'.format(html.escape(st["href"], quote=True), chunk)
                needs_html = True
            chunks.append(chunk)
        para_htmls.append("<p{}>{}</p>".format(p_attr, "".join(chunks)))

    content = {
        "fontSize": base_fs,
        "color": base_col,
        "align": [h_align, v_align],
        "text": "".join(para_htmls) if needs_html else full_plain,
    }
    if base_bold:
        content["bold"] = True
    if base_italic:
        content["italic"] = True
    if line_height:
        content["lineHeight"] = line_height
    if fam_ea:
        if fam_lat and fam_lat != fam_ea:
            content["fontFamily"] = {"latin": fam_lat, "ea": fam_ea}
        else:
            content["fontFamily"] = fam_ea
    return content


def _extract_background(slide, media_dir, media_cache):
    cSld = slide._element.cSld
    bg = cSld.find(qn("p:bg"))
    if bg is not None:
        bgPr = bg.find(qn("p:bgPr"))
        fill = _extract_fill(bgPr, slide, media_dir, media_cache)
        if fill:
            return fill
    return {"type": "solid", "color": "#FFFFFF"}


def _extract_table(shape, slide, media_dir, media_cache, color_counter):
    tbl = shape.table
    nrow, ncol = len(tbl.rows), len(tbl.columns)
    tot_w = sum(c.width for c in tbl.columns) or 1
    tot_h = sum(r.height for r in tbl.rows) or 1
    col_w = [round(c.width / float(tot_w), 4) for c in tbl.columns]
    row_h = [round(r.height / float(tot_h), 4) for r in tbl.rows]

    rows_out = []
    for r in range(nrow):
        row_cells = []
        for c in range(ncol):
            tc = tbl.cell(r, c)
            if tc.is_spanned:
                continue
            cell_dict = {}
            t_cfg = _extract_text_content(tc.text_frame, color_counter)
            if t_cfg:
                cell_dict.update(t_cfg)
            else:
                cell_dict["text"] = ""
            tcPr = tc._tc.find(qn("a:tcPr"))
            cfill = _extract_fill(tcPr, slide, media_dir, media_cache)
            if cfill:
                cell_dict["fill"] = cfill
            if tc.span_height > 1:
                cell_dict["rowSpan"] = tc.span_height
            if tc.span_width > 1:
                cell_dict["colSpan"] = tc.span_width
            row_cells.append(cell_dict)
        rows_out.append(row_cells)

    return {
        "elementType": "table",
        "bounds": [_pt(shape.left), _pt(shape.top), _pt(shape.width), _pt(shape.height)],
        "columnWidths": col_w,
        "rowHeights": row_h,
        "rows": rows_out,
    }


def _extract_chart(shape):
    try:
        chart = shape.chart
        plot = chart.plots[0]
        cats = [str(c) for c in plot.categories] if plot.categories else []
        cols = ["category"] + [str(s.name or f"s{i}") for i, s in enumerate(chart.series)]
        rows = []
        for r_idx, cat in enumerate(cats):
            row = [cat]
            for s in chart.series:
                vals = list(s.values)
                row.append(vals[r_idx] if r_idx < len(vals) else None)
            rows.append(row)
        cname = str(chart.chart_type).lower()
        stype = (
            "pie"
            if ("pie" in cname or "doughnut" in cname)
            else ("line" if "line" in cname else ("area" in cname and "area") or "bar")
        )
        series_out = []
        for col_name in cols[1:]:
            enc = {"category": "category", "value": col_name} if stype == "pie" else {"x": "category", "y": col_name}
            series_out.append({"type": stype, "name": col_name, "encode": enc})
        out = {
            "elementType": "chart",
            "bounds": [_pt(shape.left), _pt(shape.top), _pt(shape.width), _pt(shape.height)],
            "data": {"cols": cols, "rows": rows},
            "series": series_out,
        }
        if chart.has_title:
            out["title"] = chart.chart_title.text_frame.text
        return out
    except Exception:
        return None


def _extract_shapes_recursive(shapes, slide, media_dir, media_cache, color_counter, out_list, id_gen, ox=0.0, oy=0.0):
    for sh in shapes:
        stype = sh.shape_type
        if stype == MSO_SHAPE_TYPE.GROUP:
            _extract_shapes_recursive(
                sh.shapes,
                slide,
                media_dir,
                media_cache,
                color_counter,
                out_list,
                id_gen,
                ox=ox + _pt(sh.left),
                oy=oy + _pt(sh.top),
            )
            continue

        bx, by, bw, bh = round(ox + _pt(sh.left), 2), round(oy + _pt(sh.top), 2), _pt(sh.width), _pt(sh.height)
        bounds = [bx, by, bw, bh]
        rot = round(float(sh.rotation or 0), 1)

        if stype == MSO_SHAPE_TYPE.PICTURE:
            try:
                img = sh.image
                rel_src = _save_media_blob(img.blob, img.content_type, media_dir, media_cache)
                bf = sh._element.find(qn("p:blipFill"))
                sr = bf.find(qn("a:srcRect")) if bf is not None else None
                fit_mode = "fill"
                if sr is not None and any(int(sr.get(k, "0")) != 0 for k in ("l", "t", "r", "b")):
                    try:
                        nat_w, nat_h = img.size
                    except Exception:
                        nat_w, nat_h = 0, 0
                    l_frac = int(sr.get("l", "0")) / 100000.0
                    t_frac = int(sr.get("t", "0")) / 100000.0
                    r_frac = int(sr.get("r", "0")) / 100000.0
                    b_frac = int(sr.get("b", "0")) / 100000.0
                    vis_w = nat_w * (1.0 - l_frac - r_frac)
                    vis_h = nat_h * (1.0 - t_frac - b_frac)
                    if vis_w > 0 and vis_h > 0 and bw > 0 and bh > 0:
                        cropped_r = vis_w / vis_h
                        box_r = bw / bh
                        dist = max(cropped_r / box_r, box_r / cropped_r)
                        if dist <= 1.15:
                            fit_mode = "cover"
                el = {
                    "elementId": id_gen("img"),
                    "elementType": "image",
                    "bounds": bounds,
                    "src": rel_src,
                    "fit": {"mode": fit_mode},
                }
                if rot:
                    el["rotation"] = rot
                spPr = sh._element.spPr
                prst = spPr.find(qn("a:prstGeom")) if spPr is not None else None
                if prst is not None and prst.get("prst") and prst.get("prst") != "rect":
                    el["cropShape"] = {"shapeName": prst.get("prst")}
                border = _extract_border(spPr)
                if border:
                    el["border"] = border
                out_list.append(el)
            except Exception:
                pass
            continue

        if stype == MSO_SHAPE_TYPE.TABLE:
            el = _extract_table(sh, slide, media_dir, media_cache, color_counter)
            el["elementId"] = id_gen("tbl")
            el["bounds"] = bounds
            out_list.append(el)
            continue

        if stype == MSO_SHAPE_TYPE.CHART:
            el = _extract_chart(sh)
            if el:
                el["elementId"] = id_gen("chart")
                el["bounds"] = bounds
                out_list.append(el)
            continue

        if stype == MSO_SHAPE_TYPE.LINE:
            spPr = sh._element.spPr
            border = _extract_border(spPr) or {"style": "solid", "width": 1, "color": "#64748B"}
            el = {
                "elementId": id_gen("line"),
                "elementType": "line",
                "bounds": [bx, by, max(bw, 1.0), max(bh, 1.0)],
                "viewBox": [max(bw, 1.0), max(bh, 1.0)],
                "points": f"0,0 {bw:g},{bh:g}",
                "border": border,
            }
            out_list.append(el)
            continue

        # AUTO_SHAPE / TEXT_BOX / PLACEHOLDER：有可见填充或边框时先拆出 shape，有文本时再拆出 text
        spPr = sh._element.find(qn("p:spPr"))
        fill = _extract_fill(spPr, slide, media_dir, media_cache)
        border = _extract_border(spPr)
        if fill or border:
            prst = spPr.find(qn("a:prstGeom")) if spPr is not None else None
            sname = prst.get("prst") if (prst is not None and prst.get("prst")) else "rect"
            s_el = {
                "elementId": id_gen("shape"),
                "elementType": "shape",
                "shapeName": sname,
                "bounds": bounds,
            }
            if fill:
                s_el["fill"] = fill
                if fill.get("type") == "solid":
                    color_counter[fill["color"]] += 1
            if border:
                s_el["border"] = border
            if rot:
                s_el["rotation"] = rot
            out_list.append(s_el)

        if sh.has_text_frame:
            t_cfg = _extract_text_content(sh.text_frame, color_counter)
            if t_cfg:
                t_el = {
                    "elementId": id_gen("text"),
                    "elementType": "text",
                    "bounds": bounds,
                    "content": t_cfg,
                }
                if rot:
                    t_el["rotation"] = rot
                out_list.append(t_el)


def convert_pptx_to_pptd(pptx_path, out_dir, title=None):
    pptx_p = Path(pptx_path).expanduser().resolve()
    out_p = Path(out_dir).expanduser().resolve()
    pages_dir = out_p / "pages"
    media_dir = out_p / "media"
    pages_dir.mkdir(parents=True, exist_ok=True)

    prs = Presentation(str(pptx_p))
    W = round(prs.slide_width / PX)
    H = round(prs.slide_height / PX)

    media_cache = {}
    color_counter = Counter()
    page_rels = []

    for idx, slide in enumerate(prs.slides, 1):
        seq = Counter()

        def id_gen(prefix, _seq=seq):
            _seq[prefix] += 1
            return f"{prefix}-{_seq[prefix]}"

        elements = []
        bg = _extract_background(slide, str(media_dir), media_cache)
        _extract_shapes_recursive(slide.shapes, slide, str(media_dir), media_cache, color_counter, elements, id_gen)
        page_doc = {
            "pageType": "cover" if idx == 1 else "content",
            "background": bg,
            "elements": elements,
        }
        try:
            if slide.has_notes_slide and slide.notes_slide.notes_text_frame.text.strip():
                page_doc["notes"] = slide.notes_slide.notes_text_frame.text.strip()
        except Exception:
            pass

        rel = f"pages/{idx:02d}.page"
        page_rels.append(rel)
        (out_p / rel).write_text(
            yaml.safe_dump(page_doc, allow_unicode=True, sort_keys=False),
            encoding="utf-8",
        )

    # 提取高频主色构建 theme.colors
    top_colors = [c for c, _ in color_counter.most_common(8) if c.upper() not in ("#FFFFFF", "#000000")]
    colors = {
        "primary": top_colors[0] if len(top_colors) > 0 else "#2563EB",
        "accent": top_colors[1] if len(top_colors) > 1 else "#0EA5E9",
        "text": "#1F2937",
        "muted": "#64748B",
    }

    manifest_name = pptx_p.stem + ".pptd"
    manifest = {
        "version": "v2",
        "title": title or pptx_p.stem,
        "size": [int(W), int(H)],
        "theme": {"colors": colors},
        "pages": page_rels,
    }
    manifest_path = out_p / manifest_name
    manifest_path.write_text(
        yaml.safe_dump(manifest, allow_unicode=True, sort_keys=False),
        encoding="utf-8",
    )
    return str(manifest_path), len(page_rels), len(media_cache)


def main(argv=None):
    parser = argparse.ArgumentParser(description="Extract a .pptx file/template into an editable PPTD v2 project.")
    parser.add_argument("src", help="Input .pptx file path")
    parser.add_argument("dst", help="Output PPTD project directory")
    parser.add_argument("--title", default=None, help="Optional presentation title override")
    args = parser.parse_args(argv)
    mpath, npages, nmedia = convert_pptx_to_pptd(args.src, args.dst, title=args.title)
    print(f"OK ({npages} pages, {nmedia} media) -> {mpath}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
