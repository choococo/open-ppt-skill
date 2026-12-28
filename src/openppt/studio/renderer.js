/**
 * Pure-local, zero-dependency PPTD v2 slide canvas renderer (DOM + inline SVG).
 * Renders backgrounds, shapes, SVG paths, rich HTML text, tables, images, lines,
 * icons, groups, and native-SVG chart previews at exact slide coordinates.
 */

const CHART_PALETTE = [
  "#2563EB",
  "#0EA5E9",
  "#10B981",
  "#F59E0B",
  "#6366F1",
  "#64748B",
  "#EC4899",
  "#14B8A6",
];

export function unwrapElement(raw) {
  if (!raw || typeof raw !== "object") return { type: "unknown", spec: {} };
  if (typeof raw.elementType === "string") return { type: raw.elementType, spec: raw };
  if (typeof raw.type === "string") return { type: raw.type, spec: raw };
  for (const kind of ["text", "shape", "image", "line", "table", "chart", "icon", "group"]) {
    if (raw[kind] && typeof raw[kind] === "object") {
      return { type: kind, spec: raw[kind] };
    }
  }
  return { type: "unknown", spec: raw };
}

export function resolveColor(value, theme = {}) {
  if (!value) return null;
  let str = String(value).trim();
  if (str.startsWith("$")) {
    const token = str.slice(1);
    const colors = theme?.colors || {};
    str = colors[token] || colors[str] || str;
  }
  if (/^#[0-9a-fA-F]{8}$/.test(str)) {
    const r = Number.parseInt(str.slice(1, 3), 16);
    const g = Number.parseInt(str.slice(3, 5), 16);
    const b = Number.parseInt(str.slice(5, 7), 16);
    const a = +(Number.parseInt(str.slice(7, 9), 16) / 255).toFixed(3);
    return `rgba(${r}, ${g}, ${b}, ${a})`;
  }
  if (/^#[0-9a-fA-F]{3,6}$/.test(str) || str.startsWith("rgb") || str === "transparent") {
    return str;
  }
  return str.startsWith("$") ? null : str;
}

function applyOpacityToHex(color, opacity) {
  if (opacity === undefined || opacity === null || Number(opacity) >= 1) return color;
  const op = Math.max(0, Math.min(1, Number(opacity)));
  if (typeof color === "string" && color.startsWith("#")) {
    const hex = color.length === 4
      ? `#${color[1]}${color[1]}${color[2]}${color[2]}${color[3]}${color[3]}`
      : color;
    if (hex.length >= 7) {
      const r = Number.parseInt(hex.slice(1, 3), 16);
      const g = Number.parseInt(hex.slice(3, 5), 16);
      const b = Number.parseInt(hex.slice(5, 7), 16);
      return `rgba(${r}, ${g}, ${b}, ${op})`;
    }
  }
  return color;
}

export function resolveGradientCss(grad, theme = {}) {
  if (!grad || typeof grad !== "object") return null;
  const stops = Array.isArray(grad.stops) ? grad.stops : [];
  if (stops.length === 0) return null;
  const baseOp = grad.opacity !== undefined ? Number(grad.opacity) : 1;
  const formatted = stops
    .map((s) => {
      const base = resolveColor(s.color, theme) || "#000000";
      const stOp = s.opacity !== undefined ? Number(s.opacity) * baseOp : baseOp;
      const c = applyOpacityToHex(base, stOp);
      const pos = s.pos !== undefined ? s.pos : s.position ?? s.offset;
      if (pos === undefined || pos === null) return c;
      const pct = Number(pos) <= 1 ? `${Math.round(Number(pos) * 100)}%` : `${pos}%`;
      return `${c} ${pct}`;
    })
    .join(", ");
  if (grad.gradientType === "radial" || grad.type === "radial") {
    return `radial-gradient(circle, ${formatted})`;
  }
  // PPTD/OOXML angle: 0° = left-to-right, 90° = top-to-bottom => CSS = (angle + 90) % 360
  const rawAngle = Number.isFinite(Number(grad.angle)) ? Number(grad.angle) : 0;
  const cssAngle = (rawAngle + 90) % 360;
  return `linear-gradient(${cssAngle}deg, ${formatted})`;
}

function normalizeFitMode(fit) {
  if (!fit) return "cover";
  if (typeof fit === "string") return fit;
  if (typeof fit === "object" && typeof fit.mode === "string") return fit.mode;
  return "cover";
}

export function resolveFillCss(fill, theme = {}, resolveAssetUrl) {
  if (!fill) return null;
  if (typeof fill === "string") return resolveColor(fill, theme);
  if (typeof fill !== "object") return null;
  if (fill.type === "none") return "transparent";
  if (fill.type === "solid" || (!fill.type && fill.color)) {
    const base = resolveColor(fill.color, theme);
    if (!base) return null;
    if (fill.opacity !== undefined && Number(fill.opacity) < 1 && base.startsWith("#")) {
      const hex = base.length === 4
        ? `#${base[1]}${base[1]}${base[2]}${base[2]}${base[3]}${base[3]}`
        : base;
      const r = Number.parseInt(hex.slice(1, 3), 16);
      const g = Number.parseInt(hex.slice(3, 5), 16);
      const b = Number.parseInt(hex.slice(5, 7), 16);
      return `rgba(${r}, ${g}, ${b}, ${Number(fill.opacity)})`;
    }
    return base;
  }
  if (fill.type === "linear" || fill.type === "radial" || fill.type === "gradient") {
    return resolveGradientCss(fill.gradient || fill, theme);
  }
  if (fill.type === "image" && (fill.src || fill.image)) {
    const src = resolveAssetUrl ? resolveAssetUrl(fill.src || fill.image) : fill.src || fill.image;
    if (!src) return null;
    const mode = normalizeFitMode(fill.fit);
    const bgSize = mode === "contain" ? "contain" : mode === "fill" ? "100% 100%" : "cover";
    return `url("${src}") center / ${bgSize} no-repeat`;
  }
  return null;
}

export const BUILTIN_LAYER_STYLES = {
  layerTitle: { fontSize: 24, bold: true, color: "$text", lineHeight: 1.2 },
  layerViewpoint: { fontSize: 16, bold: true, color: "$primary", lineHeight: 1.25 },
  layerLabel: { fontSize: 13, bold: true, color: "$primary", lineHeight: 1.25 },
  layerBody: { fontSize: 12, bold: false, color: "$text", lineHeight: 1.3 },
  layerNote: { fontSize: 9.5, bold: false, color: "$muted", lineHeight: 1.25 },
};

export const ROLE_TO_LAYER_STYLE = {
  title: "layerTitle",
  viewpoint: "layerViewpoint",
  label: "layerLabel",
  body: "layerBody",
  note: "layerNote",
};

export function resolveTextStyle(spec, theme = {}) {
  const merged = {};
  const roleRaw = spec.role || spec.content?.role;
  if (typeof roleRaw === "string") {
    const layerKey = ROLE_TO_LAYER_STYLE[roleRaw.trim().toLowerCase()];
    if (layerKey) {
      Object.assign(merged, BUILTIN_LAYER_STYLES[layerKey] || {});
      Object.assign(merged, theme?.textStyles?.[layerKey] || {});
    }
  }
  for (const styleRef of [spec.style, spec.content?.style]) {
    if (typeof styleRef === "string") {
      const key = styleRef.startsWith("$") ? styleRef.slice(1) : styleRef;
      Object.assign(merged, BUILTIN_LAYER_STYLES[key] || {});
      Object.assign(merged, theme?.textStyles?.[key] || {});
    } else if (styleRef && typeof styleRef === "object") {
      Object.assign(merged, styleRef);
    }
  }
  for (const prop of [
    "fontFamily",
    "fontSize",
    "color",
    "bold",
    "italic",
    "underline",
    "align",
    "vAlign",
    "lineHeight",
    "letterSpacing",
    "fontWeight",
    "wrap",
  ]) {
    if (spec[prop] !== undefined) merged[prop] = spec[prop];
    if (spec.content?.[prop] !== undefined) merged[prop] = spec.content[prop];
  }
  return merged;
}

const SAFE_INLINE_STYLE_PROPS = new Set([
  "color",
  "background-color",
  "font-size",
  "font-weight",
  "font-style",
  "font-family",
  "text-decoration",
  "letter-spacing",
  "line-height",
  "opacity",
  "vertical-align",
]);

export function sanitizeInlineStyle(rawStyle, theme = {}) {
  const safeParts = [];
  for (const decl of String(rawStyle || "").split(";")) {
    const colon = decl.indexOf(":");
    if (colon === -1) continue;
    const prop = decl.slice(0, colon).trim().toLowerCase();
    if (!SAFE_INLINE_STYLE_PROPS.has(prop)) continue;
    let val = decl.slice(colon + 1).trim();
    if (!val || /url\s*\(|expression\s*\(|@import|javascript:/i.test(val)) continue;
    val = val.replace(/\$[a-zA-Z0-9_-]+/g, (tok) => resolveColor(tok, theme) || tok);
    safeParts.push(`${prop}:${val}`);
  }
  return safeParts.join(";");
}

export function sanitizeRichHtml(rawHtml, theme = {}) {
  const html = String(rawHtml ?? "");
  // Convert basic markdown-ish newlines if no HTML block tags present
  const hasTags = /<(?:p|div|ul|ol|li|span|br|strong|em|b|i|u|s|a|sup|sub|h[1-6])\b/i.test(html);
  const prepared = hasTags ? html : escapeHtml(html).replaceAll("\n", "<br/>");

  const template = document.createElement("template");
  template.innerHTML = prepared;

  const allowedTags = new Set([
    "P", "DIV", "SPAN", "BR", "STRONG", "B", "EM", "I", "U", "S",
    "UL", "OL", "LI", "SUP", "SUB", "A", "H1", "H2", "H3", "H4", "CODE",
  ]);

  function cleanNode(node) {
    for (const child of [...node.childNodes]) {
      if (child.nodeType === Node.ELEMENT_NODE) {
        if (!allowedTags.has(child.tagName)) {
          child.replaceWith(document.createTextNode(child.textContent || ""));
          continue;
        }
        for (const attr of [...child.attributes]) {
          const name = attr.name.toLowerCase();
          if (name === "style") {
            const fixedStyle = sanitizeInlineStyle(attr.value, theme);
            if (fixedStyle) child.setAttribute("style", fixedStyle);
            else child.removeAttribute("style");
          } else if (name === "href" && child.tagName === "A") {
            const href = attr.value.trim();
            if (/^javascript:/i.test(href)) child.removeAttribute("href");
          } else {
            child.removeAttribute(attr.name);
          }
        }
        cleanNode(child);
      }
    }
  }

  cleanNode(template.content);
  return template.innerHTML;
}

function escapeHtml(str) {
  return String(str)
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;");
}

function applyCommonBoxStyle(el, spec, theme) {
  const bounds = Array.isArray(spec.bounds) ? spec.bounds : [0, 0, 100, 40];
  const [x = 0, y = 0, w = 100, h = 40] = bounds.map(Number);

  el.style.position = "absolute";
  el.style.left = `${x}px`;
  el.style.top = `${y}px`;
  el.style.width = `${Math.max(1, w)}px`;
  el.style.height = `${Math.max(1, h)}px`;
  el.style.boxSizing = "border-box";

  const transforms = [];
  if (spec.rotation) transforms.push(`rotate(${Number(spec.rotation)}deg)`);
  if (spec.flip === "horizontal" || spec.flipH) transforms.push("scaleX(-1)");
  if (spec.flip === "vertical" || spec.flipV) transforms.push("scaleY(-1)");
  if (spec.flip === "both") transforms.push("scale(-1, -1)");
  if (transforms.length > 0) el.style.transform = transforms.join(" ");

  if (spec.opacity !== undefined && Number(spec.opacity) < 1) {
    el.style.opacity = String(Number(spec.opacity));
  }
  if (spec.backdropBlur !== undefined && Number(spec.backdropBlur) > 0) {
    const blurPx = `${Number(spec.backdropBlur)}px`;
    el.style.backdropFilter = `blur(${blurPx})`;
    el.style.webkitBackdropFilter = `blur(${blurPx})`;
  }

  if (spec.shadow && typeof spec.shadow === "object") {
    const dx = Number(spec.shadow.offsetX ?? spec.shadow.dx ?? 0);
    const dy = Number(spec.shadow.offsetY ?? spec.shadow.dy ?? 4);
    const blur = Number(spec.shadow.blur ?? 12);
    const color = resolveColor(spec.shadow.color, theme) || "rgba(15, 23, 42, 0.16)";
    el.style.boxShadow = `${dx}px ${dy}px ${blur}px ${color}`;
  }
}

function applyBorder(el, border, theme) {
  if (!border || typeof border !== "object") return;
  const width = Number(border.width ?? border.size ?? 1);
  if (width <= 0) return;
  const color = resolveColor(border.color, theme) || "#CBD5E1";
  const style = border.dash === "dashed" || border.style === "dashed"
    ? "dashed"
    : border.dash === "dotted" || border.style === "dotted"
      ? "dotted"
      : "solid";
  el.style.border = `${width}px ${style} ${color}`;
}

export function resolveFontFamilyCss(fontFamily) {
  const fallback = '"PingFang SC", "Microsoft YaHei", "Inter", system-ui, sans-serif';
  if (!fontFamily) return fallback;
  if (typeof fontFamily === "object") {
    const names = [fontFamily.latin, fontFamily.ea]
      .filter((v) => typeof v === "string" && v.trim())
      .map((v) => `"${v.trim().replaceAll('"', "")}"`);
    return names.length ? `${names.join(", ")}, ${fallback}` : fallback;
  }
  const clean = String(fontFamily).trim().replaceAll('"', "");
  return clean ? `"${clean}", ${fallback}` : fallback;
}

function renderRichTextInner(spec, theme, container) {
  const style = resolveTextStyle(spec, theme);
  const content = spec.content && typeof spec.content === "object" ? spec.content : {};
  const rawText = content.text ?? spec.text ?? "";

  container.className = "pptd-text-inner";
  container.style.width = "100%";
  container.style.height = "100%";
  container.style.display = "flex";
  container.style.flexDirection = "column";
  container.style.overflow = "visible";

  const rawAlign = style.align ?? content.align ?? "left";
  const hAlign = Array.isArray(rawAlign) ? rawAlign[0] || "left" : rawAlign;
  const vAlign = Array.isArray(rawAlign)
    ? rawAlign[1] || style.vAlign || content.vAlign || "top"
    : style.vAlign || content.vAlign || "top";

  container.style.justifyContent =
    vAlign === "middle" || vAlign === "center"
      ? "center"
      : vAlign === "bottom"
        ? "flex-end"
        : "flex-start";
  container.style.textAlign = hAlign;
  if (style.wrap === false) {
    container.style.whiteSpace = "nowrap";
  }

  const fontSize = Number(style.fontSize ?? 14);
  container.style.fontSize = `${fontSize}px`;
  container.style.fontFamily = resolveFontFamilyCss(style.fontFamily);
  container.style.lineHeight = String(style.lineHeight ?? 1.35);
  if (style.bold || style.fontWeight === "bold" || Number(style.fontWeight) >= 600) {
    container.style.fontWeight = "700";
  }
  if (style.italic) container.style.fontStyle = "italic";
  if (style.underline) container.style.textDecoration = "underline";
  if (style.letterSpacing) container.style.letterSpacing = `${style.letterSpacing}px`;

  if (content.textDirection === "vertical" || spec.textDirection === "vertical") {
    container.style.writingMode = "vertical-rl";
    container.style.alignItems = "center";
  }

  const textColor = resolveColor(style.color, theme) || resolveColor("$text", theme) || "#0F172A";
  container.style.color = textColor;

  if (content.gradient) {
    const gradCss = resolveGradientCss(content.gradient, theme);
    if (gradCss) {
      container.style.background = gradCss;
      container.style.webkitBackgroundClip = "text";
      container.style.backgroundClip = "text";
      container.style.webkitTextFillColor = "transparent";
    }
  }
  if (content.shadow) {
    const dx = Number(content.shadow.offsetX ?? 0);
    const dy = Number(content.shadow.offsetY ?? 2);
    const blur = Number(content.shadow.blur ?? 4);
    const col = resolveColor(content.shadow.color, theme) || "rgba(0,0,0,0.28)";
    container.style.textShadow = `${dx}px ${dy}px ${blur}px ${col}`;
  }

  const padding = spec.padding;
  if (Array.isArray(padding) && padding.length === 4) {
    container.style.padding = `${padding[0]}px ${padding[1]}px ${padding[2]}px ${padding[3]}px`;
  } else if (typeof padding === "number") {
    container.style.padding = `${padding}px`;
  }

  const contentNode = document.createElement("div");
  contentNode.className = "pptd-rich-html";
  contentNode.innerHTML = sanitizeRichHtml(rawText, theme);
  container.appendChild(contentNode);
}

function renderShape(el, spec, theme, resolveAssetUrl) {
  const bounds = Array.isArray(spec.bounds) ? spec.bounds : [0, 0, 100, 100];
  const [, , w = 100, h = 100] = bounds.map(Number);
  const geom = spec.shapeName || spec.geometry || spec.shape || "rect";
  const fillCss = resolveFillCss(spec.fill, theme, resolveAssetUrl);
  const strokeColor = resolveColor(spec.border?.color ?? spec.stroke?.color, theme);
  const strokeWidth = Number(spec.border?.width ?? spec.stroke?.width ?? 0);

  if ((geom === "custom" || spec.customPath || spec.svgPath) && (spec.path || spec.customPath || spec.svgPath)) {
    const pathData = String(spec.path || spec.customPath || spec.svgPath);
    const vb = Array.isArray(spec.viewBox) && spec.viewBox.length === 4
      ? spec.viewBox.join(" ")
      : `0 0 ${Math.max(1, w)} ${Math.max(1, h)}`;
    const svg = document.createElementNS("http://www.w3.org/2000/svg", "svg");
    svg.setAttribute("viewBox", vb);
    svg.setAttribute("preserveAspectRatio", "none");
    svg.style.width = "100%";
    svg.style.height = "100%";
    svg.style.display = "block";
    const path = document.createElementNS("http://www.w3.org/2000/svg", "path");
    path.setAttribute("d", pathData);
    path.setAttribute("fill", fillCss && !fillCss.startsWith("url") && !fillCss.includes("gradient") ? fillCss : resolveColor(spec.fill?.stops?.[0]?.color, theme) || "#3B82F6");
    if (strokeWidth > 0 && strokeColor) {
      path.setAttribute("stroke", strokeColor);
      path.setAttribute("stroke-width", String(strokeWidth));
    }
    svg.appendChild(path);
    el.appendChild(svg);
  } else {
    const svgPolygons = {
      triangle: "50,0 100,100 0,100",
      diamond: "50,0 100,50 50,100 0,50",
      pentagon: "50,0 100,38 82,100 18,100 0,38",
      hexagon: "25,0 75,0 100,50 75,100 25,100 0,50",
      parallelogram: "18,0 100,0 82,100 0,100",
      rightArrow: "0,28 65,28 65,0 100,50 65,100 65,72 0,72",
      leftArrow: "100,28 35,28 35,0 0,50 35,100 35,72 100,72",
      chevron: "0,0 76,0 100,50 76,100 0,100 24,50",
      star5: "50,0 61,35 98,35 68,57 79,91 50,70 21,91 32,57 2,35 39,35",
    };

    if (svgPolygons[geom]) {
      const svg = document.createElementNS("http://www.w3.org/2000/svg", "svg");
      svg.setAttribute("viewBox", "0 0 100 100");
      svg.setAttribute("preserveAspectRatio", "none");
      svg.style.width = "100%";
      svg.style.height = "100%";
      svg.style.position = "absolute";
      svg.style.inset = "0";
      const poly = document.createElementNS("http://www.w3.org/2000/svg", "polygon");
      poly.setAttribute("points", svgPolygons[geom]);
      poly.setAttribute("fill", fillCss && !fillCss.includes("gradient") ? fillCss : resolveColor(spec.fill?.stops?.[0]?.color, theme) || "#E2E8F0");
      if (strokeWidth > 0 && strokeColor) {
        poly.setAttribute("stroke", strokeColor);
        poly.setAttribute("stroke-width", String(strokeWidth));
      }
      svg.appendChild(poly);
      el.appendChild(svg);
    } else {
      if (fillCss) el.style.background = fillCss;
      applyBorder(el, spec.border || spec.stroke, theme);
      if (geom === "ellipse" || geom === "oval" || geom === "circle") {
        el.style.borderRadius = "50%";
      } else if (geom === "roundRect" || spec.borderRadius !== undefined) {
        const rawAdj = Number(spec.adjustments?.[0] ?? 0.12);
        const factor = rawAdj > 1 ? rawAdj / 100000 : rawAdj;
        const rad = spec.borderRadius !== undefined
          ? Number(spec.borderRadius)
          : Math.min(w, h) * factor;
        el.style.borderRadius = `${Math.max(0, rad)}px`;
      }
    }
  }

  if (spec.content?.text || spec.text) {
    const inner = document.createElement("div");
    inner.style.position = "relative";
    inner.style.zIndex = "1";
    renderRichTextInner(spec, theme, inner);
    el.appendChild(inner);
  }
}

function renderLine(el, spec, theme) {
  const bounds = Array.isArray(spec.bounds) ? spec.bounds : [0, 0, 100, 4];
  const [, , w = 100, h = 4] = bounds.map(Number);
  const stroke = spec.stroke || spec.border || {};
  const color = resolveColor(stroke.color ?? spec.color, theme) || "#64748B";
  const width = Math.max(1, Number(stroke.width ?? spec.width ?? 1.5));

  const svg = document.createElementNS("http://www.w3.org/2000/svg", "svg");
  const effW = Math.max(1, w);
  const effH = Math.max(1, h);
  const vb = Array.isArray(spec.viewBox) && spec.viewBox.length === 4
    ? spec.viewBox.join(" ")
    : `0 0 ${effW} ${effH}`;
  svg.setAttribute("viewBox", vb);
  svg.setAttribute("preserveAspectRatio", "none");
  svg.style.display = "block";
  svg.style.width = "100%";
  svg.style.height = "100%";
  svg.style.overflow = "visible";
  el.style.lineHeight = "0";
  el.style.fontSize = "0";

  const markerId = `arrow-${Math.random().toString(36).slice(2, 8)}`;
  if (spec.endArrow || spec.startArrow) {
    const defs = document.createElementNS("http://www.w3.org/2000/svg", "defs");
    const marker = document.createElementNS("http://www.w3.org/2000/svg", "marker");
    marker.setAttribute("id", markerId);
    marker.setAttribute("markerWidth", "8");
    marker.setAttribute("markerHeight", "8");
    marker.setAttribute("refX", "6");
    marker.setAttribute("refY", "3");
    marker.setAttribute("orient", "auto");
    const poly = document.createElementNS("http://www.w3.org/2000/svg", "polygon");
    poly.setAttribute("points", "0 0, 8 3, 0 6");
    poly.setAttribute("fill", color);
    marker.appendChild(poly);
    defs.appendChild(marker);
    svg.appendChild(defs);
  }

  let shape;
  if (spec.path) {
    shape = document.createElementNS("http://www.w3.org/2000/svg", "path");
    shape.setAttribute("d", String(spec.path));
  } else if (Array.isArray(spec.points) && spec.points.length >= 2) {
    shape = document.createElementNS("http://www.w3.org/2000/svg", "polyline");
    shape.setAttribute("points", spec.points.map((p) => `${p[0]},${p[1]}`).join(" "));
  } else if (w <= 2 && h > 2) {
    shape = document.createElementNS("http://www.w3.org/2000/svg", "line");
    shape.setAttribute("x1", String(effW / 2));
    shape.setAttribute("y1", "0");
    shape.setAttribute("x2", String(effW / 2));
    shape.setAttribute("y2", String(effH));
  } else {
    shape = document.createElementNS("http://www.w3.org/2000/svg", "line");
    shape.setAttribute("x1", "0");
    shape.setAttribute("y1", String(effH / 2));
    shape.setAttribute("x2", String(effW));
    shape.setAttribute("y2", String(effH / 2));
  }

  shape.setAttribute("fill", "none");
  shape.setAttribute("stroke", color);
  shape.setAttribute("stroke-width", String(width));
  if (stroke.dash === "dashed" || spec.dash === "dashed") {
    shape.setAttribute("stroke-dasharray", `${width * 4} ${width * 2.5}`);
  } else if (stroke.dash === "dotted" || spec.dash === "dotted") {
    shape.setAttribute("stroke-dasharray", `${width} ${width * 2}`);
  }
  if (spec.endArrow && spec.endArrow !== "none") {
    shape.setAttribute("marker-end", `url(#${markerId})`);
  }
  if (spec.startArrow && spec.startArrow !== "none") {
    shape.setAttribute("marker-start", `url(#${markerId})`);
  }
  svg.appendChild(shape);
  el.appendChild(svg);
}

const svgTextRegistry = new Map();

export function registerSvgText(src, rawSvg) {
  const key = String(src || "").trim();
  if (!key) return;
  svgTextRegistry.set(key, rawSvg === null ? null : String(rawSvg));
}

export function getRegisteredSvgText(src) {
  const key = String(src || "").trim();
  if (!key) return undefined;
  return svgTextRegistry.has(key) ? svgTextRegistry.get(key) : undefined;
}

export function substituteSvgTokens(rawSvg, theme = {}) {
  return String(rawSvg || "").replace(/\$[A-Za-z_][A-Za-z0-9_-]*/g, (tok) => resolveColor(tok, theme) || tok);
}

function renderImage(el, spec, theme, options = {}) {
  const resolveAssetUrl = typeof options === "function" ? options : options.resolveAssetUrl;
  el.style.overflow = "hidden";
  if (spec.borderRadius) el.style.borderRadius = `${Number(spec.borderRadius)}px`;
  if (spec.cropShape === "ellipse" || spec.cropShape === "circle") {
    el.style.borderRadius = "50%";
  }
  applyBorder(el, spec.border, theme);

  const rawSrc = String(spec.src || "").trim();
  let src = resolveAssetUrl ? resolveAssetUrl(rawSrc) : rawSrc;
  if (rawSrc && /\.svg(?:[?#].*)?$/i.test(rawSrc) && !rawSrc.startsWith("data:")) {
    const cachedSvg = getRegisteredSvgText(rawSrc);
    if (typeof cachedSvg === "string") {
      const themedSvg = substituteSvgTokens(cachedSvg, theme);
      src = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(themedSvg)}`;
    } else if (cachedSvg === undefined) {
      options.onSvgMissing?.(rawSrc);
    }
  }

  if (!src) {
    el.classList.add("pptd-image-missing");
    el.textContent = spec.src ? `图片未加载: ${spec.src}` : "空图片";
    return;
  }

  const img = document.createElement("img");
  img.src = src;
  img.alt = spec.alt || "";
  img.draggable = false;
  img.style.width = "100%";
  img.style.height = "100%";
  img.style.display = "block";
  const fit = normalizeFitMode(spec.fit);
  img.style.objectFit = fit === "contain" ? "contain" : fit === "fill" ? "fill" : "cover";
  el.appendChild(img);
}

function renderTable(el, spec, theme) {
  const table = document.createElement("table");
  table.className = "pptd-table";
  table.style.width = "100%";
  table.style.height = "100%";
  table.style.borderCollapse = "collapse";
  table.style.tableLayout = "fixed";

  let styleCfg = {};
  if (typeof spec.style === "string") {
    const key = spec.style.startsWith("$") ? spec.style.slice(1) : spec.style;
    styleCfg = theme?.tableStyles?.[key] || {};
  } else if (spec.style && typeof spec.style === "object") {
    styleCfg = spec.style;
  }

  const rows = Array.isArray(spec.rows) ? spec.rows : [];
  const colWidths = Array.isArray(spec.columnWidths)
    ? spec.columnWidths
    : Array.isArray(spec.colWidths)
      ? spec.colWidths
      : [];
  if (colWidths.length > 0) {
    const colgroup = document.createElement("colgroup");
    const total = colWidths.reduce((a, b) => a + Number(b || 0), 0) || 1;
    for (const cw of colWidths) {
      const col = document.createElement("col");
      col.style.width = `${(Number(cw) / total) * 100}%`;
      colgroup.appendChild(col);
    }
    table.appendChild(colgroup);
  }

  const tbody = document.createElement("tbody");
  rows.forEach((row, rIdx) => {
    const tr = document.createElement("tr");
    const cells = Array.isArray(row) ? row : row?.cells || [];
    cells.forEach((cell, cIdx) => {
      const cellObj = cell && typeof cell === "object" ? cell : { text: cell };
      if (cellObj.merged) return;
      const td = document.createElement(rIdx === 0 ? "th" : "td");
      td.dataset.rowIdx = String(rIdx);
      td.dataset.colIdx = String(cIdx);
      if (cellObj.rowSpan > 1) td.rowSpan = cellObj.rowSpan;
      if (cellObj.colSpan > 1) td.colSpan = cellObj.colSpan;

      // Apply table style layers
      const layers = [styleCfg.cellStyle];
      if (Array.isArray(styleCfg.bodyStyles) && rIdx > 0 && styleCfg.bodyStyles.length > 0) {
        layers.push(styleCfg.bodyStyles[(rIdx - 1) % styleCfg.bodyStyles.length]);
      }
      if (cIdx === 0 && styleCfg.firstColumnStyle) layers.push(styleCfg.firstColumnStyle);
      if (cIdx === cells.length - 1 && styleCfg.lastColumnStyle) layers.push(styleCfg.lastColumnStyle);
      if (rIdx === 0 && styleCfg.firstRowStyle) layers.push(styleCfg.firstRowStyle);
      if (rIdx === rows.length - 1 && styleCfg.lastRowStyle) layers.push(styleCfg.lastRowStyle);
      layers.push(cellObj);

      let bg = null;
      let color = null;
      let fontSize = 11.5;
      let bold = rIdx === 0;
      let align = "left";
      for (const layer of layers) {
        if (!layer || typeof layer !== "object") continue;
        if (layer.fill) bg = resolveFillCss(layer.fill, theme) || bg;
        const ts = layer.textStyle || layer;
        if (ts.color) color = resolveColor(ts.color, theme) || color;
        if (ts.fontSize) fontSize = Number(ts.fontSize);
        if (ts.bold !== undefined) bold = Boolean(ts.bold);
        if (ts.align) align = ts.align;
      }

      if (bg) td.style.background = bg;
      td.style.color = color || resolveColor("$text", theme) || "#0F172A";
      td.style.fontSize = `${fontSize}px`;
      td.style.fontWeight = bold ? "600" : "400";
      td.style.textAlign = align;
      td.style.padding = "5px 8px";
      td.style.borderBottom = `1px solid ${resolveColor("$border", theme) || "#E2E8F0"}`;
      if (rIdx === 0) {
        td.style.borderBottom = `1.5px solid ${resolveColor("$primary", theme) || "#1E3A8A"}`;
      }

      const rawCellText = cellObj.content?.text ?? cellObj.text ?? "";
      td.innerHTML = sanitizeRichHtml(rawCellText, theme);
      tr.appendChild(td);
    });
    tbody.appendChild(tr);
  });

  table.appendChild(tbody);
  el.appendChild(table);
}

function resolveSeriesColor(seriesSpec, theme, fallbackColor) {
  if (!seriesSpec || typeof seriesSpec !== "object") return fallbackColor;
  const raw =
    (typeof seriesSpec.fill === "string" ? seriesSpec.fill : null) ??
    seriesSpec.fill?.color ??
    seriesSpec.lineColor ??
    seriesSpec.areaColor ??
    seriesSpec.color;
  return resolveColor(raw, theme) || fallbackColor;
}

function renderChart(el, spec, theme) {
  const bounds = Array.isArray(spec.bounds) ? spec.bounds : [0, 0, 420, 260];
  const [, , w = 420, h = 260] = bounds.map(Number);
  const series = Array.isArray(spec.series) ? spec.series : [];
  const primarySeries = series[0] || {};
  const rawType = String(primarySeries.type || spec.chartType || spec.kind || "bar").toLowerCase();
  const innerRadiusRatio = Number(primarySeries.innerRadius ?? spec.innerRadius ?? 0);
  const chartType = rawType === "pie" && innerRadiusRatio > 0 ? "doughnut" : rawType;

  el.classList.add("pptd-chart-box");
  const titleText = typeof spec.title === "string" ? spec.title : spec.title?.text || "";
  const cols = spec.data?.cols || [];
  const rows = spec.data?.rows || [];

  const textCol = resolveColor("$text", theme) || "#0F172A";
  const mutedCol = resolveColor("$muted", theme) || "#64748B";
  const borderCol = resolveColor("$border", theme) || "#E2E8F0";

  const svg = document.createElementNS("http://www.w3.org/2000/svg", "svg");
  svg.setAttribute("viewBox", `0 0 ${w} ${h}`);
  svg.style.width = "100%";
  svg.style.height = "100%";
  svg.style.display = "block";

  const topPad = titleText ? 34 : 16;
  if (titleText) {
    const titleEl = document.createElementNS("http://www.w3.org/2000/svg", "text");
    titleEl.setAttribute("x", "12");
    titleEl.setAttribute("y", "22");
    titleEl.setAttribute("font-size", "13");
    titleEl.setAttribute("font-weight", "700");
    titleEl.setAttribute("fill", textCol);
    titleEl.textContent = titleText;
    svg.appendChild(titleEl);
  }

  // Extract tabular categories & numeric series using PPTD v2 encode fields
  const catField = primarySeries.encode?.category ?? primarySeries.encode?.x;
  const catIdx = catField && cols.includes(catField) ? cols.indexOf(catField) : 0;
  const valColIndices = series.length > 0
    ? series
        .map((s) => {
          const yField = s.encode?.value ?? s.encode?.y ?? s.y;
          const idx = yField && cols.includes(yField) ? cols.indexOf(yField) : -1;
          return idx >= 0 ? idx : Math.min(1, Math.max(0, cols.length - 1));
        })
    : cols.length > 1
      ? cols.slice(1).map((_, i) => i + 1)
      : [];

  if (
    rows.length > 0 &&
    valColIndices.length > 0 &&
    ["bar", "column", "col", "line", "area", "pie", "doughnut"].includes(chartType)
  ) {
    const categories = rows.map((r) => String(r[catIdx] ?? ""));
    const seriesValues = valColIndices.map((ci) => rows.map((r) => Number(r[ci] ?? 0)));

    if (chartType === "pie" || chartType === "doughnut") {
      const vals = seriesValues[0];
      const total = vals.reduce((a, b) => a + Math.max(0, b), 0) || 1;
      const cx = w * 0.36;
      const cy = topPad + (h - topPad) * 0.5;
      const radius = Math.min(w * 0.28, (h - topPad) * 0.42);
      const innerR = chartType === "doughnut"
        ? radius * Math.min(0.82, Math.max(0.28, innerRadiusRatio || 0.52))
        : 0;
      const slicePalette = Array.isArray(primarySeries.fill) && primarySeries.fill.length > 0
        ? primarySeries.fill.map((c, idx) => resolveColor(c, theme) || CHART_PALETTE[idx % CHART_PALETTE.length])
        : CHART_PALETTE;
      let startAngle = -Math.PI / 2;

      vals.forEach((v, i) => {
        const sweep = (Math.max(0, v) / total) * Math.PI * 2;
        const endAngle = startAngle + sweep;
        const x1 = cx + radius * Math.cos(startAngle);
        const y1 = cy + radius * Math.sin(startAngle);
        const x2 = cx + radius * Math.cos(endAngle);
        const y2 = cy + radius * Math.sin(endAngle);
        const large = sweep > Math.PI ? 1 : 0;
        let d;
        if (innerR > 0) {
          const ix1 = cx + innerR * Math.cos(endAngle);
          const iy1 = cy + innerR * Math.sin(endAngle);
          const ix2 = cx + innerR * Math.cos(startAngle);
          const iy2 = cy + innerR * Math.sin(startAngle);
          d = `M ${x1} ${y1} A ${radius} ${radius} 0 ${large} 1 ${x2} ${y2} L ${ix1} ${iy1} A ${innerR} ${innerR} 0 ${large} 0 ${ix2} ${iy2} Z`;
        } else {
          d = `M ${cx} ${cy} L ${x1} ${y1} A ${radius} ${radius} 0 ${large} 1 ${x2} ${y2} Z`;
        }
        const sliceCol = slicePalette[i % slicePalette.length];
        const path = document.createElementNS("http://www.w3.org/2000/svg", "path");
        path.setAttribute("d", d);
        path.setAttribute("fill", sliceCol);
        svg.appendChild(path);

        // Legend item
        const ly = topPad + 22 + i * 20;
        if (ly < h - 8) {
          const dot = document.createElementNS("http://www.w3.org/2000/svg", "rect");
          dot.setAttribute("x", String(w * 0.66));
          dot.setAttribute("y", String(ly - 8));
          dot.setAttribute("width", "9");
          dot.setAttribute("height", "9");
          dot.setAttribute("rx", "2");
          dot.setAttribute("fill", sliceCol);
          svg.appendChild(dot);

          const lbl = document.createElementNS("http://www.w3.org/2000/svg", "text");
          lbl.setAttribute("x", String(w * 0.66 + 14));
          lbl.setAttribute("y", String(ly));
          lbl.setAttribute("font-size", "10.5");
          lbl.setAttribute("fill", mutedCol);
          lbl.textContent = `${categories[i]} (${Math.round((v / total) * 100)}%)`;
          svg.appendChild(lbl);
        }
        startAngle = endAngle;
      });
    } else {
      const leftPad = 42;
      const rightPad = 16;
      const bottomPad = 28;
      const plotW = Math.max(40, w - leftPad - rightPad);
      const plotH = Math.max(40, h - topPad - bottomPad);
      const maxVal = Math.max(1, ...seriesValues.flat().map((v) => Math.abs(v)));

      // Horizontal subtle gridlines
      for (let g = 0; g <= 4; g += 1) {
        const gy = topPad + (plotH * g) / 4;
        const line = document.createElementNS("http://www.w3.org/2000/svg", "line");
        line.setAttribute("x1", String(leftPad));
        line.setAttribute("x2", String(leftPad + plotW));
        line.setAttribute("y1", String(gy));
        line.setAttribute("y2", String(gy));
        line.setAttribute("stroke", borderCol);
        line.setAttribute("stroke-width", "1");
        svg.appendChild(line);
      }

      const slotW = plotW / Math.max(1, categories.length);
      seriesValues.forEach((vals, sIdx) => {
        const col = resolveSeriesColor(
          series[sIdx],
          theme,
          CHART_PALETTE[sIdx % CHART_PALETTE.length],
        );

        if (chartType === "line" || chartType === "area") {
          const pts = vals.map((v, i) => [
            leftPad + i * slotW + slotW / 2,
            topPad + plotH - (Math.max(0, v) / maxVal) * plotH,
          ]);
          if (chartType === "area") {
            const areaPts = [
              `${pts[0][0]},${topPad + plotH}`,
              ...pts.map((p) => `${p[0]},${p[1]}`),
              `${pts[pts.length - 1][0]},${topPad + plotH}`,
            ].join(" ");
            const poly = document.createElementNS("http://www.w3.org/2000/svg", "polygon");
            poly.setAttribute("points", areaPts);
            poly.setAttribute("fill", col);
            poly.setAttribute("fill-opacity", "0.18");
            svg.appendChild(poly);
          }
          const pl = document.createElementNS("http://www.w3.org/2000/svg", "polyline");
          pl.setAttribute("points", pts.map((p) => `${p[0]},${p[1]}`).join(" "));
          pl.setAttribute("fill", "none");
          pl.setAttribute("stroke", col);
          pl.setAttribute("stroke-width", "2.2");
          svg.appendChild(pl);
          for (const [px, py] of pts) {
            const c = document.createElementNS("http://www.w3.org/2000/svg", "circle");
            c.setAttribute("cx", String(px));
            c.setAttribute("cy", String(py));
            c.setAttribute("r", "3");
            c.setAttribute("fill", col);
            svg.appendChild(c);
          }
        } else {
          const groupW = slotW * 0.68;
          const barW = Math.max(4, groupW / seriesValues.length - 2);
          vals.forEach((v, i) => {
            const bh = (Math.max(0, v) / maxVal) * plotH;
            const bx = leftPad + i * slotW + (slotW - groupW) / 2 + sIdx * (barW + 2);
            const by = topPad + plotH - bh;
            const rect = document.createElementNS("http://www.w3.org/2000/svg", "rect");
            rect.setAttribute("x", String(bx));
            rect.setAttribute("y", String(by));
            rect.setAttribute("width", String(barW));
            rect.setAttribute("height", String(Math.max(1, bh)));
            rect.setAttribute("rx", "2");
            rect.setAttribute("fill", col);
            svg.appendChild(rect);
          });
        }
      });

      categories.forEach((cat, i) => {
        const tx = leftPad + i * slotW + slotW / 2;
        const lbl = document.createElementNS("http://www.w3.org/2000/svg", "text");
        lbl.setAttribute("x", String(tx));
        lbl.setAttribute("y", String(topPad + plotH + 16));
        lbl.setAttribute("text-anchor", "middle");
        lbl.setAttribute("font-size", "10");
        lbl.setAttribute("fill", mutedCol);
        lbl.textContent = cat.length > 8 ? `${cat.slice(0, 7)}…` : cat;
        svg.appendChild(lbl);
      });
    }
    el.appendChild(svg);
    return;
  }

  // Fallback informative badge for advanced statistical charts (sankey / waterfall / heatmap / etc.)
  const badge = document.createElement("div");
  badge.className = "pptd-chart-placeholder";
  badge.innerHTML = `
    <strong>${escapeHtml(titleText || `${chartType.toUpperCase()} 图表`)}</strong>
    <span>类型：${escapeHtml(chartType)} · 数据行：${rows.length}</span>
    <small>导出 PPTX 时由本地 pptd-to-pptx 高清渲染</small>
  `;
  el.appendChild(badge);
}

const iconRegistry = new Map();

export function registerIcons(iconMap) {
  if (!iconMap || typeof iconMap !== "object") return 0;
  let added = 0;
  for (const [key, val] of Object.entries(iconMap)) {
    const norm = String(key || "").trim();
    if (!norm) continue;
    iconRegistry.set(norm, val || null);
    if (val?.name) iconRegistry.set(val.name, val);
    added += 1;
  }
  return added;
}

export function getRegisteredIcon(name) {
  const key = String(name || "").trim();
  if (!key) return undefined;
  return iconRegistry.has(key) ? iconRegistry.get(key) : undefined;
}

function renderIcon(el, spec, theme, options = {}) {
  const iconName = String(spec.iconName || spec.name || spec.icon || "").trim();
  const color =
    resolveColor(spec.fill?.color ?? spec.color, theme) ||
    resolveColor("$primary", theme) ||
    "#2563EB";
  el.style.display = "flex";
  el.style.alignItems = "center";
  el.style.justifyContent = "center";
  el.title = iconName ? `图标: ${iconName}` : "矢量图标";

  const resolved = options.resolveIcon ? options.resolveIcon(iconName) : getRegisteredIcon(iconName);
  if (resolved && Array.isArray(resolved.viewBox) && resolved.path) {
    const [vw = 512, vh = 512] = resolved.viewBox;
    const svg = document.createElementNS("http://www.w3.org/2000/svg", "svg");
    svg.setAttribute("viewBox", `0 0 ${vw} ${vh}`);
    svg.setAttribute("preserveAspectRatio", "xMidYMid meet");
    svg.style.width = "100%";
    svg.style.height = "100%";
    svg.style.display = "block";
    svg.style.overflow = "visible";
    const pathEl = document.createElementNS("http://www.w3.org/2000/svg", "path");
    pathEl.setAttribute("d", resolved.path);
    pathEl.setAttribute("fill", color);
    svg.appendChild(pathEl);
    el.appendChild(svg);
    return;
  }

  if (resolved === undefined && iconName) {
    options.onIconMissing?.(iconName);
  }

  // Fallback subtle placeholder only when offline icon index is unavailable or icon name unknown
  el.style.borderRadius = "6px";
  el.style.border = `1px dashed ${color}66`;
  el.style.background = `${color}14`;
  el.style.color = color;
  el.style.fontSize = "10px";
  el.style.fontWeight = "600";
  const shortName = (iconName || "★").replace(/^(?:fa[srb]?:|fa[srb]?\s+fa-|fa-)/i, "");
  el.textContent = shortName.slice(0, 8);
}

function renderElementNode(rawEl, index, theme, options) {
  const { type, spec } = unwrapElement(rawEl);
  const el = document.createElement("div");
  el.className = `pptd-element pptd-el-${type}`;
  el.dataset.elIndex = String(index);
  el.dataset.elType = type;

  applyCommonBoxStyle(el, spec, theme);

  if (type === "text") {
    const fillCss = resolveFillCss(spec.fill, theme, options.resolveAssetUrl);
    if (fillCss) el.style.background = fillCss;
    applyBorder(el, spec.border, theme);
    if (spec.borderRadius) el.style.borderRadius = `${Number(spec.borderRadius)}px`;
    const inner = document.createElement("div");
    renderRichTextInner(spec, theme, inner);
    el.appendChild(inner);
  } else if (type === "shape") {
    renderShape(el, spec, theme, options.resolveAssetUrl);
  } else if (type === "line") {
    renderLine(el, spec, theme);
  } else if (type === "image") {
    renderImage(el, spec, theme, options);
  } else if (type === "table") {
    renderTable(el, spec, theme);
  } else if (type === "chart") {
    renderChart(el, spec, theme);
  } else if (type === "icon") {
    renderIcon(el, spec, theme, options);
  } else if (type === "group") {
    const children = Array.isArray(spec.elements) ? spec.elements : [];
    const [gx = 0, gy = 0] = Array.isArray(spec.bounds) ? spec.bounds.map(Number) : [0, 0];
    children.forEach((childRaw, childIdx) => {
      const childUnwrapped = unwrapElement(childRaw);
      const childSpec = { ...childUnwrapped.spec };
      if (Array.isArray(childSpec.bounds) && spec.relativeBounds !== true) {
        const [cx, cy, cw, ch] = childSpec.bounds.map(Number);
        // If child coordinates appear absolute (>= group origin), offset relative to group box
        if (cx >= gx && cy >= gy && (gx > 0 || gy > 0)) {
          childSpec.bounds = [cx - gx, cy - gy, cw, ch];
        }
      }
      const childNode = renderElementNode(
        { [childUnwrapped.type]: childSpec },
        `${index}.${childIdx}`,
        theme,
        { ...options, interactive: false },
      );
      el.appendChild(childNode);
    });
  }

  if (options.interactive) {
    if (options.selectedIndex === index) {
      el.classList.add("is-selected");
    }
    el.addEventListener("pointerdown", (event) => {
      if (event.button !== 0) return;
      event.stopPropagation();
      options.onPointerDown?.(event, index, el);
    });
    el.addEventListener("dblclick", (event) => {
      event.stopPropagation();
      options.onDoubleClick?.(event, index, el);
    });
  }

  return el;
}

export function renderSlideToElement(pageObj, manifestObj, options = {}) {
  const size = Array.isArray(manifestObj?.size) && manifestObj.size.length === 2
    ? manifestObj.size.map(Number)
    : [960, 540];
  const [width, height] = size;
  const theme = manifestObj?.theme || {};

  const slide = document.createElement("div");
  slide.className = "pptd-slide-surface";
  slide.style.width = `${width}px`;
  slide.style.height = `${height}px`;
  slide.style.position = "relative";
  slide.style.overflow = "hidden";
  slide.style.background = resolveColor("$bg", theme) || "#FFFFFF";

  const bg = pageObj?.background;
  if (bg) {
    const bgCss = resolveFillCss(bg, theme, options.resolveAssetUrl);
    if (bgCss) slide.style.background = bgCss;
  }

  const elements = Array.isArray(pageObj?.elements) ? pageObj.elements : [];
  elements.forEach((rawEl, index) => {
    const node = renderElementNode(rawEl, index, theme, options);
    slide.appendChild(node);
  });

  return { slide, width, height };
}
