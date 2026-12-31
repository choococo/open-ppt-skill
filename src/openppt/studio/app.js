import {
  assertWritableChangePath,
  basename,
  dirname,
  extractPagePaths,
  joinDeckPath,
  normalizeRelativePath,
  titleFromManifest,
} from "./lib.js";
import { dumpYaml, parseYaml } from "./yaml-lite.js";
import {
  getRegisteredIcon,
  getRegisteredSvgText,
  registerIcons,
  registerSvgText,
  renderSlideToElement,
  unwrapElement,
} from "./renderer.js";
import { createWorkspaceAdapter } from "./adapter.js";

let embedAdapter = null;

const SNAP_THRESHOLD = 6;

function escapeHtml(value) {
  return String(value ?? "")
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#39;");
}

const state = {
  mode: "demo", // "workspace" | "fs-writable" | "fs-readonly" | "demo"
  serverConnected: false,
  engineAvailable: false,
  staticMediaBase: "",
  staticDefaultDeck: null,
  workspaceRoot: null,
  lastWorkspace: null, // { dir, title }
  manifestPath: "demo.pptd",
  manifestText: "",
  manifestObj: null,
  pages: [], // [{ path, content, isJson, obj, dirty }]
  mediaFiles: [],
  currentIndex: 0,
  selectedElIndex: null,
  selectedElIndices: new Set(),
  zoom: "fit",
  actualScale: 1,
  transition: "fade",
  railOpen: true,
  drawerOpen: false,
  presenting: false,
  revision: 1,
  revisions: [],
  aiNotes: [],
  dirty: false,
  undoStack: [],
  redoStack: [],
  fsRootHandle: null,
  fsBaseDir: "",
  fsMediaUrls: new Map(),
  sse: null,
};

const dom = {
  workspaceBody: document.getElementById("workspace-body"),
  openFolder: document.getElementById("open-folder"),
  openDemo: document.getElementById("open-demo"),
  reloadDeck: document.getElementById("reload-deck"),
  docTitle: document.getElementById("document-title"),
  docPath: document.getElementById("document-path"),
  revBadge: document.getElementById("rev-badge"),
  connStatus: document.getElementById("connection-status"),
  connLabel: document.getElementById("connection-label"),
  btnSave: document.getElementById("btn-save"),
  btnPresent: document.getElementById("btn-present"),
  btnExportMenu: document.getElementById("btn-export-menu"),
  exportPopover: document.getElementById("export-popover"),
  btnExport: document.getElementById("btn-export"),
  btnToggleDrawer: document.getElementById("btn-toggle-drawer"),
  btnCloseDrawer: document.getElementById("btn-close-drawer"),
  inspectorDrawer: document.getElementById("inspector-drawer"),
  // Subbar
  btnToggleRail: document.getElementById("btn-toggle-rail"),
  pageCounter: document.getElementById("page-counter"),
  btnUndo: document.getElementById("btn-undo"),
  btnRedo: document.getElementById("btn-redo"),
  btnZoomOut: document.getElementById("btn-zoom-out"),
  btnZoomFit: document.getElementById("btn-zoom-fit"),
  btnZoomIn: document.getElementById("btn-zoom-in"),
  // Contextual Quick Format Bar
  qfBar: document.getElementById("quick-format-bar"),
  qfTag: document.getElementById("qf-tag"),
  qfTextControls: document.getElementById("qf-text-controls"),
  qfFontDec: document.getElementById("qf-font-dec"),
  qfFontVal: document.getElementById("qf-font-val"),
  qfFontInc: document.getElementById("qf-font-inc"),
  qfBold: document.getElementById("qf-bold"),
  qfLayerUp: document.getElementById("qf-layer-up"),
  qfLayerDown: document.getElementById("qf-layer-down"),
  qfAiBtn: document.getElementById("qf-ai-btn"),
  qfMoreBtn: document.getElementById("qf-more-btn"),
  qfDelete: document.getElementById("qf-delete"),
  // Rail & Stage
  slidesList: document.getElementById("slides-list"),
  btnAddSlide: document.getElementById("btn-add-slide"),
  btnDupSlide: document.getElementById("btn-dup-slide"),
  btnMoveUp: document.getElementById("btn-move-up"),
  btnMoveDown: document.getElementById("btn-move-down"),
  btnDelSlide: document.getElementById("btn-del-slide"),
  stageViewport: document.getElementById("stage-viewport"),
  canvasWrapper: document.getElementById("canvas-wrapper"),
  canvasHost: document.getElementById("canvas-host"),
  snapLayer: document.getElementById("snap-layer"),
  selectionOverlay: document.getElementById("selection-overlay"),
  // Floating Pill & Popovers
  addText: document.getElementById("add-text"),
  mediaGalleryGrid: document.getElementById("media-gallery-grid"),
  btnInsertBlankImg: document.getElementById("btn-insert-blank-img"),
  themeSwatchGrid: document.getElementById("theme-swatch-grid"),
  iconSearchInput: document.getElementById("icon-search-input"),
  iconPickerGrid: document.getElementById("icon-picker-grid"),
  // Inspector Drawer Fields
  elementInspector: document.getElementById("element-inspector"),
  pageInspector: document.getElementById("page-inspector"),
  elKindBadge: document.getElementById("el-kind-badge"),
  elLayerUp: document.getElementById("el-layer-up"),
  elLayerDown: document.getElementById("el-layer-down"),
  elDelete: document.getElementById("el-delete"),
  propX: document.getElementById("prop-x"),
  propY: document.getElementById("prop-y"),
  propW: document.getElementById("prop-w"),
  propH: document.getElementById("prop-h"),
  propRot: document.getElementById("prop-rot"),
  propOpacity: document.getElementById("prop-opacity"),
  propTextSection: document.getElementById("prop-text-section"),
  propText: document.getElementById("prop-text"),
  propFontsize: document.getElementById("prop-fontsize"),
  propAlign: document.getElementById("prop-align"),
  propColor: document.getElementById("prop-color"),
  propBold: document.getElementById("prop-bold"),
  propFillSection: document.getElementById("prop-fill-section"),
  propFill: document.getElementById("prop-fill"),
  propRadius: document.getElementById("prop-radius"),
  propImageSection: document.getElementById("prop-image-section"),
  propImgSrc: document.getElementById("prop-img-src"),
  propImgFit: document.getElementById("prop-img-fit"),
  aiNoteInput: document.getElementById("ai-note-input"),
  btnSendAiNote: document.getElementById("btn-send-ai-note"),
  pageFileName: document.getElementById("page-file-name"),
  canvasSizeLabel: document.getElementById("canvas-size-label"),
  pageBgColor: document.getElementById("page-bg-color"),
  pageNotes: document.getElementById("page-notes"),
  btnValidate: document.getElementById("btn-validate"),
  qaStatPages: document.getElementById("qa-stat-pages"),
  qaStatErrors: document.getElementById("qa-stat-errors"),
  qaStatWarnings: document.getElementById("qa-stat-warnings"),
  validationSummary: document.getElementById("validation-summary"),
  validationIssues: document.getElementById("validation-issues"),
  btnCreateSnapshot: document.getElementById("btn-create-snapshot"),
  snapshotNoteInput: document.getElementById("snapshot-note-input"),
  revCountChip: document.getElementById("rev-count-chip"),
  drawerCurRev: document.getElementById("drawer-cur-rev"),
  aiCountChip: document.getElementById("ai-count-chip"),
  aiTargetScope: document.getElementById("ai-target-scope"),
  quickAiInput: document.getElementById("quick-ai-input"),
  btnQuickAiAdd: document.getElementById("btn-quick-ai-add"),
  revisionList: document.getElementById("revision-list"),
  aiNotesList: document.getElementById("ai-notes-list"),
  yamlFileLabel: document.getElementById("yaml-file-label"),
  yamlEditor: document.getElementById("yaml-editor"),
  yamlStatus: document.getElementById("yaml-status"),
  btnApplyYaml: document.getElementById("btn-apply-yaml"),
  // Presentation Mode
  presentOverlay: document.getElementById("present-overlay"),
  presentStage: document.getElementById("present-stage"),
  presentPrev: document.getElementById("present-prev"),
  presentNext: document.getElementById("present-next"),
  presentCounter: document.getElementById("present-counter"),
  presentExit: document.getElementById("present-exit"),
  // Dialog
  openDialog: document.getElementById("open-dialog"),
  closeOpenDialog: document.getElementById("close-open-dialog"),
  serverDirInput: document.getElementById("server-dir-input"),
  btnBrowseServerDir: document.getElementById("btn-browse-server-dir"),
  btnOpenServerDir: document.getElementById("btn-open-server-dir"),
  recentSection: document.getElementById("recent-section"),
  recentCards: document.getElementById("recent-cards"),
  templatesSection: document.getElementById("templates-section"),
  templateCards: document.getElementById("template-cards"),
  examplesSection: document.getElementById("examples-section"),
  exampleCards: document.getElementById("example-cards"),
  chooseWritableFolder: document.getElementById("choose-writable-folder"),
  uploadFolder: document.getElementById("upload-folder"),
  folderFallback: document.getElementById("folder-fallback"),
  toastRegion: document.getElementById("toast-region"),
};

let toastTimer = null;
function toast(message, tone = "info") {
  if (toastTimer) {
    clearTimeout(toastTimer);
    toastTimer = null;
  }
  dom.toastRegion.innerHTML = "";
  const el = document.createElement("div");
  el.className = `toast tone-${tone}`;
  el.textContent = message;
  dom.toastRegion.appendChild(el);
  const duration = tone === "error" ? 3400 : 1800;
  toastTimer = setTimeout(() => {
    el.classList.add("is-leaving");
    setTimeout(() => el.remove(), 160);
  }, duration);
}

function setStatus(kind, label) {
  dom.connStatus.className = `status-pill status-${kind}`;
  dom.connLabel.textContent = label;
}

function setDrawerOpen(open, tabName) {
  state.drawerOpen = Boolean(open);
  dom.inspectorDrawer.hidden = !state.drawerOpen;
  dom.inspectorDrawer.parentElement?.classList.toggle("drawer-open", state.drawerOpen);
  dom.btnToggleDrawer.classList.toggle("is-active", state.drawerOpen);
  dom.btnToggleDrawer.setAttribute("aria-expanded", String(state.drawerOpen));
  if (tabName) activateTab(tabName);
  setTimeout(() => {
    if (state.zoom === "fit") renderCurrentSlide();
  }, 190);
}

function activateTab(tab) {
  for (const b of document.querySelectorAll(".tab-btn")) {
    b.classList.toggle("is-active", b.dataset.tab === tab);
  }
  for (const p of document.querySelectorAll(".inspector-pane")) {
    p.classList.toggle("is-active", p.id === `pane-${tab}`);
  }
  if (tab === "assets" && dom.iconPickerGrid && !dom.iconPickerGrid.children.length) {
    loadIconPicker(dom.iconSearchInput?.value || "");
  }
}

function setRailOpen(open) {
  state.railOpen = Boolean(open);
  dom.workspaceBody.classList.toggle("rail-collapsed", !state.railOpen);
  dom.btnToggleRail.classList.toggle("is-active", state.railOpen);
  dom.btnToggleRail.setAttribute("aria-pressed", String(state.railOpen));
  setTimeout(() => {
    if (state.zoom === "fit") renderCurrentSlide();
  }, 200);
}

function getSlideSize() {
  const s = state.manifestObj?.size;
  if (Array.isArray(s) && s.length === 2) return [Number(s[0]) || 960, Number(s[1]) || 540];
  return [960, 540];
}

function currentPage() {
  return state.pages[state.currentIndex] || null;
}

function resolveAssetUrl(src) {
  if (!src) return "";
  const str = String(src).trim();
  if (/^(?:https?:|data:|blob:)/i.test(str)) return str;
  const clean = str.replace(/^\.\//, "").replace(/^\/+/, "");
  if (state.mode === "embed" && embedAdapter) {
    return embedAdapter.mediaUrl(clean);
  }
  if (state.mode === "workspace") {
    return `/api/workspace/media/${encodeURI(clean)}`;
  }
  const blobUrl = state.fsMediaUrls.get(clean) || state.fsMediaUrls.get(basename(clean));
  if (blobUrl) return blobUrl;
  if (state.mode === "demo" && state.staticMediaBase) {
    const base = state.staticMediaBase.endsWith("/") ? state.staticMediaBase : `${state.staticMediaBase}/`;
    return `${base}${encodeURI(clean)}`;
  }
  return "";
}

function markDirty() {
  state.dirty = true;
  const page = currentPage();
  if (page) page.dirty = true;
  const canSave = state.mode === "workspace" || state.mode === "fs-writable" || state.mode === "embed";
  dom.btnSave.disabled = !canSave;
  dom.btnSave.textContent = "保存";
  dom.btnSave.classList.toggle("is-dirty", canSave);
  setStatus("dirty", "未保存");
  if (state.mode === "embed" && embedAdapter) {
    embedAdapter.notifyDirty(true);
  }
}

function pushUndoSnapshot() {
  const page = currentPage();
  if (!page) return;
  state.undoStack.push({
    pageIndex: state.currentIndex,
    content: page.content,
  });
  if (state.undoStack.length > 50) state.undoStack.shift();
  state.redoStack = [];
  updateUndoButtons();
}

function updateUndoButtons() {
  dom.btnUndo.disabled = state.undoStack.length === 0;
  dom.btnRedo.disabled = state.redoStack.length === 0;
}

function syncCurrentPageYamlFromObj() {
  const page = currentPage();
  if (!page) return;
  page.content = page.isJson
    ? JSON.stringify(page.obj, null, 2) + "\n"
    : dumpYaml(page.obj) + "\n";
  dom.yamlEditor.value = page.content;
}

function buildDemoDeck() {
  const manifestContent = `version: v2
title: "OpenPPT Studio 纯本地演示"
size: [960, 540]
theme:
  colors:
    bg: "#FFFFFF"
    surface: "#F8FAFC"
    border: "#E2E8F0"
    text: "#0F172A"
    muted: "#64748B"
    primary: "#5B5CE6"
    accent: "#0EA5E9"
pages:
  - pages/01.page
  - pages/02.page
`;
  const page1 = `pageType: cover
background:
  type: solid
  color: $bg
notes: "欢迎使用 OpenPPT Studio：100% 本地运行，无需 Kimi 网页依赖。"
elements:
  - elementId: e0
    elementType: text
    bounds: [56, 76, 360, 24]
    content:
      text: "PURE LOCAL PPTD v2 STUDIO"
      fontSize: 11
      bold: true
      color: $primary
  - elementId: e1
    elementType: text
    bounds: [56, 114, 620, 118]
    content:
      text: "零外部依赖的本地 PPTD 预览与编辑工作台"
      fontSize: 38
      bold: true
      color: $text
  - elementId: e2
    elementType: text
    bounds: [56, 248, 560, 56]
    content:
      text: "AI 对话生成 PPTD → 本地画布微调与快照 → 确认后一键导出原生可编辑 PPTX"
      fontSize: 15
      color: $muted
  - elementId: e3
    elementType: shape
    shapeName: rect
    bounds: [56, 326, 72, 4]
    fill:
      type: solid
      color: $primary
`;
  const page2 = `pageType: content
background:
  type: solid
  color: $bg
notes: "本页展示 60/40 左图右洞察咨询页蓝图。"
elements:
  - elementId: e0
    elementType: text
    bounds: [48, 42, 864, 42]
    content:
      text: "纯本地引擎将导出耗时缩短 82%，并彻底消除网络与登录态故障"
      fontSize: 22
      bold: true
      color: $text
  - elementId: e1
    elementType: line
    bounds: [48, 94, 864, 2]
    stroke:
      color: $border
      width: 1
  - elementId: e2
    elementType: chart
    bounds: [48, 122, 512, 340]
    title: "单次 24 页文稿导出耗时对比（秒，越低越好）"
    data:
      cols: ["方案", "耗时(秒)"]
      rows:
        - ["旧版逆向浏览器", 14.8]
        - ["本地 ppd2pptx", 1.9]
    series:
      - type: bar
        encode: { x: "方案", y: "耗时(秒)" }
        fill: "$primary"
  - elementId: e3
    elementType: text
    bounds: [592, 124, 320, 86]
    content:
      text: "<p><span style='font-size:40px;font-weight:700;color:$primary'>99.86%</span></p><p>24 页真实工程像素一致率（MAE 0.36/255）</p>"
      fontSize: 12.5
      color: $muted
`;
  return {
    mode: "demo",
    root: null,
    title: "OpenPPT Studio 纯本地演示",
    manifestPath: "demo.pptd",
    manifestContent,
    revision: 1,
    revisions: [],
    aiNotes: [],
    pages: [
      { path: "pages/01.page", content: page1 },
      { path: "pages/02.page", content: page2 },
    ],
  };
}

function loadDeckIntoState(deck, mode) {
  state.mode = mode;
  state.staticMediaBase = mode === "demo" ? (deck.staticMediaBase || "") : "";
  state.workspaceRoot = deck.root || null;
  state.manifestPath = deck.manifestPath || "deck.pptd";
  state.manifestText = deck.manifestContent || "";
  state.manifestObj = parseYaml(state.manifestText) || { version: "v2", size: [960, 540], pages: [] };
  state.revision = deck.revision || 1;
  state.revisions = deck.revisions || [];
  state.aiNotes = deck.aiNotes || [];
  state.mediaFiles = deck.mediaFiles || [];
  state.pages = (deck.pages || []).map((p) => ({
    path: p.path,
    content: p.content,
    isJson: String(p.content || "").trimStart().startsWith("{"),
    obj: parseYaml(p.content) || { elements: [] },
    dirty: false,
  }));
  state.currentIndex = Math.min(state.currentIndex, Math.max(0, state.pages.length - 1));
  state.selectedElIndex = null;
  state.dirty = false;
  state.undoStack = [];
  state.redoStack = [];

  dom.docTitle.textContent = deck.title || titleFromManifest(state.manifestText, "未命名文稿");
  dom.docPath.textContent =
    mode === "workspace"
      ? `${deck.name}/${deck.manifestPath}`
      : mode === "demo"
        ? (deck.subtitle || (state.serverConnected ? "demo.pptd · 内置演示" : "在线预览模式 · 本地运行 openppt serve 解锁 PPTX 导出"))
        : `${deck.name || "本地文件夹"} (${mode === "fs-writable" ? "可写" : "只读"})`;
  dom.revBadge.textContent = `v${state.revision}`;
  if (dom.drawerCurRev) dom.drawerCurRev.textContent = `v${state.revision}`;
  if (dom.qaStatPages) dom.qaStatPages.textContent = String(state.pages.length);
  if (dom.qaStatErrors) {
    dom.qaStatErrors.textContent = "—";
    dom.qaStatErrors.className = "qa-metric-val";
  }
  if (dom.qaStatWarnings) {
    dom.qaStatWarnings.textContent = "—";
    dom.qaStatWarnings.className = "qa-metric-val";
  }
  if (dom.validationSummary) {
    dom.validationSummary.className = "qa-status-banner";
    dom.validationSummary.textContent = "检查语法、素材与对比度";
  }
  dom.btnSave.disabled = true;
  dom.btnSave.textContent = mode === "workspace" || mode === "fs-writable" ? "已保存" : "只读";
  dom.btnSave.classList.remove("is-dirty");
  dom.btnExportMenu.disabled = mode !== "workspace" || !state.engineAvailable;
  dom.btnValidate.disabled = mode !== "workspace" || !state.engineAvailable;
  dom.btnCreateSnapshot.disabled = mode !== "workspace";

  setStatus("ready", mode === "workspace" ? "已连接" : state.serverConnected ? "离线模式" : "在线预览");
  if (mode === "workspace" && deck.root) {
    state.lastWorkspace = { dir: deck.root, title: deck.title || deck.name };
    rememberRecentWorkspace(deck.root, deck.title || deck.name);
  }
  updateDemoToggleButton();
  updateUndoButtons();
  renderAll();
  ensureIconsLoadedForDeck();
}

const pendingIconNames = new Set();
let iconFlushTimer = null;

function collectIconNamesFromElements(elements, out) {
  if (!Array.isArray(elements)) return;
  for (const raw of elements) {
    const { type, spec } = unwrapElement(raw);
    if (type === "icon") {
      const name = String(spec.iconName || spec.name || spec.icon || "").trim();
      if (name && getRegisteredIcon(name) === undefined) out.add(name);
    } else if (type === "group" && Array.isArray(spec.elements)) {
      collectIconNamesFromElements(spec.elements, out);
    }
  }
}

let staticIconDbPromise = null;
async function loadStaticIconDb() {
  if (!staticIconDbPromise) {
    staticIconDbPromise = fetch("./static-data/icons.json")
      .then((res) => (res.ok ? res.json() : null))
      .catch(() => null);
  }
  return staticIconDbPromise;
}

function resolveStaticIcon(db, rawName) {
  if (!db || !db.icons) return null;
  const raw = String(rawName || "").trim().toLowerCase();
  if (!raw) return null;
  const aliases = db.aliases || {};
  const lookup = (key) => {
    const target = aliases[key] || key;
    const entry = db.icons[target];
    if (Array.isArray(entry) && entry.length >= 3) {
      return { name: String(rawName).trim(), viewBox: [Number(entry[0]) || 512, Number(entry[1]) || 512], path: String(entry[2]) };
    }
    return null;
  };

  // Direct hit (e.g. "fas:users", "far:heart", "fab:github")
  const direct = lookup(raw);
  if (direct) return direct;

  // Normalize Font Awesome class / prefix variants:
  // "fa-solid fa-users", "fas fa-users", "fa-users", "far:users", "fa:users", "users"
  let shortName = raw;
  let preferredPrefix = null;
  if (raw.includes(":")) {
    const [pfx, rest] = raw.split(":", 2);
    if (pfx === "fas" || pfx === "far" || pfx === "fab") preferredPrefix = pfx;
    shortName = rest.replace(/^fa-/, "");
  } else {
    const tokens = raw.split(/\s+/).filter(Boolean);
    for (const tok of tokens) {
      if (tok === "fas" || tok === "fa-solid") preferredPrefix = "fas";
      else if (tok === "far" || tok === "fa-regular") preferredPrefix = "far";
      else if (tok === "fab" || tok === "fa-brands") preferredPrefix = "fab";
      else shortName = tok.replace(/^fa-/, "");
    }
  }

  const prefixes = preferredPrefix
    ? [preferredPrefix, ...["fas", "far", "fab"].filter((p) => p !== preferredPrefix)]
    : ["fas", "far", "fab"];
  for (const pfx of prefixes) {
    const hit = lookup(`${pfx}:${shortName}`);
    if (hit) return hit;
  }
  return null;
}

async function fetchAndRegisterIcons(names) {
  const missing = [...names].filter((n) => n && getRegisteredIcon(n) === undefined);
  if (!missing.length) return;
  if (!state.serverConnected) {
    const db = await loadStaticIconDb();
    if (!db) return;
    const resolved = {};
    for (const name of missing) {
      const item = resolveStaticIcon(db, name);
      if (item) resolved[name] = item;
    }
    if (Object.keys(resolved).length > 0) {
      registerIcons(resolved);
      renderAll();
      if (state.presenting) renderPresentSlide();
    }
    return;
  }
  try {
    const res = await fetch(`/api/icons/resolve?names=${encodeURIComponent(missing.join(","))}`);
    if (!res.ok) return;
    const data = await res.json();
    if (data?.icons) {
      registerIcons(data.icons);
      renderAll();
      if (state.presenting) renderPresentationSlide();
    }
  } catch {
    // Offline static fallback without server
  }
}

function scheduleMissingIconFetch(name) {
  if (!name || getRegisteredIcon(name) !== undefined) return;
  pendingIconNames.add(name);
  if (iconFlushTimer) return;
  iconFlushTimer = setTimeout(() => {
    iconFlushTimer = null;
    const batch = [...pendingIconNames];
    pendingIconNames.clear();
    fetchAndRegisterIcons(batch);
  }, 16);
}

const pendingSvgSrcs = new Set();
let svgFlushTimer = null;

async function fetchAndRegisterSvgs(srcs) {
  const missing = [...srcs].filter((s) => s && getRegisteredSvgText(s) === undefined);
  if (!missing.length) return;
  let loadedAny = false;
  await Promise.all(
    missing.map(async (rawSrc) => {
      try {
        const url = resolveAssetUrl(rawSrc);
        if (!url) {
          registerSvgText(rawSrc, null);
          return;
        }
        const res = await fetch(url);
        if (!res.ok) {
          registerSvgText(rawSrc, null);
          return;
        }
        const text = await res.text();
        if (text.includes("<svg")) {
          registerSvgText(rawSrc, text);
          loadedAny = true;
        } else {
          registerSvgText(rawSrc, null);
        }
      } catch {
        registerSvgText(rawSrc, null);
      }
    }),
  );
  if (loadedAny) {
    renderAll();
    if (state.presenting) renderPresentSlide();
  }
}

function scheduleMissingSvgFetch(src) {
  if (!src || getRegisteredSvgText(src) !== undefined) return;
  pendingSvgSrcs.add(src);
  if (svgFlushTimer) return;
  svgFlushTimer = setTimeout(() => {
    svgFlushTimer = null;
    const batch = [...pendingSvgSrcs];
    pendingSvgSrcs.clear();
    fetchAndRegisterSvgs(batch);
  }, 16);
}

function ensureIconsLoadedForDeck() {
  const needed = new Set();
  const neededSvgs = new Set();
  for (const page of state.pages) {
    collectIconNamesFromElements(page.obj?.elements, needed);
    for (const raw of page.obj?.elements || []) {
      const { type, spec } = unwrapElement(raw);
      if (type === "image" && typeof spec.src === "string" && /\.svg(?:[?#].*)?$/i.test(spec.src.trim())) {
        neededSvgs.add(spec.src.trim());
      }
    }
  }
  if (needed.size > 0) fetchAndRegisterIcons(needed);
  if (neededSvgs.size > 0) fetchAndRegisterSvgs(neededSvgs);
}

function updateDemoToggleButton() {
  if (state.mode === "demo" && state.lastWorkspace) {
    dom.openDemo.textContent = "← 返回文稿";
    dom.openDemo.title = `返回 ${state.lastWorkspace.title}`;
    dom.openDemo.classList.add("button-return");
  } else {
    dom.openDemo.textContent = "示例";
    dom.openDemo.title = "预览内置 2 页演示文稿";
    dom.openDemo.classList.remove("button-return");
  }
}

function loadRecentWorkspaces() {
  try {
    const raw = localStorage.getItem("openppt.recentWorkspaces");
    const list = JSON.parse(raw || "[]");
    return Array.isArray(list) ? list : [];
  } catch {
    return [];
  }
}

function rememberRecentWorkspace(dir, title) {
  if (!dir) return;
  const list = loadRecentWorkspaces().filter((item) => item.dir !== dir);
  list.unshift({ dir, title: title || basename(dir) });
  try {
    localStorage.setItem("openppt.recentWorkspaces", JSON.stringify(list.slice(0, 6)));
  } catch {
    // ignore storage errors
  }
  renderRecentWorkspaces();
}

function renderRecentWorkspaces() {
  if (!dom.recentSection || !dom.recentCards) return;
  const list = loadRecentWorkspaces();
  if (!list.length) {
    dom.recentSection.hidden = true;
    return;
  }
  dom.recentSection.hidden = false;
  dom.recentCards.innerHTML = "";
  for (const item of list) {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "example-card";
    btn.innerHTML = `<strong>${escapeHtml(item.title)}</strong><small>${escapeHtml(item.dir.split("/").slice(-2).join("/"))}</small>`;
    btn.title = item.dir;
    btn.addEventListener("click", () => openServerWorkspace(item.dir).catch((e) => toast(e.message, "error")));
    dom.recentCards.appendChild(btn);
  }
}

function renderAll() {
  renderThumbnails();
  renderCurrentSlide();
  renderInspector();
  renderQuickFormatBar();
  renderRevisions();
  renderAiNotes();
  renderMediaGallery();
  updateThemeCompatibilityNotice();
}

function selectSlide(idx, { scrollIntoView = false } = {}) {
  if (idx < 0 || idx >= state.pages.length) return;
  state.currentIndex = idx;
  state.selectedElIndex = null;
  state.selectedElIndices.clear();
  dom.pageCounter.textContent = `${state.pages.length ? state.currentIndex + 1 : 0} / ${state.pages.length}`;
  const cards = dom.slidesList.querySelectorAll(".slide-thumb-card");
  cards.forEach((c, i) => c.classList.toggle("is-active", i === state.currentIndex));
  if (scrollIntoView && cards[state.currentIndex]) {
    cards[state.currentIndex].scrollIntoView({ block: "nearest", behavior: "smooth" });
  }
  renderCurrentSlide();
  renderInspector();
  renderQuickFormatBar();
  renderMultiAlignBar();
  renderAiNotes();
  updateThemeCompatibilityNotice();
}

function renderThumbnails() {
  const [w, h] = getSlideSize();
  const prevScrollTop = dom.slidesList.scrollTop;
  dom.pageCounter.textContent = `${state.pages.length ? state.currentIndex + 1 : 0} / ${state.pages.length}`;
  const listInnerW = Math.max(96, (dom.slidesList.clientWidth || 176) - 52);
  const thumbScale = listInnerW / w;
  const frag = document.createDocumentFragment();

  state.pages.forEach((page, idx) => {
    const card = document.createElement("div");
    card.className = `slide-thumb-card${idx === state.currentIndex ? " is-active" : ""}`;
    card.addEventListener("click", () => selectSlide(idx));

    const num = document.createElement("div");
    num.className = "slide-thumb-index";
    num.textContent = String(idx + 1).padStart(2, "0");

    const frame = document.createElement("div");
    frame.className = "slide-thumb-frame";
    frame.style.aspectRatio = `${w} / ${h}`;

    const scaler = document.createElement("div");
    scaler.className = "slide-thumb-scaler";
    scaler.style.transform = `scale(${thumbScale})`;

    const { slide } = renderSlideToElement(page.obj, state.manifestObj, {
      resolveAssetUrl,
      onIconMissing: scheduleMissingIconFetch,
      onSvgMissing: scheduleMissingSvgFetch,
      interactive: false,
    });
    scaler.appendChild(slide);
    frame.appendChild(scaler);
    card.append(num, frame);
    frag.appendChild(card);
  });

  dom.slidesList.innerHTML = "";
  dom.slidesList.appendChild(frag);
  dom.slidesList.scrollTop = prevScrollTop;
}

function computeCanvasScale(w, h) {
  if (typeof state.zoom === "number") return state.zoom;
  const rect = dom.stageViewport.getBoundingClientRect();
  const availW = Math.max(320, rect.width - 72);
  const availH = Math.max(200, rect.height - 44);
  return Math.min(availW / w, availH / h, 1.45);
}

function renderCurrentSlide() {
  const page = currentPage();
  dom.canvasHost.innerHTML = "";
  dom.snapLayer.innerHTML = "";
  if (!page) {
    dom.selectionOverlay.hidden = true;
    return;
  }

  const [w, h] = getSlideSize();
  const scale = computeCanvasScale(w, h);
  state.actualScale = scale;
  dom.btnZoomFit.textContent = `${Math.round(scale * 100)}%`;

  dom.canvasWrapper.style.width = `${Math.round(w * scale)}px`;
  dom.canvasWrapper.style.height = `${Math.round(h * scale)}px`;
  dom.canvasHost.style.width = `${w}px`;
  dom.canvasHost.style.height = `${h}px`;
  dom.canvasHost.style.transform = `scale(${scale})`;

  const { slide } = renderSlideToElement(page.obj, state.manifestObj, {
    resolveAssetUrl,
    onIconMissing: scheduleMissingIconFetch,
    onSvgMissing: scheduleMissingSvgFetch,
    interactive: true,
    selectedIndex: state.selectedElIndex,
    onPointerDown: handleElementPointerDown,
    onDoubleClick: handleElementDoubleClick,
  });
  dom.canvasHost.appendChild(slide);
  updateSelectionOverlay();

  dom.yamlFileLabel.textContent = page.path;
  dom.yamlEditor.value = page.content;
}

function updateSelectionOverlay() {
  const page = currentPage();
  if (!page || state.selectedElIndex === null) {
    dom.selectionOverlay.hidden = true;
    return;
  }
  const raw = page.obj?.elements?.[state.selectedElIndex];
  if (!raw) {
    dom.selectionOverlay.hidden = true;
    return;
  }
  const { spec } = unwrapElement(raw);
  const [x = 0, y = 0, w = 100, h = 40] = (spec.bounds || [0, 0, 100, 40]).map(Number);
  const s = state.actualScale;
  dom.selectionOverlay.hidden = false;
  dom.selectionOverlay.style.left = `${x * s}px`;
  dom.selectionOverlay.style.top = `${y * s}px`;
  dom.selectionOverlay.style.width = `${Math.max(4, w * s)}px`;
  dom.selectionOverlay.style.height = `${Math.max(4, h * s)}px`;
}

function renderQuickFormatBar() {
  const page = currentPage();
  if (dom.aiTargetScope) {
    if (page && state.selectedElIndex !== null) {
      dom.aiTargetScope.textContent = `P${state.currentIndex + 1} · 元素 #${state.selectedElIndex + 1}`;
    } else if (page) {
      dom.aiTargetScope.textContent = `整页 P${state.currentIndex + 1}`;
    }
  }
  if (!page || state.selectedElIndex === null || !page.obj?.elements?.[state.selectedElIndex]) {
    dom.qfBar.hidden = true;
    return;
  }
  const { type, spec } = unwrapElement(page.obj.elements[state.selectedElIndex]);
  dom.qfBar.hidden = false;
  dom.qfTag.textContent = `#${state.selectedElIndex + 1} ${type}`;
  const isTextLike = type === "text" || type === "shape";
  dom.qfTextControls.hidden = !isTextLike;
  if (isTextLike) {
    dom.qfFontVal.textContent = String(spec.content?.fontSize ?? spec.fontSize ?? 14);
    const isBold = Boolean(spec.content?.bold ?? spec.bold);
    dom.qfBold.classList.toggle("is-active", isBold);
  }
}

function showSnapGuides(guides) {
  dom.snapLayer.innerHTML = "";
  const s = state.actualScale;
  for (const g of guides) {
    const line = document.createElement("div");
    line.className = `snap-line snap-line-${g.axis}`;
    if (g.axis === "v") line.style.left = `${g.pos * s}px`;
    else line.style.top = `${g.pos * s}px`;
    dom.snapLayer.appendChild(line);
  }
}

function computeSnap(x, y, w, h, ignoreIdx) {
  const [cw, ch] = getSlideSize();
  const xTargets = [0, cw / 2, cw, 48, cw - 48];
  const yTargets = [0, ch / 2, ch, 48, ch - 48];
  const elements = currentPage()?.obj?.elements || [];

  elements.forEach((raw, idx) => {
    if (idx === ignoreIdx) return;
    const { spec } = unwrapElement(raw);
    if (!Array.isArray(spec.bounds)) return;
    const [ex, ey, ew, eh] = spec.bounds.map(Number);
    xTargets.push(ex, ex + ew / 2, ex + ew);
    yTargets.push(ey, ey + eh / 2, ey + eh);
  });

  const guides = [];
  let snappedX = x;
  let snappedY = y;

  for (const t of xTargets) {
    if (Math.abs(x - t) <= SNAP_THRESHOLD) { snappedX = t; guides.push({ axis: "v", pos: t }); break; }
    if (Math.abs(x + w / 2 - t) <= SNAP_THRESHOLD) { snappedX = t - w / 2; guides.push({ axis: "v", pos: t }); break; }
    if (Math.abs(x + w - t) <= SNAP_THRESHOLD) { snappedX = t - w; guides.push({ axis: "v", pos: t }); break; }
  }
  for (const t of yTargets) {
    if (Math.abs(y - t) <= SNAP_THRESHOLD) { snappedY = t; guides.push({ axis: "h", pos: t }); break; }
    if (Math.abs(y + h / 2 - t) <= SNAP_THRESHOLD) { snappedY = t - h / 2; guides.push({ axis: "h", pos: t }); break; }
    if (Math.abs(y + h - t) <= SNAP_THRESHOLD) { snappedY = t - h; guides.push({ axis: "h", pos: t }); break; }
  }
  return { x: Math.round(snappedX), y: Math.round(snappedY), guides };
}

function alignSelectedElements(axis) {
  const page = currentPage();
  const elements = page?.obj?.elements || [];
  const indices = [...state.selectedElIndices].filter((i) => elements[i]);
  if (indices.length < 2) return;
  const specs = indices.map((i) => unwrapElement(elements[i]).spec);
  const boxes = specs.map((s) => (Array.isArray(s.bounds) ? s.bounds.map(Number) : [0, 0, 100, 40]));
  pushUndoSnapshot();
  if (axis === "left") {
    const minX = Math.min(...boxes.map((b) => b[0]));
    specs.forEach((s, k) => { s.bounds = [minX, boxes[k][1], boxes[k][2], boxes[k][3]]; });
  } else if (axis === "right") {
    const maxR = Math.max(...boxes.map((b) => b[0] + b[2]));
    specs.forEach((s, k) => { s.bounds = [Math.round(maxR - boxes[k][2]), boxes[k][1], boxes[k][2], boxes[k][3]]; });
  } else if (axis === "centerX") {
    const minX = Math.min(...boxes.map((b) => b[0]));
    const maxR = Math.max(...boxes.map((b) => b[0] + b[2]));
    const mid = (minX + maxR) / 2;
    specs.forEach((s, k) => { s.bounds = [Math.round(mid - boxes[k][2] / 2), boxes[k][1], boxes[k][2], boxes[k][3]]; });
  } else if (axis === "top") {
    const minY = Math.min(...boxes.map((b) => b[1]));
    specs.forEach((s, k) => { s.bounds = [boxes[k][0], minY, boxes[k][2], boxes[k][3]]; });
  } else if (axis === "bottom") {
    const maxB = Math.max(...boxes.map((b) => b[1] + b[3]));
    specs.forEach((s, k) => { s.bounds = [boxes[k][0], Math.round(maxB - boxes[k][3]), boxes[k][2], boxes[k][3]]; });
  } else if (axis === "centerY") {
    const minY = Math.min(...boxes.map((b) => b[1]));
    const maxB = Math.max(...boxes.map((b) => b[1] + b[3]));
    const mid = (minY + maxB) / 2;
    specs.forEach((s, k) => { s.bounds = [boxes[k][0], Math.round(mid - boxes[k][3] / 2), boxes[k][2], boxes[k][3]]; });
  }
  syncCurrentPageYamlFromObj();
  markDirty();
  renderCurrentSlide();
  renderThumbnails();
  renderMultiAlignBar();
}

function renderMultiAlignBar() {
  let bar = document.getElementById("multiAlignBar");
  const nodes = dom.canvasHost?.querySelectorAll("[data-el-index]") || [];
  nodes.forEach((n) => {
    const idx = Number(n.dataset.elIndex);
    n.classList.toggle("is-multi-selected", state.selectedElIndices.size >= 2 && state.selectedElIndices.has(idx));
  });
  if (state.selectedElIndices.size < 2) {
    if (bar) bar.hidden = true;
    return;
  }
  if (!bar) {
    bar = document.createElement("div");
    bar.id = "multiAlignBar";
    bar.className = "multi-align-bar";
    bar.innerHTML = [
      '<span class="multi-align-count"></span>',
      '<button type="button" data-align="left" title="左对齐">左</button>',
      '<button type="button" data-align="centerX" title="水平居中">中</button>',
      '<button type="button" data-align="right" title="右对齐">右</button>',
      '<button type="button" data-align="top" title="顶对齐">顶</button>',
      '<button type="button" data-align="centerY" title="垂直居中">垂中</button>',
      '<button type="button" data-align="bottom" title="底对齐">底</button>',
    ].join("");
    bar.addEventListener("click", (ev) => {
      const btn = ev.target.closest("button[data-align]");
      if (btn) alignSelectedElements(btn.dataset.align);
    });
    dom.canvasWrapper.parentElement?.appendChild(bar);
  }
  const countEl = bar.querySelector(".multi-align-count");
  if (countEl) countEl.textContent = `已选 ${state.selectedElIndices.size} 项`;
  bar.hidden = false;
}

function handleElementPointerDown(event, index) {
  if (event.shiftKey) {
    if (state.selectedElIndices.size === 0 && state.selectedElIndex !== null) {
      state.selectedElIndices.add(state.selectedElIndex);
    }
    if (state.selectedElIndices.has(index)) {
      state.selectedElIndices.delete(index);
    } else {
      state.selectedElIndices.add(index);
    }
    state.selectedElIndex = index;
    renderCurrentSlide();
    renderInspector();
    renderQuickFormatBar();
    renderMultiAlignBar();
    return;
  }
  state.selectedElIndices.clear();
  state.selectedElIndices.add(index);
  state.selectedElIndex = index;
  renderCurrentSlide();
  renderInspector();
  renderQuickFormatBar();
  renderMultiAlignBar();

  const page = currentPage();
  const raw = page?.obj?.elements?.[index];
  if (!raw) return;
  const { spec } = unwrapElement(raw);
  if (!Array.isArray(spec.bounds)) spec.bounds = [0, 0, 100, 40];
  const [origX, origY, origW, origH] = spec.bounds.map(Number);
  const startClientX = event.clientX;
  const startClientY = event.clientY;
  let moved = false;

  const onMove = (moveEvent) => {
    const dx = (moveEvent.clientX - startClientX) / state.actualScale;
    const dy = (moveEvent.clientY - startClientY) / state.actualScale;
    if (!moved && Math.hypot(dx, dy) < 2) return;
    if (!moved) {
      pushUndoSnapshot();
      moved = true;
    }
    const snapped = computeSnap(origX + dx, origY + dy, origW, origH, index);
    spec.bounds = [snapped.x, snapped.y, origW, origH];
    const elNode = dom.canvasHost.querySelector(`[data-el-index="${index}"]`);
    if (elNode) {
      elNode.style.left = `${snapped.x}px`;
      elNode.style.top = `${snapped.y}px`;
    }
    updateSelectionOverlay();
    showSnapGuides(snapped.guides);
    dom.propX.value = String(snapped.x);
    dom.propY.value = String(snapped.y);
  };

  const onUp = () => {
    window.removeEventListener("pointermove", onMove);
    window.removeEventListener("pointerup", onUp);
    showSnapGuides([]);
    if (moved) {
      syncCurrentPageYamlFromObj();
      markDirty();
      renderThumbnails();
    }
  };

  window.addEventListener("pointermove", onMove);
  window.addEventListener("pointerup", onUp);
}

// 8-handle resize interaction
dom.selectionOverlay.addEventListener("pointerdown", (event) => {
  const handle = event.target.dataset?.handle;
  if (!handle || state.selectedElIndex === null) return;
  event.stopPropagation();

  const page = currentPage();
  const raw = page?.obj?.elements?.[state.selectedElIndex];
  if (!raw) return;
  const { spec } = unwrapElement(raw);
  const [origX, origY, origW, origH] = (spec.bounds || [0, 0, 100, 40]).map(Number);
  const startX = event.clientX;
  const startY = event.clientY;
  pushUndoSnapshot();

  const onMove = (moveEvent) => {
    const dx = (moveEvent.clientX - startX) / state.actualScale;
    const dy = (moveEvent.clientY - startY) / state.actualScale;
    let nx = origX, ny = origY, nw = origW, nh = origH;

    if (handle.includes("e")) nw = Math.max(8, Math.round(origW + dx));
    if (handle.includes("s")) nh = Math.max(4, Math.round(origH + dy));
    if (handle.includes("w")) { nw = Math.max(8, Math.round(origW - dx)); nx = Math.round(origX + (origW - nw)); }
    if (handle.includes("n")) { nh = Math.max(4, Math.round(origH - dy)); ny = Math.round(origY + (origH - nh)); }

    spec.bounds = [nx, ny, nw, nh];
    const elNode = dom.canvasHost.querySelector(`[data-el-index="${state.selectedElIndex}"]`);
    if (elNode) {
      elNode.style.left = `${nx}px`;
      elNode.style.top = `${ny}px`;
      elNode.style.width = `${nw}px`;
      elNode.style.height = `${nh}px`;
    }
    updateSelectionOverlay();
    dom.propX.value = String(nx);
    dom.propY.value = String(ny);
    dom.propW.value = String(nw);
    dom.propH.value = String(nh);
  };

  const onUp = () => {
    window.removeEventListener("pointermove", onMove);
    window.removeEventListener("pointerup", onUp);
    syncCurrentPageYamlFromObj();
    markDirty();
    renderCurrentSlide();
    renderThumbnails();
  };

  window.addEventListener("pointermove", onMove);
  window.addEventListener("pointerup", onUp);
});

function handleElementDoubleClick(event, index) {
  const page = currentPage();
  const raw = page?.obj?.elements?.[index];
  if (!raw) return;
  const { type, spec } = unwrapElement(raw);

  if (type === "table") {
    const cellNode = event?.target?.closest?.("td, th");
    const rowNode = cellNode?.closest?.("tr");
    if (!cellNode || !rowNode || !Array.isArray(spec.rows)) return;
    const rIdx = cellNode.dataset.rowIdx !== undefined ? Number(cellNode.dataset.rowIdx) : rowNode.rowIndex;
    const rowObj = spec.rows[rIdx];
    const cells = Array.isArray(rowObj) ? rowObj : rowObj?.cells;
    if (!Array.isArray(cells)) return;
    const cIdx = cellNode.dataset.colIdx !== undefined ? Number(cellNode.dataset.colIdx) : cellNode.cellIndex;
    if (cIdx < 0 || cIdx >= cells.length) return;
    const rawCell = cells[cIdx];
    const isObj = typeof rawCell === "object" && rawCell !== null;
    const hasContentObj = isObj && rawCell.content && typeof rawCell.content === "object";
    const origText = hasContentObj
      ? String(rawCell.content.text ?? "")
      : isObj
        ? String(rawCell.text ?? "")
        : String(rawCell ?? "");

    const wrapRect = dom.canvasWrapper.getBoundingClientRect();
    const cellRect = cellNode.getBoundingClientRect();
    const editor = document.createElement("textarea");
    editor.className = "inline-text-editor";
    editor.value = origText;
    editor.style.left = `${cellRect.left - wrapRect.left}px`;
    editor.style.top = `${cellRect.top - wrapRect.top}px`;
    editor.style.width = `${Math.max(80, cellRect.width)}px`;
    editor.style.height = `${Math.max(28, cellRect.height)}px`;
    dom.canvasWrapper.appendChild(editor);
    editor.focus();
    editor.select();

    const commitCell = () => {
      const nextVal = editor.value;
      editor.remove();
      if (nextVal !== origText) {
        pushUndoSnapshot();
        if (hasContentObj) {
          rawCell.content.text = nextVal;
        } else if (isObj) {
          rawCell.text = nextVal;
        } else {
          cells[cIdx] = nextVal;
        }
        syncCurrentPageYamlFromObj();
        markDirty();
        renderAll();
      }
    };
    editor.addEventListener("blur", commitCell);
    editor.addEventListener("keydown", (ev) => {
      if (ev.key === "Escape") {
        editor.removeEventListener("blur", commitCell);
        editor.remove();
      } else if (ev.key === "Enter" && !ev.shiftKey) {
        ev.preventDefault();
        editor.blur();
      }
    });
    return;
  }

  if (type !== "text" && type !== "shape") return;

  const [x, y, w, h] = (spec.bounds || [0, 0, 240, 60]).map(Number);
  const s = state.actualScale;
  const editor = document.createElement("textarea");
  editor.className = "inline-text-editor";
  editor.value = spec.content?.text ?? spec.text ?? "";
  editor.style.left = `${x * s}px`;
  editor.style.top = `${y * s}px`;
  editor.style.width = `${Math.max(120, w * s)}px`;
  editor.style.height = `${Math.max(44, h * s)}px`;
  dom.canvasWrapper.appendChild(editor);
  editor.focus();
  editor.select();

  const commit = () => {
    const nextVal = editor.value;
    editor.remove();
    const prevVal = spec.content?.text ?? spec.text ?? "";
    if (nextVal !== prevVal) {
      pushUndoSnapshot();
      if (!spec.content || typeof spec.content !== "object") spec.content = {};
      spec.content.text = nextVal;
      delete spec.text;
      syncCurrentPageYamlFromObj();
      markDirty();
      renderAll();
    }
  };

  editor.addEventListener("blur", commit, { once: true });
  editor.addEventListener("keydown", (e) => {
    if (e.key === "Escape") {
      editor.removeEventListener("blur", commit);
      editor.remove();
    } else if (e.key === "Enter" && (e.metaKey || e.ctrlKey)) {
      editor.blur();
    }
  });
}

function renderInspector() {
  const page = currentPage();
  const [w, h] = getSlideSize();
  dom.canvasSizeLabel.textContent = `${w} × ${h}`;

  if (!page) {
    dom.elementInspector.hidden = true;
    dom.pageInspector.hidden = false;
    return;
  }

  dom.pageFileName.textContent = page.path;
  dom.pageBgColor.value = page.obj?.background?.type === "solid" ? page.obj.background.color || "" : "";
  dom.pageNotes.value = page.obj?.notes || "";

  if (state.selectedElIndex === null || !page.obj?.elements?.[state.selectedElIndex]) {
    dom.elementInspector.hidden = true;
    dom.pageInspector.hidden = false;
    return;
  }

  dom.elementInspector.hidden = false;
  dom.pageInspector.hidden = true;
  const { type, spec } = unwrapElement(page.obj.elements[state.selectedElIndex]);
  dom.elKindBadge.textContent = `元素 #${state.selectedElIndex + 1} (${type})`;

  const [x = 0, y = 0, bw = 100, bh = 40] = (spec.bounds || [0, 0, 100, 40]).map(Number);
  dom.propX.value = String(x);
  dom.propY.value = String(y);
  dom.propW.value = String(bw);
  dom.propH.value = String(bh);
  dom.propRot.value = String(spec.rotation ?? 0);
  dom.propOpacity.value = String(spec.opacity ?? 1);

  const hasText = type === "text" || type === "shape";
  dom.propTextSection.hidden = !hasText;
  if (hasText) {
    dom.propText.value = spec.content?.text ?? spec.text ?? "";
    dom.propFontsize.value = String(spec.content?.fontSize ?? spec.fontSize ?? 14);
    const rawAlign = spec.content?.align ?? spec.align ?? "left";
    dom.propAlign.value = Array.isArray(rawAlign) ? rawAlign[0] || "left" : rawAlign;
    dom.propColor.value = spec.content?.color ?? spec.color ?? "";
    dom.propBold.value = String(Boolean(spec.content?.bold ?? spec.bold));
  }

  const hasFill = type === "shape" || type === "text";
  dom.propFillSection.hidden = !hasFill;
  if (hasFill) {
    dom.propFill.value = spec.fill?.color ?? (typeof spec.fill === "string" ? spec.fill : "");
    dom.propRadius.value = String(spec.borderRadius ?? 0);
  }

  dom.propImageSection.hidden = type !== "image";
  if (type === "image") {
    dom.propImgSrc.value = spec.src || "";
    const fitVal = typeof spec.fit === "object" ? spec.fit?.mode : spec.fit;
    dom.propImgFit.value = fitVal || "cover";
  }
}

function applyInspectorEdit(mutator) {
  const page = currentPage();
  if (!page || state.selectedElIndex === null) return;
  const raw = page.obj?.elements?.[state.selectedElIndex];
  if (!raw) return;
  pushUndoSnapshot();
  const { spec, type } = unwrapElement(raw);
  mutator(spec, type);
  syncCurrentPageYamlFromObj();
  markDirty();
  renderCurrentSlide();
  renderInspector();
  renderQuickFormatBar();
  renderThumbnails();
}

// Inspector input bindings
for (const [el, idx] of [
  [dom.propX, 0],
  [dom.propY, 1],
  [dom.propW, 2],
  [dom.propH, 3],
]) {
  el.addEventListener("change", () => {
    const val = Number(el.value);
    if (!Number.isFinite(val)) return;
    applyInspectorEdit((spec) => {
      if (!Array.isArray(spec.bounds)) spec.bounds = [0, 0, 100, 40];
      spec.bounds[idx] = Math.round(val);
    });
  });
}

dom.propRot.addEventListener("change", () => {
  applyInspectorEdit((spec) => {
    const v = Number(dom.propRot.value);
    if (v) spec.rotation = v;
    else delete spec.rotation;
  });
});

dom.propOpacity.addEventListener("change", () => {
  applyInspectorEdit((spec) => {
    const v = Math.max(0, Math.min(1, Number(dom.propOpacity.value)));
    if (v < 1) spec.opacity = v;
    else delete spec.opacity;
  });
});

dom.propText.addEventListener("change", () => {
  applyInspectorEdit((spec) => {
    if (!spec.content || typeof spec.content !== "object") spec.content = {};
    spec.content.text = dom.propText.value;
    delete spec.text;
  });
});

dom.propFontsize.addEventListener("change", () => {
  applyInspectorEdit((spec) => {
    if (!spec.content || typeof spec.content !== "object") spec.content = {};
    spec.content.fontSize = Number(dom.propFontsize.value) || 14;
  });
});

dom.propAlign.addEventListener("change", () => {
  applyInspectorEdit((spec) => {
    if (!spec.content || typeof spec.content !== "object") spec.content = {};
    if (Array.isArray(spec.content.align)) {
      spec.content.align = [dom.propAlign.value, spec.content.align[1] || "top"];
    } else {
      spec.content.align = [dom.propAlign.value, "top"];
    }
  });
});

dom.propColor.addEventListener("change", () => {
  applyInspectorEdit((spec) => {
    if (!spec.content || typeof spec.content !== "object") spec.content = {};
    if (dom.propColor.value.trim()) spec.content.color = dom.propColor.value.trim();
    else delete spec.content.color;
  });
});

dom.propBold.addEventListener("change", () => {
  applyInspectorEdit((spec) => {
    if (!spec.content || typeof spec.content !== "object") spec.content = {};
    spec.content.bold = dom.propBold.value === "true";
  });
});

dom.propFill.addEventListener("change", () => {
  applyInspectorEdit((spec) => {
    const v = dom.propFill.value.trim();
    if (!v) delete spec.fill;
    else spec.fill = { type: "solid", color: v };
  });
});

dom.propRadius.addEventListener("change", () => {
  applyInspectorEdit((spec) => {
    const v = Number(dom.propRadius.value);
    if (v > 0) spec.borderRadius = v;
    else delete spec.borderRadius;
  });
});

dom.propImgSrc.addEventListener("change", () => {
  applyInspectorEdit((spec) => {
    spec.src = dom.propImgSrc.value.trim();
  });
});

dom.propImgFit.addEventListener("change", () => {
  applyInspectorEdit((spec) => {
    spec.fit = { mode: dom.propImgFit.value };
  });
});

// Contextual Quick-Format Bar actions
dom.qfFontDec.addEventListener("click", () => {
  applyInspectorEdit((spec) => {
    if (!spec.content || typeof spec.content !== "object") spec.content = {};
    const cur = Number(spec.content.fontSize ?? spec.fontSize ?? 14);
    spec.content.fontSize = Math.max(8, cur - 2);
  });
});
dom.qfFontInc.addEventListener("click", () => {
  applyInspectorEdit((spec) => {
    if (!spec.content || typeof spec.content !== "object") spec.content = {};
    const cur = Number(spec.content.fontSize ?? spec.fontSize ?? 14);
    spec.content.fontSize = Math.min(120, cur + 2);
  });
});
dom.qfBold.addEventListener("click", () => {
  applyInspectorEdit((spec) => {
    if (!spec.content || typeof spec.content !== "object") spec.content = {};
    spec.content.bold = !(spec.content.bold ?? spec.bold);
  });
});
dom.qfMoreBtn.addEventListener("click", () => setDrawerOpen(true, "props"));
dom.qfAiBtn.addEventListener("click", () => {
  setDrawerOpen(true, "props");
  setTimeout(() => dom.aiNoteInput.focus(), 50);
});

// Page properties
dom.pageBgColor.addEventListener("change", () => {
  const page = currentPage();
  if (!page) return;
  pushUndoSnapshot();
  const v = dom.pageBgColor.value.trim();
  page.obj.background = { type: "solid", color: v || "$bg" };
  syncCurrentPageYamlFromObj();
  markDirty();
  renderAll();
});

dom.pageNotes.addEventListener("change", () => {
  const page = currentPage();
  if (!page) return;
  pushUndoSnapshot();
  page.obj.notes = dom.pageNotes.value;
  syncCurrentPageYamlFromObj();
  markDirty();
});

function moveElementLayer(delta) {
  const page = currentPage();
  const idx = state.selectedElIndex;
  if (!page || idx === null) return;
  const target = idx + delta;
  if (target < 0 || target >= page.obj.elements.length) return;
  pushUndoSnapshot();
  const [item] = page.obj.elements.splice(idx, 1);
  page.obj.elements.splice(target, 0, item);
  state.selectedElIndex = target;
  syncCurrentPageYamlFromObj();
  markDirty();
  renderAll();
}

function deleteSelectedElement() {
  const page = currentPage();
  const idx = state.selectedElIndex;
  if (!page || idx === null) return;
  pushUndoSnapshot();
  page.obj.elements.splice(idx, 1);
  state.selectedElIndex = null;
  syncCurrentPageYamlFromObj();
  markDirty();
  renderAll();
}

dom.elLayerUp.addEventListener("click", () => moveElementLayer(1));
dom.elLayerDown.addEventListener("click", () => moveElementLayer(-1));
dom.qfLayerUp.addEventListener("click", () => moveElementLayer(1));
dom.qfLayerDown.addEventListener("click", () => moveElementLayer(-1));
dom.elDelete.addEventListener("click", deleteSelectedElement);
dom.qfDelete.addEventListener("click", deleteSelectedElement);

// Insert new elements
function insertElement(rawObj) {
  insertElements([rawObj]);
}

function insertElements(items) {
  const page = currentPage();
  if (!page || !Array.isArray(items) || !items.length) return;
  pushUndoSnapshot();
  if (!Array.isArray(page.obj.elements)) page.obj.elements = [];
  const firstIdx = page.obj.elements.length;
  for (const rawObj of items) page.obj.elements.push(rawObj);
  state.selectedElIndex = firstIdx;
  syncCurrentPageYamlFromObj();
  markDirty();
  renderAll();
}

dom.addText.addEventListener("click", () => {
  closeAllPillPopovers();
  insertElement({
    elementId: `e_${Date.now().toString(36)}`,
    elementType: "text",
    bounds: [80, 140, 320, 64],
    content: { text: "双击编辑新文本内容", fontSize: 18, color: "$text", align: ["left", "top"] },
  });
});

// --- Bottom 6-Icon Pill Popovers (Shape / Image / Table / Theme / More) ---
// Minimal offline fallback; live server hydrates full 20-theme palette from /api/palettes (single source of truth: palettes.json)
let curatedThemes = [
  { id: "mckinsey-navy", cat: "blue", name: "麦肯锡咨询蓝", desc: "战略 / 高管汇报", colors: { bg: "#FFFFFF", surface: "#F8FAFC", border: "#E2E8F0", text: "#0F172A", muted: "#64748B", primary: "#1E3A8A", accent: "#0EA5E9" } },
  { id: "feishu-lark-blue", cat: "blue", name: "飞书晴空蓝", desc: "SaaS / 协作产品", colors: { bg: "#FFFFFF", surface: "#F5F7FA", border: "#DEE0E3", text: "#1F2329", muted: "#646A73", primary: "#3370FF", accent: "#00B6B6" } },
  { id: "carbon-keynote", cat: "dark", name: "深碳发布会", desc: "科技 / AI 宣讲", colors: { bg: "#0B0F19", surface: "#131A2B", border: "#23304A", text: "#F8FAFC", muted: "#94A3B8", primary: "#38BDF8", accent: "#F59E0B" } },
  { id: "ft-editorial", cat: "editorial", name: "编辑暖纸", desc: "投研 / 行业白皮书", colors: { bg: "#FAF7F2", surface: "#F2ECE1", border: "#E4DACB", text: "#1C1917", muted: "#57534E", primary: "#C2410C", accent: "#0F766E" } },
];
let activeThemeCat = "all";
let activeThemeId = null;

function syncThemeCategoryCounts() {
  const counts = {
    all: curatedThemes.length,
    blue: curatedThemes.filter((t) => t.cat === "blue").length,
    dark: curatedThemes.filter((t) => t.cat === "dark").length,
    editorial: curatedThemes.filter((t) => t.cat === "editorial").length,
  };
  const labels = { all: "全部", blue: "蓝色商务", dark: "深色发布", editorial: "极简暖调" };
  for (const btn of document.querySelectorAll(".theme-cat-btn")) {
    const cat = btn.dataset.cat;
    if (cat && labels[cat]) btn.textContent = `${labels[cat]} ${counts[cat] ?? 0}`;
  }
}

function closeAllPillPopovers() {
  for (const pop of document.querySelectorAll(".pill-popover")) pop.hidden = true;
  for (const btn of document.querySelectorAll(".pill-tool[data-pop]")) btn.classList.remove("is-active");
}

for (const btn of document.querySelectorAll(".pill-tool[data-pop]")) {
  btn.addEventListener("click", (e) => {
    e.stopPropagation();
    const targetId = btn.dataset.pop;
    const targetPop = document.getElementById(targetId);
    if (!targetPop) return;
    const willOpen = targetPop.hidden;
    closeAllPillPopovers();
    dom.exportPopover.hidden = true;
    if (willOpen) {
      targetPop.hidden = false;
      btn.classList.add("is-active");
    }
  });
}

document.getElementById("pill-more-btn")?.addEventListener("click", (e) => {
  e.stopPropagation();
  closeAllPillPopovers();
  dom.exportPopover.hidden = true;
  const isAssetsActive =
    state.drawerOpen && document.getElementById("pane-assets")?.classList.contains("is-active");
  if (isAssetsActive) {
    setDrawerOpen(false);
  } else {
    setDrawerOpen(true, "assets");
    loadIconPicker(dom.iconSearchInput?.value || "");
  }
});

document.addEventListener("click", (e) => {
  if (!e.target.closest(".pill-anchor")) closeAllPillPopovers();
});

// Shape & Line options
for (const opt of document.querySelectorAll(".shape-opt")) {
  opt.addEventListener("click", () => {
    const kind = opt.dataset.shape;
    closeAllPillPopovers();
    if (kind === "line") {
      insertElement({
        elementId: `e_${Date.now().toString(36)}`,
        elementType: "line",
        bounds: [80, 240, 420, 2],
        stroke: { color: "$border", width: 1.5 },
      });
      return;
    }
    insertElement({
      elementId: `e_${Date.now().toString(36)}`,
      elementType: "shape",
      shapeName: kind,
      bounds: [140, 140, kind === "ellipse" ? 140 : 220, 140],
      borderRadius: kind === "roundRect" ? 10 : 0,
      fill: { type: "solid", color: "$surface" },
      border: { width: 1, color: "$primary" },
    });
  });
}

// Media Gallery inside Image Popover
function renderMediaGallery() {
  if (!dom.mediaGalleryGrid) return;
  dom.mediaGalleryGrid.innerHTML = "";
  const files = state.mediaFiles || [];
  if (!files.length) {
    dom.mediaGalleryGrid.innerHTML = `<div class="muted-note" style="grid-column:1/-1;text-align:center;padding:12px 0;margin:0">当前项目 media/ 下暂无图片，可点击上方插入空白占位图</div>`;
    return;
  }
  for (const rel of files) {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "media-thumb-btn";
    const url = resolveAssetUrl(rel);
    const img = document.createElement("img");
    img.src = url;
    img.alt = "";
    img.loading = "lazy";
    const label = document.createElement("span");
    label.textContent = basename(rel);
    btn.append(img, label);
    btn.title = rel;
    btn.addEventListener("click", () => {
      closeAllPillPopovers();
      insertElement({
        elementId: `e_${Date.now().toString(36)}`,
        elementType: "image",
        bounds: [120, 110, 320, 200],
        src: rel,
        fit: { mode: "cover" },
        borderRadius: 6,
      });
      toast(`已插入图片：${basename(rel)}`, "success");
    });
    dom.mediaGalleryGrid.appendChild(btn);
  }
}

dom.btnInsertBlankImg?.addEventListener("click", () => {
  closeAllPillPopovers();
  insertElement({
    elementId: `e_${Date.now().toString(36)}`,
    elementType: "image",
    bounds: [140, 140, 280, 180],
    src: "",
    fit: { mode: "cover" },
    borderRadius: 6,
  });
});

// Table presets
for (const btn of document.querySelectorAll("[data-table]")) {
  btn.addEventListener("click", () => {
    const preset = btn.dataset.table;
    closeAllPillPopovers();
    const is4 = preset === "4x4";
    const rows = is4
      ? [
          ["维度", "现状基线", "优化方案", "预期收益"],
          ["响应耗时", "14.8 s", "1.9 s", "-87%"],
          ["离线可用", "依赖外网", "100% 本地", "零故障"],
          ["格式还原", "需手工修", "99.86% 一致", "即改即导"],
        ]
      : [
          ["指标项", "当前值", "目标值"],
          ["导出耗时", "1.9 秒", "< 2 秒"],
          ["像素一致率", "99.86%", "≥ 99.5%"],
        ];
    insertElement({
      elementId: `e_${Date.now().toString(36)}`,
      elementType: "table",
      bounds: [64, 140, 560, is4 ? 190 : 150],
      style: {
        firstRowStyle: { fill: { type: "solid", color: preset === "threeLine" ? "$surface" : "$primary" }, textStyle: { color: preset === "threeLine" ? "$text" : "#FFFFFF", bold: true } },
        bodyStyles: [{ fill: { type: "solid", color: "$bg" } }, { fill: { type: "solid", color: "$surface" } }],
      },
      rows,
    });
    toast("已插入原生表格", "success");
  });
}

// Theme Palette Switcher (Pure semantic $token theming — zero fragile hex guessing)
function inspectDeckThemeSupport() {
  let tokenRefs = 0;
  let imageBgPages = 0;
  for (const page of state.pages) {
    if (page.obj?.background?.type === "image") imageBgPages += 1;
    const matches = String(page.content || "").match(/\$[a-zA-Z][a-zA-Z0-9_-]*/g);
    if (matches) tokenRefs += matches.length;
  }
  return { tokenRefs, imageBgPages, totalPages: state.pages.length };
}

function updateThemeCompatibilityNotice() {
  const notice = document.getElementById("theme-notice");
  const badge = document.getElementById("theme-mode-badge");
  if (!notice || !badge) return;
  const { tokenRefs, imageBgPages, totalPages } = inspectDeckThemeSupport();
  if (tokenRefs === 0) {
    badge.textContent = "仅作用于 $token 与新元素";
    notice.hidden = false;
    notice.textContent =
      imageBgPages > 0
        ? `当前文稿使用固定图片底板（${imageBgPages}/${totalPages} 页）与硬编码色值，未引用 $token 主题变量；切换主题仅更新主题色板与后续新增元素，不会误改已有页面配色。`
        : "当前文稿页面均为硬编码色值（未使用 $token 变量）；切换主题仅更新主题色板与后续新增元素。";
  } else {
    badge.textContent = `支持全局换肤 (${tokenRefs} 处变量)`;
    notice.hidden = true;
  }
}

function renderThemeSwatches() {
  if (!dom.themeSwatchGrid) return;
  syncThemeCategoryCounts();
  dom.themeSwatchGrid.innerHTML = "";
  const list = activeThemeCat === "all"
    ? curatedThemes
    : curatedThemes.filter((t) => t.cat === activeThemeCat);

  for (const theme of list) {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "theme-swatch-btn";
    if (theme.id === activeThemeId) btn.classList.add("is-active");
    btn.dataset.themeId = theme.id;
    btn.title = `${theme.name} · ${theme.desc}`;
    btn.innerHTML = `
      <div class="theme-mini-slide" style="background:${theme.colors.bg}">
        <div>
          <div class="theme-mini-title" style="background:${theme.colors.text}"></div>
          <div class="theme-mini-sub" style="background:${theme.colors.muted}"></div>
        </div>
        <div class="theme-mini-bars">
          <span class="theme-mini-pill" style="background:${theme.colors.primary}"></span>
          <span class="theme-mini-dot" style="background:${theme.colors.accent}"></span>
        </div>
      </div>
      <strong>${escapeHtml(theme.name)}</strong>
    `;
    btn.addEventListener("click", () => {
      activeThemeId = theme.id;
      if (!state.manifestObj.theme) state.manifestObj.theme = {};
      const existingColors = state.manifestObj.theme.colors || {};
      const aliasUpdates = {};
      if ("card" in existingColors) aliasUpdates.card = theme.colors.surface;
      if ("mantle" in existingColors) aliasUpdates.mantle = theme.colors.surface;
      if ("overlay" in existingColors) aliasUpdates.overlay = theme.colors.border;
      if ("header" in existingColors) aliasUpdates.header = theme.colors.primary;
      if ("secondary" in existingColors) aliasUpdates.secondary = theme.colors.accent;
      if ("ink" in existingColors) aliasUpdates.ink = theme.colors.text;
      if ("subtext" in existingColors) aliasUpdates.subtext = theme.colors.muted;
      state.manifestObj.theme.colors = {
        ...existingColors,
        ...theme.colors,
        ...aliasUpdates,
      };
      state.manifestText = state.manifestText.trimStart().startsWith("{")
        ? JSON.stringify(state.manifestObj, null, 2) + "\n"
        : dumpYaml(state.manifestObj) + "\n";

      for (const item of dom.themeSwatchGrid.querySelectorAll(".theme-swatch-btn")) {
        item.classList.toggle("is-active", item.dataset.themeId === theme.id);
      }
      markDirty();
      renderAll();
      const { tokenRefs } = inspectDeckThemeSupport();
      toast(
        tokenRefs > 0
          ? `已切换主题：${theme.name}`
          : `已更新主题色板（${theme.name}），将应用于新插入元素`,
        "success",
      );
    });
    dom.themeSwatchGrid.appendChild(btn);
  }
}

for (const catBtn of document.querySelectorAll(".theme-cat-btn")) {
  catBtn.addEventListener("click", (e) => {
    e.stopPropagation();
    activeThemeCat = catBtn.dataset.cat || "all";
    for (const b of document.querySelectorAll(".theme-cat-btn")) {
      b.classList.toggle("is-active", b === catBtn);
    }
    renderThemeSwatches();
  });
}

renderThemeSwatches();

// Right Drawer Assets Tab: Vector Icon Picker (bilingual search + style filter + pagination)
const ICON_PAGE_SIZE = 60;
let iconSearchTimer = null;
let iconQueryState = { q: "", style: "", offset: 0, total: 0, loaded: 0, seq: 0 };

function createIconPickButton(item) {
  const btn = document.createElement("button");
  btn.type = "button";
  btn.className = "icon-pick-btn";
  btn.title = item.name;
  const [vw, vh] = item.viewBox;
  const svg = document.createElementNS("http://www.w3.org/2000/svg", "svg");
  svg.setAttribute("viewBox", `0 0 ${vw} ${vh}`);
  svg.setAttribute("preserveAspectRatio", "xMidYMid meet");
  const path = document.createElementNS("http://www.w3.org/2000/svg", "path");
  path.setAttribute("d", item.path);
  path.setAttribute("fill", "currentColor");
  svg.appendChild(path);
  btn.appendChild(svg);
  btn.addEventListener("click", () => {
    insertElement({
      elementId: `icon_${Date.now().toString(36)}`,
      elementType: "icon",
      iconName: item.name,
      bounds: [120, 120, 40, 40],
      fill: { type: "solid", color: "$primary" },
    });
    toast(`已插入矢量图标：${item.name}`, "success");
  });
  return btn;
}

async function loadIconPicker(query = iconQueryState.q, { append = false, style = iconQueryState.style } = {}) {
  if (!dom.iconPickerGrid) return;
  const q = String(query ?? "");
  const st = String(style ?? "");
  const nextOffset = append ? iconQueryState.loaded : 0;
  const reqSeq = ++iconQueryState.seq;
  iconQueryState.q = q;
  iconQueryState.style = st;
  const loadMoreBtn = document.getElementById("icon-load-more");
  if (loadMoreBtn && append) loadMoreBtn.disabled = true;

  try {
    let data;
    if (!state.serverConnected) {
      const db = await loadStaticIconDb();
      if (!db || !db.icons || reqSeq !== iconQueryState.seq) return;
      const qLower = q.trim().toLowerCase();
      const normStyle = st.trim().toLowerCase();
      const zhMap = db.zhSynonyms || {};
      const terms = [];
      if (qLower) {
        const seen = new Set();
        const pushTerm = (t) => {
          const s = String(t || "").trim().toLowerCase();
          if (s && !seen.has(s)) {
            seen.add(s);
            terms.push(s);
          }
        };
        pushTerm(qLower);
        if (Array.isArray(zhMap[qLower])) {
          zhMap[qLower].forEach(pushTerm);
        } else {
          for (const [zh, enList] of Object.entries(zhMap)) {
            if (zh.length >= 2 && qLower.includes(zh) && Array.isArray(enList)) {
              enList.forEach(pushTerm);
            }
          }
        }
      }

      const matchedKeys = [];
      for (const [key, entry] of Object.entries(db.icons)) {
        if (!Array.isArray(entry) || entry.length < 3) continue;
        if (normStyle && !key.startsWith(`${normStyle}:`)) continue;
        const keyLower = key.toLowerCase();
        if (!terms.length || terms.some((t) => keyLower.includes(t))) {
          matchedKeys.push(key);
        }
      }

      if (terms.length) {
        const termOrder = new Map(terms.map((t, i) => [t, i]));
        const rankOf = (key) => {
          const idx = key.indexOf(":");
          const styleName = idx >= 0 ? key.slice(0, idx) : "";
          const name = idx >= 0 ? key.slice(idx + 1) : key;
          const isFab = styleName === "fab" ? 1 : 0;
          const isFar = styleName === "far" ? 1 : 0;
          if (termOrder.has(key) || termOrder.has(name)) {
            const ord = termOrder.has(key) ? termOrder.get(key) : termOrder.get(name);
            return [isFab, 0, ord, isFar, key];
          }
          const isPrefix = terms.some((t) => name.startsWith(t)) ? 1 : 2;
          return [isFab, isPrefix, 0, isFar, key];
        };
        matchedKeys.sort((a, b) => {
          const ra = rankOf(a);
          const rb = rankOf(b);
          for (let i = 0; i < 4; i++) {
            if (ra[i] !== rb[i]) return ra[i] - rb[i];
          }
          return ra[4].localeCompare(rb[4]);
        });
      } else {
        const featuredList = Array.isArray(db.featured) ? db.featured : [];
        const featOrder = new Map(featuredList.map((k, i) => [k, i]));
        const fallbackOrd = featuredList.length;
        matchedKeys.sort((a, b) => {
          const oa = featOrder.has(a) ? featOrder.get(a) : fallbackOrd;
          const ob = featOrder.has(b) ? featOrder.get(b) : fallbackOrd;
          return oa !== ob ? oa - ob : a.localeCompare(b);
        });
      }

      const sliceKeys = matchedKeys.slice(nextOffset, nextOffset + ICON_PAGE_SIZE);
      const slice = sliceKeys.map((key) => {
        const entry = db.icons[key];
        return {
          name: key,
          viewBox: [Number(entry[0]) || 512, Number(entry[1]) || 512],
          path: String(entry[2]),
        };
      });
      data = {
        results: slice,
        total: matchedKeys.length,
        hasMore: nextOffset + slice.length < matchedKeys.length,
      };
    } else {
      const params = new URLSearchParams({
        q,
        limit: String(ICON_PAGE_SIZE),
        offset: String(nextOffset),
      });
      if (st) params.set("style", st);
      const res = await fetch(`/api/icons/search?${params.toString()}`);
      if (!res.ok || reqSeq !== iconQueryState.seq) return;
      data = await res.json();
    }
    const list = data.results || [];
    const total = Number.isFinite(data.total) ? data.total : list.length;

    if (!append) dom.iconPickerGrid.innerHTML = "";
    const prevLoaded = append ? iconQueryState.loaded : 0;
    iconQueryState.loaded = prevLoaded + list.length;
    iconQueryState.total = total;
    iconQueryState.offset = iconQueryState.loaded;

    const metaEl = document.getElementById("icon-count-meta");
    if (metaEl) {
      metaEl.textContent = q || st ? `已显示 ${iconQueryState.loaded} / ${total}` : `${iconQueryState.loaded} / ${total}`;
    }

    if (!append && !list.length) {
      const msg = document.createElement("div");
      msg.className = "muted-note";
      msg.style.gridColumn = "1 / -1";
      msg.style.textAlign = "center";
      msg.style.margin = "8px 0";
      msg.textContent = "未找到匹配图标，可尝试中英文关键词";
      dom.iconPickerGrid.appendChild(msg);
      if (loadMoreBtn) loadMoreBtn.hidden = true;
      return;
    }

    const regMap = {};
    for (const item of list) regMap[item.name] = item;
    registerIcons(regMap);

    const frag = document.createDocumentFragment();
    for (const item of list) frag.appendChild(createIconPickButton(item));
    dom.iconPickerGrid.appendChild(frag);

    if (loadMoreBtn) {
      const remaining = Math.max(0, total - iconQueryState.loaded);
      loadMoreBtn.hidden = !data.hasMore || remaining <= 0;
      loadMoreBtn.textContent = `加载更多（剩余 ${remaining} 枚）`;
    }
  } catch {
    // ignore offline
  } finally {
    if (loadMoreBtn) loadMoreBtn.disabled = false;
  }
}

dom.iconSearchInput?.addEventListener("input", () => {
  document.querySelectorAll(".icon-cat-chip").forEach((c) => c.classList.remove("is-active"));
  if (iconSearchTimer) clearTimeout(iconSearchTimer);
  iconSearchTimer = setTimeout(() => loadIconPicker(dom.iconSearchInput.value, { append: false }), 120);
});

for (const chip of document.querySelectorAll(".icon-cat-chip")) {
  chip.addEventListener("click", () => {
    document.querySelectorAll(".icon-cat-chip").forEach((c) => c.classList.toggle("is-active", c === chip));
    const q = chip.dataset.iconQ || "";
    if (dom.iconSearchInput) dom.iconSearchInput.value = q;
    loadIconPicker(q, { append: false });
  });
}

for (const btn of document.querySelectorAll(".icon-style-btn")) {
  btn.addEventListener("click", () => {
    document.querySelectorAll(".icon-style-btn").forEach((b) => b.classList.toggle("is-active", b === btn));
    loadIconPicker(dom.iconSearchInput?.value || "", { append: false, style: btn.dataset.iconStyle || "" });
  });
}

document.getElementById("icon-load-more")?.addEventListener("click", () => {
  loadIconPicker(iconQueryState.q, { append: true, style: iconQueryState.style });
});

for (const btn of document.querySelectorAll("[data-chart]")) {
  btn.addEventListener("click", () => {
    const chartType = btn.dataset.chart;
    closeAllPillPopovers();
    const isDoughnut = chartType === "doughnut";
    const isLine = chartType === "line";
    insertElement(
      isDoughnut
        ? {
            elementId: `e_${Date.now().toString(36)}`,
            elementType: "chart",
            bounds: [80, 120, 440, 250],
            title: "核心结构占比",
            data: {
              cols: ["类别", "占比"],
              rows: [
                ["核心业务", 48],
                ["增长引擎", 32],
                ["前沿探索", 20],
              ],
            },
            series: [
              {
                type: "pie",
                innerRadius: 0.52,
                encode: { category: "类别", value: "占比" },
                fill: ["$primary", "$accent", "$muted"],
                dataLabels: { show: true, content: "percentage" },
              },
            ],
          }
        : {
            elementId: `e_${Date.now().toString(36)}`,
            elementType: "chart",
            bounds: [80, 120, 440, 250],
            title: "阶段核心指标趋势",
            data: {
              cols: ["阶段", "指标"],
              rows: [
                ["Q1", 42],
                ["Q2", 68],
                ["Q3", 85],
                ["Q4", 96],
              ],
            },
            series: [
              isLine
                ? { type: "line", name: "指标", encode: { x: "阶段", y: "指标" }, lineColor: "$primary", smooth: true }
                : { type: "bar", name: "指标", encode: { x: "阶段", y: "指标" }, fill: "$primary" },
            ],
          },
    );
    toast(`已插入 ${chartType} 图表`, "success");
  });
}

// Multi-Photo Grids (Lv.2 Photo Collage) & Abstract UI Wireframe Components
function buildPhotoGridElements(kind) {
  const [cw, ch] = getSlideSize();
  const mx = Math.round(cw * 0.05);
  const top = Math.round(ch * 0.22);
  const totalW = cw - mx * 2;
  const totalH = Math.round(ch * 0.66);
  const gap = Math.round(cw * 0.016);
  const prefix = `pg_${Date.now().toString(36).slice(-4)}`;

  const slot = (id, bounds, title, subtitle) => [
    {
      elementId: `${prefix}_${id}_box`,
      elementType: "shape",
      shapeName: "roundRect",
      adjustments: [8000],
      bounds,
      fill: { type: "solid", color: "$surface" },
      border: { color: "$border", width: 1.2 },
    },
    {
      elementId: `${prefix}_${id}_lbl`,
      elementType: "text",
      role: "label",
      bounds: [bounds[0] + 14, bounds[1] + Math.round(bounds[3] * 0.42), bounds[2] - 28, 22],
      content: { text: title, align: ["center", "middle"] },
    },
    {
      elementId: `${prefix}_${id}_sub`,
      elementType: "text",
      role: "note",
      bounds: [bounds[0] + 14, bounds[1] + Math.round(bounds[3] * 0.42) + 24, bounds[2] - 28, 18],
      content: { text: subtitle, align: ["center", "middle"] },
    },
  ];

  if (kind === "hero-grid") {
    const leftW = Math.round((totalW - gap) * 0.58);
    const rightW = totalW - gap - leftW;
    const rightH = Math.round((totalH - gap) / 2);
    return [
      ...slot("hero", [mx, top, leftW, totalH], "主视觉图位（Hero）", "替换为产品全景或主场景截图"),
      ...slot("sub1", [mx + leftW + gap, top, rightW, rightH], "细节图位 01", "核心亮点特写"),
      ...slot("sub2", [mx + leftW + gap, top + rightH + gap, rightW, totalH - rightH - gap], "细节图位 02", "关键流程或数据佐证"),
    ];
  }
  if (kind === "grid-2x2") {
    const cellW = Math.round((totalW - gap) / 2);
    const cellH = Math.round((totalH - gap) / 2);
    return [
      ...slot("c1", [mx, top, cellW, cellH], "图位 01", "场景 A"),
      ...slot("c2", [mx + cellW + gap, top, cellW, cellH], "图位 02", "场景 B"),
      ...slot("c3", [mx, top + cellH + gap, cellW, cellH], "图位 03", "场景 C"),
      ...slot("c4", [mx + cellW + gap, top + cellH + gap, cellW, cellH], "图位 04", "场景 D"),
    ];
  }
  if (kind === "magazine-3col") {
    const colW = Math.round((totalW - gap * 2) / 3);
    const imgH = Math.round(totalH * 0.78);
    const capY = top + imgH + 10;
    const capH = totalH - imgH - 10;
    const items = [];
    for (let i = 0; i < 3; i += 1) {
      const x = mx + i * (colW + gap);
      items.push(
        ...slot(`m${i + 1}`, [x, top, colW, imgH], `画廊图位 0${i + 1}`, "16:10 或 4:3 视觉"),
        {
          elementId: `${prefix}_cap${i + 1}`,
          elementType: "text",
          role: "body",
          bounds: [x, capY, colW, capH],
          content: { text: `0${i + 1} · 在此填写该场景的一句话核心结论` },
        },
      );
    }
    return items;
  }
  if (kind === "showcase-1plus4") {
    const mainH = Math.round(totalH * 0.64);
    const thumbGap = Math.round(gap * 0.8);
    const thumbW = Math.round((totalW - thumbGap * 3) / 4);
    const thumbY = top + mainH + gap;
    const thumbH = totalH - mainH - gap;
    const items = [
      ...slot("main", [mx, top, totalW, mainH], "主画面展示区（16:9 / 宽屏）", "替换为产品主屏、方案全景或关键实拍"),
    ];
    for (let i = 0; i < 4; i += 1) {
      const tx = mx + i * (thumbW + thumbGap);
      items.push(...slot(`t${i + 1}`, [tx, thumbY, thumbW, thumbH], `视图 0${i + 1}`, "子模块 / 细节"));
    }
    return items;
  }
  if (kind === "list-plus-collage") {
    const leftW = Math.round(totalW * 0.44);
    const rightX = mx + leftW + gap;
    const rightW = totalW - leftW - gap;
    const rowH = Math.floor((totalH - gap * 2) / 3);
    const items = [];
    const rows = [
      { n: "01", t: "核心能力模块 A", d: "一句话说明场景价值与结果", s: "已上线" },
      { n: "02", t: "核心能力模块 B", d: "说明关键规则、约束或指标", s: "已上线" },
      { n: "03", t: "核心能力模块 C", d: "说明扩展方式与协同边界", s: "规划中" },
    ];
    rows.forEach((r, idx) => {
      const ry = top + idx * (rowH + gap);
      items.push(
        {
          elementId: `${prefix}_row_${idx}`,
          elementType: "shape",
          shapeName: "roundRect",
          adjustments: [6000],
          bounds: [mx, ry, leftW, rowH],
          fill: { type: "solid", color: "$surface" },
          border: { color: "$border", width: 1 },
        },
        {
          elementId: `${prefix}_rn_${idx}`,
          elementType: "text",
          bounds: [mx + 14, ry + 14, 34, 22],
          content: { text: r.n, fontSize: 13, bold: true, color: "$primary", align: ["left", "top"] },
        },
        {
          elementId: `${prefix}_rt_${idx}`,
          elementType: "text",
          bounds: [mx + 46, ry + 12, leftW - 130, 24],
          content: { text: r.t, fontSize: 13.5, bold: true, color: "$text", align: ["left", "top"] },
        },
        {
          elementId: `${prefix}_pill_${idx}`,
          elementType: "shape",
          shapeName: "roundRect",
          adjustments: [50000],
          bounds: [mx + leftW - 72, ry + 13, 58, 20],
          fill: { type: "solid", color: idx < 2 ? "$primary" : "$border" },
        },
        {
          elementId: `${prefix}_pt_${idx}`,
          elementType: "text",
          bounds: [mx + leftW - 72, ry + 13, 58, 20],
          content: { text: r.s, fontSize: 9.5, bold: true, color: idx < 2 ? "$bg" : "$text", align: ["center", "middle"] },
        },
        {
          elementId: `${prefix}_rd_${idx}`,
          elementType: "text",
          bounds: [mx + 46, ry + 42, leftW - 60, Math.max(24, rowH - 52)],
          content: { text: r.d, fontSize: 11.5, color: "$muted", lineHeight: 1.4, align: ["left", "top"] },
        },
      );
    });
    const bigH = Math.round(totalH * 0.58);
    const smallY = top + bigH + gap;
    const smallH = totalH - bigH - gap;
    const smallW = Math.round((rightW - gap) / 2);
    items.push(
      ...slot("hero", [rightX, top, rightW, bigH], "主实证图位", "核心界面或现场全景"),
      ...slot("d1", [rightX, smallY, smallW, smallH], "细节 01", "局部放大"),
      ...slot("d2", [rightX + smallW + gap, smallY, rightW - smallW - gap, smallH], "细节 02", "结果佐证"),
    );
    return items;
  }
  // slant-collage (staggered editorial gallery)
  const w1 = Math.round(totalW * 0.44);
  const w2 = Math.round(totalW * 0.30);
  const w3 = totalW - w1 - w2 - gap * 2;
  return [
    ...slot("s1", [mx, top, w1, Math.round(totalH * 0.86)], "主焦图位", "上对齐主图"),
    ...slot("s2", [mx + w1 + gap, top + Math.round(totalH * 0.14), w2, Math.round(totalH * 0.86)], "错层中图", "下沉 14% 形成视觉律动"),
    ...slot("s3", [mx + w1 + w2 + gap * 2, top + Math.round(totalH * 0.06), w3, Math.round(totalH * 0.72)], "补充竖图", "辅助细节"),
  ];
}

function buildWireframeElements(kind) {
  const [cw, ch] = getSlideSize();
  const prefix = `wf_${Date.now().toString(36).slice(-4)}`;
  if (kind === "mobile-frame") {
    const fw = Math.round(cw * 0.24);
    const fh = Math.round(ch * 0.72);
    const fx = Math.round(cw * 0.66);
    const fy = Math.round(ch * 0.16);
    return [
      {
        elementId: `${prefix}_shell`,
        elementType: "shape",
        shapeName: "roundRect",
        adjustments: [12000],
        bounds: [fx, fy, fw, fh],
        fill: { type: "solid", color: "$bg" },
        border: { color: "$text", width: 2 },
      },
      {
        elementId: `${prefix}_notch`,
        elementType: "shape",
        shapeName: "roundRect",
        adjustments: [50000],
        bounds: [fx + Math.round(fw * 0.34), fy + 10, Math.round(fw * 0.32), 8],
        fill: { type: "solid", color: "$border" },
      },
      {
        elementId: `${prefix}_hero`,
        elementType: "shape",
        shapeName: "roundRect",
        adjustments: [8000],
        bounds: [fx + 14, fy + 32, fw - 28, Math.round(fh * 0.26)],
        fill: { type: "solid", color: "$primary" },
      },
      {
        elementId: `${prefix}_hero_txt`,
        elementType: "text",
        bounds: [fx + 22, fy + 44, fw - 44, 34],
        content: { text: "核心状态总览\n99.4% 健康度", fontSize: 11, bold: true, color: "$bg", lineHeight: 1.3 },
      },
      {
        elementId: `${prefix}_c1`,
        elementType: "shape",
        shapeName: "roundRect",
        adjustments: [8000],
        bounds: [fx + 14, fy + 44 + Math.round(fh * 0.26), fw - 28, Math.round(fh * 0.22)],
        fill: { type: "solid", color: "$surface" },
        border: { color: "$border", width: 1 },
      },
      {
        elementId: `${prefix}_c2`,
        elementType: "shape",
        shapeName: "roundRect",
        adjustments: [8000],
        bounds: [fx + 14, fy + 56 + Math.round(fh * 0.48), fw - 28, Math.round(fh * 0.22)],
        fill: { type: "solid", color: "$surface" },
        border: { color: "$border", width: 1 },
      },
    ];
  }
  // saas-window (clean Stripe/Linear-style abstract SaaS browser wireframe)
  const wx = Math.round(cw * 0.44);
  const wy = Math.round(ch * 0.18);
  const ww = Math.round(cw * 0.50);
  const wh = Math.round(ch * 0.66);
  const barH = 28;
  const sideW = Math.round(ww * 0.22);
  const bodyX = wx + sideW + 14;
  const bodyW = ww - sideW - 28;
  const kpiW = Math.round((bodyW - 12) / 2);
  return [
    {
      elementId: `${prefix}_win`,
      elementType: "shape",
      shapeName: "roundRect",
      adjustments: [5000],
      bounds: [wx, wy, ww, wh],
      fill: { type: "solid", color: "$bg" },
      border: { color: "$border", width: 1.5 },
    },
    {
      elementId: `${prefix}_top`,
      elementType: "shape",
      shapeName: "rect",
      bounds: [wx + 1, wy + 1, ww - 2, barH],
      fill: { type: "solid", color: "$surface" },
    },
    {
      elementId: `${prefix}_url`,
      elementType: "text",
      role: "note",
      bounds: [wx + 16, wy + 6, ww - 32, 16],
      content: { text: "● ● ●   app.product.local / dashboard", align: ["left", "middle"] },
    },
    {
      elementId: `${prefix}_side`,
      elementType: "shape",
      shapeName: "rect",
      bounds: [wx + 1, wy + barH + 1, sideW, wh - barH - 2],
      fill: { type: "solid", color: "$surface" },
    },
    {
      elementId: `${prefix}_nav1`,
      elementType: "shape",
      shapeName: "roundRect",
      adjustments: [12000],
      bounds: [wx + 12, wy + barH + 18, sideW - 24, 18],
      fill: { type: "solid", color: "$primary" },
    },
    {
      elementId: `${prefix}_nav2`,
      elementType: "shape",
      shapeName: "roundRect",
      adjustments: [12000],
      bounds: [wx + 12, wy + barH + 46, sideW - 32, 14],
      fill: { type: "solid", color: "$border" },
    },
    {
      elementId: `${prefix}_nav3`,
      elementType: "shape",
      shapeName: "roundRect",
      adjustments: [12000],
      bounds: [wx + 12, wy + barH + 70, sideW - 28, 14],
      fill: { type: "solid", color: "$border" },
    },
    {
      elementId: `${prefix}_kpi1`,
      elementType: "shape",
      shapeName: "roundRect",
      adjustments: [8000],
      bounds: [bodyX, wy + barH + 16, kpiW, 64],
      fill: { type: "solid", color: "$surface" },
      border: { color: "$border", width: 1 },
    },
    {
      elementId: `${prefix}_kpi1_t`,
      elementType: "text",
      bounds: [bodyX + 12, wy + barH + 24, kpiW - 24, 46],
      content: { text: "核心吞吐\n128.4k / s", fontSize: 12, bold: true, color: "$primary", lineHeight: 1.3 },
    },
    {
      elementId: `${prefix}_kpi2`,
      elementType: "shape",
      shapeName: "roundRect",
      adjustments: [8000],
      bounds: [bodyX + kpiW + 12, wy + barH + 16, kpiW, 64],
      fill: { type: "solid", color: "$surface" },
      border: { color: "$border", width: 1 },
    },
    {
      elementId: `${prefix}_kpi2_t`,
      elementType: "text",
      bounds: [bodyX + kpiW + 24, wy + barH + 24, kpiW - 24, 46],
      content: { text: "SLA 可用率\n99.98%", fontSize: 12, bold: true, color: "$accent", lineHeight: 1.3 },
    },
    {
      elementId: `${prefix}_main`,
      elementType: "shape",
      shapeName: "roundRect",
      adjustments: [8000],
      bounds: [bodyX, wy + barH + 94, bodyW, wh - barH - 110],
      fill: { type: "solid", color: "$surface" },
      border: { color: "$border", width: 1 },
    },
    {
      elementId: `${prefix}_main_lbl`,
      elementType: "text",
      role: "note",
      bounds: [bodyX + 14, wy + barH + 106, bodyW - 28, 22],
      content: { text: "抽象产品主视图区域（可替换为原生图表或关键业务流程条）" },
    },
  ];
}

let clipboardElement = null;

function buildCompositeElements(kind) {
  const [cw, ch] = getSlideSize();
  const s = cw / 960;
  const rx = (v) => Math.round(v * s);
  const ry = (v) => Math.round(v * (ch / 540));
  const prefix = `cmp_${Date.now().toString(36).slice(-4)}`;

  if (kind === "kpi-spotlight") {
    const items = [
      { num: "99.98%", label: "系统可用性 SLA", sub: "较上季度 +0.12%" },
      { num: "3.4×", label: "交付效率提升", sub: "纯本地零外部等待" },
      { num: "-68%", label: "人工返工成本", sub: "画布直改 + 确定性导出" },
    ];
    const colW = rx(260);
    const gap = rx(36);
    const startX = rx(54);
    const topY = ry(170);
    const out = [];
    items.forEach((it, idx) => {
      const x = startX + idx * (colW + gap);
      if (idx > 0) {
        out.push({
          elementId: `${prefix}_div_${idx}`,
          elementType: "line",
          bounds: [x - Math.round(gap / 2), topY + ry(8), 0, ry(140)],
          stroke: { color: "$border", width: 1 },
        });
      }
      out.push(
        {
          elementId: `${prefix}_num_${idx}`,
          elementType: "text",
          bounds: [x, topY, colW, ry(66)],
          content: { text: it.num, fontSize: 42, bold: true, color: idx === 0 ? "$primary" : "$text", align: ["left", "top"] },
        },
        {
          elementId: `${prefix}_lbl_${idx}`,
          elementType: "text",
          role: "label",
          bounds: [x, topY + ry(72), colW, ry(28)],
          content: { text: it.label, fontSize: 15, bold: true, color: "$text", align: ["left", "top"] },
        },
        {
          elementId: `${prefix}_sub_${idx}`,
          elementType: "text",
          role: "note",
          bounds: [x, topY + ry(104), colW, ry(36)],
          content: { text: it.sub, fontSize: 12, color: "$muted", align: ["left", "top"] },
        },
      );
    });
    return out;
  }

  if (kind === "process-chain") {
    const steps = [
      { icon: "fas:wand-magic-sparkles", num: "01", title: "AI 生成结构", desc: "按设计路由表输出语义 PPTD 文稿与主题变量" },
      { icon: "fas:sliders", num: "02", title: "画布交互微调", desc: "本地 Studio 拖拽对齐、换肤与快照版本管理" },
      { icon: "fas:file-export", num: "03", title: "原生导出交付", desc: "一键编译为原生可编辑 PPTX 与平滑切换" },
    ];
    const colW = rx(244);
    const gap = rx(54);
    const startX = rx(60);
    const topY = ry(175);
    const out = [];
    steps.forEach((st, idx) => {
      const x = startX + idx * (colW + gap);
      out.push(
        {
          elementId: `${prefix}_ico_${idx}`,
          elementType: "icon",
          iconName: st.icon,
          fill: { type: "solid", color: "$primary" },
          bounds: [x, topY, rx(28), ry(28)],
        },
        {
          elementId: `${prefix}_num_${idx}`,
          elementType: "text",
          bounds: [x + rx(38), topY + ry(2), rx(60), ry(24)],
          content: { text: `STEP ${st.num}`, fontSize: 12, bold: true, color: "$primary", align: ["left", "middle"] },
        },
        {
          elementId: `${prefix}_rule_${idx}`,
          elementType: "line",
          bounds: [x, topY + ry(40), colW, 0],
          stroke: { color: "$border", width: 1 },
        },
        {
          elementId: `${prefix}_t_${idx}`,
          elementType: "text",
          bounds: [x, topY + ry(54), colW, ry(30)],
          content: { text: st.title, fontSize: 16, bold: true, color: "$text", align: ["left", "top"] },
        },
        {
          elementId: `${prefix}_d_${idx}`,
          elementType: "text",
          bounds: [x, topY + ry(88), colW, ry(64)],
          content: { text: st.desc, fontSize: 12.5, color: "$muted", lineHeight: 1.45, align: ["left", "top"] },
        },
      );
      if (idx < steps.length - 1) {
        out.push({
          elementId: `${prefix}_arr_${idx}`,
          elementType: "line",
          bounds: [x + colW + rx(10), topY + ry(14), gap - rx(20), 0],
          stroke: { color: "$primary", width: 1.5 },
          endArrow: "triangle",
        });
      }
    });
    return out;
  }

  if (kind === "versus-split") {
    const leftX = rx(56);
    const rightX = rx(516);
    const colW = rx(388);
    const topY = ry(148);
    return [
      {
        elementId: `${prefix}_mid`,
        elementType: "line",
        bounds: [rx(480), topY, 0, ry(270)],
        stroke: { color: "$border", width: 1 },
      },
      {
        elementId: `${prefix}_lt`,
        elementType: "text",
        bounds: [leftX, topY, colW, ry(34)],
        content: { text: "传统方案痛点", fontSize: 18, bold: true, color: "$muted", align: ["left", "top"] },
      },
      {
        elementId: `${prefix}_lb`,
        elementType: "text",
        bounds: [leftX, topY + ry(48), colW, ry(210)],
        content: {
          text: "• 强依赖云端黑盒与外部账号，数据难出内网\n• 导出后图文错位、大量卡片堆砌难以二次编辑\n• 每次微调都要整页重写，人工无法精准介入",
          fontSize: 13.5,
          color: "$muted",
          lineHeight: 1.65,
          align: ["left", "top"],
        },
      },
      {
        elementId: `${prefix}_rt`,
        elementType: "text",
        bounds: [rightX, topY, colW, ry(34)],
        content: { text: "纯本地 OpenPPT 方案", fontSize: 18, bold: true, color: "$primary", align: ["left", "top"] },
      },
      {
        elementId: `${prefix}_rb`,
        elementType: "text",
        bounds: [rightX, topY + ry(48), colW, ry(210)],
        content: {
          text: "• 100% 离线纯 Python 驱动，零 Node.js 与外部依赖\n• 原生可编辑 OOXML 图形/图表/矢量图标与平滑切换\n• 画布直改 + 快照回滚 + 圈选批注的闭环协同",
          fontSize: 13.5,
          color: "$text",
          lineHeight: 1.65,
          align: ["left", "top"],
        },
      },
    ];
  }

  if (kind === "takeaway-bar") {
    return [
      {
        elementId: `${prefix}_tb_bg`,
        elementType: "shape",
        shapeName: "roundRect",
        adjustments: [4000],
        bounds: [rx(48), ry(450), rx(864), ry(38)],
        fill: { type: "solid", color: "$surface" },
        border: { color: "$border", width: 1 },
      },
      {
        elementId: `${prefix}_tb_lbl`,
        elementType: "text",
        bounds: [rx(64), ry(450), rx(88), ry(38)],
        content: { text: "核心结论", fontSize: 11.5, bold: true, color: "$primary", align: ["left", "middle"] },
      },
      {
        elementId: `${prefix}_tb_sep`,
        elementType: "line",
        bounds: [rx(148), ry(460), 0, ry(18)],
        stroke: { color: "$border", width: 1 },
      },
      {
        elementId: `${prefix}_tb_txt`,
        elementType: "text",
        bounds: [rx(164), ry(450), rx(732), ry(38)],
        content: { text: "在此用一句话收口本页的核心判断、适用边界或下一步动作。", fontSize: 12, color: "$text", align: ["left", "middle"] },
      },
    ];
  }

  if (kind === "kpi-band-4") {
    const metrics = [
      { val: "≤ 10 s", lbl: "端到端响应时间" },
      { val: "40%–60%", lbl: "综合成本优化空间" },
      { val: "7 × 24", lbl: "持续运行保障" },
      { val: "100%", lbl: "本地离线可控" },
    ];
    const startX = rx(48);
    const totalW = rx(864);
    const topY = ry(368);
    const boxH = ry(74);
    const colW = Math.floor(totalW / 4);
    const out = [
      {
        elementId: `${prefix}_kb_bg`,
        elementType: "shape",
        shapeName: "roundRect",
        adjustments: [5000],
        bounds: [startX, topY, totalW, boxH],
        fill: { type: "solid", color: "$surface" },
        border: { color: "$border", width: 1 },
      },
    ];
    metrics.forEach((m, idx) => {
      const x = startX + idx * colW;
      if (idx > 0) {
        out.push({
          elementId: `${prefix}_kb_sep_${idx}`,
          elementType: "line",
          bounds: [x, topY + ry(14), 0, boxH - ry(28)],
          stroke: { color: "$border", width: 1 },
        });
      }
      out.push(
        {
          elementId: `${prefix}_kb_v_${idx}`,
          elementType: "text",
          bounds: [x + rx(10), topY + ry(10), colW - rx(20), ry(34)],
          content: { text: m.val, fontSize: 22, bold: true, color: idx === 0 ? "$primary" : "$text", align: ["center", "middle"] },
        },
        {
          elementId: `${prefix}_kb_l_${idx}`,
          elementType: "text",
          bounds: [x + rx(10), topY + ry(44), colW - rx(20), ry(20)],
          content: { text: m.lbl, fontSize: 10.5, color: "$muted", align: ["center", "middle"] },
        },
      );
    });
    return out;
  }

  if (kind === "flow-5step") {
    const steps = [
      { n: "01", t: "输入接入", d: "统一入口与鉴权" },
      { n: "02", t: "识别研判", d: "规则或模型分析" },
      { n: "03", t: "分级派单", d: "按责任与时限流转" },
      { n: "04", t: "协同处置", d: "超时升级与留痕" },
      { n: "05", t: "复盘归档", d: "指标统计与优化" },
    ];
    const startX = rx(48);
    const stepW = rx(156);
    const gap = rx(21);
    const topY = ry(120);
    const stepH = ry(82);
    const out = [];
    steps.forEach((st, idx) => {
      const x = startX + idx * (stepW + gap);
      out.push(
        {
          elementId: `${prefix}_fs_box_${idx}`,
          elementType: "shape",
          shapeName: "roundRect",
          adjustments: [6000],
          bounds: [x, topY, stepW, stepH],
          fill: { type: "solid", color: "$surface" },
          border: { color: idx === 0 || idx === 4 ? "$primary" : "$border", width: 1 },
        },
        {
          elementId: `${prefix}_fs_n_${idx}`,
          elementType: "text",
          bounds: [x + rx(12), topY + ry(10), rx(36), ry(16)],
          content: { text: st.n, fontSize: 10.5, bold: true, color: "$primary", align: ["left", "top"] },
        },
        {
          elementId: `${prefix}_fs_t_${idx}`,
          elementType: "text",
          bounds: [x + rx(12), topY + ry(32), stepW - rx(24), ry(22)],
          content: { text: st.t, fontSize: 13.5, bold: true, color: "$text", align: ["left", "top"] },
        },
        {
          elementId: `${prefix}_fs_d_${idx}`,
          elementType: "text",
          bounds: [x + rx(12), topY + ry(57), stepW - rx(24), ry(18)],
          content: { text: st.d, fontSize: 10.5, color: "$muted", align: ["left", "top"] },
        },
      );
      if (idx < steps.length - 1) {
        out.push({
          elementId: `${prefix}_fs_arr_${idx}`,
          elementType: "line",
          bounds: [x + stepW + rx(3), topY + Math.round(stepH / 2), gap - rx(6), 0],
          stroke: { color: "$primary", width: 1.5 },
          endArrow: "triangle",
        });
      }
    });
    return out;
  }

  if (kind === "portfolio-4col") {
    const cols = [
      { k: "MODULE 01", t: "核心产品线 A", d: "面向核心高频场景的一体化解决方案。", kv: "对象：业务团队\n状态：已上线" },
      { k: "MODULE 02", t: "核心产品线 B", d: "解决跨系统数据协同与流程联动问题。", kv: "对象：运营管理\n状态：试点中" },
      { k: "MODULE 03", t: "核心产品线 C", d: "支持指标监测、趋势分析与异常预警。", kv: "对象：管理层\n状态：已上线" },
      { k: "MODULE 04", t: "场景扩展包 D", d: "按行业需求灵活拼装的扩展能力。", kv: "对象：行业客户\n状态：按需交付" },
    ];
    const startX = rx(48);
    const colW = rx(204);
    const gap = rx(16);
    const topY = ry(124);
    const cardH = ry(310);
    const imgH = ry(114);
    const out = [];
    cols.forEach((c, idx) => {
      const x = startX + idx * (colW + gap);
      out.push(
        {
          elementId: `${prefix}_pf_card_${idx}`,
          elementType: "shape",
          shapeName: "roundRect",
          adjustments: [6000],
          bounds: [x, topY, colW, cardH],
          fill: { type: "solid", color: "$surface" },
          border: { color: "$border", width: 1 },
        },
        {
          elementId: `${prefix}_pf_img_${idx}`,
          elementType: "shape",
          shapeName: "rect",
          bounds: [x + 1, topY + 1, colW - 2, imgH],
          fill: { type: "solid", color: "$bg" },
          border: { color: "$border", width: 0.75 },
        },
        {
          elementId: `${prefix}_pf_ph_${idx}`,
          elementType: "text",
          bounds: [x + rx(10), topY + ry(44), colW - rx(20), ry(24)],
          content: { text: `16:9 图位 0${idx + 1}`, fontSize: 10.5, color: "$muted", align: ["center", "middle"] },
        },
        {
          elementId: `${prefix}_pf_k_${idx}`,
          elementType: "text",
          bounds: [x + rx(14), topY + imgH + ry(14), colW - rx(28), ry(16)],
          content: { text: c.k, fontSize: 9.5, bold: true, color: "$primary", align: ["left", "top"] },
        },
        {
          elementId: `${prefix}_pf_t_${idx}`,
          elementType: "text",
          bounds: [x + rx(14), topY + imgH + ry(34), colW - rx(28), ry(24)],
          content: { text: c.t, fontSize: 14, bold: true, color: "$text", align: ["left", "top"] },
        },
        {
          elementId: `${prefix}_pf_d_${idx}`,
          elementType: "text",
          bounds: [x + rx(14), topY + imgH + ry(64), colW - rx(28), ry(56)],
          content: { text: c.d, fontSize: 11.5, color: "$muted", lineHeight: 1.45, align: ["left", "top"] },
        },
        {
          elementId: `${prefix}_pf_hr_${idx}`,
          elementType: "line",
          bounds: [x + rx(14), topY + cardH - ry(62), colW - rx(28), 0],
          stroke: { color: "$border", width: 1 },
        },
        {
          elementId: `${prefix}_pf_kv_${idx}`,
          elementType: "text",
          bounds: [x + rx(14), topY + cardH - ry(52), colW - rx(28), ry(42)],
          content: { text: c.kv, fontSize: 10.5, color: "$muted", lineHeight: 1.5, align: ["left", "top"] },
        },
      );
    });
    return out;
  }

  if (kind === "layered-arch-5") {
    const layers = [
      { lbl: "应用展示层", chips: ["总览看板", "业务工作台", "移动端", "开放 API"] },
      { lbl: "智能能力层", chips: ["核心算法", "规则引擎", "流程编排", "指标计算"] },
      { lbl: "平台服务层", chips: ["账号权限", "消息通知", "事件中心", "日志审计"] },
      { lbl: "接入适配层", chips: ["统一网关", "协议转换", "数据同步", "队列缓冲"] },
      { lbl: "基础底座层", chips: ["计算存储", "数据库", "对象存储", "容器编排"] },
    ];
    const startX = rx(48);
    const startY = ry(116);
    const layerH = ry(52);
    const layerGap = ry(8);
    const spineW = rx(108);
    const chipGap = rx(8);
    const mainRight = rx(768);
    const chipsAreaX = startX + spineW + rx(10);
    const chipW = Math.floor((mainRight - chipsAreaX - chipGap * 3) / 4);
    const out = [];
    layers.forEach((ly, rowIdx) => {
      const y = startY + rowIdx * (layerH + layerGap);
      out.push(
        {
          elementId: `${prefix}_la_sp_${rowIdx}`,
          elementType: "shape",
          shapeName: "roundRect",
          adjustments: [5000],
          bounds: [startX, y, spineW, layerH],
          fill: { type: "solid", color: rowIdx === 1 ? "$primary" : "$surface" },
          border: { color: rowIdx === 1 ? "$primary" : "$border", width: 1 },
        },
        {
          elementId: `${prefix}_la_sl_${rowIdx}`,
          elementType: "text",
          bounds: [startX + rx(6), y, spineW - rx(12), layerH],
          content: { text: ly.lbl, fontSize: 11.5, bold: true, color: rowIdx === 1 ? "$bg" : "$text", align: ["center", "middle"] },
        },
      );
      ly.chips.forEach((chTxt, colIdx) => {
        const cx = chipsAreaX + colIdx * (chipW + chipGap);
        out.push(
          {
            elementId: `${prefix}_la_c_${rowIdx}_${colIdx}`,
            elementType: "shape",
            shapeName: "roundRect",
            adjustments: [5000],
            bounds: [cx, y, chipW, layerH],
            fill: { type: "solid", color: "$surface" },
            border: { color: "$border", width: 0.75 },
          },
          {
            elementId: `${prefix}_la_ct_${rowIdx}_${colIdx}`,
            elementType: "text",
            bounds: [cx + rx(6), y, chipW - rx(12), layerH],
            content: { text: chTxt, fontSize: 11.5, color: "$text", align: ["center", "middle"] },
          },
        );
      });
    });
    const sideX = rx(784);
    const sideW = rx(128);
    const sideH = layerH * 5 + layerGap * 4;
    out.push(
      {
        elementId: `${prefix}_la_side`,
        elementType: "shape",
        shapeName: "roundRect",
        adjustments: [5000],
        bounds: [sideX, startY, sideW, sideH],
        fill: { type: "solid", color: "$surface" },
        border: { color: "$primary", width: 1.2 },
      },
      {
        elementId: `${prefix}_la_side_h`,
        elementType: "text",
        bounds: [sideX + rx(8), startY + ry(14), sideW - rx(16), ry(24)],
        content: { text: "安全与运维", fontSize: 12, bold: true, color: "$primary", align: ["center", "middle"] },
      },
    );
    ["权限审计", "加密传输", "监控告警", "容灾备份", "合规管理"].forEach((g, idx) => {
      const gy = startY + ry(50) + idx * ry(48);
      out.push(
        {
          elementId: `${prefix}_la_g_${idx}`,
          elementType: "shape",
          shapeName: "roundRect",
          adjustments: [4000],
          bounds: [sideX + rx(12), gy, sideW - rx(24), ry(36)],
          fill: { type: "solid", color: "$bg" },
          border: { color: "$border", width: 0.75 },
        },
        {
          elementId: `${prefix}_la_gt_${idx}`,
          elementType: "text",
          bounds: [sideX + rx(14), gy, sideW - rx(28), ry(36)],
          content: { text: g, fontSize: 11, color: "$text", align: ["center", "middle"] },
        },
      );
    });
    const baseY = startY + sideH + ry(12);
    out.push(
      {
        elementId: `${prefix}_la_b1`,
        elementType: "shape",
        shapeName: "roundRect",
        adjustments: [4000],
        bounds: [startX, baseY, rx(424), ry(36)],
        fill: { type: "solid", color: "$surface" },
        border: { color: "$border", width: 0.75 },
      },
      {
        elementId: `${prefix}_la_b1t`,
        elementType: "text",
        bounds: [startX + rx(14), baseY, rx(396), ry(36)],
        content: { text: "部署形态：本地私有化 / 混合云 / 独立容器集群", fontSize: 11, color: "$muted", align: ["left", "middle"] },
      },
      {
        elementId: `${prefix}_la_b2`,
        elementType: "shape",
        shapeName: "roundRect",
        adjustments: [4000],
        bounds: [startX + rx(440), baseY, rx(424), ry(36)],
        fill: { type: "solid", color: "$surface" },
        border: { color: "$border", width: 0.75 },
      },
      {
        elementId: `${prefix}_la_b2t`,
        elementType: "text",
        bounds: [startX + rx(454), baseY, rx(396), ry(36)],
        content: { text: "生态对接：上下游业务系统 / 统一认证 / 第三方接口", fontSize: 11, color: "$muted", align: ["left", "middle"] },
      },
    );
    return out;
  }

  if (kind === "stacked-roadmap") {
    const startX = rx(48);
    const totalW = rx(864);
    const barY = ry(144);
    const barH = ry(20);
    const seg1 = Math.round(totalW * 0.56);
    const seg2 = Math.round(totalW * 0.24);
    const seg3 = totalW - seg1 - seg2;
    const out = [
      {
        elementId: `${prefix}_sr_lbl`,
        elementType: "text",
        bounds: [startX, ry(118), totalW, ry(20)],
        content: { text: "总体进展分布（示例：已完成 56% · 进行中 24% · 待启动 20%）", fontSize: 11.5, bold: true, color: "$text", align: ["left", "top"] },
      },
      {
        elementId: `${prefix}_sr_s1`,
        elementType: "shape",
        shapeName: "rect",
        bounds: [startX, barY, seg1, barH],
        fill: { type: "solid", color: "$primary" },
      },
      {
        elementId: `${prefix}_sr_s2`,
        elementType: "shape",
        shapeName: "rect",
        bounds: [startX + seg1, barY, seg2, barH],
        fill: { type: "solid", color: "$accent" },
      },
      {
        elementId: `${prefix}_sr_s3`,
        elementType: "shape",
        shapeName: "rect",
        bounds: [startX + seg1 + seg2, barY, seg3, barH],
        fill: { type: "solid", color: "$border" },
      },
    ];
    const steps = [
      { p: "阶段 01", t: "调研盘点", d: "明确范围\n与验收标准", h: 120 },
      { p: "阶段 02", t: "打通底座", d: "数据接入\n与基础配置", h: 146 },
      { p: "阶段 03", t: "核心试点", d: "关键场景\n小范围验证", h: 172 },
      { p: "阶段 04", t: "优化扩面", d: "打磨体验\n并横向复制", h: 198 },
      { p: "阶段 05", t: "常态运营", d: "指标复盘\n与持续迭代", h: 224 },
    ];
    const stepW = rx(160);
    const stepGap = rx(16);
    const bottomY = ry(432);
    steps.forEach((st, idx) => {
      const x = startX + idx * (stepW + stepGap);
      const h = ry(st.h);
      const y = bottomY - h;
      out.push(
        {
          elementId: `${prefix}_sr_col_${idx}`,
          elementType: "shape",
          shapeName: "roundRect",
          adjustments: [5000],
          bounds: [x, y, stepW, h],
          fill: { type: "solid", color: "$surface" },
          border: { color: idx === 4 ? "$primary" : "$border", width: idx === 4 ? 1.4 : 1 },
        },
        {
          elementId: `${prefix}_sr_p_${idx}`,
          elementType: "text",
          bounds: [x + rx(12), y + ry(12), stepW - rx(24), ry(18)],
          content: { text: st.p, fontSize: 10, bold: true, color: "$primary", align: ["left", "top"] },
        },
        {
          elementId: `${prefix}_sr_t_${idx}`,
          elementType: "text",
          bounds: [x + rx(12), y + ry(34), stepW - rx(24), ry(24)],
          content: { text: st.t, fontSize: 13.5, bold: true, color: "$text", align: ["left", "top"] },
        },
        {
          elementId: `${prefix}_sr_d_${idx}`,
          elementType: "text",
          bounds: [x + rx(12), y + ry(64), stepW - rx(24), h - ry(74)],
          content: { text: st.d, fontSize: 11.5, color: "$muted", lineHeight: 1.5, align: ["left", "top"] },
        },
      );
    });
    return out;
  }

  // milestone-timeline
  const milestones = [
    { q: "Q1", title: "引擎开源", desc: "纯 Python CLI + 23 套配色" },
    { q: "Q2", title: "画布升级", desc: "多选对齐与复合组件积木" },
    { q: "Q3", title: "平台嵌入", desc: "?embed=1 沙箱安全接入" },
    { q: "Q4", title: "生态共建", desc: "社区模板库与企业插件" },
  ];
  const startX = rx(64);
  const stepX = rx(218);
  const axisY = ry(255);
  const out = [
    {
      elementId: `${prefix}_axis`,
      elementType: "line",
      bounds: [startX, axisY, stepX * 3 + rx(140), 0],
      stroke: { color: "$border", width: 2 },
    },
  ];
  milestones.forEach((m, idx) => {
    const x = startX + idx * stepX;
    out.push(
      {
        elementId: `${prefix}_dot_${idx}`,
        elementType: "shape",
        shapeName: "ellipse",
        bounds: [x, axisY - ry(7), rx(14), ry(14)],
        fill: { type: "solid", color: idx === 0 ? "$primary" : "$accent" },
      },
      {
        elementId: `${prefix}_q_${idx}`,
        elementType: "text",
        bounds: [x, axisY - ry(42), rx(160), ry(26)],
        content: { text: m.q, fontSize: 15, bold: true, color: "$primary", align: ["left", "bottom"] },
      },
      {
        elementId: `${prefix}_mt_${idx}`,
        elementType: "text",
        bounds: [x, axisY + ry(22), rx(184), ry(28)],
        content: { text: m.title, fontSize: 15, bold: true, color: "$text", align: ["left", "top"] },
      },
      {
        elementId: `${prefix}_md_${idx}`,
        elementType: "text",
        bounds: [x, axisY + ry(52), rx(184), ry(48)],
        content: { text: m.desc, fontSize: 12, color: "$muted", lineHeight: 1.4, align: ["left", "top"] },
      },
    );
  });
  return out;
}

function applyStyleRecipe(recipe) {
  const page = currentPage();
  if (!page?.obj?.elements?.length) return;
  const presets = {
    sharp: { adj: 2000, radius: 2, label: "锐利紧凑" },
    soft: { adj: 8000, radius: 8, label: "柔和平衡" },
    rounded: { adj: 16000, radius: 14, label: "大圆角" },
    pill: { adj: 32000, radius: 22, label: "胶囊通透" },
  };
  const cfg = presets[recipe] || presets.soft;
  pushUndoSnapshot();
  for (const raw of page.obj.elements) {
    const { type, spec } = unwrapElement(raw);
    if (type === "shape" && (spec.shapeName === "roundRect" || spec.shapeName === "rect")) {
      spec.shapeName = recipe === "sharp" ? "rect" : "roundRect";
      if (recipe !== "sharp") spec.adjustments = [cfg.adj];
      else delete spec.adjustments;
    } else if (type === "image" && !spec.isBackdrop) {
      spec.borderRadius = cfg.radius;
    }
  }
  document.querySelectorAll(".style-recipe-btn").forEach((b) => {
    b.classList.toggle("is-active", b.dataset.recipe === recipe);
  });
  syncCurrentPageYamlFromObj();
  markDirty();
  renderAll();
  toast(`已应用风格配方：${cfg.label}`, "success");
}

for (const btn of document.querySelectorAll("[data-recipe]")) {
  btn.addEventListener("click", () => applyStyleRecipe(btn.dataset.recipe));
}

for (const btn of document.querySelectorAll("[data-composite]")) {
  btn.addEventListener("click", () => {
    const kind = btn.dataset.composite;
    closeAllPillPopovers();
    insertElements(buildCompositeElements(kind));
    toast(`已插入复合组件（${kind}）`, "success");
  });
}

for (const btn of document.querySelectorAll("[data-photogrid]")) {
  btn.addEventListener("click", () => {
    const kind = btn.dataset.photogrid;
    closeAllPillPopovers();
    insertElements(buildPhotoGridElements(kind));
    toast(`已插入多图拼图栅格（${kind}）`, "success");
  });
}

for (const btn of document.querySelectorAll("[data-wireframe]")) {
  btn.addEventListener("click", () => {
    const kind = btn.dataset.wireframe;
    closeAllPillPopovers();
    insertElements(buildWireframeElements(kind));
    toast(`已插入抽象产品原型组件（${kind}）`, "success");
  });
}

// Slide management
function syncManifestPages() {
  state.manifestObj.pages = state.pages.map((p) => p.path);
  state.manifestText = state.manifestText.trimStart().startsWith("{")
    ? JSON.stringify(state.manifestObj, null, 2) + "\n"
    : dumpYaml(state.manifestObj) + "\n";
  markDirty();
}

dom.btnAddSlide.addEventListener("click", () => {
  const nextNum = String(state.pages.length + 1).padStart(2, "0");
  const newPath = `pages/${nextNum}_${Date.now().toString(36).slice(-3)}.page`;
  const obj = {
    pageType: "content",
    background: { type: "solid", color: "$bg" },
    elements: [
      {
        elementId: "e0",
        elementType: "text",
        bounds: [48, 44, 620, 44],
        content: { text: "新页面结论标题", fontSize: 24, bold: true, color: "$text", align: ["left", "top"] },
      },
    ],
  };
  const useJson = currentPage()?.isJson ?? false;
  state.pages.splice(state.currentIndex + 1, 0, {
    path: newPath,
    isJson: useJson,
    content: (useJson ? JSON.stringify(obj, null, 2) : dumpYaml(obj)) + "\n",
    obj,
    dirty: true,
  });
  state.currentIndex += 1;
  state.selectedElIndex = null;
  syncManifestPages();
  renderAll();
  toast("已新建空白页");
});

dom.btnDupSlide.addEventListener("click", () => {
  const page = currentPage();
  if (!page) return;
  const copyObj = parseYaml(page.content);
  const newPath = `pages/${String(state.pages.length + 1).padStart(2, "0")}_copy_${Date.now().toString(36).slice(-3)}.page`;
  state.pages.splice(state.currentIndex + 1, 0, {
    path: newPath,
    isJson: page.isJson,
    content: (page.isJson ? JSON.stringify(copyObj, null, 2) : dumpYaml(copyObj)) + "\n",
    obj: copyObj,
    dirty: true,
  });
  state.currentIndex += 1;
  syncManifestPages();
  renderAll();
  toast("已复制当前页");
});

dom.btnMoveUp.addEventListener("click", () => {
  if (state.currentIndex <= 0) return;
  const [p] = state.pages.splice(state.currentIndex, 1);
  state.pages.splice(state.currentIndex - 1, 0, p);
  state.currentIndex -= 1;
  syncManifestPages();
  renderAll();
});

dom.btnMoveDown.addEventListener("click", () => {
  if (state.currentIndex >= state.pages.length - 1) return;
  const [p] = state.pages.splice(state.currentIndex, 1);
  state.pages.splice(state.currentIndex + 1, 0, p);
  state.currentIndex += 1;
  syncManifestPages();
  renderAll();
});

dom.btnDelSlide.addEventListener("click", () => {
  if (state.pages.length <= 1) {
    toast("至少保留 1 页幻灯片", "error");
    return;
  }
  state.pages.splice(state.currentIndex, 1);
  state.currentIndex = Math.max(0, state.currentIndex - 1);
  state.selectedElIndex = null;
  syncManifestPages();
  renderAll();
  toast("已删除页面");
});

// Undo / Redo
dom.btnUndo.addEventListener("click", () => {
  const snap = state.undoStack.pop();
  if (!snap) return;
  const page = state.pages[snap.pageIndex];
  if (!page) return;
  state.redoStack.push({ pageIndex: snap.pageIndex, content: page.content });
  page.content = snap.content;
  page.obj = parseYaml(snap.content) || { elements: [] };
  state.currentIndex = snap.pageIndex;
  markDirty();
  updateUndoButtons();
  renderAll();
});

dom.btnRedo.addEventListener("click", () => {
  const snap = state.redoStack.pop();
  if (!snap) return;
  const page = state.pages[snap.pageIndex];
  if (!page) return;
  state.undoStack.push({ pageIndex: snap.pageIndex, content: page.content });
  page.content = snap.content;
  page.obj = parseYaml(snap.content) || { elements: [] };
  state.currentIndex = snap.pageIndex;
  markDirty();
  updateUndoButtons();
  renderAll();
});

// Zoom controls
dom.btnZoomIn.addEventListener("click", () => {
  state.zoom = Math.min(2.2, +(state.actualScale + 0.15).toFixed(2));
  renderCurrentSlide();
});
dom.btnZoomOut.addEventListener("click", () => {
  state.zoom = Math.max(0.35, +(state.actualScale - 0.15).toFixed(2));
  renderCurrentSlide();
});
dom.btnZoomFit.addEventListener("click", () => {
  state.zoom = "fit";
  renderCurrentSlide();
});
window.addEventListener("resize", () => {
  if (state.presenting) renderPresentSlide();
  else if (state.zoom === "fit") renderCurrentSlide();
});

// Click blank stage to deselect & close popovers
dom.stageViewport.addEventListener("pointerdown", (e) => {
  dom.exportPopover.hidden = true;
  if (e.target === dom.stageViewport || e.target.classList.contains("pptd-slide-surface")) {
    state.selectedElIndex = null;
    renderCurrentSlide();
    renderInspector();
    renderQuickFormatBar();
  }
});

// Drawer & Rail toggles
dom.btnToggleRail.addEventListener("click", () => setRailOpen(!state.railOpen));
dom.btnToggleDrawer.addEventListener("click", () => setDrawerOpen(!state.drawerOpen));
dom.btnCloseDrawer.addEventListener("click", () => setDrawerOpen(false));

for (const btn of document.querySelectorAll(".tab-btn")) {
  btn.addEventListener("click", () => activateTab(btn.dataset.tab));
}

// Export Popover & Transition segmented toggle
dom.btnExportMenu.addEventListener("click", (e) => {
  e.stopPropagation();
  dom.exportPopover.hidden = !dom.exportPopover.hidden;
});
document.addEventListener("click", (e) => {
  if (!dom.exportPopover.hidden && !e.target.closest(".export-anchor")) {
    dom.exportPopover.hidden = true;
  }
});
for (const seg of document.querySelectorAll(".seg-btn")) {
  seg.addEventListener("click", () => {
    state.transition = seg.dataset.transition || "fade";
    for (const s of document.querySelectorAll(".seg-btn")) {
      s.classList.toggle("is-active", s === seg);
    }
  });
}

// Fullscreen Presentation Mode
function renderPresentSlide() {
  const page = currentPage();
  if (!page) return;
  const [w, h] = getSlideSize();
  const scale = Math.min((window.innerWidth - 48) / w, (window.innerHeight - 88) / h);
  dom.presentStage.innerHTML = "";
  dom.presentStage.style.width = `${Math.round(w * scale)}px`;
  dom.presentStage.style.height = `${Math.round(h * scale)}px`;

  const host = document.createElement("div");
  host.style.width = `${w}px`;
  host.style.height = `${h}px`;
  host.style.transform = `scale(${scale})`;
  host.style.transformOrigin = "top left";
  const { slide } = renderSlideToElement(page.obj, state.manifestObj, {
    resolveAssetUrl,
    onIconMissing: scheduleMissingIconFetch,
    onSvgMissing: scheduleMissingSvgFetch,
    interactive: false,
  });
  host.appendChild(slide);
  dom.presentStage.appendChild(host);
  dom.presentCounter.textContent = `${state.currentIndex + 1} / ${state.pages.length}`;
}

function enterPresentation() {
  if (!state.pages.length) return;
  state.presenting = true;
  dom.presentOverlay.hidden = false;
  renderPresentSlide();
}

function exitPresentation() {
  state.presenting = false;
  dom.presentOverlay.hidden = true;
}

dom.btnPresent.addEventListener("click", enterPresentation);
dom.presentExit.addEventListener("click", exitPresentation);
dom.presentPrev.addEventListener("click", () => {
  if (state.currentIndex > 0) {
    state.currentIndex -= 1;
    renderPresentSlide();
    renderAll();
  }
});
dom.presentNext.addEventListener("click", () => {
  if (state.currentIndex < state.pages.length - 1) {
    state.currentIndex += 1;
    renderPresentSlide();
    renderAll();
  }
});

// Raw YAML / JSON apply
dom.btnApplyYaml.addEventListener("click", () => {
  const page = currentPage();
  if (!page) return;
  try {
    const parsed = parseYaml(dom.yamlEditor.value);
    if (!parsed || typeof parsed !== "object") throw new Error("根节点必须是对象");
    pushUndoSnapshot();
    page.obj = parsed;
    page.content = dom.yamlEditor.value;
    page.isJson = page.content.trimStart().startsWith("{");
    dom.yamlStatus.textContent = "源码已应用到画布";
    markDirty();
    renderAll();
    toast("已应用源码修改", "success");
  } catch (err) {
    dom.yamlStatus.textContent = `解析错误：${err.message}`;
    toast(`解析错误：${err.message}`, "error");
  }
});

// Save changes
async function saveDeckToDisk({ createSnapshot = false, snapshotNote = "" } = {}) {
  if (state.mode === "embed" && embedAdapter) {
    await embedAdapter.saveChanges({
      manifestContent: state.manifestText,
      pages: state.pages.map((p) => ({ path: p.path, content: p.content })),
      createSnapshot,
      snapshotNote,
    });
    state.dirty = false;
    embedAdapter.notifyDirty(false);
    dom.btnSave.disabled = true;
    dom.btnSave.textContent = "已保存";
    dom.btnSave.classList.remove("is-dirty");
    setStatus("ready", "已同步宿主");
    toast("已同步修改至宿主平台", "success");
    return;
  }

  if (state.mode === "workspace") {
    const res = await fetch("/api/workspace/save", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        manifestContent: state.manifestText,
        pages: state.pages.map((p) => ({ path: p.path, content: p.content })),
        createSnapshot,
        snapshotNote,
      }),
    });
    const data = await res.json();
    if (!res.ok) throw new Error(data.error || "保存失败");
    state.revision = data.revision;
    state.revisions = data.revisions || state.revisions;
    state.dirty = false;
    dom.revBadge.textContent = `v${state.revision}`;
    if (dom.drawerCurRev) dom.drawerCurRev.textContent = `v${state.revision}`;
    dom.btnSave.disabled = true;
    dom.btnSave.textContent = "已保存";
    dom.btnSave.classList.remove("is-dirty");
    setStatus("ready", "已连接");
    renderRevisions();
    toast(createSnapshot ? `已保存并创建快照 v${state.revision}` : `已保存 v${state.revision}`, "success");
    return;
  }

  if (state.mode === "fs-writable" && state.fsRootHandle) {
    await writeFsFile(state.manifestPath, state.manifestText);
    for (const page of state.pages) {
      const target = assertWritableChangePath(state.fsBaseDir, page.path);
      await writeFsFile(target, page.content);
    }
    state.dirty = false;
    dom.btnSave.disabled = true;
    dom.btnSave.textContent = "已保存";
    dom.btnSave.classList.remove("is-dirty");
    setStatus("ready", "已写入");
    toast("已写入授权的本地文件夹", "success");
  }
}

dom.btnSave.addEventListener("click", () => {
  saveDeckToDisk().catch((err) => toast(err.message, "error"));
});

// Validation
dom.btnValidate.addEventListener("click", async () => {
  if (state.mode !== "workspace") return;
  try {
    if (state.dirty) await saveDeckToDisk();
    dom.validationSummary.className = "qa-status-banner";
    dom.validationSummary.textContent = "正在运行本地语法与对比度检查...";
    const res = await fetch("/api/workspace/validate", { method: "POST" });
    const report = await res.json();
    if (!res.ok) throw new Error(report.error || "校验失败");

    if (dom.qaStatPages) dom.qaStatPages.textContent = String(report.pagesChecked ?? state.pages.length);
    if (dom.qaStatErrors) {
      dom.qaStatErrors.textContent = String(report.errors ?? 0);
      dom.qaStatErrors.className = `qa-metric-val ${(report.errors ?? 0) === 0 ? "is-ok" : "is-err"}`;
    }
    if (dom.qaStatWarnings) {
      dom.qaStatWarnings.textContent = String(report.warnings ?? 0);
      dom.qaStatWarnings.className = `qa-metric-val ${(report.warnings ?? 0) === 0 ? "is-ok" : "is-warn"}`;
    }
    dom.validationSummary.className = `qa-status-banner ${report.ok ? "is-pass" : "is-fail"}`;
    const da = report.designAudit;
    const designTag = da
      ? ` · Lv.1 设计分 ${da.score}/100（平均留白 ${Math.round((da.avgWhitespace ?? 0) * 100)}%）`
      : "";
    dom.validationSummary.textContent = report.ok
      ? `${report.pagesChecked} 页通过${designTag}`
      : `发现 ${report.errors} 个错误，${report.warnings} 个警告${designTag}`;
    dom.validationIssues.innerHTML = "";
    for (const issue of report.issues || []) {
      const li = document.createElement("li");
      const level = issue.level || issue.severity || "warning";
      const loc = issue.location || issue.file || "deck";
      li.className = `issue-item ${level}`;
      li.textContent = `[${issue.code}] ${loc}: ${issue.message}`;
      dom.validationIssues.appendChild(li);
    }
    for (const sug of da?.suggestions || []) {
      const li = document.createElement("li");
      li.className = "issue-item warning";
      li.textContent = `[设计建议·${sug.code}] ${sug.location}: ${sug.message}`;
      dom.validationIssues.appendChild(li);
    }
    toast(report.ok ? "文档健康检查通过" : "发现待修复项，请查看面板", report.ok ? "success" : "error");
  } catch (err) {
    dom.validationSummary.className = "qa-status-banner is-fail";
    dom.validationSummary.textContent = `校验失败：${err.message}`;
    toast(err.message, "error");
  }
});

function formatRevNote(rawNote) {
  const s = String(rawNote || "");
  if (/^Confirmed export \(fade\)$/i.test(s)) return "导出存档（淡入淡出）";
  if (/^Confirmed export \(none\)$/i.test(s)) return "导出存档（无切换）";
  return s || "手动快照";
}

// Revisions
function renderRevisions() {
  if (dom.revCountChip) dom.revCountChip.textContent = String(state.revisions.length);
  dom.revisionList.innerHTML = "";
  if (!state.revisions.length) {
    const empty = document.createElement("li");
    empty.className = "empty-well is-clickable";
    empty.setAttribute("role", "button");
    empty.setAttribute("tabindex", "0");
    empty.innerHTML = `
      <svg width="15" height="15" viewBox="0 0 20 20" fill="none"><path d="M10 3.5L16.5 7L10 10.5L3.5 7L10 3.5Z" stroke="currentColor" stroke-width="1.5" stroke-linejoin="round"/><path d="M3.5 11L10 14.5L16.5 11" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/></svg>
      <span>暂无快照，点击创建首个存档</span>
    `;
    empty.addEventListener("click", () => dom.btnCreateSnapshot.click());
    dom.revisionList.appendChild(empty);
    return;
  }
  for (const rev of state.revisions) {
    const li = document.createElement("li");
    li.className = "rev-item";
    const time = new Date(rev.createdAt).toLocaleTimeString("zh-CN", { hour: "2-digit", minute: "2-digit", hour12: false });
    const title = formatRevNote(rev.note);
    li.innerHTML = `
      <div class="rev-item-top">
        <span class="rev-item-title">${escapeHtml(title)}</span>
        <button class="mini-btn" type="button">恢复</button>
      </div>
      <div class="rev-item-meta">v${escapeHtml(rev.revision)} · ${escapeHtml(time)} · ${escapeHtml(rev.pageCount)} 页</div>
    `;
    li.querySelector("button").addEventListener("click", async () => {
      try {
        const res = await fetch(`/api/workspace/revisions/${encodeURIComponent(rev.id)}/restore`, {
          method: "POST",
        });
        const data = await res.json();
        if (!res.ok) throw new Error(data.error || "恢复失败");
        loadDeckIntoState(data.deck, "workspace");
        toast(`已恢复快照 v${rev.revision}`, "success");
      } catch (err) {
        toast(err.message, "error");
      }
    });
    dom.revisionList.appendChild(li);
  }
}

async function createManualSnapshot() {
  if (state.mode !== "workspace") {
    toast("请先挂载本地项目目录后再创建快照", "error");
    return;
  }
  const customNote = dom.snapshotNoteInput?.value?.trim() || "";
  try {
    if (state.dirty) {
      await saveDeckToDisk({
        createSnapshot: true,
        snapshotNote: customNote || `手动快照 v${state.revision + 1}`,
      });
    } else {
      const res = await fetch("/api/workspace/revisions", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ note: customNote || `手动快照 v${state.revision}` }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || "创建快照失败");
      state.revisions = data.revisions || [];
      renderRevisions();
      toast(`已创建版本快照 (${customNote || `v${state.revision}`})`, "success");
    }
    if (dom.snapshotNoteInput) dom.snapshotNoteInput.value = "";
  } catch (err) {
    toast(err.message, "error");
  }
}

dom.btnCreateSnapshot.addEventListener("click", createManualSnapshot);
dom.snapshotNoteInput?.addEventListener("keydown", (e) => {
  if (e.key === "Enter") {
    e.preventDefault();
    createManualSnapshot();
  }
});

// AI Edit Notes
function renderAiNotes() {
  if (dom.aiCountChip) dom.aiCountChip.textContent = String(state.aiNotes.length);
  dom.aiNotesList.innerHTML = "";
  if (!state.aiNotes.length) {
    const empty = document.createElement("li");
    empty.className = "empty-well is-clickable";
    empty.innerHTML = `
      <svg width="15" height="15" viewBox="0 0 20 20" fill="none"><path d="M10 3L11.6 8.4L17 10L11.6 11.6L10 17L8.4 11.6L3 10L8.4 8.4L10 3Z" stroke="currentColor" stroke-width="1.5" stroke-linejoin="round"/></svg>
      <span>暂无待处理修改</span>
    `;
    empty.addEventListener("click", () => dom.quickAiInput?.focus());
    dom.aiNotesList.appendChild(empty);
    return;
  }
  for (const note of state.aiNotes) {
    const li = document.createElement("li");
    li.className = "ai-note-item";
    const targetTag = note.elementIndex !== null && note.elementIndex !== undefined
      ? `${note.pagePath} #${note.elementIndex + 1}`
      : `${note.pagePath} (整页)`;
    li.innerHTML = `
      <div class="ai-note-top">
        <code>${escapeHtml(targetTag)}</code>
        <div class="ai-note-actions">
          <button class="mini-btn" data-act="copy" type="button">复制</button>
          <button class="mini-btn danger" data-act="del" type="button">移除</button>
        </div>
      </div>
      <div>${escapeHtml(note.instruction)}</div>
    `;
    li.querySelector('[data-act="copy"]').addEventListener("click", async () => {
      const promptText = `请修改 ${targetTag}${note.elementSummary ? `（${note.elementSummary}）` : ""}：${note.instruction}`;
      try {
        await navigator.clipboard?.writeText(promptText);
        toast("已复制 AI 修改指令", "success");
      } catch {
        toast("请手动复制指令", "error");
      }
    });
    li.querySelector('[data-act="del"]').addEventListener("click", async () => {
      const res = await fetch(`/api/workspace/ai-notes/${encodeURIComponent(note.id)}`, {
        method: "DELETE",
      });
      const data = await res.json();
      if (res.ok) {
        state.aiNotes = data.notes || [];
        renderAiNotes();
      }
    });
    dom.aiNotesList.appendChild(li);
  }
}

async function submitAiNote(instructionText) {
  const page = currentPage();
  const instruction = String(instructionText || "").trim();
  if (!page || !instruction) {
    toast("请先填写修改说明", "error");
    return false;
  }

  let elementIndex = null;
  let summary = "整页修改";
  let promptText = `请修改 ${page.path}：${instruction}`;

  if (state.selectedElIndex !== null && page.obj?.elements?.[state.selectedElIndex]) {
    elementIndex = state.selectedElIndex;
    const raw = page.obj.elements[elementIndex];
    const { type, spec } = unwrapElement(raw);
    summary = `${type} bounds=${JSON.stringify(spec.bounds || [])}`;
    promptText = `请修改 ${page.path} 的第 ${elementIndex + 1} 个元素（${summary}）：${instruction}`;
  }

  try {
    await navigator.clipboard?.writeText(promptText);
  } catch {
    // ignore clipboard errors
  }

  if (state.mode === "embed" && embedAdapter) {
    embedAdapter.aiAnnotate({
      pagePath: page.path,
      elementId: elementIndex !== null ? unwrapElement(page.obj?.elements?.[elementIndex])?.spec?.elementId : null,
      instruction,
    });
    toast("已发送 AI 改写指令给宿主对话框", "success");
    return true;
  }

  if (state.mode === "workspace") {
    const res = await fetch("/api/workspace/ai-notes", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        pagePath: page.path,
        elementIndex,
        elementSummary: summary,
        instruction,
      }),
    });
    const data = await res.json();
    if (!res.ok) {
      toast(data.error || "写入 AI 队列失败", "error");
      return false;
    }
    state.aiNotes = data.notes || [];
    renderAiNotes();
  }
  toast("已写入 AI 修改队列并复制指令", "success");
  return true;
}

dom.btnSendAiNote.addEventListener("click", async () => {
  if (await submitAiNote(dom.aiNoteInput.value)) dom.aiNoteInput.value = "";
});

dom.btnQuickAiAdd?.addEventListener("click", async () => {
  if (await submitAiNote(dom.quickAiInput.value)) dom.quickAiInput.value = "";
});

dom.quickAiInput?.addEventListener("keydown", async (e) => {
  if (e.key === "Enter") {
    e.preventDefault();
    if (await submitAiNote(dom.quickAiInput.value)) dom.quickAiInput.value = "";
  }
});

// Confirm & Export PPTX
dom.btnExport.addEventListener("click", async () => {
  if (state.mode === "embed" && embedAdapter) {
    if (state.dirty) await saveDeckToDisk();
    embedAdapter.exportPptx({ transition: state.transition });
    dom.exportPopover.hidden = true;
    toast("已请求宿主平台导出 PPTX...", "success");
    return;
  }
  if (state.mode !== "workspace") {
    toast("请先挂载本地项目目录后再导出 PPTX", "error");
    return;
  }
  const label = dom.btnExport.querySelector("span") || dom.btnExport;
  try {
    dom.btnExport.disabled = true;
    label.textContent = "正在本地导出...";
    if (state.dirty) await saveDeckToDisk();

    const res = await fetch("/api/workspace/export", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ transition: state.transition, snapshot: true }),
    });
    const data = await res.json();
    if (!res.ok) throw new Error(data.error || "导出失败");

    dom.exportPopover.hidden = true;
    toast(`导出成功：${data.fileName} (${data.slides} 页 · ${Math.round(data.bytes / 1024)} KB)`, "success");
    const revRes = await fetch("/api/workspace/revisions");
    if (revRes.ok) {
      const revData = await revRes.json();
      state.revisions = revData.revisions || [];
      renderRevisions();
    }
    const a = document.createElement("a");
    a.href = data.downloadUrl;
    a.download = data.fileName;
    document.body.appendChild(a);
    a.click();
    a.remove();
  } catch (err) {
    toast(`导出失败：${err.message}`, "error");
  } finally {
    dom.btnExport.disabled = false;
    label.textContent = "确认并导出 PPTX";
  }
});

function setLoadingOverlay(visible, text = "正在加载 PPTD 文稿...") {
  const host = dom.openDialog?.open ? dom.openDialog : document.body;
  let el = document.getElementById("studioLoadingOverlay");
  if (!visible) {
    if (el) el.remove();
    return;
  }
  if (!el) {
    el = document.createElement("div");
    el.id = "studioLoadingOverlay";
    el.className = "studio-loading-overlay";
    el.innerHTML = '<div class="studio-loading-card"><span class="studio-spinner"></span><span class="studio-loading-text"></span></div>';
  }
  const textNode = el.querySelector(".studio-loading-text");
  if (textNode) textNode.textContent = text;
  if (el.parentElement !== host) host.appendChild(el);
}

function showOpenDialogError(message) {
  if (dom.openDialog?.open) {
    let banner = dom.openDialog.querySelector(".dialog-error-banner");
    if (!banner) {
      banner = document.createElement("div");
      banner.className = "dialog-error-banner";
      dom.openDialog.querySelector(".modal-body")?.prepend(banner);
    }
    banner.textContent = message;
    banner.hidden = false;
  }
  toast(message, "error");
}

function clearOpenDialogError() {
  const banner = dom.openDialog?.querySelector(".dialog-error-banner");
  if (banner) banner.hidden = true;
}

// Server Workspace & SSE
async function openServerWorkspace(dir) {
  clearOpenDialogError();
  setLoadingOverlay(true, "正在加载本地 PPTD 目录...");
  try {
    const res = await fetch("/api/workspace/open", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ dir }),
    });
    const data = await res.json();
    if (!res.ok) throw new Error(data.error || "打开目录失败");
    loadDeckIntoState(data.deck, "workspace");
    if (dom.openDialog.open) dom.openDialog.close();
    toast(`已打开：${data.deck.title}`, "success");
  } catch (err) {
    showOpenDialogError(err.message || "打开目录失败");
    throw err;
  } finally {
    setLoadingOverlay(false);
  }
}

async function reloadFromServer() {
  const res = await fetch("/api/workspace");
  const data = await res.json();
  if (res.ok && data.open && data.deck) {
    loadDeckIntoState(data.deck, "workspace");
    return true;
  }
  if (state.lastWorkspace?.dir) {
    await openServerWorkspace(state.lastWorkspace.dir);
    return true;
  }
  return false;
}

function connectSse() {
  if (new URLSearchParams(window.location.search).get("nosse") === "1") return;
  if (state.sse) state.sse.close();
  const es = new EventSource("/api/events");
  es.addEventListener("deck-changed", async (event) => {
    if (state.mode !== "workspace") return;
    if (state.dirty) {
      toast("磁盘文件已被外部修改，点击 ↻ 手动重载");
      return;
    }
    try {
      const payload = JSON.parse(event.data || "{}");
      await reloadFromServer();
      toast(`画布已热刷新 (${payload.file || "外部变更"})`, "success");
    } catch {
      // ignore
    }
  });
  state.sse = es;
}

// Browser File System fallback
async function writeFsFile(relPath, content) {
  const parts = normalizeRelativePath(relPath).split("/");
  const fileName = parts.pop();
  let dir = state.fsRootHandle;
  for (const seg of parts) {
    dir = await dir.getDirectoryHandle(seg, { create: true });
  }
  const fh = await dir.getFileHandle(fileName, { create: true });
  const writable = await fh.createWritable();
  await writable.write(content);
  await writable.close();
}

async function indexFsDirectory(dirHandle, prefix = "", map = new Map(), depth = 0) {
  if (depth > 4) return map;
  for await (const [name, handle] of dirHandle.entries()) {
    if (name.startsWith(".") || name === "node_modules" || name === "__pycache__") continue;
    const p = prefix ? `${prefix}/${name}` : name;
    if (handle.kind === "file") map.set(p, handle);
    else if (handle.kind === "directory") await indexFsDirectory(handle, p, map, depth + 1);
  }
  return map;
}

async function openBrowserDirectory(writable) {
  clearOpenDialogError();
  if (writable && typeof window.showDirectoryPicker === "function") {
    const dirHandle = await window.showDirectoryPicker({ mode: "readwrite" });
    setLoadingOverlay(true, `正在读取「${dirHandle.name}」...`);
    try {
      const indexed = await indexFsDirectory(dirHandle);
      const manifests = [...indexed.keys()].filter((p) => p.toLowerCase().endsWith(".pptd")).sort();
      if (!manifests.length) throw new Error("该文件夹内未找到 .pptd 清单文件");
      const manifestPath = manifests[0];
      const manifestContent = await (await indexed.get(manifestPath).getFile()).text();
      const base = dirname(manifestPath);
      const pagePaths = extractPagePaths(manifestContent);

      state.fsMediaUrls.forEach((u) => URL.revokeObjectURL(u));
      state.fsMediaUrls.clear();
      for (const [p, handle] of indexed.entries()) {
        if (/\.(?:png|jpe?g|gif|svg|webp)$/i.test(p)) {
          const file = await handle.getFile();
          const trimmed = base && p.startsWith(`${base}/`) ? p.slice(base.length + 1) : p;
          state.fsMediaUrls.set(trimmed, URL.createObjectURL(file));
        }
      }

      const pages = [];
      for (const entry of pagePaths) {
        const fullKey = joinDeckPath(base, entry);
        const handle = indexed.get(fullKey);
        if (!handle) throw new Error(`缺少页面文件：${fullKey}`);
        pages.push({ path: entry, content: await (await handle.getFile()).text() });
      }

      state.fsRootHandle = dirHandle;
      state.fsBaseDir = base;
      loadDeckIntoState(
        {
          name: dirHandle.name,
          title: titleFromManifest(manifestContent, dirHandle.name),
          manifestPath,
          manifestContent,
          pages,
        },
        "fs-writable",
      );
      if (dom.openDialog.open) dom.openDialog.close();
      toast(`已打开：${dirHandle.name}`, "success");
    } catch (err) {
      showOpenDialogError(err.message || "读取文件夹失败");
      throw err;
    } finally {
      setLoadingOverlay(false);
    }
    return;
  }

  dom.folderFallback.value = "";
  dom.folderFallback.click();
}

dom.folderFallback.addEventListener("change", async () => {
  const files = [...(dom.folderFallback.files || [])];
  if (!files.length) return;
  clearOpenDialogError();
  setLoadingOverlay(true, `正在解析 ${files.length} 个文件...`);
  try {
    const indexed = new Map();
    for (const file of files) {
      const rel = normalizeRelativePath(file.webkitRelativePath || file.name);
      indexed.set(rel, file);
    }
    const manifests = [...indexed.keys()].filter((p) => p.toLowerCase().endsWith(".pptd")).sort();
    if (!manifests.length) throw new Error("该文件夹内未找到 .pptd 清单文件");
    const manifestPath = manifests[0];
    const manifestContent = await indexed.get(manifestPath).text();
    const base = dirname(manifestPath);
    const pagePaths = extractPagePaths(manifestContent);

    state.fsMediaUrls.forEach((u) => URL.revokeObjectURL(u));
    state.fsMediaUrls.clear();
    for (const [p, file] of indexed.entries()) {
      if (/\.(?:png|jpe?g|gif|svg|webp)$/i.test(p)) {
        const trimmed = base && p.startsWith(`${base}/`) ? p.slice(base.length + 1) : p;
        state.fsMediaUrls.set(trimmed, URL.createObjectURL(file));
      }
    }

    const pages = [];
    for (const entry of pagePaths) {
      const fullKey = joinDeckPath(base, entry);
      const file = indexed.get(fullKey);
      if (!file) throw new Error(`缺少页面文件：${fullKey}`);
      pages.push({ path: entry, content: await file.text() });
    }

    loadDeckIntoState(
      {
        name: base || "已上传文件夹",
        title: titleFromManifest(manifestContent, base || "文稿"),
        manifestPath,
        manifestContent,
        pages,
      },
      "fs-readonly",
    );
    if (dom.openDialog.open) dom.openDialog.close();
    toast("已以只读模式打开文件夹", "success");
  } catch (err) {
    showOpenDialogError(err.message || "读取文件夹失败");
  } finally {
    setLoadingOverlay(false);
  }
});

// Dialog focus management (ui-ux-pro-max accessibility)
let dialogOpener = null;
dom.openFolder.addEventListener("click", () => {
  clearOpenDialogError();
  dialogOpener = document.activeElement;
  dom.openDialog.showModal();
  dom.serverDirInput.focus();
});
dom.closeOpenDialog.addEventListener("click", () => dom.openDialog.close());
dom.openDialog.addEventListener("close", () => {
  dialogOpener?.focus?.();
});

dom.openDemo.addEventListener("click", async () => {
  if (state.mode === "demo" && state.lastWorkspace) {
    try {
      await reloadFromServer();
      toast(`已返回：${state.lastWorkspace.title}`, "success");
    } catch (e) {
      toast(e.message, "error");
    }
    return;
  }
  loadDeckIntoState(state.staticDefaultDeck || buildDemoDeck(), "demo");
  if (state.lastWorkspace) {
    toast("正在预览示例，点击「← 返回文稿」可随时切回原项目");
  }
});
dom.reloadDeck.addEventListener("click", () => {
  reloadFromServer()
    .then((ok) => toast(ok ? "已从磁盘重新载入" : "当前无已挂载的磁盘目录"))
    .catch((e) => toast(e.message, "error"));
});
async function pickAndMountServerDir() {
  const btn = dom.btnBrowseServerDir;
  const openBtn = dom.btnOpenServerDir;
  const prevBrowse = btn ? btn.textContent : "";
  const prevOpen = openBtn ? openBtn.textContent : "";
  if (btn) {
    btn.disabled = true;
    btn.textContent = "选择中...";
  }
  if (openBtn) {
    openBtn.disabled = true;
  }
  try {
    const res = await fetch("/api/workspace/pick-dir", { method: "POST" });
    const data = await res.json().catch(() => ({}));
    if (!res.ok) {
      throw new Error(data.error || "无法打开本地文件夹选择器");
    }
    if (data.cancelled || !data.dir) {
      return;
    }
    dom.serverDirInput.value = data.dir;
    await openServerWorkspace(data.dir);
  } finally {
    if (btn) {
      btn.disabled = false;
      btn.textContent = prevBrowse || "浏览...";
    }
    if (openBtn) {
      openBtn.disabled = false;
      openBtn.textContent = prevOpen || "挂载打开";
    }
  }
}

if (dom.btnBrowseServerDir) {
  dom.btnBrowseServerDir.addEventListener("click", () => {
    pickAndMountServerDir().catch((e) => toast(e.message, "error"));
  });
}
dom.serverDirInput.addEventListener("keydown", (e) => {
  if (e.key === "Enter") {
    e.preventDefault();
    dom.btnOpenServerDir.click();
  }
});
dom.btnOpenServerDir.addEventListener("click", () => {
  const dir = dom.serverDirInput.value.trim();
  if (!dir) {
    pickAndMountServerDir().catch((e) => toast(e.message, "error"));
    return;
  }
  openServerWorkspace(dir).catch((e) => toast(e.message, "error"));
});
dom.chooseWritableFolder.addEventListener("click", () => {
  openBrowserDirectory(true).catch((e) => {
    if (e.name !== "AbortError") toast(e.message, "error");
  });
});
dom.uploadFolder.addEventListener("click", () => openBrowserDirectory(false));

// Keyboard shortcuts
window.addEventListener("keydown", (event) => {
  if (state.presenting) {
    if (event.key === "Escape") exitPresentation();
    else if (event.key === "ArrowRight" || event.key === " " || event.key === "PageDown") {
      event.preventDefault();
      dom.presentNext.click();
    } else if (event.key === "ArrowLeft" || event.key === "PageUp") {
      event.preventDefault();
      dom.presentPrev.click();
    }
    return;
  }

  if (event.key === "Escape") {
    dom.exportPopover.hidden = true;
    closeAllPillPopovers();
    if (state.drawerOpen) setDrawerOpen(false);
    if (state.selectedElIndex !== null || state.selectedElIndices.size > 0) {
      state.selectedElIndex = null;
      state.selectedElIndices.clear();
      renderCurrentSlide();
      renderInspector();
      renderQuickFormatBar();
      renderMultiAlignBar();
    }
    return;
  }

  const activeTag = document.activeElement?.tagName;
  const inInput = activeTag === "INPUT" || activeTag === "TEXTAREA" || activeTag === "SELECT";

  if ((event.metaKey || event.ctrlKey) && event.key.toLowerCase() === "s") {
    event.preventDefault();
    if (!dom.btnSave.disabled) saveDeckToDisk().catch((e) => toast(e.message, "error"));
    return;
  }
  if ((event.metaKey || event.ctrlKey) && event.key.toLowerCase() === "z" && !inInput) {
    event.preventDefault();
    if (event.shiftKey) dom.btnRedo.click();
    else dom.btnUndo.click();
    return;
  }
  if (inInput) return;

  // Cmd/Ctrl+D: Duplicate selected element (+16px)
  if ((event.metaKey || event.ctrlKey) && event.key.toLowerCase() === "d" && state.selectedElIndex !== null) {
    event.preventDefault();
    const page = currentPage();
    const raw = page?.obj?.elements?.[state.selectedElIndex];
    if (raw) {
      const cloned = JSON.parse(JSON.stringify(raw));
      const { spec } = unwrapElement(cloned);
      spec.elementId = `dup_${Date.now().toString(36).slice(-5)}`;
      if (Array.isArray(spec.bounds)) {
        spec.bounds = [Number(spec.bounds[0]) + 16, Number(spec.bounds[1]) + 16, Number(spec.bounds[2]), Number(spec.bounds[3])];
      }
      insertElements([cloned]);
      toast("已复制元素", "success");
    }
    return;
  }

  // Cmd/Ctrl+C: Copy selected element (works across slides)
  if ((event.metaKey || event.ctrlKey) && event.key.toLowerCase() === "c" && state.selectedElIndex !== null) {
    const raw = currentPage()?.obj?.elements?.[state.selectedElIndex];
    if (raw) {
      clipboardElement = JSON.parse(JSON.stringify(raw));
      toast("已复制元素，可切换页面后粘贴", "success");
    }
    return;
  }

  // Cmd/Ctrl+V: Paste copied element into current slide
  if ((event.metaKey || event.ctrlKey) && event.key.toLowerCase() === "v" && clipboardElement) {
    event.preventDefault();
    const cloned = JSON.parse(JSON.stringify(clipboardElement));
    const { spec } = unwrapElement(cloned);
    spec.elementId = `paste_${Date.now().toString(36).slice(-5)}`;
    if (Array.isArray(spec.bounds)) {
      spec.bounds = [Number(spec.bounds[0]) + 16, Number(spec.bounds[1]) + 16, Number(spec.bounds[2]), Number(spec.bounds[3])];
    }
    insertElements([cloned]);
    toast("已粘贴元素", "success");
    return;
  }

  // [ / ]: Send backward / bring forward 1 z-order layer
  if ((event.key === "[" || event.key === "]") && state.selectedElIndex !== null) {
    const page = currentPage();
    const list = page?.obj?.elements;
    const idx = state.selectedElIndex;
    if (Array.isArray(list)) {
      const nextIdx = event.key === "[" ? idx - 1 : idx + 1;
      if (nextIdx >= 0 && nextIdx < list.length) {
        event.preventDefault();
        pushUndoSnapshot();
        const [item] = list.splice(idx, 1);
        list.splice(nextIdx, 0, item);
        state.selectedElIndex = nextIdx;
        state.selectedElIndices = new Set([nextIdx]);
        syncCurrentPageYamlFromObj();
        markDirty();
        renderAll();
      }
    }
    return;
  }

  if ((event.key === "Delete" || event.key === "Backspace") && state.selectedElIndex !== null) {
    event.preventDefault();
    deleteSelectedElement();
    return;
  }
  if (["ArrowUp", "ArrowDown", "ArrowLeft", "ArrowRight"].includes(event.key) && state.selectedElIndex !== null) {
    event.preventDefault();
    const step = event.shiftKey ? 10 : 1;
    applyInspectorEdit((spec) => {
      if (!Array.isArray(spec.bounds)) spec.bounds = [0, 0, 100, 40];
      if (event.key === "ArrowLeft") spec.bounds[0] -= step;
      if (event.key === "ArrowRight") spec.bounds[0] += step;
      if (event.key === "ArrowUp") spec.bounds[1] -= step;
      if (event.key === "ArrowDown") spec.bounds[1] += step;
    });
    return;
  }
  if (
    (event.key === "PageDown" || event.key === "ArrowDown" || event.key === "ArrowRight") &&
    state.selectedElIndex === null &&
    state.currentIndex < state.pages.length - 1
  ) {
    event.preventDefault();
    selectSlide(state.currentIndex + 1, { scrollIntoView: true });
    return;
  }
  if (
    (event.key === "PageUp" || event.key === "ArrowUp" || event.key === "ArrowLeft") &&
    state.selectedElIndex === null &&
    state.currentIndex > 0
  ) {
    event.preventDefault();
    selectSlide(state.currentIndex - 1, { scrollIntoView: true });
    return;
  }
});

// Bootstrap
async function init() {
  const urlParams = new URLSearchParams(window.location.search);
  if (urlParams.get("embed") === "1") {
    try {
      embedAdapter = createWorkspaceAdapter();
      embedAdapter.on("deck:load", (payload) => {
        if (payload && payload.manifestContent) {
          loadDeckIntoState(payload, "embed");
          setStatus("ready", "宿主已连接");
        }
      });
      embedAdapter.on("deck:patch-page", (payload) => {
        if (!payload?.path || typeof payload.content !== "string") return;
        const target = state.pages.find((p) => p.path === payload.path);
        if (target) {
          target.content = payload.content;
          target.isJson = payload.content.trimStart().startsWith("{");
          target.obj = parseYaml(payload.content);
          target.dirty = false;
          renderAll();
          toast(`已热更新页面：${payload.path}`, "success");
        }
      });
      embedAdapter.on("deck:export-result", (payload) => {
        if (payload?.ok && payload.downloadUrl) {
          toast("PPTX 导出完成，开始下载", "success");
          const a = document.createElement("a");
          a.href = payload.downloadUrl;
          a.download = payload.fileName || "deck.pptx";
          document.body.appendChild(a);
          a.click();
          a.remove();
        } else if (payload?.error) {
          toast(`导出失败：${payload.error}`, "error");
        }
      });
      setStatus("ready", "等待宿主载入");
      embedAdapter.ready();
      return;
    } catch (err) {
      toast(`嵌入模式初始化失败：${err.message}`, "error");
      return;
    }
  }

  try {
    const healthRes = await fetch("/api/health");
    const ct = healthRes.headers.get("content-type") || "";
    if (healthRes.ok && ct.includes("application/json")) {
      state.serverConnected = true;
      const health = await healthRes.json();
      state.engineAvailable = Boolean(health.engineAvailable);

      const [wsRes, exRes, palRes] = await Promise.all([
        fetch("/api/workspace"),
        fetch("/api/examples"),
        fetch("/api/palettes"),
      ]);
      if (palRes.ok) {
        const palData = await palRes.json();
        if (Array.isArray(palData.themes) && palData.themes.length > 0) {
          curatedThemes = palData.themes;
          renderThemeSwatches();
        }
      }
      if (exRes.ok) {
        const { examples = [], templates = [] } = await exRes.json();
        if (templates.length > 0 && dom.templatesSection && dom.templateCards) {
          dom.templatesSection.hidden = false;
          dom.templateCards.innerHTML = "";
          for (const tpl of templates) {
            const btn = document.createElement("button");
            btn.type = "button";
            btn.className = "example-card";
            btn.innerHTML = `<strong>${escapeHtml(tpl.title)}</strong><small>${escapeHtml(tpl.id)}</small>`;
            btn.addEventListener("click", () => openServerWorkspace(tpl.dir).catch((e) => toast(e.message, "error")));
            dom.templateCards.appendChild(btn);
          }
        }
        if (examples.length > 0) {
          dom.examplesSection.hidden = false;
          dom.exampleCards.innerHTML = "";
          for (const ex of examples) {
            const btn = document.createElement("button");
            btn.type = "button";
            btn.className = "example-card";
            btn.innerHTML = `<strong>${escapeHtml(ex.title)}</strong><small>${escapeHtml(ex.id)}</small>`;
            btn.addEventListener("click", () => openServerWorkspace(ex.dir).catch((e) => toast(e.message, "error")));
            dom.exampleCards.appendChild(btn);
          }
        }
      }
      connectSse();

      if (wsRes.ok) {
        const wsData = await wsRes.json();
        if (wsData.open && wsData.deck) {
          loadDeckIntoState(wsData.deck, "workspace");
          return;
        }
      }
    }
  } catch {
    // Offline / static hosting fallback (e.g. GitHub Pages)
  }

  if (!state.serverConnected) {
    const mountSection = document.getElementById("server-mount-section");
    if (mountSection) mountSection.hidden = true;
    try {
      const bundleRes = await fetch("./static-data/bundle.json");
      if (bundleRes.ok) {
        const bundle = await bundleRes.json();
        if (Array.isArray(bundle.themes) && bundle.themes.length > 0) {
          curatedThemes = bundle.themes;
          renderThemeSwatches();
        }
        if (bundle.icons && typeof bundle.icons === "object") {
          registerIcons(bundle.icons);
        }
        if (Array.isArray(bundle.templates) && bundle.templates.length > 0 && dom.templatesSection && dom.templateCards) {
          dom.templatesSection.hidden = false;
          dom.templateCards.innerHTML = "";
          for (const tpl of bundle.templates) {
            const btn = document.createElement("button");
            btn.type = "button";
            btn.className = "example-card";
            btn.innerHTML = `<strong>${escapeHtml(tpl.title)}</strong><small>${escapeHtml(tpl.id)}</small>`;
            btn.addEventListener("click", () => {
              loadDeckIntoState(tpl.deck, "demo");
              if (dom.openDialog.open) dom.openDialog.close();
              toast(`已载入模板：${tpl.title}`, "success");
            });
            dom.templateCards.appendChild(btn);
          }
        }
        if (Array.isArray(bundle.examples) && bundle.examples.length > 0 && dom.examplesSection && dom.exampleCards) {
          dom.examplesSection.hidden = false;
          dom.exampleCards.innerHTML = "";
          for (const ex of bundle.examples) {
            const btn = document.createElement("button");
            btn.type = "button";
            btn.className = "example-card";
            btn.innerHTML = `<strong>${escapeHtml(ex.title)}</strong><small>${escapeHtml(ex.id)}</small>`;
            btn.addEventListener("click", () => {
              loadDeckIntoState(ex.deck, "demo");
              if (dom.openDialog.open) dom.openDialog.close();
              toast(`已载入示例：${ex.title}`, "success");
            });
            dom.exampleCards.appendChild(btn);
          }
        }
        if (bundle.defaultDeck) {
          state.staticDefaultDeck = bundle.defaultDeck;
          loadDeckIntoState(bundle.defaultDeck, "demo");
          return;
        }
      }
    } catch {
      // Fall back to built-in demo deck
    }
  }
  loadDeckIntoState(buildDemoDeck(), "demo");
}

init();
