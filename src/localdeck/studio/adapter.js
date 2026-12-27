/**
 * LocalDeck WorkspaceAdapter
 *
 * Decouples the Studio canvas from its transport layer so the exact same
 * zero-dependency HTML/CSS/JS studio runs in two modes:
 *   1. LocalHttpAdapter (default): talks to the local Python 127.0.0.1 server.
 *   2. PostMessageAdapter (?embed=1): stateless iframe mode for Web AI platforms
 *      (WorkBuddy / Kimi-style split-pane), enforcing a strict host origin allowlist.
 */

export class LocalHttpAdapter {
  constructor(baseUrl = "") {
    this.mode = "local";
    this.baseUrl = baseUrl.replace(/\/$/, "");
  }

  async _json(path, options = {}) {
    const res = await fetch(`${this.baseUrl}${path}`, {
      ...options,
      headers: {
        "Content-Type": "application/json",
        ...(options.headers || {}),
      },
    });
    const data = await res.json();
    if (!res.ok) throw new Error(data.error || `HTTP ${res.status}`);
    return data;
  }

  getHealth() {
    return this._json("/api/health");
  }
  getWorkspace() {
    return this._json("/api/workspace");
  }
  openDirectory(dir) {
    return this._json("/api/workspace/open", { method: "POST", body: JSON.stringify({ dir }) });
  }
  saveChanges(payload) {
    return this._json("/api/workspace/save", { method: "POST", body: JSON.stringify(payload) });
  }
  validateDeck() {
    return this._json("/api/workspace/validate", { method: "POST", body: "{}" });
  }
  exportPptx(payload) {
    return this._json("/api/workspace/export", { method: "POST", body: JSON.stringify(payload) });
  }
  uploadMedia(filename, dataBase64) {
    return this._json("/api/workspace/upload", {
      method: "POST",
      body: JSON.stringify({ filename, dataBase64 }),
    });
  }
  listPalettes() {
    return this._json("/api/palettes");
  }
  listExamples() {
    return this._json("/api/examples");
  }
  mediaUrl(relPath) {
    const clean = String(relPath || "").replace(/^\/+/, "");
    return `${this.baseUrl}/api/workspace/media/${encodeURI(clean)}`;
  }
  subscribeEvents(handlers = {}) {
    const es = new EventSource(`${this.baseUrl}/api/events`);
    for (const [eventName, fn] of Object.entries(handlers)) {
      if (typeof fn === "function") {
        es.addEventListener(eventName, (ev) => {
          try {
            fn(JSON.parse(ev.data));
          } catch {
            fn(ev.data);
          }
        });
      }
    }
    return () => es.close();
  }
}

export class PostMessageAdapter {
  /**
   * @param {{ allowedOrigin: string, targetWindow?: Window }} options
   */
  constructor({ allowedOrigin, targetWindow = window.parent } = {}) {
    if (!allowedOrigin || allowedOrigin === "*") {
      throw new Error("PostMessageAdapter requires an explicit allowedOrigin (wildcard '*' is forbidden)");
    }
    this.mode = "embed";
    this.allowedOrigin = allowedOrigin;
    this.targetWindow = targetWindow;
    this.mediaMap = new Map();
    this._listeners = new Map();
    this._boundOnMessage = (event) => this._onMessage(event);
    window.addEventListener("message", this._boundOnMessage);
  }

  _onMessage(event) {
    if (event.origin !== this.allowedOrigin) return;
    const msg = event.data;
    if (!msg || typeof msg !== "object" || typeof msg.type !== "string") return;
    if (msg.type === "deck:load" && msg.payload && msg.payload.mediaMap) {
      this.mediaMap = new Map(Object.entries(msg.payload.mediaMap));
    }
    const set = this._listeners.get(msg.type);
    if (set) {
      for (const fn of set) fn(msg.payload);
    }
  }

  on(type, fn) {
    if (!this._listeners.has(type)) this._listeners.set(type, new Set());
    this._listeners.get(type).add(fn);
    return () => this._listeners.get(type)?.delete(fn);
  }

  post(type, payload = {}) {
    this.targetWindow.postMessage({ type, payload }, this.allowedOrigin);
  }

  ready() {
    this.post("deck:ready", { version: "0.1.0" });
  }
  notifyDirty(isDirty) {
    this.post("deck:dirty", { dirty: Boolean(isDirty) });
  }
  saveChanges(payload) {
    this.post("deck:save", payload);
    return Promise.resolve({ ok: true, delegated: true });
  }
  validateDeck(payload = {}) {
    this.post("deck:validate", payload);
    return Promise.resolve({ ok: true, delegated: true });
  }
  exportPptx(payload = { transition: "fade" }) {
    this.post("deck:export", payload);
    return Promise.resolve({ ok: true, delegated: true });
  }
  uploadMedia(filename, dataBase64) {
    this.post("deck:upload-media", { filename, dataBase64 });
    return Promise.resolve({ ok: true, delegated: true });
  }
  aiAnnotate({ pagePath, elementId, instruction }) {
    this.post("deck:ai-annotate", { pagePath, elementId, instruction });
  }
  mediaUrl(relPath) {
    return this.mediaMap.get(relPath) || relPath;
  }
  destroy() {
    window.removeEventListener("message", this._boundOnMessage);
    this._listeners.clear();
  }
}

export function createWorkspaceAdapter() {
  const params = new URLSearchParams(window.location.search);
  if (params.get("embed") === "1") {
    const origin = params.get("origin") || document.referrer.replace(/^(https?:\/\/[^/]+).*$/, "$1");
    return new PostMessageAdapter({ allowedOrigin: origin });
  }
  return new LocalHttpAdapter();
}
