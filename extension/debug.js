// DEBUG LOGGING: development builds only. `npm run build` (release) deletes this file, removes it
// from the manifest and drops the "downloads" permission; the code that calls it is guarded
// with `self.DSLog && ...`, so nothing else changes.
//
// What it records: timing and decisions (search text, KQL passes, counts, waits, errors). It never
// records email senders, subjects or previews.
// Where it goes: kept in chrome.storage.local, and written to Downloads/deep-search-debug/ as
// deep-search-<jobId>.txt when a search ends, plus deep-search-latest.txt.
(function (root) {
  "use strict";
  const KEY = "dsdebug:log", MAX = 4000;
  // Chrome's background is a service worker (no document); Firefox's is a hidden page (it has one).
  const inBackground = typeof document === "undefined" || /_generated_background_page/.test(String(root.location && root.location.href));
  const t0 = Date.now();

  function clean(v, depth) {
    depth = depth || 0;
    if (v == null || typeof v === "number" || typeof v === "boolean") return v;
    if (typeof v === "string") return v.length > 600 ? v.slice(0, 600) + "…" : v;
    if (v instanceof Error) return { error: v.message, stack: String(v.stack || "").split("\n").slice(0, 4).join(" | ") };
    if (depth > 3) return "[deep]";
    if (Array.isArray(v)) return v.slice(0, 40).map((x) => clean(x, depth + 1));
    if (typeof v === "object") {
      const o = {};
      Object.keys(v).slice(0, 40).forEach((k) => { o[k] = clean(v[k], depth + 1); });
      return o;
    }
    return String(v);
  }

  if (!inBackground) {
    // Page contexts (Outlook tab): forward to the background, which owns the file.
    root.DSLog = {
      log(src, ev, data) {
        try { chrome.runtime.sendMessage({ type: "dslog", e: { t: Date.now(), src, ev, data: clean(data) } }); } catch (e) { /* reloaded */ }
      },
      save() { /* background only */ }
    };
    return;
  }

  let buf = [], loaded = false, timer = null;
  async function load() {
    if (loaded) return;
    loaded = true;
    try { const r = await chrome.storage.local.get(KEY); buf = (r[KEY] || []).concat(buf); } catch (e) { /* ignore */ }
  }
  function persist() {
    clearTimeout(timer);
    timer = setTimeout(() => { chrome.storage.local.set({ [KEY]: buf.slice(-MAX) }).catch(() => {}); }, 800);
  }
  function fmt(e) {
    const ts = new Date(e.t).toISOString().slice(11, 23);
    return ts + " [" + (e.src || "?") + "] " + e.ev + (e.data === undefined ? "" : " " + JSON.stringify(e.data));
  }
  function push(e) {
    load().then(() => { buf.push(e); if (buf.length > MAX) buf = buf.slice(-MAX); persist(); });
  }
  async function save(label) {
    await load();
    const header = ["Deep Search debug log", "saved " + new Date().toISOString(),
      "extension " + (chrome.runtime.getManifest().version), "UA " + (self.navigator && navigator.userAgent), ""].join("\n");
    const text = header + buf.map(fmt).join("\n") + "\n";
    const isBlob = typeof URL !== "undefined" && typeof URL.createObjectURL === "function";
    const url = isBlob
      ? URL.createObjectURL(new Blob([text], { type: "text/plain;charset=utf-8" }))
      : "data:text/plain;charset=utf-8," + encodeURIComponent(text);
    const safe = String(label || "latest").replace(/[^\w.-]+/g, "_").slice(0, 60);
    const name = "deep-search-" + safe + ".txt";
    try {
      await chrome.downloads.download({ url, filename: name, conflictAction: "uniquify" });
      return { ok: true, filename: name };
    } catch (e) {
      console.warn("Deep Search debug: could not write log", e);
      return { ok: false, error: String((e && e.message) || e) };
    } finally {
      if (isBlob) setTimeout(() => { try { URL.revokeObjectURL(url); } catch (e) { /* ignore */ } }, 10000);
    }
  }
  root.DSLog = {
    log(src, ev, data) { push({ t: Date.now(), src, ev, data: clean(data) }); },
    save,
    clear() { buf = []; return chrome.storage.local.remove(KEY); },
    since: t0
  };
})(typeof self !== "undefined" ? self : globalThis);
