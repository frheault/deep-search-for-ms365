// Shared constants and tiny helpers loaded across background, content scripts, and extension pages.
(function (root) {
  "use strict";

  const OUTLOOK_PATTERNS = [
    "https://outlook.office.com/*",
    "https://outlook.office365.com/*",
    "https://outlook.cloud.microsoft/*",
    "https://outlook.live.com/*"
  ];
  const OUTLOOK_HOSTS = new Set(["outlook.office.com", "outlook.office365.com", "outlook.cloud.microsoft", "outlook.live.com"]);
  // Exactly the hosts in manifest.json (host_permissions and content_scripts).
  const OUTLOOK_RE = /^https:\/\/outlook\.(office\.com|office365\.com|cloud\.microsoft|live\.com)\//;
  const OUTLOOK_ORIGIN_RE = /^https:\/\/outlook\.(office\.com|office365\.com|cloud\.microsoft|live\.com)$/;

  function sanitizeOutlookHost(host) {
    const h = String(host || "").trim().toLowerCase().replace(/^https?:\/\//, "").replace(/\/.*$/, "");
    return OUTLOOK_HOSTS.has(h) ? h : "outlook.office.com";
  }

  function deaccent(t) {
    return String(t || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "");
  }
  function norm(t) {
    return deaccent(String(t || "").toLowerCase());
  }

  // Email keys are kept short, but two long keys that start alike must stay different: a long key keeps
  // its start and gets a 64-bit hash of the whole. Used on both sides (Outlook page and background) so
  // keys compare equal everywhere.
  function clipKey(k) {
    k = String(k);
    if (k.length <= 200) return k;
    let h1 = 5381, h2 = 0x811c9dc5;
    for (let i = 0; i < k.length; i++) { const c = k.charCodeAt(i); h1 = ((h1 << 5) + h1 + c) | 0; h2 = Math.imul(h2 ^ c, 0x01000193); }
    return k.slice(0, 180) + "~" + (h1 >>> 0).toString(36) + (h2 >>> 0).toString(36);
  }

  // Pure DOM element helper (no innerHTML).
  function el(tag, attrs, kids) {
    const e = document.createElement(tag);
    Object.entries(attrs || {}).forEach(([k, v]) => {
      if (k === "text") e.textContent = v;
      else if (v != null && v !== false) e.setAttribute(k, String(v));
    });
    (kids || []).forEach((k) => {
      if (k == null || k === false) return;
      e.appendChild(typeof k === "string" || typeof k === "number" ? document.createTextNode(String(k)) : k);
    });
    return e;
  }

  const api = { OUTLOOK_PATTERNS, OUTLOOK_HOSTS, OUTLOOK_RE, OUTLOOK_ORIGIN_RE, sanitizeOutlookHost, deaccent, norm, clipKey, el };
  root.DSShared = api;
  if (typeof module !== "undefined" && module.exports) module.exports = api;
})(typeof self !== "undefined" ? self : globalThis);
