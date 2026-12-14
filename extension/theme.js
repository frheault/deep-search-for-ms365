// Design tokens modelled on Microsoft's Fluent 2 design system (the look of Microsoft 365),
// in light and dark, plus a helper that applies the theme chosen in Settings.
// Used by the popup, settings, report and (inside a shadow root) the Outlook panel.
(function (root) {
  "use strict";

  const LIGHT = `
    --ds-font: "Segoe UI Variable Text", "Segoe UI", -apple-system, BlinkMacSystemFont, Roboto, "Helvetica Neue", sans-serif;
    --ds-mono: "Cascadia Mono", Consolas, "SF Mono", Menlo, monospace;
    --ds-canvas: #fafafa;     --ds-bg1: #ffffff;  --ds-bg2: #fafafa;  --ds-bg3: #f5f5f5;
    --ds-bg-hover: #f5f5f5;   --ds-bg-pressed: #e0e0e0;  --ds-bg-selected: #ebebeb;
    --ds-fg1: #242424;        --ds-fg2: #424242;  --ds-fg3: #616161;  --ds-fg-disabled: #bdbdbd;
    --ds-stroke1: #d1d1d1;    --ds-stroke2: #e0e0e0;  --ds-stroke-accessible: #616161;
    --ds-brand: #0f6cbd;      --ds-brand-hover: #115ea3;  --ds-brand-pressed: #0c3b5e;
    --ds-brand-fg: #0f6cbd;   --ds-brand-tint: #ebf3fc;   --ds-brand-stroke: #b4d6fa;
    --ds-on-brand: #ffffff;
    --ds-appbar: #0f6cbd;     --ds-appbar-fg: #ffffff;
    --ds-success: #107c10;    --ds-success-tint: #f1faf1;
    --ds-danger: #c50f1f;     --ds-danger-tint: #fdf3f4;
    --ds-score4: #107c10;     --ds-score3: #8a7400;  --ds-score2: #bc4b09;  --ds-score1: #c50f1f;
    --ds-hl-form: #fff4ce;    --ds-hl-stem: #ebf3fc;  --ds-hl-part: #f3edf7;  --ds-hl-fuzzy: #fdf3f4;  --ds-hl-fix: #e7f5e7;
    --ds-shadow4: 0 0 2px rgba(0,0,0,.12), 0 2px 4px rgba(0,0,0,.14);
    --ds-shadow16: 0 0 2px rgba(0,0,0,.12), 0 8px 16px rgba(0,0,0,.14);
    --ds-shadow28: 0 0 8px rgba(0,0,0,.12), 0 14px 28px rgba(0,0,0,.14);
    --ds-radius: 4px; --ds-radius-l: 8px;
    color-scheme: light;`;
  const DARK = `
    --ds-canvas: #1f1f1f;     --ds-bg1: #292929;  --ds-bg2: #1f1f1f;  --ds-bg3: #141414;
    --ds-bg-hover: #3d3d3d;   --ds-bg-pressed: #1f1f1f;  --ds-bg-selected: #383838;
    --ds-fg1: #ffffff;        --ds-fg2: #d6d6d6;  --ds-fg3: #adadad;  --ds-fg-disabled: #5c5c5c;
    --ds-stroke1: #666666;    --ds-stroke2: #525252;  --ds-stroke-accessible: #adadad;
    --ds-brand: #115ea3;      --ds-brand-hover: #0f6cbd;  --ds-brand-pressed: #0c3b5e;
    --ds-brand-fg: #479ef5;   --ds-brand-tint: #082338;   --ds-brand-stroke: #0e4775;
    --ds-on-brand: #ffffff;
    --ds-appbar: #0a2e4a;     --ds-appbar-fg: #ffffff;
    --ds-success: #54b054;    --ds-success-tint: #052505;
    --ds-danger: #dc626d;     --ds-danger-tint: #3f1011;
    --ds-score4: #54b054;     --ds-score3: #e9c700;  --ds-score2: #f7a35c;  --ds-score1: #ee6a75;
    --ds-hl-form: #463100;    --ds-hl-stem: #0a2e4a;  --ds-hl-part: #332046;  --ds-hl-fuzzy: #3f1011;  --ds-hl-fix: #0e3a0e;
    --ds-shadow4: 0 0 2px rgba(0,0,0,.24), 0 2px 4px rgba(0,0,0,.28);
    --ds-shadow16: 0 0 2px rgba(0,0,0,.24), 0 8px 16px rgba(0,0,0,.28);
    --ds-shadow28: 0 0 8px rgba(0,0,0,.24), 0 14px 28px rgba(0,0,0,.28);
    color-scheme: dark;`;

  // selector: where the variables live (":root" on pages, ":host" in a shadow root).
  // Shadow DOM requires :host([attr=...]) with parentheses; :host[attr=...] does not match.
  function css(selector) {
    const withAttr = (attr) => (selector === ":host" ? `:host([${attr}])` : `${selector}[${attr}]`);
    return `${selector} { ${LIGHT} }
${withAttr('data-theme="dark"')} { ${DARK} }
@media (prefers-color-scheme: dark) { ${withAttr('data-theme="system"')} { ${DARK} } }`;
  }

  function current(cb) {
    try { chrome.storage.sync.get("theme", (r) => cb((r && r.theme) || "system")); }
    catch (e) { cb("system"); }
  }

  // Applies the theme to an element (the page's <html>, or a shadow host) and keeps it updated.
  // opts.system(): optional, returns "dark" or "light" to use when the setting is "system"
  // (Outlook's own theme, which can differ from the computer's).
  function apply(el, opts) {
    el = el || document.documentElement;
    if (!el.getAttribute("data-theme")) el.setAttribute("data-theme", "system");
    const resolve = (t) => {
      if (t !== "system" || !opts || !opts.system) return t;
      try { return opts.system() || t; } catch (e) { return t; }
    };
    if (opts && opts.inject) {
      const target = opts.inject;
      if (!target.querySelector || !target.querySelector("style[data-ds-tokens]")) {
        const st = document.createElement("style");
        st.setAttribute("data-ds-tokens", "1");
        st.textContent = css(opts.selector || ":root");
        (target.head || target).prepend(st);
      }
    }
    current((t) => el.setAttribute("data-theme", resolve(t)));
    let onChanged = null;
    try {
      onChanged = (ch, area) => {
        if (area === "sync" && ch.theme) el.setAttribute("data-theme", resolve(ch.theme.newValue || "system"));
      };
      chrome.storage.onChanged.addListener(onChanged);
    } catch (e) { /* not in an extension context */ }
    return () => {
      if (onChanged) {
        try { chrome.storage.onChanged.removeListener(onChanged); } catch (e) { /* ignore */ }
        onChanged = null;
      }
    };
  }

  // "dark" or "light" from a CSS colour ("rgb(31, 31, 31)"), or "" when transparent/unknown.
  function shade(color) {
    const m = String(color || "").match(/rgba?\(\s*([\d.]+)[,\s]+([\d.]+)[,\s]+([\d.]+)(?:[,\s/]+([\d.]+))?/);
    if (!m || (m[4] !== undefined && Number(m[4]) < 0.5)) return "";
    const lum = (0.2126 * m[1] + 0.7152 * m[2] + 0.0722 * m[3]) / 255;
    return lum < 0.45 ? "dark" : "light";
  }

  root.DSTheme = { css, apply, shade, LIGHT, DARK };
})(typeof self !== "undefined" ? self : globalThis);
