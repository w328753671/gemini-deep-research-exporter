// ==UserScript==
// @name         Gemini Deep Research Exporter (Interactive HTML & Word)
// @name:zh-CN   Gemini Deep Research 一键导出（交互 HTML / Word）
// @namespace    https://github.com/w328753671/gemini-deep-research-exporter
// @version      3.0.0
// @description  Export Google Gemini Deep Research reports (with SafeContentFrame interactive charts, virtualized images, tables, TOC, and deduplicated citations) locally to offline Interactive HTML or formatted Word (.docx). 100% client-side, zero data upload.
// @description:zh-CN 将 Google Gemini 图文混编 Deep Research 报告（含 SafeContentFrame 交互看板、虚拟化懒加载图谱、SVG、Canvas、表格、大纲与去重参考来源）一键本地导出为出版级离线可交互 HTML 或排版精美的 Word (.docx) 文档，零数据上传。
// @author       w328753671
// @license      MIT
// @homepageURL  https://github.com/w328753671/gemini-deep-research-exporter
// @supportURL   https://github.com/w328753671/gemini-deep-research-exporter/issues
// @updateURL    https://raw.githubusercontent.com/w328753671/gemini-deep-research-exporter/main/gemini-deep-research-exporter.user.js
// @downloadURL  https://raw.githubusercontent.com/w328753671/gemini-deep-research-exporter/main/gemini-deep-research-exporter.user.js
// @match        https://gemini.google.com/*
// @match        https://*.usercontent.goog/*
// @match        https://*.googleusercontent.com/*
// @match        https://*.usercontent.google.com/*
// @include      /^blob:https:\/\/.*\.usercontent\.goog\//
// @require      https://cdn.jsdelivr.net/npm/docx@8.5.0/build/index.umd.js
// @grant        GM_xmlhttpRequest
// @grant        GM_registerMenuCommand
// @connect      *
// @run-at       document-start
// ==/UserScript==

(function () {
  'use strict';

  // Workaround: docx@8.5.0 bundles a setImmediate polyfill that posts to window
  // and verifies event.source === window. Inside Tampermonkey @grant sandboxes,
  // window is a Proxy while event.source is unsafeWindow, so JSZip.generateAsync
  // hangs forever. Replace setImmediate/clearImmediate with setTimeout(fn, 0).
  function patchBrokenSetImmediate() {
    if (typeof setTimeout !== 'function') return;
    const safeSetImmediate = function (fn) {
      const args = Array.prototype.slice.call(arguments, 1);
      const cb = typeof fn === 'function' ? fn : function () {};
      return setTimeout(function () {
        cb.apply(null, args);
      }, 0);
    };
    const safeClearImmediate = function (id) {
      if (typeof clearTimeout === 'function') clearTimeout(id);
    };
    const targets = [];
    if (typeof window !== 'undefined') {
      targets.push(window);
      try {
        const proto = Object.getPrototypeOf(window);
        if (proto) targets.push(proto);
      } catch (_) {
        // Ignore
      }
    }
    if (typeof globalThis !== 'undefined') targets.push(globalThis);
    if (typeof self !== 'undefined') targets.push(self);
    if (typeof unsafeWindow !== 'undefined') targets.push(unsafeWindow);
    for (const t of targets) {
      try { t.setImmediate = safeSetImmediate; } catch (_) { /* read-only */ }
      try { t.clearImmediate = safeClearImmediate; } catch (_) { /* read-only */ }
    }
  }
  patchBrokenSetImmediate();

  function toArray(list) {
    return list ? Array.from(list) : [];
  }

  const SCRIPT_TAG = '[GDR-Export]';
  const BRIDGE_CHANNEL = 'GDR_BRIDGE_V3';
  const TOOLBAR_BTN_ATTR = 'data-gdr-export-btn';
  const FLOAT_WRAP_ID = 'gdr-export-float-wrap';
  const TOAST_ID = 'gdr-export-toast';
  const MAX_IMG_WIDTH_PX = 580;
  const MAX_IMG_HEIGHT_PX = 720;
  const MAX_INLINE_SCRIPT_BYTES = 2 * 1024 * 1024; // 2 MB
  const IFRAME_CAPTURE_TIMEOUT_MS = 2500;
  const SLOT_HYDRATE_TIMEOUT_MS = 2600;
  const PAGE_CONTENT_WIDTH_TWIP = 9506; // A4(11906) - left(1200) - right(1200)

  const capturedWidgetsByOrigin = new Map();
  const capturedWidgetsByHref = new Map();
  const capturedWidgetsLog = [];

  const FONT_FAMILY = {
    ascii: 'Calibri',
    hAnsi: 'Calibri',
    eastAsia: 'Microsoft YaHei',
    cs: 'Microsoft YaHei',
  };

  const CODE_FONT = {
    ascii: 'Consolas',
    hAnsi: 'Consolas',
    eastAsia: 'Microsoft YaHei',
    cs: 'Consolas',
  };

  const COLORS = {
    h1: '0F2C59',
    h2: '163A6E',
    h3: '1E3A5F',
    h4: '334155',
    body: '1F2937',
    muted: '6B7280',
    link: '1D4ED8',
    border: 'D1D5DB',
    tableHeaderBg: 'EEF2F7',
    tableStripeBg: 'F9FAFB',
    codeBg: 'F3F4F6',
    codeBorder: '64748B',
    quoteBg: 'F8FAFC',
    quoteBorder: '0F4C81',
  };

  const DOCS_BTN_RE = /^(文档|导出到文档|导出到\s*Google\s*文档|Export to Docs|Docs)$/i;
  const COPY_BTN_RE = /^(复制|Copy)$/i;
  const CITATION_ARIA_RE = /(引用|来源详情|source|citation|grounding)/i;
  const ICON_LIGATURE_TEXT_RE = /^[a-z][a-z0-9_]{1,34}$/;
  const LIST_MARKER_TEXT_RE = /^(?:\d+[.)、]?|[•·▪◦\-–—])$/;
  const NON_REPORT_TESTID_RE = /^(thought-accordion|deep-research-thought-step|source-card-\d+|sources-list|source-list|thought-process|research-steps|thinking-process)$/i;
  const GOOGLE_DYNAMIC_IMG_URL_RE = /https:\/\/(?:lh\d+\.googleusercontent\.com|encrypted-tbn\d*\.gstatic\.com|[a-z0-9.-]+\.(?:googleusercontent|ggpht)\.com)\/[^\s"'<>`\\)]+/gi;
  const CSS_URL_IMAGE_RE = /url\(\s*(["']?)(https?:\/\/[^"')\s]+)\1\s*\)/gi;

  // Note: IFRAME is intentionally excluded here so cross-frame widgets are explicitly handled
  const NOISE_TAGS = new Set(['SCRIPT', 'STYLE', 'NOSCRIPT', 'TEMPLATE', 'MAT-ICON', 'AUDIO', 'VIDEO']);
  const BLOCK_TAGS = new Set([
    'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'P', 'DIV', 'SECTION', 'ARTICLE', 'MAIN', 'ASIDE',
    'HEADER', 'FOOTER', 'UL', 'OL', 'LI', 'TABLE', 'THEAD', 'TBODY', 'TFOOT', 'TR', 'BLOCKQUOTE',
    'PRE', 'HR', 'FIGURE', 'IFRAME',
  ]);

  let isExporting = false;
  let toastTimer = null;

  function isTopGeminiWindow() {
    if (typeof window === 'undefined' || typeof location === 'undefined') return false;
    try {
      return window.self === window.top && /(^|\.)gemini\.google\.com$/i.test(location.hostname || '');
    } catch (_) {
      return false;
    }
  }

  // ---------- docx@8.5.0 Resolver (Loaded via GreasyFork-Compliant @require) ----------

  function getDocxLib() {
    if (typeof docx !== 'undefined' && docx && docx.Document) return docx;
    if (typeof window !== 'undefined' && window.docx && window.docx.Document) return window.docx;
    if (typeof globalThis !== 'undefined' && globalThis.docx && globalThis.docx.Document) return globalThis.docx;
    if (typeof unsafeWindow !== 'undefined' && unsafeWindow.docx && unsafeWindow.docx.Document) return unsafeWindow.docx;
    return null;
  }

  // ---------- Basic Utilities ----------

  function sanitizeFilename(name) {
    const cleaned = String(name || 'Gemini_Deep_Research')
      .replace(/[\r\n\t]+/g, ' ')
      .replace(/[\\/:*?"<>|]+/g, '_')
      .replace(/\s+/g, ' ')
      .trim()
      .slice(0, 120);
    return cleaned || 'Gemini_Deep_Research';
  }

  function escapeHtml(str) {
    return String(str || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;');
  }

  function escapeAttr(str) {
    return escapeHtml(str).replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }

  function bytesToBase64(bytes) {
    let bin = '';
    const chunk = 0x8000;
    for (let i = 0; i < bytes.length; i += chunk) {
      bin += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
    }
    return btoa(bin);
  }

  function base64ToBytes(b64) {
    const bin = atob(String(b64 || ''));
    const out = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i += 1) out[i] = bin.charCodeAt(i);
    return out;
  }

  function detectImageFormat(bytes) {
    if (!bytes || bytes.length < 12) return 'unknown';
    if (bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4e && bytes[3] === 0x47) return 'png';
    if (bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff) return 'jpg';
    if (bytes[0] === 0x47 && bytes[1] === 0x49 && bytes[2] === 0x46 && bytes[3] === 0x38) return 'gif';
    if (
      bytes[0] === 0x52 && bytes[1] === 0x49 && bytes[2] === 0x46 && bytes[3] === 0x46 &&
      bytes[8] === 0x57 && bytes[9] === 0x45 && bytes[10] === 0x42 && bytes[11] === 0x50
    ) {
      return 'webp';
    }
    // Check for inline SVG text bytes
    try {
      const head = String.fromCharCode.apply(null, bytes.subarray(0, Math.min(bytes.length, 256))).trim();
      if (/^(?:<\?xml[\s\S]*?)?<svg\b/i.test(head)) return 'svg';
    } catch (_) {
      // Ignore
    }
    return 'unknown';
  }

  function mimeFromFormat(fmt) {
    if (fmt === 'jpg') return 'image/jpeg';
    if (fmt === 'gif') return 'image/gif';
    if (fmt === 'webp') return 'image/webp';
    if (fmt === 'svg') return 'image/svg+xml';
    return 'image/png';
  }

  function readPngOrJpegSize(bytes, format) {
    try {
      if (format === 'png' && bytes.length >= 24) {
        const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
        const w = view.getUint32(16, false);
        const h = view.getUint32(20, false);
        if (w > 0 && h > 0) return { width: w, height: h };
      }
      if (format === 'jpg' && bytes.length >= 4) {
        const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
        let offset = 2;
        while (offset + 9 < bytes.length) {
          if (bytes[offset] !== 0xff) {
            offset += 1;
            continue;
          }
          const marker = bytes[offset + 1];
          if (marker === 0xd8 || marker === 0x01 || (marker >= 0xd0 && marker <= 0xd7)) {
            offset += 2;
            continue;
          }
          const segLen = view.getUint16(offset + 2, false);
          if (marker === 0xc0 || marker === 0xc1 || marker === 0xc2) {
            const h = view.getUint16(offset + 5, false);
            const w = view.getUint16(offset + 7, false);
            if (w > 0 && h > 0) return { width: w, height: h };
            break;
          }
          if (segLen < 2) break;
          offset += 2 + segLen;
        }
      }
    } catch (_) {
      // Ignore header parse errors
    }
    return null;
  }

  function fitImageSize(natW, natH) {
    let w = Number(natW) || 560;
    let h = Number(natH) || 320;
    if (w <= 0) w = 560;
    if (h <= 0) h = 320;
    const scale = Math.min(1, MAX_IMG_WIDTH_PX / w, MAX_IMG_HEIGHT_PX / h);
    return {
      width: Math.max(40, Math.round(w * scale)),
      height: Math.max(30, Math.round(h * scale)),
    };
  }

  function normalizeText(str) {
    return String(str || '').replace(/\u00a0/g, ' ').replace(/\r\n/g, '\n');
  }

  function getElAttr(el, name) {
    if (!el || typeof el.getAttribute !== 'function') return '';
    return String(el.getAttribute(name) || '');
  }

  function hasElAttr(el, name) {
    if (!el || el.nodeType !== 1) return false;
    if (typeof el.hasAttribute === 'function') return el.hasAttribute(name);
    if (el.attrs && Object.prototype.hasOwnProperty.call(el.attrs, name)) return true;
    const lower = name.toLowerCase();
    for (const a of toArray(el.attributes)) {
      if (String(a.name || '').toLowerCase() === lower) return true;
    }
    return false;
  }

  function getElClass(el) {
    if (!el) return '';
    if (typeof el.className === 'string') return el.className;
    if (el.className && typeof el.className.baseVal === 'string') return el.className.baseVal;
    return getElAttr(el, 'class');
  }

  function getElText(el) {
    if (!el) return '';
    return String(el.textContent || el.innerText || '').trim();
  }

  function queryAllDeep(root, selector) {
    const out = [];
    const seen = new Set();
    const visit = (node) => {
      if (!node || typeof node.querySelectorAll !== 'function') return;
      try {
        const list = node.querySelectorAll(selector);
        for (const el of toArray(list)) {
          if (!seen.has(el)) {
            seen.add(el);
            out.push(el);
          }
        }
      } catch (_) {
        // Ignore invalid selector
      }
      try {
        const all = node.querySelectorAll('*');
        for (const el of toArray(all)) {
          if (el.shadowRoot && !seen.has(el.shadowRoot)) {
            seen.add(el.shadowRoot);
            visit(el.shadowRoot);
          }
        }
      } catch (_) {
        // Ignore
      }
    };
    visit(root);
    return out;
  }

  function walkElements(root, cb) {
    if (!root) return;
    const visit = (node) => {
      if (!node) return;
      if (node.nodeType === 1) {
        if (cb(node) === false) return;
        if (node.shadowRoot) visit(node.shadowRoot);
      }
      for (const ch of toArray(node.childNodes)) visit(ch);
    };
    visit(root);
  }

  function showToast(message, type = 'info', autoHideMs = 0) {
    if (typeof document === 'undefined' || !document.body) return;
    let el = document.getElementById(TOAST_ID);
    if (!el) {
      el = document.createElement('div');
      el.id = TOAST_ID;
      el.style.position = 'fixed';
      el.style.right = '24px';
      el.style.bottom = '24px';
      el.style.zIndex = '2147483647';
      el.style.maxWidth = '440px';
      el.style.padding = '12px 16px';
      el.style.borderRadius = '10px';
      el.style.fontFamily = '"PingFang SC", "Hiragino Sans GB", "Microsoft YaHei", -apple-system, BlinkMacSystemFont, sans-serif';
      el.style.fontSize = '13px';
      el.style.lineHeight = '1.5';
      el.style.boxShadow = '0 8px 24px rgba(15, 23, 42, 0.24)';
      el.style.color = '#FFFFFF';
      el.style.pointerEvents = 'auto';
      el.style.cursor = 'pointer';
      el.title = '点击关闭提示';
      el.addEventListener('click', () => { el.style.display = 'none'; });
      document.body.appendChild(el);
    }
    const bgMap = {
      info: '#1E293B',
      success: '#065F46',
      error: '#991B1B',
      warn: '#92400E',
    };
    el.style.backgroundColor = bgMap[type] || bgMap.info;
    el.style.display = 'block';
    el.textContent = message;

    if (toastTimer) {
      clearTimeout(toastTimer);
      toastTimer = null;
    }
    if (autoHideMs > 0) {
      toastTimer = setTimeout(() => {
        if (el) el.style.display = 'none';
      }, autoHideMs);
    }
  }

  // ---------- Noise, Icon Ligature & Non-Report Filtering ----------

  function hasMediaDescendant(el) {
    let found = false;
    walkElements(el, (node) => {
      if (node === el) return true;
      const t = (node.tagName || '').toUpperCase();
      if (t === 'IMG' || t === 'SVG' || t === 'CANVAS' || t === 'IFRAME') {
        found = true;
        return false;
      }
      return true;
    });
    return found;
  }

  function isNonReportBlock(el) {
    if (!el || el.nodeType !== 1) return false;
    const testId = getElAttr(el, 'data-testid').trim();
    if (testId && NON_REPORT_TESTID_RE.test(testId)) return true;

    const idAttr = getElAttr(el, 'id').trim();
    if (idAttr && /-sources$/i.test(idAttr)) return true;

    // Collapsed/inert non-report blocks (e.g. thought-accordion inner content div[aria-hidden="true"][inert])
    if (getElAttr(el, 'aria-hidden') === 'true' && hasElAttr(el, 'inert')) return true;

    // Fallback: container that holds Gemini's raw source-card grid even if id naming changes
    const tag = (el.tagName || '').toUpperCase();
    if (tag === 'DIV' || tag === 'SECTION' || tag === 'ASIDE') {
      let sourceCardCount = 0;
      let hasDirectBodyHeading = false;
      for (const ch of toArray(el.children)) {
        const ct = (ch.tagName || '').toUpperCase();
        if (ct === 'H1') hasDirectBodyHeading = true;
        if (/^source-card-\d+$/i.test(getElAttr(ch, 'data-testid'))) {
          sourceCardCount += 1;
        }
      }
      if (!hasDirectBodyHeading && sourceCardCount >= 2) return true;
    }
    return false;
  }

  function isIconLigatureOrUiGlyph(el) {
    if (!el || el.nodeType !== 1) return false;
    const tag = (el.tagName || '').toUpperCase();

    if (getElAttr(el, 'data-table-cell-divider') === 'true') return true;

    const cls = getElClass(el);
    if (/(^|\s|-)(material-icons|material-symbols|google-symbols|mat-icon|icon-font)($|\s|-)/i.test(cls)) {
      return true;
    }

    const styleAttr = getElAttr(el, 'style');
    const ariaHidden = getElAttr(el, 'aria-hidden') === 'true';

    // Material Symbols / Google Icons span with font-variation-settings
    if (styleAttr && /font-variation-settings/i.test(styleAttr)) {
      if (ariaHidden || ICON_LIGATURE_TEXT_RE.test(getElText(el))) return true;
    }

    if (ariaHidden && (tag === 'SPAN' || tag === 'I' || tag === 'EM' || tag === 'DIV')) {
      if (!hasMediaDescendant(el)) {
        const txt = getElText(el);
        if (!txt) return true;
        if (ICON_LIGATURE_TEXT_RE.test(txt)) return true;
      }
    }

    return false;
  }

  function isDecorativeListMarker(el) {
    if (!el || el.nodeType !== 1) return false;
    if (!hasElAttr(el, 'data-hide-from-message-actions')) return false;
    const parent = el.parentElement;
    if (!parent || (parent.tagName || '').toUpperCase() !== 'LI') return false;
    if (hasMediaDescendant(el)) return false;
    const txt = getElText(el);
    return !txt || LIST_MARKER_TEXT_RE.test(txt);
  }

  function isButtonHiddenOrNoise(el) {
    if (!el || el.nodeType !== 1) return false;
    const tag = (el.tagName || '').toUpperCase();
    if (NOISE_TAGS.has(tag)) return true;
    if (tag === 'BUTTON' || tag === 'INPUT' || tag === 'SELECT' || tag === 'TEXTAREA') return true;
    if (getElAttr(el, 'role') === 'toolbar') return true;
    if (getElAttr(el, TOOLBAR_BTN_ATTR) === '1') return true;

    if (isNonReportBlock(el)) return true;
    if (isIconLigatureOrUiGlyph(el)) return true;
    if (isDecorativeListMarker(el)) return true;

    const aria = getElAttr(el, 'aria-label');
    if (aria && CITATION_ARIA_RE.test(aria)) return true;

    const cls = getElClass(el);
    if (/(^|\s|-)(citation|source-chip|grounding-chip|source-carousel|code-block-decoration|buttons-container|action-buttons|toolbar|header-actions|export-menu)($|\s|-)/i.test(cls)) {
      return true;
    }

    if (typeof window !== 'undefined' && typeof window.getComputedStyle === 'function' && el.ownerDocument && el.ownerDocument.defaultView) {
      try {
        const style = window.getComputedStyle(el);
        if (style && (style.display === 'none' || style.visibility === 'hidden')) return true;
      } catch (_) {
        // Ignore
      }
    }
    return false;
  }

  function isElementInsideInteractiveNoise(el) {
    let cur = el;
    while (cur && cur.nodeType === 1) {
      const tag = (cur.tagName || '').toUpperCase();
      if (tag === 'BUTTON' || tag === 'MAT-ICON' || getElAttr(cur, 'role') === 'toolbar') return true;
      if (isNonReportBlock(cur)) return true;
      cur = cur.parentElement;
    }
    return false;
  }

  function isInsideThoughtBlock(el) {
    let cur = el;
    while (cur && cur.nodeType === 1) {
      const tid = getElAttr(cur, 'data-testid').trim();
      if (/^(thought-accordion|deep-research-thought-step|thought-process|research-steps)$/i.test(tid)) return true;
      if (getElAttr(cur, 'aria-hidden') === 'true' && hasElAttr(cur, 'inert')) return true;
      cur = cur.parentElement;
    }
    return false;
  }

  function findDuplicateTitleH1Set(contentRoot) {
    const dupSet = new Set();
    if (!contentRoot) return dupSet;
    const h1s = [];
    walkElements(contentRoot, (el) => {
      if (el !== contentRoot && isNonReportBlock(el)) return false;
      if ((el.tagName || '').toUpperCase() === 'H1') h1s.push(el);
      return true;
    });
    if (h1s.length <= 1) return dupSet;

    const nonMetaH1s = h1s.filter((h) => getElAttr(h, 'data-testid') !== 'deep-research-report-title');
    if (nonMetaH1s.length > 0) {
      for (const h of h1s) {
        if (getElAttr(h, 'data-testid') === 'deep-research-report-title') dupSet.add(h);
      }
    }

    const seenTexts = new Set();
    for (const h of h1s) {
      if (dupSet.has(h)) continue;
      const norm = getElText(h).replace(/\s+/g, ' ').trim();
      if (!norm) continue;
      if (seenTexts.has(norm)) dupSet.add(h);
      else seenTexts.add(norm);
    }
    return dupSet;
  }

  function isUsefulImage(img) {
    if (!img || isElementInsideInteractiveNoise(img)) return false;
    const alt = getElAttr(img, 'alt').toLowerCase();
    const cls = getElClass(img).toLowerCase();
    const src = String(img.currentSrc || img.src || getElAttr(img, 'src') || '');
    if (!src) return false;
    if (/(favicon|avatar|profile-pic|user-icon|logo-small|emoji)/i.test(alt + ' ' + cls)) return false;
    if (/google\.com\/s2\/favicons/i.test(src)) return false;

    const rect = typeof img.getBoundingClientRect === 'function' ? img.getBoundingClientRect() : null;
    const rw = rect ? rect.width : 0;
    const rh = rect ? rect.height : 0;
    const nw = Number(img.naturalWidth) || 0;
    const nh = Number(img.naturalHeight) || 0;
    if ((rw > 0 || rh > 0 || nw > 0 || nh > 0) && rw < 48 && rh < 48 && nw < 48 && nh < 48) {
      return false;
    }
    return true;
  }

  function isUsefulSvg(svg) {
    if (!svg || isElementInsideInteractiveNoise(svg)) return false;
    const cls = getElClass(svg).toLowerCase();
    if (/(icon|spinner|loader|logo|avatar)/i.test(cls)) return false;
    const rect = typeof svg.getBoundingClientRect === 'function' ? svg.getBoundingClientRect() : null;
    const w = rect && rect.width ? rect.width : parseFloat(getElAttr(svg, 'width')) || 0;
    const h = rect && rect.height ? rect.height : parseFloat(getElAttr(svg, 'height')) || 0;
    return w >= 100 && h >= 60;
  }

  function isUsefulCanvas(canvas) {
    if (!canvas || isElementInsideInteractiveNoise(canvas)) return false;
    const rect = typeof canvas.getBoundingClientRect === 'function' ? canvas.getBoundingClientRect() : null;
    const w = rect && rect.width ? rect.width : Number(canvas.width) || 0;
    const h = rect && rect.height ? rect.height : Number(canvas.height) || 0;
    return w >= 100 && h >= 60;
  }

  function isUsefulIframe(iframe) {
    if (!iframe || isElementInsideInteractiveNoise(iframe)) return false;
    const rect = typeof iframe.getBoundingClientRect === 'function' ? iframe.getBoundingClientRect() : null;
    const rw = rect ? rect.width : 0;
    const rh = rect ? rect.height : 0;
    const aw = parseFloat(getElAttr(iframe, 'width')) || 0;
    const ah = parseFloat(getElAttr(iframe, 'height')) || 0;
    const w = rw || aw;
    const h = rh || ah;
    if (w > 0 && w < 40) return false;
    if (h > 0 && h < 40) return false;
    return !!(getElAttr(iframe, 'src') || getElAttr(iframe, 'srcdoc') || iframe.contentWindow);
  }

  function isVirtualizedSlotElement(el) {
    if (!el || el.nodeType !== 1) return false;
    const styleAttr = getElAttr(el, 'style');
    return /--x-height\s*:\s*\d+/i.test(styleAttr);
  }

  function findVirtualizedSlots(root) {
    const slots = [];
    if (!root) return slots;
    walkElements(root, (el) => {
      if (el !== root && isNonReportBlock(el)) return false;
      if (isVirtualizedSlotElement(el)) {
        slots.push(el);
        return false; // Don't collect nested --x-height inside a slot
      }
      return true;
    });
    return slots;
  }

  // ---------- Network & Binary Media Helpers ----------

  function gmFetchArrayBuffer(url) {
    return new Promise((resolve, reject) => {
      if (typeof GM_xmlhttpRequest !== 'function') {
        reject(new Error('GM_xmlhttpRequest unavailable'));
        return;
      }
      GM_xmlhttpRequest({
        method: 'GET',
        url,
        responseType: 'arraybuffer',
        anonymous: false,
        timeout: 20000,
        onload(res) {
          if (res.status >= 200 && res.status < 300 && res.response) {
            resolve(new Uint8Array(res.response));
          } else {
            reject(new Error('GM HTTP ' + res.status));
          }
        },
        onerror(err) { reject(err || new Error('GM network error')); },
        ontimeout() { reject(new Error('GM timeout')); },
      });
    });
  }

  function gmFetchText(url) {
    return new Promise((resolve, reject) => {
      if (typeof GM_xmlhttpRequest !== 'function') {
        fetch(url).then((r) => (r.ok ? r.text() : Promise.reject(new Error('HTTP ' + r.status)))).then(resolve, reject);
        return;
      }
      GM_xmlhttpRequest({
        method: 'GET',
        url,
        responseType: 'text',
        anonymous: false,
        timeout: 20000,
        onload(res) {
          if (res.status >= 200 && res.status < 300 && typeof res.responseText === 'string') {
            resolve(res.responseText);
          } else {
            reject(new Error('GM HTTP ' + res.status));
          }
        },
        onerror(err) { reject(err || new Error('GM network error')); },
        ontimeout() { reject(new Error('GM timeout')); },
      });
    });
  }

  async function browserFetchArrayBuffer(url) {
    const res = await fetch(url, { credentials: 'include' });
    if (!res.ok) throw new Error('fetch HTTP ' + res.status);
    return new Uint8Array(await res.arrayBuffer());
  }

  function dataUrlToBytes(dataUrl) {
    const idx = dataUrl.indexOf(',');
    if (idx < 0) throw new Error('invalid data URL');
    const meta = dataUrl.slice(0, idx);
    const body = dataUrl.slice(idx + 1);
    if (/;base64/i.test(meta)) return base64ToBytes(body);
    return new TextEncoder().encode(decodeURIComponent(body));
  }

  function canvasToPngBytes(canvas) {
    return new Promise((resolve, reject) => {
      if (typeof canvas.toBlob === 'function') {
        canvas.toBlob((blob) => {
          if (!blob) {
            reject(new Error('canvas.toBlob returned null'));
            return;
          }
          blob.arrayBuffer().then((buf) => resolve(new Uint8Array(buf)), reject);
        }, 'image/png');
      } else if (typeof canvas.toDataURL === 'function') {
        try {
          resolve(dataUrlToBytes(canvas.toDataURL('image/png')));
        } catch (err) {
          reject(err);
        }
      } else {
        reject(new Error('canvas export unavailable'));
      }
    });
  }

  function loadImageElement(url) {
    return new Promise((resolve, reject) => {
      const img = new Image();
      img.crossOrigin = 'anonymous';
      const timer = setTimeout(() => reject(new Error('image load timeout')), 8000);
      img.onload = () => { clearTimeout(timer); resolve(img); };
      img.onerror = (e) => { clearTimeout(timer); reject(e || new Error('image load error')); };
      img.src = url;
    });
  }

  async function decodeBytesToPng(bytes, mimeHint, docRef) {
    const doc = docRef || document;
    const blob = new Blob([bytes], { type: mimeHint || 'image/webp' });
    let bitmap = null;
    if (typeof createImageBitmap === 'function') {
      try { bitmap = await createImageBitmap(blob); } catch (_) { bitmap = null; }
    }
    if (bitmap) {
      const w = bitmap.width || 560;
      const h = bitmap.height || 320;
      const c = doc.createElement('canvas');
      c.width = w;
      c.height = h;
      const ctx = c.getContext('2d');
      ctx.fillStyle = '#FFFFFF';
      ctx.fillRect(0, 0, w, h);
      ctx.drawImage(bitmap, 0, 0, w, h);
      if (typeof bitmap.close === 'function') bitmap.close();
      return { bytes: await canvasToPngBytes(c), width: w, height: h, format: 'png' };
    }
    const objUrl = URL.createObjectURL(blob);
    try {
      const img = await loadImageElement(objUrl);
      const w = img.naturalWidth || img.width || 560;
      const h = img.naturalHeight || img.height || 320;
      const c = doc.createElement('canvas');
      c.width = w;
      c.height = h;
      const ctx = c.getContext('2d');
      ctx.fillStyle = '#FFFFFF';
      ctx.fillRect(0, 0, w, h);
      ctx.drawImage(img, 0, 0, w, h);
      return { bytes: await canvasToPngBytes(c), width: w, height: h, format: 'png' };
    } finally {
      URL.revokeObjectURL(objUrl);
    }
  }

  async function drawLiveImageToPng(img, docRef) {
    const doc = docRef || document;
    const w = img.naturalWidth || img.width || 560;
    const h = img.naturalHeight || img.height || 320;
    const c = doc.createElement('canvas');
    c.width = w;
    c.height = h;
    const ctx = c.getContext('2d');
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, w, h);
    ctx.drawImage(img, 0, 0, w, h);
    return { bytes: await canvasToPngBytes(c), width: w, height: h, format: 'png' };
  }

  async function extractImageAsset(img, keepOriginalFormat, docRef) {
    const src = String(img.currentSrc || img.src || getElAttr(img, 'src') || '');
    const natW = Number(img.naturalWidth) || Number(img.width) || 0;
    const natH = Number(img.naturalHeight) || Number(img.height) || 0;

    let rawBytes = null;
    if (/^data:/i.test(src)) {
      rawBytes = dataUrlToBytes(src);
    } else if (/^https?:/i.test(src)) {
      try {
        rawBytes = await gmFetchArrayBuffer(src);
      } catch (_) {
        try { rawBytes = await browserFetchArrayBuffer(src); } catch (__) { rawBytes = null; }
      }
    } else if (/^blob:/i.test(src)) {
      try { rawBytes = await browserFetchArrayBuffer(src); } catch (_) { rawBytes = null; }
    }

    if (rawBytes && rawBytes.length > 0) {
      const fmt = detectImageFormat(rawBytes);
      if (fmt === 'png' || fmt === 'jpg') {
        const parsed = readPngOrJpegSize(rawBytes, fmt);
        return {
          bytes: rawBytes,
          width: (parsed && parsed.width) || natW || 560,
          height: (parsed && parsed.height) || natH || 320,
          format: fmt,
        };
      }
      if (keepOriginalFormat && (fmt === 'webp' || fmt === 'gif' || fmt === 'svg')) {
        return {
          bytes: rawBytes,
          width: natW || 560,
          height: natH || 320,
          format: fmt,
        };
      }
      try {
        return await decodeBytesToPng(rawBytes, mimeFromFormat(fmt), docRef);
      } catch (_) {
        // Fallback to live canvas draw
      }
    }
    return drawLiveImageToPng(img, docRef);
  }

  async function extractSvgAsset(svg, docRef) {
    const doc = docRef || document;
    const rect = typeof svg.getBoundingClientRect === 'function' ? svg.getBoundingClientRect() : null;
    const vb = getElAttr(svg, 'viewBox');
    let baseW = rect && rect.width ? rect.width : parseFloat(getElAttr(svg, 'width')) || 0;
    let baseH = rect && rect.height ? rect.height : parseFloat(getElAttr(svg, 'height')) || 0;
    if ((!baseW || !baseH) && vb) {
      const parts = vb.split(/[\s,]+/).map(Number);
      if (parts.length === 4 && parts[2] > 0 && parts[3] > 0) {
        baseW = baseW || parts[2];
        baseH = baseH || parts[3];
      }
    }
    baseW = Math.max(120, Math.round(baseW || 600));
    baseH = Math.max(80, Math.round(baseH || 360));

    const clone = svg.cloneNode(true);
    clone.setAttribute('xmlns', 'http://www.w3.org/2000/svg');
    if (!clone.getAttribute('xmlns:xlink')) {
      clone.setAttribute('xmlns:xlink', 'http://www.w3.org/1999/xlink');
    }
    clone.setAttribute('width', String(baseW));
    clone.setAttribute('height', String(baseH));

    const xml = new XMLSerializer().serializeToString(clone);
    const svgBlob = new Blob([xml], { type: 'image/svg+xml;charset=utf-8' });
    const objUrl = URL.createObjectURL(svgBlob);
    try {
      const img = await loadImageElement(objUrl);
      const scale = 2;
      const c = doc.createElement('canvas');
      c.width = baseW * scale;
      c.height = baseH * scale;
      const ctx = c.getContext('2d');
      ctx.fillStyle = '#FFFFFF';
      ctx.fillRect(0, 0, c.width, c.height);
      ctx.scale(scale, scale);
      ctx.drawImage(img, 0, 0, baseW, baseH);
      return { bytes: await canvasToPngBytes(c), width: baseW, height: baseH, format: 'png' };
    } finally {
      URL.revokeObjectURL(objUrl);
    }
  }

  async function extractCanvasAsset(canvas, docRef) {
    const doc = docRef || document;
    const w = Number(canvas.width) || (canvas.getBoundingClientRect ? Math.round(canvas.getBoundingClientRect().width) : 0) || 560;
    const h = Number(canvas.height) || (canvas.getBoundingClientRect ? Math.round(canvas.getBoundingClientRect().height) : 0) || 320;
    const out = doc.createElement('canvas');
    out.width = w;
    out.height = h;
    const ctx = out.getContext('2d');
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, w, h);
    ctx.drawImage(canvas, 0, 0, w, h);
    return { bytes: await canvasToPngBytes(out), width: w, height: h, format: 'png' };
  }

  function findNearbyCaption(mediaEl) {
    if (!mediaEl) return '';
    let cur = mediaEl.parentElement;
    for (let i = 0; i < 3 && cur; i += 1) {
      if ((cur.tagName || '').toUpperCase() === 'FIGURE') {
        const cap = cur.querySelector && cur.querySelector('figcaption');
        if (cap && getElText(cap)) return getElText(cap);
      }
      cur = cur.parentElement;
    }
    const alt = getElAttr(mediaEl, 'alt').trim();
    if (alt && alt.length >= 4 && !/^(image|img|picture|chart|figure|图片|配图|\d+)$/i.test(alt)) return alt;
    const aria = getElAttr(mediaEl, 'aria-label').trim();
    if (aria && aria.length >= 4) return aria;
    return '';
  }

  function collectMediaNodes(root, skipContainers) {
    const media = [];
    const seen = new Set();
    const skipMap = skipContainers instanceof Map || skipContainers instanceof Set ? skipContainers : null;
    const walk = (node) => {
      if (!node) return;
      if (node.nodeType === 1) {
        if (skipMap && skipMap.has(node)) return;
        if (isButtonHiddenOrNoise(node)) return;
        const tag = (node.tagName || '').toUpperCase();
        if (tag === 'IFRAME') return;
        if (tag === 'IMG' && isUsefulImage(node) && !seen.has(node)) {
          seen.add(node);
          media.push({ kind: 'img', el: node });
          return;
        }
        if (tag === 'SVG' && isUsefulSvg(node) && !seen.has(node)) {
          seen.add(node);
          media.push({ kind: 'svg', el: node });
          return;
        }
        if (tag === 'CANVAS' && isUsefulCanvas(node) && !seen.has(node)) {
          seen.add(node);
          media.push({ kind: 'canvas', el: node });
          return;
        }
        if (node.shadowRoot) walk(node.shadowRoot);
      }
      for (const child of toArray(node.childNodes)) walk(child);
    };
    walk(root);
    return media;
  }

  // ---------- Child Frame Snapshot & Triple-Insurance Cross-Frame Bridge ----------

  function buildWidgetResizeReporterCode(widgetId) {
    const safeId = JSON.stringify(String(widgetId || 'w0'));
    return (
      '(function(){var wid=' + safeId + ';var last=0;var lastW=window.innerWidth||0;var tid=0;' +
      'function measure(){var b=document.body;if(!b)return 180;' +
      'var cs=typeof getComputedStyle==="function"?getComputedStyle(b):null;' +
      'var padB=cs?(parseFloat(cs.paddingBottom)||0):0;' +
      'var maxB=0;var kids=b.children||[];' +
      'for(var i=0;i<kids.length;i+=1){var el=kids[i];if(!el||el.tagName==="SCRIPT"||el.tagName==="STYLE")continue;' +
      'var r=el.getBoundingClientRect?el.getBoundingClientRect():null;' +
      'if(r&&r.height>0){var mb=typeof getComputedStyle==="function"?(parseFloat(getComputedStyle(el).marginBottom)||0):0;' +
      'var bot=r.bottom+(window.scrollY||0)+mb;if(bot>maxB)maxB=bot;}}' +
      'var bodyH=b.offsetHeight||0;' +
      'return Math.max(Math.ceil(Math.max(maxB+padB,bodyH)),180);}' +
      'function post(){var h=measure();if(Math.abs(h-last)>4){last=h;try{window.parent.postMessage({type:"GDR_WIDGET_RESIZE",widgetId:wid,height:h},"*");}catch(e){}}}' +
      'function sched(ms){if(tid)clearTimeout(tid);tid=setTimeout(post,ms||30);}' +
      'window.addEventListener("message",function(ev){var d=ev&&ev.data;if(d&&d.theme&&(d.theme==="light"||d.theme==="dark")){try{document.documentElement.setAttribute("data-theme",d.theme);}catch(e){}}});' +
      'window.addEventListener("load",function(){post();setTimeout(post,300);setTimeout(post,900);});' +
      'window.addEventListener("resize",function(){var w=window.innerWidth||0;if(w!==lastW){lastW=w;sched(40);}});' +
      'document.addEventListener("click",function(){setTimeout(post,60);setTimeout(post,280);});' +
      'if(typeof ResizeObserver==="function"&&document.body){try{new ResizeObserver(function(){sched(30);}).observe(document.body);}catch(e){}}' +
      'if(typeof MutationObserver==="function"&&document.body){try{new MutationObserver(function(){sched(40);}).observe(document.body,{childList:true,subtree:true,attributes:true});}catch(e){}}' +
      'post();})();'
    );
  }

  function extractStructuredTableData(tableEl) {
    const rows = [];
    const collectRows = (container) => {
      for (const child of toArray(container.children)) {
        const t = (child.tagName || '').toUpperCase();
        if (t === 'TR') {
          const inThead = (container.tagName || '').toUpperCase() === 'THEAD';
          const cells = [];
          for (const c of toArray(child.children)) {
            const ct = (c.tagName || '').toUpperCase();
            if (ct !== 'TH' && ct !== 'TD') continue;
            cells.push({
              text: getElText(c).replace(/\s+/g, ' ').trim(),
              isHeader: inThead || ct === 'TH',
              colSpan: Math.max(1, parseInt(getElAttr(c, 'colspan') || '1', 10) || 1),
              rowSpan: Math.max(1, parseInt(getElAttr(c, 'rowspan') || '1', 10) || 1),
            });
          }
          if (cells.length > 0) {
            rows.push({
              isHeaderRow: inThead || cells.every((c) => c.isHeader),
              cells,
            });
          }
        } else if (t === 'THEAD' || t === 'TBODY' || t === 'TFOOT') {
          collectRows(child);
        }
      }
    };
    collectRows(tableEl);
    return rows.length > 0 ? { rows } : null;
  }

  function stripRemoteGoogleFontFaces(html) {
    let out = String(html || '');
    // Remove Google Fonts preconnect hints (noisy offline)
    out = out.replace(/<link\b[^>]*rel\s*=\s*["']?preconnect["']?[^>]*fonts\.g(?:oogleapis|static)\.com[^>]*>/gi, '');
    // Remove external Google Fonts stylesheets unless they provide Material Symbols/Icons
    out = out.replace(/<link\b[^>]*rel\s*=\s*["']?stylesheet["']?[^>]*href\s*=\s*["'][^"']*fonts\.googleapis\.com\/css[^"']*["'][^>]*>/gi, (m) => {
      return /material[+\s]?(?:symbols|icons)/i.test(m) ? m : '';
    });
    // Strip bloated @font-face declarations referencing fonts.gstatic.com inside <style> tags
    out = out.replace(/<style\b([^>]*)>([\s\S]*?)<\/style>/gi, (full, attrs, css) => {
      if (!/fonts\.gstatic\.com/i.test(css)) return full;
      let cleaned = css.replace(
        /(?:\/\*[^*]*\*\/\s*)?@font-face\s*\{[^}]*fonts\.gstatic\.com[^}]*\}\s*/gi,
        (block) => (/font-family\s*:\s*["']?[^"';}]*material[\s+]?(?:symbols|icons)/i.test(block) ? block : '')
      );
      cleaned = cleaned.replace(/\n{3,}/g, '\n\n').trim();
      if (!cleaned) return '';
      return '<style' + attrs + '>' + cleaned + '</style>';
    });
    return out;
  }

  function injectWidgetChineseFontFallback(html) {
    const out = String(html || '');
    if (/id=["']gdr-widget-font-fix["']/i.test(out)) return out;
    const css =
      ':root{--font-family:"PingFang SC","Hiragino Sans GB","Source Han Sans SC","Noto Sans SC","Microsoft YaHei",-apple-system,BlinkMacSystemFont,"Segoe UI",sans-serif!important}' +
      'html,body{height:auto!important;min-height:0!important;font-family:"PingFang SC","Hiragino Sans GB","Source Han Sans SC","Noto Sans SC","Microsoft YaHei",-apple-system,BlinkMacSystemFont,"Segoe UI",sans-serif;font-variant-numeric:tabular-nums;-webkit-font-smoothing:antialiased}';
    const styleTag = '<style id="gdr-widget-font-fix">' + css + '</style>';
    if (/<\/head>/i.test(out)) return out.replace(/<\/head>/i, styleTag + '</head>');
    if (/<body\b[^>]*>/i.test(out)) return out.replace(/<body\b[^>]*>/i, (m) => m + styleTag);
    return styleTag + out;
  }

  async function snapshotDocumentForHtml(doc, widgetId) {
    const clone = doc.documentElement.cloneNode(true);

    // Strip meta CSP that could block inline scripts inside srcdoc
    for (const m of toArray(clone.querySelectorAll('meta[http-equiv]'))) {
      if (/content-security-policy/i.test(m.getAttribute('http-equiv') || '')) m.remove();
    }

    // Resolve and inline images as Base64 data URIs
    const liveImgs = toArray(doc.querySelectorAll('img'));
    const cloneImgs = toArray(clone.querySelectorAll('img'));
    for (let i = 0; i < cloneImgs.length; i += 1) {
      const ci = cloneImgs[i];
      const li = liveImgs[i];
      const rawSrc = (li && (li.currentSrc || li.src)) || ci.getAttribute('src') || '';
      if (!rawSrc || /^data:/i.test(rawSrc)) continue;
      try {
        const asset = await extractImageAsset(li || ci, true, doc);
        if (asset && asset.bytes && asset.bytes.length > 0) {
          ci.setAttribute('src', 'data:' + mimeFromFormat(asset.format) + ';base64,' + bytesToBase64(asset.bytes));
          ci.removeAttribute('srcset');
        }
      } catch (_) {
        // Keep original URL if inaccessible
      }
    }

    // Inline external stylesheets when fetchable (skip remote Google Fonts CSS)
    for (const lnk of toArray(clone.querySelectorAll('link[rel="stylesheet"][href]'))) {
      const href = lnk.getAttribute('href') || '';
      if (!/^https?:\/\//i.test(href)) continue;
      if (/fonts\.googleapis\.com\/css/i.test(href) && !/material[+\s]?(?:symbols|icons)/i.test(href)) {
        lnk.remove();
        continue;
      }
      try {
        const cssText = await gmFetchText(href);
        if (cssText && cssText.length <= MAX_INLINE_SCRIPT_BYTES) {
          const styleEl = doc.createElement('style');
          styleEl.textContent = cssText;
          lnk.replaceWith(styleEl);
        }
      } catch (_) {
        // Keep external link tag as fallback
      }
    }

    // Inline external scripts (<= 2MB) for true offline interactivity
    for (const scr of toArray(clone.querySelectorAll('script[src]'))) {
      const src = scr.getAttribute('src') || '';
      if (!/^https?:\/\//i.test(src)) continue;
      try {
        const jsText = await gmFetchText(src);
        if (jsText && jsText.length <= MAX_INLINE_SCRIPT_BYTES) {
          const inlineScr = doc.createElement('script');
          const typeAttr = scr.getAttribute('type');
          if (typeAttr) inlineScr.setAttribute('type', typeAttr);
          inlineScr.textContent = jsText;
          scr.replaceWith(inlineScr);
        }
      } catch (_) {
        // Keep external script tag as fallback
      }
    }

    const heading = doc.querySelector('h1, h2, h3');
    const title = (heading && getElText(heading)) || doc.title || '';
    const height = Math.max(
      doc.documentElement ? doc.documentElement.scrollHeight : 0,
      doc.body ? doc.body.scrollHeight : 0,
      260
    );

    let serialized = '<!doctype html>\n' + clone.outerHTML;
    serialized = stripRemoteGoogleFontFaces(serialized);
    serialized = injectWidgetChineseFontFallback(serialized);
    serialized = injectResizeReporterIntoHtml(serialized, widgetId);

    return {
      ok: true,
      title: String(title).replace(/\s+/g, ' ').trim(),
      height,
      html: serialized,
    };
  }

  async function snapshotDocumentForWord(doc) {
    const heading = doc.querySelector('h1, h2, h3');
    const title = (heading && getElText(heading)) || doc.title || '';
    const height = Math.max(
      doc.documentElement ? doc.documentElement.scrollHeight : 0,
      doc.body ? doc.body.scrollHeight : 0,
      200
    );

    const images = [];
    const mediaNodes = collectMediaNodes(doc.body || doc.documentElement);
    for (const item of mediaNodes) {
      try {
        let asset = null;
        if (item.kind === 'img') asset = await extractImageAsset(item.el, false, doc);
        else if (item.kind === 'svg') asset = await extractSvgAsset(item.el, doc);
        else if (item.kind === 'canvas') asset = await extractCanvasAsset(item.el, doc);
        if (asset && asset.bytes && asset.bytes.length > 0) {
          images.push({
            base64: bytesToBase64(asset.bytes),
            width: asset.width,
            height: asset.height,
            format: asset.format,
            caption: findNearbyCaption(item.el),
          });
        }
      } catch (_) {
        // Skip failed graphic inside widget
      }
    }

    const tables = [];
    for (const tbl of toArray(doc.querySelectorAll('table'))) {
      const parsed = extractStructuredTableData(tbl);
      if (parsed) tables.push(parsed);
    }

    const textBlocks = [];
    if (images.length === 0 && tables.length === 0 && doc.body) {
      const rawLines = (doc.body.innerText || doc.body.textContent || '')
        .split('\n')
        .map((s) => s.trim())
        .filter((s) => s.length >= 4);
      for (const line of rawLines.slice(0, 60)) textBlocks.push(line);
    }

    return {
      ok: true,
      title: String(title).replace(/\s+/g, ' ').trim(),
      height,
      images,
      tables,
      textBlocks,
    };
  }

  function decodeHtmlEntities(str) {
    return String(str || '')
      .replace(/&lt;/gi, '<')
      .replace(/&gt;/gi, '>')
      .replace(/&quot;/gi, '"')
      .replace(/&#39;|&apos;/gi, "'")
      .replace(/&nbsp;/gi, ' ')
      .replace(/&#(\d+);/g, (_, n) => {
        const code = parseInt(n, 10);
        return code > 0 ? String.fromCharCode(code) : '';
      })
      .replace(/&amp;/gi, '&');
  }

  function cleanWidgetTitle(raw) {
    const decoded = decodeHtmlEntities(String(raw || ''));
    return decoded
      .replace(/<[^>]+>/g, '')
      .replace(/\s+/g, ' ')
      .trim();
  }

  function parseHtmlAttrsString(attrStr) {
    const attrs = {};
    const re = /([a-zA-Z_:][a-zA-Z0-9_.:-]*)\s*(?:=\s*(?:"([^"]*)"|'([^']*)'|([^\s"'=<>`]+)))?/g;
    let m;
    while ((m = re.exec(String(attrStr || ''))) !== null) {
      const k = m[1].toLowerCase();
      const v = m[2] !== undefined ? m[2] : (m[3] !== undefined ? m[3] : (m[4] !== undefined ? m[4] : ''));
      attrs[k] = decodeHtmlEntities(v);
    }
    return attrs;
  }

  function parseHtmlTableString(tableHtml) {
    const rows = [];
    const trRe = /<tr\b[^>]*>([\s\S]*?)<\/tr>/gi;
    const theadMatch = String(tableHtml || '').match(/<thead\b[^>]*>([\s\S]*?)<\/thead>/i);
    const theadStart = theadMatch ? theadMatch.index : -1;
    const theadEnd = theadMatch ? theadMatch.index + theadMatch[0].length : -1;

    let trMatch;
    while ((trMatch = trRe.exec(String(tableHtml || ''))) !== null) {
      const inThead = theadStart >= 0 && trMatch.index >= theadStart && trMatch.index < theadEnd;
      const cellRe = /<(th|td)\b([^>]*)>([\s\S]*?)<\/\1>/gi;
      const cells = [];
      let cm;
      while ((cm = cellRe.exec(trMatch[1])) !== null) {
        const tag = cm[1].toLowerCase();
        const attrs = parseHtmlAttrsString(cm[2]);
        const text = cleanWidgetTitle(cm[3].replace(/<br\s*\/?>/gi, ' '));
        cells.push({
          text,
          isHeader: inThead || tag === 'th',
          colSpan: Math.max(1, parseInt(attrs.colspan || '1', 10) || 1),
          rowSpan: Math.max(1, parseInt(attrs.rowspan || '1', 10) || 1),
        });
      }
      if (cells.length > 0) {
        rows.push({
          isHeaderRow: inThead || cells.every((c) => c.isHeader),
          cells,
        });
      }
    }
    return rows.length > 0 ? { rows } : null;
  }

  async function rasterizeSvgStringToPng(svgXml) {
    if (typeof Blob === 'undefined' || typeof URL === 'undefined' || typeof document === 'undefined') return null;
    const openMatch = svgXml.match(/<svg\b([^>]*)>/i);
    if (!openMatch) return null;
    const attrs = parseHtmlAttrsString(openMatch[1]);
    let baseW = parseFloat(attrs.width) || 0;
    let baseH = parseFloat(attrs.height) || 0;
    if ((!baseW || !baseH) && attrs.viewbox) {
      const parts = attrs.viewbox.split(/[\s,]+/).map(Number);
      if (parts.length === 4 && parts[2] > 0 && parts[3] > 0) {
        baseW = baseW || parts[2];
        baseH = baseH || parts[3];
      }
    }
    if (baseW > 0 && baseH > 0 && baseW < 80 && baseH < 60) return null;
    baseW = Math.max(120, Math.round(baseW || 600));
    baseH = Math.max(80, Math.round(baseH || 360));

    let normalized = svgXml;
    if (!/\bxmlns\s*=/i.test(openMatch[1])) {
      normalized = normalized.replace(/<svg\b/i, '<svg xmlns="http://www.w3.org/2000/svg"');
    }
    if (!/\bwidth\s*=/i.test(openMatch[1])) {
      normalized = normalized.replace(/<svg\b/i, '<svg width="' + baseW + '"');
    }
    if (!/\bheight\s*=/i.test(openMatch[1])) {
      normalized = normalized.replace(/<svg\b/i, '<svg height="' + baseH + '"');
    }

    const svgBlob = new Blob([normalized], { type: 'image/svg+xml;charset=utf-8' });
    const objUrl = URL.createObjectURL(svgBlob);
    try {
      const img = await loadImageElement(objUrl);
      const scale = 2;
      const c = document.createElement('canvas');
      c.width = baseW * scale;
      c.height = baseH * scale;
      const ctx = c.getContext('2d');
      ctx.fillStyle = '#FFFFFF';
      ctx.fillRect(0, 0, c.width, c.height);
      ctx.scale(scale, scale);
      ctx.drawImage(img, 0, 0, baseW, baseH);
      return { bytes: await canvasToPngBytes(c), width: baseW, height: baseH, format: 'png' };
    } finally {
      URL.revokeObjectURL(objUrl);
    }
  }

  function isLikelyRemoteImageUrl(url) {
    if (!/^https?:\/\//i.test(url)) return false;
    if (/\.(?:woff2?|ttf|otf|eot|css|js|mjs|json|html?|mp4|webm|mp3)(?:\?|$)/i.test(url)) return false;
    if (/fonts\.g(?:oogleapis|static)\.com/i.test(url)) return false;
    if (/google\.com\/s2\/favicons/i.test(url)) return false;
    if (/\.(?:png|jpe?g|gif|webp|svg|avif)(?:\?|$)/i.test(url)) return true;
    if (/(?:googleusercontent\.com|ggpht\.com|encrypted-tbn\d*\.gstatic\.com)/i.test(url)) return true;
    return false;
  }

  async function inlineWidgetHtmlAssets(rawHtml, widgetId, fetchHooks) {
    const fetchBin = (fetchHooks && fetchHooks.fetchBytes) || gmFetchArrayBuffer;
    const fetchTxt = (fetchHooks && fetchHooks.fetchText) || gmFetchText;
    let out = String(rawHtml || '');

    // 1. Strip meta CSP tags that can block inline scripts in srcdoc
    out = out.replace(/<meta\b[^>]*http-equiv\s*=\s*["']?content-security-policy["']?[^>]*>/gi, '');

    // 2. Strip bloated remote Google Fonts @font-face declarations (~375KB savings per widget)
    out = stripRemoteGoogleFontFaces(out);

    // 3. Inline external stylesheets (<= 2MB, skipping remote Google Fonts)
    const linkMatches = [...out.matchAll(/<link\b([^>]*)>/gi)];
    for (const m of linkMatches) {
      const attrs = parseHtmlAttrsString(m[1]);
      if ((attrs.rel || '').toLowerCase() !== 'stylesheet') continue;
      const href = attrs.href || '';
      if (!/^https?:\/\//i.test(href)) continue;
      if (/fonts\.googleapis\.com\/css/i.test(href) && !/material[+\s]?(?:symbols|icons)/i.test(href)) {
        out = out.replace(m[0], '');
        continue;
      }
      try {
        const cssText = await fetchTxt(href);
        if (cssText && cssText.length <= MAX_INLINE_SCRIPT_BYTES) {
          out = out.replace(m[0], '<style>' + cssText + '</style>');
        }
      } catch (_) {
        // Keep external link tag as fallback
      }
    }

    // 4. Inline remote <img src="https://..."> as Base64 data URIs
    const imgTags = out.match(/<img\b[^>]*>/gi) || [];
    const urlDataCache = new Map();
    const fetchImageDataUrl = async (url) => {
      if (urlDataCache.has(url)) return urlDataCache.get(url);
      urlDataCache.set(url, null);
      try {
        const bytes = await fetchBin(url);
        if (bytes && bytes.length > 0) {
          const fmt = detectImageFormat(bytes);
          if (fmt !== 'unknown') {
            const dataUrl = 'data:' + mimeFromFormat(fmt) + ';base64,' + bytesToBase64(bytes);
            urlDataCache.set(url, dataUrl);
            return dataUrl;
          }
        }
      } catch (_) {
        // Keep original URL on fetch failure
      }
      return null;
    };

    for (const tag of imgTags) {
      const srcM = tag.match(/\bsrc\s*=\s*(?:"([^"]+)"|'([^']+)'|([^\s"'=<>`]+))/i);
      const url = srcM ? decodeHtmlEntities(srcM[1] || srcM[2] || srcM[3] || '') : '';
      if (!url || !/^https?:\/\//i.test(url)) continue;
      await fetchImageDataUrl(url);
    }

    out = out.replace(/<img\b[^>]*>/gi, (tag) => {
      const srcM = tag.match(/\bsrc\s*=\s*(?:"([^"]+)"|'([^']+)'|([^\s"'=<>`]+))/i);
      const url = srcM ? decodeHtmlEntities(srcM[1] || srcM[2] || srcM[3] || '') : '';
      const dataUrl = urlDataCache.get(url);
      if (!dataUrl) return tag;
      let updated = tag.replace(/\s*\bsrcset\s*=\s*(?:"[^"]*"|'[^']*'|[^\s"'=<>`]+)/gi, '');
      updated = updated.replace(/\bsrc\s*=\s*(?:"[^"]*"|'[^']*'|[^\s"'=<>`]+)/i, 'src="' + dataUrl + '"');
      return updated;
    });

    // 5. Inline CSS url(...) images & dynamic JS/JSON Google image URLs
    const extraImageUrls = new Set();
    for (const m of out.matchAll(CSS_URL_IMAGE_RE)) {
      const u = decodeHtmlEntities(m[2] || '');
      if (isLikelyRemoteImageUrl(u)) extraImageUrls.add(u);
    }
    for (const m of out.matchAll(GOOGLE_DYNAMIC_IMG_URL_RE)) {
      const u = decodeHtmlEntities(m[0] || '');
      if (isLikelyRemoteImageUrl(u)) extraImageUrls.add(u);
    }
    for (const u of extraImageUrls) {
      const dataUrl = await fetchImageDataUrl(u);
      if (dataUrl) {
        out = out.split(u).join(dataUrl);
        const escapedAmp = u.replace(/&/g, '&amp;');
        if (escapedAmp !== u) out = out.split(escapedAmp).join(dataUrl);
      }
    }

    // 6. Inline external scripts (<= 2MB) for true offline interactivity
    const scriptMatches = [...out.matchAll(/<script\b([^>]*)>\s*<\/script>/gi)];
    for (const m of scriptMatches) {
      const attrs = parseHtmlAttrsString(m[1]);
      const src = attrs.src || '';
      if (!/^https?:\/\//i.test(src)) continue;
      try {
        const jsText = await fetchTxt(src);
        if (jsText && jsText.length <= MAX_INLINE_SCRIPT_BYTES) {
          const safeJs = jsText.replace(/<\/script/gi, '<\\/script');
          const typeAttr = attrs.type ? ' type="' + escapeAttr(attrs.type) + '"' : '';
          out = out.replace(m[0], '<script' + typeAttr + '>' + safeJs + '</scr' + 'ipt>');
        }
      } catch (_) {
        // Keep external script tag as fallback
      }
    }

    // 7. Inject Chinese sans-serif fallback & height/theme bridge
    out = injectWidgetChineseFontFallback(out);
    return injectResizeReporterIntoHtml(out, widgetId);
  }

  async function extractWordAssetsFromRawHtml(rawHtml, fallbackTitle, fetchHooks) {
    const fetchBin = (fetchHooks && fetchHooks.fetchBytes) || gmFetchArrayBuffer;
    const html = String(rawHtml || '');

    const titleM = html.match(/<title\b[^>]*>([\s\S]*?)<\/title>/i);
    const hM = html.match(/<h[1-3]\b[^>]*>([\s\S]*?)<\/h[1-3]>/i);
    const rawTitle = (hM && hM[1]) || (titleM && titleM[1]) || fallbackTitle || '';
    const title = cleanWidgetTitle(rawTitle) || cleanWidgetTitle(fallbackTitle) || '';

    const images = [];
    const processedImgSrcs = new Set();

    const pushImageFromSrc = async (src, caption, widthHint, heightHint) => {
      if (!src || processedImgSrcs.has(src)) return;
      processedImgSrcs.add(src);
      try {
        let bytes = null;
        if (/^data:/i.test(src)) bytes = dataUrlToBytes(src);
        else if (/^https?:\/\//i.test(src)) bytes = await fetchBin(src);
        if (!bytes || bytes.length === 0) return;

        const fmt = detectImageFormat(bytes);
        if (fmt === 'unknown') return;
        let asset = null;
        if (fmt === 'png' || fmt === 'jpg') {
          const parsed = readPngOrJpegSize(bytes, fmt);
          asset = {
            bytes,
            width: (parsed && parsed.width) || widthHint || 560,
            height: (parsed && parsed.height) || heightHint || 320,
            format: fmt,
          };
        } else {
          asset = await decodeBytesToPng(bytes, mimeFromFormat(fmt));
        }
        if (asset && asset.bytes && asset.bytes.length > 0) {
          images.push({
            base64: bytesToBase64(asset.bytes),
            width: asset.width,
            height: asset.height,
            format: asset.format,
            caption: cleanWidgetTitle(caption || ''),
          });
        }
      } catch (_) {
        // Skip failed image
      }
    };

    const imgTags = html.match(/<img\b[^>]*>/gi) || [];
    for (const tag of imgTags) {
      const attrs = parseHtmlAttrsString(tag.replace(/^<img\b|\s*\/?>$/gi, ''));
      const src = attrs.src || '';
      if (!src) continue;
      if (/(favicon|avatar|profile-pic|user-icon|logo-small|emoji)/i.test((attrs.alt || '') + ' ' + (attrs.class || ''))) continue;
      if (/google\.com\/s2\/favicons/i.test(src)) continue;
      await pushImageFromSrc(src, attrs.alt || '', parseFloat(attrs.width) || 0, parseFloat(attrs.height) || 0);
    }

    // Also pick up dynamic JS/JSON or CSS url(...) Google images
    for (const m of html.matchAll(CSS_URL_IMAGE_RE)) {
      const u = decodeHtmlEntities(m[2] || '');
      if (isLikelyRemoteImageUrl(u)) await pushImageFromSrc(u, '', 0, 0);
    }
    for (const m of html.matchAll(GOOGLE_DYNAMIC_IMG_URL_RE)) {
      const u = decodeHtmlEntities(m[0] || '');
      if (isLikelyRemoteImageUrl(u)) await pushImageFromSrc(u, '', 0, 0);
    }

    // Inline <svg> diagrams rasterized to PNG
    const svgRe = /<svg\b[\s\S]*?<\/svg>/gi;
    let svgM;
    while ((svgM = svgRe.exec(html)) !== null) {
      try {
        const asset = await rasterizeSvgStringToPng(svgM[0]);
        if (asset && asset.bytes && asset.bytes.length > 0) {
          images.push({
            base64: bytesToBase64(asset.bytes),
            width: asset.width,
            height: asset.height,
            format: 'png',
            caption: '',
          });
        }
      } catch (_) {
        // Skip unrenderable inline SVG
      }
    }

    // Extract structured tables (pure string parsing)
    const tables = [];
    const tblRe = /<table\b[^>]*>[\s\S]*?<\/table>/gi;
    let tblM;
    while ((tblM = tblRe.exec(html)) !== null) {
      const parsed = parseHtmlTableString(tblM[0]);
      if (parsed) tables.push(parsed);
    }

    const hasCanvas = /<canvas\b/i.test(html);
    const textBlocks = [];
    if (images.length === 0 && tables.length === 0 && !hasCanvas) {
      const bodyM = html.match(/<body\b[^>]*>([\s\S]*?)<\/body>/i);
      const bodyClean = (bodyM ? bodyM[1] : html)
        .replace(/<script\b[\s\S]*?<\/script>/gi, ' ')
        .replace(/<style\b[\s\S]*?<\/style>/gi, ' ')
        .replace(/<\/(div|p|li|tr|h[1-6]|br)\s*>/gi, '\n')
        .replace(/<[^>]+>/g, ' ');
      const lines = decodeHtmlEntities(bodyClean)
        .split('\n')
        .map((s) => s.replace(/\s+/g, ' ').trim())
        .filter((s) => s.length >= 4);
      for (const line of lines.slice(0, 60)) textBlocks.push(line);
    }

    return {
      ok: true,
      title,
      height: 400,
      hasCanvas,
      images,
      tables,
      textBlocks,
    };
  }

  function createChildCapturePoster(winObj, locObj) {
    let lastFingerprint = '';
    return function postCapturedBody(htmlStr, sourceKind) {
      if (typeof htmlStr !== 'string' || htmlStr.length < 10) return false;
      const fp = htmlStr.length + ':' + htmlStr.slice(0, 64) + ':' + htmlStr.slice(-48);
      if (fp === lastFingerprint) return false;
      lastFingerprint = fp;

      const targetParent = winObj && winObj.parent;
      if (!targetParent || typeof targetParent.postMessage !== 'function') return false;
      try {
        targetParent.postMessage(
          {
            channel: BRIDGE_CHANNEL,
            type: 'WIDGET_BODY_CAPTURED',
            frameOrigin: (locObj && locObj.origin) || '',
            frameHref: (locObj && locObj.href) || '',
            sourceKind: sourceKind || 'message',
            body: htmlStr,
          },
          '*'
        );
        return true;
      } catch (_) {
        return false;
      }
    };
  }

  function createChildBridgeHandler(winObj, locObj) {
    const postBody = createChildCapturePoster(winObj, locObj);
    return function onShimMessage(event) {
      const data = event && event.data;
      if (!data || typeof data !== 'object') return;
      if (typeof data.mimeType !== 'string' || !/^text\/html/i.test(data.mimeType)) return;
      let htmlStr = '';
      if (typeof data.body === 'string') {
        htmlStr = data.body;
      } else if (data.body instanceof ArrayBuffer && typeof TextDecoder === 'function') {
        htmlStr = new TextDecoder().decode(data.body);
      } else if (ArrayBuffer.isView(data.body) && typeof TextDecoder === 'function') {
        htmlStr = new TextDecoder().decode(data.body);
      } else {
        return;
      }
      postBody(htmlStr, 'message');
    };
  }

  function installChildTripleInsurance(winObj, locObj, docProto, urlObj) {
    const postBody = createChildCapturePoster(winObj, locObj);

    // Insurance #1: Capture-phase message listener BEFORE shim.html navigates or writes
    const onShimMessage = (event) => {
      const data = event && event.data;
      if (!data || typeof data !== 'object') return;
      if (typeof data.mimeType !== 'string' || !/^text\/html/i.test(data.mimeType)) return;
      let htmlStr = '';
      if (typeof data.body === 'string') {
        htmlStr = data.body;
      } else if (data.body instanceof ArrayBuffer && typeof TextDecoder === 'function') {
        htmlStr = new TextDecoder().decode(data.body);
      } else if (ArrayBuffer.isView(data.body) && typeof TextDecoder === 'function') {
        htmlStr = new TextDecoder().decode(data.body);
      } else {
        return;
      }
      postBody(htmlStr, 'message');
    };
    if (winObj && typeof winObj.addEventListener === 'function') {
      winObj.addEventListener('message', onShimMessage, true);
    }

    // Insurance #2: Document.prototype.write / writeln interception
    if (docProto) {
      let writeAccum = '';
      const wrapWrite = (methodName) => {
        const orig = docProto[methodName];
        if (typeof orig !== 'function') return;
        try {
          docProto[methodName] = function () {
            try {
              const chunk = toArray(arguments).join('') + (methodName === 'writeln' ? '\n' : '');
              writeAccum += chunk;
              if (writeAccum.length >= 40 && /<(?:!doctype|html|head|body|div|table|svg|canvas|script)\b/i.test(writeAccum)) {
                postBody(writeAccum, 'document.' + methodName);
              }
            } catch (_) {
              // Never break host write
            }
            return orig.apply(this, arguments);
          };
        } catch (_) {
          // Prototype non-writable
        }
      };
      wrapWrite('write');
      wrapWrite('writeln');
    }

    // Insurance #3: URL.createObjectURL interception for text/html Blobs
    if (urlObj && typeof urlObj.createObjectURL === 'function') {
      const origCreate = urlObj.createObjectURL;
      try {
        urlObj.createObjectURL = function (blob) {
          const result = origCreate.apply(this, arguments);
          try {
            if (blob && typeof blob === 'object' && typeof blob.size === 'number' && blob.size >= 40 && blob.size <= 8 * 1024 * 1024) {
              const bType = String(blob.type || '');
              if (/^text\/html/i.test(bType) || !bType) {
                if (typeof blob.text === 'function') {
                  blob.text().then((txt) => {
                    if (typeof txt === 'string' && /<(?:!doctype|html|head|body)\b/i.test(txt)) {
                      postBody(txt, 'blob-url');
                    }
                  }).catch(() => {});
                }
              }
            }
          } catch (_) {
            // Never break object URL creation
          }
          return result;
        };
      } catch (_) {
        // Non-writable
      }
    }

    return { onShimMessage, postBody };
  }

  function installChildFrameBridge() {
    const locObj = typeof location !== 'undefined' ? location : (typeof window !== 'undefined' && window.location ? window.location : null);
    const docProto = typeof Document !== 'undefined' && Document.prototype ? Document.prototype : null;
    const urlObj = typeof URL !== 'undefined' ? URL : null;
    installChildTripleInsurance(window, locObj, docProto, urlObj);

    window.addEventListener('message', async (event) => {
      const msg = event && event.data;
      if (!msg || msg.channel !== BRIDGE_CHANNEL || msg.type !== 'CAPTURE_WIDGET') return;
      if (!event.source || typeof event.source.postMessage !== 'function') return;

      const replyBase = {
        channel: BRIDGE_CHANNEL,
        type: 'CAPTURE_WIDGET_RESULT',
        reqId: msg.reqId,
        widgetId: msg.widgetId,
      };
      try {
        const payload =
          msg.mode === 'word'
            ? await snapshotDocumentForWord(document)
            : await snapshotDocumentForHtml(document, msg.widgetId);
        event.source.postMessage(Object.assign(replyBase, payload), '*');
      } catch (err) {
        event.source.postMessage(
          Object.assign(replyBase, { ok: false, error: err && err.message ? err.message : String(err) }),
          '*'
        );
      }
    });
  }

  function installTopCaptureListener() {
    window.addEventListener('message', (event) => {
      const data = event && event.data;
      if (!data || data.channel !== BRIDGE_CHANNEL || data.type !== 'WIDGET_BODY_CAPTURED') return;
      if (typeof data.body !== 'string' || data.body.length < 10) return;

      const entry = {
        html: data.body,
        origin: data.frameOrigin || '',
        href: data.frameHref || '',
        sourceKind: data.sourceKind || 'message',
        ts: Date.now(),
        consumed: false,
      };
      if (entry.origin && entry.origin !== 'null') {
        const prev = capturedWidgetsByOrigin.get(entry.origin);
        if (!prev || entry.html.length >= prev.html.length) {
          capturedWidgetsByOrigin.set(entry.origin, entry);
        }
      }
      if (entry.href) {
        const prev = capturedWidgetsByHref.get(entry.href);
        if (!prev || entry.html.length >= prev.html.length) {
          capturedWidgetsByHref.set(entry.href, entry);
        }
      }
      capturedWidgetsLog.push(entry);
    });
  }

  function getCachedWidgetHtml(srcAttr, sinceTs) {
    if (srcAttr) {
      if (capturedWidgetsByHref.has(srcAttr)) {
        const e = capturedWidgetsByHref.get(srcAttr);
        e.consumed = true;
        return e.html;
      }
      try {
        const parsed = new URL(srcAttr, typeof location !== 'undefined' ? location.href : 'https://gemini.google.com/');
        if (parsed.origin && capturedWidgetsByOrigin.has(parsed.origin)) {
          const e = capturedWidgetsByOrigin.get(parsed.origin);
          e.consumed = true;
          return e.html;
        }
      } catch (_) {
        // Ignore malformed URL
      }
    }
    if (typeof sinceTs === 'number') {
      for (let i = capturedWidgetsLog.length - 1; i >= 0; i -= 1) {
        const e = capturedWidgetsLog[i];
        if (!e.consumed && e.ts >= sinceTs) {
          e.consumed = true;
          return e.html;
        }
      }
    }
    return null;
  }

  function requestWidgetViaPostMessage(iframe, mode, widgetId) {
    return new Promise((resolve) => {
      if (!iframe || !iframe.contentWindow) {
        resolve({ ok: false, error: 'no contentWindow' });
        return;
      }
      const reqId = 'gdr_' + Date.now() + '_' + Math.random().toString(36).slice(2, 9);
      let done = false;

      const cleanup = () => {
        if (done) return;
        done = true;
        window.removeEventListener('message', onMsg);
        clearTimeout(timer);
      };

      const onMsg = (event) => {
        const data = event && event.data;
        if (!data || data.channel !== BRIDGE_CHANNEL || data.type !== 'CAPTURE_WIDGET_RESULT') return;
        if (data.reqId !== reqId) return;
        cleanup();
        resolve(data);
      };

      const timer = setTimeout(() => {
        cleanup();
        resolve({ ok: false, error: 'timeout' });
      }, IFRAME_CAPTURE_TIMEOUT_MS);

      window.addEventListener('message', onMsg);
      try {
        iframe.contentWindow.postMessage(
          { channel: BRIDGE_CHANNEL, type: 'CAPTURE_WIDGET', reqId, mode, widgetId },
          '*'
        );
      } catch (err) {
        cleanup();
        resolve({ ok: false, error: err && err.message ? err.message : String(err) });
      }
    });
  }

  function injectResizeReporterIntoHtml(rawHtml, widgetId) {
    const scriptTag = '<script>' + buildWidgetResizeReporterCode(widgetId) + '</scr' + 'ipt>';
    if (/<\/body>/i.test(rawHtml)) {
      return rawHtml.replace(/<\/body>/i, scriptTag + '</body>');
    }
    return rawHtml + scriptTag;
  }

  async function captureSingleIframe(iframe, mode, widgetId, idxLabel, sinceTs) {
    const fallbackTitle = cleanWidgetTitle(getElAttr(iframe, 'title') || getElAttr(iframe, 'aria-label')) || '交互图表 #' + idxLabel;
    const rect = typeof iframe.getBoundingClientRect === 'function' ? iframe.getBoundingClientRect() : null;
    const fallbackHeight = Math.max(Math.round((rect && rect.height) || 380), 220);
    const srcAttr = getElAttr(iframe, 'src');
    const srcdocAttr = getElAttr(iframe, 'srcdoc');

    let captured = null;

    // Tier 0: Intercepted SafeContentFrame (shim.html) payload cached at document-start
    const cachedRawHtml = getCachedWidgetHtml(srcAttr, sinceTs);
    if (cachedRawHtml && cachedRawHtml.length > 20) {
      if (mode === 'html') {
        try {
          const inlined = await inlineWidgetHtmlAssets(cachedRawHtml, widgetId);
          const titleM = cachedRawHtml.match(/<title\b[^>]*>([\s\S]*?)<\/title>/i);
          captured = {
            ok: true,
            title: cleanWidgetTitle(fallbackTitle || (titleM && titleM[1]) || ''),
            height: fallbackHeight,
            html: inlined,
          };
        } catch (err) {
          console.warn(SCRIPT_TAG, 'inlineWidgetHtmlAssets failed:', err);
        }
      } else {
        try {
          captured = await extractWordAssetsFromRawHtml(cachedRawHtml, fallbackTitle);
          if (captured && captured.hasCanvas && (!captured.images || captured.images.length === 0)) {
            const live = await requestWidgetViaPostMessage(iframe, 'word', widgetId);
            if (live && live.ok && Array.isArray(live.images) && live.images.length > 0) {
              captured.images = live.images;
            }
          }
        } catch (err) {
          console.warn(SCRIPT_TAG, 'extractWordAssetsFromRawHtml failed:', err);
        }
      }
    }

    // Tier 1: Same-origin contentDocument or direct srcdoc
    if (!captured || !captured.ok) {
      try {
        const cdoc = iframe.contentDocument;
        const hasBodyContent = cdoc && cdoc.documentElement && (!cdoc.body || cdoc.body.childNodes.length > 0 || getElText(cdoc.body).length > 10);
        if (hasBodyContent) {
          captured =
            mode === 'word'
              ? await snapshotDocumentForWord(cdoc)
              : await snapshotDocumentForHtml(cdoc, widgetId);
        }
      } catch (_) {
        // Cross-origin frame — expected for *.usercontent.goog
      }
    }

    if ((!captured || !captured.ok) && mode === 'html' && srcdocAttr && srcdocAttr.trim().length > 20) {
      captured = {
        ok: true,
        title: fallbackTitle,
        height: fallbackHeight,
        html: injectResizeReporterIntoHtml(injectWidgetChineseFontFallback(stripRemoteGoogleFontFaces(srcdocAttr)), widgetId),
      };
    }

    // Tier 2: Cross-origin postMessage bridge via Tampermonkey injected child script
    if (!captured || !captured.ok) {
      const bridged = await requestWidgetViaPostMessage(iframe, mode, widgetId);
      if (bridged && bridged.ok) captured = bridged;
    }

    if (captured && captured.ok) {
      return {
        widgetId,
        ok: true,
        title: cleanWidgetTitle(captured.title || fallbackTitle) || fallbackTitle,
        height: Math.max(captured.height || fallbackHeight, 180),
        html: captured.html || '',
        images: Array.isArray(captured.images) ? captured.images : [],
        tables: Array.isArray(captured.tables) ? captured.tables : [],
        textBlocks: Array.isArray(captured.textBlocks) ? captured.textBlocks : [],
        src: srcAttr,
      };
    }
    return {
      widgetId,
      ok: false,
      title: fallbackTitle,
      height: fallbackHeight,
      html: '',
      images: [],
      tables: [],
      textBlocks: [],
      src: srcAttr,
      error: (captured && captured.error) || 'sandbox blocked',
    };
  }

  async function captureAllIframes(contentRoot, mode, onProgress, skipContainers, widgetCounterRef) {
    const iframes = [];
    const skipMap = skipContainers instanceof Map || skipContainers instanceof Set ? skipContainers : null;
    walkElements(contentRoot, (node) => {
      if (skipMap && skipMap.has(node)) return false;
      if (isButtonHiddenOrNoise(node)) return false;
      if ((node.tagName || '').toUpperCase() === 'IFRAME' && isUsefulIframe(node)) {
        iframes.push(node);
      }
      return true;
    });

    const resultMap = new Map();
    const counter = widgetCounterRef || { next: 0 };

    for (let i = 0; i < iframes.length; i += 1) {
      const iframe = iframes[i];
      const wIdx = counter.next++;
      const widgetId = 'w' + wIdx;
      const label = cleanWidgetTitle(getElAttr(iframe, 'title') || getElAttr(iframe, 'aria-label')) || '交互图表 #' + (wIdx + 1);
      if (typeof onProgress === 'function') onProgress(i + 1, iframes.length, label);
      const info = await captureSingleIframe(iframe, mode, widgetId, wIdx + 1);
      resultMap.set(iframe, info);
    }

    return resultMap;
  }

  // ---------- Slot-Anchored Virtualization Preloader & Live Capture ----------

  function findScrollContainer(root) {
    let scroller = root;
    while (scroller && scroller !== document.body && scroller !== document.documentElement) {
      if (scroller.scrollHeight > scroller.clientHeight + 50) break;
      scroller = scroller.parentElement;
    }
    return scroller;
  }

  async function waitForImgReady(img, timeoutMs) {
    if (!img) return;
    if (img.complete && img.naturalWidth > 0) return;
    await new Promise((resolve) => {
      const t = setTimeout(resolve, timeoutMs || 2200);
      img.addEventListener('load', () => { clearTimeout(t); resolve(); }, { once: true });
      img.addEventListener('error', () => { clearTimeout(t); resolve(); }, { once: true });
    });
  }

  async function captureMountedSlotNow(slotEl, mode, widgetCounterRef, sinceTs) {
    // Priority 1: Check for interactive <iframe> inside this virtualized slot
    const slotIframes = queryAllDeep(slotEl, 'iframe').filter(isUsefulIframe);
    if (slotIframes.length > 0) {
      const iframe = slotIframes[0];
      const wIdx = widgetCounterRef.next++;
      const widgetId = 'w' + wIdx;
      const widgetInfo = await captureSingleIframe(iframe, mode, widgetId, wIdx + 1, sinceTs);
      return { kind: 'widget', widgetInfo };
    }

    // Priority 2: Check for media (<img>, <svg>, <canvas>) inside this virtualized slot
    const mediaNodes = collectMediaNodes(slotEl);
    if (mediaNodes.length > 0) {
      const items = [];
      for (const item of mediaNodes) {
        try {
          if (item.kind === 'img') await waitForImgReady(item.el, 2200);
          let asset = null;
          if (item.kind === 'img') asset = await extractImageAsset(item.el, mode === 'html');
          else if (item.kind === 'svg') asset = await extractSvgAsset(item.el);
          else if (item.kind === 'canvas') asset = await extractCanvasAsset(item.el);
          if (asset && asset.bytes && asset.bytes.length > 0) {
            const caption = findNearbyCaption(item.el);
            items.push({
              dataUrl: 'data:' + mimeFromFormat(asset.format) + ';base64,' + bytesToBase64(asset.bytes),
              bytes: asset.bytes,
              width: asset.width,
              height: asset.height,
              format: asset.format,
              caption,
            });
          }
        } catch (err) {
          console.warn(SCRIPT_TAG, '槽位图片即时提取失败:', err);
        }
      }
      if (items.length > 0) {
        return { kind: 'media', items };
      }
    }
    return null;
  }

  async function preloadAndCaptureSlots(root, mode, onProgress) {
    const slotCapturedMap = new Map();
    const widgetCounterRef = { next: 0 };
    if (typeof window === 'undefined' || !root) return { slotCapturedMap, widgetCounterRef };

    const scroller = findScrollContainer(root);
    const origTop = scroller ? scroller.scrollTop : 0;
    const slots = findVirtualizedSlots(root);

    // Phase A: Anchor & capture every virtualized --x-height slot one-by-one while it is in viewport
    for (let i = 0; i < slots.length; i += 1) {
      const slotEl = slots[i];
      if (typeof onProgress === 'function') {
        onProgress('正在逐槽唤醒并锁定图表/看板 (' + (i + 1) + '/' + slots.length + ')...');
      }
      const slotEnterTs = Date.now() - 500;
      try {
        if (typeof slotEl.scrollIntoView === 'function') {
          slotEl.scrollIntoView({ block: 'center', behavior: 'instant' });
        }
      } catch (_) {
        try { slotEl.scrollIntoView({ block: 'center' }); } catch (__) { /* ignore */ }
      }

      // Poll until slot hydrates either an iframe (with captured shim payload) or loaded media
      const waitStart = Date.now();
      while (Date.now() - waitStart < SLOT_HYDRATE_TIMEOUT_MS) {
        const frames = queryAllDeep(slotEl, 'iframe').filter(isUsefulIframe);
        if (frames.length > 0) {
          const src = getElAttr(frames[0], 'src');
          const hasPayload =
            (src && (capturedWidgetsByHref.has(src) || getCachedWidgetHtml(src) !== null)) ||
            !!getElAttr(frames[0], 'srcdoc');
          if (hasPayload) break;
        } else {
          const media = collectMediaNodes(slotEl);
          if (media.length > 0) {
            const imgs = media.filter((m) => m.kind === 'img');
            if (imgs.length === 0 || imgs.every((m) => m.el.complete && m.el.naturalWidth > 0)) {
              break;
            }
          }
        }
        await new Promise((r) => setTimeout(r, 150));
      }

      // Immediately snapshot/freeze this slot BEFORE scrolling away (defeats Gemini virtualization unload!)
      const capturedRecord = await captureMountedSlotNow(slotEl, mode, widgetCounterRef, slotEnterTs);
      if (capturedRecord) {
        slotCapturedMap.set(slotEl, capturedRecord);
      }
    }

    // Phase B: Gentle sweep for any non-slot lazy images/iframes
    if (scroller && scroller.scrollHeight > scroller.clientHeight + 50) {
      const maxTop = scroller.scrollHeight - scroller.clientHeight;
      const step = 750;
      const sweepStart = Date.now();
      const maxSweepMs = slots.length > 0 ? 1400 : 2600;
      for (let y = 0; y <= maxTop && Date.now() - sweepStart < maxSweepMs; y += step) {
        scroller.scrollTop = y;
        await new Promise((r) => setTimeout(r, 90));
      }
      scroller.scrollTop = origTop;
      await new Promise((r) => setTimeout(r, 100));
    }

    // Wait briefly for any remaining non-slot images
    const remainingImgs = collectMediaNodes(root, slotCapturedMap).filter((m) => m.kind === 'img');
    await Promise.all(remainingImgs.map((m) => waitForImgReady(m.el, 2200)));

    return { slotCapturedMap, widgetCounterRef };
  }

  // ---------- Container Discovery & Clean Reference Link Collection ----------

  function extractCleanAnchorText(aEl) {
    const parts = [];
    const walk = (node) => {
      if (!node) return;
      if (node.nodeType === 3) {
        const t = normalizeText(node.nodeValue || '').replace(/\s+/g, ' ').trim();
        if (t) parts.push(t);
        return;
      }
      if (node.nodeType !== 1) return;
      const tag = (node.tagName || '').toUpperCase();
      if (NOISE_TAGS.has(tag) || isIconLigatureOrUiGlyph(node)) return;
      for (const ch of toArray(node.childNodes)) walk(ch);
    };
    walk(aEl);
    return parts.join(' ').replace(/\s+/g, ' ').trim();
  }

  function collectReferenceLinks(panelRoot, contentRoot) {
    const roots = [contentRoot];
    if (panelRoot && panelRoot !== contentRoot) roots.push(panelRoot);
    const seen = new Set();
    const links = [];
    for (const r of roots) {
      if (!r) continue;
      const anchors = [];
      walkElements(r, (el) => {
        if (isInsideThoughtBlock(el)) return false;
        if ((el.tagName || '').toUpperCase() === 'A') anchors.push(el);
        return true;
      });
      for (const a of anchors) {
        if (getElClass(a).includes('gdr-wbtn')) continue;
        const href = getElAttr(a, 'href').trim();
        if (!/^https?:\/\//i.test(href)) continue;
        if (/^https?:\/\/gemini\.google\.com\//i.test(href)) continue;
        if (/\.usercontent\.goog\/bard_web\/shim\.html/i.test(href)) continue;
        if (seen.has(href)) continue;
        seen.add(href);
        const text = extractCleanAnchorText(a);
        links.push({ url: href, title: text || href });
      }
    }
    return links;
  }

  function getButtonVisibleLabel(btn) {
    if (!btn) return '';
    const parts = [];
    const walk = (node) => {
      if (!node) return;
      if (node.nodeType === 3) {
        const t = String(node.nodeValue || '').trim();
        if (t) parts.push(t);
        return;
      }
      if (node.nodeType !== 1) return;
      const tag = (node.tagName || '').toUpperCase();
      if (tag === 'MAT-ICON' || tag === 'SVG' || tag === 'SCRIPT' || tag === 'STYLE') return;
      if (getElAttr(node, 'aria-hidden') === 'true') return;
      const cls = getElClass(node);
      if (/(material-icons|material-symbols|google-symbols|mat-icon|icon-font)/i.test(cls)) return;
      for (const ch of toArray(node.childNodes)) walk(ch);
    };
    walk(btn);
    return parts.join(' ').replace(/\s+/g, ' ').trim();
  }

  function findToolbarDocsButton() {
    const buttons = queryAllDeep(document, 'button');
    for (const btn of buttons) {
      if (getElAttr(btn, TOOLBAR_BTN_ATTR) === '1') continue;
      const txt = getButtonVisibleLabel(btn);
      const aria = getElAttr(btn, 'aria-label').trim();
      if (!DOCS_BTN_RE.test(txt) && !DOCS_BTN_RE.test(aria)) continue;

      let bar = btn.parentElement;
      let hasCopyNearby = false;
      for (let i = 0; i < 4 && bar; i += 1) {
        const peerBtns = queryAllDeep(bar, 'button');
        if (peerBtns.some((b) => COPY_BTN_RE.test(getButtonVisibleLabel(b)) || COPY_BTN_RE.test(getElAttr(b, 'aria-label').trim()))) {
          hasCopyNearby = true;
          break;
        }
        bar = bar.parentElement;
      }
      if (hasCopyNearby || /^(文档|导出到文档|Export to Docs)$/i.test(txt)) return btn;
    }
    return null;
  }

  function findReportContainers(triggerDocsBtn) {
    const excludeNodes = new Set();

    if (triggerDocsBtn) {
      let cur = triggerDocsBtn.parentElement;
      let toolbarContainer = triggerDocsBtn.parentElement;
      for (let depth = 0; depth < 8 && cur && cur !== document.body; depth += 1) {
        const tag = (cur.tagName || '').toUpperCase();
        const testId = (getElAttr(cur, 'data-test-id') || getElAttr(cur, 'data-testid')).toLowerCase();
        const txtLen = getElText(cur).length;
        const hasHeading = !!cur.querySelector('h1, h2');
        const isPanelTag =
          tag === 'EXTENDED-RESPONSE-PANEL' ||
          tag === 'DEEP-RESEARCH-IMMERSIVE-PANEL' ||
          testId.includes('immersive') ||
          testId.includes('research-panel') ||
          testId.includes('side-panel-deep-research');

        if (depth <= 3 && txtLen < 200) toolbarContainer = cur;

        if ((isPanelTag && txtLen > 500) || (hasHeading && txtLen > 1200 && cur.querySelector('p, table, ul, ol'))) {
          if (toolbarContainer) excludeNodes.add(toolbarContainer);
          let bestBody = null;
          for (const child of toArray(cur.children)) {
            if (child === toolbarContainer || (toolbarContainer && child.contains && child.contains(toolbarContainer))) continue;
            if (getElText(child).length > 500) {
              bestBody = child;
              break;
            }
          }
          return { panelRoot: cur, contentRoot: bestBody || cur, excludeNodes };
        }
        cur = cur.parentElement;
      }
    }

    const panelSelectors = [
      '[data-testid="side-panel-deep-research-content"]',
      'deep-research-immersive-panel',
      'extended-response-panel',
      'immersive-panel',
      '[data-test-id*="deep-research"]',
      '[data-test-id*="immersive-panel"]',
    ];
    for (const sel of panelSelectors) {
      for (const n of queryAllDeep(document, sel)) {
        if (getElText(n).length > 800) return { panelRoot: n, contentRoot: n, excludeNodes };
      }
    }

    const candidates = queryAllDeep(document, 'div, section, article, main').filter((el) => {
      if (el.tagName === 'BODY' || el.tagName === 'HTML') return false;
      const rect = el.getBoundingClientRect ? el.getBoundingClientRect() : null;
      if (!rect || rect.width < 320 || rect.height < 260) return false;
      const inRightHalf = rect.left > (window.innerWidth || 1200) * 0.28;
      return inRightHalf && el.querySelector('h1, h2') && getElText(el).length > 1500;
    });
    if (candidates.length > 0) {
      candidates.sort((a, b) => getElText(a).length - getElText(b).length);
      return { panelRoot: candidates[0], contentRoot: candidates[0], excludeNodes };
    }

    const responses = queryAllDeep(document, 'model-response, message-content, .model-response-text');
    for (let i = responses.length - 1; i >= 0; i -= 1) {
      if (getElText(responses[i]).length > 400) return { panelRoot: responses[i], contentRoot: responses[i], excludeNodes };
    }
    return null;
  }

  function detectReportTitle(panelRoot, contentRoot) {
    // Prefer concise report title metadata if present, otherwise first H1/H2
    for (const root of [contentRoot, panelRoot]) {
      if (!root) continue;
      let metaTitle = '';
      let firstH1 = '';
      walkElements(root, (el) => {
        if (el !== root && isNonReportBlock(el)) return false;
        if ((el.tagName || '').toUpperCase() === 'H1') {
          const t = getElText(el).replace(/\s+/g, ' ').trim();
          if (!t) return true;
          if (getElAttr(el, 'data-testid') === 'deep-research-report-title' && !metaTitle) metaTitle = t;
          if (!firstH1) firstH1 = t;
        }
        return true;
      });
      if (metaTitle && metaTitle.length >= 2) return metaTitle;
      if (firstH1 && firstH1.length >= 2) return firstH1;
    }
    for (const root of [contentRoot, panelRoot]) {
      if (!root) continue;
      const h2 = root.querySelector && root.querySelector('h2');
      if (h2 && getElText(h2).length >= 2) return getElText(h2).replace(/\s+/g, ' ').trim();
    }
    const pageTitle = (typeof document !== 'undefined' ? document.title : '')
      .replace(/\s*[-–—|]\s*Google\s*Gemini.*$/i, '')
      .trim();
    return pageTitle || 'Gemini Deep Research 报告';
  }

  // ---------- Interactive Single-File HTML Builder (Semantic Whitelist + Editorial CSS) ----------

  function buildInteractiveHtml(options) {
    const {
      contentRoot,
      title,
      imageDataUrlMap, // Map<Element, { dataUrl, caption? }>
      iframeHtmlMap,   // Map<Element, { widgetId, ok, title, height, html, src }>
      slotCapturedMap, // Optional Map<Element, { kind:'widget', widgetInfo } | { kind:'media', items:[...] }>
      referenceLinks,
      excludeNodes,
    } = options;

    const skipSet = new Set(excludeNodes instanceof Set ? excludeNodes : []);
    for (const dupH1 of findDuplicateTitleH1Set(contentRoot)) {
      skipSet.add(dupH1);
    }
    const imgMap = imageDataUrlMap instanceof Map ? imageDataUrlMap : new Map();
    const widgetMap = iframeHtmlMap instanceof Map ? iframeHtmlMap : new Map();
    const slotMap = slotCapturedMap instanceof Map ? slotCapturedMap : new Map();

    const toc = [];
    const widgetsPayload = {};
    let secCounter = 0;
    let totalChars = 0;

    function shouldSkip(el) {
      if (!el || el.nodeType !== 1) return false;
      if (skipSet.has(el)) return true;
      return isButtonHiddenOrNoise(el);
    }

    function buildFigureHtml(dataUrl, caption) {
      if (!dataUrl) return '';
      const cleanCap = caption ? cleanWidgetTitle(caption) : '';
      const capHtml = cleanCap ? '<figcaption>' + escapeHtml(cleanCap) + '</figcaption>' : '';
      return (
        '<figure class="gdr-figure">' +
        '<img class="gdr-zoomable" src="' + escapeAttr(dataUrl) + '" alt="' + escapeAttr(cleanCap) + '">' +
        capHtml + '</figure>'
      );
    }

    function buildWidgetCardHtml(info) {
      if (!info) return '';
      const cleanedTitle = cleanWidgetTitle(info.title || '交互组件') || '交互组件';
      const wTitle = escapeHtml(cleanedTitle);
      const wId = escapeAttr(info.widgetId || 'w0');
      const h = Math.max(Number(info.height) || 380, 200);
      if (info.ok && info.html) {
        widgetsPayload[info.widgetId] = info.html;
        return (
          '<section class="gdr-widget-card" data-card-id="' + wId + '">' +
          '<div class="gdr-widget-bar">' +
          '<span class="gdr-widget-title"><span class="gdr-widget-dot"></span>' + wTitle + '</span>' +
          '<div class="gdr-widget-actions">' +
          '<button type="button" class="gdr-wbtn" data-reset-widget="' + wId + '">重置视图</button>' +
          '<button type="button" class="gdr-wbtn" data-popout-widget="' + wId + '">新窗口打开</button>' +
          '</div></div>' +
          '<iframe class="gdr-widget-frame" data-widget-id="' + wId + '" ' +
          'sandbox="allow-scripts allow-same-origin allow-popups allow-downloads" ' +
          'style="height:' + h + 'px" title="' + escapeAttr(cleanedTitle) + '"></iframe>' +
          '</section>'
        );
      }
      if (info.src && /^https?:\/\//i.test(info.src)) {
        return (
          '<section class="gdr-widget-card gdr-widget-fallback">' +
          '<div class="gdr-widget-bar"><span class="gdr-widget-title"><span class="gdr-widget-dot gdr-widget-dot-warn"></span>' +
          wTitle + '（外部沙箱嵌入）</span>' +
          '<a class="gdr-wbtn" href="' + escapeAttr(info.src) + '" target="_blank" rel="noopener noreferrer">新窗口访问</a></div>' +
          '<iframe class="gdr-widget-frame" src="' + escapeAttr(info.src) + '" style="height:' + h + 'px" title="' + escapeAttr(cleanedTitle) + '"></iframe>' +
          '</section>'
        );
      }
      return (
        '<div class="gdr-widget-notice">未能捕获交互组件：<strong>' + wTitle + '</strong>（沙箱限制）</div>'
      );
    }

    function renderSlotRecord(record) {
      if (!record) return '';
      if (record.kind === 'widget' && record.widgetInfo) {
        return buildWidgetCardHtml(record.widgetInfo);
      }
      if (record.kind === 'media' && Array.isArray(record.items)) {
        return record.items.map((it) => buildFigureHtml(it.dataUrl, it.caption)).join('');
      }
      return '';
    }

    function serializeInline(node) {
      if (!node) return '';
      if (node.nodeType === 3) {
        const raw = normalizeText(node.nodeValue || '');
        totalChars += raw.trim().length;
        return escapeHtml(raw);
      }
      if (node.nodeType !== 1 || shouldSkip(node)) return '';
      if (slotMap.has(node)) return renderSlotRecord(slotMap.get(node));

      const tag = (node.tagName || '').toUpperCase();
      if (tag === 'BR') return '<br>';
      if (tag === 'IFRAME') {
        return widgetMap.has(node) ? buildWidgetCardHtml(widgetMap.get(node)) : '';
      }
      if (tag === 'IMG' || tag === 'CANVAS' || tag === 'SVG') {
        const asset = imgMap.get(node);
        if (asset && asset.dataUrl) return buildFigureHtml(asset.dataUrl, asset.caption);
        if (tag === 'IMG') {
          const fallbackSrc = getElAttr(node, 'src');
          if (fallbackSrc) return buildFigureHtml(fallbackSrc, getElAttr(node, 'alt'));
        }
        return '';
      }

      const inner = toArray(node.childNodes).map(serializeInline).join('');
      if (!inner) return '';

      if (tag === 'STRONG' || tag === 'B') return '<strong>' + inner + '</strong>';
      if (tag === 'EM' || tag === 'I') return '<em>' + inner + '</em>';
      if (tag === 'U') return '<u>' + inner + '</u>';
      if (tag === 'S' || tag === 'DEL' || tag === 'STRIKE') return '<del>' + inner + '</del>';
      if (tag === 'CODE' || tag === 'KBD' || tag === 'SAMP') return '<code>' + inner + '</code>';
      if (tag === 'SUP') return '<sup>' + inner + '</sup>';
      if (tag === 'SUB') return '<sub>' + inner + '</sub>';
      if (tag === 'MARK') return '<mark>' + inner + '</mark>';
      if (tag === 'A') {
        const href = getElAttr(node, 'href').trim();
        if (/^https?:\/\//i.test(href)) {
          return '<a href="' + escapeAttr(href) + '" target="_blank" rel="noopener noreferrer">' + inner + '</a>';
        }
        return inner;
      }
      // Unwrap bare SPAN or any other inline wrapper completely
      return inner;
    }

    function serializeTableCellContent(cellEl) {
      // Unwrap Gemini's <div><p><span>text</span></p></div> nesting cleanly
      const paraParts = [];
      let inlineAcc = '';
      const flushInline = () => {
        const trimmed = inlineAcc.trim();
        inlineAcc = '';
        if (trimmed) paraParts.push(trimmed);
      };
      const walkCell = (node) => {
        if (!node) return;
        if (node.nodeType === 3) {
          inlineAcc += serializeInline(node);
          return;
        }
        if (node.nodeType !== 1 || shouldSkip(node)) return;
        const t = (node.tagName || '').toUpperCase();
        if (t === 'P' || t === 'DIV' || t === 'LI') {
          flushInline();
          const sub = toArray(node.childNodes).map(serializeInline).join('').trim();
          if (sub) paraParts.push(sub);
          return;
        }
        if (t === 'UL' || t === 'OL') {
          flushInline();
          for (const ch of toArray(node.children)) {
            if ((ch.tagName || '').toUpperCase() === 'LI' && !shouldSkip(ch)) {
              const sub = toArray(ch.childNodes).map(serializeInline).join('').trim();
              if (sub) paraParts.push('• ' + sub);
            }
          }
          return;
        }
        inlineAcc += serializeInline(node);
      };
      for (const ch of toArray(cellEl.childNodes)) walkCell(ch);
      flushInline();
      return paraParts.join('<br>');
    }

    function serializeTable(tableEl) {
      const renderRows = (container, defaultHeader) => {
        const rowsHtml = [];
        for (const child of toArray(container.children)) {
          if (shouldSkip(child)) continue;
          const t = (child.tagName || '').toUpperCase();
          if (t === 'TR') {
            const cellsHtml = [];
            for (const c of toArray(child.children)) {
              if (shouldSkip(c)) continue;
              const ct = (c.tagName || '').toUpperCase();
              if (ct !== 'TH' && ct !== 'TD') continue;
              const outTag = (defaultHeader || ct === 'TH') ? 'th' : 'td';
              const attrs = [];
              const cs = parseInt(getElAttr(c, 'colspan') || '1', 10) || 1;
              const rs = parseInt(getElAttr(c, 'rowspan') || '1', 10) || 1;
              if (cs > 1) attrs.push('colspan="' + cs + '"');
              if (rs > 1) attrs.push('rowspan="' + rs + '"');
              if (outTag === 'th') attrs.push('scope="col"');
              const attrStr = attrs.length > 0 ? ' ' + attrs.join(' ') : '';
              cellsHtml.push('<' + outTag + attrStr + '>' + serializeTableCellContent(c) + '</' + outTag + '>');
            }
            if (cellsHtml.length > 0) rowsHtml.push('<tr>' + cellsHtml.join('') + '</tr>');
          }
        }
        return rowsHtml.join('');
      };

      let theadHtml = '';
      let tbodyHtml = '';
      let tfootHtml = '';
      const looseRows = [];

      for (const ch of toArray(tableEl.children)) {
        if (shouldSkip(ch)) continue;
        const t = (ch.tagName || '').toUpperCase();
        if (t === 'THEAD') theadHtml += renderRows(ch, true);
        else if (t === 'TBODY') tbodyHtml += renderRows(ch, false);
        else if (t === 'TFOOT') tfootHtml += renderRows(ch, false);
        else if (t === 'TR') looseRows.push(ch);
      }

      if (looseRows.length > 0) {
        const fakeContainer = { children: looseRows };
        tbodyHtml += renderRows(fakeContainer, false);
      }

      if (!theadHtml && !tbodyHtml && !tfootHtml) return '';
      return (
        '<div class="gdr-table-wrap"><table>' +
        (theadHtml ? '<thead>' + theadHtml + '</thead>' : '') +
        (tbodyHtml ? '<tbody>' + tbodyHtml + '</tbody>' : '') +
        (tfootHtml ? '<tfoot>' + tfootHtml + '</tfoot>' : '') +
        '</table></div>'
      );
    }

    function serializeList(listEl) {
      const tag = (listEl.tagName || '').toUpperCase() === 'OL' ? 'ol' : 'ul';
      const startAttr = tag === 'ol' ? getElAttr(listEl, 'start').trim() : '';
      const itemsHtml = [];

      for (const ch of toArray(listEl.children)) {
        if (shouldSkip(ch)) continue;
        if ((ch.tagName || '').toUpperCase() !== 'LI') continue;

        const nestedParts = [];
        const inlineParts = [];

        const walkLi = (node) => {
          if (!node) return;
          if (node.nodeType === 3) {
            const s = serializeInline(node);
            if (s.trim()) inlineParts.push(s);
            return;
          }
          if (node.nodeType !== 1 || shouldSkip(node)) return;
          if (slotMap.has(node)) {
            nestedParts.push(renderSlotRecord(slotMap.get(node)));
            return;
          }
          const nt = (node.tagName || '').toUpperCase();
          if (nt === 'UL' || nt === 'OL') {
            nestedParts.push(serializeList(node));
            return;
          }
          if (nt === 'TABLE') {
            nestedParts.push(serializeTable(node));
            return;
          }
          if (nt === 'DIV' || nt === 'P' || nt === 'SECTION') {
            for (const sub of toArray(node.childNodes)) walkLi(sub);
            return;
          }
          const s = serializeInline(node);
          if (s) inlineParts.push(s);
        };

        for (const sub of toArray(ch.childNodes)) walkLi(sub);
        const combined = inlineParts.join('').trim() + nestedParts.join('');
        if (combined) itemsHtml.push('<li>' + combined + '</li>');
      }

      if (itemsHtml.length === 0) return '';
      const attr = startAttr && startAttr !== '1' ? ' start="' + escapeAttr(startAttr) + '"' : '';
      return '<' + tag + attr + '>' + itemsHtml.join('') + '</' + tag + '>';
    }

    function containsBlockDescendant(el) {
      let found = false;
      walkElements(el, (node) => {
        if (node === el) return true;
        if (shouldSkip(node)) return false;
        if (slotMap.has(node)) { found = true; return false; }
        const t = (node.tagName || '').toUpperCase();
        if (BLOCK_TAGS.has(t) || t === 'IMG' || t === 'SVG' || t === 'CANVAS') {
          found = true;
          return false;
        }
        return true;
      });
      return found;
    }

    function serializeBlockChildren(parent) {
      const out = [];
      let inlineBuf = '';
      const flushInline = () => {
        const trimmed = inlineBuf.trim();
        inlineBuf = '';
        if (trimmed) out.push('<p>' + trimmed + '</p>');
      };

      for (const ch of toArray(parent.childNodes)) {
        if (ch.nodeType === 3) {
          const raw = normalizeText(ch.nodeValue || '');
          if (raw.trim()) {
            totalChars += raw.trim().length;
            inlineBuf += escapeHtml(raw);
          } else if (inlineBuf) {
            inlineBuf += ' ';
          }
          continue;
        }
        if (ch.nodeType !== 1 || shouldSkip(ch)) continue;

        if (slotMap.has(ch)) {
          flushInline();
          out.push(renderSlotRecord(slotMap.get(ch)));
          continue;
        }

        const tag = (ch.tagName || '').toUpperCase();
        if (tag === 'IFRAME') {
          flushInline();
          if (widgetMap.has(ch)) out.push(buildWidgetCardHtml(widgetMap.get(ch)));
          continue;
        }
        if (tag === 'IMG' || tag === 'CANVAS' || tag === 'SVG') {
          flushInline();
          const asset = imgMap.get(ch);
          if (asset && asset.dataUrl) {
            out.push(buildFigureHtml(asset.dataUrl, asset.caption));
          } else if (tag === 'IMG') {
            const fallbackSrc = getElAttr(ch, 'src');
            if (fallbackSrc) out.push(buildFigureHtml(fallbackSrc, getElAttr(ch, 'alt')));
          }
          continue;
        }
        if (tag === 'H1' || tag === 'H2' || tag === 'H3' || tag === 'H4' || tag === 'H5' || tag === 'H6') {
          flushInline();
          const inner = toArray(ch.childNodes).map(serializeInline).join('').trim();
          const plain = getElText(ch).replace(/\s+/g, ' ').trim();
          if (!inner || !plain) continue;
          const level = parseInt(tag[1], 10);
          let idAttr = '';
          if (level <= 3) {
            secCounter += 1;
            const sid = 'sec-' + secCounter;
            idAttr = ' id="' + sid + '"';
            toc.push({ id: sid, level, text: plain });
          }
          out.push('<h' + level + idAttr + '>' + inner + '</h' + level + '>');
          continue;
        }
        if (tag === 'P') {
          flushInline();
          // Split out any embedded block/media inside <p> cleanly
          if (containsBlockDescendant(ch)) {
            out.push(serializeBlockChildren(ch));
          } else {
            const inner = toArray(ch.childNodes).map(serializeInline).join('').trim();
            if (inner) out.push('<p>' + inner + '</p>');
          }
          continue;
        }
        if (tag === 'UL' || tag === 'OL') {
          flushInline();
          out.push(serializeList(ch));
          continue;
        }
        if (tag === 'TABLE') {
          flushInline();
          out.push(serializeTable(ch));
          continue;
        }
        if (tag === 'PRE') {
          flushInline();
          const codeText = normalizeText(ch.textContent || '');
          if (codeText.trim()) {
            out.push('<pre><code>' + escapeHtml(codeText) + '</code></pre>');
          }
          continue;
        }
        if (tag === 'BLOCKQUOTE') {
          flushInline();
          const inner = serializeBlockChildren(ch);
          if (inner.trim()) out.push('<blockquote>' + inner + '</blockquote>');
          continue;
        }
        if (tag === 'HR') {
          flushInline();
          out.push('<hr>');
          continue;
        }
        if (tag === 'FIGURE') {
          flushInline();
          // Preserve figure media & figcaption cleanly
          out.push(serializeBlockChildren(ch));
          continue;
        }
        if (tag === 'FIGCAPTION') {
          continue;
        }

        // Non-semantic wrappers (DIV, SECTION, ARTICLE, SPAN, custom elements, etc.)
        const isPureInlineTag = ['SPAN', 'A', 'STRONG', 'B', 'EM', 'I', 'U', 'S', 'DEL', 'STRIKE', 'CODE', 'SUP', 'SUB', 'MARK', 'BR'].includes(tag);
        if (isPureInlineTag && !containsBlockDescendant(ch)) {
          inlineBuf += serializeInline(ch);
        } else {
          flushInline();
          if (ch.shadowRoot) out.push(serializeBlockChildren(ch.shadowRoot));
          else out.push(serializeBlockChildren(ch));
        }
      }

      flushInline();
      return out.join('');
    }

    const bodyInnerHtml = serializeBlockChildren(contentRoot);

    let refsHtml = '';
    if (Array.isArray(referenceLinks) && referenceLinks.length > 0) {
      refsHtml =
        '<section class="gdr-refs" id="sec-references"><h2>参考来源（' + referenceLinks.length + '）</h2><ol>' +
        referenceLinks
          .map(
            (r) =>
              '<li><a href="' + escapeAttr(r.url) + '" target="_blank" rel="noopener noreferrer">' +
              escapeHtml(r.title && r.title !== r.url ? r.title : r.url) +
              '</a>' +
              (r.title && r.title !== r.url ? '<span class="gdr-ref-url">' + escapeHtml(r.url) + '</span>' : '') +
              '</li>'
          )
          .join('') +
        '</ol></section>';
      toc.push({ id: 'sec-references', level: 2, text: '参考来源 (' + referenceLinks.length + ')' });
    }

    const tocHtml = toc
      .map(
        (item) =>
          '<a class="gdr-toc-item gdr-toc-l' + item.level + '" href="#' + escapeAttr(item.id) + '">' +
          escapeHtml(item.text) + '</a>'
      )
      .join('');

    // Critical: escape "<" as "\u003c" so literal "</script>" inside widget JS never breaks HTML parsing
    const widgetsJsonSafe = JSON.stringify(widgetsPayload).replace(/</g, '\\u003c').replace(/\u2028/g, '\\u2028').replace(/\u2029/g, '\\u2029');
    const safeTitle = escapeHtml(title || 'Gemini Deep Research 报告');
    const exportedAt = new Date().toLocaleString('zh-CN', { hour12: false });
    const widgetCount = Object.keys(widgetsPayload).length;
    const estMinutes = Math.max(1, Math.round(totalChars / 420));

    const pageCss = `
:root{
  --bg:#F4F6F9;--surface:#FFFFFF;--surface-subtle:#F8FAFC;--text:#18202C;--text-strong:#0F172A;
  --muted:#5A6577;--border:#E2E8F0;--border-soft:#EDF2F7;--accent:#0F4C81;--accent-soft:#EFF6FF;
  --badge-bg:#ECFDF5;--badge-fg:#047857;--h3:#1E3A5F;--link:#1D4ED8;--table-head:#F1F5F9;
  --table-stripe:#FAFBFD;--table-hover:#F1F5F9;--code-bg:#F1F5F9;--code-fg:#0F172A;
  --shadow:0 6px 28px rgba(15,23,42,.05);--card-shadow:0 4px 18px rgba(15,23,42,.06);
  --font-sans:"PingFang SC","Hiragino Sans GB","Source Han Sans SC","Noto Sans SC","Microsoft YaHei",-apple-system,BlinkMacSystemFont,"Segoe UI",sans-serif;
  --font-mono:"JetBrains Mono","SF Mono",ui-monospace,SFMono-Regular,Menlo,Consolas,monospace;
}
[data-theme="dark"]{
  --bg:#0B1120;--surface:#111827;--surface-subtle:#1E293B;--text:#E2E8F0;--text-strong:#F8FAFC;
  --muted:#94A3B8;--border:#273549;--border-soft:#1E293B;--accent:#60A5FA;--accent-soft:rgba(96,165,250,.12);
  --badge-bg:rgba(52,211,153,.14);--badge-fg:#34D399;--h3:#93C5FD;--link:#60A5FA;--table-head:#1E293B;
  --table-stripe:rgba(30,41,59,.45);--table-hover:rgba(51,65,85,.55);--code-bg:#1E293B;--code-fg:#E2E8F0;
  --shadow:0 8px 32px rgba(0,0,0,.38);--card-shadow:0 6px 24px rgba(0,0,0,.35);
}
*{box-sizing:border-box}
html{scroll-behavior:smooth;-webkit-font-smoothing:antialiased;-moz-osx-font-smoothing:grayscale;text-rendering:optimizeLegibility}
body{margin:0;background:var(--bg);color:var(--text);font-family:var(--font-sans);font-size:15.5px;line-height:1.84;letter-spacing:.012em;font-variant-numeric:tabular-nums}
.gdr-topbar{position:sticky;top:0;z-index:60;background:color-mix(in srgb,var(--surface) 92%,transparent);backdrop-filter:blur(12px);border-bottom:1px solid var(--border);box-shadow:0 1px 12px rgba(15,23,42,.04)}
.gdr-topbar-inner{display:flex;align-items:center;justify-content:space-between;gap:14px;max-width:1440px;margin:0 auto;padding:10px 24px}
.gdr-progress{height:2.5px;width:0;background:linear-gradient(90deg,var(--accent),var(--badge-fg));transition:width .12s linear}
.gdr-brand{display:flex;align-items:center;gap:10px;font-weight:600;font-size:14px;color:var(--text-strong);overflow:hidden;white-space:nowrap;text-overflow:ellipsis}
.gdr-badge{padding:2px 9px;border-radius:999px;font-size:11px;background:var(--badge-bg);color:var(--badge-fg);font-weight:600;flex-shrink:0;letter-spacing:.02em}
.gdr-top-actions{display:flex;gap:8px;flex-shrink:0}
.gdr-btn{cursor:pointer;border:1px solid var(--border);background:var(--surface);color:var(--text);padding:5px 12px;border-radius:8px;font-size:12.5px;font-family:var(--font-sans);transition:all .15s ease}
.gdr-btn:hover{border-color:var(--accent);color:var(--accent);background:var(--accent-soft)}
.gdr-layout{display:grid;grid-template-columns:268px minmax(0,1fr);max-width:1400px;margin:0 auto;gap:28px;padding:28px 24px 72px}
.gdr-layout.no-toc{grid-template-columns:minmax(0,1fr)}
.gdr-layout.no-toc .gdr-sidebar{display:none}
.gdr-sidebar{position:sticky;top:72px;align-self:start;max-height:calc(100vh - 96px);overflow:auto;background:var(--surface);border:1px solid var(--border);border-radius:14px;padding:16px 14px;box-shadow:var(--shadow)}
.gdr-sidebar-title{font-size:11.5px;font-weight:700;color:var(--muted);letter-spacing:.08em;margin:0 0 10px 8px;text-transform:uppercase}
.gdr-toc-item{display:block;color:var(--muted);text-decoration:none;font-size:13px;line-height:1.48;padding:5px 10px;border-radius:7px;margin-bottom:2px;border-left:2px solid transparent;transition:all .15s ease}
.gdr-toc-item:hover{color:var(--accent);background:var(--accent-soft)}
.gdr-toc-item.active{background:var(--accent-soft);color:var(--accent);font-weight:600;border-left-color:var(--accent)}
.gdr-toc-l1{font-weight:600;color:var(--text)}
.gdr-toc-l2{padding-left:12px}
.gdr-toc-l3{padding-left:24px;font-size:12.2px}
.gdr-article{background:var(--surface);border:1px solid var(--border);border-radius:16px;padding:44px 56px 56px;box-shadow:var(--shadow);min-width:0}
.gdr-meta{display:flex;flex-wrap:wrap;align-items:center;gap:8px 18px;font-size:12.5px;color:var(--muted);margin-bottom:22px;padding-bottom:14px;border-bottom:1px solid var(--border)}
.gdr-meta-pill{display:inline-flex;align-items:center;gap:5px;padding:2px 9px;border-radius:6px;background:var(--surface-subtle);border:1px solid var(--border-soft);color:var(--muted);font-size:12px}
.gdr-article h1{font-size:28px;line-height:1.36;font-weight:700;margin:0 0 24px;padding-bottom:18px;color:var(--text-strong);border-bottom:2px solid var(--accent);letter-spacing:-.01em}
.gdr-article h2{font-size:20.5px;line-height:1.4;font-weight:700;margin:40px 0 16px;padding:2px 0 10px 13px;border-left:4px solid var(--accent);border-bottom:1px solid var(--border);color:var(--text-strong)}
.gdr-article h3{font-size:17px;line-height:1.45;font-weight:600;margin:26px 0 12px;color:var(--h3)}
.gdr-article h4{font-size:15.5px;line-height:1.5;font-weight:600;margin:20px 0 8px;color:var(--text-strong)}
.gdr-article p{margin:0 0 1.05em;text-align:left}
.gdr-article strong{color:var(--text-strong);font-weight:600}
.gdr-article a{color:var(--link);text-decoration:none;border-bottom:1px solid color-mix(in srgb,var(--link) 35%,transparent)}
.gdr-article a:hover{border-bottom-color:var(--link)}
.gdr-article ul,.gdr-article ol{margin:.65em 0 1.15em;padding-left:1.55em}
.gdr-article li{margin:.45em 0;line-height:1.8}
.gdr-article li>ul,.gdr-article li>ol{margin:.35em 0 .45em}
.gdr-article hr{border:0;border-top:1px solid var(--border);margin:28px 0}
.gdr-table-wrap{margin:22px 0;overflow-x:auto;border:1px solid var(--border);border-radius:10px;background:var(--surface)}
.gdr-table-wrap table{border-collapse:collapse;width:100%;font-size:13.8px;line-height:1.62;font-variant-numeric:tabular-nums}
.gdr-table-wrap th,.gdr-table-wrap td{border-bottom:1px solid var(--border-soft);border-right:1px solid var(--border-soft);padding:10px 14px;text-align:left;vertical-align:top}
.gdr-table-wrap th:last-child,.gdr-table-wrap td:last-child{border-right:0}
.gdr-table-wrap tr:last-child td{border-bottom:0}
.gdr-table-wrap thead th{background:var(--table-head);color:var(--text-strong);font-weight:600;white-space:nowrap;border-bottom:1px solid var(--border)}
.gdr-table-wrap tbody tr:nth-child(even){background:var(--table-stripe)}
.gdr-table-wrap tbody tr:hover{background:var(--table-hover)}
.gdr-article pre{background:#0F172A;color:#E2E8F0;padding:16px 18px;border-radius:10px;overflow-x:auto;font-size:13px;line-height:1.6;margin:18px 0}
.gdr-article code{font-family:var(--font-mono);font-size:.89em;background:var(--code-bg);color:var(--code-fg);padding:1.5px 5.5px;border-radius:4px}
.gdr-article pre code{background:transparent;color:inherit;padding:0;font-size:inherit}
.gdr-article blockquote{margin:20px 0;padding:12px 18px;border-left:3.5px solid var(--accent);background:var(--accent-soft);border-radius:0 10px 10px 0;color:var(--text)}
.gdr-article blockquote p:last-child{margin-bottom:0}
.gdr-figure{margin:24px 0;text-align:center}
.gdr-figure img,.gdr-zoomable{max-width:100%;height:auto;border-radius:10px;border:1px solid var(--border);cursor:zoom-in;box-shadow:0 2px 12px rgba(15,23,42,.06)}
.gdr-figure figcaption{margin-top:8px;font-size:12.8px;color:var(--muted)}
.gdr-widget-card{margin:26px 0;border:1px solid var(--border);border-radius:12px;overflow:hidden;background:var(--surface);box-shadow:var(--card-shadow)}
.gdr-widget-bar{display:flex;align-items:center;justify-content:space-between;gap:12px;padding:10px 16px;background:var(--surface-subtle);border-bottom:1px solid var(--border)}
.gdr-widget-title{display:inline-flex;align-items:center;gap:8px;font-size:13px;font-weight:600;color:var(--text-strong);min-width:0}
.gdr-widget-dot{width:8px;height:8px;border-radius:999px;background:var(--badge-fg);flex-shrink:0}
.gdr-widget-dot-warn{background:#D97706}
.gdr-widget-actions{display:flex;gap:6px;flex-shrink:0}
.gdr-wbtn{cursor:pointer;text-decoration:none;border:1px solid var(--border);background:var(--surface);color:var(--text);padding:4px 10px;border-radius:6px;font-size:11.8px;font-family:var(--font-sans);transition:all .15s ease}
.gdr-wbtn:hover{border-color:var(--accent);color:var(--accent);background:var(--accent-soft)}
.gdr-widget-frame{width:100%;border:0;display:block;background:#FFFFFF}
.gdr-widget-notice{margin:18px 0;padding:12px 16px;border:1px dashed #D97706;border-radius:10px;background:#FFFBEB;color:#92400E;font-size:13px}
.gdr-refs{margin-top:42px;padding-top:14px}
.gdr-refs ol{padding-left:22px;font-size:12.8px;line-height:1.68;color:var(--muted)}
.gdr-refs li{margin:.45em 0;word-break:break-word}
.gdr-refs a{color:var(--text);font-weight:500;border-bottom:none}
.gdr-refs a:hover{color:var(--link);text-decoration:underline}
.gdr-ref-url{display:block;font-size:11.5px;color:var(--muted);word-break:break-all;margin-top:1px}
.gdr-lightbox{position:fixed;inset:0;z-index:200;display:none;align-items:center;justify-content:center;background:rgba(15,23,42,.88);padding:24px;cursor:zoom-out}
.gdr-lightbox.open{display:flex}
.gdr-lightbox img{max-width:96vw;max-height:94vh;border-radius:8px;box-shadow:0 12px 48px rgba(0,0,0,.5)}
@media (max-width:980px){.gdr-layout{grid-template-columns:minmax(0,1fr);padding:18px 14px 48px}.gdr-sidebar{display:none}.gdr-article{padding:26px 20px}}
@media print{.gdr-topbar,.gdr-sidebar,.gdr-widget-actions{display:none!important}.gdr-layout{display:block;padding:0}.gdr-article{border:0;box-shadow:none;padding:0}}
`.trim();

    const pageRuntimeJs = `
(function(){
  var raw = document.getElementById('gdr-widgets-data');
  var widgets = {};
  try { widgets = raw ? JSON.parse(raw.textContent || '{}') : {}; } catch (e) { console.error('widgets parse error', e); }

  function syncThemeToFrames(theme) {
    document.querySelectorAll('iframe.gdr-widget-frame').forEach(function(frame){
      try { if (frame.contentWindow) frame.contentWindow.postMessage({ theme: theme }, '*'); } catch (e) {}
    });
  }

  function mountWidget(id) {
    var frame = document.querySelector('iframe[data-widget-id="' + id + '"]');
    if (frame && widgets[id]) {
      frame.addEventListener('load', function(){
        var t = document.documentElement.getAttribute('data-theme') || 'light';
        try { if (frame.contentWindow) frame.contentWindow.postMessage({ theme: t }, '*'); } catch (e) {}
      }, { once: true });
      frame.srcdoc = widgets[id];
    }
  }
  Object.keys(widgets).forEach(mountWidget);

  window.addEventListener('message', function(ev) {
    var d = ev && ev.data;
    if (!d || d.type !== 'GDR_WIDGET_RESIZE' || !d.widgetId) return;
    var h = Math.round(Number(d.height) || 0);
    if (h < 120 || h > 8000) return;
    var frame = document.querySelector('iframe[data-widget-id="' + d.widgetId + '"]');
    if (frame && frame.style.height !== h + 'px') frame.style.height = h + 'px';
  });

  document.addEventListener('click', function(ev) {
    var resetBtn = ev.target.closest('[data-reset-widget]');
    if (resetBtn) { mountWidget(resetBtn.getAttribute('data-reset-widget')); return; }
    var popBtn = ev.target.closest('[data-popout-widget]');
    if (popBtn) {
      var id = popBtn.getAttribute('data-popout-widget');
      if (widgets[id]) {
        var u = URL.createObjectURL(new Blob([widgets[id]], { type: 'text/html;charset=utf-8' }));
        window.open(u, '_blank', 'noopener');
        setTimeout(function(){ URL.revokeObjectURL(u); }, 60000);
      }
      return;
    }
    var zoomImg = ev.target.closest('img.gdr-zoomable');
    if (zoomImg) {
      var box = document.getElementById('gdr-lightbox');
      var target = document.getElementById('gdr-lightbox-img');
      if (box && target) { target.src = zoomImg.src; box.classList.add('open'); }
    }
  });

  var box = document.getElementById('gdr-lightbox');
  if (box) box.addEventListener('click', function(){ box.classList.remove('open'); });

  var tocBtn = document.getElementById('gdr-toggle-toc');
  var layout = document.getElementById('gdr-layout');
  if (tocBtn && layout) tocBtn.addEventListener('click', function(){ layout.classList.toggle('no-toc'); });

  var themeBtn = document.getElementById('gdr-toggle-theme');
  if (themeBtn) themeBtn.addEventListener('click', function(){
    var root = document.documentElement;
    var next = root.getAttribute('data-theme') === 'dark' ? 'light' : 'dark';
    root.setAttribute('data-theme', next);
    syncThemeToFrames(next);
  });

  var printBtn = document.getElementById('gdr-print');
  if (printBtn) printBtn.addEventListener('click', function(){ window.print(); });

  var progressBar = document.getElementById('gdr-progress-bar');
  if (progressBar) {
    var updateProgress = function(){
      var docEl = document.documentElement;
      var max = Math.max(1, docEl.scrollHeight - window.innerHeight);
      var pct = Math.min(100, Math.max(0, (window.scrollY / max) * 100));
      progressBar.style.width = pct.toFixed(1) + '%';
    };
    window.addEventListener('scroll', updateProgress, { passive: true });
    updateProgress();
  }

  if (typeof IntersectionObserver === 'function') {
    var tocLinks = {};
    document.querySelectorAll('.gdr-toc-item').forEach(function(a){
      var href = a.getAttribute('href') || '';
      if (href.startsWith('#')) tocLinks[href.slice(1)] = a;
    });
    var io = new IntersectionObserver(function(entries){
      entries.forEach(function(en){
        if (!en.isIntersecting) return;
        Object.keys(tocLinks).forEach(function(k){ tocLinks[k].classList.remove('active'); });
        if (tocLinks[en.target.id]) tocLinks[en.target.id].classList.add('active');
      });
    }, { rootMargin: '-12% 0px -74% 0px' });
    document.querySelectorAll('h1[id],h2[id],h3[id],section[id]').forEach(function(el){ io.observe(el); });
  }
})();
`.trim();

    return (
      '<!doctype html>\n<html lang="zh-CN" data-theme="light"><head>' +
      '<meta charset="utf-8">' +
      '<meta name="viewport" content="width=device-width,initial-scale=1">' +
      '<title>' + safeTitle + '</title>' +
      '<style>' + pageCss + '</style>' +
      '</head><body>' +
      '<header class="gdr-topbar">' +
      '<div class="gdr-topbar-inner">' +
      '<div class="gdr-brand"><span class="gdr-badge">离线深度研报</span><span>' + safeTitle + '</span></div>' +
      '<div class="gdr-top-actions">' +
      '<button type="button" class="gdr-btn" id="gdr-toggle-toc">目录</button>' +
      '<button type="button" class="gdr-btn" id="gdr-toggle-theme">深/浅主题</button>' +
      '<button type="button" class="gdr-btn" id="gdr-print">打印 / 存 PDF</button>' +
      '</div></div>' +
      '<div class="gdr-progress" id="gdr-progress-bar"></div>' +
      '</header>' +
      '<div class="gdr-layout" id="gdr-layout">' +
      '<aside class="gdr-sidebar"><div class="gdr-sidebar-title">报告目录</div>' + tocHtml + '</aside>' +
      '<main class="gdr-article">' +
      '<div class="gdr-meta">' +
      '<span class="gdr-meta-pill">导出时间：' + escapeHtml(exportedAt) + '</span>' +
      '<span class="gdr-meta-pill">约 ' + Math.max(1, totalChars) + ' 字 · 预计阅读 ' + estMinutes + ' 分钟</span>' +
      '<span class="gdr-meta-pill">交互看板：' + widgetCount + ' 个</span>' +
      '</div>' +
      bodyInnerHtml + refsHtml +
      '</main></div>' +
      '<div class="gdr-lightbox" id="gdr-lightbox"><img id="gdr-lightbox-img" src="data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII=" alt=""></div>' +
      '<script type="application/json" id="gdr-widgets-data">' + widgetsJsonSafe + '</scr' + 'ipt>' +
      '<script>' + pageRuntimeJs + '</scr' + 'ipt>' +
      '</body></html>'
    );
  }

  // ---------- Word (.docx) Builder ----------

  function computeColumnWidths(colCount) {
    if (colCount <= 0) return [];
    const base = Math.floor(PAGE_CONTENT_WIDTH_TWIP / colCount);
    const widths = new Array(colCount).fill(base);
    widths[colCount - 1] += PAGE_CONTENT_WIDTH_TWIP - base * colCount;
    return widths;
  }

  function convertDomToDocx(options) {
    const {
      docxLib,
      contentRoot,
      title,
      mediaMap,        // Map<Element, { bytes, width, height, caption? }>
      iframeWordMap,   // Map<Element, { ok, title, images, tables, textBlocks }>
      slotCapturedMap, // Optional Map<Element, { kind:'widget', widgetInfo } | { kind:'media', items:[...] }>
      referenceLinks,
      excludeNodes,
    } = options;

    const {
      Document,
      Paragraph,
      TextRun,
      HeadingLevel,
      Table,
      TableRow,
      TableCell,
      WidthType,
      BorderStyle,
      ShadingType,
      AlignmentType,
      ImageRun,
      ExternalHyperlink,
      VerticalAlign,
      TableLayoutType,
      LevelFormat,
      Header,
      Footer,
      PageNumber,
      VerticalMergeType,
    } = docxLib;

    const skipSet = new Set(excludeNodes instanceof Set ? excludeNodes : []);
    for (const dupH1 of findDuplicateTitleH1Set(contentRoot)) {
      skipSet.add(dupH1);
    }
    const widgetWordMap = iframeWordMap instanceof Map ? iframeWordMap : new Map();
    const slotMap = slotCapturedMap instanceof Map ? slotCapturedMap : new Map();

    const cellBorder = {
      top: { style: BorderStyle.SINGLE, size: 4, color: COLORS.border },
      bottom: { style: BorderStyle.SINGLE, size: 4, color: COLORS.border },
      left: { style: BorderStyle.SINGLE, size: 4, color: COLORS.border },
      right: { style: BorderStyle.SINGLE, size: 4, color: COLORS.border },
    };

    function shouldSkipElement(el) {
      if (!el || el.nodeType !== 1) return false;
      if (skipSet.has(el)) return true;
      return isButtonHiddenOrNoise(el);
    }

    function makeTextRun(text, fmt) {
      const opts = {
        text,
        font: fmt.code ? CODE_FONT : FONT_FAMILY,
        size: fmt.code ? 19 : fmt.size || 21,
        color: fmt.color || COLORS.body,
        bold: !!fmt.bold,
        italics: !!fmt.italic,
        strike: !!fmt.strike,
        superScript: !!fmt.sup,
        subScript: !!fmt.sub,
      };
      if (fmt.underline) opts.underline = {};
      if (fmt.code) opts.shading = { type: ShadingType.CLEAR, fill: COLORS.codeBg, color: 'auto' };
      return new TextRun(opts);
    }

    function buildInlineRuns(node, fmt) {
      const runs = [];
      if (!node) return runs;
      if (node.nodeType === 3) {
        const raw = normalizeText(node.nodeValue || '');
        if (!raw) return runs;
        const collapsed = fmt.preserveWhitespace ? raw : raw.replace(/\s+/g, ' ');
        if (collapsed) runs.push(makeTextRun(collapsed, fmt));
        return runs;
      }
      if (node.nodeType !== 1 || shouldSkipElement(node)) return runs;

      const tag = (node.tagName || '').toUpperCase();
      if (tag === 'BR') { runs.push(new TextRun({ break: 1 })); return runs; }
      if (tag === 'IMG' || tag === 'SVG' || tag === 'CANVAS' || tag === 'IFRAME') return runs;
      if (slotMap.has(node)) return runs;

      const nextFmt = Object.assign({}, fmt);
      if (tag === 'STRONG' || tag === 'B') nextFmt.bold = true;
      if (tag === 'EM' || tag === 'I') nextFmt.italic = true;
      if (tag === 'U') nextFmt.underline = true;
      if (tag === 'S' || tag === 'DEL' || tag === 'STRIKE') nextFmt.strike = true;
      if (tag === 'CODE' || tag === 'KBD' || tag === 'SAMP') nextFmt.code = true;
      if (tag === 'SUP') nextFmt.sup = true;
      if (tag === 'SUB') nextFmt.sub = true;

      if (tag === 'A') {
        const href = getElAttr(node, 'href').trim();
        const linkChildren = [];
        for (const ch of toArray(node.childNodes)) {
          linkChildren.push(...buildInlineRuns(ch, Object.assign({}, nextFmt, { color: COLORS.link, underline: true })));
        }
        if (/^https?:\/\//i.test(href) && linkChildren.length > 0 && ExternalHyperlink) {
          runs.push(new ExternalHyperlink({ link: href, children: linkChildren }));
          return runs;
        }
        return runs.concat(linkChildren);
      }

      for (const ch of toArray(node.childNodes)) runs.push(...buildInlineRuns(ch, nextFmt));
      return runs;
    }

    function trimEdgeWhitespaceRuns(runs) {
      if (runs.length === 0) return runs;
      const first = runs[0];
      if (first && first.rootKey === 'w:r' && typeof first.text === 'string' && !first.text.trim()) runs.shift();
      const last = runs[runs.length - 1];
      if (last && last.rootKey === 'w:r' && typeof last.text === 'string' && !last.text.trim()) runs.pop();
      return runs;
    }

    function buildAssetImageParagraphs(asset) {
      if (!asset || !asset.bytes || asset.bytes.length === 0) return [];
      const size = fitImageSize(asset.width, asset.height);
      const out = [
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { before: 160, after: asset.caption ? 60 : 160 },
          keepNext: !!asset.caption,
          children: [
            new ImageRun({
              data: asset.bytes,
              transformation: { width: size.width, height: size.height },
            }),
          ],
        }),
      ];
      if (asset.caption) {
        out.push(
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { before: 0, after: 180 },
            children: [
              new TextRun({ text: asset.caption, font: FONT_FAMILY, size: 18, italics: true, color: COLORS.muted }),
            ],
          })
        );
      }
      return out;
    }

    function makeImageParagraphs(el) {
      if (!mediaMap || !mediaMap.has(el)) return [];
      return buildAssetImageParagraphs(mediaMap.get(el));
    }

    function buildDocxTableFromGrid(gridRows) {
      if (!Array.isArray(gridRows) || gridRows.length === 0) return null;
      const rowSpanTracker = [];
      const grid = [];
      let maxCols = 0;

      for (let rIdx = 0; rIdx < gridRows.length; rIdx += 1) {
        const rawRow = gridRows[rIdx];
        const cellSpecs = rawRow.cells || [];
        const rowSlots = [];
        let colCursor = 0;
        let cellIdx = 0;

        while (cellIdx < cellSpecs.length || (rowSpanTracker[colCursor] && rowSpanTracker[colCursor].remaining > 0)) {
          if (rowSpanTracker[colCursor] && rowSpanTracker[colCursor].remaining > 0) {
            const active = rowSpanTracker[colCursor];
            rowSlots.push({ isContinuation: true, colSpan: active.colSpan, isHeader: rawRow.isHeaderRow });
            active.remaining -= 1;
            colCursor += active.colSpan;
            continue;
          }
          if (cellIdx >= cellSpecs.length) break;
          const spec = cellSpecs[cellIdx++];
          const colSpan = Math.max(1, spec.colSpan || 1);
          const rowSpan = Math.max(1, spec.rowSpan || 1);
          rowSlots.push({
            isContinuation: false,
            spec,
            colSpan,
            rowSpan,
            isHeader: rawRow.isHeaderRow || !!spec.isHeader,
          });
          if (rowSpan > 1) rowSpanTracker[colCursor] = { remaining: rowSpan - 1, colSpan };
          colCursor += colSpan;
        }
        if (colCursor > maxCols) maxCols = colCursor;
        grid.push({ isHeaderRow: !!rawRow.isHeaderRow, slots: rowSlots });
      }

      if (maxCols === 0) return null;
      const colWidths = computeColumnWidths(maxCols);

      const docxRows = grid.map((rowObj, rIdx) => {
        const cells = [];
        let colCursor = 0;
        for (const slot of rowObj.slots) {
          const span = slot.colSpan || 1;
          let widthSum = 0;
          for (let k = 0; k < span; k += 1) widthSum += colWidths[colCursor + k] || colWidths[colWidths.length - 1];
          colCursor += span;
          const fillColor = slot.isHeader ? COLORS.tableHeaderBg : (rIdx % 2 === 0 ? 'FFFFFF' : COLORS.tableStripeBg);

          if (slot.isContinuation) {
            cells.push(
              new TableCell({
                width: { size: widthSum, type: WidthType.DXA },
                columnSpan: span > 1 ? span : undefined,
                verticalMerge: VerticalMergeType ? VerticalMergeType.CONTINUE : 'continue',
                borders: cellBorder,
                shading: { type: ShadingType.CLEAR, fill: fillColor, color: 'auto' },
                children: [new Paragraph({ children: [] })],
              })
            );
            continue;
          }

          const cellChildren = [];
          if (slot.spec.el) {
            const runs = buildInlineRuns(slot.spec.el, {
              bold: slot.isHeader,
              size: 18,
              color: slot.isHeader ? COLORS.h1 : COLORS.body,
            });
            if (runs.length > 0) {
              cellChildren.push(new Paragraph({ spacing: { before: 20, after: 20, line: 264 }, children: runs }));
            }
            for (const m of collectMediaNodes(slot.spec.el)) {
              cellChildren.push(...makeImageParagraphs(m.el));
            }
          } else if (slot.spec.text) {
            cellChildren.push(
              new Paragraph({
                spacing: { before: 20, after: 20, line: 264 },
                children: [
                  makeTextRun(slot.spec.text, {
                    bold: slot.isHeader,
                    size: 18,
                    color: slot.isHeader ? COLORS.h1 : COLORS.body,
                  }),
                ],
              })
            );
          }
          if (cellChildren.length === 0) cellChildren.push(new Paragraph({ children: [] }));

          cells.push(
            new TableCell({
              width: { size: widthSum, type: WidthType.DXA },
              columnSpan: span > 1 ? span : undefined,
              verticalMerge: slot.rowSpan > 1 ? (VerticalMergeType ? VerticalMergeType.RESTART : 'restart') : undefined,
              verticalAlign: VerticalAlign.CENTER,
              margins: { top: 80, bottom: 80, left: 100, right: 100 },
              borders: cellBorder,
              shading: { type: ShadingType.CLEAR, fill: fillColor, color: 'auto' },
              children: cellChildren,
            })
          );
        }

        while (colCursor < maxCols) {
          cells.push(
            new TableCell({
              width: { size: colWidths[colCursor], type: WidthType.DXA },
              borders: cellBorder,
              children: [new Paragraph({ children: [] })],
            })
          );
          colCursor += 1;
        }
        return new TableRow({ tableHeader: rowObj.isHeaderRow, cantSplit: true, children: cells });
      });

      return new Table({
        width: { size: PAGE_CONTENT_WIDTH_TWIP, type: WidthType.DXA },
        layout: TableLayoutType.FIXED,
        columnWidths: colWidths,
        rows: docxRows,
      });
    }

    function parseTable(tableEl) {
      const gridRows = [];
      const collectRows = (container) => {
        for (const child of toArray(container.children)) {
          if (shouldSkipElement(child)) continue;
          const t = (child.tagName || '').toUpperCase();
          if (t === 'TR') {
            const inThead = (container.tagName || '').toUpperCase() === 'THEAD';
            const cells = [];
            for (const c of toArray(child.children)) {
              if (shouldSkipElement(c)) continue;
              const ct = (c.tagName || '').toUpperCase();
              if (ct !== 'TH' && ct !== 'TD') continue;
              cells.push({
                el: c,
                isHeader: inThead || ct === 'TH',
                colSpan: Math.max(1, parseInt(getElAttr(c, 'colspan') || '1', 10) || 1),
                rowSpan: Math.max(1, parseInt(getElAttr(c, 'rowspan') || '1', 10) || 1),
              });
            }
            if (cells.length > 0) {
              gridRows.push({ isHeaderRow: inThead || cells.every((c) => c.isHeader), cells });
            }
          } else if (t === 'THEAD' || t === 'TBODY' || t === 'TFOOT') {
            collectRows(child);
          }
        }
      };
      collectRows(tableEl);
      return buildDocxTableFromGrid(gridRows);
    }

    function parseIframeWordRecord(info) {
      if (!info) return [];
      const out = [];
      if (info.title) {
        out.push(
          new Paragraph({
            heading: HeadingLevel.HEADING_3,
            keepNext: true,
            spacing: { before: 200, after: 80 },
            children: [makeTextRun(cleanWidgetTitle(info.title), { bold: true, size: 23, color: COLORS.h3 })],
          })
        );
      }
      if (Array.isArray(info.images)) {
        for (const img of info.images) {
          try {
            const bytes = img.bytes instanceof Uint8Array ? img.bytes : base64ToBytes(img.base64);
            out.push(...buildAssetImageParagraphs({ bytes, width: img.width, height: img.height, caption: img.caption }));
          } catch (_) {
            // Skip invalid image payload
          }
        }
      }
      if (Array.isArray(info.tables)) {
        for (const tbl of info.tables) {
          const docxTbl = buildDocxTableFromGrid(tbl.rows);
          if (docxTbl) {
            out.push(docxTbl);
            out.push(new Paragraph({ spacing: { before: 0, after: 100 }, children: [] }));
          }
        }
      }
      if ((!info.images || info.images.length === 0) && (!info.tables || info.tables.length === 0)) {
        if (Array.isArray(info.textBlocks) && info.textBlocks.length > 0) {
          for (const line of info.textBlocks) {
            out.push(
              new Paragraph({
                indent: { left: 220 },
                spacing: { before: 20, after: 40, line: 280 },
                children: [makeTextRun(line, { size: 19, color: COLORS.body })],
              })
            );
          }
        } else {
          out.push(
            new Paragraph({
              indent: { left: 240, right: 160 },
              spacing: { before: 100, after: 120 },
              shading: { type: ShadingType.CLEAR, fill: 'FFFBEB', color: 'auto' },
              border: { left: { color: 'D97706', space: 10, style: BorderStyle.SINGLE, size: 18 } },
              children: [
                makeTextRun(
                  '交互式图表占位（' + (cleanWidgetTitle(info.title) || '嵌入式微应用') + '）：建议使用「导出交互 HTML」完整保留动态交互。',
                  { size: 19, color: '92400E' }
                ),
              ],
            })
          );
        }
      }
      return out;
    }

    function parseIframeWordContent(el) {
      if (!widgetWordMap.has(el)) return [];
      return parseIframeWordRecord(widgetWordMap.get(el));
    }

    function parseSlotWordRecord(record) {
      if (!record) return [];
      if (record.kind === 'widget' && record.widgetInfo) {
        return parseIframeWordRecord(record.widgetInfo);
      }
      if (record.kind === 'media' && Array.isArray(record.items)) {
        const out = [];
        for (const it of record.items) {
          out.push(...buildAssetImageParagraphs(it));
        }
        return out;
      }
      return [];
    }

    function parseParagraphWithEmbeddedMedia(el, extraOpts, baseFmt) {
      const blocks = [];
      let currentRuns = [];
      const flushRuns = () => {
        const cleaned = trimEdgeWhitespaceRuns(currentRuns);
        currentRuns = [];
        if (cleaned.length === 0) return;
        blocks.push(
          new Paragraph(Object.assign({ spacing: { before: 0, after: 120, line: 324 }, children: cleaned }, extraOpts || {}))
        );
      };
      const walkInline = (node, fmt) => {
        if (!node) return;
        if (node.nodeType === 3) {
          const raw = normalizeText(node.nodeValue || '');
          if (raw) {
            const collapsed = fmt.preserveWhitespace ? raw : raw.replace(/\s+/g, ' ');
            if (collapsed) currentRuns.push(makeTextRun(collapsed, fmt));
          }
          return;
        }
        if (node.nodeType !== 1 || shouldSkipElement(node)) return;
        if (slotMap.has(node)) {
          flushRuns();
          blocks.push(...parseSlotWordRecord(slotMap.get(node)));
          return;
        }
        const tag = (node.tagName || '').toUpperCase();
        if (tag === 'IMG' || tag === 'SVG' || tag === 'CANVAS') {
          if (mediaMap && mediaMap.has(node)) {
            flushRuns();
            blocks.push(...makeImageParagraphs(node));
          }
          return;
        }
        if (tag === 'IFRAME') {
          if (widgetWordMap.has(node)) {
            flushRuns();
            blocks.push(...parseIframeWordContent(node));
          }
          return;
        }
        if (tag === 'BR') { currentRuns.push(new TextRun({ break: 1 })); return; }
        if (['A', 'STRONG', 'B', 'EM', 'I', 'U', 'S', 'DEL', 'CODE', 'SUP', 'SUB'].includes(tag)) {
          currentRuns.push(...buildInlineRuns(node, fmt));
          return;
        }
        for (const ch of toArray(node.childNodes)) walkInline(ch, fmt);
      };
      for (const ch of toArray(el.childNodes)) walkInline(ch, baseFmt || {});
      flushRuns();
      return blocks;
    }

    function parseHeading(el, level) {
      const headingMap = { 1: HeadingLevel.HEADING_1, 2: HeadingLevel.HEADING_2, 3: HeadingLevel.HEADING_3, 4: HeadingLevel.HEADING_4 };
      const sizeMap = { 1: 36, 2: 28, 3: 24, 4: 22 };
      const colorMap = { 1: COLORS.h1, 2: COLORS.h2, 3: COLORS.h3, 4: COLORS.h4 };
      const spaceBefore = { 1: 280, 2: 260, 3: 200, 4: 160 };
      const runs = buildInlineRuns(el, { bold: true, size: sizeMap[level] || 22, color: colorMap[level] || COLORS.h2 });
      if (runs.length === 0) return null;
      return new Paragraph({
        heading: headingMap[level] || HeadingLevel.HEADING_3,
        keepNext: true,
        spacing: { before: spaceBefore[level] || 180, after: 100, line: 280 },
        border: level === 2 ? { bottom: { color: 'CBD5E1', space: 4, style: BorderStyle.SINGLE, size: 6 } } : undefined,
        children: runs,
      });
    }

    function parseCodeBlock(preEl) {
      const rawText = normalizeText(preEl.textContent || '');
      const lines = rawText.replace(/\n$/, '').split('\n');
      const borderDef = {
        left: { color: COLORS.codeBorder, space: 8, style: BorderStyle.SINGLE, size: 18 },
        top: { color: 'E5E7EB', space: 4, style: BorderStyle.SINGLE, size: 4 },
        right: { color: 'E5E7EB', space: 4, style: BorderStyle.SINGLE, size: 4 },
        bottom: { color: 'E5E7EB', space: 4, style: BorderStyle.SINGLE, size: 4 },
      };
      return lines.map(
        (line, idx) =>
          new Paragraph({
            spacing: { before: idx === 0 ? 120 : 0, after: idx === lines.length - 1 ? 140 : 0, line: 260 },
            indent: { left: 240, right: 120 },
            shading: { type: ShadingType.CLEAR, fill: COLORS.codeBg, color: 'auto' },
            border: borderDef,
            children: [new TextRun({ text: line || ' ', font: CODE_FONT, size: 18, color: '111827' })],
          })
      );
    }

    function parseBlockquote(el) {
      const runs = buildInlineRuns(el, { color: '334155', size: 20 });
      if (runs.length === 0) return [];
      return [
        new Paragraph({
          indent: { left: 320, right: 160 },
          spacing: { before: 100, after: 120, line: 312 },
          shading: { type: ShadingType.CLEAR, fill: COLORS.quoteBg, color: 'auto' },
          border: { left: { color: COLORS.quoteBorder, space: 10, style: BorderStyle.SINGLE, size: 18 } },
          children: runs,
        }),
      ];
    }

    function parseList(listEl, depth) {
      const isOrdered = (listEl.tagName || '').toUpperCase() === 'OL';
      const refName = isOrdered ? 'gdr-numbered' : 'gdr-bullet';
      const level = Math.min(depth, 4);
      const blocks = [];
      for (const child of toArray(listEl.children)) {
        if ((child.tagName || '').toUpperCase() !== 'LI' || shouldSkipElement(child)) continue;
        const nestedLists = [];
        const inlineWrapper = [];
        const collectLiParts = (container) => {
          for (const n of toArray(container.childNodes)) {
            if (n.nodeType === 1 && shouldSkipElement(n)) continue;
            const nt = n.nodeType === 1 ? (n.tagName || '').toUpperCase() : '';
            if (nt === 'UL' || nt === 'OL') nestedLists.push(n);
            else if (nt === 'DIV' || nt === 'P') collectLiParts(n);
            else inlineWrapper.push(n);
          }
        };
        collectLiParts(child);
        let runs = [];
        for (const n of inlineWrapper) runs.push(...buildInlineRuns(n, { size: 21 }));
        runs = trimEdgeWhitespaceRuns(runs);
        if (runs.length > 0) {
          blocks.push(
            new Paragraph({ numbering: { reference: refName, level }, spacing: { before: 20, after: 60, line: 312 }, children: runs })
          );
        }
        for (const nl of nestedLists) blocks.push(...parseList(nl, depth + 1));
      }
      return blocks;
    }

    function parseBlockElement(el) {
      if (!el || el.nodeType !== 1 || shouldSkipElement(el)) return [];
      if (slotMap.has(el)) return parseSlotWordRecord(slotMap.get(el));
      const tag = (el.tagName || '').toUpperCase();
      if (tag === 'IFRAME') return parseIframeWordContent(el);
      if (tag === 'IMG' || tag === 'SVG' || tag === 'CANVAS') return makeImageParagraphs(el);
      if (tag === 'H1') { const p = parseHeading(el, 1); return p ? [p] : []; }
      if (tag === 'H2') { const p = parseHeading(el, 2); return p ? [p] : []; }
      if (tag === 'H3') { const p = parseHeading(el, 3); return p ? [p] : []; }
      if (tag === 'H4' || tag === 'H5' || tag === 'H6') { const p = parseHeading(el, 4); return p ? [p] : []; }
      if (tag === 'P') return parseParagraphWithEmbeddedMedia(el);
      if (tag === 'PRE') return parseCodeBlock(el);
      if (tag === 'BLOCKQUOTE') return parseBlockquote(el);
      if (tag === 'UL' || tag === 'OL') return parseList(el, 0);
      if (tag === 'TABLE') {
        const t = parseTable(el);
        return t ? [t, new Paragraph({ spacing: { before: 0, after: 100 }, children: [] })] : [];
      }
      if (tag === 'HR') {
        return [
          new Paragraph({
            spacing: { before: 120, after: 120 },
            border: { bottom: { color: COLORS.border, space: 1, style: BorderStyle.SINGLE, size: 6 } },
            children: [],
          }),
        ];
      }
      if (tag === 'FIGURE') {
        const out = [];
        for (const ch of toArray(el.childNodes)) {
          if (ch.nodeType === 1 && (ch.tagName || '').toUpperCase() === 'FIGCAPTION') continue;
          out.push(...parseBlockElement(ch));
        }
        return out;
      }
      if (el.shadowRoot) return parseBlockChildren(el.shadowRoot);
      return parseBlockChildren(el);
    }

    function parseBlockChildren(parent) {
      const blocks = [];
      let inlineBuffer = [];
      const flushInlineBuffer = () => {
        if (inlineBuffer.length === 0) return;
        let runs = [];
        for (const n of inlineBuffer) runs.push(...buildInlineRuns(n, {}));
        inlineBuffer = [];
        runs = trimEdgeWhitespaceRuns(runs);
        if (runs.length > 0) {
          blocks.push(new Paragraph({ spacing: { before: 0, after: 100, line: 324 }, children: runs }));
        }
      };
      for (const ch of toArray(parent.childNodes)) {
        if (ch.nodeType === 3) {
          if (normalizeText(ch.nodeValue || '').trim()) inlineBuffer.push(ch);
          continue;
        }
        if (ch.nodeType !== 1 || shouldSkipElement(ch)) continue;
        if (slotMap.has(ch)) {
          flushInlineBuffer();
          blocks.push(...parseSlotWordRecord(slotMap.get(ch)));
          continue;
        }
        const tag = (ch.tagName || '').toUpperCase();
        const isInline = ['SPAN', 'A', 'STRONG', 'B', 'EM', 'I', 'U', 'S', 'DEL', 'CODE', 'SUP', 'SUB', 'BR', 'MARK'].includes(tag);
        if (isInline && !ch.querySelector('p, h1, h2, h3, h4, table, ul, ol, pre, blockquote, img, svg, canvas, iframe, div')) {
          inlineBuffer.push(ch);
        } else {
          flushInlineBuffer();
          blocks.push(...parseBlockElement(ch));
        }
      }
      flushInlineBuffer();
      return blocks;
    }

    const docChildren = parseBlockChildren(contentRoot);

    let hasEmittedH1 = false;
    walkElements(contentRoot, (el) => {
      if (el !== contentRoot && shouldSkipElement(el)) return false;
      if ((el.tagName || '').toUpperCase() === 'H1' && getElText(el)) {
        hasEmittedH1 = true;
        return false;
      }
      return true;
    });
    if (!hasEmittedH1 && title) {
      docChildren.unshift(
        new Paragraph({
          heading: HeadingLevel.HEADING_1,
          spacing: { before: 0, after: 200 },
          children: [new TextRun({ text: title, bold: true, size: 36, font: FONT_FAMILY, color: COLORS.h1 })],
        })
      );
    }

    if (Array.isArray(referenceLinks) && referenceLinks.length > 0) {
      docChildren.push(
        new Paragraph({
          heading: HeadingLevel.HEADING_2,
          keepNext: true,
          spacing: { before: 320, after: 120 },
          border: { bottom: { color: 'CBD5E1', space: 4, style: BorderStyle.SINGLE, size: 6 } },
          children: [new TextRun({ text: '参考来源', bold: true, size: 28, font: FONT_FAMILY, color: COLORS.h2 })],
        })
      );
      for (const ref of referenceLinks) {
        const children = [];
        if (ref.title && ref.title !== ref.url) {
          children.push(new TextRun({ text: ref.title + ' — ', font: FONT_FAMILY, size: 18, color: COLORS.body }));
        }
        if (ExternalHyperlink) {
          children.push(
            new ExternalHyperlink({
              link: ref.url,
              children: [new TextRun({ text: ref.url, font: FONT_FAMILY, size: 18, color: COLORS.link, underline: {} })],
            })
          );
        } else {
          children.push(new TextRun({ text: ref.url, font: FONT_FAMILY, size: 18, color: COLORS.link }));
        }
        docChildren.push(
          new Paragraph({ numbering: { reference: 'gdr-numbered', level: 0 }, spacing: { before: 20, after: 40, line: 264 }, children })
        );
      }
    }

    return new Document({
      title: title || 'Gemini Deep Research',
      creator: 'Gemini Deep Research Exporter v3.0',
      styles: {
        default: {
          document: {
            run: { font: FONT_FAMILY, size: 21, color: COLORS.body },
            paragraph: { spacing: { line: 324, after: 120 } },
          },
        },
      },
      numbering: {
        config: [
          {
            reference: 'gdr-bullet',
            levels: [
              { level: 0, format: LevelFormat.BULLET, text: '•', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 420, hanging: 220 } } } },
              { level: 1, format: LevelFormat.BULLET, text: '◦', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 780, hanging: 220 } } } },
              { level: 2, format: LevelFormat.BULLET, text: '▪', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 1140, hanging: 220 } } } },
              { level: 3, format: LevelFormat.BULLET, text: '–', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 1500, hanging: 220 } } } },
              { level: 4, format: LevelFormat.BULLET, text: '·', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 1860, hanging: 220 } } } },
            ],
          },
          {
            reference: 'gdr-numbered',
            levels: [
              { level: 0, format: LevelFormat.DECIMAL, text: '%1.', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 460, hanging: 260 } } } },
              { level: 1, format: LevelFormat.LOWER_LETTER, text: '%2)', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 820, hanging: 260 } } } },
              { level: 2, format: LevelFormat.LOWER_ROMAN, text: '%3.', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 1180, hanging: 260 } } } },
              { level: 3, format: LevelFormat.DECIMAL, text: '%4.', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 1540, hanging: 260 } } } },
              { level: 4, format: LevelFormat.LOWER_LETTER, text: '%5.', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 1900, hanging: 260 } } } },
            ],
          },
        ],
      },
      sections: [
        {
          properties: {
            page: {
              size: { width: 11906, height: 16838 },
              margin: { top: 1200, right: 1200, bottom: 1200, left: 1200, header: 600, footer: 600 },
            },
          },
          headers: Header
            ? {
                default: new Header({
                  children: [
                    new Paragraph({
                      alignment: AlignmentType.RIGHT,
                      children: [new TextRun({ text: title || 'Gemini Deep Research', font: FONT_FAMILY, size: 16, color: '9CA3AF' })],
                    }),
                  ],
                }),
              }
            : undefined,
          footers: Footer && PageNumber
            ? {
                default: new Footer({
                  children: [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [
                        new TextRun({ text: '第 ', font: FONT_FAMILY, size: 16, color: '9CA3AF' }),
                        new TextRun({ children: [PageNumber.CURRENT], font: FONT_FAMILY, size: 16, color: '9CA3AF' }),
                        new TextRun({ text: ' 页 / 共 ', font: FONT_FAMILY, size: 16, color: '9CA3AF' }),
                        new TextRun({ children: [PageNumber.TOTAL_PAGES], font: FONT_FAMILY, size: 16, color: '9CA3AF' }),
                        new TextRun({ text: ' 页', font: FONT_FAMILY, size: 16, color: '9CA3AF' }),
                      ],
                    }),
                  ],
                }),
              }
            : undefined,
          children: docChildren,
        },
      ],
    });
  }

  // ---------- Download & Export Orchestrators ----------

  function triggerDownload(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 5000);
  }

  async function exportCurrentReportAsHtml(triggerDocsBtn) {
    if (isExporting) { showToast('正在导出中，请稍候...', 'warn', 2000); return; }
    const docsBtn = triggerDocsBtn || findToolbarDocsButton();
    const located = findReportContainers(docsBtn);
    if (!located || !located.contentRoot) {
      showToast('未检测到 Deep Research 报告内容，请先展开右侧报告面板后再试。', 'warn', 4500);
      return;
    }

    isExporting = true;
    try {
      const { panelRoot, contentRoot, excludeNodes } = located;
      showToast('正在逐槽扫描并锁定所有虚拟化图表与交互看板...', 'info');
      const { slotCapturedMap, widgetCounterRef } = await preloadAndCaptureSlots(contentRoot, 'html', (msg) => {
        showToast(msg, 'info');
      });

      const title = detectReportTitle(panelRoot, contentRoot);

      // 1. Capture regular images/SVGs/Canvases outside already-captured slots
      const mediaNodes = collectMediaNodes(contentRoot, slotCapturedMap);
      const imageDataUrlMap = new Map();
      for (let i = 0; i < mediaNodes.length; i += 1) {
        const item = mediaNodes[i];
        showToast('正在内联主页面图片 (' + (i + 1) + '/' + mediaNodes.length + ')...', 'info');
        try {
          let asset = null;
          if (item.kind === 'img') asset = await extractImageAsset(item.el, true);
          else if (item.kind === 'svg') asset = await extractSvgAsset(item.el);
          else if (item.kind === 'canvas') asset = await extractCanvasAsset(item.el);
          if (asset && asset.bytes && asset.bytes.length > 0) {
            imageDataUrlMap.set(item.el, {
              dataUrl: 'data:' + mimeFromFormat(asset.format) + ';base64,' + bytesToBase64(asset.bytes),
              caption: findNearbyCaption(item.el),
            });
          }
        } catch (err) {
          console.warn(SCRIPT_TAG, '主页面图内联失败:', item.kind, err);
        }
      }

      // 2. Capture any standalone iframes outside virtualized slots
      const iframeHtmlMap = await captureAllIframes(
        contentRoot,
        'html',
        (idx, total, label) => {
          showToast('正在抓取交互看板 (' + idx + '/' + total + ')：' + label.slice(0, 20), 'info');
        },
        slotCapturedMap,
        widgetCounterRef
      );

      // Collect reference links BEFORE excluding -sources container
      const refLinks = collectReferenceLinks(panelRoot, contentRoot);
      showToast('正在净化排版并组装独立交互 HTML...', 'info');

      const html = buildInteractiveHtml({
        contentRoot,
        title,
        imageDataUrlMap,
        iframeHtmlMap,
        slotCapturedMap,
        referenceLinks: refLinks,
        excludeNodes,
      });

      const filename = sanitizeFilename(title) + '.html';
      triggerDownload(new Blob([html], { type: 'text/html;charset=utf-8' }), filename);

      let okCount = 0;
      let failCount = 0;
      let slotMediaCount = 0;
      for (const rec of slotCapturedMap.values()) {
        if (rec.kind === 'widget' && rec.widgetInfo) {
          if (rec.widgetInfo.ok) okCount += 1;
          else failCount += 1;
        } else if (rec.kind === 'media' && Array.isArray(rec.items)) {
          slotMediaCount += rec.items.length;
        }
      }
      for (const info of iframeHtmlMap.values()) {
        if (info.ok) okCount += 1;
        else failCount += 1;
      }
      const imgTotal = imageDataUrlMap.size + slotMediaCount;
      const failNote = failCount > 0 ? '，' + failCount + ' 个受沙箱限制保留在线嵌入' : '';
      showToast('导出成功：' + filename + '（捕获 ' + okCount + ' 个交互看板、' + imgTotal + ' 张配图' + failNote + '）', 'success', 6500);
    } catch (err) {
      console.error(SCRIPT_TAG, 'HTML 导出失败:', err);
      showToast('HTML 导出失败：' + (err && err.message ? err.message : String(err)) + '（点击关闭）', 'error', 10000);
    } finally {
      isExporting = false;
    }
  }

  async function exportCurrentReportAsWord(triggerDocsBtn) {
    if (isExporting) { showToast('正在导出中，请稍候...', 'warn', 2000); return; }
    const docsBtn = triggerDocsBtn || findToolbarDocsButton();
    const located = findReportContainers(docsBtn);
    if (!located || !located.contentRoot) {
      showToast('未检测到 Deep Research 报告内容，请先展开右侧报告面板后再试。', 'warn', 4500);
      return;
    }

    isExporting = true;
    try {
      const docxLib = getDocxLib();
      if (!docxLib) {
        showToast('docx 依赖库未加载成功，请检查网络或重新安装脚本。', 'error', 6000);
        return;
      }
      patchBrokenSetImmediate();

      const { panelRoot, contentRoot, excludeNodes } = located;
      showToast('正在逐槽扫描报告并锁定图谱与表格...', 'info');
      const { slotCapturedMap, widgetCounterRef } = await preloadAndCaptureSlots(contentRoot, 'word', (msg) => {
        showToast(msg, 'info');
      });

      const title = detectReportTitle(panelRoot, contentRoot);
      const mediaNodes = collectMediaNodes(contentRoot, slotCapturedMap);
      const mediaMap = new Map();
      let imgSuccess = 0;
      let imgFail = 0;

      for (let i = 0; i < mediaNodes.length; i += 1) {
        const item = mediaNodes[i];
        showToast('正在处理主页面图谱 (' + (i + 1) + '/' + mediaNodes.length + ')...', 'info');
        try {
          let asset = null;
          if (item.kind === 'img') asset = await extractImageAsset(item.el, false);
          else if (item.kind === 'svg') asset = await extractSvgAsset(item.el);
          else if (item.kind === 'canvas') asset = await extractCanvasAsset(item.el);
          if (asset && asset.bytes && asset.bytes.length > 0) {
            asset.caption = findNearbyCaption(item.el);
            mediaMap.set(item.el, asset);
            imgSuccess += 1;
          } else {
            imgFail += 1;
          }
        } catch (err) {
          imgFail += 1;
          console.warn(SCRIPT_TAG, '图片转换失败:', item.kind, err);
        }
      }

      const iframeWordMap = await captureAllIframes(
        contentRoot,
        'word',
        (idx, total, label) => {
          showToast('正在提取沙箱图表/表格 (' + idx + '/' + total + ')：' + label.slice(0, 20), 'info');
        },
        slotCapturedMap,
        widgetCounterRef
      );

      let widgetImgCount = 0;
      let widgetTblCount = 0;
      for (const rec of slotCapturedMap.values()) {
        if (rec.kind === 'widget' && rec.widgetInfo) {
          widgetImgCount += (rec.widgetInfo.images || []).length;
          widgetTblCount += (rec.widgetInfo.tables || []).length;
        } else if (rec.kind === 'media' && Array.isArray(rec.items)) {
          imgSuccess += rec.items.length;
        }
      }
      for (const info of iframeWordMap.values()) {
        widgetImgCount += (info.images || []).length;
        widgetTblCount += (info.tables || []).length;
      }

      const refLinks = collectReferenceLinks(panelRoot, contentRoot);
      showToast('正在排版并打包 Word 文档...', 'info');
      console.info(SCRIPT_TAG, 'Word build starting:', { title, mainImages: imgSuccess, widgetImages: widgetImgCount, widgetTables: widgetTblCount });

      patchBrokenSetImmediate();
      const doc = convertDomToDocx({
        docxLib,
        contentRoot,
        title,
        mediaMap,
        iframeWordMap,
        slotCapturedMap,
        referenceLinks: refLinks,
        excludeNodes,
      });

      let packTimer = null;
      const blob = await Promise.race([
        docxLib.Packer.toBlob(doc),
        new Promise((_, reject) => {
          packTimer = setTimeout(() => reject(new Error('Packer.toBlob 打包超时（30s），请刷新页面重试')), 30000);
        }),
      ]);
      if (packTimer) clearTimeout(packTimer);

      const filename = sanitizeFilename(title) + '.docx';
      console.info(SCRIPT_TAG, 'Word blob ready:', filename, blob.size);
      triggerDownload(blob, filename);

      const failNote = imgFail > 0 ? '，' + imgFail + ' 张失败' : '';
      showToast(
        '导出成功：' + filename + '（共 ' + (imgSuccess + widgetImgCount) + ' 张图、' + widgetTblCount + ' 张看板表' + failNote + '）',
        'success',
        6500
      );
    } catch (err) {
      console.error(SCRIPT_TAG, 'Word 导出失败:', err);
      showToast('Word 导出失败：' + (err && err.message ? err.message : String(err)) + '（点击关闭）', 'error', 10000);
    } finally {
      isExporting = false;
    }
  }

  // ---------- UI Injection (Zero HTML Sink Assignments) ----------

  function createIconSvg(kind) {
    const NS = 'http://www.w3.org/2000/svg';
    const svg = document.createElementNS(NS, 'svg');
    svg.setAttribute('width', '14');
    svg.setAttribute('height', '14');
    svg.setAttribute('viewBox', '0 0 24 24');
    svg.setAttribute('fill', 'none');
    svg.setAttribute('stroke', 'currentColor');
    svg.setAttribute('stroke-width', '2');
    svg.setAttribute('stroke-linecap', 'round');
    svg.setAttribute('stroke-linejoin', 'round');
    if (kind === 'html') {
      const p1 = document.createElementNS(NS, 'polyline'); p1.setAttribute('points', '16 18 22 12 16 6');
      const p2 = document.createElementNS(NS, 'polyline'); p2.setAttribute('points', '8 6 2 12 8 18');
      svg.appendChild(p1); svg.appendChild(p2);
    } else {
      const p1 = document.createElementNS(NS, 'path'); p1.setAttribute('d', 'M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z');
      const p2 = document.createElementNS(NS, 'polyline'); p2.setAttribute('points', '14 2 14 8 20 8');
      const p3 = document.createElementNS(NS, 'line'); p3.setAttribute('x1', '12'); p3.setAttribute('y1', '18'); p3.setAttribute('x2', '12'); p3.setAttribute('y2', '12');
      const p4 = document.createElementNS(NS, 'polyline'); p4.setAttribute('points', '9 15 12 18 15 15');
      svg.appendChild(p1); svg.appendChild(p2); svg.appendChild(p3); svg.appendChild(p4);
    }
    return svg;
  }

  function createActionButton(kind, targetDocsBtn, floating) {
    const isHtml = kind === 'html';
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.setAttribute(TOOLBAR_BTN_ATTR, '1');
    btn.setAttribute('data-gdr-kind', kind);
    btn.title = isHtml
      ? '本地导出出版级离线可交互单文件 HTML（完整保留 iframe 看板交互）'
      : '本地导出图文 Word (.docx)（按需加载引擎，含沙箱图表与表格）';
    btn.style.display = 'inline-flex';
    btn.style.alignItems = 'center';
    btn.style.gap = '5px';
    btn.style.cursor = 'pointer';
    btn.style.fontFamily = '"PingFang SC", "Hiragino Sans GB", "Microsoft YaHei", -apple-system, BlinkMacSystemFont, sans-serif';
    btn.style.fontSize = '12.5px';
    btn.style.fontWeight = '500';
    btn.style.whiteSpace = 'nowrap';
    btn.style.borderRadius = '999px';
    btn.style.transition = 'background-color 0.15s ease';

    if (floating) {
      btn.style.padding = '8px 14px';
      btn.style.border = '1px solid ' + (isHtml ? '#047857' : '#0F4C81');
      btn.style.backgroundColor = isHtml ? '#047857' : '#0F4C81';
      btn.style.color = '#FFFFFF';
      btn.style.boxShadow = '0 4px 14px rgba(15, 23, 42, 0.25)';
    } else {
      const baseBg = isHtml ? '#ECFDF5' : '#EFF6FF';
      const hoverBg = isHtml ? '#D1FAE5' : '#DBEAFE';
      btn.style.padding = '6px 11px';
      btn.style.marginLeft = '5px';
      btn.style.border = '1px solid ' + (isHtml ? '#A7F3D0' : '#BFDBFE');
      btn.style.backgroundColor = baseBg;
      btn.style.color = isHtml ? '#047857' : '#0F4C81';
      btn.addEventListener('mouseenter', () => { btn.style.backgroundColor = hoverBg; });
      btn.addEventListener('mouseleave', () => { btn.style.backgroundColor = baseBg; });
    }

    const label = document.createElement('span');
    label.textContent = isHtml ? '导出交互 HTML' : '导出 Word';
    btn.appendChild(createIconSvg(kind));
    btn.appendChild(label);
    btn.addEventListener('click', (e) => {
      e.preventDefault();
      e.stopPropagation();
      const refBtn = targetDocsBtn || findToolbarDocsButton();
      if (isHtml) exportCurrentReportAsHtml(refBtn);
      else exportCurrentReportAsWord(refBtn);
    });
    return btn;
  }

  function syncInjectedButtons() {
    if (typeof document === 'undefined' || !document.body) return;
    const docsBtn = findToolbarDocsButton();
    const existingToolbarBtns = toArray(document.querySelectorAll('button[' + TOOLBAR_BTN_ATTR + '="1"]'));
    const existingFloatWrap = document.getElementById(FLOAT_WRAP_ID);

    if (docsBtn && docsBtn.parentElement) {
      const parent = docsBtn.parentElement;
      const mountedInToolbar =
        parent.querySelector('button[data-gdr-kind="html"]') &&
        parent.querySelector('button[data-gdr-kind="word"]');
      if (!mountedInToolbar) {
        for (const b of existingToolbarBtns) b.remove();
        const wordBtn = createActionButton('word', docsBtn, false);
        const htmlBtn = createActionButton('html', docsBtn, false);
        parent.insertBefore(wordBtn, docsBtn.nextSibling);
        parent.insertBefore(htmlBtn, docsBtn.nextSibling);
      }
      if (existingFloatWrap) existingFloatWrap.remove();
      return;
    }

    const located = findReportContainers(null);
    const hasLongPanel = located && located.contentRoot && getElText(located.contentRoot).length > 1500;
    const hasInline = document.querySelector('button[' + TOOLBAR_BTN_ATTR + '="1"]');
    if (hasLongPanel && (!hasInline || existingFloatWrap)) {
      if (!existingFloatWrap) {
        const wrap = document.createElement('div');
        wrap.id = FLOAT_WRAP_ID;
        wrap.style.position = 'fixed';
        wrap.style.right = '24px';
        wrap.style.bottom = '76px';
        wrap.style.zIndex = '2147483640';
        wrap.style.display = 'flex';
        wrap.style.gap = '8px';
        wrap.appendChild(createActionButton('html', null, true));
        wrap.appendChild(createActionButton('word', null, true));
        document.body.appendChild(wrap);
      }
    } else if (!hasLongPanel && existingFloatWrap) {
      existingFloatWrap.remove();
    }
  }

  function bootstrapTopGemini() {
    installTopCaptureListener();

    const mountUi = () => {
      if (typeof GM_registerMenuCommand === 'function') {
        GM_registerMenuCommand('🌐 导出当前 Deep Research 为交互 HTML', () => exportCurrentReportAsHtml(null));
        GM_registerMenuCommand('📄 导出当前 Deep Research 为 Word (.docx)', () => exportCurrentReportAsWord(null));
      }

      let timer = null;
      const scheduleSync = () => {
        if (timer) clearTimeout(timer);
        timer = setTimeout(syncInjectedButtons, 400);
      };
      syncInjectedButtons();
      if (typeof MutationObserver === 'function' && document.body) {
        new MutationObserver(scheduleSync).observe(document.body, { childList: true, subtree: true });
      }
    };

    if (document.readyState === 'loading') {
      document.addEventListener('DOMContentLoaded', mountUi, { once: true });
    } else {
      mountUi();
    }
  }

  // Expose pure helpers for Node automated verification
  if (typeof globalThis !== 'undefined' && globalThis.__GDR_EXPORT_TEST__) {
    globalThis.__GDR_EXPORT_API__ = {
      buildInteractiveHtml,
      convertDomToDocx,
      detectImageFormat,
      readPngOrJpegSize,
      fitImageSize,
      sanitizeFilename,
      computeColumnWidths,
      extractStructuredTableData,
      cleanWidgetTitle,
      inlineWidgetHtmlAssets,
      extractWordAssetsFromRawHtml,
      parseHtmlTableString,
      createChildBridgeHandler,
      installChildTripleInsurance,
      stripRemoteGoogleFontFaces,
      injectWidgetChineseFontFallback,
      getDocxLib,
      isNonReportBlock,
      isIconLigatureOrUiGlyph,
      isDecorativeListMarker,
      findDuplicateTitleH1Set,
      findVirtualizedSlots,
      collectReferenceLinks,
      buildWidgetResizeReporterCode,
    };
    return;
  }

  if (isTopGeminiWindow()) {
    bootstrapTopGemini();
  } else {
    installChildFrameBridge();
  }
})();
