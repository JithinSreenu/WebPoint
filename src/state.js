// WebPoint — Core Data Model, Layouts, History & Storage
(function (global) {
  'use strict';

  const WP = (global.WP = global.WP || {});

  WP.VERSION = '1.2.0';

  WP.uid = function (prefix = 'id') {
    return prefix + '_' + Math.random().toString(36).slice(2, 9) + Date.now().toString(36).slice(-4);
  };

  WP.deepClone = function (obj) {
    return JSON.parse(JSON.stringify(obj));
  };

  WP.SLIDE_SIZES = {
    '16:9': { label: 'Widescreen (16:9)', width: 1280, height: 720 },
    '4:3':  { label: 'Standard (4:3)', width: 960, height: 720 },
    '16:10': { label: 'Widescreen (16:10)', width: 1280, height: 800 },
    'A4':   { label: 'A4 Landscape', width: 1123, height: 794 },
    '9:16': { label: 'Portrait / Story (9:16)', width: 720, height: 1280 }
  };

  WP.LAYOUTS = [
    { id: 'title', name: 'Title Slide' },
    { id: 'titleContent', name: 'Title and Content' },
    { id: 'section', name: 'Section Header' },
    { id: 'twoContent', name: 'Two Content' },
    { id: 'comparison', name: 'Comparison' },
    { id: 'titleOnly', name: 'Title Only' },
    { id: 'blank', name: 'Blank' },
    { id: 'contentCaption', name: 'Content with Caption' },
    { id: 'pictureCaption', name: 'Picture with Caption' }
  ];

  WP.defaultElement = function (overrides = {}) {
    return Object.assign({
      id: WP.uid('el'),
      type: 'text',
      name: 'Object',
      x: 100,
      y: 100,
      w: 360,
      h: 140,
      rotation: 0,
      flipH: false,
      flipV: false,
      opacity: 1,
      visible: true,
      locked: false,
      groupId: null,
      altText: '',
      hyperlink: null,
      imageMask: 'none', // none | circle | roundRect | diamond | hexagon | star5 | triangle
      crop: { top: 0, right: 0, bottom: 0, left: 0 },
      shadow: { enabled: false, x: 4, y: 6, blur: 12, color: 'rgba(0,0,0,0.28)' },
      glow: { enabled: false, size: 12, color: '#FFD166' },
      blur: 0,
      // Text defaults
      html: '<p>Click to edit text</p>',
      fontFamily: 'Segoe UI, Arial, sans-serif',
      fontSize: 22,
      color: '#1F1F1F',
      align: 'left',
      valign: 'top',
      lineHeight: 1.3,
      letterSpacing: 0,
      columns: 1,
      padding: 10,
      // Box fill / border
      fillType: 'none', // none | solid | gradient
      fillColor: '#4472C4',
      fillGradEnd: '#2F5597',
      fillGradAngle: 135,
      strokeColor: 'transparent',
      strokeWidth: 0,
      strokeDash: 'solid', // solid | dashed | dotted
      borderRadius: 0
    }, overrides);
  };

  WP.buildLayoutElements = function (layoutId, slideW, slideH, theme) {
    const t = theme || WP.THEMES[0];
    const m = Math.round(slideW * 0.06);
    const cw = slideW - m * 2;
    const ch = slideH - m * 2;
    const titleFont = t.titleFont || 'Segoe UI, Arial, sans-serif';
    const bodyFont = t.bodyFont || 'Segoe UI, Arial, sans-serif';
    const titleColor = t.titleColor || '#1F1F1F';
    const bodyColor = t.bodyColor || '#333333';

    const makeTitle = (x, y, w, h, text, size = 44, align = 'left', valign = 'middle') => WP.defaultElement({
      type: 'text', name: 'Title', x, y, w, h,
      html: `<p><b>${text}</b></p>`,
      fontFamily: titleFont, fontSize: size, color: titleColor, align, valign
    });
    const makeSub = (x, y, w, h, text, size = 24, align = 'left', valign = 'top') => WP.defaultElement({
      type: 'text', name: 'Subtitle', x, y, w, h,
      html: `<p>${text}</p>`,
      fontFamily: bodyFont, fontSize: size, color: t.mutedColor || bodyColor, align, valign
    });
    const makeBody = (x, y, w, h, name = 'Content', text = '<ul><li>Click to add text</li><li>Second bullet point</li><li>Third bullet point</li></ul>') => WP.defaultElement({
      type: 'text', name, x, y, w, h,
      html: text,
      fontFamily: bodyFont, fontSize: 22, color: bodyColor, align: 'left', valign: 'top'
    });

    switch (layoutId) {
      case 'title':
        return [
          makeTitle(m, Math.round(slideH * 0.30), cw, Math.round(slideH * 0.22), 'Presentation Title', 54, 'center', 'bottom'),
          makeSub(m + 60, Math.round(slideH * 0.55), cw - 120, Math.round(slideH * 0.16), 'Click to add subtitle • WebPoint Studio', 26, 'center', 'top')
        ];
      case 'section':
        return [
          WP.defaultElement({
            type: 'shape', shapeType: 'rect', name: 'Section Accent',
            x: m, y: Math.round(slideH * 0.43), w: 90, h: 8,
            fillType: 'solid', fillColor: t.accent, strokeWidth: 0, html: ''
          }),
          makeTitle(m, Math.round(slideH * 0.46), cw, Math.round(slideH * 0.18), 'Section Header', 48, 'left', 'middle'),
          makeSub(m, Math.round(slideH * 0.65), cw, Math.round(slideH * 0.12), 'Section overview or key takeaway', 22, 'left', 'top')
        ];
      case 'twoContent':
        return [
          makeTitle(m, m, cw, 82, 'Two Content Layout', 38, 'left', 'middle'),
          makeBody(m, m + 98, Math.round(cw * 0.48), ch - 106, 'Left Content'),
          makeBody(m + Math.round(cw * 0.52), m + 98, Math.round(cw * 0.48), ch - 106, 'Right Content')
        ];
      case 'comparison':
        return [
          makeTitle(m, m, cw, 80, 'Comparison', 38, 'left', 'middle'),
          makeSub(m, m + 92, Math.round(cw * 0.48), 44, '<b>Option A</b>', 24, 'center', 'middle'),
          makeSub(m + Math.round(cw * 0.52), m + 92, Math.round(cw * 0.48), 44, '<b>Option B</b>', 24, 'center', 'middle'),
          makeBody(m, m + 142, Math.round(cw * 0.48), ch - 150, 'Left Comparison'),
          makeBody(m + Math.round(cw * 0.52), m + 142, Math.round(cw * 0.48), ch - 150, 'Right Comparison')
        ];
      case 'titleOnly':
        return [
          makeTitle(m, m, cw, 86, 'Title Only Slide', 38, 'left', 'middle')
        ];
      case 'blank':
        return [];
      case 'contentCaption':
        return [
          makeTitle(m, m, Math.round(cw * 0.34), 90, 'Topic Title', 34, 'left', 'top'),
          makeBody(m, m + 100, Math.round(cw * 0.34), ch - 110, 'Caption', '<p>Add supporting narrative or caption details here.</p>'),
          makeBody(m + Math.round(cw * 0.38), m, Math.round(cw * 0.62), ch, 'Main Content')
        ];
      case 'pictureCaption':
        return [
          WP.defaultElement({
            type: 'shape', shapeType: 'roundRect', name: 'Media Frame',
            x: m, y: m, w: Math.round(cw * 0.58), h: ch - 120,
            fillType: 'solid', fillColor: t.surfaceColor || '#EAEAEA',
            strokeColor: t.accent, strokeWidth: 2, strokeDash: 'dashed',
            html: '<p style="text-align:center">Insert Image or Chart Here</p>',
            valign: 'middle', align: 'center', color: t.mutedColor || '#666'
          }),
          makeTitle(m, m + ch - 105, cw, 48, 'Picture Title', 28, 'left', 'middle'),
          makeSub(m, m + ch - 55, cw, 50, 'Describe the visual highlight or key metric.', 18, 'left', 'top')
        ];
      case 'titleContent':
      default:
        return [
          makeTitle(m, m, cw, 86, 'Slide Title', 38, 'left', 'middle'),
          makeBody(m, m + 100, cw, ch - 108, 'Body Content')
        ];
    }
  };

  WP.createSlide = function (layoutId = 'titleContent', deck) {
    const d = deck || WP.state.deck;
    const theme = WP.getThemeById(d.master.themeId, d.master.variantIdx);
    return {
      id: WP.uid('slide'),
      section: '',
      layout: layoutId,
      hidden: false,
      notes: '',
      background: {
        type: 'theme', // theme | solid | gradient | pattern | image
        color: theme.bg,
        gradStart: theme.bg,
        gradEnd: theme.bgEnd || theme.bg,
        gradAngle: 135,
        pattern: 'dots',
        image: ''
      },
      transition: {
        type: 'none', // none | morph | fade | push | wipe | split | reveal | cut | cover | uncover | dissolve | cube | flip | zoom | blinds | checkerboard | curtains
        direction: 'left',
        duration: 0.6,
        advanceOnClick: true,
        advanceAfterSec: 0
      },
      animations: [],
      comments: [],
      elements: WP.buildLayoutElements(layoutId, d.master.width, d.master.height, theme)
    };
  };

  WP.createEmptyDeck = function (title = 'Presentation1') {
    const theme = WP.THEMES[0];
    const deck = {
      version: 2,
      title,
      author: 'WebPoint User',
      createdAt: new Date().toISOString(),
      updatedAt: new Date().toISOString(),
      master: {
        themeId: theme.id,
        variantIdx: 0,
        slideSize: '16:9',
        width: 1280,
        height: 720,
        titleFont: theme.titleFont,
        bodyFont: theme.bodyFont,
        footerText: '',
        showSlideNumber: false,
        showDate: false,
        logoElements: [],
        backgroundOverride: null
      },
      showSettings: {
        loop: false,
        useTimings: true,
        showMediaControls: true
      },
      slides: []
    };
    const s1 = WP.createSlide('title', deck);
    s1.elements[0].html = '<p><b>Welcome to WebPoint</b></p>';
    s1.elements[1].html = '<p>Offline PowerPoint-Class Presentation Studio • Press F5 to Present</p>';
    deck.slides.push(s1);
    return deck;
  };

  // Global Application State
  WP.state = {
    deck: null,
    activeSlideIndex: 0,
    selectedIds: [],
    editingId: null,
    clipboard: [],
    formatPainter: null,
    animPainter: null,
    activeTab: 'home',
    ribbonCollapsed: false,
    viewMode: 'normal', // normal | outline | sorter | notes | master
    rightPane: null, // null | 'format' | 'animation' | 'selection' | 'comments' | 'find' | 'a11y' | 'background' | 'chart' | 'smartart' | 'table'
    showNotes: true,
    showRuler: true,
    showGrid: false,
    snapToGrid: true,
    smartGuides: true,
    zoom: 'fit', // 'fit' or number (0.25..4)
    drawTool: 'select', // select | pen | highlighter | laser | eraser
    drawColor: '#E81123',
    drawWidth: 4,
    darkMode: false,
    cropMode: false,
    nativeFilePath: null,
    fileHandle: null,
    history: [],
    historyIndex: -1,
    dirty: false,
    unsavedToFile: false
  };

  WP.setUnsaved = function (flag) {
    WP.state.unsavedToFile = !!flag;
    WP.state.dirty = !!flag;
    const el = document.getElementById('save-status');
    if (el) {
      el.textContent = flag ? '● Unsaved changes' : 'Saved';
      el.style.color = flag ? '#FFD166' : '';
      el.style.fontWeight = flag ? '600' : '';
    }
    try {
      if (window.chrome && window.chrome.webview && window.chrome.webview.postMessage) {
        window.chrome.webview.postMessage(JSON.stringify({
          type: 'unsaved',
          value: !!flag,
          title: (WP.state.deck && WP.state.deck.title) || 'Presentation1'
        }));
      }
    } catch { /* ignore */ }
  };

  WP.getActiveSlide = function () {
    const d = WP.state.deck;
    if (!d || !d.slides.length) return null;
    const idx = Math.max(0, Math.min(WP.state.activeSlideIndex, d.slides.length - 1));
    WP.state.activeSlideIndex = idx;
    return d.slides[idx];
  };

  WP.getSelectedElements = function () {
    const slide = WP.getActiveSlide();
    if (!slide) return [];
    return slide.elements.filter(el => WP.state.selectedIds.includes(el.id));
  };

  WP.pushHistory = function (label = 'Edit') {
    if (!WP.state.deck) return;
    const snap = JSON.stringify({
      deck: WP.state.deck,
      activeSlideIndex: WP.state.activeSlideIndex
    });
    const hist = WP.state.history;
    if (WP.state.historyIndex >= 0 && hist[WP.state.historyIndex] && hist[WP.state.historyIndex].snap === snap) {
      return;
    }
    WP.state.history = hist.slice(0, WP.state.historyIndex + 1);
    WP.state.history.push({ label, snap });
    if (WP.state.history.length > 60) {
      WP.state.history.shift();
    }
    WP.state.historyIndex = WP.state.history.length - 1;
    WP.state.deck.updatedAt = new Date().toISOString();
    WP.saveAutosave();
    if (WP.state.historyIndex > 0) WP.setUnsaved(true);
  };

  WP.undo = function () {
    if (WP.state.historyIndex <= 0) return false;
    WP.state.historyIndex--;
    const entry = WP.state.history[WP.state.historyIndex];
    const parsed = JSON.parse(entry.snap);
    WP.state.deck = parsed.deck;
    WP.state.activeSlideIndex = Math.min(parsed.activeSlideIndex, WP.state.deck.slides.length - 1);
    WP.state.selectedIds = [];
    WP.state.editingId = null;
    WP.saveAutosave();
    return true;
  };

  WP.redo = function () {
    if (WP.state.historyIndex >= WP.state.history.length - 1) return false;
    WP.state.historyIndex++;
    const entry = WP.state.history[WP.state.historyIndex];
    const parsed = JSON.parse(entry.snap);
    WP.state.deck = parsed.deck;
    WP.state.activeSlideIndex = Math.min(parsed.activeSlideIndex, WP.state.deck.slides.length - 1);
    WP.state.selectedIds = [];
    WP.state.editingId = null;
    WP.saveAutosave();
    return true;
  };

  const STORAGE_KEY = 'webpoint_autosave_v2';
  const RECENTS_KEY = 'webpoint_recents_v2';
  const DARK_KEY = 'webpoint_dark_mode_v1';

  WP.loadDarkPref = function () {
    try {
      const v = localStorage.getItem(DARK_KEY);
      if (v === '1') return true;
      if (v === '0') return false;
      return window.matchMedia && window.matchMedia('(prefers-color-scheme: dark)').matches;
    } catch { return false; }
  };

  WP.saveDarkPref = function (isDark) {
    try { localStorage.setItem(DARK_KEY, isDark ? '1' : '0'); } catch {}
  };

  WP.saveAutosave = function () {
    try {
      if (!WP.state.deck) return;
      localStorage.setItem(STORAGE_KEY, JSON.stringify(WP.state.deck));
      const el = document.getElementById('save-status');
      if (el && !WP.state.unsavedToFile) el.textContent = 'Saved offline';
    } catch (e) {
      console.warn('Autosave quota exceeded', e);
    }
  };

  WP.loadAutosave = function () {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (raw) return JSON.parse(raw);
    } catch (e) { /* ignore */ }
    return null;
  };

  WP.saveToRecents = function (deck) {
    try {
      const list = WP.getRecents().filter(r => r.title !== deck.title);
      list.unshift({
        id: WP.uid('rec'),
        title: deck.title,
        slidesCount: deck.slides.length,
        updatedAt: new Date().toISOString(),
        deck: deck
      });
      localStorage.setItem(RECENTS_KEY, JSON.stringify(list.slice(0, 6)));
    } catch (e) { /* ignore */ }
  };

  WP.getRecents = function () {
    try {
      return JSON.parse(localStorage.getItem(RECENTS_KEY) || '[]');
    } catch (e) {
      return [];
    }
  };

  WP.toast = function (msg) {
    const container = document.getElementById('toast-container');
    if (!container) return;
    const div = document.createElement('div');
    div.className = 'toast-msg';
    div.textContent = msg;
    container.appendChild(div);
    setTimeout(() => div.remove(), 2600);
  };

  // --- Offline IndexedDB Key-Value Store (with localStorage fallback) ---
  WP.db = {
    _open() {
      return new Promise((resolve, reject) => {
        if (typeof indexedDB === 'undefined') return reject(new Error('No IDB'));
        const req = indexedDB.open('WebPointOfflineDB', 1);
        req.onupgradeneeded = () => {
          if (!req.result.objectStoreNames.contains('kv')) req.result.createObjectStore('kv');
        };
        req.onsuccess = () => resolve(req.result);
        req.onerror = () => reject(req.error);
      });
    },
    async get(key, fallback = null) {
      try {
        const db = await this._open();
        return await new Promise((res, rej) => {
          const tx = db.transaction('kv', 'readonly');
          const r = tx.objectStore('kv').get(key);
          r.onsuccess = () => res(r.result !== undefined ? r.result : fallback);
          r.onerror = () => rej(r.error);
        });
      } catch {
        try { const v = localStorage.getItem('wp_idb_' + key); return v ? JSON.parse(v) : fallback; } catch { return fallback; }
      }
    },
    async set(key, val) {
      try {
        const db = await this._open();
        return await new Promise((res, rej) => {
          const tx = db.transaction('kv', 'readwrite');
          tx.objectStore('kv').put(val, key);
          tx.oncomplete = () => res(true);
          tx.onerror = () => rej(tx.error);
        });
      } catch {
        try { localStorage.setItem('wp_idb_' + key, JSON.stringify(val)); } catch {}
      }
    }
  };

  WP.getCustomTemplates = async function () {
    return (await WP.db.get('custom_templates', [])) || [];
  };
  WP.saveCustomTemplate = async function (tpl) {
    const list = await WP.getCustomTemplates();
    const idx = list.findIndex(t => t.id === tpl.id);
    if (idx >= 0) list[idx] = tpl;
    else list.unshift(tpl);
    await WP.db.set('custom_templates', list);
    return list;
  };
  WP.deleteCustomTemplate = async function (id) {
    const list = (await WP.getCustomTemplates()).filter(t => t.id !== id);
    await WP.db.set('custom_templates', list);
    return list;
  };

  WP.getSnapshots = async function () {
    return (await WP.db.get('snapshots', [])) || [];
  };
  WP.saveSnapshot = async function (name) {
    const list = await WP.getSnapshots();
    list.unshift({
      id: WP.uid('snap'),
      name: name || ('Checkpoint ' + new Date().toLocaleTimeString()),
      title: WP.state.deck.title,
      slidesCount: WP.state.deck.slides.length,
      createdAt: new Date().toISOString(),
      deck: WP.deepClone(WP.state.deck)
    });
    await WP.db.set('snapshots', list.slice(0, 20));
    return list;
  };

  WP.getBrandKit = function () {
    try {
      return JSON.parse(localStorage.getItem('wp_brand_kit_v1') || 'null') || {
        name: 'Default Brand',
        primary: '#C43E1C',
        secondary: '#1F3864',
        accent: '#0078D4',
        surface: '#F4F6F9',
        fontTitle: 'Segoe UI, Arial, sans-serif',
        fontBody: 'Segoe UI, Arial, sans-serif'
      };
    } catch { return { name: 'Default Brand', primary: '#C43E1C', secondary: '#1F3864', accent: '#0078D4', surface: '#F4F6F9', fontTitle: 'Segoe UI, Arial, sans-serif', fontBody: 'Segoe UI, Arial, sans-serif' }; }
  };
  WP.saveBrandKit = function (kit) {
    try { localStorage.setItem('wp_brand_kit_v1', JSON.stringify(kit)); } catch {}
  };
})(window);
