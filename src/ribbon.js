// WebPoint — Full PowerPoint Ribbon, Backstage, Galleries, Task Panes & Editing Commands
(function (global) {
  'use strict';
  const WP = (global.WP = global.WP || {});

  function esc(s) {
    return String(s ?? '').replace(/[&<>"]/g, m => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[m]));
  }

  WP.TRANSITIONS = [
    { id: 'none', name: 'None', ico: '⊘' },
    { id: 'morph', name: 'Morph', ico: '🪄' },
    { id: 'fade', name: 'Fade', ico: '🌫' },
    { id: 'push', name: 'Push', ico: '➡' },
    { id: 'wipe', name: 'Wipe', ico: '🧹' },
    { id: 'split', name: 'Split', ico: '◫' },
    { id: 'reveal', name: 'Reveal', ico: '🎭' },
    { id: 'cut', name: 'Cut', ico: '✂' },
    { id: 'cover', name: 'Cover', ico: '📄' },
    { id: 'uncover', name: 'Uncover', ico: '📑' },
    { id: 'dissolve', name: 'Dissolve', ico: '✨' },
    { id: 'cube', name: 'Cube 3D', ico: '🧊' },
    { id: 'flip', name: 'Flip 3D', ico: '🔄' },
    { id: 'zoom', name: 'Zoom', ico: '🔍' },
    { id: 'blinds', name: 'Blinds', ico: '▤' },
    { id: 'curtains', name: 'Curtains', ico: '🎪' }
  ];

  WP.ANIMATIONS = [
    { id: 'appear', name: 'Appear', cat: 'entrance', ico: '★' },
    { id: 'fade', name: 'Fade In', cat: 'entrance', ico: '◐' },
    { id: 'flyIn', name: 'Fly In', cat: 'entrance', ico: '⬆' },
    { id: 'floatIn', name: 'Float In', cat: 'entrance', ico: '🎈' },
    { id: 'wipe', name: 'Wipe', cat: 'entrance', ico: '▰' },
    { id: 'zoom', name: 'Zoom In', cat: 'entrance', ico: '⊕' },
    { id: 'bounce', name: 'Bounce', cat: 'entrance', ico: '🏀' },
    { id: 'swivel', name: 'Swivel', cat: 'entrance', ico: '💫' },
    { id: 'pulse', name: 'Pulse', cat: 'emphasis', ico: '💓' },
    { id: 'teeter', name: 'Teeter', cat: 'emphasis', ico: '〰' },
    { id: 'spin', name: 'Spin', cat: 'emphasis', ico: '↻' },
    { id: 'growShrink', name: 'Grow/Shrink', cat: 'emphasis', ico: '⤢' },
    { id: 'fadeOut', name: 'Fade Out', cat: 'exit', ico: '◔' },
    { id: 'flyOut', name: 'Fly Out', cat: 'exit', ico: '⬇' },
    { id: 'zoomOut', name: 'Zoom Out', cat: 'exit', ico: '⊖' },
    { id: 'pathRight', name: 'Line Right', cat: 'motion', ico: '→' },
    { id: 'pathArc', name: 'Arc Path', cat: 'motion', ico: '↷' },
    { id: 'pathLoop', name: 'Loop Path', cat: 'motion', ico: '➰' }
  ];

  WP.FONT_FAMILIES = [
    'Segoe UI, Arial, sans-serif',
    'Calibri, Arial, sans-serif',
    'Arial, Helvetica, sans-serif',
    'Georgia, serif',
    'Times New Roman, serif',
    'Trebuchet MS, sans-serif',
    'Verdana, sans-serif',
    'Consolas, monospace',
    'Impact, sans-serif',
    'Comic Sans MS, cursive'
  ];

  // Close popovers on outside click
  WP.closePopovers = function () {
    document.querySelectorAll('.popover-menu').forEach(p => p.remove());
  };

  WP.openPopover = function (anchorEl, html, width) {
    WP.closePopovers();
    const pop = document.createElement('div');
    pop.className = 'popover-menu';
    if (width) pop.style.width = width + 'px';
    pop.innerHTML = html;
    document.body.appendChild(pop);
    const r = anchorEl.getBoundingClientRect();
    let left = r.left, top = r.bottom + 4;
    if (left + pop.offsetWidth > window.innerWidth - 10) left = window.innerWidth - pop.offsetWidth - 10;
    if (top + pop.offsetHeight > window.innerHeight - 10) top = Math.max(10, r.top - pop.offsetHeight - 4);
    pop.style.left = Math.max(8, left) + 'px';
    pop.style.top = top + 'px';
    return pop;
  };

  // --- Core Element & Slide Operations ---
  WP.execFormatText = function (cmd, val = null) {
    const sel = WP.getSelectedElements();
    if (WP.state.editingId) {
      document.execCommand(cmd, false, val);
      return;
    }
    if (!sel.length) return;
    sel.forEach(el => {
      if (cmd === 'bold') {
        const hasB = /<(b|strong)\b/i.test(el.html || '');
        el.html = hasB ? (el.html || '').replace(/<\/?(b|strong)>/gi, '') : `<b>${el.html || ''}</b>`;
      } else if (cmd === 'italic') {
        const hasI = /<(i|em)\b/i.test(el.html || '');
        el.html = hasI ? (el.html || '').replace(/<\/?(i|em)>/gi, '') : `<i>${el.html || ''}</i>`;
      } else if (cmd === 'underline') {
        const hasU = /<u\b/i.test(el.html || '');
        el.html = hasU ? (el.html || '').replace(/<\/?u>/gi, '') : `<u>${el.html || ''}</u>`;
      } else if (cmd === 'strikeThrough') {
        const hasS = /<(s|strike)\b/i.test(el.html || '');
        el.html = hasS ? (el.html || '').replace(/<\/?(s|strike)>/gi, '') : `<s>${el.html || ''}</s>`;
      } else if (cmd === 'insertUnorderedList') {
        const plain = (el.html || '').replace(/<\/(p|div|li)>/gi, '\n').replace(/<[^>]+>/g, '').trim();
        const lines = plain ? plain.split(/\n+/) : ['Item 1'];
        el.html = '<ul>' + lines.map(l => `<li>${esc(l)}</li>`).join('') + '</ul>';
      } else if (cmd === 'insertOrderedList') {
        const plain = (el.html || '').replace(/<\/(p|div|li)>/gi, '\n').replace(/<[^>]+>/g, '').trim();
        const lines = plain ? plain.split(/\n+/) : ['Item 1'];
        el.html = '<ol>' + lines.map(l => `<li>${esc(l)}</li>`).join('') + '</ol>';
      } else if (cmd === 'removeFormat') {
        const plain = (el.html || '').replace(/<[^>]+>/g, '');
        el.html = `<p>${esc(plain)}</p>`;
        el.textShadow = false;
      }
    });
    WP.pushHistory('Format Text');
    WP.renderAll();
  };

  WP.changeTextCase = function (mode) {
    const sel = WP.getSelectedElements();
    if (!sel.length) return;
    sel.forEach(el => {
      const tmp = document.createElement('div');
      tmp.innerHTML = el.html || '';
      const walk = (node) => {
        if (node.nodeType === 3) {
          let t = node.nodeValue;
          if (mode === 'upper') t = t.toUpperCase();
          else if (mode === 'lower') t = t.toLowerCase();
          else if (mode === 'title') t = t.replace(/\b\w+/g, w => w[0].toUpperCase() + w.slice(1).toLowerCase());
          else if (mode === 'sentence') t = t.toLowerCase().replace(/(^\s*\w|[.!?]\s+\w)/g, c => c.toUpperCase());
          else if (mode === 'toggle') t = t.replace(/./g, c => c === c.toUpperCase() ? c.toLowerCase() : c.toUpperCase());
          node.nodeValue = t;
        } else {
          node.childNodes.forEach(walk);
        }
      };
      walk(tmp);
      el.html = tmp.innerHTML;
    });
    WP.pushHistory('Change Case');
    WP.renderAll();
  };

  WP.addNewSlide = function (layoutId = 'titleContent') {
    const d = WP.state.deck;
    const s = WP.createSlide(layoutId, d);
    d.slides.splice(WP.state.activeSlideIndex + 1, 0, s);
    WP.state.activeSlideIndex++;
    WP.state.selectedIds = [];
    WP.pushHistory('New Slide');
    WP.renderAll();
  };

  WP.duplicateSlide = function (idx = WP.state.activeSlideIndex) {
    const d = WP.state.deck;
    const src = d.slides[idx];
    if (!src) return;
    const copy = WP.deepClone(src);
    copy.id = WP.uid('slide');
    copy.elements.forEach(e => { e.id = WP.uid('el'); });
    d.slides.splice(idx + 1, 0, copy);
    WP.state.activeSlideIndex = idx + 1;
    WP.pushHistory('Duplicate Slide');
    WP.renderAll();
  };

  WP.deleteSlide = function (idx = WP.state.activeSlideIndex) {
    const d = WP.state.deck;
    if (d.slides.length <= 1) {
      WP.toast('Presentation must have at least 1 slide');
      return;
    }
    d.slides.splice(idx, 1);
    WP.state.activeSlideIndex = Math.max(0, Math.min(idx, d.slides.length - 1));
    WP.state.selectedIds = [];
    WP.pushHistory('Delete Slide');
    WP.renderAll();
  };

  WP.arrangeSelected = function (action) {
    const slide = WP.getActiveSlide();
    const list = WP.state.viewMode === 'master' ? WP.state.deck.master.logoElements : slide?.elements;
    const sel = list?.filter(e => WP.state.selectedIds.includes(e.id));
    if (!sel || !sel.length) return;
    const W = WP.state.deck.master.width, H = WP.state.deck.master.height;

    if (action === 'front') {
      sel.forEach(e => { list.splice(list.indexOf(e), 1); list.push(e); });
    } else if (action === 'back') {
      sel.slice().reverse().forEach(e => { list.splice(list.indexOf(e), 1); list.unshift(e); });
    } else if (action === 'forward') {
      for (let i = list.length - 2; i >= 0; i--) {
        if (WP.state.selectedIds.includes(list[i].id) && !WP.state.selectedIds.includes(list[i + 1].id)) {
          [list[i], list[i + 1]] = [list[i + 1], list[i]];
        }
      }
    } else if (action === 'backward') {
      for (let i = 1; i < list.length; i++) {
        if (WP.state.selectedIds.includes(list[i].id) && !WP.state.selectedIds.includes(list[i - 1].id)) {
          [list[i], list[i - 1]] = [list[i - 1], list[i]];
        }
      }
    } else if (action === 'group' && sel.length > 1) {
      const gid = WP.uid('grp');
      sel.forEach(e => { e.groupId = gid; });
    } else if (action === 'ungroup') {
      sel.forEach(e => { e.groupId = null; });
    } else if (action === 'alignLeft') {
      const ref = sel.length > 1 ? Math.min(...sel.map(e => e.x)) : 0;
      sel.forEach(e => { e.x = ref; });
    } else if (action === 'alignCenter') {
      const ref = sel.length > 1 ? (Math.min(...sel.map(e => e.x)) + Math.max(...sel.map(e => e.x + e.w))) / 2 : W / 2;
      sel.forEach(e => { e.x = Math.round(ref - e.w / 2); });
    } else if (action === 'alignRight') {
      const ref = sel.length > 1 ? Math.max(...sel.map(e => e.x + e.w)) : W;
      sel.forEach(e => { e.x = Math.round(ref - e.w); });
    } else if (action === 'alignTop') {
      const ref = sel.length > 1 ? Math.min(...sel.map(e => e.y)) : 0;
      sel.forEach(e => { e.y = ref; });
    } else if (action === 'alignMiddle') {
      const ref = sel.length > 1 ? (Math.min(...sel.map(e => e.y)) + Math.max(...sel.map(e => e.y + e.h))) / 2 : H / 2;
      sel.forEach(e => { e.y = Math.round(ref - e.h / 2); });
    } else if (action === 'alignBottom') {
      const ref = sel.length > 1 ? Math.max(...sel.map(e => e.y + e.h)) : H;
      sel.forEach(e => { e.y = Math.round(ref - e.h); });
    } else if (action === 'distH' && sel.length >= 3) {
      const sorted = sel.slice().sort((a, b) => a.x - b.x);
      const minX = sorted[0].x, maxX = sorted[sorted.length - 1].x + sorted[sorted.length - 1].w;
      const totalW = sorted.reduce((s, e) => s + e.w, 0);
      const gap = (maxX - minX - totalW) / (sorted.length - 1);
      let cx = minX;
      sorted.forEach(e => { e.x = Math.round(cx); cx += e.w + gap; });
    } else if (action === 'distV' && sel.length >= 3) {
      const sorted = sel.slice().sort((a, b) => a.y - b.y);
      const minY = sorted[0].y, maxY = sorted[sorted.length - 1].y + sorted[sorted.length - 1].h;
      const totalH = sorted.reduce((s, e) => s + e.h, 0);
      const gap = (maxY - minY - totalH) / (sorted.length - 1);
      let cy = minY;
      sorted.forEach(e => { e.y = Math.round(cy); cy += e.h + gap; });
    } else if (action === 'rot90') {
      sel.forEach(e => { e.rotation = ((e.rotation || 0) + 90) % 360; });
    } else if (action === 'flipH') {
      sel.forEach(e => { e.flipH = !e.flipH; });
    } else if (action === 'flipV') {
      sel.forEach(e => { e.flipV = !e.flipV; });
    }
    WP.pushHistory('Arrange');
    WP.renderAll();
  };

  WP.insertElement = function (overrides) {
    const slide = WP.getActiveSlide();
    const list = WP.state.viewMode === 'master' ? WP.state.deck.master.logoElements : slide?.elements;
    if (!list) return null;
    const el = WP.defaultElement(overrides);
    list.push(el);
    WP.state.selectedIds = [el.id];
    WP.state.drawTool = 'select';
    WP.pushHistory('Insert ' + (el.name || el.type));
    WP.renderAll();
    return el;
  };

  WP.copySelected = function () {
    const sel = WP.getSelectedElements();
    if (!sel.length) return;
    WP.state.clipboard = WP.deepClone(sel);
    WP.toast(`Copied ${sel.length} object(s)`);
  };

  WP.cutSelected = function () {
    WP.copySelected();
    WP.deleteSelected();
  };

  WP.pasteClipboard = function () {
    if (!WP.state.clipboard.length) return;
    const slide = WP.getActiveSlide();
    if (!slide) return;
    const newIds = [];
    WP.state.clipboard.forEach(item => {
      const copy = WP.deepClone(item);
      copy.id = WP.uid('el');
      copy.x += 24;
      copy.y += 24;
      slide.elements.push(copy);
      newIds.push(copy.id);
    });
    WP.state.selectedIds = newIds;
    WP.pushHistory('Paste');
    WP.renderAll();
  };

  WP.duplicateSelected = function () {
    WP.copySelected();
    WP.pasteClipboard();
  };

  WP.deleteSelected = function () {
    const slide = WP.getActiveSlide();
    const list = WP.state.viewMode === 'master' ? WP.state.deck.master.logoElements : slide?.elements;
    if (!list || !WP.state.selectedIds.length) return;
    const ids = new Set(WP.state.selectedIds);
    for (let i = list.length - 1; i >= 0; i--) {
      if (ids.has(list[i].id) && !list[i].locked) list.splice(i, 1);
    }
    if (slide && slide.animations) {
      slide.animations = slide.animations.filter(a => !ids.has(a.elementId));
    }
    WP.state.selectedIds = [];
    WP.pushHistory('Delete Object');
    WP.renderAll();
  };

  // --- Render Ribbon Tabs & Panel ---
  WP.renderRibbon = function () {
    const tabsBar = document.getElementById('ribbon-tabs-bar');
    const panel = document.getElementById('ribbon-panel');
    if (!tabsBar || !panel) return;

    const sel = WP.getSelectedElements();
    const sel0 = sel[0];
    const hasTable = sel0 && sel0.type === 'table';
    const hasChart = sel0 && sel0.type === 'chart';
    const hasImg = sel0 && sel0.type === 'image';
    const hasShape = sel0 && (sel0.type === 'shape' || sel0.type === 'text' || sel0.type === 'wordart');

    const tabs = [
      { id: 'file', label: 'File', cls: 'file-tab' },
      { id: 'home', label: 'Home' },
      { id: 'insert', label: 'Insert' },
      { id: 'draw', label: 'Draw' },
      { id: 'design', label: 'Design' },
      { id: 'transitions', label: 'Transitions' },
      { id: 'animations', label: 'Animations' },
      { id: 'slideshow', label: 'Slide Show' },
      { id: 'review', label: 'Review' },
      { id: 'view', label: 'View' }
    ];
    if (hasShape) tabs.push({ id: 'shapeformat', label: 'Shape Format', cls: 'contextual-tab' });
    if (hasImg) tabs.push({ id: 'shapeformat', label: 'Picture Format', cls: 'contextual-tab' });
    if (hasTable) tabs.push({ id: 'tabledesign', label: 'Table Design', cls: 'contextual-tab' });
    if (hasChart) tabs.push({ id: 'chartdesign', label: 'Chart Design', cls: 'contextual-tab' });

    if (WP.state.activeTab === 'shapeformat' && !hasShape && !hasImg) WP.state.activeTab = 'home';
    if (WP.state.activeTab === 'tabledesign' && !hasTable) WP.state.activeTab = 'home';
    if (WP.state.activeTab === 'chartdesign' && !hasChart) WP.state.activeTab = 'home';

    tabsBar.innerHTML = tabs.map(t =>
      `<button class="ribbon-tab-btn ${t.cls || ''} ${WP.state.activeTab === t.id ? 'active' : ''}" data-tab="${t.id}">${t.label}</button>`
    ).join('') + `<div class="ribbon-right-actions">
      <button class="qat-btn" id="btn-toggle-ribbon" title="Collapse/Expand Ribbon">${WP.state.ribbonCollapsed ? '▾' : '▴'}</button>
    </div>`;

    panel.classList.toggle('collapsed', WP.state.ribbonCollapsed);
    if (WP.state.ribbonCollapsed) return;

    const slide = WP.getActiveSlide();
    const deck = WP.state.deck;
    const theme = WP.getThemeById(deck.master.themeId, deck.master.variantIdx);
    const activeFont = sel0?.fontFamily || theme.bodyFont;
    const activeSize = sel0?.fontSize || 22;
    const activeColor = sel0?.color || '#1F1F1F';

    let html = '';
    const tab = WP.state.activeTab;

    if (tab === 'home') {
      html = `
        <div class="ribbon-group">
          <div class="ribbon-group-body">
            <button class="rib-btn rib-btn-lg" data-act="paste" title="Paste (Ctrl+V)"><span class="rib-ico">📋</span><span>Paste</span></button>
            <div class="rib-col">
              <button class="rib-btn" data-act="cut" title="Cut (Ctrl+X)">✂ Cut</button>
              <button class="rib-btn" data-act="copy" title="Copy (Ctrl+C)">📄 Copy</button>
              <button class="rib-btn ${WP.state.formatPainter ? 'active' : ''}" data-act="formatPainter" title="Copy formatting & click target">🖌 Format</button>
            </div>
          </div>
          <div class="ribbon-group-label">Clipboard</div>
        </div>
        <div class="ribbon-group">
          <div class="ribbon-group-body">
            <button class="rib-btn rib-btn-lg" data-act="newSlideMenu" title="Add New Slide"><span class="rib-ico">➕</span><span>New Slide ▾</span></button>
            <div class="rib-col">
              <button class="rib-btn" data-act="layoutMenu">⊞ Layout ▾</button>
              <button class="rib-btn" data-act="dupSlide">⧉ Duplicate</button>
              <button class="rib-btn" data-act="delSlide">🗑 Delete</button>
            </div>
          </div>
          <div class="ribbon-group-label">Slides</div>
        </div>
        <div class="ribbon-group">
          <div class="ribbon-group-body">
            <div class="rib-col">
              <div class="rib-row">
                <select class="rib-select" id="rib-font-family" style="width:142px">${WP.FONT_FAMILIES.map(f => `<option value="${esc(f)}" ${f === activeFont ? 'selected' : ''}>${esc(f.split(',')[0])}</option>`).join('')}</select>
                <input class="rib-input" id="rib-font-size" type="number" min="8" max="160" value="${activeSize}" style="width:52px">
                <button class="rib-btn" data-act="fontUp" title="Increase Font Size">A▲</button>
                <button class="rib-btn" data-act="fontDown" title="Decrease Font Size">A▼</button>
              </div>
              <div class="rib-row">
                <button class="rib-btn" data-fmt="bold" title="Bold (Ctrl+B)"><b>B</b></button>
                <button class="rib-btn" data-fmt="italic" title="Italic (Ctrl+I)"><i>I</i></button>
                <button class="rib-btn" data-fmt="underline" title="Underline (Ctrl+U)"><u>U</u></button>
                <button class="rib-btn" data-fmt="strikeThrough" title="Strikethrough"><s>S</s></button>
                <button class="rib-btn ${sel0?.textShadow ? 'active' : ''}" data-act="textShadow" title="Text Shadow"><b>S̄</b></button>
                <button class="rib-btn" data-act="caseMenu" title="Change Case">Aa▾</button>
                <label class="color-btn-wrap" title="Font Color">A<input type="color" class="color-picker-native" id="rib-font-color" value="${activeColor.startsWith('#') ? activeColor : '#1F1F1F'}"></label>
                <button class="rib-btn" data-fmt="removeFormat" title="Clear Formatting">🧹</button>
              </div>
            </div>
          </div>
          <div class="ribbon-group-label">Font</div>
        </div>
        <div class="ribbon-group">
          <div class="ribbon-group-body">
            <div class="rib-col">
              <div class="rib-row">
                <button class="rib-btn" data-fmt="insertUnorderedList" title="Bullets">•≡</button>
                <button class="rib-btn" data-fmt="insertOrderedList" title="Numbering">1≡</button>
                <button class="rib-btn" data-act="colsToggle" title="Columns (1/2/3)">▥ Cols</button>
                <button class="rib-btn" data-act="lineHeightMenu" title="Line Spacing">↕ Spacing</button>
              </div>
              <div class="rib-row">
                <button class="rib-btn ${sel0?.align === 'left' ? 'active' : ''}" data-align="left" title="Align Left">⫤</button>
                <button class="rib-btn ${sel0?.align === 'center' ? 'active' : ''}" data-align="center" title="Center">≡</button>
                <button class="rib-btn ${sel0?.align === 'right' ? 'active' : ''}" data-align="right" title="Align Right">⫥</button>
                <button class="rib-btn ${sel0?.align === 'justify' ? 'active' : ''}" data-align="justify" title="Justify">≣</button>
                <button class="rib-btn" data-act="valignMenu" title="Vertical Text Align">⇕ Align ▾</button>
              </div>
            </div>
          </div>
          <div class="ribbon-group-label">Paragraph</div>
        </div>
        <div class="ribbon-group">
          <div class="ribbon-group-body">
            <button class="rib-btn rib-btn-lg" data-act="insertText"><span class="rib-ico">T</span><span>Text Box</span></button>
            <button class="rib-btn rib-btn-lg" data-act="shapesMenu"><span class="rib-ico">⬟</span><span>Shapes ▾</span></button>
            <div class="rib-col">
              <button class="rib-btn" data-act="arrangeMenu">◰ Arrange ▾</button>
              <div class="rib-row">
                <label class="color-btn-wrap" title="Shape Fill">🪣<input type="color" class="color-picker-native" id="rib-shape-fill" value="${sel0?.fillColor?.startsWith('#') ? sel0.fillColor : '#4472C4'}"></label>
                <label class="color-btn-wrap" title="Shape Outline">✏<input type="color" class="color-picker-native" id="rib-shape-stroke" value="${sel0?.strokeColor?.startsWith('#') ? sel0.strokeColor : '#1F3864'}"></label>
                <button class="rib-btn" data-act="openFormatPane" title="Format Shape Pane">⚙ Format</button>
              </div>
            </div>
          </div>
          <div class="ribbon-group-label">Drawing</div>
        </div>
        <div class="ribbon-group">
          <div class="ribbon-group-body">
            <div class="rib-col">
              <button class="rib-btn" data-act="openFind" title="Find & Replace (Ctrl+F)">🔍 Find & Replace</button>
              <button class="rib-btn" data-act="selectAll">⬚ Select All</button>
              <button class="rib-btn" data-act="toggleSelectionPane">☰ Selection Pane</button>
            </div>
          </div>
          <div class="ribbon-group-label">Editing</div>
        </div>`;
    } else if (tab === 'insert') {
      html = `
        <div class="ribbon-group"><div class="ribbon-group-body">
          <button class="rib-btn rib-btn-lg" data-act="newSlideMenu"><span class="rib-ico">➕</span><span>New Slide</span></button>
        </div><div class="ribbon-group-label">Slides</div></div>
        <div class="ribbon-group"><div class="ribbon-group-body">
          <button class="rib-btn rib-btn-lg" data-act="tableMenu"><span class="rib-ico">⊞</span><span>Table ▾</span></button>
        </div><div class="ribbon-group-label">Tables</div></div>
        <div class="ribbon-group"><div class="ribbon-group-body">
          <button class="rib-btn rib-btn-lg" data-act="insertImage"><span class="rib-ico">🖼</span><span>Pictures</span></button>
          <button class="rib-btn rib-btn-lg" data-act="shapesMenu"><span class="rib-ico">⬟</span><span>Shapes ▾</span></button>
          <button class="rib-btn rib-btn-lg" data-act="iconsMenu"><span class="rib-ico">★</span><span>Icons ▾</span></button>
          <button class="rib-btn rib-btn-lg" data-act="insertSmartArt"><span class="rib-ico">🔀</span><span>SmartArt</span></button>
          <button class="rib-btn rib-btn-lg" data-act="insertChart"><span class="rib-ico">📊</span><span>Chart</span></button>
        </div><div class="ribbon-group-label">Illustrations</div></div>
        <div class="ribbon-group"><div class="ribbon-group-body">
          <button class="rib-btn rib-btn-lg" data-act="insertText"><span class="rib-ico">T</span><span>Text Box</span></button>
          <button class="rib-btn rib-btn-lg" data-act="wordArtMenu"><span class="rib-ico">🅆</span><span>WordArt ▾</span></button>
          <button class="rib-btn rib-btn-lg" data-act="headerFooterModal"><span class="rib-ico">⌗</span><span>Header/Footer</span></button>
          <button class="rib-btn rib-btn-lg" data-act="symbolsMenu"><span class="rib-ico">Ω</span><span>Symbol/Eq</span></button>
        </div><div class="ribbon-group-label">Text & Symbols</div></div>
        <div class="ribbon-group"><div class="ribbon-group-body">
          <button class="rib-btn rib-btn-lg" data-act="hyperlinkModal" ${!sel0 ? 'disabled' : ''}><span class="rib-ico">🔗</span><span>Link / Action</span></button>
          <button class="rib-btn rib-btn-lg" data-act="insertVideo"><span class="rib-ico">🎬</span><span>Video</span></button>
          <button class="rib-btn rib-btn-lg" data-act="insertAudio"><span class="rib-ico">🔊</span><span>Audio</span></button>
        </div><div class="ribbon-group-label">Links & Media</div></div>`;
    } else if (tab === 'draw') {
      html = `
        <div class="ribbon-group"><div class="ribbon-group-body">
          <button class="rib-btn rib-btn-lg ${WP.state.drawTool === 'select' ? 'active' : ''}" data-draw="select"><span class="rib-ico">↖</span><span>Select</span></button>
          <button class="rib-btn rib-btn-lg ${WP.state.drawTool === 'pen' ? 'active' : ''}" data-draw="pen"><span class="rib-ico">🖊</span><span>Pen</span></button>
          <button class="rib-btn rib-btn-lg ${WP.state.drawTool === 'highlighter' ? 'active' : ''}" data-draw="highlighter"><span class="rib-ico">🖍</span><span>Highlighter</span></button>
          <button class="rib-btn rib-btn-lg ${WP.state.drawTool === 'eraser' ? 'active' : ''}" data-draw="eraser"><span class="rib-ico">🩹</span><span>Eraser</span></button>
        </div><div class="ribbon-group-label">Drawing Tools</div></div>
        <div class="ribbon-group"><div class="ribbon-group-body">
          <label class="rib-btn">Ink Color <input type="color" class="color-picker-native" id="draw-color" value="${WP.state.drawColor}"></label>
          <label class="rib-btn">Size <input type="range" id="draw-width" min="1" max="16" value="${WP.state.drawWidth}" style="width:80px"> <span>${WP.state.drawWidth}px</span></label>
          <button class="rib-btn" data-act="clearInk">🗑 Clear Slide Ink</button>
        </div><div class="ribbon-group-label">Pens</div></div>`;
    } else if (tab === 'design') {
      html = `
        <div class="ribbon-group"><div class="ribbon-group-body">
          <div class="rib-gallery" style="max-width:520px">${WP.THEMES.map(t =>
            `<div class="gallery-chip ${deck.master.themeId === t.id ? 'active' : ''}" data-theme="${t.id}">
              <div style="width:46px;height:26px;border-radius:3px;background:${t.bg};border:2px solid ${t.accent};display:flex;align-items:center;justify-content:center;color:${t.titleColor};font-weight:700;font-size:10px">Aa</div>
              <span>${t.name.split(' ')[0]}</span>
            </div>`).join('')}
          </div>
        </div><div class="ribbon-group-label">Themes</div></div>
        <div class="ribbon-group"><div class="ribbon-group-body">
          <div class="rib-gallery" style="max-width:260px">${(theme.variants || []).map((v, vi) =>
            `<div class="gallery-chip ${deck.master.variantIdx === vi ? 'active' : ''}" data-variant="${vi}">
              <div style="width:34px;height:22px;border-radius:3px;background:${v.bg || theme.bg};border:2px solid ${v.accent}"></div>
              <span>${v.name.split(' ')[0]}</span>
            </div>`).join('')}
          </div>
        </div><div class="ribbon-group-label">Variants</div></div>
        <div class="ribbon-group"><div class="ribbon-group-body">
          <button class="rib-btn rib-btn-lg" data-act="slideSizeMenu"><span class="rib-ico">📐</span><span>Slide Size ▾</span></button>
          <button class="rib-btn rib-btn-lg" data-act="openBgPane"><span class="rib-ico">🎨</span><span>Format Bg</span></button>
        </div><div class="ribbon-group-label">Customize</div></div>`;
    } else if (tab === 'transitions') {
      const tr = slide.transition || { type: 'none', duration: 0.6, advanceOnClick: true, advanceAfterSec: 0 };
      html = `
        <div class="ribbon-group"><div class="ribbon-group-body">
          <button class="rib-btn rib-btn-lg" data-act="previewTransition"><span class="rib-ico">▶</span><span>Preview</span></button>
        </div><div class="ribbon-group-label">Preview</div></div>
        <div class="ribbon-group"><div class="ribbon-group-body">
          <div class="rib-gallery" style="max-width:520px">${WP.TRANSITIONS.map(t =>
            `<div class="gallery-chip ${tr.type === t.id ? 'active' : ''}" data-trans="${t.id}">
              <span style="font-size:15px">${t.ico}</span><span>${t.name}</span>
            </div>`).join('')}
          </div>
        </div><div class="ribbon-group-label">Transition to This Slide</div></div>
        <div class="ribbon-group"><div class="ribbon-group-body">
          <div class="rib-col">
            <label class="rib-row">Dir <select class="rib-select" id="tr-dir">
              <option value="left" ${tr.direction === 'left' ? 'selected' : ''}>From Right</option>
              <option value="right" ${tr.direction === 'right' ? 'selected' : ''}>From Left</option>
              <option value="up" ${tr.direction === 'up' ? 'selected' : ''}>From Bottom</option>
              <option value="down" ${tr.direction === 'down' ? 'selected' : ''}>From Top</option>
            </select></label>
            <label class="rib-row">Duration <input class="rib-input" id="tr-dur" type="number" step="0.1" min="0.1" max="5" value="${tr.duration || 0.6}" style="width:54px">s</label>
          </div>
          <div class="rib-col" style="margin-left:8px">
            <label class="rib-row"><input type="checkbox" id="tr-click" ${tr.advanceOnClick !== false ? 'checked' : ''}> On Mouse Click</label>
            <label class="rib-row">After <input class="rib-input" id="tr-after" type="number" step="0.5" min="0" max="60" value="${tr.advanceAfterSec || 0}" style="width:48px">s</label>
          </div>
          <button class="rib-btn rib-btn-lg" data-act="applyTransAll" style="margin-left:6px"><span class="rib-ico">📑</span><span>Apply To All</span></button>
        </div><div class="ribbon-group-label">Timing</div></div>`;
    } else if (tab === 'animations') {
      html = `
        <div class="ribbon-group"><div class="ribbon-group-body">
          <button class="rib-btn rib-btn-lg" data-act="previewAnims"><span class="rib-ico">▶</span><span>Preview</span></button>
        </div><div class="ribbon-group-label">Preview</div></div>
        <div class="ribbon-group"><div class="ribbon-group-body">
          <div class="rib-gallery" style="max-width:560px">${WP.ANIMATIONS.map(a => {
            const c = a.cat === 'entrance' ? '#107C10' : a.cat === 'emphasis' ? '#CA5010' : a.cat === 'exit' ? '#D13438' : '#0078D4';
            return `<div class="gallery-chip" data-add-anim="${a.id}" style="border-top:3px solid ${c}">
              <span style="font-size:14px;color:${c}">${a.ico}</span><span>${a.name}</span>
            </div>`;
          }).join('')}
          </div>
        </div><div class="ribbon-group-label">Add Animation (Select object first)</div></div>
        <div class="ribbon-group"><div class="ribbon-group-body">
          <button class="rib-btn rib-btn-lg ${WP.state.rightPane === 'animation' ? 'active' : ''}" data-act="toggleAnimPane"><span class="rib-ico">⏱</span><span>Animation Pane</span></button>
          <button class="rib-btn rib-btn-lg" data-act="clearSlideAnims"><span class="rib-ico">🗑</span><span>Clear Anims</span></button>
        </div><div class="ribbon-group-label">Advanced Animation</div></div>`;
    } else if (tab === 'slideshow') {
      html = `
        <div class="ribbon-group"><div class="ribbon-group-body">
          <button class="rib-btn rib-btn-lg" data-act="playFromStart"><span class="rib-ico">▶</span><span>From Beginning</span></button>
          <button class="rib-btn rib-btn-lg" data-act="playFromCurrent"><span class="rib-ico">⏯</span><span>From Current</span></button>
          <button class="rib-btn rib-btn-lg" data-act="playPresenter"><span class="rib-ico">🖥</span><span>Presenter View</span></button>
        </div><div class="ribbon-group-label">Start Slide Show</div></div>
        <div class="ribbon-group"><div class="ribbon-group-body">
          <button class="rib-btn rib-btn-lg" data-act="rehearseTimings"><span class="rib-ico">⏱</span><span>Rehearse Timings</span></button>
          <button class="rib-btn rib-btn-lg ${slide.hidden ? 'active' : ''}" data-act="toggleHideSlide"><span class="rib-ico">🚫</span><span>Hide Slide</span></button>
          <button class="rib-btn rib-btn-lg" data-act="recordVideo"><span class="rib-ico">🎥</span><span>Record Video</span></button>
        </div><div class="ribbon-group-label">Set Up</div></div>
        <div class="ribbon-group"><div class="ribbon-group-body">
          <div class="rib-col">
            <label class="rib-row"><input type="checkbox" id="ss-loop" ${deck.showSettings?.loop ? 'checked' : ''}> Loop continuously</label>
            <label class="rib-row"><input type="checkbox" id="ss-timings" ${deck.showSettings?.useTimings !== false ? 'checked' : ''}> Use timings</label>
          </div>
        </div><div class="ribbon-group-label">Monitors & Options</div></div>`;
    } else if (tab === 'review') {
      html = `
        <div class="ribbon-group"><div class="ribbon-group-body">
          <button class="rib-btn rib-btn-lg" data-act="runA11y"><span class="rib-ico">♿</span><span>Accessibility</span></button>
          <button class="rib-btn rib-btn-lg" data-act="deckStats"><span class="rib-ico">📊</span><span>Deck Stats</span></button>
        </div><div class="ribbon-group-label">Proofing & Check</div></div>
        <div class="ribbon-group"><div class="ribbon-group-body">
          <button class="rib-btn rib-btn-lg ${WP.state.rightPane === 'comments' ? 'active' : ''}" data-act="toggleCommentsPane"><span class="rib-ico">💬</span><span>Show Comments</span></button>
          <button class="rib-btn rib-btn-lg" data-act="addCommentQuick"><span class="rib-ico">➕</span><span>New Comment</span></button>
        </div><div class="ribbon-group-label">Comments</div></div>`;
    } else if (tab === 'view') {
      html = `
        <div class="ribbon-group"><div class="ribbon-group-body">
          <button class="rib-btn rib-btn-lg ${WP.state.viewMode === 'normal' ? 'active' : ''}" data-view="normal"><span class="rib-ico">◧</span><span>Normal</span></button>
          <button class="rib-btn rib-btn-lg ${WP.state.viewMode === 'outline' ? 'active' : ''}" data-view="outline"><span class="rib-ico">☰</span><span>Outline</span></button>
          <button class="rib-btn rib-btn-lg ${WP.state.viewMode === 'sorter' ? 'active' : ''}" data-view="sorter"><span class="rib-ico">⊞</span><span>Slide Sorter</span></button>
          <button class="rib-btn rib-btn-lg ${WP.state.viewMode === 'master' ? 'active' : ''}" data-view="master"><span class="rib-ico">🏛</span><span>Slide Master</span></button>
        </div><div class="ribbon-group-label">Presentation Views</div></div>
        <div class="ribbon-group"><div class="ribbon-group-body">
          <div class="rib-col">
            <label class="rib-row"><input type="checkbox" id="vw-ruler" ${WP.state.showRuler ? 'checked' : ''}> Ruler</label>
            <label class="rib-row"><input type="checkbox" id="vw-grid" ${WP.state.showGrid ? 'checked' : ''}> Gridlines</label>
            <label class="rib-row"><input type="checkbox" id="vw-guides" ${WP.state.smartGuides ? 'checked' : ''}> Smart Guides</label>
          </div>
          <button class="rib-btn rib-btn-lg ${WP.state.showNotes ? 'active' : ''}" data-act="toggleNotes"><span class="rib-ico">📝</span><span>Notes</span></button>
          <button class="rib-btn rib-btn-lg ${WP.state.rightPane === 'selection' ? 'active' : ''}" data-act="toggleSelectionPane"><span class="rib-ico">📚</span><span>Selection Pane</span></button>
        </div><div class="ribbon-group-label">Show</div></div>
        <div class="ribbon-group"><div class="ribbon-group-body">
          <button class="rib-btn rib-btn-lg" data-act="zoomFit"><span class="rib-ico">⛶</span><span>Fit Window</span></button>
          <button class="rib-btn rib-btn-lg" data-act="toggleDarkMode"><span class="rib-ico">${WP.state.darkMode ? '☀' : '🌙'}</span><span>${WP.state.darkMode ? 'Light UI' : 'Dark UI'}</span></button>
        </div><div class="ribbon-group-label">Zoom & Color</div></div>`;
    } else if (tab === 'shapeformat' && sel0) {
      html = `
        <div class="ribbon-group"><div class="ribbon-group-body">
          <label class="rib-btn">Fill Type <select class="rib-select" id="sf-filltype">
            <option value="none" ${sel0.fillType === 'none' ? 'selected' : ''}>No Fill</option>
            <option value="solid" ${sel0.fillType === 'solid' ? 'selected' : ''}>Solid</option>
            <option value="gradient" ${sel0.fillType === 'gradient' ? 'selected' : ''}>Gradient</option>
          </select></label>
          <label class="rib-btn">Fill <input type="color" class="color-picker-native" id="rib-shape-fill" value="${sel0.fillColor?.startsWith('#') ? sel0.fillColor : '#4472C4'}"></label>
          <label class="rib-btn">Outline <input type="color" class="color-picker-native" id="rib-shape-stroke" value="${sel0.strokeColor?.startsWith('#') ? sel0.strokeColor : '#1F3864'}"></label>
          <label class="rib-btn">W <input type="number" class="rib-input" id="sf-strokew" min="0" max="24" value="${sel0.strokeWidth || 0}" style="width:46px"></label>
        </div><div class="ribbon-group-label">Shape / Picture Styles</div></div>
        <div class="ribbon-group"><div class="ribbon-group-body">
          <button class="rib-btn ${sel0.shadow?.enabled ? 'active' : ''}" data-act="toggleShadow">Drop Shadow</button>
          <button class="rib-btn ${sel0.glow?.enabled ? 'active' : ''}" data-act="toggleGlow">Glow</button>
          <button class="rib-btn" data-act="openFormatPane">⚙ Full Format Pane</button>
        </div><div class="ribbon-group-label">Effects</div></div>
        <div class="ribbon-group"><div class="ribbon-group-body">
          <button class="rib-btn" data-arr="front">Bring Front</button>
          <button class="rib-btn" data-arr="back">Send Back</button>
          <button class="rib-btn" data-arr="flipH">Flip H</button>
          <button class="rib-btn" data-arr="rot90">Rotate 90°</button>
        </div><div class="ribbon-group-label">Arrange</div></div>`;
    } else if (tab === 'tabledesign' && hasTable) {
      html = `
        <div class="ribbon-group"><div class="ribbon-group-body">
          <label class="rib-row"><input type="checkbox" id="tb-hdr" ${sel0.headerRow !== false ? 'checked' : ''}> Header Row</label>
          <label class="rib-row" style="margin-left:8px"><input type="checkbox" id="tb-band" ${sel0.bandedRows !== false ? 'checked' : ''}> Banded Rows</label>
          <label class="rib-btn" style="margin-left:8px">Accent <input type="color" class="color-picker-native" id="tb-accent" value="${sel0.accentColor || '#4472C4'}"></label>
        </div><div class="ribbon-group-label">Table Style Options</div></div>
        <div class="ribbon-group"><div class="ribbon-group-body">
          <button class="rib-btn" data-act="tbAddRow">+ Row</button>
          <button class="rib-btn" data-act="tbDelRow">- Row</button>
          <button class="rib-btn" data-act="tbAddCol">+ Col</button>
          <button class="rib-btn" data-act="tbDelCol">- Col</button>
        </div><div class="ribbon-group-label">Rows & Columns</div></div>`;
    } else if (tab === 'chartdesign' && hasChart) {
      html = `
        <div class="ribbon-group"><div class="ribbon-group-body">
          <button class="rib-btn rib-btn-lg" data-act="openChartPane"><span class="rib-ico">📊</span><span>Edit Data & Type</span></button>
        </div><div class="ribbon-group-label">Chart Data</div></div>`;
    }

    panel.innerHTML = html;
  };

  // --- Right Task Panes ---
  WP.renderRightPane = function () {
    const pane = document.getElementById('right-pane');
    const titleEl = document.getElementById('right-pane-title');
    const bodyEl = document.getElementById('right-pane-body');
    if (!pane || !titleEl || !bodyEl) return;

    if (!WP.state.rightPane) {
      pane.classList.add('hidden');
      return;
    }
    pane.classList.remove('hidden');

    const slide = WP.getActiveSlide();
    const deck = WP.state.deck;
    const sel = WP.getSelectedElements();
    const el = sel[0];

    if (WP.state.rightPane === 'format') {
      titleEl.textContent = el ? `Format: ${el.name || el.type}` : 'Format Object';
      if (!el) {
        bodyEl.innerHTML = '<div style="color:var(--fg-muted)">Select an object on the slide to format its position, fill, border, shadow, glow, or image filters.</div>';
        return;
      }
      bodyEl.innerHTML = `
        <div class="prop-section">
          <div class="prop-title">Size & Position</div>
          <div class="prop-grid-2">
            <div class="prop-field"><label>X (px)</label><input type="number" data-prop="x" value="${el.x}"></div>
            <div class="prop-field"><label>Y (px)</label><input type="number" data-prop="y" value="${el.y}"></div>
            <div class="prop-field"><label>Width</label><input type="number" data-prop="w" value="${el.w}"></div>
            <div class="prop-field"><label>Height</label><input type="number" data-prop="h" value="${el.h}"></div>
            <div class="prop-field"><label>Rotation (°)</label><input type="number" data-prop="rotation" value="${el.rotation || 0}"></div>
            <div class="prop-field"><label>Opacity</label><input type="number" step="0.05" min="0.05" max="1" data-prop="opacity" value="${el.opacity ?? 1}"></div>
          </div>
          <div class="prop-field"><label>Name (used for Morph matching)</label><input type="text" data-prop="name" value="${esc(el.name || '')}"></div>
          <div class="prop-field"><label>Alt Text (Accessibility)</label><input type="text" data-prop="altText" value="${esc(el.altText || '')}"></div>
        </div>
        <div class="prop-section">
          <div class="prop-title">Fill & Line</div>
          <div class="prop-grid-2">
            <div class="prop-field"><label>Fill Type</label>
              <select data-prop="fillType">
                <option value="none" ${el.fillType === 'none' ? 'selected' : ''}>None</option>
                <option value="solid" ${el.fillType === 'solid' ? 'selected' : ''}>Solid</option>
                <option value="gradient" ${el.fillType === 'gradient' ? 'selected' : ''}>Gradient</option>
              </select>
            </div>
            <div class="prop-field"><label>Fill Color</label><input type="color" data-prop="fillColor" value="${el.fillColor?.startsWith('#') ? el.fillColor : '#4472C4'}"></div>
            <div class="prop-field"><label>Grad End</label><input type="color" data-prop="fillGradEnd" value="${el.fillGradEnd?.startsWith('#') ? el.fillGradEnd : '#1F3864'}"></div>
            <div class="prop-field"><label>Grad Angle</label><input type="number" data-prop="fillGradAngle" value="${el.fillGradAngle ?? 135}"></div>
            <div class="prop-field"><label>Stroke Color</label><input type="color" data-prop="strokeColor" value="${el.strokeColor?.startsWith('#') ? el.strokeColor : '#1F3864'}"></div>
            <div class="prop-field"><label>Stroke Width</label><input type="number" min="0" max="24" data-prop="strokeWidth" value="${el.strokeWidth || 0}"></div>
            <div class="prop-field"><label>Dash Style</label>
              <select data-prop="strokeDash">
                <option value="solid" ${el.strokeDash === 'solid' ? 'selected' : ''}>Solid</option>
                <option value="dashed" ${el.strokeDash === 'dashed' ? 'selected' : ''}>Dashed</option>
                <option value="dotted" ${el.strokeDash === 'dotted' ? 'selected' : ''}>Dotted</option>
              </select>
            </div>
            <div class="prop-field"><label>Corner Radius</label><input type="number" min="0" max="120" data-prop="borderRadius" value="${el.borderRadius || 0}"></div>
          </div>
        </div>
        <div class="prop-section">
          <div class="prop-title">Effects</div>
          <label class="prop-row"><span>Drop Shadow</span><input type="checkbox" id="fp-shadow" ${el.shadow?.enabled ? 'checked' : ''}></label>
          <label class="prop-row"><span>Outer Glow</span><input type="checkbox" id="fp-glow" ${el.glow?.enabled ? 'checked' : ''}></label>
          <div class="prop-field"><label>Soft Edge / Blur (px)</label><input type="number" min="0" max="20" data-prop="blur" value="${el.blur || 0}"></div>
        </div>
        ${el.type === 'image' ? `<div class="prop-section">
          <div class="prop-title">Picture Corrections</div>
          <div class="prop-field"><label>Fit</label><select data-prop="objectFit"><option value="cover" ${el.objectFit === 'cover' ? 'selected' : ''}>Fill / Cover</option><option value="contain" ${el.objectFit === 'contain' ? 'selected' : ''}>Contain</option></select></div>
          <div class="prop-field"><label>Brightness (${el.brightness || 100}%)</label><input type="range" min="30" max="200" data-prop="brightness" value="${el.brightness || 100}"></div>
          <div class="prop-field"><label>Contrast (${el.contrast || 100}%)</label><input type="range" min="30" max="200" data-prop="contrast" value="${el.contrast || 100}"></div>
          <div class="prop-field"><label>Grayscale (${el.grayscale || 0}%)</label><input type="range" min="0" max="100" data-prop="grayscale" value="${el.grayscale || 0}"></div>
          <div class="prop-field"><label>Sepia (${el.sepia || 0}%)</label><input type="range" min="0" max="100" data-prop="sepia" value="${el.sepia || 0}"></div>
        </div>` : ''}`;
    } else if (WP.state.rightPane === 'background') {
      titleEl.textContent = 'Format Background';
      const bg = slide.background || { type: 'theme', color: '#FFFFFF', gradStart: '#FFFFFF', gradEnd: '#DBEAFE', gradAngle: 135, pattern: 'dots' };
      bodyEl.innerHTML = `
        <div class="prop-section">
          <div class="prop-title">Fill</div>
          <div class="prop-field"><label>Background Type</label>
            <select id="bg-type">
              <option value="theme" ${bg.type === 'theme' ? 'selected' : ''}>Theme Default</option>
              <option value="solid" ${bg.type === 'solid' ? 'selected' : ''}>Solid Fill</option>
              <option value="gradient" ${bg.type === 'gradient' ? 'selected' : ''}>Gradient Fill</option>
              <option value="pattern" ${bg.type === 'pattern' ? 'selected' : ''}>Pattern Fill</option>
              <option value="image" ${bg.type === 'image' ? 'selected' : ''}>Picture Fill</option>
            </select>
          </div>
          <div class="prop-grid-2">
            <div class="prop-field"><label>Color / Start</label><input type="color" id="bg-col" value="${(bg.type === 'gradient' ? bg.gradStart : bg.color) || '#FFFFFF'}"></div>
            <div class="prop-field"><label>Grad End / Pattern</label><input type="color" id="bg-col2" value="${bg.gradEnd || '#DBEAFE'}"></div>
          </div>
          <div class="prop-field"><label>Gradient Angle</label><input type="number" id="bg-ang" value="${bg.gradAngle ?? 135}"></div>
          <div class="prop-field"><label>Pattern Style</label>
            <select id="bg-pat">
              <option value="dots" ${bg.pattern === 'dots' ? 'selected' : ''}>Dots</option>
              <option value="grid" ${bg.pattern === 'grid' ? 'selected' : ''}>Grid</option>
              <option value="stripes" ${bg.pattern === 'stripes' ? 'selected' : ''}>Diagonal Stripes</option>
            </select>
          </div>
          <button class="btn-secondary" id="bg-pick-img">Upload Background Picture</button>
          <button class="btn-primary" id="bg-apply-all">Apply to All Slides</button>
        </div>`;
    } else if (WP.state.rightPane === 'selection') {
      titleEl.textContent = 'Selection Pane';
      const list = WP.state.viewMode === 'master' ? deck.master.logoElements : slide.elements;
      bodyEl.innerHTML = `<div style="font-size:11px;color:var(--fg-muted)">Top-most layer is listed first. Toggle visibility or lock state.</div>` +
        list.slice().reverse().map(item => `
          <div class="prop-row" style="padding:6px;border:1px solid var(--border-light);border-radius:4px;background:${WP.state.selectedIds.includes(item.id) ? 'var(--ppt-accent-soft)' : 'var(--bg-surface-2)'}">
            <span style="cursor:pointer;flex:1;overflow:hidden;text-overflow:ellipsis;white-space:nowrap" data-sel-id="${item.id}">${esc(item.name || item.type)}</span>
            <button class="rib-btn" data-lock-id="${item.id}" title="Lock/Unlock">${item.locked ? '🔒' : '🔓'}</button>
            <button class="rib-btn" data-vis-id="${item.id}" title="Show/Hide">${item.visible === false ? '🙈' : '👁'}</button>
          </div>`).join('');
    } else if (WP.state.rightPane === 'animation') {
      titleEl.textContent = 'Animation Pane';
      const anims = slide.animations || [];
      bodyEl.innerHTML = anims.length ? anims.map((a, idx) => {
        const target = slide.elements.find(e => e.id === a.elementId);
        return `<div class="prop-section">
          <div class="prop-row"><b>${idx + 1}. ${esc(target?.name || 'Object')}</b><button class="rib-btn" data-del-anim="${a.id}">✕</button></div>
          <div style="font-size:11px;color:var(--fg-secondary)">Effect: <b>${a.effect}</b> (${a.category})</div>
          <div class="prop-grid-2">
            <div class="prop-field"><label>Start</label>
              <select data-anim-trig="${a.id}">
                <option value="onClick" ${a.trigger === 'onClick' ? 'selected' : ''}>On Click</option>
                <option value="withPrev" ${a.trigger === 'withPrev' ? 'selected' : ''}>With Previous</option>
                <option value="afterPrev" ${a.trigger === 'afterPrev' ? 'selected' : ''}>After Previous</option>
              </select>
            </div>
            <div class="prop-field"><label>Duration (s)</label><input type="number" step="0.1" min="0.1" max="5" data-anim-dur="${a.id}" value="${a.duration || 0.6}"></div>
          </div>
        </div>`;
      }).join('') : '<div style="color:var(--fg-muted)">Select an object on the slide and pick an effect from the Animations tab.</div>';
    } else if (WP.state.rightPane === 'comments') {
      titleEl.textContent = 'Comments';
      const cmts = slide.comments || [];
      bodyEl.innerHTML = `
        <div class="prop-section">
          <textarea id="new-comment-txt" rows="3" placeholder="Write a review comment for Slide ${WP.state.activeSlideIndex + 1}..." style="width:100%;padding:6px;border:1px solid var(--border-color);border-radius:4px;background:var(--bg-surface)"></textarea>
          <button class="btn-primary" id="btn-post-comment">Post Comment</button>
        </div>` + cmts.map(c => `
        <div class="prop-section" style="opacity:${c.resolved ? 0.6 : 1}">
          <div class="prop-row"><b>${esc(c.author)}</b><span style="font-size:10px;color:var(--fg-muted)">${c.time}</span></div>
          <div style="font-size:12px">${esc(c.text)}</div>
          <div class="prop-row">
            <button class="rib-btn" data-res-cmt="${c.id}">${c.resolved ? 'Reopen' : '✓ Resolve'}</button>
            <button class="rib-btn" data-del-cmt="${c.id}">Delete</button>
          </div>
        </div>`).join('');
    } else if (WP.state.rightPane === 'chart') {
      titleEl.textContent = 'Chart Data & Design';
      if (!el || el.type !== 'chart') {
        bodyEl.innerHTML = '<div style="color:var(--fg-muted)">Select a Chart to edit its type and dataset.</div>';
        return;
      }
      bodyEl.innerHTML = `
        <div class="prop-section">
          <div class="prop-field"><label>Chart Title</label><input type="text" id="ch-title" value="${esc(el.title || '')}"></div>
          <div class="prop-field"><label>Chart Type</label>
            <select id="ch-type">
              ${['column', 'bar', 'line', 'area', 'pie', 'doughnut', 'scatter'].map(ct => `<option value="${ct}" ${el.chartType === ct ? 'selected' : ''}>${ct.toUpperCase()}</option>`).join('')}
            </select>
          </div>
          <label class="prop-row"><span>Show Legend</span><input type="checkbox" id="ch-leg" ${el.showLegend !== false ? 'checked' : ''}></label>
          <label class="prop-row"><span>Show Data Values</span><input type="checkbox" id="ch-vals" ${el.showValues ? 'checked' : ''}></label>
          <div class="prop-field"><label>Categories (comma-separated)</label><input type="text" id="ch-cats" value="${esc((el.categories || []).join(', '))}"></div>
          <div class="prop-title">Series</div>
          ${(el.series || []).map((s, idx) => `
            <div class="prop-field" style="border-top:1px solid var(--border-light);padding-top:6px">
              <div class="prop-row"><input type="text" data-ser-name="${idx}" value="${esc(s.name)}" style="flex:1"><input type="color" data-ser-col="${idx}" value="${s.color || '#4472C4'}"></div>
              <input type="text" data-ser-vals="${idx}" value="${esc((s.values || []).join(', '))}" placeholder="10, 20, 30, 40">
            </div>`).join('')}
          <button class="btn-secondary" id="ch-add-ser">+ Add Series</button>
        </div>`;
    } else if (WP.state.rightPane === 'smartart') {
      titleEl.textContent = 'SmartArt Editor';
      if (!el || el.type !== 'smartart') {
        bodyEl.innerHTML = '<div style="color:var(--fg-muted)">Select a SmartArt diagram to customize it.</div>';
        return;
      }
      bodyEl.innerHTML = `
        <div class="prop-section">
          <div class="prop-field"><label>Diagram Layout</label>
            <select id="sa-type">
              ${['process', 'cycle', 'hierarchy', 'pyramid', 'matrix', 'timeline'].map(dt => `<option value="${dt}" ${el.diagramType === dt ? 'selected' : ''}>${dt.toUpperCase()}</option>`).join('')}
            </select>
          </div>
          ${(el.items || []).map((it, idx) => `
            <div class="prop-grid-2" style="border-top:1px solid var(--border-light);padding-top:6px">
              <input type="text" data-sa-title="${idx}" value="${esc(it.title)}" placeholder="Title">
              <input type="text" data-sa-desc="${idx}" value="${esc(it.desc || '')}" placeholder="Subtitle">
            </div>`).join('')}
          <div class="prop-row">
            <button class="btn-secondary" id="sa-add">+ Add Node</button>
            <button class="btn-secondary" id="sa-del">- Remove Node</button>
          </div>
        </div>`;
    }
  };

  // --- Backstage (File Tab) ---
  WP.openBackstage = function () {
    const ov = document.getElementById('backstage-overlay');
    if (!ov) return;
    ov.classList.remove('hidden');
    const deck = WP.state.deck;
    const recents = WP.getRecents();
    const content = document.getElementById('backstage-content');
    const totalWords = deck.slides.reduce((acc, s) => acc + s.elements.map(e => (e.html || '').replace(/<[^>]+>/g, '')).join(' ').split(/\s+/).filter(Boolean).length, 0);

    content.innerHTML = `
      <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:18px">
        <h2 style="margin:0">File & Templates</h2>
        <button class="btn-secondary" id="bs-close">← Back to Editor</button>
      </div>
      <h3>New from Template</h3>
      <div class="template-grid">
        ${WP.TEMPLATES.map(tpl => {
          const th = WP.getThemeById(tpl.themeId, 0);
          return `<div class="template-card" data-tpl="${tpl.id}">
            <div class="template-preview" style="background:${th.bg};display:flex;align-items:center;justify-content:center;color:${th.titleColor};font-weight:700;border-bottom:4px solid ${th.accent}">${esc(tpl.name)}</div>
            <div class="template-info">${esc(tpl.name)}</div>
          </div>`;
        }).join('')}
      </div>
      <h3 style="margin-top:24px">Open & Import</h3>
      <div style="display:flex;gap:10px;flex-wrap:wrap">
        <button class="btn-primary" id="bs-open-pptx">📂 Open PowerPoint (.pptx) or Project (.webpoint.json)</button>
      </div>
      <h3 style="margin-top:24px">Save & Export (100% Offline)</h3>
      <div style="display:flex;gap:10px;flex-wrap:wrap">
        <button class="btn-primary" id="bs-save-pptx">📊 Export Real PowerPoint (.pptx)</button>
        <button class="btn-secondary" id="bs-save-json">💾 Save Project (.webpoint.json)</button>
        <button class="btn-secondary" id="bs-save-html">🌐 Export Standalone Playable (.html)</button>
        <button class="btn-secondary" id="bs-save-png">🖼 Export Current Slide (.png)</button>
        <button class="btn-secondary" id="bs-save-svg">✒ Export Current Slide (.svg)</button>
        <button class="btn-secondary" id="bs-print-pdf">🖨 Print / Save as PDF</button>
      </div>
      <h3 style="margin-top:24px">Presentation Info</h3>
      <div class="prop-section" style="max-width:440px">
        <div><b>Title:</b> ${esc(deck.title)}</div>
        <div><b>Slides:</b> ${deck.slides.length}</div>
        <div><b>Dimensions:</b> ${deck.master.width} × ${deck.master.height} px</div>
        <div><b>Word Count:</b> ${totalWords} words</div>
      </div>
      ${recents.length ? `<h3 style="margin-top:24px">Recent Offline Presentations</h3>
        <div style="display:flex;flex-direction:column;gap:6px;max-width:520px">${recents.map(r =>
          `<div class="prop-row" style="padding:8px 12px;border:1px solid var(--border-color);border-radius:6px;cursor:pointer" data-recent="${r.id}">
            <span><b>${esc(r.title)}</b> (${r.slidesCount} slides)</span>
            <span style="font-size:11px;color:var(--fg-muted)">${new Date(r.updatedAt).toLocaleString()}</span>
          </div>`).join('')}</div>` : ''}`;
  };

  WP.openModal = function (title, bodyHTML, footerHTML = '') {
    const bd = document.getElementById('modal-backdrop');
    document.getElementById('modal-title').textContent = title;
    document.getElementById('modal-body').innerHTML = bodyHTML;
    document.getElementById('modal-footer').innerHTML = footerHTML || '<button class="btn-secondary" id="modal-close-btn">Close</button>';
    bd.classList.remove('hidden');
  };
  WP.closeModal = function () {
    document.getElementById('modal-backdrop')?.classList.add('hidden');
  };
})(window);
