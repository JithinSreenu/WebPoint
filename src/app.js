// WebPoint — Application Bootstrap, Event Wiring, Modals, Drag-Drop & Keyboard Shortcuts
(function (global) {
  'use strict';
  const WP = (global.WP = global.WP || {});

  function esc(s) {
    return String(s ?? '').replace(/[&<>"]/g, m => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[m]));
  }

  WP.renderAll = function () {
    const deck = WP.state.deck;
    if (!deck) return;
    document.getElementById('doc-title-input').value = deck.title || 'Presentation1';
    document.body.classList.toggle('theme-dark', !!WP.state.darkMode);
    const dtBtn = document.getElementById('btn-dark-toggle');
    if (dtBtn) dtBtn.textContent = WP.state.darkMode ? '☀ Light' : '🌙 Dark';

    const isSorter = WP.state.viewMode === 'sorter';
    document.getElementById('left-pane').classList.toggle('hidden', isSorter || WP.state.viewMode === 'master');
    document.getElementById('canvas-area-wrap').classList.toggle('hidden', isSorter);
    document.getElementById('sorter-view').classList.toggle('hidden', !isSorter);
    document.getElementById('notes-pane').classList.toggle('hidden', !WP.state.showNotes || isSorter || WP.state.viewMode === 'master');

    const lph = document.getElementById('left-pane-header');
    if (lph) lph.querySelector('span').textContent = WP.state.viewMode === 'outline' ? 'OUTLINE' : 'SLIDES';

    WP.renderRibbon();
    if (isSorter) {
      WP.renderSorterView();
    } else {
      WP.renderThumbnails();
      WP.renderStage();
    }
    WP.renderRightPane();

    // Status bar
    const sc = document.getElementById('status-slide-count');
    if (sc) sc.textContent = `Slide ${WP.state.activeSlideIndex + 1} of ${deck.slides.length}`;
    document.getElementById('btn-undo').disabled = WP.state.historyIndex <= 0;
    document.getElementById('btn-redo').disabled = WP.state.historyIndex >= WP.state.history.length - 1;
    document.querySelectorAll('[data-status-view]').forEach(b => b.classList.toggle('active', b.dataset.statusView === WP.state.viewMode));
  };

  function pickLocalFile(accept, asDataURL, cb) {
    const inp = document.createElement('input');
    inp.type = 'file';
    inp.accept = accept;
    inp.onchange = () => {
      const f = inp.files && inp.files[0];
      if (!f) return;
      const r = new FileReader();
      r.onload = () => cb(r.result, f);
      if (asDataURL) r.readAsDataURL(f);
      else r.readAsArrayBuffer(f);
    };
    inp.click();
  }

  function applyThemeToDeck(themeId, variantIdx) {
    const d = WP.state.deck;
    const oldTheme = WP.getThemeById(d.master.themeId, d.master.variantIdx);
    d.master.themeId = themeId;
    d.master.variantIdx = variantIdx;
    const t = WP.getThemeById(themeId, variantIdx);
    d.master.titleFont = t.titleFont;
    d.master.bodyFont = t.bodyFont;
    d.slides.forEach(s => {
      if (s.background?.type === 'theme') {
        s.background.color = t.bg;
        s.background.gradStart = t.bg;
        s.background.gradEnd = t.bgEnd || t.bg;
      }
      s.elements.forEach(el => {
        if (el.type === 'text') {
          if (el.color === oldTheme.titleColor) el.color = t.titleColor;
          else if (el.color === oldTheme.bodyColor) el.color = t.bodyColor;
          else if (el.color === oldTheme.mutedColor) el.color = t.mutedColor;
        }
      });
    });
    WP.pushHistory('Apply Theme');
    WP.renderAll();
  }

  function openFindReplaceModal() {
    WP.openModal('Find and Replace', `
      <div class="prop-section">
        <div class="prop-field"><label>Find text across all slides</label><input type="text" id="fr-find" placeholder="Search text..."></div>
        <div class="prop-field"><label>Replace with</label><input type="text" id="fr-repl" placeholder="Replacement text..."></div>
        <label class="prop-row"><span>Match case</span><input type="checkbox" id="fr-case"></label>
        <div id="fr-results" style="font-size:12px;color:var(--fg-secondary);max-height:160px;overflow-y:auto"></div>
      </div>`, `
      <button class="btn-secondary" id="fr-btn-find">Find All</button>
      <button class="btn-primary" id="fr-btn-replace">Replace All</button>
      <button class="btn-secondary" id="modal-close-btn">Close</button>`);
  }

  function openA11yModal() {
    const deck = WP.state.deck;
    const issues = [];
    deck.slides.forEach((s, idx) => {
      const hasTitle = s.elements.some(e => e.name?.toLowerCase().includes('title') && (e.html || '').replace(/<[^>]+>/g, '').trim());
      if (!hasTitle) issues.push(`Slide ${idx + 1}: Missing slide title.`);
      s.elements.forEach(e => {
        if (e.type === 'image' && !e.altText) {
          issues.push(`Slide ${idx + 1}: Image "${e.name || 'Picture'}" is missing Alt Text.`);
        }
      });
    });
    WP.openModal('Accessibility & Deck Check', issues.length
      ? `<div><b>${issues.length} suggestion(s) found:</b><ul>${issues.map(i => `<li>${esc(i)}</li>`).join('')}</ul></div>`
      : '<div style="color:#107C10;font-weight:700">✓ No accessibility issues found! All slides have titles and images have alt text.</div>');
  }

  function openHeaderFooterModal() {
    const m = WP.state.deck.master;
    WP.openModal('Header & Footer (Slide Master)', `
      <div class="prop-section">
        <label class="prop-row"><span>Show Date</span><input type="checkbox" id="hf-date" ${m.showDate ? 'checked' : ''}></label>
        <label class="prop-row"><span>Show Slide Number</span><input type="checkbox" id="hf-num" ${m.showSlideNumber ? 'checked' : ''}></label>
        <div class="prop-field"><label>Footer Text</label><input type="text" id="hf-txt" value="${esc(m.footerText || '')}" placeholder="e.g. Confidential • Company Name"></div>
      </div>`, `
      <button class="btn-primary" id="hf-apply">Apply to All Slides</button>
      <button class="btn-secondary" id="modal-close-btn">Cancel</button>`);
  }

  function openHyperlinkModal() {
    const sel = WP.getSelectedElements()[0];
    if (!sel) return;
    const hl = sel.hyperlink || { type: 'next', value: '' };
    WP.openModal('Insert Link / Action', `
      <div class="prop-section">
        <div class="prop-field"><label>Action / Link Target</label>
          <select id="hl-type">
            <option value="none" ${!sel.hyperlink ? 'selected' : ''}>None</option>
            <option value="next" ${hl.type === 'next' ? 'selected' : ''}>Next Slide</option>
            <option value="prev" ${hl.type === 'prev' ? 'selected' : ''}>Previous Slide</option>
            <option value="first" ${hl.type === 'first' ? 'selected' : ''}>First Slide</option>
            <option value="last" ${hl.type === 'last' ? 'selected' : ''}>Last Slide</option>
            <option value="slide" ${hl.type === 'slide' ? 'selected' : ''}>Specific Slide Number</option>
            <option value="url" ${hl.type === 'url' ? 'selected' : ''}>Web URL (https://...)</option>
          </select>
        </div>
        <div class="prop-field"><label>Target Slide # or URL</label><input type="text" id="hl-val" value="${esc(hl.value || '')}" placeholder="e.g. 3 or https://example.com"></div>
      </div>`, `
      <button class="btn-primary" id="hl-save">Save Link</button>
      <button class="btn-secondary" id="modal-close-btn">Cancel</button>`);
  }

  function handleAction(act, anchorEl) {
    const deck = WP.state.deck;
    const slide = WP.getActiveSlide();
    const sel = WP.getSelectedElements();
    const sel0 = sel[0];

    switch (act) {
      case 'copy': WP.copySelected(); break;
      case 'cut': WP.cutSelected(); break;
      case 'paste': WP.pasteClipboard(); break;
      case 'formatPainter':
        if (sel0) {
          WP.state.formatPainter = WP.deepClone(sel0);
          WP.toast('Format Painter active — click target object');
          WP.renderRibbon();
        }
        break;
      case 'newSlideMenu': {
        const pop = WP.openPopover(anchorEl, `<div class="layout-grid-picker">${WP.LAYOUTS.map(l =>
          `<div class="layout-pick-card" data-new-layout="${l.id}">
            <div style="width:76px;height:44px;border:1px solid var(--border-color);background:var(--bg-surface);display:flex;align-items:center;justify-content:center;font-size:9px;color:var(--fg-muted)">${l.name.split(' ')[0]}</div>
            <span>${l.name}</span>
          </div>`).join('')}</div>`, 360);
        pop.addEventListener('click', ev => {
          const card = ev.target.closest('[data-new-layout]');
          if (card) { WP.closePopovers(); WP.addNewSlide(card.dataset.newLayout); }
        });
        break;
      }
      case 'layoutMenu': {
        const pop = WP.openPopover(anchorEl, `<div class="layout-grid-picker">${WP.LAYOUTS.map(l =>
          `<div class="layout-pick-card" data-set-layout="${l.id}"><span>${l.name}</span></div>`).join('')}</div>`, 350);
        pop.addEventListener('click', ev => {
          const card = ev.target.closest('[data-set-layout]');
          if (card) {
            WP.closePopovers();
            const theme = WP.getThemeById(deck.master.themeId, deck.master.variantIdx);
            slide.layout = card.dataset.setLayout;
            slide.elements = WP.buildLayoutElements(card.dataset.setLayout, deck.master.width, deck.master.height, theme);
            WP.pushHistory('Change Layout');
            WP.renderAll();
          }
        });
        break;
      }
      case 'dupSlide': WP.duplicateSlide(); break;
      case 'delSlide': WP.deleteSlide(); break;
      case 'fontUp':
        sel.forEach(e => { e.fontSize = Math.min(180, (e.fontSize || 22) + 2); });
        WP.pushHistory('Font Size'); WP.renderAll();
        break;
      case 'fontDown':
        sel.forEach(e => { e.fontSize = Math.max(8, (e.fontSize || 22) - 2); });
        WP.pushHistory('Font Size'); WP.renderAll();
        break;
      case 'textShadow':
        sel.forEach(e => { e.textShadow = !e.textShadow; });
        WP.pushHistory('Text Shadow'); WP.renderAll();
        break;
      case 'caseMenu': {
        const pop = WP.openPopover(anchorEl, `
          <button class="menu-item" data-case="sentence">Sentence case.</button>
          <button class="menu-item" data-case="lower">lowercase</button>
          <button class="menu-item" data-case="upper">UPPERCASE</button>
          <button class="menu-item" data-case="title">Capitalize Each Word</button>
          <button class="menu-item" data-case="toggle">tOGGLE cASE</button>`);
        pop.addEventListener('click', ev => {
          const b = ev.target.closest('[data-case]');
          if (b) { WP.closePopovers(); WP.changeTextCase(b.dataset.case); }
        });
        break;
      }
      case 'colsToggle':
        sel.forEach(e => { e.columns = ((e.columns || 1) % 3) + 1; });
        WP.pushHistory('Columns'); WP.renderAll();
        break;
      case 'lineHeightMenu': {
        const pop = WP.openPopover(anchorEl, [1.0, 1.15, 1.3, 1.5, 2.0, 2.5].map(v => `<button class="menu-item" data-lh="${v}">${v}x Line Spacing</button>`).join(''));
        pop.addEventListener('click', ev => {
          const b = ev.target.closest('[data-lh]');
          if (b) { WP.closePopovers(); sel.forEach(e => { e.lineHeight = parseFloat(b.dataset.lh); }); WP.pushHistory('Line Spacing'); WP.renderAll(); }
        });
        break;
      }
      case 'valignMenu': {
        const pop = WP.openPopover(anchorEl, ['top', 'middle', 'bottom'].map(v => `<button class="menu-item" data-va="${v}">Align ${v}</button>`).join(''));
        pop.addEventListener('click', ev => {
          const b = ev.target.closest('[data-va]');
          if (b) { WP.closePopovers(); sel.forEach(e => { e.valign = b.dataset.va; }); WP.pushHistory('Vertical Align'); WP.renderAll(); }
        });
        break;
      }
      case 'insertText': {
        const theme = WP.getThemeById(deck.master.themeId, deck.master.variantIdx);
        const created = WP.insertElement({
          type: 'text', name: 'Text Box', x: 180, y: 180, w: 420, h: 110,
          color: theme.bodyColor, fontFamily: theme.bodyFont, fontSize: 24,
          html: '<p>Type your text here</p>'
        });
        if (created) { WP.state.editingId = created.id; WP.renderStage(); }
        break;
      }
      case 'shapesMenu': {
        const pop = WP.openPopover(anchorEl, `<div class="shapes-grid-picker">${WP.SHAPES.map(sh =>
          `<button class="shape-pick-btn" data-shape-id="${sh.id}" title="${sh.name}">${WP.renderShapeSVG({ id: 'p_' + sh.id, shapeType: sh.id, fillType: 'solid', fillColor: '#4472C4', strokeColor: '#1F3864', strokeWidth: 1.5 }, 26, 26, 'pick')}</button>`
        ).join('')}</div>`, 244);
        pop.addEventListener('click', ev => {
          const b = ev.target.closest('[data-shape-id]');
          if (b) {
            WP.closePopovers();
            const theme = WP.getThemeById(deck.master.themeId, deck.master.variantIdx);
            const sid = b.dataset.shapeId;
            const isLine = sid.startsWith('line');
            WP.insertElement({
              type: 'shape', shapeType: sid, name: sid,
              x: 240, y: 200, w: isLine ? 280 : 200, h: isLine ? 40 : 140,
              fillType: isLine ? 'none' : 'solid', fillColor: theme.accent,
              strokeColor: isLine ? theme.accent : '#1F3864', strokeWidth: isLine ? 4 : 2,
              color: '#FFFFFF', align: 'center', valign: 'middle', html: ''
            });
          }
        });
        break;
      }
      case 'iconsMenu': {
        const pop = WP.openPopover(anchorEl, `<div class="shapes-grid-picker">${WP.ICONS.map(ic =>
          `<button class="shape-pick-btn" data-icon-id="${ic.id}" title="${ic.name}">${WP.renderIconSVG({ iconId: ic.id, color: '#C43E1C' })}</button>`
        ).join('')}</div>`, 244);
        pop.addEventListener('click', ev => {
          const b = ev.target.closest('[data-icon-id]');
          if (b) {
            WP.closePopovers();
            const theme = WP.getThemeById(deck.master.themeId, deck.master.variantIdx);
            WP.insertElement({ type: 'icon', iconId: b.dataset.iconId, name: 'Icon: ' + b.dataset.iconId, x: 300, y: 220, w: 96, h: 96, color: theme.accent, strokeWidth: 2, html: '' });
          }
        });
        break;
      }
      case 'tableMenu': {
        let cellsHtml = '';
        for (let r = 1; r <= 6; r++) for (let c = 1; c <= 6; c++) {
          cellsHtml += `<div data-tr="${r}" data-tc="${c}" style="width:24px;height:20px;border:1px solid var(--border-color);cursor:pointer;background:var(--bg-surface-2)" title="${r} × ${c} Table"></div>`;
        }
        const pop = WP.openPopover(anchorEl, `<div style="font-size:11px;margin-bottom:4px;font-weight:600">Insert Table (click size)</div><div style="display:grid;grid-template-columns:repeat(6,24px);gap:3px">${cellsHtml}</div>`, 180);
        pop.addEventListener('click', ev => {
          const cell = ev.target.closest('[data-tr]');
          if (cell) {
            WP.closePopovers();
            const rows = parseInt(cell.dataset.tr, 10), cols = parseInt(cell.dataset.tc, 10);
            const theme = WP.getThemeById(deck.master.themeId, deck.master.variantIdx);
            const matrix = Array.from({ length: rows }, (_, ri) => Array.from({ length: cols }, (_, ci) => ({
              html: ri === 0 ? `Header ${ci + 1}` : ''
            })));
            WP.insertElement({ type: 'table', name: `Table ${rows}x${cols}`, x: 140, y: 160, w: 720, h: rows * 52, cells: matrix, headerRow: true, bandedRows: true, accentColor: theme.accent, fontSize: 16 });
          }
        });
        break;
      }
      case 'insertImage':
        pickLocalFile('image/*', true, (dataUrl, f) => {
          const img = new Image();
          img.onload = () => {
            const maxW = 540, ratio = img.width / Math.max(1, img.height);
            const w = Math.min(maxW, img.width), h = Math.round(w / ratio);
            WP.insertElement({ type: 'image', name: f.name, src: dataUrl, x: 180, y: 140, w, h, html: '' });
          };
          img.src = dataUrl;
        });
        break;
      case 'insertVideo':
        pickLocalFile('video/*', true, (dataUrl, f) => {
          WP.insertElement({ type: 'media', mediaType: 'video', name: f.name, src: dataUrl, x: 200, y: 150, w: 560, h: 320, html: '' });
        });
        break;
      case 'insertAudio':
        pickLocalFile('audio/*', true, (dataUrl, f) => {
          WP.insertElement({ type: 'media', mediaType: 'audio', name: f.name, src: dataUrl, x: 240, y: 260, w: 380, h: 72, html: '' });
        });
        break;
      case 'insertChart': {
        const theme = WP.getThemeById(deck.master.themeId, deck.master.variantIdx);
        WP.insertElement({
          type: 'chart', name: 'Chart', chartType: 'column', title: 'Quarterly Performance',
          x: 160, y: 150, w: 620, h: 380, showLegend: true, showValues: true,
          categories: ['Q1', 'Q2', 'Q3', 'Q4'],
          series: [
            { name: '2025', color: theme.palette[0], values: [24, 38, 45, 62] },
            { name: '2026', color: theme.palette[1], values: [32, 49, 61, 84] }
          ]
        });
        WP.state.rightPane = 'chart';
        WP.renderRightPane();
        break;
      }
      case 'insertSmartArt': {
        const theme = WP.getThemeById(deck.master.themeId, deck.master.variantIdx);
        WP.insertElement({
          type: 'smartart', name: 'SmartArt', diagramType: 'process',
          x: 150, y: 180, w: 720, h: 300,
          items: [
            { title: 'Discover', desc: 'Research & Goals', color: theme.palette[0] },
            { title: 'Design', desc: 'Prototype & Test', color: theme.palette[1] },
            { title: 'Deliver', desc: 'Launch & Scale', color: theme.palette[2] }
          ]
        });
        WP.state.rightPane = 'smartart';
        WP.renderRightPane();
        break;
      }
      case 'wordArtMenu': {
        const presets = [
          { name: 'Coral Bold', color: '#C43E1C', css: 'font-weight:900;text-shadow:3px 3px 0 #F4B9A5;' },
          { name: 'Gold 3D', color: '#D97706', css: 'font-weight:900;text-shadow:2px 2px 0 #78350F,4px 4px 10px rgba(0,0,0,0.35);' },
          { name: 'Ocean Neon', color: '#0284C7', css: 'font-weight:800;text-shadow:0 0 14px rgba(56,189,248,0.85);' },
          { name: 'Dark Outline', color: '#FFFFFF', css: 'font-weight:900;-webkit-text-stroke:2px #1E293B;text-shadow:3px 4px 8px rgba(0,0,0,0.4);' }
        ];
        const pop = WP.openPopover(anchorEl, presets.map((p, idx) =>
          `<button class="menu-item" data-wa="${idx}"><span style="font-size:18px;color:${p.color};${p.css}">${p.name}</span></button>`).join(''));
        pop.addEventListener('click', ev => {
          const b = ev.target.closest('[data-wa]');
          if (b) {
            WP.closePopovers();
            const p = presets[parseInt(b.dataset.wa, 10)];
            WP.insertElement({ type: 'wordart', name: 'WordArt', x: 200, y: 200, w: 480, h: 110, fontSize: 52, color: p.color, wordArtCss: p.css, align: 'center', valign: 'middle', html: '<p>WordArt Title</p>' });
          }
        });
        break;
      }
      case 'symbolsMenu': {
        const pop = WP.openPopover(anchorEl, `<div class="shapes-grid-picker">${WP.SYMBOLS.map(s =>
          `<button class="shape-pick-btn" data-sym="${esc(s)}" style="font-size:16px">${s}</button>`).join('')}</div>`, 244);
        pop.addEventListener('click', ev => {
          const b = ev.target.closest('[data-sym]');
          if (b) {
            WP.closePopovers();
            const sym = b.dataset.sym;
            if (sel0 && (sel0.type === 'text' || sel0.type === 'shape')) {
              sel0.html = (sel0.html || '') + sym;
              WP.pushHistory('Insert Symbol');
              WP.renderAll();
            } else {
              WP.insertElement({ type: 'text', name: 'Symbol', x: 300, y: 240, w: 120, h: 90, fontSize: 48, align: 'center', valign: 'middle', html: `<p>${sym}</p>` });
            }
          }
        });
        break;
      }
      case 'arrangeMenu': {
        const pop = WP.openPopover(anchorEl, `
          <button class="menu-item" data-arr="front">Bring to Front</button>
          <button class="menu-item" data-arr="forward">Bring Forward</button>
          <button class="menu-item" data-arr="backward">Send Backward</button>
          <button class="menu-item" data-arr="back">Send to Back</button>
          <div class="menu-sep"></div>
          <button class="menu-item" data-arr="group">Group Objects <span class="menu-shortcut">Ctrl+G</span></button>
          <button class="menu-item" data-arr="ungroup">Ungroup <span class="menu-shortcut">Ctrl+Shift+G</span></button>
          <div class="menu-sep"></div>
          <button class="menu-item" data-arr="alignLeft">Align Left</button>
          <button class="menu-item" data-arr="alignCenter">Align Center</button>
          <button class="menu-item" data-arr="alignRight">Align Right</button>
          <button class="menu-item" data-arr="alignTop">Align Top</button>
          <button class="menu-item" data-arr="alignMiddle">Align Middle</button>
          <button class="menu-item" data-arr="alignBottom">Align Bottom</button>
          <button class="menu-item" data-arr="distH">Distribute Horizontally</button>
          <button class="menu-item" data-arr="distV">Distribute Vertically</button>
          <div class="menu-sep"></div>
          <button class="menu-item" data-arr="rot90">Rotate 90°</button>
          <button class="menu-item" data-arr="flipH">Flip Horizontal</button>
          <button class="menu-item" data-arr="flipV">Flip Vertical</button>`);
        pop.addEventListener('click', ev => {
          const b = ev.target.closest('[data-arr]');
          if (b) { WP.closePopovers(); WP.arrangeSelected(b.dataset.arr); }
        });
        break;
      }
      case 'slideSizeMenu': {
        const pop = WP.openPopover(anchorEl, Object.entries(WP.SLIDE_SIZES).map(([k, v]) =>
          `<button class="menu-item" data-ssize="${k}">${v.label} (${v.width}×${v.height})</button>`).join(''));
        pop.addEventListener('click', ev => {
          const b = ev.target.closest('[data-ssize]');
          if (b) {
            WP.closePopovers();
            const sz = WP.SLIDE_SIZES[b.dataset.ssize];
            deck.master.slideSize = b.dataset.ssize;
            deck.master.width = sz.width;
            deck.master.height = sz.height;
            WP.pushHistory('Slide Size');
            WP.renderAll();
          }
        });
        break;
      }
      case 'openFormatPane': WP.state.rightPane = 'format'; WP.renderRightPane(); break;
      case 'openBgPane': WP.state.rightPane = 'background'; WP.renderRightPane(); break;
      case 'openChartPane': WP.state.rightPane = 'chart'; WP.renderRightPane(); break;
      case 'toggleSelectionPane': WP.state.rightPane = WP.state.rightPane === 'selection' ? null : 'selection'; WP.renderAll(); break;
      case 'toggleAnimPane': WP.state.rightPane = WP.state.rightPane === 'animation' ? null : 'animation'; WP.renderAll(); break;
      case 'toggleCommentsPane': WP.state.rightPane = WP.state.rightPane === 'comments' ? null : 'comments'; WP.renderAll(); break;
      case 'addCommentQuick': WP.state.rightPane = 'comments'; WP.renderAll(); document.getElementById('new-comment-txt')?.focus(); break;
      case 'openFind': openFindReplaceModal(); break;
      case 'selectAll': WP.state.selectedIds = slide.elements.map(e => e.id); WP.renderStage(); break;
      case 'clearInk':
        slide.elements = slide.elements.filter(e => e.type !== 'ink');
        WP.pushHistory('Clear Ink'); WP.renderAll();
        break;
      case 'previewTransition': WP.previewSlideTransition(); break;
      case 'applyTransAll':
        deck.slides.forEach(s => { s.transition = WP.deepClone(slide.transition); });
        WP.pushHistory('Apply Transition All'); WP.renderAll(); WP.toast('Transition applied to all slides');
        break;
      case 'previewAnims': WP.previewSlideAnimations(); break;
      case 'clearSlideAnims': slide.animations = []; WP.pushHistory('Clear Animations'); WP.renderAll(); break;
      case 'playFromStart': WP.startSlideShow({ startCurrent: false }); break;
      case 'playFromCurrent': WP.startSlideShow({ startCurrent: true }); break;
      case 'playPresenter': WP.startSlideShow({ startCurrent: true, presenter: true }); break;
      case 'rehearseTimings': WP.startSlideShow({ startCurrent: false, rehearse: true }); break;
      case 'recordVideo': WP.recordPresentationVideo(); break;
      case 'toggleHideSlide': slide.hidden = !slide.hidden; WP.pushHistory('Hide Slide'); WP.renderAll(); break;
      case 'runA11y': openA11yModal(); break;
      case 'deckStats': {
        const words = deck.slides.reduce((a, s) => a + s.elements.map(e => (e.html || '').replace(/<[^>]+>/g, '')).join(' ').split(/\s+/).filter(Boolean).length, 0);
        WP.openModal('Presentation Statistics', `
          <div class="prop-section">
            <div><b>Slides:</b> ${deck.slides.length} (${deck.slides.filter(s => s.hidden).length} hidden)</div>
            <div><b>Total Objects:</b> ${deck.slides.reduce((a, s) => a + s.elements.length, 0)}</div>
            <div><b>Total Words:</b> ${words}</div>
            <div><b>Animations:</b> ${deck.slides.reduce((a, s) => a + (s.animations?.length || 0), 0)}</div>
            <div><b>Comments:</b> ${deck.slides.reduce((a, s) => a + (s.comments?.length || 0), 0)}</div>
          </div>`);
        break;
      }
      case 'toggleNotes': WP.state.showNotes = !WP.state.showNotes; WP.renderAll(); break;
      case 'zoomFit': WP.state.zoom = 'fit'; WP.renderStage(); break;
      case 'toggleDarkMode':
        WP.state.darkMode = !WP.state.darkMode;
        WP.saveDarkPref(WP.state.darkMode);
        WP.renderAll();
        break;
      case 'toggleShadow':
        sel.forEach(e => { e.shadow = Object.assign({}, e.shadow, { enabled: !(e.shadow && e.shadow.enabled) }); });
        WP.pushHistory('Shadow'); WP.renderAll();
        break;
      case 'toggleGlow':
        sel.forEach(e => { e.glow = Object.assign({}, e.glow, { enabled: !(e.glow && e.glow.enabled) }); });
        WP.pushHistory('Glow'); WP.renderAll();
        break;
      case 'tbAddRow':
        if (sel0?.type === 'table') { sel0.cells.push(sel0.cells[0].map(() => ({ html: '' }))); sel0.h += 44; WP.pushHistory('Add Row'); WP.renderAll(); }
        break;
      case 'tbDelRow':
        if (sel0?.type === 'table' && sel0.cells.length > 1) { sel0.cells.pop(); WP.pushHistory('Delete Row'); WP.renderAll(); }
        break;
      case 'tbAddCol':
        if (sel0?.type === 'table') { sel0.cells.forEach((r, idx) => r.push({ html: idx === 0 ? 'Col' : '' })); WP.pushHistory('Add Col'); WP.renderAll(); }
        break;
      case 'tbDelCol':
        if (sel0?.type === 'table' && sel0.cells[0].length > 1) { sel0.cells.forEach(r => r.pop()); WP.pushHistory('Delete Col'); WP.renderAll(); }
        break;
      case 'headerFooterModal': openHeaderFooterModal(); break;
      case 'hyperlinkModal': openHyperlinkModal(); break;
      case 'toggleCropMode':
        if (sel0?.type === 'image') { WP.state.cropMode = !WP.state.cropMode; WP.renderAll(); }
        break;
      case 'resetCrop':
        if (sel0?.type === 'image') {
          sel.forEach(el => { if (el.type === 'image') el.crop = { top: 0, right: 0, bottom: 0, left: 0 }; });
          WP.state.cropMode = false;
          WP.pushHistory('Reset Crop'); WP.renderAll();
        }
        break;
      case 'mergeShapesMenu': {
        const shapes = sel.filter(e => e.type === 'shape');
        if (shapes.length < 2) { WP.toast('Select at least 2 shapes to merge'); break; }
        const body = WP.openModal('Merge Shapes', `
          <p style="font-size:12px;color:var(--fg-secondary);margin-bottom:10px">Choose a boolean operation for the ${shapes.length} selected shapes (first selected shape sets the base style &amp; subtract base):</p>
          <div style="display:grid;grid-template-columns:1fr 1fr;gap:8px">
            <button class="btn-secondary" data-merge-op="union">Union (Combine Outline)</button>
            <button class="btn-secondary" data-merge-op="combine">Combine (XOR Overlap)</button>
            <button class="btn-secondary" data-merge-op="intersect">Intersect (Overlap Only)</button>
            <button class="btn-secondary" data-merge-op="subtract">Subtract (Cut Out Top Shapes)</button>
          </div>
        `, '<button class="btn-secondary" id="modal-close-btn">Cancel</button>');
        body.onclick = (ev) => {
          const btn = ev.target.closest('[data-merge-op]');
          if (!btn) return;
          WP.mergeSelectedShapes(btn.dataset.mergeOp);
          WP.closeModal();
        };
        break;
      }
      case 'uploadPptxTpl': WP.openUploadTemplateWizard(); break;
      case 'csvToImage': WP.openCsvToImageModal(); break;
      case 'textToSmartArt': {
        if (!sel0 || sel0.type !== 'text') break;
        const theme = WP.getThemeById(deck.master.themeId, deck.master.variantIdx);
        const lines = (sel0.html || '').replace(/<\/(p|div|li)>/gi, '\n').replace(/<[^>]+>/g, '').split(/\n+/).map(s => s.trim()).filter(Boolean);
        const items = (lines.length ? lines : ['Step 1', 'Step 2', 'Step 3']).slice(0, 6).map((l, i) => ({
          title: l.slice(0, 26), desc: l.length > 26 ? l.slice(26, 54) : '', color: theme.palette[i % theme.palette.length]
        }));
        sel0.type = 'smartart';
        sel0.diagramType = 'process';
        sel0.name = 'SmartArt';
        sel0.items = items;
        sel0.w = Math.max(480, sel0.w);
        sel0.h = Math.max(220, sel0.h);
        WP.state.rightPane = 'smartart';
        WP.pushHistory('Convert to SmartArt');
        WP.renderAll();
        break;
      }
      case 'eyedropperFill': {
        if (typeof window.EyeDropper === 'undefined') {
          WP.toast('Use the color picker in Format Pane (EyeDropper API unavailable)');
          break;
        }
        new window.EyeDropper().open().then(res => {
          if (sel0) {
            if (sel0.fillType === 'none' && sel0.type === 'shape') sel0.fillType = 'solid';
            if (sel0.type === 'text') sel0.color = res.sRGBHex;
            else sel0.fillColor = res.sRGBHex;
            WP.pushHistory('Eyedropper Color');
            WP.renderAll();
          }
        }).catch(() => {});
        break;
      }
      case 'recordNarration': {
        if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) {
          WP.toast('Microphone access not available in this context');
          break;
        }
        WP.openModal('Record Slide Voiceover Narration', `
          <div style="text-align:center;padding:16px">
            <p>Record audio narration directly onto <b>Slide ${WP.state.activeSlideIndex + 1}</b>.</p>
            <div id="nar-status" style="font-weight:700;margin:12px 0">Ready to record</div>
            <button class="btn-primary" id="nar-start">🎙 Start Recording</button>
            <button class="btn-secondary" id="nar-stop" disabled>⏹ Stop &amp; Insert Audio</button>
          </div>`);
        let rec = null, stream = null;
        const chunks = [];
        document.getElementById('nar-start').onclick = async () => {
          try {
            stream = await navigator.mediaDevices.getUserMedia({ audio: true });
            rec = new MediaRecorder(stream);
            rec.ondataavailable = e => { if (e.data.size) chunks.push(e.data); };
            rec.onstop = () => {
              stream.getTracks().forEach(t => t.stop());
              const blob = new Blob(chunks, { type: 'audio/webm' });
              const fr = new FileReader();
              fr.onload = () => {
                WP.closeModal();
                WP.insertElement({ type: 'media', mediaType: 'audio', name: 'Slide Narration', src: fr.result, x: 40, y: deck.master.height - 90, w: 320, h: 60, html: '' });
              };
              fr.readAsDataURL(blob);
            };
            rec.start();
            document.getElementById('nar-status').textContent = '🔴 Recording...';
            document.getElementById('nar-start').disabled = true;
            document.getElementById('nar-stop').disabled = false;
          } catch (err) {
            document.getElementById('nar-status').textContent = 'Mic error: ' + err.message;
          }
        };
        document.getElementById('nar-stop').onclick = () => { if (rec && rec.state === 'recording') rec.stop(); };
        break;
      }
      case 'brandKitModal': {
        const kit = WP.getBrandKit();
        WP.openModal('Brand Kit (Canva / Pitch Style)', `
          <div class="prop-section">
            <div class="prop-grid-2">
              <div class="prop-field"><label>Brand Name</label><input type="text" id="bk-name" value="${esc(kit.name)}"></div>
              <div class="prop-field"><label>Primary Accent</label><input type="color" id="bk-prim" value="${kit.primary}"></div>
              <div class="prop-field"><label>Secondary Dark</label><input type="color" id="bk-sec" value="${kit.secondary}"></div>
              <div class="prop-field"><label>Highlight Accent</label><input type="color" id="bk-acc" value="${kit.accent}"></div>
              <div class="prop-field"><label>Slide Background</label><input type="color" id="bk-surf" value="${kit.surface}"></div>
              <div class="prop-field"><label>Brand Font</label><select id="bk-font">${WP.FONT_FAMILIES.map(f => `<option value="${esc(f)}" ${f === kit.fontTitle ? 'selected' : ''}>${esc(f.split(',')[0])}</option>`).join('')}</select></div>
            </div>
          </div>`, `
          <button class="btn-primary" id="bk-apply-deck">✨ Save &amp; Apply Brand Kit to Deck</button>
          <button class="btn-secondary" id="modal-close-btn">Close</button>`);
        document.getElementById('bk-apply-deck').onclick = () => {
          const nk = {
            name: document.getElementById('bk-name').value.trim() || 'Brand',
            primary: document.getElementById('bk-prim').value,
            secondary: document.getElementById('bk-sec').value,
            accent: document.getElementById('bk-acc').value,
            surface: document.getElementById('bk-surf').value,
            fontTitle: document.getElementById('bk-font').value,
            fontBody: document.getElementById('bk-font').value
          };
          WP.saveBrandKit(nk);
          deck.master.titleFont = nk.fontTitle;
          deck.master.bodyFont = nk.fontBody;
          deck.slides.forEach(s => {
            s.background = { type: 'solid', color: nk.surface, gradStart: nk.surface, gradEnd: nk.surface, gradAngle: 135, pattern: 'dots', image: '' };
            s.elements.forEach(el => {
              if (el.type === 'text') {
                el.fontFamily = nk.fontTitle;
                el.color = el.name?.toLowerCase().includes('title') ? nk.primary : nk.secondary;
              } else if (el.type === 'shape' && el.fillType === 'solid') {
                el.fillColor = nk.primary;
              }
            });
          });
          WP.pushHistory('Apply Brand Kit'); WP.closeModal(); WP.renderAll();
          WP.toast('Applied Brand Kit "' + nk.name + '" across all slides!');
        };
        break;
      }
      case 'versionHistoryModal': {
        const renderHistory = async () => {
          const snaps = await WP.getSnapshots();
          WP.openModal('Version History Checkpoints', `
            <div style="display:flex;gap:8px;margin-bottom:12px">
              <input type="text" id="vh-name" class="rib-input" style="flex:1;height:30px" placeholder="Checkpoint name (e.g. Before client edits)">
              <button class="btn-primary" id="vh-save">💾 Save Checkpoint</button>
            </div>
            <div style="display:flex;flex-direction:column;gap:8px;max-height:280px;overflow-y:auto">
              ${snaps.length ? snaps.map(sn => `
                <div class="prop-row" style="padding:8px 10px;border:1px solid var(--border-color);border-radius:6px">
                  <div><b>${esc(sn.name)}</b><div style="font-size:11px;color:var(--fg-muted)">${sn.slidesCount} slides • ${new Date(sn.createdAt).toLocaleString()}</div></div>
                  <button class="btn-secondary" data-vh-restore="${sn.id}">Restore</button>
                </div>`).join('') : '<div style="color:var(--fg-muted)">No checkpoints saved yet.</div>'}
            </div>`);
          document.getElementById('vh-save').onclick = async () => {
            await WP.saveSnapshot(document.getElementById('vh-name').value.trim());
            renderHistory();
            WP.toast('Saved version checkpoint');
          };
          document.getElementById('modal-body').onclick = async (ev) => {
            const b = ev.target.closest('[data-vh-restore]');
            if (b) {
              const all = await WP.getSnapshots();
              const found = all.find(x => x.id === b.dataset.vhRestore);
              if (found) {
                WP.state.deck = WP.deepClone(found.deck);
                WP.state.activeSlideIndex = 0; WP.state.selectedIds = [];
                WP.pushHistory('Restore Snapshot'); WP.closeModal(); WP.renderAll();
                WP.toast('Restored "' + found.name + '"');
              }
            }
          };
        };
        renderHistory();
        break;
      }
    }
  }

  WP.confirmUnsavedAction = function (actionLabel, onProceed) {
    if (!WP.state.unsavedToFile) { onProceed(); return; }
    const title = (WP.state.deck && WP.state.deck.title) || 'Presentation1';
    WP.openModal('Unsaved Changes Warning', `
      <div style="display:flex;gap:14px;align-items:flex-start;padding:6px 0">
        <div style="font-size:32px;line-height:1">⚠️</div>
        <div>
          <div style="font-size:14px;font-weight:700;margin-bottom:6px">Want to save your changes to "${esc(title)}"?</div>
          <div style="color:var(--fg-secondary);line-height:1.45">You have unsaved edits that haven't been exported to a file yet. If you ${esc(actionLabel)} without saving, unsaved file changes may be replaced.</div>
        </div>
      </div>`, `
      <button class="btn-primary" id="unsaved-save-pptx">📊 Save .pptx &amp; Continue</button>
      <button class="btn-secondary" id="unsaved-save-json">💾 Save .webpoint &amp; Continue</button>
      <button class="btn-secondary" id="unsaved-discard" style="color:#D13438">Don't Save</button>
      <button class="btn-secondary" id="modal-close-btn">Cancel</button>`);
    document.getElementById('unsaved-save-pptx').onclick = () => {
      WP.exportPPTX(WP.state.deck);
      WP.closeModal();
      onProceed();
    };
    document.getElementById('unsaved-save-json').onclick = () => {
      WP.exportWebPointJSON(WP.state.deck);
      WP.closeModal();
      onProceed();
    };
    document.getElementById('unsaved-discard').onclick = () => {
      WP.setUnsaved(false);
      WP.closeModal();
      onProceed();
    };
  };

  WP.mergeSelectedShapes = function (op) {
    const slide = WP.getActiveSlide();
    const shapes = WP.getSelectedElements().filter(e => e.type === 'shape');
    if (!slide || shapes.length < 2) { WP.toast('Select at least 2 shapes to merge'); return null; }
    const minX = Math.min(...shapes.map(s => s.x));
    const minY = Math.min(...shapes.map(s => s.y));
    const maxX = Math.max(...shapes.map(s => s.x + s.w));
    const maxY = Math.max(...shapes.map(s => s.y + s.h));
    const base = shapes[0];
    const boolShapes = shapes.map(s => ({
      shapeType: s.shapeType || 'rect',
      lx: s.x - minX, ly: s.y - minY, w: s.w, h: s.h,
      adj: s.adj, rotation: s.rotation || 0
    }));
    const merged = WP.defaultElement({
      type: 'shape', shapeType: 'customBoolean', boolOp: op || 'union', boolShapes,
      name: 'Merged Shape (' + (op || 'union') + ')',
      x: minX, y: minY, w: Math.max(10, maxX - minX), h: Math.max(10, maxY - minY),
      fillType: base.fillType || 'solid', fillColor: base.fillColor || '#4472c4',
      strokeColor: base.strokeColor || '#2f528f', strokeWidth: base.strokeWidth ?? 1,
      html: base.html || ''
    });
    const ids = new Set(shapes.map(s => s.id));
    const firstIdx = slide.elements.findIndex(e => ids.has(e.id));
    slide.elements = slide.elements.filter(e => !ids.has(e.id));
    slide.elements.splice(Math.max(0, firstIdx), 0, merged);
    WP.state.selectedIds = [merged.id];
    WP.pushHistory('Merge Shapes (' + op + ')');
    WP.renderAll();
    return merged;
  };

  WP.onNativeSaved = function (savedPath) {
    if (savedPath) WP.state.nativeFilePath = savedPath;
    WP.setUnsaved(false);
    const shortName = savedPath ? savedPath.split(/[\\/]/).pop() : ((WP.state.deck?.title || 'presentation') + '.pptx');
    WP.toast('Saved directly to ' + shortName);
  };

  WP.saveDeckSmart = async function (deck, preferFormat = null) {
    const d = deck || WP.state.deck;
    const isJsonNative = WP.state.nativeFilePath && /\.(json|webpoint)$/i.test(WP.state.nativeFilePath);
    const fmt = preferFormat || (isJsonNative ? 'json' : 'pptx');
    const jsonStr = JSON.stringify(d, null, 2);

    // 1. Desktop WebView2 native save-back / SaveFileDialog
    if (window.chrome && window.chrome.webview && window.chrome.webview.postMessage) {
      const pptxBlob = await WP.buildPPTXBlob(d);
      const pptxBuf = new Uint8Array(await pptxBlob.arrayBuffer());
      let binPptx = '';
      for (let i = 0; i < pptxBuf.length; i++) binPptx += String.fromCharCode(pptxBuf[i]);
      const jsonBytes = new TextEncoder().encode(jsonStr);
      let binJson = '';
      for (let i = 0; i < jsonBytes.length; i++) binJson += String.fromCharCode(jsonBytes[i]);
      window.chrome.webview.postMessage(JSON.stringify({
        type: 'saveFile',
        path: WP.state.nativeFilePath || '',
        preferFormat: fmt,
        suggestedName: (d.title || 'presentation') + (fmt === 'json' ? '.webpoint.json' : '.pptx'),
        b64Pptx: btoa(binPptx),
        b64Json: btoa(binJson)
      }));
      return true;
    }

    // 2. Modern Browser File System Access API (when permitted)
    try {
      if (WP.state.fileHandle && WP.state.fileHandle.createWritable) {
        const writable = await WP.state.fileHandle.createWritable();
        if (/\.pptx$/i.test(WP.state.fileHandle.name || '')) {
          await writable.write(await WP.buildPPTXBlob(d));
        } else {
          await writable.write(jsonStr);
        }
        await writable.close();
        WP.onNativeSaved(WP.state.fileHandle.name);
        return true;
      }
      if (window.showSaveFilePicker && location.protocol !== 'file:') {
        const handle = await window.showSaveFilePicker({
          suggestedName: (d.title || 'presentation') + '.pptx',
          types: [
            { description: 'PowerPoint Presentation', accept: { 'application/vnd.openxmlformats-officedocument.presentationml.presentation': ['.pptx'] } },
            { description: 'WebPoint Project', accept: { 'application/json': ['.webpoint.json', '.json'] } }
          ]
        });
        WP.state.fileHandle = handle;
        const writable = await handle.createWritable();
        if (/\.pptx$/i.test(handle.name)) await writable.write(await WP.buildPPTXBlob(d));
        else await writable.write(jsonStr);
        await writable.close();
        WP.onNativeSaved(handle.name);
        return true;
      }
    } catch (err) {
      if (err && err.name === 'AbortError') return false;
    }

    // 3. Offline Download fallback
    if (fmt === 'pptx' && WP.state.nativeFilePath) {
      await WP.exportPPTX(d);
    } else {
      WP.exportWebPointJSON(d);
    }
    return true;
  };

  WP.openFileFromBase64 = async function (fileName, b64, nativePath = null) {
    try {
      const bin = atob(b64);
      const bytes = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
      WP.saveToRecents(WP.state.deck);
      if (fileName.toLowerCase().endsWith('.json') || fileName.toLowerCase().endsWith('.webpoint')) {
        WP.state.deck = JSON.parse(new TextDecoder().decode(bytes));
      } else {
        WP.state.deck = await WP.importPPTX(bytes.buffer, fileName);
      }
      WP.state.nativeFilePath = nativePath || null;
      WP.state.fileHandle = null;
      WP.state.activeSlideIndex = 0;
      WP.state.selectedIds = [];
      WP.pushHistory('Open File');
      WP.setUnsaved(false);
      WP.renderAll();
      WP.toast('Opened ' + fileName);
    } catch (err) {
      WP.toast('Open error: ' + err.message);
    }
  };

  WP.initApp = function () {
    // Load dark preference & autosave or default deck
    WP.state.darkMode = WP.loadDarkPref();
    const saved = WP.loadAutosave();
    WP.state.deck = saved && saved.slides?.length ? saved : WP.createEmptyDeck('Presentation1');
    WP.pushHistory('Initial State');
    WP.setUnsaved(false);

    // Browser / Web Tab Close Without Saving Warning
    window.addEventListener('beforeunload', (e) => {
      if (WP.state.unsavedToFile) {
        e.preventDefault();
        e.returnValue = '';
      }
    });

    WP.initCanvasInteractions();
    WP.initSlideShowEvents();
    WP.renderAll();

    // Global outside click closes popovers
    document.addEventListener('mousedown', (e) => {
      if (!e.target.closest('.popover-menu') && !e.target.closest('[data-act]')) {
        WP.closePopovers();
      }
    });

    // QAT & Title
    document.getElementById('doc-title-input').addEventListener('change', (e) => {
      WP.state.deck.title = e.target.value.trim() || 'Presentation1';
      WP.pushHistory('Rename Deck');
    });
    document.getElementById('btn-undo').onclick = () => { if (WP.undo()) WP.renderAll(); };
    document.getElementById('btn-redo').onclick = () => { if (WP.redo()) WP.renderAll(); };
    document.getElementById('btn-save-quick').onclick = () => WP.saveDeckSmart(WP.state.deck);
    document.getElementById('btn-export-pptx-quick').onclick = () => WP.exportPPTX(WP.state.deck);
    document.getElementById('btn-present-quick').onclick = () => WP.startSlideShow({ startCurrent: false });
    document.getElementById('btn-dark-toggle').onclick = () => handleAction('toggleDarkMode');
    document.getElementById('btn-shortcuts-help').onclick = () => WP.openShortcutsModal();

    // Ribbon Tabs
    document.getElementById('ribbon-tabs-bar').addEventListener('click', (e) => {
      const tabBtn = e.target.closest('.ribbon-tab-btn');
      if (tabBtn) {
        const id = tabBtn.dataset.tab;
        if (id === 'file') { WP.openBackstage(); return; }
        WP.state.activeTab = id;
        WP.state.ribbonCollapsed = false;
        WP.renderAll();
        return;
      }
      if (e.target.closest('#btn-toggle-ribbon')) {
        WP.state.ribbonCollapsed = !WP.state.ribbonCollapsed;
        WP.renderRibbon();
        WP.renderStage();
      }
    });

    // Ribbon Panel Clicks & Inputs
    const rp = document.getElementById('ribbon-panel');
    rp.addEventListener('click', (e) => {
      const fmt = e.target.closest('[data-fmt]');
      if (fmt) { WP.execFormatText(fmt.dataset.fmt); return; }
      const algn = e.target.closest('[data-align]');
      if (algn) {
        WP.getSelectedElements().forEach(el => { el.align = algn.dataset.align; });
        WP.pushHistory('Align'); WP.renderAll(); return;
      }
      const arr = e.target.closest('[data-arr]');
      if (arr) { WP.arrangeSelected(arr.dataset.arr); return; }
      const drw = e.target.closest('[data-draw]');
      if (drw) { WP.state.drawTool = drw.dataset.draw; WP.renderRibbon(); WP.renderStage(); return; }
      const thm = e.target.closest('[data-theme]');
      if (thm) { applyThemeToDeck(thm.dataset.theme, 0); return; }
      const vr = e.target.closest('[data-variant]');
      if (vr) { applyThemeToDeck(WP.state.deck.master.themeId, parseInt(vr.dataset.variant, 10)); return; }
      const tr = e.target.closest('[data-trans]');
      if (tr) {
        WP.getActiveSlide().transition.type = tr.dataset.trans;
        WP.pushHistory('Transition'); WP.renderAll(); WP.previewSlideTransition(); return;
      }
      const an = e.target.closest('[data-add-anim]');
      if (an) {
        const sel = WP.getSelectedElements();
        if (!sel.length) { WP.toast('Select an object on the slide first'); return; }
        const meta = WP.ANIMATIONS.find(x => x.id === an.dataset.addAnim);
        const slide = WP.getActiveSlide();
        sel.forEach(obj => {
          slide.animations.push({ id: WP.uid('an'), elementId: obj.id, category: meta.cat, effect: meta.id, trigger: 'onClick', duration: 0.6 });
        });
        WP.pushHistory('Add Animation'); WP.renderAll(); WP.previewSlideAnimations(); return;
      }
      const vw = e.target.closest('[data-view]');
      if (vw) { WP.state.viewMode = vw.dataset.view; WP.state.selectedIds = []; WP.renderAll(); return; }
      const act = e.target.closest('[data-act]');
      if (act) { handleAction(act.dataset.act, act); }
    });

    rp.addEventListener('change', (e) => {
      const sel = WP.getSelectedElements();
      const slide = WP.getActiveSlide();
      const t = e.target;
      if (t.id === 'rib-font-family') { sel.forEach(x => { x.fontFamily = t.value; }); WP.pushHistory('Font'); WP.renderAll(); }
      else if (t.id === 'rib-font-size') { sel.forEach(x => { x.fontSize = Math.max(8, parseInt(t.value, 10) || 22); }); WP.pushHistory('Size'); WP.renderAll(); }
      else if (t.id === 'rib-font-color') { sel.forEach(x => { x.color = t.value; }); WP.pushHistory('Color'); WP.renderAll(); }
      else if (t.id === 'rib-shape-fill') { sel.forEach(x => { if (x.fillType === 'none') x.fillType = 'solid'; x.fillColor = t.value; }); WP.pushHistory('Fill'); WP.renderAll(); }
      else if (t.id === 'rib-shape-stroke') { sel.forEach(x => { if (!x.strokeWidth) x.strokeWidth = 2; x.strokeColor = t.value; }); WP.pushHistory('Outline'); WP.renderAll(); }
      else if (t.id === 'sf-filltype') { sel.forEach(x => { x.fillType = t.value; }); WP.pushHistory('Fill Type'); WP.renderAll(); }
      else if (t.id === 'sf-strokew') { sel.forEach(x => { x.strokeWidth = parseInt(t.value, 10) || 0; }); WP.pushHistory('Stroke Width'); WP.renderAll(); }
      else if (t.id === 'img-mask-sel') { sel.forEach(x => { x.imageMask = t.value; }); WP.pushHistory('Image Mask'); WP.renderAll(); }
      else if (t.id === 'draw-color') { WP.state.drawColor = t.value; }
      else if (t.id === 'draw-width') { WP.state.drawWidth = parseInt(t.value, 10) || 4; WP.renderRibbon(); }
      else if (t.id === 'tr-dir') { slide.transition.direction = t.value; WP.pushHistory('Trans Dir'); }
      else if (t.id === 'tr-dur') { slide.transition.duration = parseFloat(t.value) || 0.6; WP.pushHistory('Trans Dur'); }
      else if (t.id === 'tr-click') { slide.transition.advanceOnClick = t.checked; WP.pushHistory('Trans Click'); }
      else if (t.id === 'tr-after') { slide.transition.advanceAfterSec = parseFloat(t.value) || 0; WP.pushHistory('Trans After'); }
      else if (t.id === 'ss-loop') { WP.state.deck.showSettings.loop = t.checked; WP.pushHistory('Loop'); }
      else if (t.id === 'ss-timings') { WP.state.deck.showSettings.useTimings = t.checked; WP.pushHistory('Timings'); }
      else if (t.id === 'vw-ruler') { WP.state.showRuler = t.checked; WP.renderStage(); }
      else if (t.id === 'vw-grid') { WP.state.showGrid = t.checked; WP.renderStage(); }
      else if (t.id === 'vw-guides') { WP.state.smartGuides = t.checked; }
      else if (t.id === 'tb-hdr' && sel[0]) { sel[0].headerRow = t.checked; WP.pushHistory('Table Header'); WP.renderAll(); }
      else if (t.id === 'tb-band' && sel[0]) { sel[0].bandedRows = t.checked; WP.pushHistory('Table Banded'); WP.renderAll(); }
      else if (t.id === 'tb-accent' && sel[0]) { sel[0].accentColor = t.value; WP.pushHistory('Table Accent'); WP.renderAll(); }
    });

    // Left Thumbnails / Outline Click & Drag-Reorder
    const slidesList = document.getElementById('slides-list');
    let dragSlideIdx = null;
    slidesList.addEventListener('click', (e) => {
      const row = e.target.closest('.slide-thumb-row');
      if (row) {
        WP.commitTextEdit();
        WP.state.activeSlideIndex = parseInt(row.dataset.slideIdx, 10);
        WP.state.selectedIds = [];
        WP.renderAll();
      }
    });
    slidesList.addEventListener('dragstart', (e) => {
      const row = e.target.closest('.slide-thumb-row');
      if (row) dragSlideIdx = parseInt(row.dataset.slideIdx, 10);
    });
    slidesList.addEventListener('dragover', (e) => {
      const row = e.target.closest('.slide-thumb-row');
      if (row && dragSlideIdx !== null) { e.preventDefault(); row.classList.add('drag-over-top'); }
    });
    slidesList.addEventListener('dragleave', (e) => {
      const row = e.target.closest('.slide-thumb-row');
      if (row) row.classList.remove('drag-over-top');
    });
    slidesList.addEventListener('drop', (e) => {
      const row = e.target.closest('.slide-thumb-row');
      if (row && dragSlideIdx !== null) {
        e.preventDefault();
        row.classList.remove('drag-over-top');
        const targetIdx = parseInt(row.dataset.slideIdx, 10);
        if (targetIdx !== dragSlideIdx) {
          const [moved] = WP.state.deck.slides.splice(dragSlideIdx, 1);
          WP.state.deck.slides.splice(targetIdx, 0, moved);
          WP.state.activeSlideIndex = targetIdx;
          WP.pushHistory('Reorder Slide');
          WP.renderAll();
        }
        dragSlideIdx = null;
      }
    });
    // Outline direct editing
    slidesList.addEventListener('input', (e) => {
      if (e.target.dataset.oTitle !== undefined) {
        const s = WP.state.deck.slides[parseInt(e.target.dataset.oTitle, 10)];
        const tEl = s.elements.find(x => x.name?.toLowerCase().includes('title')) || s.elements[0];
        if (tEl) { tEl.html = `<p><b>${esc(e.target.value)}</b></p>`; WP.renderStage(); }
      } else if (e.target.dataset.oBody !== undefined) {
        const s = WP.state.deck.slides[parseInt(e.target.dataset.oBody, 10)];
        const tEl = s.elements.find(x => x.name?.toLowerCase().includes('title')) || s.elements[0];
        const bEl = s.elements.find(x => x !== tEl && x.type === 'text');
        if (bEl) {
          bEl.html = '<ul>' + e.target.value.split('\n').map(l => `<li>${esc(l)}</li>`).join('') + '</ul>';
          WP.renderStage();
        }
      }
    });

    // Slide Sorter View clicks
    const sorterView = document.getElementById('sorter-view');
    sorterView.addEventListener('click', (e) => {
      const c = e.target.closest('[data-sorter-idx]');
      if (c) { WP.state.activeSlideIndex = parseInt(c.dataset.sorterIdx, 10); WP.renderAll(); }
    });
    sorterView.addEventListener('dblclick', (e) => {
      const c = e.target.closest('[data-sorter-idx]');
      if (c) { WP.state.activeSlideIndex = parseInt(c.dataset.sorterIdx, 10); WP.state.viewMode = 'normal'; WP.renderAll(); }
    });

    // Notes textarea
    document.getElementById('notes-textarea').addEventListener('input', (e) => {
      const s = WP.getActiveSlide();
      if (s) { s.notes = e.target.value; WP.setUnsaved(true); WP.saveAutosave(); }
    });

    // Right Pane Events
    const rpb = document.getElementById('right-pane-body');
    document.getElementById('right-pane-close').onclick = () => { WP.state.rightPane = null; WP.renderAll(); };
    rpb.addEventListener('change', (e) => {
      const t = e.target;
      const sel = WP.getSelectedElements();
      const slide = WP.getActiveSlide();
      if (t.dataset.prop && sel.length) {
        const prop = t.dataset.prop;
        const numProps = ['x', 'y', 'w', 'h', 'rotation', 'opacity', 'fillGradAngle', 'strokeWidth', 'borderRadius', 'blur', 'brightness', 'contrast', 'grayscale', 'sepia'];
        const val = numProps.includes(prop) ? parseFloat(t.value) : t.value;
        sel.forEach(el => { el[prop] = val; });
        WP.pushHistory('Format ' + prop); WP.renderAll();
      } else if (t.dataset.crop && sel[0]?.type === 'image') {
        const edge = t.dataset.crop;
        const val = Math.max(0, Math.min(45, parseFloat(t.value) || 0));
        sel.forEach(el => {
          if (el.type === 'image') {
            el.crop = Object.assign({ top: 0, right: 0, bottom: 0, left: 0 }, el.crop || {});
            el.crop[edge] = val;
          }
        });
        WP.pushHistory('Crop Image'); WP.renderAll();
      } else if (t.id === 'fp-shadow' && sel[0]) {
        sel.forEach(el => { el.shadow = Object.assign({}, el.shadow, { enabled: t.checked }); });
        WP.pushHistory('Shadow'); WP.renderAll();
      } else if (t.id === 'fp-glow' && sel[0]) {
        sel.forEach(el => { el.glow = Object.assign({}, el.glow, { enabled: t.checked }); });
        WP.pushHistory('Glow'); WP.renderAll();
      } else if (t.id === 'bg-type') { slide.background.type = t.value; WP.pushHistory('Background'); WP.renderAll(); }
      else if (t.id === 'bg-col') { slide.background.color = t.value; slide.background.gradStart = t.value; if (slide.background.type === 'theme') slide.background.type = 'solid'; WP.pushHistory('Bg Color'); WP.renderAll(); }
      else if (t.id === 'bg-col2') { slide.background.gradEnd = t.value; WP.pushHistory('Bg Grad'); WP.renderAll(); }
      else if (t.id === 'bg-ang') { slide.background.gradAngle = parseInt(t.value, 10) || 135; WP.pushHistory('Bg Angle'); WP.renderAll(); }
      else if (t.id === 'bg-pat') { slide.background.pattern = t.value; WP.pushHistory('Bg Pattern'); WP.renderAll(); }
      else if (t.dataset.animTrig) {
        const a = slide.animations.find(x => x.id === t.dataset.animTrig);
        if (a) { a.trigger = t.value; WP.pushHistory('Anim Trigger'); }
      } else if (t.dataset.animDur) {
        const a = slide.animations.find(x => x.id === t.dataset.animDur);
        if (a) { a.duration = parseFloat(t.value) || 0.6; WP.pushHistory('Anim Duration'); }
      } else if (sel[0]?.type === 'chart') {
        const ch = sel[0];
        if (t.id === 'ch-title') ch.title = t.value;
        else if (t.id === 'ch-type') ch.chartType = t.value;
        else if (t.id === 'ch-leg') ch.showLegend = t.checked;
        else if (t.id === 'ch-vals') ch.showValues = t.checked;
        else if (t.id === 'ch-cats') ch.categories = t.value.split(',').map(s => s.trim()).filter(Boolean);
        else if (t.dataset.serName !== undefined) ch.series[parseInt(t.dataset.serName, 10)].name = t.value;
        else if (t.dataset.serCol !== undefined) ch.series[parseInt(t.dataset.serCol, 10)].color = t.value;
        else if (t.dataset.serVals !== undefined) ch.series[parseInt(t.dataset.serVals, 10)].values = t.value.split(',').map(v => parseFloat(v.trim()) || 0);
        WP.pushHistory('Edit Chart'); WP.renderAll();
      } else if (sel[0]?.type === 'smartart') {
        const sa = sel[0];
        if (t.id === 'sa-type') sa.diagramType = t.value;
        else if (t.dataset.saTitle !== undefined) sa.items[parseInt(t.dataset.saTitle, 10)].title = t.value;
        else if (t.dataset.saDesc !== undefined) sa.items[parseInt(t.dataset.saDesc, 10)].desc = t.value;
        WP.pushHistory('Edit SmartArt'); WP.renderAll();
      }
    });

    rpb.addEventListener('click', (e) => {
      const t = e.target;
      const slide = WP.getActiveSlide();
      const sel = WP.getSelectedElements();
      if (t.id === 'bg-pick-img') {
        pickLocalFile('image/*', true, (dataUrl) => {
          slide.background.type = 'image'; slide.background.image = dataUrl;
          WP.pushHistory('Bg Image'); WP.renderAll();
        });
      } else if (t.id === 'bg-apply-all') {
        WP.state.deck.slides.forEach(s => { s.background = WP.deepClone(slide.background); });
        WP.pushHistory('Bg Apply All'); WP.renderAll(); WP.toast('Background applied to all slides');
      } else if (t.dataset.selId) {
        WP.state.selectedIds = [t.dataset.selId]; WP.renderAll();
      } else if (t.dataset.lockId) {
        const el = slide.elements.find(x => x.id === t.dataset.lockId);
        if (el) { el.locked = !el.locked; WP.pushHistory('Lock'); WP.renderAll(); }
      } else if (t.dataset.visId) {
        const el = slide.elements.find(x => x.id === t.dataset.visId);
        if (el) { el.visible = el.visible === false ? true : false; WP.pushHistory('Visibility'); WP.renderAll(); }
      } else if (t.dataset.delAnim) {
        slide.animations = slide.animations.filter(a => a.id !== t.dataset.delAnim);
        WP.pushHistory('Remove Animation'); WP.renderAll();
      } else if (t.id === 'btn-post-comment') {
        const txt = document.getElementById('new-comment-txt').value.trim();
        if (txt) {
          slide.comments = slide.comments || [];
          slide.comments.unshift({ id: WP.uid('cm'), author: WP.state.deck.author || 'User', text: txt, time: new Date().toLocaleTimeString(), resolved: false });
          WP.pushHistory('Add Comment'); WP.renderAll();
        }
      } else if (t.dataset.resCmt) {
        const c = slide.comments.find(x => x.id === t.dataset.resCmt);
        if (c) { c.resolved = !c.resolved; WP.pushHistory('Resolve Comment'); WP.renderAll(); }
      } else if (t.dataset.delCmt) {
        slide.comments = slide.comments.filter(x => x.id !== t.dataset.delCmt);
        WP.pushHistory('Delete Comment'); WP.renderAll();
      } else if (t.id === 'ch-add-ser' && sel[0]?.type === 'chart') {
        const theme = WP.getThemeById(WP.state.deck.master.themeId, WP.state.deck.master.variantIdx);
        sel[0].series.push({ name: 'Series ' + (sel[0].series.length + 1), color: theme.palette[sel[0].series.length % theme.palette.length], values: sel[0].categories.map(() => 20) });
        WP.pushHistory('Add Chart Series'); WP.renderAll();
      } else if (t.id === 'sa-add' && sel[0]?.type === 'smartart') {
        const theme = WP.getThemeById(WP.state.deck.master.themeId, WP.state.deck.master.variantIdx);
        sel[0].items.push({ title: 'Step ' + (sel[0].items.length + 1), desc: 'Details', color: theme.palette[sel[0].items.length % theme.palette.length] });
        WP.pushHistory('Add SmartArt Node'); WP.renderAll();
      } else if (t.id === 'sa-del' && sel[0]?.type === 'smartart' && sel[0].items.length > 1) {
        sel[0].items.pop(); WP.pushHistory('Remove SmartArt Node'); WP.renderAll();
      }
    });

    // Backstage Events
    const bs = document.getElementById('backstage-overlay');
    bs.addEventListener('click', (e) => {
      const t = e.target;
      if (t.id === 'bs-close') { bs.classList.add('hidden'); return; }
      if (t.id === 'bs-upload-tpl') { bs.classList.add('hidden'); WP.openUploadTemplateWizard(); return; }
      if (t.id === 'bs-csv-img') { bs.classList.add('hidden'); WP.openCsvToImageModal(); return; }
      const runCtpl = t.closest('[data-run-ctpl]');
      if (runCtpl) { bs.classList.add('hidden'); WP.openRunTemplateDialog(runCtpl.dataset.runCtpl); return; }
      const delCtpl = t.closest('[data-del-ctpl]');
      if (delCtpl) {
        WP.deleteCustomTemplate(delCtpl.dataset.delCtpl).then(() => WP.openBackstage());
        return;
      }
      const tplCard = t.closest('[data-tpl]');
      if (tplCard) {
        const tpl = WP.TEMPLATES.find(x => x.id === tplCard.dataset.tpl);
        if (tpl) {
          WP.confirmUnsavedAction('create a new presentation from template', () => {
            WP.saveToRecents(WP.state.deck);
            WP.state.deck = tpl.build();
            WP.state.activeSlideIndex = 0;
            WP.state.selectedIds = [];
            WP.pushHistory('New Template');
            WP.setUnsaved(false);
            bs.classList.add('hidden');
            WP.renderAll();
          });
        }
      } else if (t.id === 'bs-open-pptx') {
        WP.confirmUnsavedAction('open another presentation', () => {
          pickLocalFile('.pptx,.json,.webpoint', false, async (buf, f) => {
            try {
              WP.saveToRecents(WP.state.deck);
              if (f.name.endsWith('.json') || f.name.endsWith('.webpoint')) {
                const txt = new TextDecoder().decode(buf);
                WP.state.deck = JSON.parse(txt);
              } else {
                WP.state.deck = await WP.importPPTX(buf, f.name);
              }
              WP.state.activeSlideIndex = 0;
              WP.state.selectedIds = [];
              WP.pushHistory('Open File');
              WP.setUnsaved(false);
              bs.classList.add('hidden');
              WP.renderAll();
              WP.toast('Opened ' + f.name);
            } catch (err) {
              WP.toast('Error opening file: ' + err.message);
            }
          });
        });
      } else if (t.id === 'bs-save-pptx') { WP.exportPPTX(WP.state.deck); }
      else if (t.id === 'bs-save-json') { WP.exportWebPointJSON(WP.state.deck); }
      else if (t.id === 'bs-save-html') { WP.exportStandaloneHTML(WP.state.deck); }
      else if (t.id === 'bs-save-png') { WP.exportSlidePNG(WP.getActiveSlide(), WP.state.deck, false); }
      else if (t.id === 'bs-save-svg') { WP.exportSlidePNG(WP.getActiveSlide(), WP.state.deck, true); }
      else if (t.id === 'bs-print-pdf') { bs.classList.add('hidden'); WP.printDeck(WP.state.deck, 1); }
      else if (t.id === 'bs-print-handouts') { bs.classList.add('hidden'); WP.printDeck(WP.state.deck, 4); }
      else if (t.closest('[data-recent]')) {
        const rid = t.closest('[data-recent]').dataset.recent;
        const rec = WP.getRecents().find(r => r.id === rid);
        if (rec) {
          WP.confirmUnsavedAction('load a recent presentation', () => {
            WP.state.deck = WP.deepClone(rec.deck);
            WP.state.activeSlideIndex = 0;
            WP.pushHistory('Load Recent');
            WP.setUnsaved(false);
            bs.classList.add('hidden');
            WP.renderAll();
          });
        }
      }
    });

    // Modals Clicks
    document.getElementById('modal-backdrop').addEventListener('click', (e) => {
      const t = e.target;
      if (t.id === 'modal-backdrop' || t.id === 'modal-close-btn' || t.id === 'modal-x-btn') {
        WP.closeModal(); return;
      }
      if (t.id === 'fr-btn-find' || t.id === 'fr-btn-replace') {
        const q = document.getElementById('fr-find').value;
        const rep = document.getElementById('fr-repl').value;
        const cs = document.getElementById('fr-case').checked;
        if (!q) return;
        const rx = new RegExp(q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), cs ? 'g' : 'gi');
        let hits = 0;
        const lines = [];
        WP.state.deck.slides.forEach((s, si) => {
          s.elements.forEach(el => {
            if (!el.html) return;
            const plain = el.html.replace(/<[^>]+>/g, '');
            const m = plain.match(rx);
            if (m) {
              hits += m.length;
              lines.push(`Slide ${si + 1}: "${plain.slice(0, 60)}"`);
              if (t.id === 'fr-btn-replace') {
                el.html = el.html.replace(rx, esc(rep));
              }
            }
          });
        });
        document.getElementById('fr-results').innerHTML = lines.length ? lines.join('<br>') : 'No matches found.';
        if (t.id === 'fr-btn-replace' && hits) {
          WP.pushHistory('Replace All');
          WP.renderAll();
          WP.toast(`Replaced ${hits} occurrence(s)`);
        }
      } else if (t.id === 'hf-apply') {
        const m = WP.state.deck.master;
        m.showDate = document.getElementById('hf-date').checked;
        m.showSlideNumber = document.getElementById('hf-num').checked;
        m.footerText = document.getElementById('hf-txt').value;
        WP.pushHistory('Header & Footer'); WP.closeModal(); WP.renderAll();
      } else if (t.id === 'hl-save') {
        const sel = WP.getSelectedElements()[0];
        const tp = document.getElementById('hl-type').value;
        const val = document.getElementById('hl-val').value.trim();
        if (sel) {
          sel.hyperlink = tp === 'none' ? null : { type: tp, value: val };
          WP.pushHistory('Hyperlink'); WP.closeModal(); WP.toast('Link saved');
        }
      }
    });

    // Context Menu on Canvas & Thumbnails
    document.getElementById('slide-stage').addEventListener('contextmenu', (e) => {
      e.preventDefault();
      const elDom = e.target.closest('.slide-el');
      if (elDom && !WP.state.selectedIds.includes(elDom.dataset.id)) {
        WP.state.selectedIds = [elDom.dataset.id];
        WP.renderStage();
      }
      const hasSel = WP.state.selectedIds.length > 0;
      const pop = WP.openPopover({ getBoundingClientRect: () => ({ left: e.clientX, right: e.clientX, top: e.clientY, bottom: e.clientY }) }, hasSel ? `
        <button class="menu-item" data-ctx="cut">Cut</button>
        <button class="menu-item" data-ctx="copy">Copy</button>
        <button class="menu-item" data-ctx="dup">Duplicate</button>
        <div class="menu-sep"></div>
        <button class="menu-item" data-ctx="front">Bring to Front</button>
        <button class="menu-item" data-ctx="back">Send to Back</button>
        <button class="menu-item" data-ctx="format">Format Object...</button>
        <button class="menu-item" data-ctx="link">Link / Action...</button>
        <div class="menu-sep"></div>
        <button class="menu-item danger" data-ctx="del">Delete</button>` : `
        <button class="menu-item" data-ctx="paste">Paste</button>
        <button class="menu-item" data-ctx="bg">Format Background...</button>
        <button class="menu-item" data-ctx="newslide">New Slide</button>`);
      pop.addEventListener('click', ev => {
        const b = ev.target.closest('[data-ctx]');
        if (!b) return;
        WP.closePopovers();
        const c = b.dataset.ctx;
        if (c === 'cut') WP.cutSelected();
        else if (c === 'copy') WP.copySelected();
        else if (c === 'paste') WP.pasteClipboard();
        else if (c === 'dup') WP.duplicateSelected();
        else if (c === 'front') WP.arrangeSelected('front');
        else if (c === 'back') WP.arrangeSelected('back');
        else if (c === 'format') handleAction('openFormatPane');
        else if (c === 'link') handleAction('hyperlinkModal');
        else if (c === 'del') WP.deleteSelected();
        else if (c === 'bg') handleAction('openBgPane');
        else if (c === 'newslide') WP.addNewSlide();
      });
    });

    slidesList.addEventListener('contextmenu', (e) => {
      const row = e.target.closest('.slide-thumb-row');
      if (!row) return;
      e.preventDefault();
      const idx = parseInt(row.dataset.slideIdx, 10);
      WP.state.activeSlideIndex = idx;
      WP.renderAll();
      const pop = WP.openPopover({ getBoundingClientRect: () => ({ left: e.clientX, right: e.clientX, top: e.clientY, bottom: e.clientY }) }, `
        <button class="menu-item" data-sctx="new">New Slide</button>
        <button class="menu-item" data-sctx="dup">Duplicate Slide</button>
        <button class="menu-item" data-sctx="hide">${WP.state.deck.slides[idx].hidden ? 'Unhide Slide' : 'Hide Slide'}</button>
        <button class="menu-item" data-sctx="sec">Set Section Name...</button>
        <div class="menu-sep"></div>
        <button class="menu-item danger" data-sctx="del">Delete Slide</button>`);
      pop.addEventListener('click', ev => {
        const b = ev.target.closest('[data-sctx]');
        if (!b) return;
        WP.closePopovers();
        const c = b.dataset.sctx;
        if (c === 'new') WP.addNewSlide();
        else if (c === 'dup') WP.duplicateSlide(idx);
        else if (c === 'hide') { WP.state.deck.slides[idx].hidden = !WP.state.deck.slides[idx].hidden; WP.pushHistory('Hide Slide'); WP.renderAll(); }
        else if (c === 'sec') {
          const name = prompt('Section name (leave empty to clear):', WP.state.deck.slides[idx].section || '');
          if (name !== null) { WP.state.deck.slides[idx].section = name.trim(); WP.pushHistory('Section'); WP.renderAll(); }
        } else if (c === 'del') WP.deleteSlide(idx);
      });
    });

    // Status Bar Controls
    document.getElementById('btn-status-notes').onclick = () => handleAction('toggleNotes');
    document.getElementById('btn-status-comments').onclick = () => handleAction('toggleCommentsPane');
    document.getElementById('btn-zoom-fit').onclick = () => handleAction('zoomFit');
    document.getElementById('zoom-slider').addEventListener('input', (e) => {
      WP.state.zoom = parseInt(e.target.value, 10) / 100;
      WP.renderStage();
    });
    document.querySelectorAll('[data-status-view]').forEach(btn => {
      btn.onclick = () => {
        const v = btn.dataset.statusView;
        if (v === 'slideshow') { WP.startSlideShow({ startCurrent: true }); return; }
        WP.state.viewMode = v;
        WP.renderAll();
      };
    });
    document.getElementById('btn-close-master').onclick = () => {
      WP.state.viewMode = 'normal'; WP.state.selectedIds = []; WP.renderAll();
    };

    // Global Keyboard Shortcuts (Editor — Full PowerPoint Parity)
    WP.openShortcutsModal = function () {
      const row = (k, d) => `<tr><td style="padding:4px 8px;border-bottom:1px solid var(--border-light);white-space:nowrap"><code>${k}</code></td><td style="padding:4px 8px;border-bottom:1px solid var(--border-light)">${d}</td></tr>`;
      WP.openModal('PowerPoint Keyboard & Mouse Shortcuts (F1)', `
        <div style="display:grid;grid-template-columns:1fr 1fr;gap:14px;font-size:12px">
          <div>
            <b>Slides & File</b>
            <table style="width:100%;border-collapse:collapse;margin:6px 0 12px">
              ${row('Ctrl + M', 'New Slide')}
              ${row('Ctrl + Shift + D', 'Duplicate Active Slide')}
              ${row('Ctrl + N / Ctrl + O', 'New Presentation / Open File')}
              ${row('Ctrl + S / F12', 'Save Project / Export Backstage')}
              ${row('Ctrl + P', 'Print / Save as PDF')}
              ${row('PgUp / PgDn / Home / End', 'Navigate Slides')}
              ${row('F5 / Shift+F5 / Alt+F5', 'Start Show / Current / Presenter')}
            </table>
            <b>Objects & Formatting</b>
            <table style="width:100%;border-collapse:collapse;margin:6px 0">
              ${row('Ctrl + D', 'Duplicate Object (or Slide)')}
              ${row('Ctrl + G / Ctrl + Shift + G', 'Group / Ungroup')}
              ${row('Ctrl + ] / Ctrl + [', 'Bring Forward / Send Backward')}
              ${row('Ctrl+Shift+] / [', 'Bring to Front / Send to Back')}
              ${row('Ctrl+Shift+C / V', 'Format Painter Copy / Paste')}
              ${row('Ctrl + B / I / U', 'Bold / Italic / Underline')}
              ${row('Ctrl + L / E / R / J', 'Align Left / Center / Right / Justify')}
              ${row('Ctrl + Shift + > / <', 'Font Size Increase / Decrease')}
              ${row('Shift + F3', 'Cycle Text Case')}
              ${row('Ctrl + Space', 'Clear Formatting')}
              ${row('Ctrl + K / Ctrl + F / H', 'Hyperlink / Find / Replace')}
              ${row('F2 / Enter / Esc', 'Edit Text inside Shape / Exit')}
              ${row('Tab / Shift + Tab', 'Cycle Objects (or Indent List)')}
              ${row('Arrows / Ctrl+ / Shift+', 'Nudge 4px / 1px / 10px')}
              ${row('Alt + Left / Right', 'Rotate Object ∓15°')}
              ${row('Shift+F9 / Alt+F9 / Alt+F10', 'Grid / Smart Guides / Selection Pane')}
            </table>
          </div>
          <div>
            <b>Mouse Shortcuts (Editor)</b>
            <table style="width:100%;border-collapse:collapse;margin:6px 0 12px">
              ${row('Ctrl + Drag Object', 'Duplicate Object on the fly')}
              ${row('Shift + Drag Object', 'Lock Move to Horizontal / Vertical')}
              ${row('Alt + Drag Object', 'Bypass Grid & Smart Guide Snapping')}
              ${row('Ctrl + Resize Handle', 'Symmetric Resize from Center')}
              ${row('Shift + Corner Handle', 'Lock Aspect Ratio')}
              ${row('Shift + Rotate Handle', 'Snap Rotation to 15° steps')}
              ${row('Ctrl / Shift + Click', 'Multi-select Toggle')}
              ${row('Ctrl + Mouse Wheel', 'Zoom In / Out')}
              ${row('Middle Drag / Space+Drag', 'Pan Canvas Viewport')}
              ${row('Double-Click Object', 'Edit Text / Chart / SmartArt')}
              ${row('Right-Click', 'Context Menu (Shift+F10)')}
            </table>
            <b>Slide Show Mode</b>
            <table style="width:100%;border-collapse:collapse;margin:6px 0">
              ${row('N / Space / Enter / Click / Wheel↓', 'Next Animation or Slide')}
              ${row('P / Backspace / Left / Wheel↑', 'Previous Slide')}
              ${row('<Number> + Enter', 'Jump to Slide Number')}
              ${row('G or Ctrl + S', 'See All Slides Grid')}
              ${row('B / .   or   W / ,', 'Black Screen / White Screen')}
              ${row('Ctrl+L (or L) / Ctrl+P / Ctrl+I', 'Laser / Pen / Highlighter')}
              ${row('Ctrl+A / E / Ctrl+M', 'Arrow / Erase Ink / Toggle Ink')}
              ${row('Ctrl+H / Ctrl+U', 'Hide / Show Controls & Cursor')}
              ${row('Esc or -', 'End Slide Show')}
            </table>
          </div>
        </div>`);
    };

    window.addEventListener('keyup', (e) => {
      if (e.code === 'Space') WP.state.spaceDown = false;
    });

    let textCaseIdx = 0;
    window.addEventListener('keydown', (e) => {
      if (e.code === 'Space' && !WP.state.editingId && !['INPUT', 'TEXTAREA', 'SELECT'].includes(document.activeElement?.tagName)) {
        WP.state.spaceDown = true;
      }
      if (!document.getElementById('slideshow-overlay').classList.contains('hidden')) return;
      if (!document.getElementById('presenter-overlay').classList.contains('hidden')) return;

      const mod = e.ctrlKey || e.metaKey;
      const k = e.key.toLowerCase();
      const inFormField = ['INPUT', 'TEXTAREA', 'SELECT'].includes(document.activeElement?.tagName);
      const isEditingText = !!WP.state.editingId;

      if (e.key === 'F1') { e.preventDefault(); WP.openShortcutsModal(); return; }
      if (e.key === 'F5') {
        e.preventDefault();
        if (e.altKey) WP.startSlideShow({ startCurrent: true, presenter: true });
        else WP.startSlideShow({ startCurrent: e.shiftKey });
        return;
      }
      if (e.key === 'F12' || (mod && e.shiftKey && k === 's')) {
        e.preventDefault(); WP.openBackstage(); return;
      }
      if (mod && k === 's' && !e.shiftKey) {
        e.preventDefault(); WP.saveDeckSmart(WP.state.deck); return;
      }
      if (mod && k === 'p') {
        e.preventDefault(); WP.printDeck(WP.state.deck); return;
      }
      if (mod && k === 'o') {
        e.preventDefault();
        WP.confirmUnsavedAction('open another presentation', () => {
          pickLocalFile('.pptx,.json,.webpoint', false, async (buf, f) => {
            try {
              WP.saveToRecents(WP.state.deck);
              WP.state.deck = (f.name.endsWith('.json') || f.name.endsWith('.webpoint')) ? JSON.parse(new TextDecoder().decode(buf)) : await WP.importPPTX(buf, f.name);
              WP.state.activeSlideIndex = 0; WP.state.selectedIds = [];
              WP.pushHistory('Open File'); WP.setUnsaved(false); WP.renderAll(); WP.toast('Opened ' + f.name);
            } catch (err) { WP.toast('Open error: ' + err.message); }
          });
        });
        return;
      }
      if (mod && k === 'n') {
        e.preventDefault();
        WP.confirmUnsavedAction('start a new presentation', () => {
          WP.saveToRecents(WP.state.deck);
          WP.state.deck = WP.createEmptyDeck('Presentation' + (WP.getRecents().length + 1));
          WP.state.activeSlideIndex = 0; WP.state.selectedIds = [];
          WP.pushHistory('New Presentation'); WP.setUnsaved(false); WP.renderAll(); WP.toast('Created new presentation');
        });
        return;
      }
      if (mod && (k === 'f' || k === 'h')) {
        e.preventDefault(); openFindReplaceModal();
        if (k === 'h') setTimeout(() => document.getElementById('fr-repl')?.focus(), 40);
        return;
      }
      if (e.key === 'Escape') {
        if (WP.state.editingId) { WP.commitTextEdit(); WP.renderAll(); return; }
        WP.state.selectedIds = []; WP.state.drawTool = 'select'; WP.renderAll(); return;
      }

      function syncEditingDom() {
        if (!WP.state.editingId) return;
        const dom = document.querySelector(`#slide-stage .slide-el[data-id="${WP.state.editingId}"] .el-text-content`);
        const el = WP.getSelectedElements().find(x => x.id === WP.state.editingId);
        if (dom && el) el.html = dom.innerHTML;
      }

      // Text formatting shortcuts work BOTH while editing text and on selected boxes!
      if (!inFormField) {
        if (mod && k === 'b') { e.preventDefault(); WP.execFormatText('bold'); return; }
        if (mod && k === 'i') { e.preventDefault(); WP.execFormatText('italic'); return; }
        if (mod && k === 'u') { e.preventDefault(); WP.execFormatText('underline'); return; }
        if (mod && k === 'l') { e.preventDefault(); syncEditingDom(); WP.getSelectedElements().forEach(x => { x.align = 'left'; }); WP.pushHistory('Align Left'); WP.renderAll(); return; }
        if (mod && k === 'e') { e.preventDefault(); syncEditingDom(); WP.getSelectedElements().forEach(x => { x.align = 'center'; }); WP.pushHistory('Align Center'); WP.renderAll(); return; }
        if (mod && k === 'r') { e.preventDefault(); syncEditingDom(); WP.getSelectedElements().forEach(x => { x.align = 'right'; }); WP.pushHistory('Align Right'); WP.renderAll(); return; }
        if (mod && k === 'j') { e.preventDefault(); syncEditingDom(); WP.getSelectedElements().forEach(x => { x.align = 'justify'; }); WP.pushHistory('Justify'); WP.renderAll(); return; }
        if (mod && e.shiftKey && (e.key === '>' || e.key === '.')) { e.preventDefault(); syncEditingDom(); handleAction('fontUp'); return; }
        if (mod && e.shiftKey && (e.key === '<' || e.key === ',')) { e.preventDefault(); syncEditingDom(); handleAction('fontDown'); return; }
        if (mod && e.code === 'Space') { e.preventDefault(); WP.execFormatText('removeFormat'); return; }
        if (e.shiftKey && e.key === 'F3') {
          e.preventDefault();
          syncEditingDom();
          const modes = ['lower', 'upper', 'title'];
          WP.changeTextCase(modes[textCaseIdx++ % modes.length]);
          return;
        }
        if (mod && k === 'k') { e.preventDefault(); handleAction('hyperlinkModal'); return; }
      }

      if (inFormField || isEditingText) {
        if (e.key === 'F2' && isEditingText) { e.preventDefault(); WP.commitTextEdit(); WP.renderAll(); }
        return;
      }

      if (e.key === 'F2' || (e.key === 'Enter' && WP.state.selectedIds.length === 1)) {
        const el = WP.getSelectedElements()[0];
        if (el && !el.locked && (el.type === 'text' || el.type === 'wordart' || el.type === 'shape' || el.type === 'table')) {
          e.preventDefault();
          WP.state.editingId = el.id;
          WP.renderStage();
          return;
        }
      }

      if (e.key === 'Tab') {
        const list = WP.state.viewMode === 'master' ? WP.state.deck.master.logoElements : WP.getActiveSlide().elements;
        const vis = list.filter(x => x.visible !== false);
        if (vis.length) {
          e.preventDefault();
          const curIdx = WP.state.selectedIds.length ? vis.findIndex(x => x.id === WP.state.selectedIds[0]) : -1;
          const nextIdx = e.shiftKey ? (curIdx <= 0 ? vis.length - 1 : curIdx - 1) : (curIdx + 1) % vis.length;
          WP.state.selectedIds = [vis[nextIdx].id];
          WP.renderAll();
        }
        return;
      }

      if (e.shiftKey && e.key === 'F9') { e.preventDefault(); WP.state.showGrid = !WP.state.showGrid; WP.renderAll(); return; }
      if (e.altKey && e.key === 'F9') { e.preventDefault(); WP.state.smartGuides = !WP.state.smartGuides; WP.renderAll(); WP.toast('Smart Guides: ' + (WP.state.smartGuides ? 'ON' : 'OFF')); return; }
      if (e.altKey && e.key === 'F10') { e.preventDefault(); handleAction('toggleSelectionPane'); return; }
      if (e.shiftKey && e.key === 'F10') {
        e.preventDefault();
        const st = document.getElementById('slide-stage');
        if (st) st.dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, clientX: 400, clientY: 300 }));
        return;
      }

      if (mod && k === 'm') { e.preventDefault(); WP.addNewSlide(); }
      else if (mod && e.shiftKey && k === 'd') { e.preventDefault(); WP.duplicateSlide(); }
      else if (mod && e.shiftKey && k === 'c') { e.preventDefault(); handleAction('formatPainter'); }
      else if (mod && e.shiftKey && k === 'v') {
        e.preventDefault();
        const sel = WP.getSelectedElements();
        if (WP.state.formatPainter && sel.length) {
          const fp = WP.state.formatPainter;
          sel.forEach(c => Object.assign(c, { fillType: fp.fillType, fillColor: fp.fillColor, fillGradEnd: fp.fillGradEnd, strokeColor: fp.strokeColor, strokeWidth: fp.strokeWidth, strokeDash: fp.strokeDash, fontFamily: fp.fontFamily, fontSize: fp.fontSize, color: fp.color, shadow: WP.deepClone(fp.shadow), opacity: fp.opacity }));
          WP.pushHistory('Paste Format'); WP.renderAll(); WP.toast('Style applied');
        }
      }
      else if (mod && k === 'z' && !e.shiftKey) { e.preventDefault(); if (WP.undo()) WP.renderAll(); }
      else if (mod && (k === 'y' || (k === 'z' && e.shiftKey))) { e.preventDefault(); if (WP.redo()) WP.renderAll(); }
      else if (mod && k === 'c') { e.preventDefault(); WP.copySelected(); }
      else if (mod && k === 'x') { e.preventDefault(); WP.cutSelected(); }
      else if (mod && k === 'v') { e.preventDefault(); WP.pasteClipboard(); }
      else if (mod && k === 'd') {
        e.preventDefault();
        if (WP.state.selectedIds.length) WP.duplicateSelected();
        else WP.duplicateSlide();
      }
      else if (mod && k === 'a') { e.preventDefault(); handleAction('selectAll'); }
      else if (mod && k === 'g') { e.preventDefault(); WP.arrangeSelected(e.shiftKey ? 'ungroup' : 'group'); }
      else if (mod && e.key === ']') { e.preventDefault(); WP.arrangeSelected(e.shiftKey ? 'front' : 'forward'); }
      else if (mod && e.key === '[') { e.preventDefault(); WP.arrangeSelected(e.shiftKey ? 'back' : 'backward'); }
      else if (mod && (e.key === '=' || e.key === '+')) {
        e.preventDefault();
        WP.state.zoom = Math.min(4, Math.round((WP.computeCanvasScale() + 0.1) * 100) / 100);
        WP.renderStage();
      } else if (mod && e.key === '-') {
        e.preventDefault();
        WP.state.zoom = Math.max(0.25, Math.round((WP.computeCanvasScale() - 0.1) * 100) / 100);
        WP.renderStage();
      } else if (mod && e.key === '0') {
        e.preventDefault(); handleAction('zoomFit');
      }
      else if (e.key === 'Delete' || e.key === 'Backspace') {
        e.preventDefault();
        if (WP.state.selectedIds.length) WP.deleteSelected();
        else if (WP.state.viewMode === 'sorter') WP.deleteSlide();
      }
      else if (e.key === 'PageDown') {
        e.preventDefault();
        if (WP.state.activeSlideIndex < WP.state.deck.slides.length - 1) { WP.state.activeSlideIndex++; WP.state.selectedIds = []; WP.renderAll(); }
      } else if (e.key === 'PageUp') {
        e.preventDefault();
        if (WP.state.activeSlideIndex > 0) { WP.state.activeSlideIndex--; WP.state.selectedIds = []; WP.renderAll(); }
      } else if (e.key === 'Home' && !WP.state.selectedIds.length) {
        e.preventDefault(); WP.state.activeSlideIndex = 0; WP.renderAll();
      } else if (e.key === 'End' && !WP.state.selectedIds.length) {
        e.preventDefault(); WP.state.activeSlideIndex = WP.state.deck.slides.length - 1; WP.renderAll();
      }
      else if (['ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown'].includes(e.key)) {
        const sel = WP.getSelectedElements().filter(x => !x.locked);
        if (sel.length) {
          e.preventDefault();
          if (e.altKey && (e.key === 'ArrowLeft' || e.key === 'ArrowRight')) {
            const delta = e.key === 'ArrowRight' ? 15 : -15;
            sel.forEach(x => { x.rotation = ((x.rotation || 0) + delta + 360) % 360; });
            WP.pushHistory('Rotate'); WP.renderStage();
          } else {
            const step = e.shiftKey ? 10 : mod ? 1 : 4;
            if (e.key === 'ArrowLeft') sel.forEach(x => { x.x -= step; });
            if (e.key === 'ArrowRight') sel.forEach(x => { x.x += step; });
            if (e.key === 'ArrowUp') sel.forEach(x => { x.y -= step; });
            if (e.key === 'ArrowDown') sel.forEach(x => { x.y += step; });
            WP.renderStage();
          }
        } else if (e.key === 'ArrowDown' || e.key === 'ArrowRight') {
          if (WP.state.activeSlideIndex < WP.state.deck.slides.length - 1) { WP.state.activeSlideIndex++; WP.renderAll(); }
        } else if (e.key === 'ArrowUp' || e.key === 'ArrowLeft') {
          if (WP.state.activeSlideIndex > 0) { WP.state.activeSlideIndex--; WP.renderAll(); }
        }
      }
    });

    window.addEventListener('resize', () => WP.renderStage());
  };

  window.addEventListener('DOMContentLoaded', WP.initApp);
})(window);
