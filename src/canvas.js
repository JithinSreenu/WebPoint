// WebPoint — Interactive Canvas Stage, Element Renderer, Guides, Rulers & Views
(function (global) {
  'use strict';
  const WP = (global.WP = global.WP || {});

  function esc(s) {
    return String(s ?? '').replace(/[&<>"]/g, m => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[m]));
  }

  WP.getBoxStyle = function (el) {
    const tf = [];
    if (el.rotation) tf.push(`rotate(${el.rotation}deg)`);
    if (el.flipH) tf.push('scaleX(-1)');
    if (el.flipV) tf.push('scaleY(-1)');
    const filters = [];
    if (el.shadow && el.shadow.enabled) {
      filters.push(`drop-shadow(${el.shadow.x || 4}px ${el.shadow.y || 6}px ${el.shadow.blur || 10}px ${el.shadow.color || 'rgba(0,0,0,0.3)'})`);
    }
    if (el.glow && el.glow.enabled) {
      filters.push(`drop-shadow(0 0 ${el.glow.size || 10}px ${el.glow.color || '#FFD166'})`);
    }
    if (el.blur) filters.push(`blur(${el.blur}px)`);
    if (el.type === 'image') {
      if (el.brightness && el.brightness !== 100) filters.push(`brightness(${el.brightness}%)`);
      if (el.contrast && el.contrast !== 100) filters.push(`contrast(${el.contrast}%)`);
      if (el.grayscale) filters.push(`grayscale(${el.grayscale}%)`);
      if (el.sepia) filters.push(`sepia(${el.sepia}%)`);
    }
    return {
      transform: tf.join(' ') || 'none',
      filter: filters.join(' ') || 'none'
    };
  };

  WP.renderElementHTML = function (el, deck, uidSuffix = 'c') {
    if (el.visible === false) return '';
    const theme = WP.getThemeById(deck.master.themeId, deck.master.variantIdx);
    const { transform, filter } = WP.getBoxStyle(el);
    const baseStyle = `position:absolute;left:${el.x}px;top:${el.y}px;width:${el.w}px;height:${el.h}px;opacity:${el.opacity ?? 1};transform:${transform};filter:${filter};box-sizing:border-box;`;

    if (el.type === 'shape') {
      const svg = WP.renderShapeSVG(el, el.w, el.h, uidSuffix);
      const justify = el.valign === 'middle' ? 'center' : el.valign === 'bottom' ? 'flex-end' : 'flex-start';
      const txtStyle = `position:absolute;inset:0;display:flex;flex-direction:column;justify-content:${justify};padding:${el.padding ?? 10}px;font-family:${esc(el.fontFamily)};font-size:${el.fontSize || 20}px;color:${el.color || '#1F1F1F'};text-align:${el.align || 'center'};line-height:${el.lineHeight || 1.3};letter-spacing:${el.letterSpacing || 0}px;overflow:hidden;pointer-events:none;`;
      return `<div class="slide-el" data-id="${el.id}" style="${baseStyle}">${svg}<div class="el-text-content" style="${txtStyle}">${el.html || ''}</div></div>`;
    }

    if (el.type === 'image') {
      const br = el.borderRadius ? `border-radius:${el.borderRadius}px;` : '';
      const border = (el.strokeWidth > 0 && el.strokeColor !== 'transparent') ? `border:${el.strokeWidth}px ${el.strokeDash || 'solid'} ${el.strokeColor};` : '';
      const masks = {
        circle: 'clip-path:ellipse(50% 50% at 50% 50%);',
        roundRect: 'border-radius:22px;',
        diamond: 'clip-path:polygon(50% 0%, 100% 50%, 50% 100%, 0% 50%);',
        hexagon: 'clip-path:polygon(25% 0%, 75% 0%, 100% 50%, 75% 100%, 25% 100%, 0% 50%);',
        triangle: 'clip-path:polygon(50% 0%, 100% 100%, 0% 100%);',
        star5: 'clip-path:polygon(50% 0%, 61% 35%, 98% 35%, 68% 57%, 79% 91%, 50% 70%, 21% 91%, 32% 57%, 2% 35%, 39% 35%);'
      };
      const maskCss = masks[el.imageMask] || '';
      const cr = el.crop || { top: 0, right: 0, bottom: 0, left: 0 };
      const cropCss = (cr.top || cr.right || cr.bottom || cr.left)
        ? `clip-path:inset(${cr.top || 0}% ${cr.right || 0}% ${cr.bottom || 0}% ${cr.left || 0}%);` : '';
      return `<div class="slide-el" data-id="${el.id}" style="${baseStyle}${br}${border}${maskCss}overflow:hidden;"><img src="${el.src}" alt="${esc(el.altText || el.name)}" draggable="false" style="width:100%;height:100%;object-fit:${el.objectFit || 'cover'};display:block;pointer-events:none;${cropCss}"></div>`;
    }

    if (el.type === 'table') {
      const rows = el.cells || [[{ html: 'Header 1' }, { html: 'Header 2' }], [{ html: 'Cell 1' }, { html: 'Cell 2' }]];
      const ac = el.accentColor || theme.accent || '#4472C4';
      const fs = el.fontSize || 16;
      const trs = rows.map((row, ri) => {
        const tds = row.map((cell, ci) => {
          const isH = ri === 0 && el.headerRow !== false;
          const bg = cell.bg || (isH ? ac : (el.bandedRows && ri % 2 === 1 ? 'rgba(0,0,0,0.04)' : '#FFFFFF'));
          const fg = cell.color || (isH ? '#FFFFFF' : '#1F1F1F');
          const fw = isH || cell.bold ? 'font-weight:700;' : '';
          return `<td data-r="${ri}" data-c="${ci}" style="background:${bg};color:${fg};font-size:${fs}px;${fw}border-color:${el.strokeColor && el.strokeColor !== 'transparent' ? el.strokeColor : '#CBD5E1'};text-align:${cell.align || 'left'}">${cell.html || ''}</td>`;
        }).join('');
        return `<tr>${tds}</tr>`;
      }).join('');
      return `<div class="slide-el" data-id="${el.id}" style="${baseStyle}overflow:hidden;border-radius:${el.borderRadius || 4}px;"><table class="ppt-table">${trs}</table></div>`;
    }

    if (el.type === 'chart') {
      return `<div class="slide-el" data-id="${el.id}" style="${baseStyle}">${WP.renderChartSVG(el, theme)}</div>`;
    }

    if (el.type === 'smartart') {
      return `<div class="slide-el" data-id="${el.id}" style="${baseStyle}">${WP.renderSmartArtSVG(el, theme)}</div>`;
    }

    if (el.type === 'icon') {
      return `<div class="slide-el" data-id="${el.id}" style="${baseStyle}">${WP.renderIconSVG(el)}</div>`;
    }

    if (el.type === 'ink') {
      const paths = (el.strokes || []).map(st =>
        `<path d="${st.d}" fill="none" stroke="${st.color || '#E81123'}" stroke-width="${st.width || 4}" stroke-opacity="${st.opacity ?? 1}" stroke-linecap="round" stroke-linejoin="round"/>`
      ).join('');
      return `<div class="slide-el" data-id="${el.id}" style="${baseStyle}pointer-events:auto"><svg viewBox="0 0 ${el.w} ${el.h}" width="100%" height="100%" style="display:block;overflow:visible">${paths}</svg></div>`;
    }

    if (el.type === 'media') {
      if (el.mediaType === 'audio') {
        return `<div class="slide-el" data-id="${el.id}" style="${baseStyle}display:flex;align-items:center;justify-content:center;background:#1E293B;color:#fff;border-radius:10px;padding:10px;"><audio src="${el.src}" controls style="width:100%"></audio></div>`;
      }
      return `<div class="slide-el" data-id="${el.id}" style="${baseStyle}background:#000;border-radius:6px;overflow:hidden;"><video src="${el.src}" controls style="width:100%;height:100%;object-fit:contain"></video></div>`;
    }

    // Text / WordArt
    let boxBg = 'transparent';
    if (el.fillType === 'solid') boxBg = el.fillColor;
    else if (el.fillType === 'gradient') boxBg = `linear-gradient(${el.fillGradAngle ?? 135}deg, ${el.fillColor}, ${el.fillGradEnd || '#1F3864'})`;
    const border = (el.strokeWidth > 0 && el.strokeColor !== 'transparent') ? `border:${el.strokeWidth}px ${el.strokeDash || 'solid'} ${el.strokeColor};` : '';
    const br = el.borderRadius ? `border-radius:${el.borderRadius}px;` : '';
    const justify = el.valign === 'middle' ? 'center' : el.valign === 'bottom' ? 'flex-end' : 'flex-start';
    const colStyle = (el.columns && el.columns > 1) ? `column-count:${el.columns};column-gap:20px;display:block;` : `display:flex;flex-direction:column;justify-content:${justify};`;
    const wordArtExtra = el.type === 'wordart' && el.wordArtCss ? el.wordArtCss : '';
    const txtShadow = el.textShadow ? 'text-shadow:2px 2px 6px rgba(0,0,0,0.35);' : '';

    return `<div class="slide-el" data-id="${el.id}" style="${baseStyle}background:${boxBg};${border}${br}">
      <div class="el-text-content" style="width:100%;height:100%;padding:${el.padding ?? 8}px;${colStyle}font-family:${esc(el.fontFamily)};font-size:${el.fontSize || 22}px;color:${el.color || '#1F1F1F'};text-align:${el.align || 'left'};line-height:${el.lineHeight || 1.3};letter-spacing:${el.letterSpacing || 0}px;${txtShadow}${wordArtExtra}">${el.html || ''}</div>
    </div>`;
  };

  WP.renderMasterFooterHTML = function (slideIdx, deck) {
    const m = deck.master;
    const theme = WP.getThemeById(m.themeId, m.variantIdx);
    const parts = [];
    const fg = theme.mutedColor || '#666666';
    const w = m.width, h = m.height;
    if (m.showDate) {
      parts.push(`<div style="position:absolute;left:48px;bottom:16px;font-size:12px;color:${fg};pointer-events:none">${new Date().toLocaleDateString()}</div>`);
    }
    if (m.footerText) {
      parts.push(`<div style="position:absolute;left:50%;transform:translateX(-50%);bottom:16px;font-size:12px;color:${fg};pointer-events:none">${esc(m.footerText)}</div>`);
    }
    if (m.showSlideNumber) {
      parts.push(`<div style="position:absolute;right:48px;bottom:16px;font-size:12px;font-weight:600;color:${fg};pointer-events:none">${slideIdx + 1}</div>`);
    }
    const logos = (m.logoElements || []).map(el => WP.renderElementHTML(el, deck, 'mst_' + slideIdx)).join('');
    return logos + parts.join('');
  };

  WP.computeCanvasScale = function () {
    const vp = document.getElementById('canvas-viewport');
    const deck = WP.state.deck;
    if (!vp || !deck) return 0.7;
    if (WP.state.zoom !== 'fit' && typeof WP.state.zoom === 'number') {
      return WP.state.zoom;
    }
    const pad = 72;
    const availW = Math.max(200, vp.clientWidth - pad);
    const availH = Math.max(160, vp.clientHeight - pad);
    return Math.max(0.15, Math.min(availW / deck.master.width, availH / deck.master.height, 1.4));
  };

  WP.renderRulers = function (scale) {
    const rh = document.getElementById('ruler-h');
    const rv = document.getElementById('ruler-v');
    if (!rh || !rv) return;
    if (!WP.state.showRuler || WP.state.viewMode === 'sorter' || WP.state.viewMode === 'outline') {
      rh.classList.add('hidden');
      rv.classList.add('hidden');
      return;
    }
    rh.classList.remove('hidden');
    rv.classList.remove('hidden');

    const deck = WP.state.deck;
    const stage = document.getElementById('slide-stage-outer');
    const vp = document.getElementById('canvas-viewport');
    if (!stage || !vp || !deck) return;
    const sRect = stage.getBoundingClientRect();
    const vRect = vp.getBoundingClientRect();
    const offX = sRect.left - vRect.left;
    const offY = sRect.top - vRect.top;

    // Horizontal ruler
    let hHtml = `<svg width="${rh.clientWidth}" height="18" style="display:block">`;
    for (let px = 0; px <= deck.master.width; px += 48) {
      const sx = offX + px * scale;
      if (sx < 0 || sx > rh.clientWidth) continue;
      const major = px % 96 === 0;
      hHtml += `<line x1="${sx}" y1="${major ? 4 : 11}" x2="${sx}" y2="18" stroke="currentColor" stroke-opacity="0.45"/>`;
      if (major) hHtml += `<text x="${sx + 3}" y="11" font-size="9" fill="currentColor" opacity="0.65">${Math.round(px / 96)}"</text>`;
    }
    hHtml += '</svg>';
    rh.innerHTML = hHtml;

    // Vertical ruler
    let vHtml = `<svg width="18" height="${rv.clientHeight}" style="display:block">`;
    for (let py = 0; py <= deck.master.height; py += 48) {
      const sy = offY + py * scale;
      if (sy < 0 || sy > rv.clientHeight) continue;
      const major = py % 96 === 0;
      vHtml += `<line x1="${major ? 4 : 11}" y1="${sy}" x2="18" y2="${sy}" stroke="currentColor" stroke-opacity="0.45"/>`;
      if (major) vHtml += `<text x="2" y="${sy + 9}" font-size="8" fill="currentColor" opacity="0.65">${Math.round(py / 96)}</text>`;
    }
    vHtml += '</svg>';
    rv.innerHTML = vHtml;
  };

  WP.renderStage = function () {
    const deck = WP.state.deck;
    const slide = WP.getActiveSlide();
    const stage = document.getElementById('slide-stage');
    const outer = document.getElementById('slide-stage-outer');
    if (!deck || !slide || !stage || !outer) return;

    const scale = WP.computeCanvasScale();
    const w = deck.master.width, h = deck.master.height;
    outer.style.width = Math.round(w * scale) + 'px';
    outer.style.height = Math.round(h * scale) + 'px';

    stage.style.width = w + 'px';
    stage.style.height = h + 'px';
    stage.style.transform = `scale(${scale})`;

    const isMaster = WP.state.viewMode === 'master';
    document.getElementById('master-banner')?.classList.toggle('hidden', !isMaster);

    const bg = WP.renderBackgroundCSS(slide, deck);
    const extraBg = WP.renderBackgroundExtraStyle(slide, deck);
    stage.style.background = bg;
    if (extraBg) stage.style.cssText += ';' + extraBg;

    const decor = WP.renderThemeDecorSVG(slide, deck);
    const footer = isMaster ? '' : WP.renderMasterFooterHTML(WP.state.activeSlideIndex, deck);
    const activeEls = isMaster ? deck.master.logoElements : slide.elements;
    const elsHtml = activeEls.map(el => WP.renderElementHTML(el, deck, 'stg')).join('');
    const gridHtml = WP.state.showGrid ? '<div class="stage-grid-overlay"></div>' : '';
    const guidesHtml = '<div id="smart-guides-layer" class="stage-guides-layer"></div>';

    // Animation order badges
    let animBadges = '';
    if (!isMaster && WP.state.activeTab === 'animations' && slide.animations?.length) {
      slide.animations.forEach((a, i) => {
        const target = slide.elements.find(e => e.id === a.elementId);
        if (target && target.visible !== false) {
          animBadges += `<div class="anim-order-badge" style="left:${target.x - 8}px;top:${target.y - 8}px">${i + 1}</div>`;
        }
      });
    }

    stage.innerHTML = decor + footer + elsHtml + animBadges + gridHtml + guidesHtml + WP.renderSelectionOverlayHTML(activeEls);

    // Re-attach inline editing if active
    if (WP.state.editingId) {
      const edNode = stage.querySelector(`.slide-el[data-id="${WP.state.editingId}"]`);
      if (edNode) {
        WP.activateDomTextEditor(edNode, activeEls.find(e => e.id === WP.state.editingId));
      }
    }

    // Update Zoom label & Notes
    const zLabel = document.getElementById('zoom-label');
    if (zLabel) zLabel.textContent = Math.round(scale * 100) + '%';
    const notesEl = document.getElementById('notes-textarea');
    if (notesEl && document.activeElement !== notesEl) {
      notesEl.value = slide.notes || '';
    }

    // Drawing cursor
    stage.style.cursor = WP.state.drawTool !== 'select' ? 'crosshair' : 'default';
    requestAnimationFrame(() => WP.renderRulers(scale));
  };

  WP.renderSelectionOverlayHTML = function (elements) {
    const sel = elements.filter(e => WP.state.selectedIds.includes(e.id));
    if (!sel.length || WP.state.editingId) return '';

    if (sel.length === 1) {
      const el = sel[0];
      if (WP.state.cropMode && el.type === 'image') {
        const cr = el.crop || { top: 0, right: 0, bottom: 0, left: 0 };
        return `<div class="selection-overlay" style="left:${el.x}px;top:${el.y}px;width:${el.w}px;height:${el.h}px;transform:rotate(${el.rotation || 0}deg);border:2px dashed #111;">
          <div class="sel-handle" data-handle="cropN" style="top:${cr.top || 0}%;left:50%;width:22px;height:6px;border-radius:2px;background:#111;border-color:#fff;cursor:ns-resize" title="Drag to Crop Top"></div>
          <div class="sel-handle" data-handle="cropS" style="top:${100 - (cr.bottom || 0)}%;left:50%;width:22px;height:6px;border-radius:2px;background:#111;border-color:#fff;cursor:ns-resize" title="Drag to Crop Bottom"></div>
          <div class="sel-handle" data-handle="cropW" style="top:50%;left:${cr.left || 0}%;width:6px;height:22px;border-radius:2px;background:#111;border-color:#fff;cursor:ew-resize" title="Drag to Crop Left"></div>
          <div class="sel-handle" data-handle="cropE" style="top:50%;left:${100 - (cr.right || 0)}%;width:6px;height:22px;border-radius:2px;background:#111;border-color:#fff;cursor:ew-resize" title="Drag to Crop Right"></div>
        </div>`;
      }
      const adjHandle = (el.type === 'shape' && el.shapeType === 'roundRect')
        ? `<div class="sel-handle adj" data-handle="adj" style="top:0;left:${Math.min(50, Math.round((el.adj ?? 0.16) * 100))}%"></div>` : '';
      return `<div class="selection-overlay" style="left:${el.x}px;top:${el.y}px;width:${el.w}px;height:${el.h}px;transform:rotate(${el.rotation || 0}deg);">
        <div class="sel-rot-stem"></div>
        <div class="sel-handle rot" data-handle="rot" title="Rotate">↻</div>
        <div class="sel-handle nw" data-handle="nw"></div>
        <div class="sel-handle n" data-handle="n"></div>
        <div class="sel-handle ne" data-handle="ne"></div>
        <div class="sel-handle e" data-handle="e"></div>
        <div class="sel-handle se" data-handle="se"></div>
        <div class="sel-handle s" data-handle="s"></div>
        <div class="sel-handle sw" data-handle="sw"></div>
        <div class="sel-handle w" data-handle="w"></div>
        ${adjHandle}
      </div>`;
    }

    // Multi-selection bounding box
    const minX = Math.min(...sel.map(e => e.x));
    const minY = Math.min(...sel.map(e => e.y));
    const maxX = Math.max(...sel.map(e => e.x + e.w));
    const maxY = Math.max(...sel.map(e => e.y + e.h));
    return `<div class="selection-overlay" style="left:${minX}px;top:${minY}px;width:${maxX - minX}px;height:${maxY - minY}px;">
      <div class="sel-handle nw" data-handle="nw"></div>
      <div class="sel-handle ne" data-handle="ne"></div>
      <div class="sel-handle se" data-handle="se"></div>
      <div class="sel-handle sw" data-handle="sw"></div>
    </div>`;
  };

  WP.renderThumbnails = function () {
    const list = document.getElementById('slides-list');
    const deck = WP.state.deck;
    if (!list || !deck) return;

    if (WP.state.viewMode === 'outline') {
      list.innerHTML = deck.slides.map((s, idx) => {
        const titleEl = s.elements.find(e => e.name?.toLowerCase().includes('title')) || s.elements[0];
        const bodyEl = s.elements.find(e => e !== titleEl && (e.type === 'text'));
        const titleTxt = titleEl ? titleEl.html.replace(/<[^>]+>/g, '') : '';
        const bodyTxt = bodyEl ? bodyEl.html.replace(/<\/(p|li)>/gi, '\n').replace(/<[^>]+>/g, '').trim() : '';
        return `<div class="outline-item ${idx === WP.state.activeSlideIndex ? 'active' : ''}" data-sidx="${idx}">
          <div style="font-size:10px;color:var(--fg-muted);margin-bottom:2px">Slide ${idx + 1}</div>
          <input class="outline-title-input" data-o-title="${idx}" value="${esc(titleTxt)}" placeholder="Slide Title">
          <textarea class="outline-body-input" data-o-body="${idx}" placeholder="Outline text...">${esc(bodyTxt)}</textarea>
        </div>`;
      }).join('');
      return;
    }

    const w = deck.master.width, h = deck.master.height;
    const thumbScale = 166 / w;
    let lastSection = '';
    list.innerHTML = deck.slides.map((s, idx) => {
      let secHtml = '';
      if (s.section && s.section !== lastSection) {
        lastSection = s.section;
        secHtml = `<div class="section-header-item"><span>▾ ${esc(s.section)}</span></div>`;
      }
      const bg = WP.renderBackgroundCSS(s, deck);
      const decor = WP.renderThemeDecorSVG(s, deck);
      const els = s.elements.map(el => WP.renderElementHTML(el, deck, 'th_' + idx)).join('');
      const badges = [
        s.transition && s.transition.type !== 'none' ? '✨' : '',
        s.animations && s.animations.length ? '▶' : '',
        s.hidden ? '🚫' : ''
      ].filter(Boolean).join('');

      return `${secHtml}<div class="slide-thumb-row ${idx === WP.state.activeSlideIndex ? 'active' : ''} ${s.hidden ? 'hidden-slide' : ''}" draggable="true" data-slide-idx="${idx}">
        <div class="slide-thumb-num">${idx + 1}</div>
        <div class="slide-thumb-badges">${badges}</div>
        <div class="slide-thumb-box" style="aspect-ratio:${w}/${h}">
          <div class="slide-thumb-inner" style="width:${w}px;height:${h}px;background:${bg};transform:scale(${thumbScale})">
            ${decor}${els}
          </div>
        </div>
      </div>`;
    }).join('');
  };

  WP.renderSorterView = function () {
    const sv = document.getElementById('sorter-view');
    const deck = WP.state.deck;
    if (!sv || !deck) return;
    const w = deck.master.width, h = deck.master.height;
    const sScale = 220 / w;
    sv.innerHTML = `<div class="sorter-grid">${deck.slides.map((s, idx) => {
      const bg = WP.renderBackgroundCSS(s, deck);
      const decor = WP.renderThemeDecorSVG(s, deck);
      const els = s.elements.map(el => WP.renderElementHTML(el, deck, 'srt_' + idx)).join('');
      return `<div class="sorter-card ${idx === WP.state.activeSlideIndex ? 'active' : ''}" draggable="true" data-sorter-idx="${idx}">
        <div class="sorter-card-preview" style="aspect-ratio:${w}/${h}">
          <div style="width:${w}px;height:${h}px;background:${bg};transform:scale(${sScale});transform-origin:top left;pointer-events:none">${decor}${els}</div>
        </div>
        <div class="sorter-card-meta">
          <span><b>${idx + 1}</b> ${s.section ? '• ' + esc(s.section) : ''}</span>
          <span>${s.transition?.type && s.transition.type !== 'none' ? '✨ ' + s.transition.type : ''} ${s.hidden ? '(Hidden)' : ''}</span>
        </div>
      </div>`;
    }).join('')}</div>`;
  };

  WP.activateDomTextEditor = function (domNode, el) {
    if (!domNode || !el) return;
    domNode.classList.add('editing');
    const content = domNode.querySelector('.el-text-content');
    if (content) {
      content.setAttribute('contenteditable', 'true');
      content.style.pointerEvents = 'auto';
      content.onkeydown = (ev) => {
        if (ev.key === 'Tab') {
          ev.preventDefault();
          document.execCommand(ev.shiftKey ? 'outdent' : 'indent', false, null);
        }
      };
      content.focus();
    } else if (el.type === 'table') {
      domNode.querySelectorAll('td').forEach(td => {
        td.setAttribute('contenteditable', 'true');
      });
    }
  };

  WP.commitTextEdit = function () {
    if (!WP.state.editingId) return;
    const stage = document.getElementById('slide-stage');
    const slide = WP.getActiveSlide();
    const list = WP.state.viewMode === 'master' ? WP.state.deck.master.logoElements : slide?.elements;
    const el = list?.find(e => e.id === WP.state.editingId);
    const domNode = stage?.querySelector(`.slide-el[data-id="${WP.state.editingId}"]`);
    if (el && domNode) {
      const content = domNode.querySelector('.el-text-content');
      if (content) {
        el.html = content.innerHTML;
      } else if (el.type === 'table') {
        domNode.querySelectorAll('td').forEach(td => {
          const r = parseInt(td.dataset.r, 10), c = parseInt(td.dataset.c, 10);
          if (el.cells[r] && el.cells[r][c]) el.cells[r][c].html = td.innerHTML;
        });
      }
      WP.pushHistory('Edit Text');
    }
    WP.state.editingId = null;
  };

  // --- Stage Mouse Interaction (Select, Drag, Smart Guides, Resize, Rotate, Marquee, Freehand Ink) ---
  WP.initCanvasInteractions = function () {
    const stage = document.getElementById('slide-stage');
    const vp = document.getElementById('canvas-viewport');
    if (!stage || !vp) return;

    // Ctrl + Mouse Wheel -> Smooth Zoom In / Out
    vp.addEventListener('wheel', (e) => {
      if (!e.ctrlKey && !e.metaKey) return;
      e.preventDefault();
      const curScale = WP.computeCanvasScale();
      const delta = e.deltaY < 0 ? 0.1 : -0.1;
      const next = Math.max(0.25, Math.min(4.0, Math.round((curScale + delta) * 100) / 100));
      WP.state.zoom = next;
      const sl = document.getElementById('zoom-slider');
      if (sl) sl.value = Math.round(next * 100);
      WP.renderStage();
    }, { passive: false });

    function clientToSlide(clientX, clientY) {
      const r = stage.getBoundingClientRect();
      const scale = r.width / WP.state.deck.master.width;
      return {
        x: (clientX - r.left) / scale,
        y: (clientY - r.top) / scale,
        scale
      };
    }

    function getActiveList() {
      return WP.state.viewMode === 'master'
        ? WP.state.deck.master.logoElements
        : WP.getActiveSlide().elements;
    }

    function showSmartGuides(vLines, hLines) {
      const layer = document.getElementById('smart-guides-layer');
      if (!layer) return;
      layer.innerHTML = vLines.map(x => `<div class="smart-guide-v" style="left:${x}px"></div>`).join('')
        + hLines.map(y => `<div class="smart-guide-h" style="top:${y}px"></div>`).join('');
    }

    stage.addEventListener('dblclick', (e) => {
      if (WP.state.drawTool !== 'select') return;
      const elDom = e.target.closest('.slide-el');
      if (!elDom) return;
      const el = getActiveList().find(x => x.id === elDom.dataset.id);
      if (!el || el.locked) return;
      if (el.type === 'text' || el.type === 'wordart' || el.type === 'shape' || el.type === 'table') {
        WP.state.selectedIds = [el.id];
        WP.state.editingId = el.id;
        WP.renderStage();
      } else if (el.type === 'chart') {
        WP.state.rightPane = 'chart';
        WP.renderRightPane();
      } else if (el.type === 'smartart') {
        WP.state.rightPane = 'smartart';
        WP.renderRightPane();
      }
    });

    stage.addEventListener('mousedown', (e) => {
      if (e.button === 2) return; // right click handled separately
      // Spacebar + Left Drag OR Middle Mouse Button -> Pan Viewport
      if (e.button === 1 || (e.button === 0 && WP.state.spaceDown)) {
        e.preventDefault();
        const sx = e.clientX, sy = e.clientY;
        const sl = vp.scrollLeft, st = vp.scrollTop;
        vp.style.cursor = 'grabbing';
        const onPanMove = (ev) => {
          vp.scrollLeft = sl - (ev.clientX - sx);
          vp.scrollTop = st - (ev.clientY - sy);
        };
        const onPanUp = () => {
          vp.style.cursor = '';
          window.removeEventListener('mousemove', onPanMove);
          window.removeEventListener('mouseup', onPanUp);
        };
        window.addEventListener('mousemove', onPanMove);
        window.addEventListener('mouseup', onPanUp);
        return;
      }
      const pt = clientToSlide(e.clientX, e.clientY);
      const list = getActiveList();
      const deck = WP.state.deck;

      // Freehand Drawing Mode
      if (WP.state.drawTool !== 'select') {
        e.preventDefault();
        if (WP.state.drawTool === 'eraser') {
          const hitDom = e.target.closest('.slide-el');
          if (hitDom) {
            const hit = list.find(x => x.id === hitDom.dataset.id);
            if (hit && hit.type === 'ink') {
              const idx = list.indexOf(hit);
              list.splice(idx, 1);
              WP.pushHistory('Erase Ink');
              WP.renderAll();
            }
          }
          return;
        }
        const isHL = WP.state.drawTool === 'highlighter';
        const pts = [{ x: pt.x, y: pt.y }];
        const svgTmp = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
        svgTmp.setAttribute('style', 'position:absolute;inset:0;width:100%;height:100%;pointer-events:none;z-index:990');
        svgTmp.setAttribute('viewBox', `0 0 ${deck.master.width} ${deck.master.height}`);
        const pathEl = document.createElementNS('http://www.w3.org/2000/svg', 'path');
        pathEl.setAttribute('fill', 'none');
        pathEl.setAttribute('stroke', WP.state.drawColor);
        pathEl.setAttribute('stroke-width', isHL ? WP.state.drawWidth * 3.5 : WP.state.drawWidth);
        pathEl.setAttribute('stroke-opacity', isHL ? '0.38' : '1');
        pathEl.setAttribute('stroke-linecap', 'round');
        pathEl.setAttribute('stroke-linejoin', 'round');
        svgTmp.appendChild(pathEl);
        stage.appendChild(svgTmp);

        const onMove = (ev) => {
          const p = clientToSlide(ev.clientX, ev.clientY);
          pts.push({ x: p.x, y: p.y });
          pathEl.setAttribute('d', 'M ' + pts.map(q => `${q.x.toFixed(1)} ${q.y.toFixed(1)}`).join(' L '));
        };
        const onUp = () => {
          window.removeEventListener('mousemove', onMove);
          window.removeEventListener('mouseup', onUp);
          svgTmp.remove();
          if (pts.length > 1) {
            const pad = 16;
            const minX = Math.min(...pts.map(p => p.x)) - pad;
            const minY = Math.min(...pts.map(p => p.y)) - pad;
            const maxX = Math.max(...pts.map(p => p.x)) + pad;
            const maxY = Math.max(...pts.map(p => p.y)) + pad;
            const localD = 'M ' + pts.map(p => `${(p.x - minX).toFixed(1)} ${(p.y - minY).toFixed(1)}`).join(' L ');
            const inkEl = WP.defaultElement({
              type: 'ink', name: isHL ? 'Highlighter' : 'Ink Stroke',
              x: Math.round(minX), y: Math.round(minY),
              w: Math.max(20, Math.round(maxX - minX)),
              h: Math.max(20, Math.round(maxY - minY)),
              strokes: [{ d: localD, color: WP.state.drawColor, width: isHL ? WP.state.drawWidth * 3.5 : WP.state.drawWidth, opacity: isHL ? 0.38 : 1 }],
              html: ''
            });
            list.push(inkEl);
            WP.pushHistory('Draw Ink');
            WP.renderAll();
          }
        };
        window.addEventListener('mousemove', onMove);
        window.addEventListener('mouseup', onUp);
        return;
      }

      // If currently editing text and clicking inside same element, let native cursor work
      if (WP.state.editingId) {
        const curDom = e.target.closest('.slide-el');
        if (curDom && curDom.dataset.id === WP.state.editingId) return;
        WP.commitTextEdit();
      }

      // Check Handle Drag
      const handleEl = e.target.closest('.sel-handle');
      if (handleEl) {
        e.preventDefault();
        const hType = handleEl.dataset.handle;
        const selEls = list.filter(x => WP.state.selectedIds.includes(x.id) && !x.locked);
        if (!selEls.length) return;
        const startSnapshots = selEls.map(s => ({ id: s.id, x: s.x, y: s.y, w: s.w, h: s.h, rotation: s.rotation || 0, adj: s.adj ?? 0.16, crop: Object.assign({ top: 0, right: 0, bottom: 0, left: 0 }, s.crop) }));
        const boxMinX = Math.min(...startSnapshots.map(s => s.x));
        const boxMinY = Math.min(...startSnapshots.map(s => s.y));
        const boxMaxX = Math.max(...startSnapshots.map(s => s.x + s.w));
        const boxMaxY = Math.max(...startSnapshots.map(s => s.y + s.h));
        const cx = (boxMinX + boxMaxX) / 2;
        const cy = (boxMinY + boxMaxY) / 2;

        const onMove = (ev) => {
          const cur = clientToSlide(ev.clientX, ev.clientY);
          const dx = cur.x - pt.x;
          const dy = cur.y - pt.y;
          if (hType === 'rot' && selEls.length === 1) {
            let deg = Math.round((Math.atan2(cur.y - cy, cur.x - cx) * 180) / Math.PI + 90);
            if (ev.shiftKey) deg = Math.round(deg / 15) * 15;
            selEls[0].rotation = (deg + 360) % 360;
          } else if (hType === 'adj' && selEls.length === 1) {
            const s0 = startSnapshots[0];
            selEls[0].adj = Math.max(0, Math.min(0.5, s0.adj + dx / Math.max(40, s0.w)));
          } else if (hType.startsWith('crop') && selEls.length === 1) {
            const s0 = startSnapshots[0];
            const el = selEls[0];
            el.crop = Object.assign({ top: 0, right: 0, bottom: 0, left: 0 }, el.crop);
            if (hType === 'cropN') el.crop.top = Math.max(0, Math.min(45, Math.round(s0.crop.top + (dy / Math.max(40, s0.h)) * 100)));
            if (hType === 'cropS') el.crop.bottom = Math.max(0, Math.min(45, Math.round(s0.crop.bottom - (dy / Math.max(40, s0.h)) * 100)));
            if (hType === 'cropW') el.crop.left = Math.max(0, Math.min(45, Math.round(s0.crop.left + (dx / Math.max(40, s0.w)) * 100)));
            if (hType === 'cropE') el.crop.right = Math.max(0, Math.min(45, Math.round(s0.crop.right - (dx / Math.max(40, s0.w)) * 100)));
          } else if (selEls.length === 1) {
            const s0 = startSnapshots[0];
            const el = selEls[0];
            let nx = s0.x, ny = s0.y, nw = s0.w, nh = s0.h;
            const sym = ev.ctrlKey || ev.metaKey; // Ctrl+Drag resizes symmetrically from center
            if (sym) {
              if (hType.includes('e')) { nw = Math.max(20, s0.w + dx * 2); nx = s0.x - (nw - s0.w) / 2; }
              if (hType.includes('w')) { nw = Math.max(20, s0.w - dx * 2); nx = s0.x - (nw - s0.w) / 2; }
              if (hType.includes('s')) { nh = Math.max(16, s0.h + dy * 2); ny = s0.y - (nh - s0.h) / 2; }
              if (hType.includes('n')) { nh = Math.max(16, s0.h - dy * 2); ny = s0.y - (nh - s0.h) / 2; }
            } else {
              if (hType.includes('e')) nw = Math.max(20, s0.w + dx);
              if (hType.includes('s')) nh = Math.max(16, s0.h + dy);
              if (hType.includes('w')) { nw = Math.max(20, s0.w - dx); nx = s0.x + (s0.w - nw); }
              if (hType.includes('n')) { nh = Math.max(16, s0.h - dy); ny = s0.y + (s0.h - nh); }
            }
            if (ev.shiftKey && (hType.length === 2)) {
              const ratio = s0.w / Math.max(1, s0.h);
              const newH = Math.round(nw / ratio);
              if (sym) ny -= (newH - nh) / 2;
              else if (hType.includes('n')) ny -= (newH - nh);
              nh = newH;
            }
            el.x = Math.round(nx); el.y = Math.round(ny);
            el.w = Math.round(nw); el.h = Math.round(nh);
          } else {
            // Multi resize
            const bw = Math.max(20, boxMaxX - boxMinX);
            const bh = Math.max(20, boxMaxY - boxMinY);
            let nbx = boxMinX, nby = boxMinY, nbw = bw, nbh = bh;
            if (hType.includes('e')) nbw = Math.max(30, bw + dx);
            if (hType.includes('s')) nbh = Math.max(30, bh + dy);
            if (hType.includes('w')) { nbw = Math.max(30, bw - dx); nbx = boxMinX + (bw - nbw); }
            if (hType.includes('n')) { nbh = Math.max(30, bh - dy); nby = boxMinY + (bh - nbh); }
            const sx = nbw / bw, sy = nbh / bh;
            selEls.forEach((el, idx) => {
              const s0 = startSnapshots[idx];
              el.x = Math.round(nbx + (s0.x - boxMinX) * sx);
              el.y = Math.round(nby + (s0.y - boxMinY) * sy);
              el.w = Math.max(16, Math.round(s0.w * sx));
              el.h = Math.max(16, Math.round(s0.h * sy));
            });
          }
          WP.renderStage();
        };
        const onUp = () => {
          window.removeEventListener('mousemove', onMove);
          window.removeEventListener('mouseup', onUp);
          WP.pushHistory('Transform Object');
          WP.renderAll();
        };
        window.addEventListener('mousemove', onMove);
        window.addEventListener('mouseup', onUp);
        return;
      }

      // Check Element Click & Drag
      const elDom = e.target.closest('.slide-el');
      if (elDom) {
        e.preventDefault();
        const clickedId = elDom.dataset.id;
        const clickedEl = list.find(x => x.id === clickedId);
        if (!clickedEl) return;

        // Format Painter Apply!
        if (WP.state.formatPainter) {
          const fp = WP.state.formatPainter;
          Object.assign(clickedEl, {
            fillType: fp.fillType, fillColor: fp.fillColor, fillGradEnd: fp.fillGradEnd,
            strokeColor: fp.strokeColor, strokeWidth: fp.strokeWidth, strokeDash: fp.strokeDash,
            fontFamily: fp.fontFamily, fontSize: fp.fontSize, color: fp.color,
            shadow: WP.deepClone(fp.shadow), opacity: fp.opacity
          });
          WP.state.formatPainter = null;
          WP.pushHistory('Format Painter');
          WP.renderAll();
          WP.toast('Style applied');
          return;
        }

        // Select group siblings if grouped
        const groupIds = clickedEl.groupId
          ? list.filter(x => x.groupId === clickedEl.groupId).map(x => x.id)
          : [clickedId];

        if (e.shiftKey || e.ctrlKey || e.metaKey) {
          if (e.shiftKey) {
            if (WP.state.selectedIds.includes(clickedId)) {
              WP.state.selectedIds = WP.state.selectedIds.filter(id => !groupIds.includes(id));
            } else {
              WP.state.selectedIds = Array.from(new Set([...WP.state.selectedIds, ...groupIds]));
            }
          } else if (!WP.state.selectedIds.includes(clickedId)) {
            WP.state.selectedIds = Array.from(new Set([...WP.state.selectedIds, ...groupIds]));
          }
        } else if (!WP.state.selectedIds.includes(clickedId)) {
          WP.state.selectedIds = groupIds;
        }

        WP.renderRibbon();
        WP.renderStage();
        if (WP.state.rightPane === 'format') WP.renderRightPane();

        const movable = list.filter(x => WP.state.selectedIds.includes(x.id) && !x.locked);
        if (!movable.length) return;
        let starts = movable.map(m => ({ el: m, x: m.x, y: m.y }));
        let moved = false;
        let dupCloned = false;

        // Precompute snap targets (slide center/edges + other elements)
        const others = list.filter(x => !WP.state.selectedIds.includes(x.id) && x.visible !== false);
        const snapX = [0, deck.master.width / 2, deck.master.width];
        const snapY = [0, deck.master.height / 2, deck.master.height];
        others.forEach(o => {
          snapX.push(o.x, o.x + o.w / 2, o.x + o.w);
          snapY.push(o.y, o.y + o.h / 2, o.y + o.h);
        });

        const onMove = (ev) => {
          const cur = clientToSlide(ev.clientX, ev.clientY);
          let dx = cur.x - pt.x;
          let dy = cur.y - pt.y;
          if (Math.abs(dx) > 2 || Math.abs(dy) > 2) moved = true;
          if (!moved) return;

          // Ctrl + Drag -> Duplicate-on-the-fly (authentic PowerPoint shortcut!)
          if ((ev.ctrlKey || ev.metaKey) && !dupCloned) {
            dupCloned = true;
            const clones = movable.map(orig => {
              const c = WP.deepClone(orig);
              c.id = WP.uid('el');
              list.push(c);
              return c;
            });
            WP.state.selectedIds = clones.map(c => c.id);
            starts = clones.map(c => ({ el: c, x: c.x, y: c.y }));
          }

          // Shift + Drag -> Orthogonal axis lock (horizontal or vertical only)
          if (ev.shiftKey) {
            if (Math.abs(dx) >= Math.abs(dy)) dy = 0;
            else dx = 0;
          }

          if (WP.state.snapToGrid && WP.state.showGrid && !ev.altKey) {
            dx = Math.round(dx / 16) * 16;
            dy = Math.round(dy / 16) * 16;
          }

          const vGuides = [], hGuides = [];
          if (WP.state.smartGuides && starts.length === 1 && !ev.altKey) {
            const s0 = starts[0];
            let candX = s0.x + dx;
            let candY = s0.y + dy;
            const myX = [0, s0.el.w / 2, s0.el.w];
            const myY = [0, s0.el.h / 2, s0.el.h];
            let bestDx = 999, bestGx = null;
            for (const tx of snapX) {
              for (const mx of myX) {
                const diff = tx - (candX + mx);
                if (Math.abs(diff) < 7 && Math.abs(diff) < Math.abs(bestDx)) {
                  bestDx = diff; bestGx = tx;
                }
              }
            }
            if (bestGx !== null) { dx += bestDx; vGuides.push(bestGx); }

            let bestDy = 999, bestGy = null;
            for (const ty of snapY) {
              for (const my of myY) {
                const diff = ty - (candY + my);
                if (Math.abs(diff) < 7 && Math.abs(diff) < Math.abs(bestDy)) {
                  bestDy = diff; bestGy = ty;
                }
              }
            }
            if (bestGy !== null) { dy += bestDy; hGuides.push(bestGy); }
          }

          starts.forEach(s => {
            s.el.x = Math.round(s.x + dx);
            s.el.y = Math.round(s.y + dy);
          });
          WP.renderStage();
          showSmartGuides(vGuides, hGuides);
        };

        const onUp = () => {
          window.removeEventListener('mousemove', onMove);
          window.removeEventListener('mouseup', onUp);
          showSmartGuides([], []);
          if (moved) {
            WP.pushHistory('Move Object');
            WP.renderThumbnails();
            if (WP.state.rightPane === 'format') WP.renderRightPane();
          }
        };
        window.addEventListener('mousemove', onMove);
        window.addEventListener('mouseup', onUp);
        return;
      }

      // Empty Stage Click -> Marquee Selection
      WP.state.selectedIds = [];
      WP.renderRibbon();
      WP.renderStage();
      if (WP.state.rightPane === 'format') WP.renderRightPane();

      const mBox = document.createElement('div');
      mBox.className = 'marquee-box';
      stage.appendChild(mBox);

      const onMove = (ev) => {
        const cur = clientToSlide(ev.clientX, ev.clientY);
        const x = Math.min(pt.x, cur.x), y = Math.min(pt.y, cur.y);
        const w = Math.abs(cur.x - pt.x), h = Math.abs(cur.y - pt.y);
        mBox.style.left = x + 'px';
        mBox.style.top = y + 'px';
        mBox.style.width = w + 'px';
        mBox.style.height = h + 'px';
      };
      const onUp = (ev) => {
        window.removeEventListener('mousemove', onMove);
        window.removeEventListener('mouseup', onUp);
        const cur = clientToSlide(ev.clientX, ev.clientY);
        mBox.remove();
        const x1 = Math.min(pt.x, cur.x), y1 = Math.min(pt.y, cur.y);
        const x2 = Math.max(pt.x, cur.x), y2 = Math.max(pt.y, cur.y);
        if (x2 - x1 > 6 || y2 - y1 > 6) {
          WP.state.selectedIds = list.filter(el =>
            el.visible !== false && !(el.x + el.w < x1 || el.x > x2 || el.y + el.h < y1 || el.y > y2)
          ).map(el => el.id);
          WP.renderRibbon();
          WP.renderStage();
        }
      };
      window.addEventListener('mousemove', onMove);
      window.addEventListener('mouseup', onUp);
    });
  };
})(window);
