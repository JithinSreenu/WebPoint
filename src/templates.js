// WebPoint — PPTX Template Hub, Ordered Image Slot Automation & CSV/TXT Data-to-Image Generator
(function (global) {
  'use strict';
  const WP = (global.WP = global.WP || {});

  function esc(s) {
    return String(s ?? '').replace(/[&<>"]/g, m => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[m]));
  }

  function arrayBufferToBase64(buf) {
    const bytes = new Uint8Array(buf);
    let bin = '';
    const chunk = 0x8000;
    for (let i = 0; i < bytes.length; i += chunk) {
      bin += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
    }
    return btoa(bin);
  }

  // --- Parse CSV / Delimited TXT cleanly ---
  WP.parseDelimitedText = function (rawText) {
    const lines = String(rawText || '').trim().split(/\r?\n/).filter(l => l.trim().length > 0);
    if (!lines.length) return { headers: [], rows: [] };
    const sample = lines[0];
    const counts = { ',': (sample.match(/,/g) || []).length, '\t': (sample.match(/\t/g) || []).length, ';': (sample.match(/;/g) || []).length, '|': (sample.match(/\|/g) || []).length };
    const delim = Object.entries(counts).sort((a, b) => b[1] - a[1])[0][1] > 0
      ? Object.entries(counts).sort((a, b) => b[1] - a[1])[0][0]
      : ',';

    const splitLine = (line) => {
      const out = [];
      let cur = '', inQ = false;
      for (let i = 0; i < line.length; i++) {
        const ch = line[i];
        if (ch === '"') { inQ = !inQ; continue; }
        if (ch === delim && !inQ) { out.push(cur.trim()); cur = ''; continue; }
        cur += ch;
      }
      out.push(cur.trim());
      return out;
    };

    const headers = splitLine(lines[0]);
    const rows = lines.slice(1).map(splitLine);
    return { headers, rows, delim };
  };

  // --- Render CSV/TXT Data into a High-DPI PNG DataURL ---
  WP.renderCsvToPngDataUrl = async function ({ rawText, visualType = 'column', title = 'Data Summary', width = 960, height = 560, palette }) {
    const { headers, rows } = WP.parseDelimitedText(rawText);
    if (!headers.length || !rows.length) throw new Error('CSV/TXT needs at least a header row and 1 data row');
    const pal = palette || ['#C43E1C', '#1F3864', '#0078D4', '#107C10', '#FFB900', '#8764B8'];

    let svgBody = '';
    if (visualType === 'table') {
      const rowH = Math.min(48, Math.max(26, (height - 90) / (rows.length + 1)));
      const colW = (width - 60) / headers.length;
      const startY = 64;
      let tbl = `<rect width="${width}" height="${height}" rx="12" fill="#FFFFFF"/>
        <text x="${width / 2}" y="38" text-anchor="middle" font-size="22" font-weight="700" fill="#1F3864">${esc(title)}</text>`;
      headers.forEach((h, ci) => {
        const x = 30 + ci * colW;
        tbl += `<rect x="${x}" y="${startY}" width="${colW - 2}" height="${rowH}" fill="${pal[1]}" rx="4"/>
          <text x="${x + 12}" y="${startY + rowH * 0.65}" font-size="14" font-weight="700" fill="#FFFFFF">${esc(h)}</text>`;
      });
      rows.slice(0, 12).forEach((r, ri) => {
        const y = startY + (ri + 1) * (rowH + 2);
        const bg = ri % 2 === 0 ? '#F4F6FA' : '#FFFFFF';
        r.forEach((val, ci) => {
          const x = 30 + ci * colW;
          tbl += `<rect x="${x}" y="${y}" width="${colW - 2}" height="${rowH}" fill="${bg}" stroke="#E2E8F0"/>
            <text x="${x + 12}" y="${y + rowH * 0.65}" font-size="13" fill="#1E293B">${esc(val ?? '')}</text>`;
        });
      });
      svgBody = `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}" style="font-family:'Segoe UI',Arial,sans-serif">${tbl}</svg>`;
    } else if (visualType === 'cards') {
      const items = rows.slice(0, 6);
      const cols = Math.min(3, items.length);
      const cw = (width - 60 - (cols - 1) * 18) / cols;
      const numRows = Math.ceil(items.length / cols);
      const ch = (height - 100 - (numRows - 1) * 18) / numRows;
      let cards = `<rect width="${width}" height="${height}" rx="12" fill="#F8FAFC"/>
        <text x="${width / 2}" y="42" text-anchor="middle" font-size="24" font-weight="700" fill="#0F172A">${esc(title)}</text>`;
      items.forEach((r, idx) => {
        const c = idx % cols, rw = Math.floor(idx / cols);
        const x = 30 + c * (cw + 18), y = 70 + rw * (ch + 18);
        const col = pal[idx % pal.length];
        cards += `<rect x="${x}" y="${y}" width="${cw}" height="${ch}" rx="12" fill="#FFFFFF" stroke="#E2E8F0" stroke-width="2"/>
          <rect x="${x}" y="${y}" width="${cw}" height="8" rx="4" fill="${col}"/>
          <text x="${x + cw / 2}" y="${y + ch * 0.45}" text-anchor="middle" font-size="34" font-weight="800" fill="${col}">${esc(r[1] || r[0])}</text>
          <text x="${x + cw / 2}" y="${y + ch * 0.72}" text-anchor="middle" font-size="16" font-weight="600" fill="#475569">${esc(r[0])}</text>
          ${r[2] ? `<text x="${x + cw / 2}" y="${y + ch * 0.88}" text-anchor="middle" font-size="13" fill="#64748B">${esc(r[2])}</text>` : ''}`;
      });
      svgBody = `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}" style="font-family:'Segoe UI',Arial,sans-serif">${cards}</svg>`;
    } else {
      // Chart SVG via existing WP.renderChartSVG!
      const categories = rows.map(r => r[0] || '');
      const series = [];
      for (let ci = 1; ci < headers.length; ci++) {
        series.push({
          name: headers[ci] || ('Series ' + ci),
          color: pal[(ci - 1) % pal.length],
          values: rows.map(r => parseFloat(String(r[ci] || '0').replace(/[^0-9.\-]/g, '')) || 0)
        });
      }
      if (!series.length) throw new Error('Need at least 2 columns (Category, Value) for a chart');
      const innerSvg = WP.renderChartSVG({
        w: width, h: height, chartType: visualType, title,
        categories, series, showLegend: true, showValues: true,
        fillType: 'solid', fillColor: '#FFFFFF', color: '#1E293B', borderRadius: 12
      }, { palette: pal, bodyColor: '#1E293B' });
      svgBody = innerSvg.replace('<svg ', '<svg xmlns="http://www.w3.org/2000/svg" ');
    }

    const img = new Image();
    const url = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svgBody);
    await new Promise((res, rej) => { img.onload = res; img.onerror = rej; img.src = url; });
    const dpr = 2; // 2x HiDPI crisp chart/table PNG
    const canvas = document.createElement('canvas');
    canvas.width = width * dpr; canvas.height = height * dpr;
    const ctx = canvas.getContext('2d');
    ctx.scale(dpr, dpr);
    ctx.drawImage(img, 0, 0, width, height);
    return canvas.toDataURL('image/png');
  };

  // --- Standalone & Slot-Integrated CSV/TXT -> Image Modal ---
  WP.openCsvToImageModal = function (onConfirmPng = null, targetW = 960, targetH = 560) {
    const sampleCsv = 'Quarter,Revenue ($M),Target ($M)\nQ1,4.2,3.8\nQ2,6.1,5.5\nQ3,8.4,7.2\nQ4,11.6,9.8';
    WP.openModal('CSV / TXT Data → Visual Image Generator', `
      <div style="display:grid;grid-template-columns:1fr 1fr;gap:14px">
        <div style="display:flex;flex-direction:column;gap:8px">
          <div class="prop-row">
            <button class="btn-secondary" id="csv-upload-file">📂 Load .csv / .txt File</button>
            <select id="csv-vis-type" class="rib-select">
              <option value="column">Column Chart Image</option>
              <option value="bar">Bar Chart Image</option>
              <option value="line">Line Chart Image</option>
              <option value="area">Area Chart Image</option>
              <option value="pie">Pie Chart Image</option>
              <option value="doughnut">Doughnut Chart Image</option>
              <option value="table">Styled Data Table Image</option>
              <option value="cards">KPI Metric Cards Image</option>
            </select>
          </div>
          <div class="prop-field"><label>Visual Title</label><input type="text" id="csv-title" value="Performance Overview"></div>
          <div class="prop-field"><label>CSV or Delimited TXT Data (comma, tab, semicolon, or pipe)</label>
            <textarea id="csv-raw" rows="8" style="font-family:Consolas,monospace;font-size:11px">${sampleCsv}</textarea>
          </div>
          <div class="prop-grid-2">
            <div class="prop-field"><label>Width (px)</label><input type="number" id="csv-w" value="${targetW}"></div>
            <div class="prop-field"><label>Height (px)</label><input type="number" id="csv-h" value="${targetH}"></div>
          </div>
          <button class="btn-primary" id="csv-render-btn">⚡ Generate Preview Image</button>
        </div>
        <div style="display:flex;flex-direction:column;gap:8px;align-items:center;justify-content:center;border:1px solid var(--border-color);border-radius:8px;padding:10px;background:var(--bg-surface-2)">
          <div style="font-size:11px;color:var(--fg-muted)">Generated Image Preview</div>
          <img id="csv-preview-img" style="max-width:100%;max-height:280px;border-radius:6px;box-shadow:var(--shadow-sm)" alt="Preview">
        </div>
      </div>`, `
      <button class="btn-secondary" id="csv-dl-png">💾 Download PNG</button>
      <button class="btn-primary" id="csv-apply-btn">${onConfirmPng ? '✓ Use Image in Slot' : '✓ Insert Image on Slide'}</button>
      <button class="btn-secondary" id="modal-close-btn">Cancel</button>`);

    let latestPng = null;
    const renderPreview = async () => {
      try {
        const rawText = document.getElementById('csv-raw').value;
        const visualType = document.getElementById('csv-vis-type').value;
        const title = document.getElementById('csv-title').value;
        const width = Math.max(300, parseInt(document.getElementById('csv-w').value, 10) || 960);
        const height = Math.max(200, parseInt(document.getElementById('csv-h').value, 10) || 560);
        latestPng = await WP.renderCsvToPngDataUrl({ rawText, visualType, title, width, height });
        document.getElementById('csv-preview-img').src = latestPng;
      } catch (err) {
        WP.toast('CSV parse error: ' + err.message);
      }
    };
    renderPreview();

    document.getElementById('csv-upload-file').onclick = () => {
      const inp = document.createElement('input');
      inp.type = 'file'; inp.accept = '.csv,.txt,.tsv';
      inp.onchange = () => {
        const f = inp.files && inp.files[0];
        if (!f) return;
        const r = new FileReader();
        r.onload = () => { document.getElementById('csv-raw').value = r.result; renderPreview(); };
        r.readAsText(f);
      };
      inp.click();
    };
    document.getElementById('csv-render-btn').onclick = renderPreview;
    document.getElementById('csv-vis-type').onchange = renderPreview;
    document.getElementById('csv-dl-png').onclick = () => {
      if (!latestPng) return;
      const a = document.createElement('a'); a.href = latestPng; a.download = 'csv_visual.png'; a.click();
    };
    document.getElementById('csv-apply-btn').onclick = async () => {
      await renderPreview();
      if (!latestPng) return;
      WP.closeModal();
      if (onConfirmPng) {
        onConfirmPng(latestPng, document.getElementById('csv-raw').value);
      } else {
        WP.insertElement({
          type: 'image', name: document.getElementById('csv-title').value || 'CSV Visual',
          src: latestPng, x: 160, y: 140, w: 680, h: 400, html: ''
        });
      }
    };
  };

  // --- Step 1: Upload PPTX & Configure Replaceable Slide/Image Slots ---
  WP.openUploadTemplateWizard = function (existingDeck = null) {
    let parsedDeck = existingDeck ? WP.deepClone(existingDeck) : null;
    let rawBase64 = null;
    let tplName = parsedDeck ? (parsedDeck.title + ' Template') : 'My PPTX Template';

    const renderWizardBody = () => {
      if (!parsedDeck) {
        return `<div style="text-align:center;padding:30px 16px">
          <div style="font-size:38px;margin-bottom:10px">📤</div>
          <h3 style="margin:0 0 8px">Upload Any PowerPoint (.pptx) as a Reusable Template</h3>
          <p style="color:var(--fg-secondary);max-width:480px;margin:0 auto 18px">
            Choose a <code>.pptx</code> or <code>.webpoint.json</code> file. Next, select which slides and which images should become automated replacement slots (or CSV/TXT data-image slots).
          </p>
          <div style="display:flex;gap:10px;justify-content:center">
            <button class="btn-primary" id="wiz-pick-pptx">📂 Choose .pptx / .webpoint File</button>
            <button class="btn-secondary" id="wiz-use-current">Use Current Open Presentation</button>
          </div>
        </div>`;
      }

      // Collect {{token}} text placeholders across all slides
      const foundTokens = WP.scanDeckTextTokens(parsedDeck);
      const tokenBanner = foundTokens.length
        ? `<div class="prop-section" style="padding:8px 10px;background:var(--bg-surface-2)">
            <div style="font-size:11px;font-weight:700;color:var(--ppt-accent-text)">📝 Detected ${foundTokens.length} Text Placeholder Token(s):</div>
            <div style="font-size:11px;color:var(--fg-secondary);margin-top:3px">${foundTokens.map(t => `<code>{{${esc(t)}}}</code>`).join(' &nbsp; ')}</div>
          </div>`
        : '';

      // Collect all image elements across slides
      const slideBlocks = parsedDeck.slides.map((s, sIdx) => {
        const imgs = s.elements.filter(e => e.type === 'image');
        if (!imgs.length) {
          return `<div class="prop-section" style="opacity:0.6">
            <div class="prop-row"><b>Slide ${sIdx + 1}</b><span>No image elements on this slide (kept unchanged)</span></div>
          </div>`;
        }
        return `<div class="prop-section">
          <div class="prop-title">Slide ${sIdx + 1} (${imgs.length} image${imgs.length > 1 ? 's' : ''})</div>
          ${imgs.map((img, iIdx) => `
            <div style="display:flex;align-items:center;gap:10px;padding:6px;border:1px solid var(--border-light);border-radius:6px;background:var(--bg-surface)">
              <input type="checkbox" class="wiz-slot-chk" data-sidx="${sIdx}" data-elid="${img.id}" checked>
              <img src="${img.src}" style="width:68px;height:44px;object-fit:cover;border-radius:4px;border:1px solid var(--border-color)">
              <div style="flex:1;display:grid;grid-template-columns:1.3fr 1fr 70px;gap:6px;align-items:center">
                <input type="text" class="wiz-slot-name" data-elid="${img.id}" value="${esc('Slide ' + (sIdx + 1) + ' - ' + (img.name || ('Image ' + (iIdx + 1))))}" placeholder="Slot Name">
                <select class="wiz-slot-mode" data-elid="${img.id}">
                  <option value="manual">Manual Image Upload</option>
                  <option value="csv">CSV / TXT Data-Image Slot</option>
                </select>
                <input type="number" class="wiz-slot-order" data-elid="${img.id}" min="1" value="${sIdx * 10 + iIdx + 1}" title="Replacement Order">
              </div>
            </div>`).join('')}
        </div>`;
      }).join('');

      return `<div style="display:flex;flex-direction:column;gap:10px">
        <div class="prop-field"><label>Template Name</label><input type="text" id="wiz-tpl-name" value="${esc(tplName)}"></div>
        ${tokenBanner}
        <div style="font-size:12px;color:var(--fg-secondary)">Select which slides &amp; images to configure as dynamic replacement slots, set their <b>Source Type</b> (Manual Upload vs CSV/TXT Data Slot), and set their <b>Order</b>:</div>
        <div style="max-height:330px;overflow-y:auto;display:flex;flex-direction:column;gap:8px">${slideBlocks}</div>
      </div>`;
    };

    const refreshModal = () => {
      WP.openModal('Create Automated PPTX Template', renderWizardBody(), parsedDeck
        ? `<button class="btn-primary" id="wiz-save-tpl">✓ Save Configured Template</button><button class="btn-secondary" id="modal-close-btn">Cancel</button>`
        : `<button class="btn-secondary" id="modal-close-btn">Cancel</button>`);

      const body = document.getElementById('modal-body');
      const pickBtn = body.querySelector('#wiz-pick-pptx');
      if (pickBtn) {
        pickBtn.onclick = () => {
          const inp = document.createElement('input');
          inp.type = 'file'; inp.accept = '.pptx,.json,.webpoint';
          inp.onchange = async () => {
            const f = inp.files && inp.files[0];
            if (!f) return;
            const buf = await f.arrayBuffer();
            tplName = f.name.replace(/\.(pptx|json|webpoint)$/i, '');
            if (f.name.toLowerCase().endsWith('.pptx')) {
              rawBase64 = arrayBufferToBase64(buf);
              parsedDeck = await WP.importPPTX(buf, f.name);
            } else {
              parsedDeck = JSON.parse(new TextDecoder().decode(buf));
            }
            refreshModal();
          };
          inp.click();
        };
      }
      const curBtn = body.querySelector('#wiz-use-current');
      if (curBtn) {
        curBtn.onclick = () => {
          parsedDeck = WP.deepClone(WP.state.deck);
          tplName = (parsedDeck.title || 'Template') + ' Template';
          refreshModal();
        };
      }
      const saveBtn = document.getElementById('wiz-save-tpl');
      if (saveBtn) {
        saveBtn.onclick = async () => {
          const name = document.getElementById('wiz-tpl-name').value.trim() || tplName;
          const slots = [];
          document.querySelectorAll('.wiz-slot-chk:checked').forEach(chk => {
            const sIdx = parseInt(chk.dataset.sidx, 10);
            const elId = chk.dataset.elid;
            const el = parsedDeck.slides[sIdx].elements.find(e => e.id === elId);
            slots.push({
              id: WP.uid('slot'),
              slideIdx: sIdx,
              elementId: elId,
              slotName: document.querySelector(`.wiz-slot-name[data-elid="${elId}"]`).value.trim() || ('Slide ' + (sIdx + 1) + ' Image'),
              sourceMode: document.querySelector(`.wiz-slot-mode[data-elid="${elId}"]`).value,
              order: parseInt(document.querySelector(`.wiz-slot-order[data-elid="${elId}"]`).value, 10) || 1,
              w: el.w, h: el.h,
              pptxRelsPath: parsedDeck.slides[sIdx].pptxRelsPath || null,
              pptxRelId: el.pptxRelId || null,
              defaultPreview: el.src
            });
          });
          slots.sort((a, b) => a.slideIdx - b.slideIdx || a.order - b.order);
          const textTokens = WP.scanDeckTextTokens(parsedDeck);
          const tpl = {
            id: WP.uid('ctpl'),
            name,
            createdAt: new Date().toISOString(),
            slidesCount: parsedDeck.slides.length,
            deck: parsedDeck,
            rawBase64,
            imageSlots: slots,
            textTokens
          };
          await WP.saveCustomTemplate(tpl);
          WP.closeModal();
          WP.toast(`Saved template "${name}" with ${slots.length} image slot(s) and ${textTokens.length} text token(s)!`);
          WP.openRunTemplateDialog(tpl.id);
        };
      }
    };
    refreshModal();
  };

  // --- Text Placeholder Token Scanning & Replacement ---
  WP.scanDeckTextTokens = function (deck) {
    const found = new Set();
    const rx = /\{\{([a-zA-Z0-9_.\- ]+)\}\}/g;
    const scanStr = (str) => {
      if (!str) return;
      let m;
      rx.lastIndex = 0;
      while ((m = rx.exec(String(str))) !== null) found.add(m[1].trim());
    };
    scanStr(deck?.title);
    (deck?.slides || []).forEach(s => {
      scanStr(s.notes);
      (s.elements || []).forEach(el => {
        scanStr(el.html);
        scanStr(el.title);
        if (Array.isArray(el.cells)) el.cells.forEach(r => r.forEach(c => scanStr(c.html)));
      });
    });
    return Array.from(found);
  };

  WP.replaceTextTokensInDeck = function (deck, tokenMap) {
    if (!deck || !tokenMap) return deck;
    const keys = Object.keys(tokenMap);
    if (!keys.length) return deck;
    const replStr = (str, escapeHtml = false) => {
      if (!str) return str;
      return String(str).replace(/\{\{([a-zA-Z0-9_.\- ]+)\}\}/g, (full, rawKey) => {
        const k = rawKey.trim();
        if (Object.prototype.hasOwnProperty.call(tokenMap, k) && tokenMap[k] !== undefined && tokenMap[k] !== '') {
          const val = String(tokenMap[k]);
          return escapeHtml ? esc(val) : val;
        }
        return full;
      });
    };
    deck.title = replStr(deck.title, false);
    (deck.slides || []).forEach(s => {
      s.notes = replStr(s.notes, false);
      (s.elements || []).forEach(el => {
        if (el.html) el.html = replStr(el.html, true);
        if (el.title) el.title = replStr(el.title, false);
        if (Array.isArray(el.cells)) {
          el.cells.forEach(r => r.forEach(c => { if (c.html) c.html = replStr(c.html, true); }));
        }
      });
    });
    return deck;
  };

  // --- Natural Filename Parser & Auto-Ordering Helpers ---
  WP.extractNameNumbers = function (filename) {
    const base = String(filename || '').replace(/\.[^/.]+$/, '');
    const matches = base.match(/\d+/g);
    return matches ? matches.map(n => parseInt(n, 10)) : [];
  };

  WP.compareImageFilenames = function (nameA, nameB) {
    const numsA = WP.extractNameNumbers(nameA);
    const numsB = WP.extractNameNumbers(nameB);
    const len = Math.min(numsA.length, numsB.length);
    for (let i = 0; i < len; i++) {
      if (numsA[i] !== numsB[i]) return numsA[i] - numsB[i];
    }
    if (numsA.length !== numsB.length) return numsA.length - numsB.length;
    return String(nameA || '').localeCompare(String(nameB || ''), undefined, { numeric: true, sensitivity: 'base' });
  };

  WP.mapNamedImagesToSlots = function (items, slots, mode = 'natural') {
    // items: [{ name, dataUrl }], slots: [{ slideIdx, order, ... }]
    const sorted = items.slice().sort((a, b) => WP.compareImageFilenames(a.name, b.name));
    const result = new Array(slots.length).fill(null);

    if (mode === 'matchSlide') {
      const leftovers = [];
      sorted.forEach(it => {
        const nums = WP.extractNameNumbers(it.name);
        const targetSlideNum = nums.length ? nums[0] : null;
        const idx = targetSlideNum !== null
          ? slots.findIndex((sl, si) => (sl.slideIdx + 1) === targetSlideNum && !result[si])
          : -1;
        if (idx >= 0) result[idx] = it;
        else leftovers.push(it);
      });
      leftovers.forEach(it => {
        const free = result.findIndex(x => !x);
        if (free >= 0) result[free] = it;
      });
    } else if (mode === 'matchSlot') {
      const leftovers = [];
      sorted.forEach(it => {
        const nums = WP.extractNameNumbers(it.name);
        const slotPos = nums.length ? nums[nums.length - 1] - 1 : -1;
        if (slotPos >= 0 && slotPos < slots.length && !result[slotPos]) {
          result[slotPos] = it;
        } else {
          leftovers.push(it);
        }
      });
      leftovers.forEach(it => {
        const free = result.findIndex(x => !x);
        if (free >= 0) result[free] = it;
      });
    } else {
      for (let i = 0; i < Math.min(sorted.length, slots.length); i++) {
        result[i] = sorted[i];
      }
    }
    return result;
  };

  // --- Step 2: Order Images Based on Slides & Generate Final PPTX / Open for Edits ---
  WP.openRunTemplateDialog = async function (templateId) {
    const list = await WP.getCustomTemplates();
    const tpl = list.find(t => t.id === templateId);
    if (!tpl) { WP.toast('Template not found'); return; }

    const slots = WP.deepClone(tpl.imageSlots || []).sort((a, b) => a.slideIdx - b.slideIdx || a.order - b.order);
    const tokens = (tpl.textTokens && tpl.textTokens.length) ? tpl.textTokens.slice() : WP.scanDeckTextTokens(tpl.deck);
    const assigned = slots.map(s => ({ dataUrl: s.defaultPreview || '', label: 'Original Template Image', changed: false }));
    const tokenValues = {};
    tokens.forEach(t => { tokenValues[t] = ''; });
    let batchCsv = null;
    let arrangeMode = 'natural';
    let dragSlotIdx = null;

    const applyUploadedItems = (items) => {
      const mapped = WP.mapNamedImagesToSlots(items, slots, arrangeMode);
      mapped.forEach((it, i) => {
        if (it) assigned[i] = { dataUrl: it.dataUrl, label: it.name, changed: true };
      });
    };

    const readFilesToItems = async (fileList) => {
      const files = Array.from(fileList || []).filter(f => !f.type || f.type.startsWith('image/'));
      const items = [];
      for (const f of files) {
        const dataUrl = await new Promise(res => {
          const r = new FileReader(); r.onload = () => res(r.result); r.readAsDataURL(f);
        });
        items.push({ name: f.name, dataUrl });
      }
      return items;
    };

    const renderBody = () => {
      if (!slots.length && !tokens.length) {
        return '<div>This template has no image slots or {{token}} placeholders configured. You can open or batch-fill it from CSV rows below.</div>';
      }
      const tokenSection = tokens.length ? `
        <div class="prop-section" style="margin-bottom:10px;padding:10px">
          <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:8px;gap:8px;flex-wrap:wrap">
            <div style="font-weight:700;font-size:12px">📝 Text Placeholders (<code>{{token}}</code>)</div>
            <div style="display:flex;gap:6px">
              <button class="btn-secondary" id="run-csv-row-fill" style="padding:4px 8px;font-size:11px">📄 Fill Row from CSV / TXT...</button>
            </div>
          </div>
          <div style="display:grid;grid-template-columns:repeat(auto-fill,minmax(210px,1fr));gap:8px">
            ${tokens.map(tk => `<div class="prop-field" style="margin:0">
              <label style="font-size:11px">{{${esc(tk)}}}</label>
              <input type="text" class="run-token-inp" data-token="${esc(tk)}" value="${esc(tokenValues[tk] || '')}" placeholder="Value for {{${esc(tk)}}}">
            </div>`).join('')}
          </div>
        </div>` : '';

      const batchBanner = batchCsv
        ? `<div class="prop-section" style="margin-bottom:10px;padding:8px 10px;background:var(--bg-surface-2);display:flex;justify-content:space-between;align-items:center;gap:8px">
            <span style="font-size:12px">📊 Batch CSV Loaded: <b>${batchCsv.rows.length} row(s)</b> (${batchCsv.headers.map(h => `<code>${esc(h)}</code>`).join(', ')})</span>
            <button class="btn-primary" id="run-batch-zip-exec" style="padding:4px 10px;font-size:11px">📦 Download All ${batchCsv.rows.length} Decks (.zip)</button>
          </div>` : '';

      const slotSection = slots.length ? `
        <div style="display:flex;justify-content:space-between;align-items:center;gap:10px;margin-bottom:10px;flex-wrap:wrap">
          <div style="font-size:12px;color:var(--fg-secondary)">
            Images named <code>image 1</code>, <code>1, 2, 3</code>, or <code>run 1, run 2</code> auto-arrange to slide order. Drag rows or use controls to adjust.
          </div>
          <div style="display:flex;gap:6px;align-items:center;flex-wrap:wrap">
            <select id="run-arrange-mode" class="rib-select" title="Auto-arrange rule for bulk uploaded images">
              <option value="natural" ${arrangeMode === 'natural' ? 'selected' : ''}>Auto-Order: Name (1, 2, 3 / image 1 / run 1)</option>
              <option value="matchSlide" ${arrangeMode === 'matchSlide' ? 'selected' : ''}>Auto-Order: Match Number → Slide #</option>
              <option value="matchSlot" ${arrangeMode === 'matchSlot' ? 'selected' : ''}>Auto-Order: Match Number → Slot #</option>
            </select>
            <button class="btn-secondary" id="run-sort-current" title="Re-sort currently assigned images by filename">⇅ Sort by Name</button>
            <button class="btn-primary" id="run-bulk-imgs">🖼 Bulk Upload &amp; Auto-Order</button>
          </div>
        </div>
        <div id="run-drop-zone" style="border:1.5px dashed var(--border-color);border-radius:6px;padding:7px 12px;margin-bottom:10px;text-align:center;font-size:11px;color:var(--fg-muted);background:var(--bg-surface-2)">
          Tip: Drag &amp; drop multiple images here (e.g. <code>run 1.png</code>, <code>run 2.png</code>, <code>run 3.png</code>) to auto-arrange them onto the slides below
        </div>
        <div id="run-slots-list" style="max-height:280px;overflow-y:auto;display:flex;flex-direction:column;gap:8px">
          ${slots.map((sl, idx) => {
            const cur = assigned[idx];
            return `<div class="prop-section" draggable="true" data-slot-row="${idx}" style="padding:8px;cursor:grab">
              <div style="display:flex;align-items:center;gap:10px">
                <div style="min-width:74px;font-weight:700;color:var(--ppt-accent-text)">#${idx + 1} • Slide ${sl.slideIdx + 1}</div>
                <img src="${cur.dataUrl}" style="width:78px;height:48px;object-fit:cover;border-radius:4px;border:1px solid var(--border-color);background:#fff">
                <div style="flex:1;min-width:0">
                  <div style="font-weight:600;white-space:nowrap;overflow:hidden;text-overflow:ellipsis">${esc(sl.slotName)}</div>
                  <div style="font-size:11px;color:var(--fg-secondary);white-space:nowrap;overflow:hidden;text-overflow:ellipsis">${cur.changed ? '📄 <b>' + esc(cur.label) + '</b>' : 'Default image'}</div>
                  <div style="font-size:10px;color:var(--fg-muted)">${sl.sourceMode === 'csv' ? '📊 CSV/TXT Data Slot' : '🖼 Image Slot'} • ${sl.w}×${sl.h}px • ${cur.changed ? '<b style="color:#107C10">Ready</b>' : 'Unchanged'}</div>
                </div>
                <div style="display:flex;gap:4px;align-items:center;flex-wrap:wrap">
                  <select class="rib-select" data-slot-move="${idx}" title="Move image to slot #" style="width:66px">
                    ${slots.map((_, ti) => `<option value="${ti}" ${ti === idx ? 'selected' : ''}>Pos #${ti + 1}</option>`).join('')}
                  </select>
                  <button class="rib-btn" data-slot-up="${idx}" ${idx === 0 ? 'disabled' : ''} title="Move image up">↑</button>
                  <button class="rib-btn" data-slot-dn="${idx}" ${idx === slots.length - 1 ? 'disabled' : ''} title="Move image down">↓</button>
                  <button class="btn-secondary" data-slot-pick="${idx}" style="padding:4px 8px">Upload</button>
                  <button class="btn-secondary" data-slot-csv="${idx}" style="padding:4px 8px">CSV→Img</button>
                  ${cur.changed ? `<button class="rib-btn" data-slot-reset="${idx}" title="Reset to default template image">↺</button>` : ''}
                </div>
              </div>
            </div>`;
          }).join('')}
        </div>` : '';

      return tokenSection + batchBanner + slotSection;
    };

    WP.generateBatchZipFromRows = async function (headers, rows, baseAssigned = assigned) {
      const files = [];
      for (let ri = 0; ri < rows.length; ri++) {
        const row = rows[ri];
        const rowMap = Object.assign({}, tokenValues);
        headers.forEach((h, hi) => { rowMap[h.trim()] = row[hi] ?? ''; });
        const rowDeck = WP.deepClone(tpl.deck);
        const deckName = (rowMap.deck_name || rowMap.run || rowMap.name || rowMap.title || `${tpl.name}_Run_${ri + 1}`).replace(/[\\/:*?"<>|]/g, '_');
        rowDeck.title = deckName;
        slots.forEach((sl, idx) => {
          const rep = baseAssigned[idx];
          if (!rep || !rep.dataUrl) return;
          const slide = rowDeck.slides[sl.slideIdx];
          const el = slide?.elements.find(e => e.id === sl.elementId);
          if (el) el.src = rep.dataUrl;
        });
        WP.replaceTextTokensInDeck(rowDeck, rowMap);
        const blob = await WP.buildPPTXBlob(rowDeck);
        files.push({ name: `${String(ri + 1).padStart(2, '0')}_${deckName}.pptx`, data: new Uint8Array(await blob.arrayBuffer()) });
      }
      const zipBlob = WP.makeZipBlob(files);
      WP.downloadBlob(zipBlob, `${tpl.name || 'WebPoint'}_Batch_${rows.length}_Decks.zip`);
      WP.toast(`Generated ${rows.length} PPTX decks in ZIP!`);
      return files;
    };

    const drawModal = () => {
      WP.openModal(`Generate Deck from "${tpl.name}"`, renderBody(), `
        <button class="btn-secondary" id="run-batch-csv-btn" title="Upload a multi-row CSV/TXT to generate 1 PPTX per row in a ZIP">📦 Batch CSV → ZIP</button>
        <button class="btn-secondary" id="run-export-direct">📤 Generate &amp; Download .pptx</button>
        <button class="btn-primary" id="run-apply-edit">✨ Apply &amp; Open in Editor (for Edits)</button>
        <button class="btn-secondary" id="modal-close-btn">Cancel</button>`);

      const body = document.getElementById('modal-body');
      body.oninput = (ev) => {
        const ti = ev.target.closest('.run-token-inp');
        if (ti) tokenValues[ti.dataset.token] = ti.value;
      };
      body.querySelector('#run-arrange-mode')?.addEventListener('change', (e) => {
        arrangeMode = e.target.value;
      });
      body.querySelector('#run-csv-row-fill')?.addEventListener('click', () => {
        const inp = document.createElement('input');
        inp.type = 'file'; inp.accept = '.csv,.txt,.tsv';
        inp.onchange = async () => {
          const f = inp.files && inp.files[0];
          if (!f) return;
          const parsed = WP.parseDelimitedText(await f.text());
          if (!parsed.rows.length) { WP.toast('CSV has no data rows'); return; }
          parsed.headers.forEach((h, hi) => {
            const tk = h.trim();
            tokenValues[tk] = parsed.rows[0][hi] ?? '';
          });
          batchCsv = parsed;
          drawModal();
          WP.toast(`Filled tokens from row 1 of ${parsed.rows.length} CSV row(s)`);
        };
        inp.click();
      });
      body.querySelector('#run-batch-zip-exec')?.addEventListener('click', async () => {
        if (batchCsv?.rows?.length) await WP.generateBatchZipFromRows(batchCsv.headers, batchCsv.rows);
      });
      document.getElementById('run-batch-csv-btn').onclick = () => {
        if (batchCsv?.rows?.length) {
          WP.generateBatchZipFromRows(batchCsv.headers, batchCsv.rows);
          return;
        }
        const inp = document.createElement('input');
        inp.type = 'file'; inp.accept = '.csv,.txt,.tsv';
        inp.onchange = async () => {
          const f = inp.files && inp.files[0];
          if (!f) return;
          const parsed = WP.parseDelimitedText(await f.text());
          if (!parsed.rows.length) { WP.toast('CSV needs a header row and at least 1 data row'); return; }
          parsed.headers.forEach((h, hi) => { tokenValues[h.trim()] = parsed.rows[0][hi] ?? ''; });
          batchCsv = parsed;
          drawModal();
          await WP.generateBatchZipFromRows(parsed.headers, parsed.rows);
        };
        inp.click();
      };

      body.querySelector('#run-sort-current')?.addEventListener('click', () => {
        const replaced = assigned
          .map((a, idx) => ({ a, idx }))
          .filter(x => x.a.changed)
          .map(x => ({ name: x.a.label, dataUrl: x.a.dataUrl }));
        if (!replaced.length) { WP.toast('Upload images first to auto-sort'); return; }
        slots.forEach((sl, i) => { assigned[i] = { dataUrl: sl.defaultPreview || '', label: 'Original Template Image', changed: false }; });
        applyUploadedItems(replaced);
        drawModal();
        WP.toast('Images auto-sorted by filename!');
      });

      body.querySelector('#run-bulk-imgs')?.addEventListener('click', () => {
        const inp = document.createElement('input');
        inp.type = 'file'; inp.accept = 'image/*'; inp.multiple = true;
        inp.onchange = async () => {
          const items = await readFilesToItems(inp.files);
          applyUploadedItems(items);
          drawModal();
          WP.toast(`Auto-arranged ${items.length} image(s) by name`);
        };
        inp.click();
      });

      const dz = body.querySelector('#run-drop-zone');
      if (dz) {
        dz.addEventListener('dragover', ev => { ev.preventDefault(); dz.style.borderColor = 'var(--ppt-accent)'; });
        dz.addEventListener('dragleave', () => { dz.style.borderColor = 'var(--border-color)'; });
        dz.addEventListener('drop', async ev => {
          ev.preventDefault();
          dz.style.borderColor = 'var(--border-color)';
          if (ev.dataTransfer?.files?.length) {
            const items = await readFilesToItems(ev.dataTransfer.files);
            applyUploadedItems(items);
            drawModal();
            WP.toast(`Auto-arranged ${items.length} dropped image(s)`);
          }
        });
      }

      // Drag-and-drop swap between slot rows + Position dropdown (single-handler assignment avoids duplicate listeners on redraw)
      body.ondragstart = (ev) => {
        const row = ev.target.closest('[data-slot-row]');
        if (row) dragSlotIdx = parseInt(row.dataset.slotRow, 10);
      };
      body.ondragover = (ev) => {
        const row = ev.target.closest('[data-slot-row]');
        if (row && dragSlotIdx !== null) ev.preventDefault();
      };
      body.ondrop = (ev) => {
        const row = ev.target.closest('[data-slot-row]');
        if (row && dragSlotIdx !== null) {
          ev.preventDefault();
          const targetIdx = parseInt(row.dataset.slotRow, 10);
          if (targetIdx !== dragSlotIdx) {
            [assigned[dragSlotIdx], assigned[targetIdx]] = [assigned[targetIdx], assigned[dragSlotIdx]];
            dragSlotIdx = null;
            drawModal();
          }
        }
      };
      body.onchange = (ev) => {
        const mv = ev.target.closest('[data-slot-move]');
        if (mv) {
          const from = parseInt(mv.dataset.slotMove, 10);
          const to = parseInt(mv.value, 10);
          if (from !== to && to >= 0 && to < assigned.length) {
            [assigned[from], assigned[to]] = [assigned[to], assigned[from]];
            drawModal();
          }
        }
      };

      body.onclick = (ev) => {
        const up = ev.target.closest('[data-slot-up]');
        if (up) {
          const i = parseInt(up.dataset.slotUp, 10);
          if (i > 0) { [assigned[i - 1], assigned[i]] = [assigned[i], assigned[i - 1]]; drawModal(); }
          return;
        }
        const dn = ev.target.closest('[data-slot-dn]');
        if (dn) {
          const i = parseInt(dn.dataset.slotDn, 10);
          if (i < assigned.length - 1) { [assigned[i + 1], assigned[i]] = [assigned[i], assigned[i + 1]]; drawModal(); }
          return;
        }
        const rst = ev.target.closest('[data-slot-reset]');
        if (rst) {
          const i = parseInt(rst.dataset.slotReset, 10);
          assigned[i] = { dataUrl: slots[i].defaultPreview || '', label: 'Original Template Image', changed: false };
          drawModal();
          return;
        }
        const pk = ev.target.closest('[data-slot-pick]');
        if (pk) {
          const i = parseInt(pk.dataset.slotPick, 10);
          const inp = document.createElement('input');
          inp.type = 'file'; inp.accept = 'image/*';
          inp.onchange = () => {
            const f = inp.files && inp.files[0];
            if (!f) return;
            const r = new FileReader();
            r.onload = () => { assigned[i] = { dataUrl: r.result, label: f.name, changed: true }; drawModal(); };
            r.readAsDataURL(f);
          };
          inp.click();
          return;
        }
        const csvBtn = ev.target.closest('[data-slot-csv]');
        if (csvBtn) {
          const i = parseInt(csvBtn.dataset.slotCsv, 10);
          WP.openCsvToImageModal((pngUrl) => {
            assigned[i] = { dataUrl: pngUrl, label: 'CSV Chart Image', changed: true };
            drawModal();
          }, slots[i].w || 960, slots[i].h || 560);
        }
      };

      const buildGeneratedDeck = () => {
        const newDeck = WP.deepClone(tpl.deck);
        newDeck.title = tpl.name + ' - Output';
        const patchList = [];
        slots.forEach((sl, idx) => {
          const rep = assigned[idx];
          if (!rep || !rep.dataUrl) return;
          const slide = newDeck.slides[sl.slideIdx];
          const el = slide?.elements.find(e => e.id === sl.elementId);
          if (el) el.src = rep.dataUrl;
          if (rep.changed && sl.pptxRelsPath && sl.pptxRelId) {
            patchList.push({ pptxRelsPath: sl.pptxRelsPath, pptxRelId: sl.pptxRelId, dataUrl: rep.dataUrl });
          }
        });
        WP.replaceTextTokensInDeck(newDeck, tokenValues);
        return { newDeck, patchList };
      };

      document.getElementById('run-apply-edit').onclick = () => {
        const { newDeck } = buildGeneratedDeck();
        WP.saveToRecents(WP.state.deck);
        WP.state.deck = newDeck;
        WP.state.activeSlideIndex = 0;
        WP.state.selectedIds = [];
        WP.pushHistory('Apply Template Automation');
        WP.closeModal();
        WP.renderAll();
        WP.toast('Template applied! Make any edits and export .pptx when ready.');
      };

      document.getElementById('run-export-direct').onclick = async () => {
        const { newDeck, patchList } = buildGeneratedDeck();
        if (tpl.rawBase64 && patchList.length) {
          await WP.exportPatchedPPTX(tpl.rawBase64, patchList, newDeck.title);
        } else {
          WP.exportPPTX(newDeck);
        }
      };
    };

    drawModal();
  };
})(window);
