// WebPoint — Pure Vector SVG Charts, SmartArt Diagrams & Tables
(function (global) {
  'use strict';
  const WP = (global.WP = global.WP || {});

  function esc(str) {
    return String(str ?? '').replace(/[&<>"]/g, m => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[m]));
  }

  WP.renderChartSVG = function (el, theme) {
    const w = Math.max(200, el.w || 520);
    const h = Math.max(150, el.h || 340);
    const type = el.chartType || 'column';
    const cats = el.categories || ['Q1', 'Q2', 'Q3', 'Q4'];
    const series = el.series && el.series.length ? el.series : [{ name: 'Series 1', color: '#4472C4', values: [10, 20, 15, 28] }];
    const textColor = el.color || (theme ? theme.bodyColor : '#333333');
    const bgFill = el.fillType === 'solid' ? (el.fillColor || '#ffffff') : 'transparent';

    const padTop = el.title ? 46 : 20;
    const padBottom = el.showLegend !== false ? 52 : 34;
    const padLeft = 52;
    const padRight = 22;
    const plotW = Math.max(40, w - padLeft - padRight);
    const plotH = Math.max(40, h - padTop - padBottom);

    let out = `<svg viewBox="0 0 ${w} ${h}" width="100%" height="100%" style="display:block;font-family:${esc(el.fontFamily || 'Segoe UI, sans-serif')}">`;
    if (bgFill !== 'transparent') {
      out += `<rect width="${w}" height="${h}" rx="${el.borderRadius || 6}" fill="${bgFill}"/>`;
    }
    if (el.title) {
      out += `<text x="${w / 2}" y="28" text-anchor="middle" font-size="16" font-weight="700" fill="${textColor}">${esc(el.title)}</text>`;
    }

    const allVals = series.flatMap(s => s.values.map(Number).filter(v => !isNaN(v)));
    const maxVal = Math.max(1, ...(allVals.length ? allVals : [10])) * 1.15;

    if (type === 'pie' || type === 'doughnut') {
      const vals = series[0].values.map(v => Math.max(0, Number(v) || 0));
      const total = vals.reduce((a, b) => a + b, 0) || 1;
      const cx = w / 2;
      const cy = padTop + plotH / 2;
      const R = Math.min(plotW, plotH) * 0.44;
      const rIn = type === 'doughnut' ? R * 0.54 : 0;
      const pal = (theme && theme.palette) || ['#4472C4', '#ED7D31', '#FFC000', '#70AD47', '#5B9BD5', '#A5A5A5'];
      let ang = -Math.PI / 2;
      vals.forEach((v, idx) => {
        const slice = (v / total) * Math.PI * 2;
        const a1 = ang, a2 = ang + slice;
        const large = slice > Math.PI ? 1 : 0;
        const x1 = cx + Math.cos(a1) * R, y1 = cy + Math.sin(a1) * R;
        const x2 = cx + Math.cos(a2) * R, y2 = cy + Math.sin(a2) * R;
        const col = pal[idx % pal.length];
        if (rIn > 0) {
          const ix1 = cx + Math.cos(a2) * rIn, iy1 = cy + Math.sin(a2) * rIn;
          const ix2 = cx + Math.cos(a1) * rIn, iy2 = cy + Math.sin(a1) * rIn;
          out += `<path d="M ${x1} ${y1} A ${R} ${R} 0 ${large} 1 ${x2} ${y2} L ${ix1} ${iy1} A ${rIn} ${rIn} 0 ${large} 0 ${ix2} ${iy2} Z" fill="${col}" stroke="#fff" stroke-width="2"/>`;
        } else {
          out += `<path d="M ${cx} ${cy} L ${x1} ${y1} A ${R} ${R} 0 ${large} 1 ${x2} ${y2} Z" fill="${col}" stroke="#fff" stroke-width="2"/>`;
        }
        if (el.showValues && v > 0) {
          const mid = a1 + slice / 2;
          const lx = cx + Math.cos(mid) * (rIn ? (R + rIn) / 2 : R * 0.65);
          const ly = cy + Math.sin(mid) * (rIn ? (R + rIn) / 2 : R * 0.65);
          out += `<text x="${lx}" y="${ly + 4}" text-anchor="middle" font-size="11" font-weight="700" fill="#fff">${Math.round((v / total) * 100)}%</text>`;
        }
        ang = a2;
      });
      if (el.showLegend !== false) {
        const itemW = Math.min(110, w / Math.max(1, cats.length));
        const sx = (w - itemW * cats.length) / 2;
        cats.forEach((c, idx) => {
          const col = pal[idx % pal.length];
          const lx = sx + idx * itemW;
          out += `<rect x="${lx}" y="${h - 22}" width="10" height="10" rx="2" fill="${col}"/>`;
          out += `<text x="${lx + 14}" y="${h - 13}" font-size="11" fill="${textColor}">${esc(c)}</text>`;
        });
      }
      out += '</svg>';
      return out;
    }

    // Gridlines & Axes for Column / Bar / Line / Area / Scatter
    const ticks = 4;
    if (type === 'bar') {
      // Horizontal Bars
      for (let t = 0; t <= ticks; t++) {
        const x = padLeft + (plotW * t) / ticks;
        const val = ((maxVal * t) / ticks).toFixed(maxVal >= 10 ? 0 : 1);
        out += `<line x1="${x}" y1="${padTop}" x2="${x}" y2="${padTop + plotH}" stroke="${textColor}" stroke-opacity="0.14"/>`;
        out += `<text x="${x}" y="${padTop + plotH + 14}" text-anchor="middle" font-size="10" fill="${textColor}" opacity="0.75">${val}</text>`;
      }
      const groupH = plotH / Math.max(1, cats.length);
      const barH = Math.max(6, (groupH * 0.72) / series.length);
      cats.forEach((cat, ci) => {
        const gy = padTop + ci * groupH + groupH * 0.14;
        out += `<text x="${padLeft - 6}" y="${padTop + ci * groupH + groupH / 2 + 4}" text-anchor="end" font-size="11" fill="${textColor}">${esc(cat)}</text>`;
        series.forEach((s, si) => {
          const v = Math.max(0, Number(s.values[ci]) || 0);
          const bw = (v / maxVal) * plotW;
          const by = gy + si * barH;
          out += `<rect x="${padLeft}" y="${by}" width="${bw}" height="${Math.max(2, barH - 2)}" rx="2" fill="${s.color || '#4472C4'}"/>`;
          if (el.showValues) {
            out += `<text x="${padLeft + bw + 4}" y="${by + barH / 2 + 4}" font-size="10" fill="${textColor}">${v}</text>`;
          }
        });
      });
    } else {
      // Vertical Axes
      for (let t = 0; t <= ticks; t++) {
        const y = padTop + plotH - (plotH * t) / ticks;
        const val = ((maxVal * t) / ticks).toFixed(maxVal >= 10 ? 0 : 1);
        out += `<line x1="${padLeft}" y1="${y}" x2="${padLeft + plotW}" y2="${y}" stroke="${textColor}" stroke-opacity="0.14"/>`;
        out += `<text x="${padLeft - 8}" y="${y + 4}" text-anchor="end" font-size="10" fill="${textColor}" opacity="0.75">${val}</text>`;
      }
      out += `<line x1="${padLeft}" y1="${padTop + plotH}" x2="${padLeft + plotW}" y2="${padTop + plotH}" stroke="${textColor}" stroke-opacity="0.35"/>`;

      const groupW = plotW / Math.max(1, cats.length);
      cats.forEach((cat, ci) => {
        const cx = padLeft + ci * groupW + groupW / 2;
        out += `<text x="${cx}" y="${padTop + plotH + 16}" text-anchor="middle" font-size="11" fill="${textColor}">${esc(cat)}</text>`;
      });

      if (type === 'column') {
        const barW = Math.max(6, (groupW * 0.72) / series.length);
        cats.forEach((_, ci) => {
          const gx = padLeft + ci * groupW + groupW * 0.14;
          series.forEach((s, si) => {
            const v = Math.max(0, Number(s.values[ci]) || 0);
            const bh = (v / maxVal) * plotH;
            const bx = gx + si * barW;
            const by = padTop + plotH - bh;
            out += `<rect x="${bx}" y="${by}" width="${Math.max(2, barW - 2)}" height="${bh}" rx="3" fill="${s.color || '#4472C4'}"/>`;
            if (el.showValues) {
              out += `<text x="${bx + barW / 2}" y="${by - 5}" text-anchor="middle" font-size="10" font-weight="600" fill="${textColor}">${v}</text>`;
            }
          });
        });
      } else {
        // Line / Area / Scatter
        series.forEach(s => {
          const pts = cats.map((_, ci) => {
            const v = Math.max(0, Number(s.values[ci]) || 0);
            const px = padLeft + ci * groupW + groupW / 2;
            const py = padTop + plotH - (v / maxVal) * plotH;
            return { x: px, y: py, v };
          });
          const col = s.color || '#4472C4';
          if (type === 'area' && pts.length) {
            const d = `M ${pts[0].x} ${padTop + plotH} ` + pts.map(p => `L ${p.x} ${p.y}`).join(' ') + ` L ${pts[pts.length - 1].x} ${padTop + plotH} Z`;
            out += `<path d="${d}" fill="${col}" fill-opacity="0.22"/>`;
          }
          if (type !== 'scatter' && pts.length > 1) {
            const poly = pts.map(p => `${p.x},${p.y}`).join(' ');
            out += `<polyline points="${poly}" fill="none" stroke="${col}" stroke-width="3" stroke-linecap="round" stroke-linejoin="round"/>`;
          }
          pts.forEach(p => {
            out += `<circle cx="${p.x}" cy="${p.y}" r="${type === 'scatter' ? 6 : 4.5}" fill="${col}" stroke="#fff" stroke-width="1.5"/>`;
            if (el.showValues) {
              out += `<text x="${p.x}" y="${p.y - 9}" text-anchor="middle" font-size="10" font-weight="600" fill="${textColor}">${p.v}</text>`;
            }
          });
        });
      }
    }

    if (el.showLegend !== false && series.length > 0) {
      const itemW = Math.min(130, w / series.length);
      const sx = (w - itemW * series.length) / 2;
      series.forEach((s, si) => {
        const lx = sx + si * itemW;
        out += `<rect x="${lx}" y="${h - 20}" width="11" height="11" rx="2" fill="${s.color || '#4472C4'}"/>`;
        out += `<text x="${lx + 15}" y="${h - 11}" font-size="11" fill="${textColor}">${esc(s.name)}</text>`;
      });
    }
    out += '</svg>';
    return out;
  };

  WP.renderSmartArtSVG = function (el, theme) {
    const w = Math.max(200, el.w || 560);
    const h = Math.max(120, el.h || 320);
    const type = el.diagramType || 'process';
    const pal = (theme && theme.palette) || ['#4472C4', '#ED7D31', '#70AD47', '#FFC000', '#5B9BD5'];
    const items = el.items && el.items.length ? el.items : [
      { title: 'Step 1', desc: 'Details' },
      { title: 'Step 2', desc: 'Details' },
      { title: 'Step 3', desc: 'Details' }
    ];
    let out = `<svg viewBox="0 0 ${w} ${h}" width="100%" height="100%" style="display:block;font-family:${esc(el.fontFamily || 'Segoe UI, sans-serif')}">`;

    if (type === 'process' || type === 'timeline') {
      const n = items.length;
      const gap = 28;
      const bw = Math.max(60, (w - gap * (n - 1) - 16) / n);
      const bh = Math.min(h - 20, type === 'timeline' ? 92 : h * 0.72);
      const by = (h - bh) / 2;
      if (type === 'timeline') {
        out += `<line x1="20" y1="${h / 2}" x2="${w - 20}" y2="${h / 2}" stroke="${pal[0]}" stroke-width="4"/>`;
      }
      items.forEach((it, i) => {
        const col = it.color || pal[i % pal.length];
        const x = 8 + i * (bw + gap);
        if (type === 'process' && i < n - 1) {
          const ax = x + bw + 4;
          out += `<polygon points="${ax},${h / 2 - 10} ${ax + 18},${h / 2} ${ax},${h / 2 + 10}" fill="${col}" opacity="0.75"/>`;
        }
        out += `<rect x="${x}" y="${by}" width="${bw}" height="${bh}" rx="10" fill="${col}"/>`;
        out += `<text x="${x + bw / 2}" y="${by + bh * 0.42}" text-anchor="middle" font-size="15" font-weight="700" fill="#fff">${esc(it.title)}</text>`;
        out += `<text x="${x + bw / 2}" y="${by + bh * 0.66}" text-anchor="middle" font-size="11" fill="#fff" opacity="0.9">${esc(it.desc || '')}</text>`;
      });
    } else if (type === 'cycle') {
      const cx = w / 2, cy = h / 2;
      const R = Math.min(w, h) * 0.34;
      const nr = Math.min(w, h) * 0.14;
      out += `<circle cx="${cx}" cy="${cy}" r="${R}" fill="none" stroke="#CBD5E1" stroke-width="4" stroke-dasharray="8 6"/>`;
      items.forEach((it, i) => {
        const ang = -Math.PI / 2 + (i * 2 * Math.PI) / items.length;
        const nx = cx + Math.cos(ang) * R;
        const ny = cy + Math.sin(ang) * R;
        const col = it.color || pal[i % pal.length];
        out += `<circle cx="${nx}" cy="${ny}" r="${nr}" fill="${col}" stroke="#fff" stroke-width="3"/>`;
        out += `<text x="${nx}" y="${ny + 2}" text-anchor="middle" font-size="12" font-weight="700" fill="#fff">${esc(it.title)}</text>`;
      });
    } else if (type === 'hierarchy') {
      const root = items[0];
      const children = items.slice(1);
      const rw = Math.min(200, w * 0.36), rh = 56;
      const rx = (w - rw) / 2, ry = 16;
      out += `<rect x="${rx}" y="${ry}" width="${rw}" height="${rh}" rx="8" fill="${root.color || pal[0]}"/>`;
      out += `<text x="${w / 2}" y="${ry + 33}" text-anchor="middle" font-size="14" font-weight="700" fill="#fff">${esc(root.title)}</text>`;
      if (children.length) {
        const cy = h - 90;
        const cw = Math.min(180, (w - 24 * children.length) / children.length);
        out += `<line x1="${w / 2}" y1="${ry + rh}" x2="${w / 2}" y2="${ry + rh + 28}" stroke="#94A3B8" stroke-width="2.5"/>`;
        const totalW = children.length * cw + (children.length - 1) * 18;
        const sx = (w - totalW) / 2;
        if (children.length > 1) {
          out += `<line x1="${sx + cw / 2}" y1="${ry + rh + 28}" x2="${sx + totalW - cw / 2}" y2="${ry + rh + 28}" stroke="#94A3B8" stroke-width="2.5"/>`;
        }
        children.forEach((ch, i) => {
          const x = sx + i * (cw + 18);
          const col = ch.color || pal[(i + 1) % pal.length];
          out += `<line x1="${x + cw / 2}" y1="${ry + rh + 28}" x2="${x + cw / 2}" y2="${cy}" stroke="#94A3B8" stroke-width="2.5"/>`;
          out += `<rect x="${x}" y="${cy}" width="${cw}" height="58" rx="8" fill="${col}"/>`;
          out += `<text x="${x + cw / 2}" y="${cy + 28}" text-anchor="middle" font-size="13" font-weight="700" fill="#fff">${esc(ch.title)}</text>`;
          out += `<text x="${x + cw / 2}" y="${cy + 45}" text-anchor="middle" font-size="10" fill="#fff" opacity="0.9">${esc(ch.desc || '')}</text>`;
        });
      }
    } else if (type === 'pyramid') {
      const n = items.length;
      const layerH = (h - 24) / n;
      items.forEach((it, i) => {
        const topFrac = i / n;
        const botFrac = (i + 1) / n;
        const maxW = w * 0.86;
        const tw = maxW * topFrac;
        const bw = maxW * botFrac;
        const y1 = 12 + i * layerH;
        const y2 = y1 + layerH - 4;
        const cx = w / 2;
        const col = it.color || pal[i % pal.length];
        out += `<polygon points="${cx - tw / 2},${y1} ${cx + tw / 2},${y1} ${cx + bw / 2},${y2} ${cx - bw / 2},${y2}" fill="${col}" stroke="#fff" stroke-width="2"/>`;
        out += `<text x="${cx}" y="${(y1 + y2) / 2 + 5}" text-anchor="middle" font-size="13" font-weight="700" fill="#fff">${esc(it.title)}</text>`;
      });
    } else {
      // 2x2 Matrix / Grid List
      const cols = 2, rows = Math.ceil(items.length / 2);
      const cw = (w - 28) / cols, ch = (h - 28) / Math.max(1, rows);
      items.forEach((it, i) => {
        const r = Math.floor(i / 2), c = i % 2;
        const x = 10 + c * (cw + 8), y = 10 + r * (ch + 8);
        const col = it.color || pal[i % pal.length];
        out += `<rect x="${x}" y="${y}" width="${cw}" height="${ch}" rx="8" fill="${col}"/>`;
        out += `<text x="${x + 14}" y="${y + 28}" font-size="14" font-weight="700" fill="#fff">${esc(it.title)}</text>`;
        out += `<text x="${x + 14}" y="${y + 50}" font-size="11" fill="#fff" opacity="0.92">${esc(it.desc || '')}</text>`;
      });
    }

    out += '</svg>';
    return out;
  };
})(window);
