// WebPoint — Vector AutoShapes (40+ PowerPoint Shapes) & Vector Icons Library
(function (global) {
  'use strict';
  const WP = (global.WP = global.WP || {});

  WP.SHAPES = [
    // Basic Shapes
    { id: 'rect', name: 'Rectangle', cat: 'Basic' },
    { id: 'roundRect', name: 'Rounded Rectangle', cat: 'Basic', adjustable: true },
    { id: 'oval', name: 'Oval / Circle', cat: 'Basic' },
    { id: 'triangle', name: 'Isosceles Triangle', cat: 'Basic' },
    { id: 'rightTriangle', name: 'Right Triangle', cat: 'Basic' },
    { id: 'diamond', name: 'Diamond', cat: 'Basic' },
    { id: 'parallelogram', name: 'Parallelogram', cat: 'Basic' },
    { id: 'trapezoid', name: 'Trapezoid', cat: 'Basic' },
    { id: 'pentagon', name: 'Pentagon', cat: 'Basic' },
    { id: 'hexagon', name: 'Hexagon', cat: 'Basic' },
    { id: 'octagon', name: 'Octagon', cat: 'Basic' },
    { id: 'cross', name: 'Cross / Plus', cat: 'Basic' },
    { id: 'donut', name: 'Donut Ring', cat: 'Basic' },
    { id: 'heart', name: 'Heart', cat: 'Basic' },
    { id: 'lightning', name: 'Lightning Bolt', cat: 'Basic' },
    { id: 'moon', name: 'Crescent Moon', cat: 'Basic' },
    { id: 'cloud', name: 'Cloud', cat: 'Basic' },
    // Lines & Connectors
    { id: 'line', name: 'Line', cat: 'Lines' },
    { id: 'lineArrow', name: 'Arrow Line', cat: 'Lines' },
    { id: 'lineDoubleArrow', name: 'Double Arrow Line', cat: 'Lines' },
    // Block Arrows
    { id: 'rightArrow', name: 'Right Arrow', cat: 'Arrows' },
    { id: 'leftArrow', name: 'Left Arrow', cat: 'Arrows' },
    { id: 'upArrow', name: 'Up Arrow', cat: 'Arrows' },
    { id: 'downArrow', name: 'Down Arrow', cat: 'Arrows' },
    { id: 'leftRightArrow', name: 'Left-Right Arrow', cat: 'Arrows' },
    { id: 'chevron', name: 'Chevron', cat: 'Arrows' },
    { id: 'pentagonArrow', name: 'Home Plate Arrow', cat: 'Arrows' },
    // Stars & Banners
    { id: 'star4', name: '4-Point Star', cat: 'Stars' },
    { id: 'star5', name: '5-Point Star', cat: 'Stars' },
    { id: 'star6', name: '6-Point Star', cat: 'Stars' },
    { id: 'star8', name: '8-Point Star', cat: 'Stars' },
    { id: 'ribbon', name: 'Ribbon Banner', cat: 'Stars' },
    // Callouts
    { id: 'calloutRect', name: 'Speech Callout', cat: 'Callouts' },
    { id: 'calloutOval', name: 'Oval Callout', cat: 'Callouts' },
    // Flowchart
    { id: 'flowProcess', name: 'Flow: Process', cat: 'Flowchart' },
    { id: 'flowDecision', name: 'Flow: Decision', cat: 'Flowchart' },
    { id: 'flowTerminator', name: 'Flow: Terminator', cat: 'Flowchart' },
    { id: 'flowData', name: 'Flow: Data', cat: 'Flowchart' },
    { id: 'flowDocument', name: 'Flow: Document', cat: 'Flowchart' },
    { id: 'flowDatabase', name: 'Flow: Database', cat: 'Flowchart' },
    // Equations
    { id: 'eqPlus', name: 'Plus (+)', cat: 'Equation' },
    { id: 'eqMinus', name: 'Minus (−)', cat: 'Equation' },
    { id: 'eqMultiply', name: 'Multiply (×)', cat: 'Equation' },
    { id: 'eqEqual', name: 'Equal (=)', cat: 'Equation' }
  ];

  function starPoints(cx, cy, spikes, outerR, innerR) {
    const pts = [];
    let rot = -Math.PI / 2;
    const step = Math.PI / spikes;
    for (let i = 0; i < spikes * 2; i++) {
      const r = i % 2 === 0 ? outerR : innerR;
      pts.push(`${(cx + Math.cos(rot) * r).toFixed(1)},${(cy + Math.sin(rot) * r).toFixed(1)}`);
      rot += step;
    }
    return pts.join(' ');
  }

  function polyPoints(cx, cy, sides, rx, ry, startDeg = -90) {
    const pts = [];
    for (let i = 0; i < sides; i++) {
      const a = ((startDeg + (360 / sides) * i) * Math.PI) / 180;
      pts.push(`${(cx + Math.cos(a) * rx).toFixed(1)},${(cy + Math.sin(a) * ry).toFixed(1)}`);
    }
    return pts.join(' ');
  }

  WP.renderShapeSVG = function (el, w, h, uidSuffix = '') {
    const type = el.shapeType || 'rect';
    const sw = Math.max(0, Number(el.strokeWidth || 0));
    const pad = sw / 2 + 1;
    const iw = Math.max(4, w - pad * 2);
    const ih = Math.max(4, h - pad * 2);
    const x0 = pad, y0 = pad, x1 = pad + iw, y1 = pad + ih;
    const cx = w / 2, cy = h / 2;

    const gradId = `sg_${el.id}_${uidSuffix}`;
    let defs = '';
    let fillAttr = 'none';
    if (el.fillType === 'solid') {
      fillAttr = el.fillColor || '#4472C4';
    } else if (el.fillType === 'gradient') {
      const ang = Number(el.fillGradAngle ?? 135);
      const rad = (ang * Math.PI) / 180;
      const gx1 = (50 - Math.cos(rad) * 50).toFixed(0) + '%';
      const gy1 = (50 - Math.sin(rad) * 50).toFixed(0) + '%';
      const gx2 = (50 + Math.cos(rad) * 50).toFixed(0) + '%';
      const gy2 = (50 + Math.sin(rad) * 50).toFixed(0) + '%';
      defs = `<defs><linearGradient id="${gradId}" x1="${gx1}" y1="${gy1}" x2="${gx2}" y2="${gy2}">
        <stop offset="0%" stop-color="${el.fillColor || '#4472C4'}"/>
        <stop offset="100%" stop-color="${el.fillGradEnd || '#1F3864'}"/>
      </linearGradient></defs>`;
      fillAttr = `url(#${gradId})`;
    }

    const strokeAttr = sw > 0 ? (el.strokeColor || '#1F3864') : 'none';
    const dashAttr = el.strokeDash === 'dashed' ? `${sw * 3 + 4},${sw * 2 + 3}`
      : el.strokeDash === 'dotted' ? `${Math.max(2, sw)},${sw * 2 + 2}` : 'none';
    const common = `fill="${fillAttr}" stroke="${strokeAttr}" stroke-width="${sw}" stroke-dasharray="${dashAttr}" stroke-linejoin="round" stroke-linecap="round"`;

    let geom = '';
    const r = Math.min(iw, ih) * (el.adj !== undefined ? el.adj : 0.16);

    switch (type) {
      case 'rect':
      case 'flowProcess':
        geom = `<rect x="${x0}" y="${y0}" width="${iw}" height="${ih}" ${common}/>`;
        break;
      case 'roundRect':
        geom = `<rect x="${x0}" y="${y0}" width="${iw}" height="${ih}" rx="${r}" ry="${r}" ${common}/>`;
        break;
      case 'flowTerminator':
        geom = `<rect x="${x0}" y="${y0}" width="${iw}" height="${ih}" rx="${ih / 2}" ry="${ih / 2}" ${common}/>`;
        break;
      case 'oval':
        geom = `<ellipse cx="${cx}" cy="${cy}" rx="${iw / 2}" ry="${ih / 2}" ${common}/>`;
        break;
      case 'triangle':
        geom = `<polygon points="${cx},${y0} ${x1},${y1} ${x0},${y1}" ${common}/>`;
        break;
      case 'rightTriangle':
        geom = `<polygon points="${x0},${y0} ${x1},${y1} ${x0},${y1}" ${common}/>`;
        break;
      case 'diamond':
      case 'flowDecision':
        geom = `<polygon points="${cx},${y0} ${x1},${cy} ${cx},${y1} ${x0},${cy}" ${common}/>`;
        break;
      case 'parallelogram':
      case 'flowData': {
        const off = iw * 0.18;
        geom = `<polygon points="${x0 + off},${y0} ${x1},${y0} ${x1 - off},${y1} ${x0},${y1}" ${common}/>`;
        break;
      }
      case 'trapezoid': {
        const off = iw * 0.18;
        geom = `<polygon points="${x0 + off},${y0} ${x1 - off},${y0} ${x1},${y1} ${x0},${y1}" ${common}/>`;
        break;
      }
      case 'pentagon':
        geom = `<polygon points="${polyPoints(cx, cy + ih * 0.04, 5, iw / 2, ih / 2)}" ${common}/>`;
        break;
      case 'hexagon':
        geom = `<polygon points="${x0 + iw * 0.22},${y0} ${x1 - iw * 0.22},${y0} ${x1},${cy} ${x1 - iw * 0.22},${y1} ${x0 + iw * 0.22},${y1} ${x0},${cy}" ${common}/>`;
        break;
      case 'octagon': {
        const c = 0.29;
        geom = `<polygon points="${x0 + iw * c},${y0} ${x1 - iw * c},${y0} ${x1},${y0 + ih * c} ${x1},${y1 - ih * c} ${x1 - iw * c},${y1} ${x0 + iw * c},${y1} ${x0},${y1 - ih * c} ${x0},${y0 + ih * c}" ${common}/>`;
        break;
      }
      case 'cross':
      case 'eqPlus': {
        const arm = type === 'eqPlus' ? 0.22 : 0.32;
        const dx = iw * arm, dy = ih * arm;
        geom = `<polygon points="${cx - dx / 2},${y0} ${cx + dx / 2},${y0} ${cx + dx / 2},${cy - dy / 2} ${x1},${cy - dy / 2} ${x1},${cy + dy / 2} ${cx + dx / 2},${cy + dy / 2} ${cx + dx / 2},${y1} ${cx - dx / 2},${y1} ${cx - dx / 2},${cy + dy / 2} ${x0},${cy + dy / 2} ${x0},${cy - dy / 2} ${cx - dx / 2},${cy - dy / 2}" ${common}/>`;
        break;
      }
      case 'eqMinus':
        geom = `<rect x="${x0}" y="${cy - ih * 0.14}" width="${iw}" height="${ih * 0.28}" ${common}/>`;
        break;
      case 'eqEqual':
        geom = `<g ${common}>
          <rect x="${x0}" y="${cy - ih * 0.28}" width="${iw}" height="${ih * 0.2}"/>
          <rect x="${x0}" y="${cy + ih * 0.08}" width="${iw}" height="${ih * 0.2}"/>
        </g>`;
        break;
      case 'eqMultiply': {
        const d = `M ${x0 + iw * 0.15},${y0} L ${cx},${cy - ih * 0.16} L ${x1 - iw * 0.15},${y0} L ${x1},${y0 + ih * 0.15} L ${cx + iw * 0.16},${cy} L ${x1},${y1 - ih * 0.15} L ${x1 - iw * 0.15},${y1} L ${cx},${cy + ih * 0.16} L ${x0 + iw * 0.15},${y1} L ${x0},${y1 - ih * 0.15} L ${cx - iw * 0.16},${cy} L ${x0},${y0 + ih * 0.15} Z`;
        geom = `<path d="${d}" ${common}/>`;
        break;
      }
      case 'donut': {
        const rx = iw / 2, ry = ih / 2, irx = rx * 0.52, iry = ry * 0.52;
        const d = `M ${cx - rx},${cy} A ${rx},${ry} 0 1,0 ${cx + rx},${cy} A ${rx},${ry} 0 1,0 ${cx - rx},${cy} Z M ${cx - irx},${cy} A ${irx},${iry} 0 1,1 ${cx + irx},${cy} A ${irx},${iry} 0 1,1 ${cx - irx},${cy} Z`;
        geom = `<path d="${d}" fill-rule="evenodd" ${common}/>`;
        break;
      }
      case 'heart': {
        const d = `M ${cx},${y1} C ${cx - iw * 0.55},${cy + ih * 0.15} ${x0},${y0 + ih * 0.1} ${cx - iw * 0.24},${y0 + ih * 0.04} C ${cx - iw * 0.08},${y0} ${cx},${y0 + ih * 0.16} ${cx},${y0 + ih * 0.26} C ${cx},${y0 + ih * 0.16} ${cx + iw * 0.08},${y0} ${cx + iw * 0.24},${y0 + ih * 0.04} C ${x1},${y0 + ih * 0.1} ${cx + iw * 0.55},${cy + ih * 0.15} ${cx},${y1} Z`;
        geom = `<path d="${d}" ${common}/>`;
        break;
      }
      case 'lightning':
        geom = `<polygon points="${x0 + iw * 0.42},${y0} ${x1 - iw * 0.08},${y0} ${x0 + iw * 0.52},${cy - ih * 0.06} ${x1},${cy - ih * 0.06} ${x0 + iw * 0.25},${y1} ${x0 + iw * 0.42},${cy + ih * 0.08} ${x0},${cy + ih * 0.08}" ${common}/>`;
        break;
      case 'moon': {
        const d = `M ${x1 - iw * 0.22},${y0 + ih * 0.05} A ${iw * 0.48},${ih * 0.48} 0 1,0 ${x1 - iw * 0.22},${y1 - ih * 0.05} A ${iw * 0.36},${ih * 0.44} 0 1,1 ${x1 - iw * 0.22},${y0 + ih * 0.05} Z`;
        geom = `<path d="${d}" ${common}/>`;
        break;
      }
      case 'cloud': {
        const d = `M ${x0 + iw * 0.24},${y1 - ih * 0.08} C ${x0 + iw * 0.04},${y1 - ih * 0.08} ${x0},${y0 + ih * 0.52} ${x0 + iw * 0.16},${y0 + ih * 0.42} C ${x0 + iw * 0.14},${y0 + ih * 0.14} ${x0 + iw * 0.42},${y0 + ih * 0.04} ${x0 + iw * 0.54},${y0 + ih * 0.2} C ${x0 + iw * 0.68},${y0 + ih * 0.06} ${x1 - iw * 0.1},${y0 + ih * 0.22} ${x1 - iw * 0.12},${y0 + ih * 0.44} C ${x1},${y0 + ih * 0.48} ${x1 - iw * 0.02},${y1 - ih * 0.08} ${x1 - iw * 0.22},${y1 - ih * 0.08} Z`;
        geom = `<path d="${d}" ${common}/>`;
        break;
      }
      case 'line':
      case 'lineArrow':
      case 'lineDoubleArrow': {
        const lsw = Math.max(2, sw || 3);
        const lsc = el.strokeColor && el.strokeColor !== 'transparent' ? el.strokeColor : (el.fillColor || '#1F3864');
        const mid = `m_${el.id}_${uidSuffix}`;
        let markerDefs = '';
        if (type !== 'line') {
          markerDefs = `<defs>
            <marker id="${mid}_end" markerWidth="10" markerHeight="10" refX="8" refY="5" orient="auto">
              <polygon points="0,1 10,5 0,9" fill="${lsc}"/>
            </marker>
            <marker id="${mid}_start" markerWidth="10" markerHeight="10" refX="2" refY="5" orient="auto">
              <polygon points="10,1 0,5 10,9" fill="${lsc}"/>
            </marker>
          </defs>`;
        }
        const mEnd = type !== 'line' ? `marker-end="url(#${mid}_end)"` : '';
        const mStart = type === 'lineDoubleArrow' ? `marker-start="url(#${mid}_start)"` : '';
        return `<svg viewBox="0 0 ${w} ${h}" width="100%" height="100%" style="display:block;overflow:visible">${markerDefs}<line x1="${x0 + 4}" y1="${cy}" x2="${x1 - 4}" y2="${cy}" stroke="${lsc}" stroke-width="${lsw}" stroke-dasharray="${dashAttr}" ${mStart} ${mEnd}/></svg>`;
      }
      case 'rightArrow': {
        const hw = iw * 0.34, sy = ih * 0.26;
        geom = `<polygon points="${x0},${y0 + sy} ${x1 - hw},${y0 + sy} ${x1 - hw},${y0} ${x1},${cy} ${x1 - hw},${y1} ${x1 - hw},${y1 - sy} ${x0},${y1 - sy}" ${common}/>`;
        break;
      }
      case 'leftArrow': {
        const hw = iw * 0.34, sy = ih * 0.26;
        geom = `<polygon points="${x1},${y0 + sy} ${x0 + hw},${y0 + sy} ${x0 + hw},${y0} ${x0},${cy} ${x0 + hw},${y1} ${x0 + hw},${y1 - sy} ${x1},${y1 - sy}" ${common}/>`;
        break;
      }
      case 'upArrow': {
        const hh = ih * 0.34, sx = iw * 0.26;
        geom = `<polygon points="${cx},${y0} ${x1},${y0 + hh} ${x1 - sx},${y0 + hh} ${x1 - sx},${y1} ${x0 + sx},${y1} ${x0 + sx},${y0 + hh} ${x0},${y0 + hh}" ${common}/>`;
        break;
      }
      case 'downArrow': {
        const hh = ih * 0.34, sx = iw * 0.26;
        geom = `<polygon points="${x0 + sx},${y0} ${x1 - sx},${y0} ${x1 - sx},${y1 - hh} ${x1},${y1 - hh} ${cx},${y1} ${x0},${y1 - hh} ${x0 + sx},${y1 - hh}" ${common}/>`;
        break;
      }
      case 'leftRightArrow': {
        const hw = iw * 0.24, sy = ih * 0.28;
        geom = `<polygon points="${x0},${cy} ${x0 + hw},${y0} ${x0 + hw},${y0 + sy} ${x1 - hw},${y0 + sy} ${x1 - hw},${y0} ${x1},${cy} ${x1 - hw},${y1} ${x1 - hw},${y1 - sy} ${x0 + hw},${y1 - sy} ${x0 + hw},${y1}" ${common}/>`;
        break;
      }
      case 'chevron': {
        const tip = iw * 0.24;
        geom = `<polygon points="${x0},${y0} ${x1 - tip},${y0} ${x1},${cy} ${x1 - tip},${y1} ${x0},${y1} ${x0 + tip},${cy}" ${common}/>`;
        break;
      }
      case 'pentagonArrow': {
        const tip = iw * 0.24;
        geom = `<polygon points="${x0},${y0} ${x1 - tip},${y0} ${x1},${cy} ${x1 - tip},${y1} ${x0},${y1}" ${common}/>`;
        break;
      }
      case 'star4':
      case 'star5':
      case 'star6':
      case 'star8': {
        const n = parseInt(type.replace('star', ''), 10);
        const rad = Math.min(iw, ih) / 2;
        geom = `<polygon points="${starPoints(cx, cy, n, rad, rad * 0.42)}" ${common}/>`;
        break;
      }
      case 'ribbon': {
        const bh = ih * 0.72;
        geom = `<path d="M ${x0},${y0 + ih * 0.14} L ${x1},${y0 + ih * 0.14} L ${x1 - iw * 0.08},${y0 + ih * 0.5} L ${x1},${y0 + bh + ih * 0.14} L ${x0},${y0 + bh + ih * 0.14} L ${x0 + iw * 0.08},${y0 + ih * 0.5} Z" ${common}/>`;
        break;
      }
      case 'calloutRect': {
        const bh = ih * 0.78;
        const d = `M ${x0 + 10},${y0} L ${x1 - 10},${y0} Q ${x1},${y0} ${x1},${y0 + 10} L ${x1},${y0 + bh - 10} Q ${x1},${y0 + bh} ${x1 - 10},${y0 + bh} L ${x0 + iw * 0.36},${y0 + bh} L ${x0 + iw * 0.20},${y1} L ${x0 + iw * 0.24},${y0 + bh} L ${x0 + 10},${y0 + bh} Q ${x0},${y0 + bh} ${x0},${y0 + bh - 10} L ${x0},${y0 + 10} Q ${x0},${y0} ${x0 + 10},${y0} Z`;
        geom = `<path d="${d}" ${common}/>`;
        break;
      }
      case 'calloutOval': {
        const bh = ih * 0.78;
        const rx = iw / 2, ry = bh / 2;
        const cyO = y0 + ry;
        const d = `M ${cx - rx},${cyO} A ${rx},${ry} 0 1,1 ${cx - rx * 0.25},${y0 + bh - 2} L ${x0 + iw * 0.16},${y1} L ${cx - rx * 0.52},${y0 + bh - 6} A ${rx},${ry} 0 0,1 ${cx - rx},${cyO} Z`;
        geom = `<path d="${d}" ${common}/>`;
        break;
      }
      case 'flowDocument': {
        const d = `M ${x0},${y0} L ${x1},${y0} L ${x1},${y1 - ih * 0.16} Q ${x0 + iw * 0.75},${y1 - ih * 0.32} ${cx},${y1 - ih * 0.12} Q ${x0 + iw * 0.25},${y1 + ih * 0.04} ${x0},${y1 - ih * 0.08} Z`;
        geom = `<path d="${d}" ${common}/>`;
        break;
      }
      case 'flowDatabase': {
        const ry = ih * 0.14;
        const d = `M ${x0},${y0 + ry} A ${iw / 2},${ry} 0 1,1 ${x1},${y0 + ry} L ${x1},${y1 - ry} A ${iw / 2},${ry} 0 1,1 ${x0},${y1 - ry} Z`;
        geom = `<g><path d="${d}" ${common}/><ellipse cx="${cx}" cy="${y0 + ry}" rx="${iw / 2}" ry="${ry}" fill="${fillAttr}" stroke="${strokeAttr}" stroke-width="${sw}"/></g>`;
        break;
      }
      case 'customBoolean': {
        const subs = el.boolShapes || [];
        const op = el.boolOp || 'union';
        const subSvgs = subs.map((s, si) => {
          const inner = WP.renderShapeSVG(Object.assign({}, s, { id: `${el.id}_bs${si}`, fillType: 'solid', fillColor: fillAttr === 'none' ? '#4472C4' : fillAttr, strokeWidth: 0 }), s.w, s.h, uidSuffix + '_' + si);
          const innerBody = inner.replace(/^<svg[^>]*>/, '').replace(/<\/svg>$/, '');
          return `<g transform="translate(${s.lx},${s.ly})">${innerBody}</g>`;
        });
        const maskWhite = subs.map((s, si) => {
          const inner = WP.renderShapeSVG(Object.assign({}, s, { id: `${el.id}_mw${si}`, fillType: 'solid', fillColor: '#FFFFFF', strokeWidth: 0 }), s.w, s.h, 'mw' + si);
          return `<g transform="translate(${s.lx},${s.ly})">${inner.replace(/^<svg[^>]*>/, '').replace(/<\/svg>$/, '')}</g>`;
        });
        const maskBlack = subs.map((s, si) => {
          const inner = WP.renderShapeSVG(Object.assign({}, s, { id: `${el.id}_mb${si}`, fillType: 'solid', fillColor: '#000000', strokeWidth: 0 }), s.w, s.h, 'mb' + si);
          return `<g transform="translate(${s.lx},${s.ly})">${inner.replace(/^<svg[^>]*>/, '').replace(/<\/svg>$/, '')}</g>`;
        });
        const mid = `bm_${el.id}_${uidSuffix}`;
        if (op === 'subtract' && subs.length >= 2) {
          defs += `<mask id="${mid}"><rect x="0" y="0" width="${w}" height="${h}" fill="white"/>${maskBlack.slice(1).join('')}</mask>`;
          geom = `<g mask="url(#${mid})">${subSvgs[0]}</g>`;
        } else if (op === 'intersect' && subs.length >= 2) {
          defs += `<mask id="${mid}"><rect x="0" y="0" width="${w}" height="${h}" fill="black"/>${maskWhite[1]}</mask>`;
          geom = `<g mask="url(#${mid})">${subSvgs[0]}</g>`;
        } else if (op === 'combine' && subs.length >= 2) {
          defs += `<mask id="${mid}_a"><rect x="0" y="0" width="${w}" height="${h}" fill="white"/>${maskBlack[1]}</mask>`
            + `<mask id="${mid}_b"><rect x="0" y="0" width="${w}" height="${h}" fill="white"/>${maskBlack[0]}</mask>`;
          geom = `<g mask="url(#${mid}_a)">${subSvgs[0]}</g><g mask="url(#${mid}_b)">${subSvgs[1]}</g>`;
        } else {
          geom = `<g>${subSvgs.join('')}</g>`;
        }
        break;
      }
      default:
        geom = `<rect x="${x0}" y="${y0}" width="${iw}" height="${ih}" ${common}/>`;
    }

    return `<svg viewBox="0 0 ${w} ${h}" width="100%" height="100%" style="display:block;overflow:visible">${defs}${geom}</svg>`;
  };

  // Built-in Vector Icons (SVG paths on 24x24 viewBox)
  WP.ICONS = [
    { id: 'check', name: 'Checkmark', path: 'M20 6L9 17l-5-5' },
    { id: 'rocket', name: 'Rocket', path: 'M4.5 16.5c-1.5 1.26-2 5-2 5s3.74-.5 5-2c.71-.84.7-2.13-.09-2.91a2.18 2.18 0 0 0-2.91-.09z M12 15l-3-3a22 22 0 0 1 2-3.95A12.88 12.88 0 0 1 22 2c0 2.72-.78 7.5-6 11a22.35 22.35 0 0 1-4 2z' },
    { id: 'target', name: 'Target', path: 'M12 22a10 10 0 1 0 0-20 10 10 0 0 0 0 20z M12 18a6 6 0 1 0 0-12 6 6 0 0 0 0 12z M12 14a2 2 0 1 0 0-4 2 2 0 0 0 0 4z' },
    { id: 'bulb', name: 'Lightbulb', path: 'M9 18h6 M10 22h4 M15.09 14c.18-.98.65-1.74 1.41-2.5A4.65 4.65 0 0 0 18 8 6 6 0 0 0 6 8c0 1 .23 2.23 1.5 3.5A4.61 4.61 0 0 1 8.91 14' },
    { id: 'chart', name: 'Trend Up', path: 'M23 6l-9.5 9.5-5-5L1 18 M17 6h6v6' },
    { id: 'users', name: 'Team', path: 'M17 21v-2a4 4 0 0 0-4-4H5a4 4 0 0 0-4 4v2 M9 7a4 4 0 1 0 0-8 4 4 0 0 0 0 8z M23 21v-2a4 4 0 0 0-3-3.87 M16 3.13a4 4 0 0 1 0 7.75' },
    { id: 'shield', name: 'Security', path: 'M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z' },
    { id: 'globe', name: 'Globe', path: 'M12 22a10 10 0 1 0 0-20 10 10 0 0 0 0 20z M2 12h20 M12 2a15.3 15.3 0 0 1 4 10 15.3 15.3 0 0 1-4 10 15.3 15.3 0 0 1-4-10 15.3 15.3 0 0 1 4-10z' },
    { id: 'clock', name: 'Clock', path: 'M12 22a10 10 0 1 0 0-20 10 10 0 0 0 0 20z M12 6v6l4 2' },
    { id: 'award', name: 'Award', path: 'M12 15a7 7 0 1 0 0-14 7 7 0 0 0 0 14z M8.21 13.89L7 23l5-3 5 3-1.21-9.12' },
    { id: 'cpu', name: 'Chip / AI', path: 'M4 4h16v16H4z M9 9h6v6H9z M9 1v3 M15 1v3 M9 20v3 M15 20v3 M20 9h3 M20 14h3 M1 9h3 M1 14h3' },
    { id: 'mail', name: 'Mail', path: 'M4 4h16c1.1 0 2 .9 2 2v12c0 1.1-.9 2-2 2H4c-1.1 0-2-.9-2-2V6c0-1.1.9-2 2-2z M22 6l-10 7L2 6' },
    { id: 'lock', name: 'Lock', path: 'M5 11h14v10H5z M7 11V7a5 5 0 0 1 10 0v4' },
    { id: 'star', name: 'Star', path: 'M12 2l3.09 6.26L22 9.27l-5 4.87 1.18 6.88L12 17.77l-6.18 3.25L7 14.14 2 9.27l6.91-1.01L12 2z' },
    { id: 'warn', name: 'Alert', path: 'M10.29 3.86L1.82 18a2 2 0 0 0 1.71 3h16.94a2 2 0 0 0 1.71-3L13.71 3.86a2 2 0 0 0-3.42 0z M12 9v4 M12 17h.01' },
    { id: 'code', name: 'Code', path: 'M16 18l6-6-6-6 M8 6l-6 6 6 6' }
  ];

  WP.renderIconSVG = function (el) {
    const ico = WP.ICONS.find(i => i.id === el.iconId) || WP.ICONS[0];
    const stroke = el.color || '#C43E1C';
    return `<svg viewBox="0 0 24 24" width="100%" height="100%" fill="none" stroke="${stroke}" stroke-width="${el.strokeWidth || 2}" stroke-linecap="round" stroke-linejoin="round" style="display:block"><path d="${ico.path}"/></svg>`;
  };

  WP.SYMBOLS = [
    '©', '®', '™', '§', '¶', '•', '◦', '▪', '★', '☆', '✓', '✔', '✕', '✗',
    '→', '←', '↑', '↓', '↔', '⇒', '⇐', '⇔', '∞', '≈', '≠', '≤', '≥', '±',
    '×', '÷', '√', '∑', '∏', '∫', '∂', '∆', '∇', '∈', '∉', '∪', '∩', '⊂',
    'α', 'β', 'γ', 'δ', 'θ', 'λ', 'μ', 'π', 'σ', 'φ', 'ω', 'Ω',
    '€', '£', '¥', '₹', '₿', '$', '°', '‰', '†', '‡'
  ];
})(window);
