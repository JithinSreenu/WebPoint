// WebPoint — Pure Offline ZIP, Real PPTX (OpenXML) Import/Export, HTML/PNG/SVG/PDF Exporters
(function (global) {
  'use strict';
  const WP = (global.WP = global.WP || {});

  // --- CRC32 & Minimal Pure-JS ZIP Writer (Store Method 0, UTF-8) ---
  const crcTable = (() => {
    const t = new Uint32Array(256);
    for (let i = 0; i < 256; i++) {
      let c = i;
      for (let k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
      t[i] = c >>> 0;
    }
    return t;
  })();

  function crc32(bytes) {
    let c = 0xFFFFFFFF;
    for (let i = 0; i < bytes.length; i++) c = crcTable[(c ^ bytes[i]) & 0xFF] ^ (c >>> 8);
    return (c ^ 0xFFFFFFFF) >>> 0;
  }

  const te = new TextEncoder();
  const td = new TextDecoder('utf-8');

  function makeZipBlob(files) {
    // files: [{ name: string, data: Uint8Array | string }]
    const localParts = [];
    const centralParts = [];
    let offset = 0;

    files.forEach(f => {
      const nameBytes = te.encode(f.name);
      const data = typeof f.data === 'string' ? te.encode(f.data) : f.data;
      const crc = crc32(data);

      const lh = new Uint8Array(30 + nameBytes.length);
      const lv = new DataView(lh.buffer);
      lv.setUint32(0, 0x04034b50, true);
      lv.setUint16(4, 20, true); // version needed
      lv.setUint16(6, 0x0800, true); // UTF-8
      lv.setUint16(8, 0, true); // Store
      lv.setUint16(10, 0, true);
      lv.setUint16(12, 0x5421, true);
      lv.setUint32(14, crc, true);
      lv.setUint32(18, data.length, true);
      lv.setUint32(22, data.length, true);
      lv.setUint16(26, nameBytes.length, true);
      lv.setUint16(28, 0, true);
      lh.set(nameBytes, 30);

      localParts.push(lh, data);

      const ch = new Uint8Array(46 + nameBytes.length);
      const cv = new DataView(ch.buffer);
      cv.setUint32(0, 0x02014b50, true);
      cv.setUint16(4, 20, true);
      cv.setUint16(6, 20, true);
      cv.setUint16(8, 0x0800, true);
      cv.setUint16(10, 0, true);
      cv.setUint16(12, 0, true);
      cv.setUint16(14, 0x5421, true);
      cv.setUint32(16, crc, true);
      cv.setUint32(20, data.length, true);
      cv.setUint32(24, data.length, true);
      cv.setUint16(28, nameBytes.length, true);
      cv.setUint16(30, 0, true);
      cv.setUint16(32, 0, true);
      cv.setUint16(34, 0, true);
      cv.setUint16(36, 0, true);
      cv.setUint32(38, 0, true);
      cv.setUint32(42, offset, true);
      ch.set(nameBytes, 46);
      centralParts.push(ch);

      offset += lh.length + data.length;
    });

    let centralSize = 0;
    centralParts.forEach(p => { centralSize += p.length; });

    const eocd = new Uint8Array(22);
    const ev = new DataView(eocd.buffer);
    ev.setUint32(0, 0x06054b50, true);
    ev.setUint16(4, 0, true);
    ev.setUint16(6, 0, true);
    ev.setUint16(8, files.length, true);
    ev.setUint16(10, files.length, true);
    ev.setUint32(12, centralSize, true);
    ev.setUint32(16, offset, true);
    ev.setUint16(20, 0, true);

    return new Blob([...localParts, ...centralParts, eocd], {
      type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
    });
  }

  // --- Pure-JS ZIP Reader (Store & Deflate via DecompressionStream) ---
  async function readZipEntries(arrayBuffer) {
    const bytes = new Uint8Array(arrayBuffer);
    const dv = new DataView(arrayBuffer);
    // Find EOCD
    let eocdOff = -1;
    for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 65558); i--) {
      if (dv.getUint32(i, true) === 0x06054b50) { eocdOff = i; break; }
    }
    if (eocdOff < 0) throw new Error('Invalid ZIP / PPTX archive');

    const totalEntries = dv.getUint16(eocdOff + 10, true);
    const cdOffset = dv.getUint32(eocdOff + 16, true);
    const entries = new Map();
    let ptr = cdOffset;

    for (let i = 0; i < totalEntries; i++) {
      if (dv.getUint32(ptr, true) !== 0x02014b50) break;
      const compMethod = dv.getUint16(ptr + 10, true);
      const compSize = dv.getUint32(ptr + 20, true);
      const nameLen = dv.getUint16(ptr + 28, true);
      const extraLen = dv.getUint16(ptr + 30, true);
      const commentLen = dv.getUint16(ptr + 32, true);
      const localOff = dv.getUint32(ptr + 42, true);
      const name = td.decode(bytes.subarray(ptr + 46, ptr + 46 + nameLen));
      ptr += 46 + nameLen + extraLen + commentLen;

      const lNameLen = dv.getUint16(localOff + 26, true);
      const lExtraLen = dv.getUint16(localOff + 28, true);
      const dataStart = localOff + 30 + lNameLen + lExtraLen;
      const slice = bytes.subarray(dataStart, dataStart + compSize);

      if (compMethod === 0) {
        entries.set(name, slice);
      } else if (compMethod === 8 && typeof DecompressionStream !== 'undefined') {
        const ds = new DecompressionStream('deflate-raw');
        const writer = ds.writable.getWriter();
        writer.write(slice);
        writer.close();
        const outBuf = await new Response(ds.readable).arrayBuffer();
        entries.set(name, new Uint8Array(outBuf));
      } else {
        throw new Error('Unsupported ZIP compression method ' + compMethod);
      }
    }
    return entries;
  }

  function xmlEsc(s) {
    return String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }

  function hex6(col, fallback = '1F1F1F') {
    if (!col || col === 'transparent') return fallback;
    if (col.startsWith('#')) {
      const h = col.slice(1);
      if (h.length === 3) return (h[0] + h[0] + h[1] + h[1] + h[2] + h[2]).toUpperCase();
      if (h.length >= 6) return h.slice(0, 6).toUpperCase();
    }
    const m = col.match(/rgba?\((\d+),\s*(\d+),\s*(\d+)/i);
    if (m) {
      return [m[1], m[2], m[3]].map(n => parseInt(n, 10).toString(16).padStart(2, '0')).join('').toUpperCase();
    }
    return fallback;
  }

  function dataUrlToBytes(dataUrl) {
    const m = dataUrl.match(/^data:([^;]+);base64,(.+)$/);
    if (!m) return null;
    const bin = atob(m[2]);
    const arr = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) arr[i] = bin.charCodeAt(i);
    const ext = m[1].includes('png') ? 'png' : m[1].includes('jpeg') || m[1].includes('jpg') ? 'jpg' : 'png';
    return { mime: m[1], ext, bytes: arr };
  }

  function stripHtmlToParas(html) {
    const tmp = document.createElement('div');
    tmp.innerHTML = html || '';
    const paras = [];
    const blocks = tmp.querySelectorAll('p, li, div, h1, h2, h3');
    if (blocks.length === 0) {
      const txt = tmp.textContent || '';
      if (txt.trim()) paras.push({ text: txt, bold: false, italic: false, bullet: false });
      return paras;
    }
    blocks.forEach(b => {
      if (b.querySelector('p, li')) return;
      const txt = b.textContent || '';
      const isBullet = b.tagName === 'LI';
      const bold = !!b.querySelector('b, strong');
      const italic = !!b.querySelector('i, em');
      paras.push({ text: txt, bold, italic, bullet: isBullet });
    });
    return paras;
  }

  const SHAPE_TO_PRST = {
    rect: 'rect', roundRect: 'roundRect', oval: 'ellipse', triangle: 'triangle',
    rightTriangle: 'rtTriangle', diamond: 'diamond', parallelogram: 'parallelogram',
    trapezoid: 'trapezoid', pentagon: 'pentagon', hexagon: 'hexagon', octagon: 'octagon',
    cross: 'plus', donut: 'donut', heart: 'heart', lightning: 'lightningBolt',
    moon: 'moon', cloud: 'cloud', rightArrow: 'rightArrow', leftArrow: 'leftArrow',
    upArrow: 'upArrow', downArrow: 'downArrow', leftRightArrow: 'leftRightArrow',
    chevron: 'chevron', pentagonArrow: 'homePlate', star4: 'star4', star5: 'star5',
    star6: 'star6', star8: 'star8', ribbon: 'ribbon', calloutRect: 'wedgeRectCallout',
    calloutOval: 'wedgeEllipseCallout', flowProcess: 'flowChartProcess',
    flowDecision: 'flowChartDecision', flowTerminator: 'flowChartTerminator',
    flowData: 'flowChartInputOutput', flowDocument: 'flowChartDocument',
    flowDatabase: 'flowChartMagneticDisk'
  };

  const PRST_TO_SHAPE = Object.fromEntries(Object.entries(SHAPE_TO_PRST).map(([k, v]) => [v, k]));

  WP.makeZipBlob = makeZipBlob;

  function buildChartXml(el, theme) {
    const cats = el.categories || ['Q1', 'Q2', 'Q3', 'Q4'];
    const series = el.series && el.series.length ? el.series : [{ name: 'Series 1', color: '#4472C4', values: [10, 20, 15, 28] }];
    const type = el.chartType || 'column';

    const serXml = series.map((s, si) => {
      const col = hex6(s.color || (theme.palette && theme.palette[si % theme.palette.length]) || '4472C4', '4472C4');
      const catPts = cats.map((c, ci) => `<c:pt idx="${ci}"><c:v>${xmlEsc(c)}</c:v></c:pt>`).join('');
      const valPts = cats.map((_, ci) => `<c:pt idx="${ci}"><c:v>${Number(s.values[ci]) || 0}</c:v></c:pt>`).join('');
      const serData = type === 'scatter'
        ? `<c:xVal><c:numRef><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="${cats.length}"/>${cats.map((_, ci) => `<c:pt idx="${ci}"><c:v>${ci + 1}</c:v></c:pt>`).join('')}</c:numCache></c:numRef></c:xVal><c:yVal><c:numRef><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="${cats.length}"/>${valPts}</c:numCache></c:numRef></c:yVal>`
        : `<c:cat><c:strRef><c:strCache><c:ptCount val="${cats.length}"/>${catPts}</c:strCache></c:strRef></c:cat><c:val><c:numRef><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="${cats.length}"/>${valPts}</c:numCache></c:numRef></c:val>`;
      return `<c:ser><c:idx val="${si}"/><c:order val="${si}"/><c:tx><c:v>${xmlEsc(s.name || 'Series')}</c:v></c:tx><c:spPr><a:solidFill><a:srgbClr val="${col}"/></a:solidFill></c:spPr>${serData}</c:ser>`;
    }).join('');

    let plotNode = '';
    let axesXml = '';
    if (type === 'pie') {
      plotNode = `<c:pieChart><c:varyColors val="1"/>${serXml}</c:pieChart>`;
    } else if (type === 'doughnut') {
      plotNode = `<c:doughnutChart><c:varyColors val="1"/>${serXml}<c:holeSize val="50"/></c:doughnutChart>`;
    } else if (type === 'line') {
      plotNode = `<c:lineChart><c:grouping val="standard"/>${serXml}<c:axId val="1"/><c:axId val="2"/></c:lineChart>`;
      axesXml = `<c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>`;
    } else if (type === 'area') {
      plotNode = `<c:areaChart><c:grouping val="standard"/>${serXml}<c:axId val="1"/><c:axId val="2"/></c:areaChart>`;
      axesXml = `<c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>`;
    } else if (type === 'scatter') {
      plotNode = `<c:scatterChart><c:scatterStyle val="lineMarker"/>${serXml}<c:axId val="1"/><c:axId val="2"/></c:scatterChart>`;
      axesXml = `<c:valAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:valAx><c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>`;
    } else {
      const dir = type === 'bar' ? 'bar' : 'col';
      plotNode = `<c:barChart><c:barDir val="${dir}"/><c:grouping val="clustered"/>${serXml}<c:axId val="1"/><c:axId val="2"/></c:barChart>`;
      axesXml = `<c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${dir === 'bar' ? 'l' : 'b'}"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${dir === 'bar' ? 'b' : 'l'}"/><c:crossAx val="1"/></c:valAx>`;
    }

    const titleXml = el.title ? `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${xmlEsc(el.title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>` : '<c:autoTitleDeleted val="1"/>';
    const legXml = el.showLegend !== false ? '<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>' : '';

    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <c:chart>${titleXml}<c:plotArea><c:layout/>${plotNode}${axesXml}</c:plotArea>${legXml}<c:plotVisOnly val="1"/></c:chart>
</c:chartSpace>`;
  }

  function buildTimingXml(animations, elIdToNum) {
    if (!animations || !animations.length) return '';
    let cId = 3;
    const parNodes = animations.map(a => {
      const spid = elIdToNum[a.elementId];
      if (!spid) return '';
      const durMs = Math.max(200, Math.round((a.duration || 0.6) * 1000));
      const nodeType = a.trigger === 'withPrev' ? 'withEffect' : a.trigger === 'afterPrev' ? 'afterEffect' : 'clickEffect';
      const presetClass = a.category === 'exit' ? 'exit' : a.category === 'emphasis' ? 'emph' : a.category === 'motion' ? 'path' : 'entr';
      const filterMap = { fade: 'fade', fadeOut: 'fade', wipe: 'wipe(right)', zoom: 'wheel(1)', flyIn: 'fly(fromBottom)', flyOut: 'fly(fromBottom)' };
      const filt = filterMap[a.effect] || 'fade';
      const p1 = cId++, p2 = cId++, p3 = cId++, p4 = cId++;
      return `<p:par><p:cTn id="${p1}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="${p2}" presetID="10" presetClass="${presetClass}" presetSubtype="0" fill="hold" nodeType="${nodeType}"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:set><p:cBhvr><p:cTn id="${p3}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn><p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="${a.category === 'exit' ? 'hidden' : 'visible'}"/></p:to></p:set><p:animEffect transition="${a.category === 'exit' ? 'out' : 'in'}" filter="${filt}"><p:cBhvr><p:cTn id="${p4}" dur="${durMs}"/><p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl></p:cBhvr></p:animEffect></p:childTnLst></p:par></p:childTnLst></p:par>`;
    }).filter(Boolean).join('');
    if (!parNodes) return '';
    return `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>${parNodes}</p:childTnLst></p:cTn></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>`;
  }

  // --- Export Deck to Real OpenXML .pptx Blob (Charts, Tables, Images, Shapes, Notes, Animations) ---
  WP.buildPPTXBlob = function (deck) {
    const EMU = 9525;
    const cx = Math.round(deck.master.width * EMU);
    const cy = Math.round(deck.master.height * EMU);
    const files = [];
    const mediaFiles = [];
    let mediaCounter = 1;
    let chartCounter = 1;
    const contentTypesOverrides = [
      '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>',
      '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.slideMaster+xml"/>',
      '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.slideLayout+xml"/>',
      '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>'
    ];
    const presRels = [
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>',
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>'
    ];
    const sldIdLst = [];

    const theme = WP.getThemeById(deck.master.themeId, deck.master.variantIdx);

    deck.slides.forEach((slide, sIdx) => {
      const sNum = sIdx + 1;
      const rIdSlide = `rId${sIdx + 10}`;
      const sldId = 256 + sIdx;
      presRels.push(`<Relationship Id="${rIdSlide}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${sNum}.xml"/>`);
      sldIdLst.push(`<p:sldId id="${sldId}" r:id="${rIdSlide}"/>`);
      contentTypesOverrides.push(`<Override PartName="/ppt/slides/slide${sNum}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`);

      const slideRels = [
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
      ];
      let relCounter = 2;
      let spTreeXml = '';
      const elIdToNum = {};

      // Background
      let bgHex = hex6(theme.bg, 'FFFFFF');
      if (slide.background) {
        if (slide.background.type === 'solid') bgHex = hex6(slide.background.color, bgHex);
        else if (slide.background.type === 'gradient') bgHex = hex6(slide.background.gradStart, bgHex);
      }

      slide.elements.forEach((el, eIdx) => {
        if (el.visible === false) return;
        const idNum = eIdx + 2;
        elIdToNum[el.id] = idNum;
        const x = Math.round(el.x * EMU), y = Math.round(el.y * EMU);
        const w = Math.max(EMU, Math.round(el.w * EMU)), h = Math.max(EMU, Math.round(el.h * EMU));
        const rot = Math.round((el.rotation || 0) * 60000);

        if (el.type === 'chart') {
          const cNum = chartCounter++;
          const cPath = `ppt/charts/chart${cNum}.xml`;
          const rId = `rId${relCounter++}`;
          slideRels.push(`<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart${cNum}.xml"/>`);
          contentTypesOverrides.push(`<Override PartName="/${cPath}" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`);
          files.push({ name: cPath, data: buildChartXml(el, theme) });
          spTreeXml += `<p:graphicFrame>
            <p:nvGraphicFramePr><p:cNvPr id="${idNum}" name="${xmlEsc(el.name || 'Chart')}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
            <p:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></p:xfrm>
            <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="${rId}"/></a:graphicData></a:graphic>
          </p:graphicFrame>`;
          return;
        }

        if (el.type === 'image' && el.src) {
          const parsed = dataUrlToBytes(el.src);
          if (parsed) {
            const mName = `image${mediaCounter++}.${parsed.ext}`;
            mediaFiles.push({ name: `ppt/media/${mName}`, data: parsed.bytes });
            const rId = `rId${relCounter++}`;
            slideRels.push(`<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${mName}"/>`);
            spTreeXml += `<p:pic>
              <p:nvPicPr><p:cNvPr id="${idNum}" name="${xmlEsc(el.name || 'Picture')}"/>
              <p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>
              <p:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
              <p:spPr><a:xfrm rot="${rot}"><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></a:xfrm>
              <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
            </p:pic>`;
          }
          return;
        }

        if (el.type === 'table' && el.cells) {
          const rows = el.cells.length || 1;
          const cols = (el.cells[0] && el.cells[0].length) || 1;
          const colW = Math.round(w / cols);
          const rowH = Math.round(h / rows);
          const gridCols = Array.from({ length: cols }, () => `<a:gridCol w="${colW}"/>`).join('');
          const rowsXml = el.cells.map((row, rIdx) => {
            const cellsXml = row.map(cell => {
              const txt = (cell.html || '').replace(/<[^>]+>/g, '');
              const fill = rIdx === 0 && el.headerRow ? hex6(el.accentColor || theme.accent, '4472C4')
                : (el.bandedRows && rIdx % 2 === 1 ? 'F3F2F1' : 'FFFFFF');
              const fg = rIdx === 0 && el.headerRow ? 'FFFFFF' : '1F1F1F';
              return `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="${Math.round((el.fontSize || 16) * 75)}" ${rIdx === 0 && el.headerRow ? 'b="1"' : ''}><a:solidFill><a:srgbClr val="${fg}"/></a:solidFill></a:rPr><a:t>${xmlEsc(txt)}</a:t></a:r></a:p></a:txBody><a:tcPr><a:solidFill><a:srgbClr val="${fill}"/></a:solidFill></a:tcPr></a:tc>`;
            }).join('');
            return `<a:tr h="${rowH}">${cellsXml}</a:tr>`;
          }).join('');
          spTreeXml += `<p:graphicFrame>
            <p:nvGraphicFramePr><p:cNvPr id="${idNum}" name="${xmlEsc(el.name || 'Table')}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>
            <p:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></p:xfrm>
            <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1" bandRow="1"/><a:tblGrid>${gridCols}</a:tblGrid>${rowsXml}</a:tbl></a:graphicData></a:graphic>
          </p:graphicFrame>`;
          return;
        }

        // Shape or TextBox
        const isText = el.type === 'text' || el.type === 'wordart';
        const prst = isText ? 'rect' : (SHAPE_TO_PRST[el.shapeType] || 'rect');
        const fillXml = el.fillType === 'solid'
          ? `<a:solidFill><a:srgbClr val="${hex6(el.fillColor, '4472C4')}"/></a:solidFill>`
          : el.fillType === 'gradient'
            ? `<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="${hex6(el.fillColor, '4472C4')}"/></a:gs><a:gs pos="100000"><a:srgbClr val="${hex6(el.fillGradEnd, '1F3864')}"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="1"/></a:gradFill>`
            : '<a:noFill/>';
        const lnXml = el.strokeWidth > 0 && el.strokeColor !== 'transparent'
          ? `<a:ln w="${Math.round(el.strokeWidth * 12700)}"><a:solidFill><a:srgbClr val="${hex6(el.strokeColor, '1F3864')}"/></a:solidFill></a:ln>`
          : '<a:ln><a:noFill/></a:ln>';

        const paras = stripHtmlToParas(el.html);
        const alignMap = { left: 'l', center: 'ctr', right: 'r', justify: 'just' };
        const valignMap = { top: 't', middle: 'ctr', bottom: 'b' };
        const sz100 = Math.round((el.fontSize || 20) * 75);
        const fgHex = hex6(el.color, '1F1F1F');
        const pXml = (paras.length ? paras : [{ text: '', bold: false, italic: false, bullet: false }]).map(p => {
          const bu = p.bullet ? '<a:buChar char="•"/>' : '<a:buNone/>';
          return `<a:p><a:pPr algn="${alignMap[el.align] || 'l'}">${bu}</a:pPr><a:r><a:rPr lang="en-US" sz="${sz100}" ${p.bold ? 'b="1"' : ''} ${p.italic ? 'i="1"' : ''} dirty="0"><a:solidFill><a:srgbClr val="${fgHex}"/></a:solidFill></a:rPr><a:t>${xmlEsc(p.text)}</a:t></a:r></a:p>`;
        }).join('');

        spTreeXml += `<p:sp>
          <p:nvSpPr><p:cNvPr id="${idNum}" name="${xmlEsc(el.name || 'Shape')}"/><p:cNvSpPr ${isText ? 'txBox="1"' : ''}/><p:nvPr/></p:nvSpPr>
          <p:spPr><a:xfrm rot="${rot}"><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></a:xfrm>
          <a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>${fillXml}${lnXml}</p:spPr>
          <p:txBody><a:bodyPr anchor="${valignMap[el.valign] || 't'}" wrap="square"/><a:lstStyle/>${pXml}</p:txBody>
        </p:sp>`;
      });

      // Speaker Notes
      if (slide.notes && slide.notes.trim()) {
        const nRelId = `rId${relCounter++}`;
        slideRels.push(`<Relationship Id="${nRelId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide${sNum}.xml"/>`);
        contentTypesOverrides.push(`<Override PartName="/ppt/notesSlides/notesSlide${sNum}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>`);
        files.push({
          name: `ppt/notesSlides/_rels/notesSlide${sNum}.xml.rels`,
          data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="../slides/slide${sNum}.xml"/></Relationships>`
        });
        files.push({
          name: `ppt/notesSlides/notesSlide${sNum}.xml`,
          data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${xmlEsc(slide.notes)}</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:notes>`
        });
      }

      files.push({
        name: `ppt/slides/_rels/slide${sNum}.xml.rels`,
        data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${slideRels.join('')}</Relationships>`
      });
      const timingXml = buildTimingXml(slide.animations, elIdToNum);
      files.push({
        name: `ppt/slides/slide${sNum}.xml`,
        data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg><p:bgPr><a:solidFill><a:srgbClr val="${bgHex}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      ${spTreeXml}
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
  ${timingXml}
</p:sld>`
      });
    });

    files.push(...mediaFiles);

    files.push({
      name: '[Content_Types].xml',
      data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Default Extension="jpg" ContentType="image/jpeg"/>
  ${contentTypesOverrides.join('')}
</Types>`
    });

    files.push({
      name: '_rels/.rels',
      data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>`
    });

    files.push({
      name: 'ppt/_rels/presentation.xml.rels',
      data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${presRels.join('')}
</Relationships>`
    });

    files.push({
      name: 'ppt/presentation.xml',
      data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst>${sldIdLst.join('')}</p:sldIdLst>
  <p:sldSz cx="${cx}" cy="${cy}" type="screen16x9"/>
  <p:notesSz cx="${cy}" cy="${cx}"/>
</p:presentation>`
    });

    files.push({
      name: 'ppt/slideMasters/_rels/slideMaster1.xml.rels',
      data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/></Relationships>`
    });

    files.push({
      name: 'ppt/slideMasters/slideMaster1.xml',
      data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>`
    });

    files.push({
      name: 'ppt/slideLayouts/_rels/slideLayout1.xml.rels',
      data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>`
    });

    files.push({
      name: 'ppt/slideLayouts/slideLayout1.xml',
      data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank"><p:cSld name="Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld></p:sldLayout>`
    });

    files.push({
      name: 'ppt/theme/theme1.xml',
      data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="WebPointTheme"><a:themeElements><a:clrScheme name="WebPoint"><a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="1F3864"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2><a:accent1><a:srgbClr val="${hex6(theme.accent, 'C43E1C')}"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2><a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4><a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme><a:fontScheme name="WebPoint"><a:majorFont><a:latin typeface="Segoe UI"/></a:majorFont><a:minorFont><a:latin typeface="Segoe UI"/></a:minorFont></a:fontScheme><a:fmtScheme name="WebPoint"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`
    });

    return makeZipBlob(files);
  };

  WP.exportPPTX = function (deck) {
    const blob = WP.buildPPTXBlob(deck);
    WP.downloadBlob(blob, (deck.title || 'presentation') + '.pptx');
    if (WP.setUnsaved) WP.setUnsaved(false);
    WP.toast('Exported real PowerPoint (.pptx) file!');
  };

  // --- Import Real OpenXML .pptx (Theme Colors, Gradients, Strokes, Tables, Images, Notes) ---
  WP.importPPTX = async function (arrayBuffer, fileName = 'Imported Deck') {
    const entries = await readZipEntries(arrayBuffer);
    const parser = new DOMParser();
    const EMU = 9525;

    const getXml = (path) => {
      const b = entries.get(path);
      if (!b) return null;
      return parser.parseFromString(td.decode(b), 'application/xml');
    };

    // Parse theme color scheme
    const themeColors = {
      dk1: '#000000', lt1: '#FFFFFF', dk2: '#1F3864', lt2: '#E7E6E6',
      accent1: '#4472C4', accent2: '#ED7D31', accent3: '#A5A5A5',
      accent4: '#FFC000', accent5: '#5B9BD5', accent6: '#70AD47',
      tx1: '#000000', bg1: '#FFFFFF', tx2: '#1F3864', bg2: '#E7E6E6'
    };
    const themeDoc = getXml('ppt/theme/theme1.xml');
    if (themeDoc) {
      ['dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6'].forEach(k => {
        const tag = themeDoc.getElementsByTagNameNS('*', k)[0];
        const srgb = tag?.getElementsByTagNameNS('*', 'srgbClr')[0]?.getAttribute('val');
        const sys = tag?.getElementsByTagNameNS('*', 'sysClr')[0]?.getAttribute('lastClr');
        if (srgb) themeColors[k] = '#' + srgb;
        else if (sys) themeColors[k] = '#' + sys;
      });
      themeColors.bg1 = themeColors.lt1; themeColors.tx1 = themeColors.dk1;
      themeColors.bg2 = themeColors.lt2; themeColors.tx2 = themeColors.dk2;
    }

    const resolveClr = (container) => {
      if (!container) return null;
      const sc = container.getElementsByTagNameNS('*', 'srgbClr')[0];
      if (sc) return '#' + sc.getAttribute('val');
      const sch = container.getElementsByTagNameNS('*', 'schemeClr')[0];
      if (sch) return themeColors[sch.getAttribute('val')] || null;
      return null;
    };

    const presDoc = getXml('ppt/presentation.xml');
    const presRelsDoc = getXml('ppt/_rels/presentation.xml.rels');
    if (!presDoc) throw new Error('Missing ppt/presentation.xml');

    const sldSz = presDoc.getElementsByTagNameNS('*', 'sldSz')[0];
    const width = sldSz ? Math.round(parseInt(sldSz.getAttribute('cx') || '12192000', 10) / EMU) : 1280;
    const height = sldSz ? Math.round(parseInt(sldSz.getAttribute('cy') || '6858000', 10) / EMU) : 720;

    const relMap = {};
    if (presRelsDoc) {
      Array.from(presRelsDoc.getElementsByTagName('Relationship')).forEach(r => {
        relMap[r.getAttribute('Id')] = r.getAttribute('Target');
      });
    }

    const sldIds = Array.from(presDoc.getElementsByTagNameNS('*', 'sldId'));
    const slideTargets = sldIds.map(n => {
      const rId = n.getAttribute('r:id') || n.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
      let t = relMap[rId] || '';
      if (!t.startsWith('ppt/')) t = 'ppt/' + t.replace(/^\/+/, '');
      return t;
    }).filter(Boolean);

    const deck = WP.createEmptyDeck(fileName.replace(/\.pptx$/i, ''));
    deck.master.width = width;
    deck.master.height = height;
    deck.slides = [];

    for (const sPath of slideTargets) {
      const sDoc = getXml(sPath);
      if (!sDoc) continue;
      const sFile = sPath.split('/').pop();
      const relsPath = sPath.replace(sFile, '_rels/' + sFile + '.rels');
      const sRelsDoc = getXml(relsPath);
      const sRels = {};
      if (sRelsDoc) {
        Array.from(sRelsDoc.getElementsByTagName('Relationship')).forEach(r => {
          sRels[r.getAttribute('Id')] = r.getAttribute('Target');
        });
      }

      const slide = WP.createSlide('blank', deck);
      slide.elements = [];
      slide.pptxPath = sPath;
      slide.pptxRelsPath = relsPath;

      // Background fill (solid or gradient)
      const bgNode = sDoc.getElementsByTagNameNS('*', 'bg')[0];
      if (bgNode) {
        const bgGrad = bgNode.getElementsByTagNameNS('*', 'gradFill')[0];
        if (bgGrad) {
          const gs = Array.from(bgGrad.getElementsByTagNameNS('*', 'gs'));
          const c1 = resolveClr(gs[0]) || '#FFFFFF';
          const c2 = resolveClr(gs[gs.length - 1]) || c1;
          slide.background = { type: 'gradient', color: c1, gradStart: c1, gradEnd: c2, gradAngle: 135, pattern: 'dots', image: '' };
        } else {
          const bgCol = resolveClr(bgNode);
          if (bgCol) slide.background = { type: 'solid', color: bgCol, gradStart: bgCol, gradEnd: bgCol, gradAngle: 135, pattern: 'dots', image: '' };
        }
      }

      const spTree = sDoc.getElementsByTagNameNS('*', 'spTree')[0];
      if (spTree) {
        Array.from(spTree.children).forEach(node => {
          const ln = node.localName;
          if (ln === 'sp') {
            const xfrm = node.getElementsByTagNameNS('*', 'xfrm')[0];
            if (!xfrm) return;
            const off = xfrm.getElementsByTagNameNS('*', 'off')[0];
            const ext = xfrm.getElementsByTagNameNS('*', 'ext')[0];
            const x = Math.round(parseInt(off?.getAttribute('x') || '0', 10) / EMU);
            const y = Math.round(parseInt(off?.getAttribute('y') || '0', 10) / EMU);
            const w = Math.max(20, Math.round(parseInt(ext?.getAttribute('cx') || '1905000', 10) / EMU));
            const h = Math.max(20, Math.round(parseInt(ext?.getAttribute('cy') || '952500', 10) / EMU));
            const rot = Math.round(parseInt(xfrm.getAttribute('rot') || '0', 10) / 60000);

            const prstGeom = node.getElementsByTagNameNS('*', 'prstGeom')[0];
            const prst = prstGeom?.getAttribute('prst') || 'rect';
            const cNvPr = node.getElementsByTagNameNS('*', 'cNvPr')[0];
            const name = cNvPr?.getAttribute('name') || 'Shape';
            const cNvSpPr = node.getElementsByTagNameNS('*', 'cNvSpPr')[0];
            const isTxBox = cNvSpPr?.getAttribute('txBox') === '1';

            const spPr = node.getElementsByTagNameNS('*', 'spPr')[0];
            let fillType = 'none', fillColor = '#4472C4', fillGradEnd = '#1F3864';
            const sf = spPr?.getElementsByTagNameNS('*', 'solidFill')[0];
            const gf = spPr?.getElementsByTagNameNS('*', 'gradFill')[0];
            if (gf) {
              const gs = Array.from(gf.getElementsByTagNameNS('*', 'gs'));
              fillType = 'gradient';
              fillColor = resolveClr(gs[0]) || fillColor;
              fillGradEnd = resolveClr(gs[gs.length - 1]) || fillColor;
            } else if (sf) {
              const c = resolveClr(sf);
              if (c) { fillType = 'solid'; fillColor = c; }
            }

            let strokeColor = 'transparent', strokeWidth = 0;
            const lnNode = spPr?.getElementsByTagNameNS('*', 'ln')[0];
            if (lnNode && !lnNode.getElementsByTagNameNS('*', 'noFill').length) {
              const lc = resolveClr(lnNode);
              if (lc) {
                strokeColor = lc;
                strokeWidth = Math.max(1, Math.round(parseInt(lnNode.getAttribute('w') || '12700', 10) / 12700));
              }
            }

            let fontSize = 20, fg = '#1F1F1F', align = 'left', fontFamily = 'Segoe UI, Arial, sans-serif';
            const pNodes = Array.from(node.getElementsByTagNameNS('*', 'p'));
            const htmlParts = [];
            pNodes.forEach(p => {
              const pPr = p.getElementsByTagNameNS('*', 'pPr')[0];
              const algn = pPr?.getAttribute('algn');
              if (algn === 'ctr') align = 'center';
              else if (algn === 'r') align = 'right';
              else if (algn === 'just') align = 'justify';
              const runs = Array.from(p.getElementsByTagNameNS('*', 'r'));
              let pText = '';
              runs.forEach(r => {
                const rPr = r.getElementsByTagNameNS('*', 'rPr')[0];
                const t = r.getElementsByTagNameNS('*', 't')[0]?.textContent || '';
                if (rPr?.getAttribute('sz')) fontSize = Math.round(parseInt(rPr.getAttribute('sz'), 10) / 75);
                const lat = rPr?.getElementsByTagNameNS('*', 'latin')[0]?.getAttribute('typeface');
                if (lat) fontFamily = `${lat}, Segoe UI, sans-serif`;
                const rc = resolveClr(rPr);
                if (rc) fg = rc;
                let frag = xmlEsc(t);
                if (rPr?.getAttribute('b') === '1') frag = `<b>${frag}</b>`;
                if (rPr?.getAttribute('i') === '1') frag = `<i>${frag}</i>`;
                if (rPr?.getAttribute('u') && rPr.getAttribute('u') !== 'none') frag = `<u>${frag}</u>`;
                pText += frag;
              });
              if (pText || runs.length === 0) {
                const hasBu = p.getElementsByTagNameNS('*', 'buChar').length > 0;
                htmlParts.push(hasBu ? `<li>${pText}</li>` : `<p>${pText || '<br>'}</p>`);
              }
            });

            const shapeType = PRST_TO_SHAPE[prst] || 'rect';
            slide.elements.push(WP.defaultElement({
              type: isTxBox || (fillType === 'none' && strokeWidth === 0) ? 'text' : 'shape',
              shapeType,
              name, x, y, w, h, rotation: rot,
              fillType, fillColor, fillGradEnd,
              strokeColor, strokeWidth,
              color: fg, fontSize, fontFamily, align,
              html: htmlParts.join('')
            }));
          } else if (ln === 'pic') {
            const xfrm = node.getElementsByTagNameNS('*', 'xfrm')[0];
            const off = xfrm?.getElementsByTagNameNS('*', 'off')[0];
            const ext = xfrm?.getElementsByTagNameNS('*', 'ext')[0];
            const cNvPr = node.getElementsByTagNameNS('*', 'cNvPr')[0];
            const picName = cNvPr?.getAttribute('name') || cNvPr?.getAttribute('descr') || 'Picture';
            const blip = node.getElementsByTagNameNS('*', 'blip')[0];
            const rId = blip?.getAttribute('r:embed') || blip?.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'embed');
            const target = sRels[rId];
            if (target) {
              const norm = target.startsWith('../') ? 'ppt/' + target.slice(3) : 'ppt/slides/' + target;
              const imgBytes = entries.get(norm);
              if (imgBytes) {
                const extLower = norm.split('.').pop().toLowerCase();
                const mime = extLower === 'png' ? 'image/png' : extLower === 'gif' ? 'image/gif' : extLower === 'svg' ? 'image/svg+xml' : extLower === 'webp' ? 'image/webp' : 'image/jpeg';
                let bin = '';
                for (let k = 0; k < imgBytes.length; k++) bin += String.fromCharCode(imgBytes[k]);
                const src = `data:${mime};base64,${btoa(bin)}`;
                slide.elements.push(WP.defaultElement({
                  type: 'image', name: picName, src,
                  altText: cNvPr?.getAttribute('descr') || '',
                  pptxRelId: rId, pptxMediaPath: norm,
                  x: Math.round(parseInt(off?.getAttribute('x') || '0', 10) / EMU),
                  y: Math.round(parseInt(off?.getAttribute('y') || '0', 10) / EMU),
                  w: Math.max(40, Math.round(parseInt(ext?.getAttribute('cx') || '2000000', 10) / EMU)),
                  h: Math.max(40, Math.round(parseInt(ext?.getAttribute('cy') || '1500000', 10) / EMU)),
                  html: ''
                }));
              }
            }
          } else if (ln === 'graphicFrame') {
            const xfrm = node.getElementsByTagNameNS('*', 'xfrm')[0];
            const off = xfrm?.getElementsByTagNameNS('*', 'off')[0];
            const ext = xfrm?.getElementsByTagNameNS('*', 'ext')[0];
            const gx = Math.round(parseInt(off?.getAttribute('x') || '800000', 10) / EMU);
            const gy = Math.round(parseInt(off?.getAttribute('y') || '1200000', 10) / EMU);
            const gw = Math.max(120, Math.round(parseInt(ext?.getAttribute('cx') || '6000000', 10) / EMU));
            const gh = Math.max(60, Math.round(parseInt(ext?.getAttribute('cy') || '3000000', 10) / EMU));

            const chartRef = node.getElementsByTagNameNS('*', 'chart')[0];
            if (chartRef) {
              const rId = chartRef.getAttribute('r:id') || chartRef.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
              const target = sRels[rId];
              if (target) {
                const cPath = target.startsWith('../') ? 'ppt/' + target.slice(3) : 'ppt/slides/' + target;
                const cDoc = getXml(cPath);
                if (cDoc) {
                  let chartType = 'column';
                  if (cDoc.getElementsByTagNameNS('*', 'pieChart').length) chartType = 'pie';
                  else if (cDoc.getElementsByTagNameNS('*', 'doughnutChart').length) chartType = 'doughnut';
                  else if (cDoc.getElementsByTagNameNS('*', 'lineChart').length) chartType = 'line';
                  else if (cDoc.getElementsByTagNameNS('*', 'areaChart').length) chartType = 'area';
                  else if (cDoc.getElementsByTagNameNS('*', 'scatterChart').length) chartType = 'scatter';
                  else if (cDoc.getElementsByTagNameNS('*', 'barChart')[0]?.getElementsByTagNameNS('*', 'barDir')[0]?.getAttribute('val') === 'bar') chartType = 'bar';

                  const cTitle = Array.from(cDoc.getElementsByTagNameNS('*', 'title')[0]?.getElementsByTagNameNS('*', 't') || []).map(t => t.textContent).join(' ').trim();
                  const serNodes = Array.from(cDoc.getElementsByTagNameNS('*', 'ser'));
                  let categories = [];
                  const series = serNodes.map((sn, si) => {
                    const sName = sn.getElementsByTagNameNS('*', 'tx')[0]?.getElementsByTagNameNS('*', 'v')[0]?.textContent || ('Series ' + (si + 1));
                    const sCol = resolveClr(sn.getElementsByTagNameNS('*', 'spPr')[0]) || '#4472C4';
                    if (si === 0) {
                      const catPts = Array.from(sn.getElementsByTagNameNS('*', 'cat')[0]?.getElementsByTagNameNS('*', 'pt') || []);
                      categories = catPts.map(pt => pt.getElementsByTagNameNS('*', 'v')[0]?.textContent || '');
                    }
                    const valPts = Array.from((sn.getElementsByTagNameNS('*', 'val')[0] || sn.getElementsByTagNameNS('*', 'yVal')[0])?.getElementsByTagNameNS('*', 'pt') || []);
                    const values = valPts.map(pt => parseFloat(pt.getElementsByTagNameNS('*', 'v')[0]?.textContent || '0') || 0);
                    return { name: sName, color: sCol, values };
                  });
                  if (!categories.length && series[0]) categories = series[0].values.map((_, i) => 'Item ' + (i + 1));
                  if (series.length) {
                    slide.elements.push(WP.defaultElement({
                      type: 'chart', name: 'Imported Chart', chartType, title: cTitle,
                      x: gx, y: gy, w: gw, h: gh, categories, series, showLegend: true, showValues: true
                    }));
                  }
                }
              }
            }

            const tbl = node.getElementsByTagNameNS('*', 'tbl')[0];
            if (tbl) {
              const trs = Array.from(tbl.getElementsByTagNameNS('*', 'tr'));
              const cells = trs.map(tr => Array.from(tr.getElementsByTagNameNS('*', 'tc')).map(tc => {
                const txt = Array.from(tc.getElementsByTagNameNS('*', 't')).map(t => t.textContent).join(' ');
                const tcPr = tc.getElementsByTagNameNS('*', 'tcPr')[0];
                const bg = resolveClr(tcPr);
                return { html: xmlEsc(txt), bg: bg || undefined };
              }));
              if (cells.length) {
                slide.elements.push(WP.defaultElement({
                  type: 'table', name: 'Imported Table',
                  x: gx, y: gy, w: gw, h: gh,
                  cells, headerRow: true, bandedRows: true, fontSize: 16
                }));
              }
            }
          }
        });
      }

      // Import Speaker Notes if referenced in slide rels
      const notesTarget = Object.values(sRels).find(t => t.includes('notesSlide'));
      if (notesTarget) {
        const nPath = notesTarget.startsWith('../') ? 'ppt/' + notesTarget.slice(3) : 'ppt/slides/' + notesTarget;
        const nDoc = getXml(nPath);
        if (nDoc) {
          const texts = Array.from(nDoc.getElementsByTagNameNS('*', 't')).map(t => t.textContent).join(' ').trim();
          if (texts) slide.notes = texts;
        }
      }

      deck.slides.push(slide);
    }
    if (!deck.slides.length) deck.slides.push(WP.createSlide('title', deck));
    return deck;
  };

  // --- Patch Original PPTX ZIP Directly with Replaced Slot Images (Preserves 100% Original Master XML!) ---
  WP.exportPatchedPPTX = async function (rawBase64, slotReplacements, outName = 'presentation') {
    const bin = atob(rawBase64);
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    const entries = await readZipEntries(bytes.buffer);
    const parser = new DOMParser();
    const ser = new XMLSerializer();

    let slotCounter = 1;
    for (const rep of slotReplacements) {
      if (!rep.dataUrl || !rep.pptxRelsPath || !rep.pptxRelId) continue;
      const parsed = dataUrlToBytes(rep.dataUrl);
      if (!parsed) continue;
      const mediaName = `wp_slot_${slotCounter++}.${parsed.ext}`;
      entries.set(`ppt/media/${mediaName}`, parsed.bytes);

      const relRaw = entries.get(rep.pptxRelsPath);
      if (relRaw) {
        const doc = parser.parseFromString(td.decode(relRaw), 'application/xml');
        Array.from(doc.getElementsByTagName('Relationship')).forEach(r => {
          if (r.getAttribute('Id') === rep.pptxRelId) {
            r.setAttribute('Target', `../media/${mediaName}`);
          }
        });
        entries.set(rep.pptxRelsPath, te.encode(ser.serializeToString(doc)));
      }
    }

    const outFiles = [];
    entries.forEach((data, name) => outFiles.push({ name, data }));
    const blob = makeZipBlob(outFiles);
    WP.downloadBlob(blob, outName + '.pptx');
    if (WP.setUnsaved) WP.setUnsaved(false);
    WP.toast('Exported final .pptx preserving original PowerPoint template XML!');
  };

  WP.downloadBlob = function (blob, filename) {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
  };

  WP.exportWebPointJSON = function (deck) {
    const blob = new Blob([JSON.stringify(deck, null, 2)], { type: 'application/json' });
    WP.downloadBlob(blob, (deck.title || 'presentation') + '.webpoint.json');
    if (WP.setUnsaved) WP.setUnsaved(false);
    WP.toast('Saved .webpoint.json project file');
  };

  // --- Export Standalone Playable Offline HTML Presentation ---
  WP.exportStandaloneHTML = function (deck) {
    const w = deck.master.width, h = deck.master.height;
    const slidesHTML = deck.slides.map((s, idx) => {
      const bg = WP.renderBackgroundCSS(s, deck);
      const extraBg = WP.renderBackgroundExtraStyle(s, deck);
      const decor = WP.renderThemeDecorSVG(s, deck);
      const els = s.elements.filter(e => e.visible !== false).map(el => WP.renderElementHTML(el, deck, 'exp_' + idx)).join('');
      return `<section class="wp-slide" data-idx="${idx}" data-trans="${s.transition?.type || 'none'}" style="width:${w}px;height:${h}px;background:${bg};${extraBg}">${decor}${els}</section>`;
    }).join('\n');

    const html = `<!DOCTYPE html>
<html lang="en"><head><meta charset="UTF-8"><title>${xmlEsc(deck.title || 'WebPoint Presentation')}</title>
<style>
  *{box-sizing:border-box}html,body{margin:0;width:100%;height:100%;background:#000;overflow:hidden;font-family:"Segoe UI",Arial,sans-serif}
  #stage{position:relative;width:100vw;height:100vh;display:flex;align-items:center;justify-content:center}
  .wp-slide{position:absolute;overflow:hidden;display:none;box-shadow:0 12px 48px rgba(0,0,0,0.6);transform-origin:center center}
  .wp-slide.active{display:block;animation:fadeIn .45s ease}
  @keyframes fadeIn{from{opacity:0}to{opacity:1}}
  #hud{position:fixed;bottom:16px;left:18px;background:rgba(20,20,20,.75);color:#fff;padding:6px 12px;border-radius:20px;font-size:12px;display:flex;gap:10px;align-items:center;opacity:.35;transition:.2s}
  #hud:hover{opacity:1}
  #hud button{background:none;border:none;color:#fff;cursor:pointer;font-size:14px}
  .ppt-table{width:100%;height:100%;border-collapse:collapse;table-layout:fixed}.ppt-table td,.ppt-table th{border:1px solid #B3B0AD;padding:6px 8px}
</style></head>
<body>
<div id="stage">${slidesHTML}</div>
<div id="hud"><button onclick="go(-1)">◀</button><span id="ctr">1 / ${deck.slides.length}</span><button onclick="go(1)">▶</button></div>
<script>
let cur=0;const slides=Array.from(document.querySelectorAll('.wp-slide'));
function fit(){const s=Math.min(innerWidth/\${w},innerHeight/\${h});slides.forEach(el=>el.style.transform='scale('+s+')');}
function show(i){cur=Math.max(0,Math.min(slides.length-1,i));slides.forEach((s,idx)=>s.classList.toggle('active',idx===cur));document.getElementById('ctr').textContent=(cur+1)+' / '+slides.length;}
function go(d){show(cur+d);}
addEventListener('resize',fit);addEventListener('keydown',e=>{if(['ArrowRight','ArrowDown',' ','PageDown','Enter'].includes(e.key))go(1);if(['ArrowLeft','ArrowUp','PageUp'].includes(e.key))go(-1);});
document.getElementById('stage').addEventListener('click',()=>go(1));
fit();show(0);
<\/script></body></html>`;
    WP.downloadBlob(new Blob([html], { type: 'text/html' }), (deck.title || 'presentation') + '_playable.html');
    if (WP.setUnsaved) WP.setUnsaved(false);
    WP.toast('Exported standalone offline HTML slideshow!');
  };

  // --- Export Current Slide as SVG or PNG ---
  WP.exportSlidePNG = async function (slide, deck, asSVG = false) {
    const w = deck.master.width, h = deck.master.height;
    const bg = WP.renderBackgroundCSS(slide, deck);
    const decor = WP.renderThemeDecorSVG(slide, deck);
    const els = slide.elements.filter(e => e.visible !== false).map(el => WP.renderElementHTML(el, deck, 'png')).join('');
    const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}">
      <foreignObject width="100%" height="100%">
        <div xmlns="http://www.w3.org/1999/xhtml" style="position:relative;width:${w}px;height:${h}px;background:${bg};font-family:'Segoe UI',Arial,sans-serif;overflow:hidden">
          ${decor}${els}
        </div>
      </foreignObject>
    </svg>`;

    if (asSVG) {
      WP.downloadBlob(new Blob([svg], { type: 'image/svg+xml' }), `${deck.title || 'slide'}_slide.svg`);
      WP.toast('Exported slide as SVG');
      return;
    }

    const img = new Image();
    const url = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg);
    await new Promise((res, rej) => { img.onload = res; img.onerror = rej; img.src = url; });
    const dpr = 2; // 2x HiDPI crisp PNG export (e.g. 2560x1440)
    const canvas = document.createElement('canvas');
    canvas.width = w * dpr; canvas.height = h * dpr;
    const ctx = canvas.getContext('2d');
    ctx.scale(dpr, dpr);
    ctx.drawImage(img, 0, 0, w, h);
    canvas.toBlob(blob => {
      if (blob) {
        WP.downloadBlob(blob, `${deck.title || 'slide'}_slide.png`);
        WP.toast('Exported crisp 2x HiDPI slide PNG');
      }
    }, 'image/png');
  };

  // --- Print / Export PDF (Slides or Multi-Slide Handouts) ---
  WP.printDeck = function (deck, perPage = 1) {
    let pd = document.getElementById('print-deck');
    if (!pd) {
      pd = document.createElement('div');
      pd.id = 'print-deck';
      pd.className = 'hidden';
      document.body.appendChild(pd);
    }
    const w = deck.master.width, h = deck.master.height;
    if (perPage > 1) {
      const chunks = [];
      for (let i = 0; i < deck.slides.length; i += perPage) chunks.push(deck.slides.slice(i, i + perPage));
      const scale = perPage === 2 ? 0.45 : 0.32;
      pd.innerHTML = chunks.map(grp => {
        const cards = grp.map(s => {
          const idx = deck.slides.indexOf(s);
          const bg = WP.renderBackgroundCSS(s, deck);
          const decor = WP.renderThemeDecorSVG(s, deck);
          const els = s.elements.filter(e => e.visible !== false).map(el => WP.renderElementHTML(el, deck, 'hnd_' + idx)).join('');
          return `<div style="border:1px solid #999;padding:8px;border-radius:4px">
            <div style="font-size:11px;font-weight:700;margin-bottom:4px">Slide ${idx + 1}</div>
            <div style="width:${w * scale}px;height:${h * scale}px;overflow:hidden;position:relative">
              <div style="width:${w}px;height:${h}px;background:${bg};transform:scale(${scale});transform-origin:top left">${decor}${els}</div>
            </div>
            <div style="margin-top:6px;font-size:10px;color:#555;border-top:1px dashed #ccc;padding-top:4px">${xmlEsc(s.notes || 'Notes: _______________________________________')}</div>
          </div>`;
        }).join('');
        return `<div class="print-slide-page" style="display:grid;grid-template-columns:${perPage === 2 ? '1fr' : '1fr 1fr'};gap:16px;padding:24px">${cards}</div>`;
      }).join('');
    } else {
      pd.innerHTML = deck.slides.map((s, idx) => {
        const bg = WP.renderBackgroundCSS(s, deck);
        const extraBg = WP.renderBackgroundExtraStyle(s, deck);
        const decor = WP.renderThemeDecorSVG(s, deck);
        const els = s.elements.filter(e => e.visible !== false).map(el => WP.renderElementHTML(el, deck, 'prt_' + idx)).join('');
        return `<div class="print-slide-page" style="width:${w}px;height:${h}px;background:${bg};${extraBg};zoom:0.72">${decor}${els}</div>`;
      }).join('');
    }
    setTimeout(() => window.print(), 100);
  };
})(window);
