// WebPoint — Slide Show Player, Morph & 3D Transitions, Animations, Presenter View, Rehearsal & Video Recording
(function (global) {
  'use strict';
  const WP = (global.WP = global.WP || {});

  let ssState = {
    active: false,
    presenter: false,
    rehearse: false,
    visibleIndices: [],
    pos: 0,
    animStep: 0,
    blackout: null, // null | 'black' | 'white'
    tool: 'pointer', // pointer | laser | pen | highlighter
    autoTimer: null,
    rehearseStart: 0,
    timerInterval: null,
    clockStart: 0,
    digitBuffer: '',
    digitTimer: null,
    inkVisible: true,
    hideHud: false
  };

  function getPlayableIndices(deck) {
    const arr = [];
    deck.slides.forEach((s, i) => { if (!s.hidden) arr.push(i); });
    return arr.length ? arr : [0];
  }

  function applyTransitionAnimation(stageEl, prevSlide, curSlide, deck) {
    const tr = curSlide.transition || { type: 'none', duration: 0.6, direction: 'left' };
    const dur = Math.max(100, Math.round((tr.duration || 0.6) * 1000));
    const type = tr.type || 'none';
    if (type === 'none' || type === 'cut') return;

    // Real Morph Transition! Matches elements with identical name across prevSlide -> curSlide
    if (type === 'morph' && prevSlide) {
      curSlide.elements.forEach(curEl => {
        const match = prevSlide.elements.find(pe => pe.name && pe.name === curEl.name);
        const dom = stageEl.querySelector(`.slide-el[data-id="${curEl.id}"]`);
        if (!dom) return;
        if (match) {
          const dx = match.x - curEl.x;
          const dy = match.y - curEl.y;
          const sx = match.w / Math.max(1, curEl.w);
          const sy = match.h / Math.max(1, curEl.h);
          dom.style.transformOrigin = 'top left';
          dom.animate([
            { transform: `translate(${dx}px, ${dy}px) scale(${sx}, ${sy}) rotate(${match.rotation || 0}deg)`, opacity: match.opacity ?? 1 },
            { transform: `translate(0px, 0px) scale(1, 1) rotate(${curEl.rotation || 0}deg)`, opacity: curEl.opacity ?? 1 }
          ], { duration: dur, easing: 'cubic-bezier(0.22, 1, 0.36, 1)' });
        } else {
          dom.animate([{ opacity: 0 }, { opacity: curEl.opacity ?? 1 }], { duration: dur, easing: 'ease-out' });
        }
      });
      return;
    }

    const dir = tr.direction || 'left';
    const fromX = dir === 'left' ? '100%' : dir === 'right' ? '-100%' : '0%';
    const fromY = dir === 'up' ? '100%' : dir === 'down' ? '-100%' : '0%';
    let frames = [{ opacity: 0 }, { opacity: 1 }];

    if (type === 'push' || type === 'cover') {
      frames = [{ transform: `translate(${fromX}, ${fromY})` }, { transform: 'translate(0, 0)' }];
    } else if (type === 'wipe' || type === 'reveal') {
      frames = [{ clipPath: 'inset(0 100% 0 0)', opacity: 0.4 }, { clipPath: 'inset(0 0 0 0)', opacity: 1 }];
    } else if (type === 'split') {
      frames = [{ clipPath: 'inset(0 50% 0 50%)' }, { clipPath: 'inset(0 0 0 0)' }];
    } else if (type === 'blinds' || type === 'curtains') {
      frames = [{ clipPath: 'inset(0 50% 0 50%)', opacity: 0.2 }, { clipPath: 'inset(0 0 0 0)', opacity: 1 }];
    } else if (type === 'zoom') {
      frames = [{ transform: 'scale(0.35)', opacity: 0 }, { transform: 'scale(1)', opacity: 1 }];
    } else if (type === 'cube') {
      frames = [{ transform: 'perspective(1400px) rotateY(75deg) scale(0.85)', opacity: 0.3 }, { transform: 'perspective(1400px) rotateY(0deg) scale(1)', opacity: 1 }];
    } else if (type === 'flip') {
      frames = [{ transform: 'perspective(1400px) rotateX(85deg)', opacity: 0.2 }, { transform: 'perspective(1400px) rotateX(0deg)', opacity: 1 }];
    } else if (type === 'dissolve' || type === 'uncover') {
      frames = [{ opacity: 0, filter: 'blur(8px)' }, { opacity: 1, filter: 'blur(0px)' }];
    }
    stageEl.animate(frames, { duration: dur, easing: 'cubic-bezier(0.25, 0.8, 0.25, 1)' });
  }

  function runElementAnimation(dom, anim) {
    if (!dom) return;
    const dur = Math.max(150, Math.round((anim.duration || 0.6) * 1000));
    const eff = anim.effect || 'fade';
    const baseTf = dom.style.transform && dom.style.transform !== 'none' ? dom.style.transform : '';
    let frames = [{ opacity: 0 }, { opacity: 1 }];
    let fill = 'forwards';

    if (eff === 'appear') frames = [{ opacity: 0 }, { opacity: 1 }];
    else if (eff === 'fade') frames = [{ opacity: 0 }, { opacity: 1 }];
    else if (eff === 'flyIn') frames = [{ transform: `${baseTf} translateY(140px)`, opacity: 0 }, { transform: `${baseTf} translateY(0)`, opacity: 1 }];
    else if (eff === 'floatIn') frames = [{ transform: `${baseTf} translateY(45px)`, opacity: 0 }, { transform: `${baseTf} translateY(0)`, opacity: 1 }];
    else if (eff === 'wipe') frames = [{ clipPath: 'inset(0 100% 0 0)', opacity: 1 }, { clipPath: 'inset(0 0 0 0)', opacity: 1 }];
    else if (eff === 'zoom') frames = [{ transform: `${baseTf} scale(0.2)`, opacity: 0 }, { transform: `${baseTf} scale(1)`, opacity: 1 }];
    else if (eff === 'bounce') frames = [
      { transform: `${baseTf} translateY(-90px)`, opacity: 0 },
      { transform: `${baseTf} translateY(0)`, opacity: 1, offset: 0.55 },
      { transform: `${baseTf} translateY(-24px)`, offset: 0.75 },
      { transform: `${baseTf} translateY(0)`, opacity: 1 }
    ];
    else if (eff === 'swivel') frames = [{ transform: `${baseTf} rotateY(180deg)`, opacity: 0 }, { transform: `${baseTf} rotateY(0deg)`, opacity: 1 }];
    else if (eff === 'pulse') { frames = [{ transform: `${baseTf} scale(1)` }, { transform: `${baseTf} scale(1.12)` }, { transform: `${baseTf} scale(1)` }]; fill = 'none'; }
    else if (eff === 'teeter') { frames = [{ transform: `${baseTf} rotate(0deg)` }, { transform: `${baseTf} rotate(-8deg)` }, { transform: `${baseTf} rotate(8deg)` }, { transform: `${baseTf} rotate(0deg)` }]; fill = 'none'; }
    else if (eff === 'spin') { frames = [{ transform: `${baseTf} rotate(0deg)` }, { transform: `${baseTf} rotate(360deg)` }]; fill = 'none'; }
    else if (eff === 'growShrink') { frames = [{ transform: `${baseTf} scale(1)` }, { transform: `${baseTf} scale(1.25)` }, { transform: `${baseTf} scale(1)` }]; fill = 'none'; }
    else if (eff === 'fadeOut') frames = [{ opacity: 1 }, { opacity: 0 }];
    else if (eff === 'flyOut') frames = [{ transform: `${baseTf} translateY(0)`, opacity: 1 }, { transform: `${baseTf} translateY(140px)`, opacity: 0 }];
    else if (eff === 'zoomOut') frames = [{ transform: `${baseTf} scale(1)`, opacity: 1 }, { transform: `${baseTf} scale(0.15)`, opacity: 0 }];
    else if (eff === 'pathRight') frames = [{ transform: `${baseTf} translateX(0)` }, { transform: `${baseTf} translateX(220px)` }];
    else if (eff === 'pathArc') frames = [
      { transform: `${baseTf} translate(0px, 0px)` },
      { transform: `${baseTf} translate(110px, -80px)` },
      { transform: `${baseTf} translate(220px, 0px)` }
    ];
    else if (eff === 'pathLoop') frames = [
      { transform: `${baseTf} translate(0, 0)` },
      { transform: `${baseTf} translate(80px, -60px)` },
      { transform: `${baseTf} translate(160px, 0)` },
      { transform: `${baseTf} translate(80px, 60px)` },
      { transform: `${baseTf} translate(0, 0)` }
    ];

    dom.style.visibility = 'visible';
    dom.animate(frames, { duration: dur, easing: 'ease-out', fill });
  }

  WP.previewSlideAnimations = function () {
    const slide = WP.getActiveSlide();
    const stage = document.getElementById('slide-stage');
    if (!slide || !stage || !slide.animations?.length) {
      WP.toast('No animations on this slide');
      return;
    }
    let delay = 0;
    slide.animations.forEach(a => {
      const dom = stage.querySelector(`.slide-el[data-id="${a.elementId}"]`);
      setTimeout(() => runElementAnimation(dom, a), delay);
      delay += Math.round((a.duration || 0.6) * 1000) + 150;
    });
  };

  WP.previewSlideTransition = function () {
    const slide = WP.getActiveSlide();
    const prev = WP.state.deck.slides[Math.max(0, WP.state.activeSlideIndex - 1)];
    const stage = document.getElementById('slide-stage');
    if (slide && stage) applyTransitionAnimation(stage, prev, slide, WP.state.deck);
  };

  function renderShowSlide(prevSlideIdx = null) {
    clearTimeout(ssState.autoTimer);
    const deck = WP.state.deck;
    const realIdx = ssState.visibleIndices[ssState.pos];
    const slide = deck.slides[realIdx];
    const w = deck.master.width, h = deck.master.height;

    const stage = ssState.presenter
      ? document.getElementById('pres-current-stage')
      : document.getElementById('slideshow-stage');
    if (!stage || !slide) return;

    const bg = WP.renderBackgroundCSS(slide, deck);
    const extraBg = WP.renderBackgroundExtraStyle(slide, deck);
    const decor = WP.renderThemeDecorSVG(slide, deck);
    const footer = WP.renderMasterFooterHTML(realIdx, deck);
    const els = slide.elements.filter(e => e.visible !== false).map(el => WP.renderElementHTML(el, deck, 'ss')).join('');

    stage.style.width = w + 'px';
    stage.style.height = h + 'px';
    stage.style.background = bg;
    if (extraBg) stage.style.cssText += ';' + extraBg;
    stage.innerHTML = decor + footer + els + `<svg id="ss-ink-layer" viewBox="0 0 ${w} ${h}" style="position:absolute;inset:0;width:100%;height:100%;pointer-events:none;z-index:990"></svg>`;

    // Scale to fit box
    const container = stage.parentElement;
    const scale = Math.min((container.clientWidth - 16) / w, (container.clientHeight - 16) / h);
    stage.style.transform = `scale(${scale})`;

    // Hide entrance-animated elements initially
    ssState.animStep = 0;
    const anims = slide.animations || [];
    anims.forEach(a => {
      if (a.category === 'entrance') {
        const d = stage.querySelector(`.slide-el[data-id="${a.elementId}"]`);
        if (d) { d.style.opacity = '0'; d.style.visibility = 'hidden'; }
      }
    });

    // Hyperlinks inside presentation
    stage.querySelectorAll('.slide-el').forEach(dom => {
      const el = slide.elements.find(e => e.id === dom.dataset.id);
      if (el && el.hyperlink) {
        dom.style.cursor = 'pointer';
        dom.addEventListener('click', (ev) => {
          ev.stopPropagation();
          const hl = el.hyperlink;
          if (hl.type === 'next') WP.showNext();
          else if (hl.type === 'prev') WP.showPrev();
          else if (hl.type === 'first') { ssState.pos = 0; renderShowSlide(realIdx); }
          else if (hl.type === 'last') { ssState.pos = ssState.visibleIndices.length - 1; renderShowSlide(realIdx); }
          else if (hl.type === 'slide') {
            const targetPos = ssState.visibleIndices.indexOf(parseInt(hl.value, 10) - 1);
            if (targetPos >= 0) { ssState.pos = targetPos; renderShowSlide(realIdx); }
          } else if (hl.type === 'url' && hl.value) {
            window.open(hl.value, '_blank', 'noopener');
          }
        });
      }
    });

    const prevSlide = prevSlideIdx !== null ? deck.slides[prevSlideIdx] : null;
    applyTransitionAnimation(stage, prevSlide, slide, deck);

    // Trigger "withPrev" / "afterPrev" initial animations automatically
    while (ssState.animStep < anims.length && anims[ssState.animStep].trigger !== 'onClick') {
      const a = anims[ssState.animStep++];
      runElementAnimation(stage.querySelector(`.slide-el[data-id="${a.elementId}"]`), a);
    }

    // Update HUD & Presenter info
    const ctr = document.getElementById('ss-counter');
    if (ctr) ctr.textContent = `${ssState.pos + 1} / ${ssState.visibleIndices.length}`;

    if (ssState.presenter) {
      const notesBox = document.getElementById('pres-notes');
      if (notesBox) notesBox.textContent = slide.notes || '(No speaker notes for this slide)';
      const nextStage = document.getElementById('pres-next-stage');
      if (nextStage) {
        const nextPos = ssState.pos + 1;
        if (nextPos < ssState.visibleIndices.length) {
          const ns = deck.slides[ssState.visibleIndices[nextPos]];
          const nbg = WP.renderBackgroundCSS(ns, deck);
          const ndec = WP.renderThemeDecorSVG(ns, deck);
          const nels = ns.elements.filter(e => e.visible !== false).map(e => WP.renderElementHTML(e, deck, 'pnext')).join('');
          nextStage.style.width = w + 'px';
          nextStage.style.height = h + 'px';
          nextStage.style.background = nbg;
          nextStage.innerHTML = ndec + nels;
          const nScale = Math.min((nextStage.parentElement.clientWidth - 16) / w, (nextStage.parentElement.clientHeight - 16) / h);
          nextStage.style.transform = `scale(${nScale})`;
        } else {
          nextStage.innerHTML = '<div style="display:flex;align-items:center;justify-content:center;height:100%;color:#aaa;font-size:28px">End of Slide Show</div>';
          nextStage.style.background = '#111';
        }
      }
    }

    // Auto advance timing
    if (deck.showSettings?.useTimings !== false && slide.transition?.advanceAfterSec > 0) {
      ssState.autoTimer = setTimeout(() => WP.showNext(), slide.transition.advanceAfterSec * 1000);
    }
    ssState.rehearseStart = Date.now();
  }

  WP.startSlideShow = function ({ startCurrent = false, presenter = false, rehearse = false } = {}) {
    const deck = WP.state.deck;
    if (!deck || !deck.slides.length) return;
    ssState.visibleIndices = getPlayableIndices(deck);
    ssState.pos = startCurrent ? Math.max(0, ssState.visibleIndices.indexOf(WP.state.activeSlideIndex)) : 0;
    ssState.active = true;
    ssState.presenter = presenter;
    ssState.rehearse = rehearse;
    ssState.blackout = null;
    ssState.tool = 'pointer';
    ssState.clockStart = Date.now();

    if (presenter) {
      document.getElementById('presenter-overlay').classList.remove('hidden');
      clearInterval(ssState.timerInterval);
      ssState.timerInterval = setInterval(() => {
        const sec = Math.floor((Date.now() - ssState.clockStart) / 1000);
        const mm = String(Math.floor(sec / 60)).padStart(2, '0');
        const ss = String(sec % 60).padStart(2, '0');
        const el = document.getElementById('pres-timer');
        if (el) el.textContent = `${mm}:${ss}  •  ${new Date().toLocaleTimeString()}`;
      }, 1000);
    } else {
      const ov = document.getElementById('slideshow-overlay');
      ov.classList.remove('hidden');
      if (!rehearse && ov.requestFullscreen) {
        ov.requestFullscreen().catch(() => {});
      }
    }
    renderShowSlide(null);
    if (rehearse) WP.toast('Rehearse Timings started — advance slides to record timings');
  };

  WP.endSlideShow = function () {
    if (!ssState.active) return;
    clearTimeout(ssState.autoTimer);
    clearInterval(ssState.timerInterval);
    ssState.active = false;
    document.getElementById('slideshow-overlay')?.classList.add('hidden');
    document.getElementById('presenter-overlay')?.classList.add('hidden');
    document.getElementById('ss-laser-dot')?.classList.add('hidden');
    if (document.fullscreenElement) document.exitFullscreen().catch(() => {});
    if (ssState.rehearse) {
      WP.pushHistory('Rehearse Timings');
      WP.renderAll();
      WP.toast('Saved rehearsed slide timings!');
    }
    ssState.rehearse = false;
  };

  WP.showNext = function () {
    if (!ssState.active) return;
    const deck = WP.state.deck;
    const realIdx = ssState.visibleIndices[ssState.pos];
    const slide = deck.slides[realIdx];
    const anims = slide.animations || [];

    if (ssState.animStep < anims.length) {
      const stage = ssState.presenter ? document.getElementById('pres-current-stage') : document.getElementById('slideshow-stage');
      const a = anims[ssState.animStep++];
      runElementAnimation(stage.querySelector(`.slide-el[data-id="${a.elementId}"]`), a);
      while (ssState.animStep < anims.length && anims[ssState.animStep].trigger !== 'onClick') {
        const nextA = anims[ssState.animStep++];
        runElementAnimation(stage.querySelector(`.slide-el[data-id="${nextA.elementId}"]`), nextA);
      }
      return;
    }

    if (ssState.rehearse) {
      const elapsed = Math.max(1, Math.round((Date.now() - ssState.rehearseStart) / 100) / 10);
      slide.transition.advanceAfterSec = elapsed;
    }

    if (ssState.pos < ssState.visibleIndices.length - 1) {
      ssState.pos++;
      renderShowSlide(realIdx);
    } else if (deck.showSettings?.loop) {
      ssState.pos = 0;
      renderShowSlide(realIdx);
    } else {
      WP.endSlideShow();
    }
  };

  WP.showPrev = function () {
    if (!ssState.active) return;
    if (ssState.pos > 0) {
      const prevReal = ssState.visibleIndices[ssState.pos];
      ssState.pos--;
      renderShowSlide(prevReal);
    }
  };

  WP.toggleBlackout = function (mode) {
    const bo = document.getElementById('slideshow-blackout');
    if (!bo) return;
    ssState.blackout = ssState.blackout === mode ? null : mode;
    if (!ssState.blackout) {
      bo.classList.add('hidden');
    } else {
      bo.classList.remove('hidden');
      bo.style.background = ssState.blackout === 'white' ? '#FFFFFF' : '#000000';
    }
  };

  WP.setShowTool = function (tool) {
    ssState.tool = tool;
    const dot = document.getElementById('ss-laser-dot');
    if (dot && tool !== 'laser') dot.classList.add('hidden');
    document.querySelectorAll('[data-ss-tool]').forEach(b => b.classList.toggle('active', b.dataset.ssTool === tool));
  };

  // --- Record Presentation Video (.webm) Offline ---
  WP.recordPresentationVideo = async function () {
    const deck = WP.state.deck;
    if (!deck || typeof MediaRecorder === 'undefined') {
      WP.toast('MediaRecorder not supported in this browser');
      return;
    }
    const w = deck.master.width, h = deck.master.height;
    const canvas = document.createElement('canvas');
    canvas.width = w; canvas.height = h;
    const ctx = canvas.getContext('2d');
    const stream = canvas.captureStream(30);
    const chunks = [];
    const rec = new MediaRecorder(stream, { mimeType: MediaRecorder.isTypeSupported('video/webm;codecs=vp9') ? 'video/webm;codecs=vp9' : 'video/webm' });
    rec.ondataavailable = e => { if (e.data.size) chunks.push(e.data); };
    rec.onstop = () => {
      const blob = new Blob(chunks, { type: 'video/webm' });
      WP.downloadBlob(blob, (deck.title || 'presentation') + '.webm');
      WP.toast('Exported presentation video (.webm)!');
    };
    rec.start();
    WP.toast('Recording slides to WebM video...');

    for (let i = 0; i < deck.slides.length; i++) {
      const s = deck.slides[i];
      if (s.hidden) continue;
      const bg = WP.renderBackgroundCSS(s, deck);
      const decor = WP.renderThemeDecorSVG(s, deck);
      const els = s.elements.filter(e => e.visible !== false).map(el => WP.renderElementHTML(el, deck, 'vid_' + i)).join('');
      const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}"><foreignObject width="100%" height="100%"><div xmlns="http://www.w3.org/1999/xhtml" style="position:relative;width:${w}px;height:${h}px;background:${bg};font-family:'Segoe UI',Arial,sans-serif;overflow:hidden">${decor}${els}</div></foreignObject></svg>`;
      const img = new Image();
      img.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg);
      await new Promise(r => { img.onload = r; img.onerror = r; });
      const holdMs = Math.max(1500, Math.round((s.transition?.advanceAfterSec || 2) * 1000));
      const frames = Math.round(holdMs / 100);
      for (let f = 0; f < frames; f++) {
        ctx.clearRect(0, 0, w, h);
        ctx.drawImage(img, 0, 0);
        await new Promise(r => setTimeout(r, 100));
      }
    }
    rec.stop();
  };

  WP.initSlideShowEvents = function () {
    const ov = document.getElementById('slideshow-overlay');
    const stage = document.getElementById('slideshow-stage');
    const dot = document.getElementById('ss-laser-dot');
    if (!ov || !stage) return;

    ov.addEventListener('mousemove', (e) => {
      if (!ssState.active || ssState.tool !== 'laser' || !dot) return;
      dot.classList.remove('hidden');
      dot.style.left = e.clientX + 'px';
      dot.style.top = e.clientY + 'px';
    });

    // Mouse Wheel Up/Down in Slide Show -> Prev / Next Slide
    ov.addEventListener('wheel', (e) => {
      if (!ssState.active) return;
      e.preventDefault();
      if (e.deltaY > 0) WP.showNext();
      else if (e.deltaY < 0) WP.showPrev();
    }, { passive: false });

    // Right-Click Context Menu in Slide Show
    ov.addEventListener('contextmenu', (e) => {
      if (!ssState.active) return;
      e.preventDefault();
      const pop = WP.openPopover({ getBoundingClientRect: () => ({ left: e.clientX, right: e.clientX, top: e.clientY, bottom: e.clientY }) }, `
        <button class="menu-item" data-ssctx="next">Next Slide <span class="menu-shortcut">N / Space</span></button>
        <button class="menu-item" data-ssctx="prev">Previous Slide <span class="menu-shortcut">P / Backspace</span></button>
        <button class="menu-item" data-ssctx="grid">See All Slides <span class="menu-shortcut">G</span></button>
        <div class="menu-sep"></div>
        <button class="menu-item" data-ssctx="pointer">Arrow Pointer <span class="menu-shortcut">Ctrl+A</span></button>
        <button class="menu-item" data-ssctx="laser">Laser Pointer <span class="menu-shortcut">Ctrl+L</span></button>
        <button class="menu-item" data-ssctx="pen">Pen <span class="menu-shortcut">Ctrl+P</span></button>
        <button class="menu-item" data-ssctx="highlighter">Highlighter <span class="menu-shortcut">Ctrl+I</span></button>
        <button class="menu-item" data-ssctx="erase">Erase All Ink on Slide <span class="menu-shortcut">E</span></button>
        <div class="menu-sep"></div>
        <button class="menu-item" data-ssctx="black">Black Screen <span class="menu-shortcut">B / .</span></button>
        <button class="menu-item" data-ssctx="white">White Screen <span class="menu-shortcut">W / ,</span></button>
        <div class="menu-sep"></div>
        <button class="menu-item danger" data-ssctx="end">End Show <span class="menu-shortcut">Esc</span></button>`);
      pop.style.zIndex = '5500';
      pop.addEventListener('click', ev => {
        const b = ev.target.closest('[data-ssctx]');
        if (!b) return;
        WP.closePopovers();
        const c = b.dataset.ssctx;
        if (c === 'next') WP.showNext();
        else if (c === 'prev') WP.showPrev();
        else if (c === 'grid') openSlideShowGrid();
        else if (c === 'pointer' || c === 'laser' || c === 'pen' || c === 'highlighter') WP.setShowTool(c);
        else if (c === 'erase') { const il = document.getElementById('ss-ink-layer'); if (il) il.innerHTML = ''; }
        else if (c === 'black') WP.toggleBlackout('black');
        else if (c === 'white') WP.toggleBlackout('white');
        else if (c === 'end') WP.endSlideShow();
      });
    });

    stage.addEventListener('mousedown', (e) => {
      if (!ssState.active || e.button !== 0) return;
      if (ssState.tool === 'pen' || ssState.tool === 'highlighter') {
        e.stopPropagation();
        const isHL = ssState.tool === 'highlighter';
        const inkSvg = document.getElementById('ss-ink-layer');
        const r = stage.getBoundingClientRect();
        const scale = r.width / WP.state.deck.master.width;
        const pts = [{ x: (e.clientX - r.left) / scale, y: (e.clientY - r.top) / scale }];
        const path = document.createElementNS('http://www.w3.org/2000/svg', 'path');
        path.setAttribute('fill', 'none');
        path.setAttribute('stroke', isHL ? '#FFE600' : '#FF2D55');
        path.setAttribute('stroke-width', isHL ? '18' : '5');
        path.setAttribute('stroke-opacity', isHL ? '0.42' : '1');
        path.setAttribute('stroke-linecap', 'round');
        path.setAttribute('stroke-linejoin', 'round');
        inkSvg.appendChild(path);
        const onMove = (ev) => {
          pts.push({ x: (ev.clientX - r.left) / scale, y: (ev.clientY - r.top) / scale });
          path.setAttribute('d', 'M ' + pts.map(p => `${p.x.toFixed(1)} ${p.y.toFixed(1)}`).join(' L '));
        };
        const onUp = () => {
          window.removeEventListener('mousemove', onMove);
          window.removeEventListener('mouseup', onUp);
        };
        window.addEventListener('mousemove', onMove);
        window.addEventListener('mouseup', onUp);
        return;
      }
      if (ssState.tool === 'pointer') WP.showNext();
    });

    function openSlideShowGrid() {
      const deck = WP.state.deck;
      const w = deck.master.width, h = deck.master.height;
      const sc = 180 / w;
      const gridHtml = `<div style="display:grid;grid-template-columns:repeat(auto-fill,minmax(190px,1fr));gap:12px">` +
        ssState.visibleIndices.map((realIdx, pos) => {
          const s = deck.slides[realIdx];
          const bg = WP.renderBackgroundCSS(s, deck);
          const dec = WP.renderThemeDecorSVG(s, deck);
          const els = s.elements.filter(e => e.visible !== false).map(el => WP.renderElementHTML(el, deck, 'sg_' + pos)).join('');
          return `<div class="sorter-card ${pos === ssState.pos ? 'active' : ''}" data-jump-pos="${pos}">
            <div class="sorter-card-preview" style="aspect-ratio:${w}/${h}">
              <div style="width:${w}px;height:${h}px;background:${bg};transform:scale(${sc});transform-origin:top left;pointer-events:none">${dec}${els}</div>
            </div>
            <div style="font-size:11px;font-weight:600">Slide ${realIdx + 1}</div>
          </div>`;
        }).join('') + `</div>`;
      WP.openModal('See All Slides (Click to Jump)', gridHtml);
      const mb = document.getElementById('modal-body');
      mb.onclick = (ev) => {
        const card = ev.target.closest('[data-jump-pos]');
        if (card) {
          const prevReal = ssState.visibleIndices[ssState.pos];
          ssState.pos = parseInt(card.dataset.jumpPos, 10);
          WP.closeModal();
          renderShowSlide(prevReal);
        }
      };
    }

    window.addEventListener('resize', () => {
      if (ssState.active) renderShowSlide(null);
    });

    window.addEventListener('keydown', (e) => {
      if (!ssState.active) return;
      const k = e.key.toLowerCase();
      const mod = e.ctrlKey || e.metaKey;

      // Numeric slide jump: <digits> + Enter
      if (/^[0-9]$/.test(e.key) && !mod && !e.altKey) {
        ssState.digitBuffer += e.key;
        clearTimeout(ssState.digitTimer);
        WP.toast('Go to slide: ' + ssState.digitBuffer + ' (press Enter)');
        ssState.digitTimer = setTimeout(() => { ssState.digitBuffer = ''; }, 2500);
        return;
      }
      if (e.key === 'Enter' && ssState.digitBuffer) {
        e.preventDefault();
        const targetNum = parseInt(ssState.digitBuffer, 10);
        ssState.digitBuffer = '';
        const targetPos = ssState.visibleIndices.indexOf(targetNum - 1);
        if (targetPos >= 0) {
          const prevReal = ssState.visibleIndices[ssState.pos];
          ssState.pos = targetPos;
          renderShowSlide(prevReal);
        }
        return;
      }

      if (mod && k === 'p') { e.preventDefault(); WP.setShowTool('pen'); return; }
      if (mod && k === 'i') { e.preventDefault(); WP.setShowTool('highlighter'); return; }
      if (mod && k === 'a') { e.preventDefault(); WP.setShowTool('pointer'); return; }
      if (mod && k === 'l') { e.preventDefault(); WP.setShowTool(ssState.tool === 'laser' ? 'pointer' : 'laser'); return; }
      if (mod && k === 'm') {
        e.preventDefault();
        ssState.inkVisible = !ssState.inkVisible;
        const il = document.getElementById('ss-ink-layer');
        if (il) il.style.display = ssState.inkVisible ? 'block' : 'none';
        return;
      }
      if (mod && k === 'h') {
        e.preventDefault();
        document.getElementById('slideshow-controls')?.classList.add('hidden');
        ov.style.cursor = 'none';
        return;
      }
      if (mod && k === 'u') {
        e.preventDefault();
        document.getElementById('slideshow-controls')?.classList.remove('hidden');
        ov.style.cursor = 'default';
        return;
      }
      if ((mod && k === 's') || (!mod && k === 'g')) {
        e.preventDefault(); openSlideShowGrid(); return;
      }
      if (e.key === 'F1') { e.preventDefault(); WP.openShortcutsModal(); return; }

      if (['ArrowRight', 'ArrowDown', ' ', 'PageDown', 'Enter'].includes(e.key) || (!mod && k === 'n')) {
        e.preventDefault(); WP.showNext();
      } else if (['ArrowLeft', 'ArrowUp', 'PageUp', 'Backspace'].includes(e.key) || (!mod && k === 'p')) {
        e.preventDefault(); WP.showPrev();
      } else if (e.key === 'Home') {
        e.preventDefault(); const prev = ssState.visibleIndices[ssState.pos]; ssState.pos = 0; renderShowSlide(prev);
      } else if (e.key === 'End') {
        e.preventDefault(); const prev = ssState.visibleIndices[ssState.pos]; ssState.pos = ssState.visibleIndices.length - 1; renderShowSlide(prev);
      } else if (e.key === 'Escape' || e.key === '-') {
        WP.endSlideShow();
      } else if (k === 'b' || e.key === '.') {
        WP.toggleBlackout('black');
      } else if (k === 'w' || e.key === ',') {
        WP.toggleBlackout('white');
      } else if (!mod && k === 'l') {
        WP.setShowTool(ssState.tool === 'laser' ? 'pointer' : 'laser');
      } else if (!mod && k === 'e') {
        const il = document.getElementById('ss-ink-layer');
        if (il) il.innerHTML = '';
      }
    });
  };
})(window);
