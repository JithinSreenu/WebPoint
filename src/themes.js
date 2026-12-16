// WebPoint — Themes, Color Variants, Background Renderers & Built-in Templates
(function (global) {
  'use strict';
  const WP = (global.WP = global.WP || {});

  WP.THEMES = [
    {
      id: 'office',
      name: 'Office Classic',
      bg: '#FFFFFF',
      bgEnd: '#F3F6FA',
      titleColor: '#1F3864',
      bodyColor: '#333333',
      mutedColor: '#595959',
      surfaceColor: '#F2F5F9',
      accent: '#C43E1C',
      palette: ['#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47'],
      titleFont: 'Calibri, "Segoe UI", Arial, sans-serif',
      bodyFont: 'Calibri, "Segoe UI", Arial, sans-serif',
      decor: 'bar-bottom',
      variants: [
        { name: 'Classic Coral', accent: '#C43E1C', titleColor: '#1F3864', bg: '#FFFFFF', palette: ['#4472C4', '#ED7D31', '#FFC000', '#70AD47', '#5B9BD5', '#A5A5A5'] },
        { name: 'Azure Blue', accent: '#0078D4', titleColor: '#0F2C59', bg: '#FFFFFF', palette: ['#0078D4', '#00B294', '#FFB900', '#E81123', '#8764B8', '#4A5459'] },
        { name: 'Forest Green', accent: '#107C10', titleColor: '#1B4332', bg: '#FAFCFA', palette: ['#107C10', '#40916C', '#95D5B2', '#D8F3DC', '#2D6A4F', '#52B788'] },
        { name: 'Royal Plum', accent: '#8764B8', titleColor: '#3B1F5E', bg: '#FCFAFF', palette: ['#8764B8', '#C239B3', '#0078D4', '#FFB900', '#00B7C3', '#7A7574'] }
      ]
    },
    {
      id: 'facet',
      name: 'Facet Geometric',
      bg: '#F7FAF7',
      bgEnd: '#E8F3E8',
      titleColor: '#1B4332',
      bodyColor: '#2B3A32',
      mutedColor: '#52796F',
      surfaceColor: '#E8F1EB',
      accent: '#2D6A4F',
      palette: ['#2D6A4F', '#40916C', '#52B788', '#74C69D', '#D8A47F', '#1B4332'],
      titleFont: '"Trebuchet MS", "Segoe UI", sans-serif',
      bodyFont: '"Segoe UI", Arial, sans-serif',
      decor: 'facet-corner',
      variants: [
        { name: 'Emerald', accent: '#2D6A4F', titleColor: '#1B4332', bg: '#F7FAF7' },
        { name: 'Teal Breeze', accent: '#008272', titleColor: '#004E45', bg: '#F4FBFB' },
        { name: 'Terracotta', accent: '#C8553D', titleColor: '#582F0E', bg: '#FFF9F6' },
        { name: 'Slate Teal', accent: '#3D5A80', titleColor: '#293241', bg: '#F5F7FA' }
      ]
    },
    {
      id: 'ion',
      name: 'Ion Boardroom',
      bg: '#1E1B2E',
      bgEnd: '#2B2440',
      titleColor: '#FFFFFF',
      bodyColor: '#E2E0EC',
      mutedColor: '#A9A3C2',
      surfaceColor: '#2D2844',
      accent: '#F72585',
      palette: ['#F72585', '#7209B7', '#4CC9F0', '#4361EE', '#B5179E', '#F9C74F'],
      titleFont: '"Segoe UI", Arial, sans-serif',
      bodyFont: '"Segoe UI", Arial, sans-serif',
      decor: 'ion-edge',
      variants: [
        { name: 'Magenta Dark', accent: '#F72585', titleColor: '#FFFFFF', bg: '#1E1B2E' },
        { name: 'Cyan Neon', accent: '#00E5FF', titleColor: '#FFFFFF', bg: '#0D1B2A' },
        { name: 'Amber Glow', accent: '#FFB703', titleColor: '#FFFFFF', bg: '#1B1A17' },
        { name: 'Light Boardroom', accent: '#B5179E', titleColor: '#240046', bodyColor: '#2B2D42', mutedColor: '#6C757D', bg: '#F8F9FA' }
      ]
    },
    {
      id: 'berlin',
      name: 'Berlin Editorial',
      bg: '#FFFDF8',
      bgEnd: '#F7F1E3',
      titleColor: '#C43E1C',
      bodyColor: '#2D2A26',
      mutedColor: '#6D675E',
      surfaceColor: '#F3ECE0',
      accent: '#C43E1C',
      palette: ['#C43E1C', '#E07A5F', '#3D405B', '#81B29A', '#F2CC8F', '#5E503F'],
      titleFont: 'Georgia, "Times New Roman", serif',
      bodyFont: '"Segoe UI", Arial, sans-serif',
      decor: 'top-rule',
      variants: [
        { name: 'Classic Orange', accent: '#C43E1C', titleColor: '#C43E1C', bg: '#FFFDF8' },
        { name: 'Crimson', accent: '#9B2226', titleColor: '#9B2226', bg: '#FFFDFC' },
        { name: 'Olive & Ink', accent: '#606C38', titleColor: '#283618', bg: '#FEFAE0' },
        { name: 'Navy Ink', accent: '#1D3557', titleColor: '#1D3557', bg: '#F9FAFB' }
      ]
    },
    {
      id: 'integral',
      name: 'Integral Corporate',
      bg: '#F4F7FA',
      bgEnd: '#E4EBF5',
      titleColor: '#0A2540',
      bodyColor: '#2C3E50',
      mutedColor: '#5C6F84',
      surfaceColor: '#E9EEF5',
      accent: '#0066CC',
      palette: ['#0066CC', '#00A8E8', '#00C49A', '#FF7A59', '#5A67D8', '#F6AD55'],
      titleFont: '"Segoe UI", Arial, sans-serif',
      bodyFont: '"Segoe UI", Arial, sans-serif',
      decor: 'diagonal-ribbon',
      variants: [
        { name: 'Executive Blue', accent: '#0066CC', titleColor: '#0A2540', bg: '#F4F7FA' },
        { name: 'Indigo', accent: '#4C51BF', titleColor: '#1A202C', bg: '#F7FAFC' },
        { name: 'Teal Tech', accent: '#0D9488', titleColor: '#134E4A', bg: '#F0FDFA' },
        { name: 'Burgundy', accent: '#9F1239', titleColor: '#4C0519', bg: '#FFF1F2' }
      ]
    },
    {
      id: 'vapor',
      name: 'Midnight Obsidian',
      bg: '#0F172A',
      bgEnd: '#1E293B',
      titleColor: '#F8FAFC',
      bodyColor: '#CBD5E1',
      mutedColor: '#94A3B8',
      surfaceColor: '#1E293B',
      accent: '#38BDF8',
      palette: ['#38BDF8', '#818CF8', '#34D399', '#F472B6', '#FBBF24', '#FB7185'],
      titleFont: '"Segoe UI", Arial, sans-serif',
      bodyFont: '"Segoe UI", Arial, sans-serif',
      decor: 'glow-orb',
      variants: [
        { name: 'Sky Cyber', accent: '#38BDF8', titleColor: '#F8FAFC', bg: '#0F172A' },
        { name: 'Emerald Dark', accent: '#10B981', titleColor: '#ECFDF5', bg: '#061A14' },
        { name: 'Gold Luxe', accent: '#F59E0B', titleColor: '#FFFBEB', bg: '#141210' },
        { name: 'Violet Mesh', accent: '#A78BFA', titleColor: '#F5F3FF', bg: '#151026' }
      ]
    },
    {
      id: 'blueprint',
      name: 'Engineering Blueprint',
      bg: '#0A2E5C',
      bgEnd: '#061F40',
      titleColor: '#FFFFFF',
      bodyColor: '#DCEBFA',
      mutedColor: '#93C5FD',
      surfaceColor: '#103B73',
      accent: '#60A5FA',
      palette: ['#60A5FA', '#93C5FD', '#FBBF24', '#34D399', '#F87171', '#A78BFA'],
      titleFont: 'Consolas, "Courier New", monospace',
      bodyFont: '"Segoe UI", Arial, sans-serif',
      decor: 'blueprint-grid',
      variants: [
        { name: 'Classic Blueprint', accent: '#60A5FA', titleColor: '#FFFFFF', bg: '#0A2E5C' },
        { name: 'CAD Dark', accent: '#22D3EE', titleColor: '#ECFEFF', bg: '#0F172A' },
        { name: 'White Paper', accent: '#1D4ED8', titleColor: '#1E3A8A', bodyColor: '#1E293B', mutedColor: '#64748B', bg: '#F8FAFC' },
        { name: 'Amber Terminal', accent: '#F59E0B', titleColor: '#FEF3C7', bg: '#1C1917' }
      ]
    },
    {
      id: 'minimal',
      name: 'Swiss Minimal',
      bg: '#FFFFFF',
      bgEnd: '#FFFFFF',
      titleColor: '#111111',
      bodyColor: '#222222',
      mutedColor: '#666666',
      surfaceColor: '#F4F4F5',
      accent: '#E11D48',
      palette: ['#111111', '#E11D48', '#2563EB', '#16A34A', '#D97706', '#71717A'],
      titleFont: 'Helvetica, Arial, sans-serif',
      bodyFont: 'Helvetica, Arial, sans-serif',
      decor: 'swiss-bar',
      variants: [
        { name: 'Swiss Red', accent: '#E11D48', titleColor: '#111111', bg: '#FFFFFF' },
        { name: 'Cobalt', accent: '#2563EB', titleColor: '#111111', bg: '#FFFFFF' },
        { name: 'Monochrome', accent: '#18181B', titleColor: '#09090B', bg: '#FAFAFA' },
        { name: 'Inverted Black', accent: '#F43F5E', titleColor: '#FAFAFA', bodyColor: '#E4E4E7', mutedColor: '#A1A1AA', bg: '#09090B' }
      ]
    }
  ];

  WP.getThemeById = function (id, variantIdx = 0) {
    const base = WP.THEMES.find(t => t.id === id) || WP.THEMES[0];
    const v = (base.variants && base.variants[variantIdx]) || {};
    return Object.assign({}, base, v);
  };

  WP.renderBackgroundCSS = function (slide, deck) {
    const theme = WP.getThemeById(deck.master.themeId, deck.master.variantIdx);
    const bg = (deck.master.backgroundOverride && slide.background.type === 'theme')
      ? deck.master.backgroundOverride
      : slide.background;

    if (!bg || bg.type === 'theme') {
      if (theme.bgEnd && theme.bgEnd !== theme.bg) {
        return `linear-gradient(135deg, ${theme.bg} 0%, ${theme.bgEnd} 100%)`;
      }
      return theme.bg;
    }
    if (bg.type === 'solid') return bg.color || '#FFFFFF';
    if (bg.type === 'gradient') {
      const ang = bg.gradAngle ?? 135;
      return `linear-gradient(${ang}deg, ${bg.gradStart || '#ffffff'} 0%, ${bg.gradEnd || '#dbeafe'} 100%)`;
    }
    if (bg.type === 'image' && bg.image) {
      return `url("${bg.image}") center/cover no-repeat`;
    }
    if (bg.type === 'pattern') {
      const c = bg.color || '#FFFFFF';
      const p = bg.gradEnd || 'rgba(0,0,0,0.12)';
      if (bg.pattern === 'grid') {
        return `linear-gradient(${p} 1px, transparent 1px), linear-gradient(90deg, ${p} 1px, transparent 1px), ${c}`;
      }
      if (bg.pattern === 'stripes') {
        return `repeating-linear-gradient(45deg, ${p}, ${p} 8px, ${c} 8px, ${c} 18px)`;
      }
      return `radial-gradient(${p} 1.5px, ${c} 1.5px)`;
    }
    return theme.bg;
  };

  WP.renderBackgroundExtraStyle = function (slide, deck) {
    const bg = slide.background;
    if (bg && bg.type === 'pattern') {
      if (bg.pattern === 'grid') return 'background-size: 28px 28px;';
      if (bg.pattern === 'dots') return 'background-size: 18px 18px;';
    }
    return '';
  };

  WP.renderThemeDecorSVG = function (slide, deck) {
    if (slide.background && slide.background.type !== 'theme') return '';
    const theme = WP.getThemeById(deck.master.themeId, deck.master.variantIdx);
    const w = deck.master.width;
    const h = deck.master.height;
    const ac = theme.accent;
    switch (theme.decor) {
      case 'bar-bottom':
        return `<svg viewBox="0 0 ${w} ${h}" style="position:absolute;inset:0;width:100%;height:100%;pointer-events:none">
          <rect x="0" y="${h - 10}" width="${w}" height="10" fill="${ac}" opacity="0.88"/>
        </svg>`;
      case 'facet-corner':
        return `<svg viewBox="0 0 ${w} ${h}" style="position:absolute;inset:0;width:100%;height:100%;pointer-events:none">
          <polygon points="${w},0 ${w - 220},0 ${w},210" fill="${ac}" opacity="0.18"/>
          <polygon points="${w},0 ${w - 130},0 ${w},120" fill="${ac}" opacity="0.32"/>
          <polygon points="0,${h} 180,${h} 0,${h - 140}" fill="${ac}" opacity="0.14"/>
        </svg>`;
      case 'ion-edge':
        return `<svg viewBox="0 0 ${w} ${h}" style="position:absolute;inset:0;width:100%;height:100%;pointer-events:none">
          <rect x="0" y="0" width="14" height="${h}" fill="${ac}"/>
          <circle cx="${w - 80}" cy="${h - 60}" r="180" fill="${ac}" opacity="0.08"/>
        </svg>`;
      case 'top-rule':
        return `<svg viewBox="0 0 ${w} ${h}" style="position:absolute;inset:0;width:100%;height:100%;pointer-events:none">
          <rect x="${Math.round(w * 0.06)}" y="22" width="${Math.round(w * 0.88)}" height="3" fill="${ac}"/>
        </svg>`;
      case 'diagonal-ribbon':
        return `<svg viewBox="0 0 ${w} ${h}" style="position:absolute;inset:0;width:100%;height:100%;pointer-events:none">
          <polygon points="0,0 260,0 0,160" fill="${ac}" opacity="0.13"/>
          <polygon points="${w},${h} ${w - 300},${h} ${w},${h - 170}" fill="${ac}" opacity="0.15"/>
        </svg>`;
      case 'glow-orb':
        return `<svg viewBox="0 0 ${w} ${h}" style="position:absolute;inset:0;width:100%;height:100%;pointer-events:none">
          <circle cx="${w * 0.88}" cy="${h * 0.16}" r="220" fill="${ac}" opacity="0.12"/>
          <circle cx="${w * 0.12}" cy="${h * 0.88}" r="160" fill="${ac}" opacity="0.09"/>
        </svg>`;
      case 'blueprint-grid':
        return `<svg viewBox="0 0 ${w} ${h}" style="position:absolute;inset:0;width:100%;height:100%;pointer-events:none;opacity:0.16">
          <defs><pattern id="bp_${slide.id}" width="32" height="32" patternUnits="userSpaceOnUse">
            <path d="M 32 0 L 0 0 0 32" fill="none" stroke="${ac}" stroke-width="1"/>
          </pattern></defs>
          <rect width="${w}" height="${h}" fill="url(#bp_${slide.id})"/>
          <rect x="18" y="18" width="${w - 36}" height="${h - 36}" fill="none" stroke="${ac}" stroke-width="2"/>
        </svg>`;
      case 'swiss-bar':
        return `<svg viewBox="0 0 ${w} ${h}" style="position:absolute;inset:0;width:100%;height:100%;pointer-events:none">
          <rect x="${Math.round(w * 0.06)}" y="${h - 28}" width="64" height="6" fill="${ac}"/>
        </svg>`;
      default:
        return '';
    }
  };

  WP.TEMPLATES = [
    {
      id: 'blank-deck',
      name: 'Blank Presentation',
      themeId: 'office',
      build() {
        return WP.createEmptyDeck('Presentation1');
      }
    },
    {
      id: 'pitch-deck',
      name: 'Startup Pitch Deck',
      themeId: 'ion',
      build() {
        const d = WP.createEmptyDeck('Startup Pitch Deck');
        d.master.themeId = 'ion';
        d.master.variantIdx = 0;
        const t = WP.getThemeById('ion', 0);
        d.master.titleFont = t.titleFont;
        d.master.bodyFont = t.bodyFont;

        const s1 = WP.createSlide('title', d);
        s1.elements[0].html = '<p><b>NextGen AI Platform</b></p>';
        s1.elements[1].html = '<p>Series A Investor Presentation • 2026</p>';

        const s2 = WP.createSlide('twoContent', d);
        s2.elements[0].html = '<p><b>The Problem &amp; Our Solution</b></p>';
        s2.elements[1].html = '<ul><li><b>Legacy Friction:</b> Manual workflows cost 14 hrs/week</li><li><b>Fragmented Data:</b> 6+ disconnected tools</li><li><b>High Error Rate:</b> Slow time-to-insight</li></ul>';
        s2.elements[2] = WP.defaultElement({
          type: 'smartart', name: 'Solution Flow', x: 660, y: 170, w: 540, h: 420,
          diagramType: 'process',
          items: [
            { title: 'Ingest', desc: 'Connect data in 1 click', color: t.palette[0] },
            { title: 'Analyze', desc: 'Real-time AI engine', color: t.palette[2] },
            { title: 'Deliver', desc: '10x faster decisions', color: t.palette[3] }
          ]
        });

        const s3 = WP.createSlide('titleOnly', d);
        s3.elements[0].html = '<p><b>Traction &amp; Revenue Growth</b></p>';
        s3.elements.push(WP.defaultElement({
          type: 'chart', name: 'ARR Chart', x: 90, y: 170, w: 1100, h: 460,
          chartType: 'column', title: 'Annual Recurring Revenue ($M)', showLegend: true, showValues: true,
          categories: ['Q1', 'Q2', 'Q3', 'Q4', 'Q1+1'],
          series: [
            { name: 'ARR ($M)', color: t.palette[2], values: [1.4, 2.6, 4.3, 7.1, 11.2] },
            { name: 'Target ($M)', color: t.palette[0], values: [1.2, 2.2, 3.8, 6.0, 9.5] }
          ]
        }));
        s3.transition = { type: 'fade', direction: 'left', duration: 0.6, advanceOnClick: true, advanceAfterSec: 0 };

        d.slides = [s1, s2, s3];
        return d;
      }
    },
    {
      id: 'exec-report',
      name: 'Executive Quarterly Review',
      themeId: 'integral',
      build() {
        const d = WP.createEmptyDeck('Q4 Executive Review');
        d.master.themeId = 'integral';
        const t = WP.getThemeById('integral', 0);
        const s1 = WP.createSlide('title', d);
        s1.elements[0].html = '<p><b>Q4 Business Performance</b></p>';
        s1.elements[1].html = '<p>Global Operations, KPIs &amp; Strategic Roadmap</p>';

        const s2 = WP.createSlide('titleOnly', d);
        s2.elements[0].html = '<p><b>Regional Performance Table</b></p>';
        s2.elements.push(WP.defaultElement({
          type: 'table', name: 'KPI Table', x: 80, y: 180, w: 1120, h: 380,
          headerRow: true, bandedRows: true, accentColor: t.accent, fontSize: 18,
          cells: [
            [{ html: 'Region' }, { html: 'Revenue' }, { html: 'YoY Growth' }, { html: 'CSAT' }],
            [{ html: 'North America' }, { html: '$18.4M' }, { html: '+24%' }, { html: '96%' }],
            [{ html: 'Europe' }, { html: '$12.1M' }, { html: '+19%' }, { html: '94%' }],
            [{ html: 'Asia Pacific' }, { html: '$9.8M' }, { html: '+37%' }, { html: '95%' }]
          ]
        }));
        d.slides = [s1, s2];
        return d;
      }
    },
    {
      id: 'tech-blueprint',
      name: 'System Architecture',
      themeId: 'blueprint',
      build() {
        const d = WP.createEmptyDeck('System Architecture');
        d.master.themeId = 'blueprint';
        const t = WP.getThemeById('blueprint', 0);
        const s1 = WP.createSlide('title', d);
        s1.elements[0].html = '<p><b>Platform Architecture v3.0</b></p>';
        s1.elements[1].html = '<p>Distributed Microservices &amp; Edge Inference</p>';

        const s2 = WP.createSlide('titleOnly', d);
        s2.elements[0].html = '<p><b>Component Topology</b></p>';
        s2.elements.push(
          WP.defaultElement({ type: 'shape', shapeType: 'roundRect', name: 'Client Edge', x: 100, y: 260, w: 230, h: 110, fillType: 'solid', fillColor: '#1E3A8A', strokeColor: t.accent, strokeWidth: 2, color: '#fff', align: 'center', valign: 'middle', html: '<p><b>Web / Mobile Edge</b></p>' }),
          WP.defaultElement({ type: 'shape', shapeType: 'rightArrow', name: 'Arrow 1', x: 350, y: 295, w: 90, h: 40, fillType: 'solid', fillColor: t.accent, html: '' }),
          WP.defaultElement({ type: 'shape', shapeType: 'hexagon', name: 'API Gateway', x: 460, y: 250, w: 220, h: 130, fillType: 'solid', fillColor: '#0F766E', strokeColor: '#5EEAD4', strokeWidth: 2, color: '#fff', align: 'center', valign: 'middle', html: '<p><b>API Gateway</b></p>' }),
          WP.defaultElement({ type: 'shape', shapeType: 'rightArrow', name: 'Arrow 2', x: 700, y: 295, w: 90, h: 40, fillType: 'solid', fillColor: t.accent, html: '' }),
          WP.defaultElement({ type: 'shape', shapeType: 'flowDatabase', name: 'Primary DB', x: 810, y: 245, w: 220, h: 140, fillType: 'solid', fillColor: '#312E81', strokeColor: '#A5B4FC', strokeWidth: 2, color: '#fff', align: 'center', valign: 'middle', html: '<p><b>Vector + SQL DB</b></p>' })
        );
        d.slides = [s1, s2];
        return d;
      }
    }
  ];
})(window);
