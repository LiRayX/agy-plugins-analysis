import {
  App,
  applyDocumentTheme,
  applyHostStyleVariables,
} from '@modelcontextprotocol/ext-apps';

const app = new App({ name: 'PPTX Preview', version: '1.1.0' }, {});

const state = {
  files: [],
  deck: null,
  slideIdx: 0,
  zoomMode: 'fit',
  gridMode: false,
  notesOpen: false,
  sidebarOpen: true,
  sidebarTab: 'thumbs',
  fullscreen: false,
  renderMode: 'native',
  hasLibreOffice: false,
  searchQuery: '',
  searchMatches: [],
  searchPos: 0,
  loading: false,
  fileMode: false, // true when launched via custom file viewer entrypoint
  currentResourceUri: null,
  currentBlobPayload: null,
  annotateMode: false,
  annoDrawerOpen: false,
  annotations: [],
  activeAnnoId: null,
  draftTarget: null,
  editingAnnoId: null,
  hostCaps: null,
};

const $ = (id) => document.getElementById(id);

// Media loader with concurrency cap <= 3 (host allows max 4 in-flight tools/call)
const mediaCache = new Map();
const mediaInflight = new Map();
const mediaQueue = [];
let activeMediaCalls = 0;
const MAX_MEDIA_CONCURRENCY = 3;

function pumpMediaQueue() {
  while (activeMediaCalls < MAX_MEDIA_CONCURRENCY && mediaQueue.length > 0) {
    const job = mediaQueue.shift();
    activeMediaCalls++;
    app
      .callServerTool({
        name: 'get_pptx_media',
        arguments: { key: job.key, file: job.file, kind: job.kind },
      })
      .then((res) => {
        const url = res?.structuredContent?.dataUrl || '';
        if (url) mediaCache.set(job.cacheId, url);
        job.resolve(url);
      })
      .catch(() => job.resolve(''))
      .finally(() => {
        activeMediaCalls--;
        mediaInflight.delete(job.cacheId);
        pumpMediaQueue();
      });
  }
}

function loadMediaDataUrl(key, file, kind = 'media', priority = false) {
  const cacheId = `${key}|${kind}|${file}`;
  if (mediaCache.has(cacheId)) return Promise.resolve(mediaCache.get(cacheId));
  if (mediaInflight.has(cacheId)) return mediaInflight.get(cacheId);
  const p = new Promise((resolve) => {
    const job = { key, file, kind, cacheId, resolve };
    if (priority) mediaQueue.unshift(job);
    else mediaQueue.push(job);
    pumpMediaQueue();
  });
  mediaInflight.set(cacheId, p);
  return p;
}

let toastTimer = null;
function showToast(msg) {
  const el = $('toast');
  if (!el) return;
  el.textContent = msg;
  el.classList.add('show');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => el.classList.remove('show'), 2600);
}

function formatSize(bytes) {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

function formatTime(ms) {
  const d = new Date(ms);
  const pad = (n) => String(n).padStart(2, '0');
  return `${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
}

function escapeHtml(s) {
  return String(s || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

// ---------- Slide Rendering Engine ----------

function applyBg(el, bg, deckKey, priority = false) {
  if (!bg || bg.type === 'none') {
    el.style.background = 'transparent';
    return;
  }
  if (bg.type === 'solid') {
    el.style.background = bg.color;
    return;
  }
  if (bg.type === 'gradient' && bg.stops && bg.stops.length) {
    const stops = bg.stops.map((s) => `${s.color} ${s.pos}%`).join(', ');
    el.style.background =
      bg.gradType === 'radial'
        ? `radial-gradient(circle, ${stops})`
        : `linear-gradient(${bg.angle ?? 90}deg, ${stops})`;
    return;
  }
  if (bg.type === 'image' && bg.media) {
    el.style.background = '#FFFFFF';
    loadMediaDataUrl(deckKey, bg.media, 'media', priority).then((url) => {
      if (url) {
        el.style.backgroundImage = `url("${url}")`;
        el.style.backgroundPosition = 'center';
        el.style.backgroundSize = 'cover';
        el.style.backgroundRepeat = 'no-repeat';
      }
    });
    return;
  }
  el.style.background = '#FFFFFF';
}

function dashToSvgArray(dash, strokeW) {
  const w = Math.max(1, strokeW);
  switch (dash) {
    case 'dash': case 'sysDash': return `${w * 4} ${w * 3}`;
    case 'lgDash': return `${w * 8} ${w * 3}`;
    case 'dot': case 'sysDot': return `${w * 1.2} ${w * 2.5}`;
    case 'dashDot': case 'sysDashDot': return `${w * 4} ${w * 2.2} ${w * 1.2} ${w * 2.2}`;
    case 'lgDashDot': return `${w * 8} ${w * 2.5} ${w * 1.2} ${w * 2.5}`;
    default: return '';
  }
}

function dashToCssBorder(dash) {
  if (!dash || dash === 'solid') return 'solid';
  if (dash.toLowerCase().includes('dot') && !dash.toLowerCase().includes('dash')) return 'dotted';
  return 'dashed';
}

function svgShapePath(prst, w, h, av = {}) {
  const a1 = av.adj !== undefined ? av.adj / 100000 : null;
  const a2 = av.adj2 !== undefined ? av.adj2 / 100000 : null;
  switch (prst) {
    case 'ellipse': return null;
    case 'roundRect':
    case 'snip1Rect':
    case 'round1Rect':
    case 'round2SameRect': {
      const r = Math.min(w, h) * (a1 !== null ? Math.min(0.5, Math.max(0, a1)) : 0.1667);
      return `M ${r} 0 H ${w - r} A ${r} ${r} 0 0 1 ${w} ${r} V ${h - r} A ${r} ${r} 0 0 1 ${w - r} ${h} H ${r} A ${r} ${r} 0 0 1 0 ${h - r} V ${r} A ${r} ${r} 0 0 1 ${r} 0 Z`;
    }
    case 'triangle': return `M ${w * 0.5} 0 L ${w} ${h} L 0 ${h} Z`;
    case 'rtTriangle': return `M 0 0 L ${w} ${h} L 0 ${h} Z`;
    case 'diamond': return `M ${w * 0.5} 0 L ${w} ${h * 0.5} L ${w * 0.5} ${h} L 0 ${h * 0.5} Z`;
    case 'parallelogram': {
      const dx = Math.min(w * 0.45, h * (a1 !== null ? a1 : 0.25));
      return `M ${dx} 0 L ${w} 0 L ${w - dx} ${h} L 0 ${h} Z`;
    }
    case 'trapezoid': {
      const dx = Math.min(w * 0.4, h * (a1 !== null ? a1 : 0.25));
      return `M ${dx} 0 L ${w - dx} 0 L ${w} ${h} L 0 ${h} Z`;
    }
    case 'chevron': {
      const tip = Math.min(w * 0.5, h * (a1 !== null ? a1 : 0.5));
      return `M 0 0 L ${w - tip} 0 L ${w} ${h * 0.5} L ${w - tip} ${h} L 0 ${h} L ${tip} ${h * 0.5} Z`;
    }
    case 'homePlate':
    case 'pentagon': {
      const tip = Math.min(w * 0.5, h * (a1 !== null ? a1 : 0.5));
      return `M 0 0 L ${w - tip} 0 L ${w} ${h * 0.5} L ${w - tip} ${h} L 0 ${h} Z`;
    }
    case 'hexagon': {
      const dx = Math.min(w * 0.35, h * (a1 !== null ? a1 : 0.25));
      return `M ${dx} 0 L ${w - dx} 0 L ${w} ${h * 0.5} L ${w - dx} ${h} L ${dx} ${h} L 0 ${h * 0.5} Z`;
    }
    case 'octagon': {
      const d = Math.min(w, h) * (a1 !== null ? a1 : 0.29);
      return `M ${d} 0 L ${w - d} 0 L ${w} ${d} L ${w} ${h - d} L ${w - d} ${h} L ${d} ${h} L 0 ${h - d} L 0 ${d} Z`;
    }
    case 'rightArrow': {
      const headW = Math.min(w * 0.65, h * (a2 !== null ? a2 : 0.5));
      const shaftH = h * (a1 !== null ? Math.min(1, Math.max(0.1, a1)) : 0.5);
      const y1 = (h - shaftH) / 2, y2 = h - y1;
      return `M 0 ${y1} L ${w - headW} ${y1} L ${w - headW} 0 L ${w} ${h * 0.5} L ${w - headW} ${h} L ${w - headW} ${y2} L 0 ${y2} Z`;
    }
    case 'leftArrow': {
      const headW = Math.min(w * 0.65, h * (a2 !== null ? a2 : 0.5));
      const shaftH = h * (a1 !== null ? Math.min(1, Math.max(0.1, a1)) : 0.5);
      const y1 = (h - shaftH) / 2, y2 = h - y1;
      return `M ${w} ${y1} L ${headW} ${y1} L ${headW} 0 L 0 ${h * 0.5} L ${headW} ${h} L ${headW} ${y2} L ${w} ${y2} Z`;
    }
    case 'downArrow': {
      const headH = Math.min(h * 0.65, w * (a2 !== null ? a2 : 0.5));
      const shaftW = w * (a1 !== null ? Math.min(1, Math.max(0.1, a1)) : 0.5);
      const x1 = (w - shaftW) / 2, x2 = w - x1;
      return `M ${x1} 0 L ${x2} 0 L ${x2} ${h - headH} L ${w} ${h - headH} L ${w * 0.5} ${h} L 0 ${h - headH} L ${x1} ${h - headH} Z`;
    }
    case 'upArrow': {
      const headH = Math.min(h * 0.65, w * (a2 !== null ? a2 : 0.5));
      const shaftW = w * (a1 !== null ? Math.min(1, Math.max(0.1, a1)) : 0.5);
      const x1 = (w - shaftW) / 2, x2 = w - x1;
      return `M ${x1} ${h} L ${x2} ${h} L ${x2} ${headH} L ${w} ${headH} L ${w * 0.5} 0 L 0 ${headH} L ${x1} ${headH} Z`;
    }
    case 'plus': {
      const t = Math.min(w, h) * (a1 !== null ? a1 : 0.25);
      return `M ${t} 0 H ${w - t} V ${t} H ${w} V ${h - t} H ${w - t} V ${h} H ${t} V ${h - t} H 0 V ${t} H ${t} Z`;
    }
    default: return `M 0 0 H ${w} V ${h} H 0 Z`;
  }
}

function createSvgEl(tag, attrs = {}) {
  const el = document.createElementNS('http://www.w3.org/2000/svg', tag);
  for (const [k, v] of Object.entries(attrs)) {
    if (v !== undefined && v !== null) el.setAttribute(k, String(v));
  }
  return el;
}

function applyTransform(el, item) {
  const parts = [];
  if (item.rot) parts.push(`rotate(${item.rot}deg)`);
  if (item.flipH) parts.push('scaleX(-1)');
  if (item.flipV) parts.push('scaleY(-1)');
  if (parts.length) el.style.transform = parts.join(' ');
}

function renderRichText(tx, container) {
  if (!tx || !tx.paragraphs || !tx.paragraphs.length) return;
  const box = document.createElement('div');
  box.style.position = 'relative';
  box.style.width = '100%';
  box.style.height = '100%';
  box.style.display = 'flex';
  box.style.flexDirection = 'column';
  box.style.padding = `${tx.tIns ?? 4.8}px ${tx.rIns ?? 9.6}px ${tx.bIns ?? 4.8}px ${tx.lIns ?? 9.6}px`;
  box.style.justifyContent = tx.anchor === 'ctr' ? 'center' : (tx.anchor === 'b' ? 'flex-end' : 'flex-start');
  box.style.overflow = 'visible';
  if (tx.vert && tx.vert !== 'horz') {
    box.style.writingMode = tx.vert.includes('270') ? 'sideways-lr' : 'vertical-rl';
  }

  for (const p of tx.paragraphs) {
    const pEl = document.createElement('div');
    const alignMap = { l: 'left', ctr: 'center', r: 'right', just: 'justify', dist: 'justify' };
    pEl.style.textAlign = alignMap[p.algn] || 'left';
    pEl.style.marginTop = `${p.spcBef || 0}px`;
    pEl.style.marginBottom = `${p.spcAft || 0}px`;
    if (p.marL) pEl.style.paddingLeft = `${Math.max(0, p.marL)}px`;
    if (p.indent) pEl.style.textIndent = `${p.indent}px`;
    pEl.style.lineHeight = p.lnSpc
      ? (p.lnSpc.type === 'pct' ? String(p.lnSpc.val * 1.15) : `${p.lnSpc.val}px`)
      : '1.22';
    if (tx.wrap === 'none') {
      pEl.style.whiteSpace = 'nowrap';
    } else {
      pEl.style.whiteSpace = 'pre-wrap';
      pEl.style.wordBreak = 'break-word';
    }

    if (p.bullet) {
      const bSpan = document.createElement('span');
      bSpan.textContent = p.bullet + ' ';
      if (p.bulletColor) bSpan.style.color = p.bulletColor;
      else if (p.runs?.[0]?.color) bSpan.style.color = p.runs[0].color;
      if (p.runs?.[0]?.sz) bSpan.style.fontSize = `${p.runs[0].sz}px`;
      pEl.appendChild(bSpan);
    }

    if (!p.runs || !p.runs.length) {
      pEl.style.minHeight = `${Math.max(6, (p.endSz || 14) * 0.9)}px`;
    } else {
      for (const r of p.runs) {
        if (r.br) {
          pEl.appendChild(document.createElement('br'));
          continue;
        }
        const node = document.createElement(r.href ? 'a' : 'span');
        if (r.href) {
          node.href = '#';
          node.onclick = (ev) => {
            ev.preventDefault();
            try { app.openLink({ url: r.href }); } catch {}
          };
        }
        node.textContent = r.text || '';
        node.style.fontSize = `${r.sz || 18}px`;
        node.style.color = r.color || '#1a1a1c';
        if (r.font) node.style.fontFamily = `${r.font}, var(--slide-font)`;
        if (r.b) node.style.fontWeight = '700';
        if (r.i) node.style.fontStyle = 'italic';
        const dec = [];
        if (r.u) dec.push('underline');
        if (r.strike) dec.push('line-through');
        if (dec.length) node.style.textDecoration = dec.join(' ');
        if (r.baseline) {
          node.style.fontSize = `${Math.max(8, (r.sz || 18) * 0.68)}px`;
          node.style.verticalAlign = r.baseline > 0 ? 'super' : 'sub';
        }
        pEl.appendChild(node);
      }
    }
    box.appendChild(pEl);
  }
  container.appendChild(box);
}

function renderSvgChart(chart, w, h) {
  const svg = createSvgEl('svg', { width: w, height: h, viewBox: `0 0 ${w} ${h}` });
  svg.style.display = 'block';
  const padT = chart.title ? 36 : 16, padB = 34, padL = 46, padR = 16;
  const pw = Math.max(40, w - padL - padR), ph = Math.max(40, h - padT - padB);

  if (chart.title) {
    const t = createSvgEl('text', { x: w / 2, y: 22, 'text-anchor': 'middle', fill: '#222', 'font-size': 15, 'font-weight': 600 });
    t.textContent = chart.title;
    svg.appendChild(t);
  }

  const series = chart.series || [];
  const cats = chart.categories || [];
  if (!series.length) return svg;

  if (chart.kind === 'pie' || chart.kind === 'doughnut') {
    const vals = series[0].values || [];
    const total = vals.reduce((a, b) => a + Math.max(0, b), 0) || 1;
    const cx = w / 2, cy = padT + ph / 2, r = Math.min(pw, ph) * 0.44;
    const palette = ['#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47', '#D9483B'];
    let ang = -Math.PI / 2;
    vals.forEach((v, i) => {
      const slice = (Math.max(0, v) / total) * Math.PI * 2;
      const x1 = cx + r * Math.cos(ang), y1 = cy + r * Math.sin(ang);
      const x2 = cx + r * Math.cos(ang + slice), y2 = cy + r * Math.sin(ang + slice);
      const d = `M ${cx} ${cy} L ${x1} ${y1} A ${r} ${r} 0 ${slice > Math.PI ? 1 : 0} 1 ${x2} ${y2} Z`;
      svg.appendChild(createSvgEl('path', { d, fill: palette[i % palette.length], stroke: '#fff', 'stroke-width': 1.5 }));
      ang += slice;
    });
    if (chart.kind === 'doughnut') svg.appendChild(createSvgEl('circle', { cx, cy, r: r * 0.52, fill: '#fff' }));
    return svg;
  }

  const allVals = series.flatMap((s) => s.values || []);
  const maxVal = Math.max(1, ...allVals), minVal = Math.min(0, ...allVals), range = maxVal - minVal || 1;
  const nCats = Math.max(cats.length, ...series.map((s) => (s.values || []).length), 1);

  for (let i = 0; i <= 4; i++) {
    const y = padT + (ph * i) / 4;
    svg.appendChild(createSvgEl('line', { x1: padL, y1: y, x2: padL + pw, y2: y, stroke: '#e5e7eb', 'stroke-width': 1 }));
    const val = maxVal - (range * i) / 4;
    const lbl = createSvgEl('text', { x: padL - 6, y: y + 4, 'text-anchor': 'end', fill: '#666', 'font-size': 10 });
    lbl.textContent = Number.isInteger(val) ? String(val) : val.toFixed(1);
    svg.appendChild(lbl);
  }

  const groupW = pw / nCats;
  if (chart.kind === 'line' || chart.kind === 'area') {
    series.forEach((s) => {
      const pts = (s.values || []).map((v, i) => [padL + groupW * (i + 0.5), padT + ph * (1 - (v - minVal) / range)]);
      if (!pts.length) return;
      const d = pts.map(([x, y], i) => `${i === 0 ? 'M' : 'L'} ${x.toFixed(1)} ${y.toFixed(1)}`).join(' ');
      svg.appendChild(createSvgEl('path', { d, fill: 'none', stroke: s.color, 'stroke-width': 2.4 }));
      pts.forEach(([x, y]) => svg.appendChild(createSvgEl('circle', { cx: x, cy: y, r: 3.5, fill: s.color, stroke: '#fff', 'stroke-width': 1 })));
    });
  } else {
    const barW = Math.max(4, (groupW * 0.72) / series.length);
    series.forEach((s, si) => {
      (s.values || []).forEach((v, ci) => {
        const bh = (Math.max(0, v - minVal) / range) * ph;
        svg.appendChild(createSvgEl('rect', {
          x: padL + ci * groupW + groupW * 0.14 + si * barW,
          y: padT + ph - bh,
          width: Math.max(2, barW - 1),
          height: Math.max(1, bh),
          rx: 2,
          fill: s.color,
        }));
      });
    });
  }

  for (let i = 0; i < nCats; i++) {
    const lbl = createSvgEl('text', { x: padL + groupW * (i + 0.5), y: padT + ph + 16, 'text-anchor': 'middle', fill: '#555', 'font-size': 10.5 });
    lbl.textContent = String(cats[i] ?? (i + 1)).slice(0, 14);
    svg.appendChild(lbl);
  }
  return svg;
}

let uidSeq = 1;

function renderSlideCanvas(slide, deck, priority = false) {
  const canvas = document.createElement('div');
  canvas.className = 'slide-canvas';
  canvas.style.width = `${deck.width}px`;
  canvas.style.height = `${deck.height}px`;
  applyBg(canvas, slide.background, deck.key, priority);

  for (const el of slide.elements || []) {
    if (el.type === 'shape') {
      const wrap = document.createElement('div');
      wrap.style.position = 'absolute';
      wrap.style.left = `${el.x}px`;
      wrap.style.top = `${el.y}px`;
      wrap.style.width = `${Math.max(1, el.w)}px`;
      wrap.style.height = `${Math.max(1, el.h)}px`;
      applyTransform(wrap, el);

      const isSimpleRect = !el.custPath && (el.prst === 'rect' || el.prst === 'roundRect');
      if (isSimpleRect) {
        if (el.fill && el.fill.type !== 'none') applyBg(wrap, el.fill, deck.key, priority);
        if (el.prst === 'roundRect') {
          const adj = el.av?.adj !== undefined ? Math.min(0.5, Math.max(0, el.av.adj / 100000)) : 0.1667;
          wrap.style.borderRadius = `${Math.min(el.w, el.h) * adj}px`;
        }
        if (el.line) wrap.style.border = `${el.line.width}px ${dashToCssBorder(el.line.dash)} ${el.line.color}`;
        if (el.shadow) wrap.style.boxShadow = `${el.shadow.dx}px ${el.shadow.dy}px ${el.shadow.blur}px ${el.shadow.color}`;
      } else {
        const svg = createSvgEl('svg', {
          width: Math.max(1, el.w),
          height: Math.max(1, el.h),
          viewBox: `0 0 ${Math.max(1, el.w)} ${Math.max(1, el.h)}`,
          overflow: 'visible',
        });
        svg.style.position = 'absolute';
        svg.style.inset = '0';
        svg.style.pointerEvents = 'none';

        let fillAttr = 'none';
        if (el.fill?.type === 'solid') {
          fillAttr = el.fill.color;
        } else if (el.fill?.type === 'gradient' && el.fill.stops) {
          const gid = `g_${uidSeq++}`;
          const defs = createSvgEl('defs');
          const ang = ((el.fill.angle ?? 90) - 90) * Math.PI / 180;
          const grad = createSvgEl('linearGradient', {
            id: gid,
            x1: `${50 - Math.cos(ang) * 50}%`,
            y1: `${50 - Math.sin(ang) * 50}%`,
            x2: `${50 + Math.cos(ang) * 50}%`,
            y2: `${50 + Math.sin(ang) * 50}%`,
          });
          for (const s of el.fill.stops) grad.appendChild(createSvgEl('stop', { offset: `${s.pos}%`, 'stop-color': s.color }));
          defs.appendChild(grad);
          svg.appendChild(defs);
          fillAttr = `url(#${gid})`;
        }

        const strokeAttrs = el.line ? {
          stroke: el.line.color,
          'stroke-width': el.line.width,
          'stroke-dasharray': dashToSvgArray(el.line.dash, el.line.width) || undefined,
        } : {};

        if (el.prst === 'ellipse' && !el.custPath) {
          svg.appendChild(createSvgEl('ellipse', {
            cx: el.w / 2, cy: el.h / 2, rx: Math.max(0.5, el.w / 2), ry: Math.max(0.5, el.h / 2),
            fill: fillAttr, ...strokeAttrs,
          }));
        } else {
          const d = el.custPath || svgShapePath(el.prst, el.w, el.h, el.av);
          svg.appendChild(createSvgEl('path', { d, fill: fillAttr, ...strokeAttrs }));
        }

        if (el.shadow) svg.style.filter = `drop-shadow(${el.shadow.dx}px ${el.shadow.dy}px ${el.shadow.blur}px ${el.shadow.color})`;
        wrap.appendChild(svg);
      }

      if (el.text) renderRichText(el.text, wrap);
      canvas.appendChild(wrap);
    } else if (el.type === 'line') {
      const pad = 12, bw = Math.max(1, el.w), bh = Math.max(1, el.h);
      const svg = createSvgEl('svg', {
        width: bw + pad * 2, height: bh + pad * 2,
        viewBox: `${-pad} ${-pad} ${bw + pad * 2} ${bh + pad * 2}`, overflow: 'visible',
      });
      svg.style.position = 'absolute';
      svg.style.left = `${el.x - pad}px`;
      svg.style.top = `${el.y - pad}px`;
      svg.style.pointerEvents = 'none';
      if (el.rot) svg.style.transform = `rotate(${el.rot}deg)`;

      const x1 = el.flipH ? el.w : 0, y1 = el.flipV ? el.h : 0;
      const x2 = el.flipH ? 0 : el.w, y2 = el.flipV ? 0 : el.h;
      const ln = el.line || { color: '#666', width: 1 };
      const defs = createSvgEl('defs');
      const makeMarker = (type, isStart) => {
        if (!type || type === 'none') return null;
        const mid = `m_${uidSeq++}`;
        const mk = createSvgEl('marker', {
          id: mid, viewBox: '0 0 10 10', refX: isStart ? 2 : 8, refY: 5,
          markerWidth: Math.max(5, ln.width * 3.4), markerHeight: Math.max(5, ln.width * 3.4),
          orient: 'auto', markerUnits: 'userSpaceOnUse',
        });
        if (type === 'oval') mk.appendChild(createSvgEl('circle', { cx: 5, cy: 5, r: 3.5, fill: ln.color }));
        else mk.appendChild(createSvgEl('path', { d: isStart ? 'M 10 1.5 L 1 5 L 10 8.5 Z' : 'M 0 1.5 L 9 5 L 0 8.5 Z', fill: ln.color }));
        defs.appendChild(mk);
        return `url(#${mid})`;
      };
      const mStart = makeMarker(ln.headEnd, true);
      const mEnd = makeMarker(ln.tailEnd, false);
      if (mStart || mEnd) svg.appendChild(defs);

      const common = {
        stroke: ln.color, 'stroke-width': ln.width,
        'stroke-dasharray': dashToSvgArray(ln.dash, ln.width) || undefined,
        'marker-start': mStart || undefined, 'marker-end': mEnd || undefined,
      };
      if (el.prst?.includes('bentConnector')) {
        const mx = (x1 + x2) / 2;
        svg.appendChild(createSvgEl('path', { d: `M ${x1} ${y1} L ${mx} ${y1} L ${mx} ${y2} L ${x2} ${y2}`, fill: 'none', ...common }));
      } else {
        svg.appendChild(createSvgEl('line', { x1, y1, x2, y2, ...common }));
      }
      canvas.appendChild(svg);
    } else if (el.type === 'image') {
      const wrap = document.createElement('div');
      wrap.style.position = 'absolute';
      wrap.style.left = `${el.x}px`;
      wrap.style.top = `${el.y}px`;
      wrap.style.width = `${el.w}px`;
      wrap.style.height = `${el.h}px`;
      wrap.style.overflow = 'hidden';
      if (el.alpha !== undefined) wrap.style.opacity = String(el.alpha);
      if (el.prst === 'ellipse') wrap.style.borderRadius = '50%';
      else if (el.prst === 'roundRect') wrap.style.borderRadius = '12px';
      if (el.line) wrap.style.border = `${el.line.width}px ${dashToCssBorder(el.line.dash)} ${el.line.color}`;
      if (el.shadow) wrap.style.boxShadow = `${el.shadow.dx}px ${el.shadow.dy}px ${el.shadow.blur}px ${el.shadow.color}`;
      applyTransform(wrap, el);

      const img = document.createElement('img');
      img.draggable = false;
      if (el.crop) {
        const cl = el.crop.l || 0, cr = el.crop.r || 0, ct = el.crop.t || 0, cb = el.crop.b || 0;
        const visW = Math.max(0.05, 1 - cl - cr), visH = Math.max(0.05, 1 - ct - cb);
        img.style.position = 'absolute';
        img.style.width = `${(100 / visW).toFixed(2)}%`;
        img.style.height = `${(100 / visH).toFixed(2)}%`;
        img.style.left = `${(-cl / visW * 100).toFixed(2)}%`;
        img.style.top = `${(-ct / visH * 100).toFixed(2)}%`;
      } else {
        img.style.width = '100%';
        img.style.height = '100%';
        img.style.objectFit = 'fill';
      }
      loadMediaDataUrl(deck.key, el.media, 'media', priority).then((url) => {
        if (url) img.src = url;
      });
      wrap.appendChild(img);
      canvas.appendChild(wrap);
    } else if (el.type === 'table') {
      const wrap = document.createElement('div');
      wrap.style.position = 'absolute';
      wrap.style.left = `${el.x}px`;
      wrap.style.top = `${el.y}px`;
      wrap.style.width = `${el.w}px`;
      wrap.style.minHeight = `${el.h}px`;

      const tbl = document.createElement('table');
      tbl.className = 'pptx-table';
      if (el.colWidths?.length) {
        const cg = document.createElement('colgroup');
        for (const cw of el.colWidths) {
          const col = document.createElement('col');
          col.style.width = `${cw}px`;
          cg.appendChild(col);
        }
        tbl.appendChild(cg);
      }

      for (const row of el.rows || []) {
        const tr = document.createElement('tr');
        tr.style.height = `${row.height}px`;
        for (const cell of row.cells || []) {
          if (cell.merged) continue;
          const td = document.createElement('td');
          if (cell.gridSpan > 1) td.colSpan = cell.gridSpan;
          if (cell.rowSpan > 1) td.rowSpan = cell.rowSpan;
          if (cell.fill && cell.fill.type !== 'none') applyBg(td, cell.fill, deck.key, priority);
          const b = cell.borders || {};
          const defB = '1px solid rgba(0,0,0,0.16)';
          td.style.borderLeft = b.left === undefined ? defB : (b.left ? `${b.left.width}px solid ${b.left.color}` : 'none');
          td.style.borderRight = b.right === undefined ? defB : (b.right ? `${b.right.width}px solid ${b.right.color}` : 'none');
          td.style.borderTop = b.top === undefined ? defB : (b.top ? `${b.top.width}px solid ${b.top.color}` : 'none');
          td.style.borderBottom = b.bottom === undefined ? defB : (b.bottom ? `${b.bottom.width}px solid ${b.bottom.color}` : 'none');
          td.style.verticalAlign = cell.text?.anchor === 'ctr' ? 'middle' : (cell.text?.anchor === 'b' ? 'bottom' : 'top');
          if (cell.text) renderRichText(cell.text, td);
          tr.appendChild(td);
        }
        tbl.appendChild(tr);
      }
      wrap.appendChild(tbl);
      canvas.appendChild(wrap);
    } else if (el.type === 'chart' && el.chart) {
      const wrap = document.createElement('div');
      wrap.style.position = 'absolute';
      wrap.style.left = `${el.x}px`;
      wrap.style.top = `${el.y}px`;
      wrap.style.width = `${el.w}px`;
      wrap.style.height = `${el.h}px`;
      wrap.style.background = '#ffffff';
      wrap.style.border = '1px solid #e5e7eb';
      wrap.style.borderRadius = '4px';
      wrap.appendChild(renderSvgChart(el.chart, el.w, el.h));
      canvas.appendChild(wrap);
    }
  }
  return canvas;
}

function mountScaledSlide(container, slide, deck, targetW, targetH, priority = false) {
  container.innerHTML = '';
  if (state.renderMode === 'libreoffice' && deck.loImages?.[slide.index - 1]) {
    const img = document.createElement('img');
    img.className = 'lo-slide-img';
    loadMediaDataUrl(deck.key, deck.loImages[slide.index - 1], 'lo', priority).then((url) => {
      if (url) img.src = url;
    });
    container.appendChild(img);
    return;
  }
  const scale = Math.min(targetW / deck.width, targetH / deck.height);
  const canvas = renderSlideCanvas(slide, deck, priority);
  canvas.style.transform = `scale(${scale})`;
  container.appendChild(canvas);
}

// ---------- UI Updates ----------

function updateToolbar() {
  const hasDeck = Boolean(state.deck?.slides?.length);
  $('deckTitle').textContent = hasDeck ? state.deck.filename : 'PPTX Preview';
  $('deckTitle').title = hasDeck ? (state.deck.path || state.deck.filename) : '';
  const total = hasDeck ? state.deck.slides.length : 0;
  const cur = hasDeck ? state.slideIdx + 1 : 0;
  $('slideCounter').textContent = `${cur} / ${total}`;
  $('fsCounter').textContent = `${cur} / ${total}`;

  $('btnPrev').disabled = !hasDeck || state.slideIdx <= 0;
  $('btnNext').disabled = !hasDeck || state.slideIdx >= total - 1;
  $('btnZoomOut').disabled = !hasDeck || state.gridMode;
  $('btnZoomFit').disabled = !hasDeck || state.gridMode;
  $('btnZoomIn').disabled = !hasDeck || state.gridMode;
  $('btnGrid').disabled = !hasDeck;
  $('btnNotes').disabled = !hasDeck;
  $('btnSearch').disabled = !hasDeck;
  $('btnReload').disabled = !hasDeck;
  $('btnFullscreen').disabled = !hasDeck;
  $('btnAnnotate').disabled = !hasDeck;
  $('btnCopyWin').disabled = !hasDeck;
  $('btnExportMenu').disabled = !hasDeck;

  $('btnAnnotate').classList.toggle('active', state.annotateMode);
  $('annoCount').textContent = state.annotations.length ? String(state.annotations.length) : '';
  $('annotateBanner').classList.toggle('open', state.annotateMode && hasDeck && !state.fullscreen);
  $('annoDrawer').classList.toggle('open', state.annoDrawerOpen && hasDeck && !state.fullscreen);

  const hasWin = Boolean(state.deck?.hasWindowsHost);
  $('btnCopyWin').style.display = hasWin ? 'inline-flex' : 'none';
  for (const id of ['winHostHint', 'actCopyWinClip', 'actSaveDownloads', 'actSaveDesktop', 'actRevealExplorer']) {
    const el = $(id);
    if (el) el.style.display = hasWin ? '' : 'none';
  }
  if (hasWin && state.deck?.winUser) {
    $('winHostHint').textContent = `传输到 Windows (${state.deck.winUser})`;
  }

  $('btnGrid').classList.toggle('active', state.gridMode);
  $('btnNotes').classList.toggle('active', state.notesOpen);
  $('btnSidebar').classList.toggle('active', state.sidebarOpen);
  $('btnZoomFit').textContent = state.zoomMode === 'fit' ? '适应' : `${Math.round(state.zoomMode * 100)}%`;

  const rmBtn = $('btnRenderMode');
  if (state.hasLibreOffice && hasDeck) {
    rmBtn.style.display = 'inline-flex';
    rmBtn.textContent = state.renderMode === 'libreoffice' ? 'LibreOffice' : '原生解析';
    rmBtn.classList.toggle('active', state.renderMode === 'libreoffice');
  } else {
    rmBtn.style.display = 'none';
  }
}

function renderFileList() {
  $('fileCount').textContent = String(state.files.length);
  const build = (container) => {
    container.innerHTML = '';
    if (!state.files.length) {
      container.innerHTML = '<div style="color:var(--muted); font-size:12px; padding:12px 4px; text-align:center;">未发现 .pptx 文件，可输入路径或拖拽导入</div>';
      return;
    }
    for (const f of state.files) {
      const item = document.createElement('div');
      item.className = 'file-item' + (state.deck?.path === f.path ? ' active' : '');
      item.innerHTML = `
        <div class="file-name">${escapeHtml(f.name)}</div>
        <div class="file-meta" title="${escapeHtml(f.path)}">${escapeHtml(f.relPath)} · ${formatSize(f.size)} · ${formatTime(f.mtimeMs)}</div>
      `;
      item.onclick = () => openByPath(f.path);
      container.appendChild(item);
    }
  };
  build($('fileList'));
  const emptyFiles = $('emptyFileList');
  if (emptyFiles) {
    emptyFiles.style.display = state.files.length ? 'block' : 'none';
    if (state.files.length) build(emptyFiles);
  }
}

function renderThumbnails() {
  const container = $('panelThumbs');
  container.innerHTML = '';
  if (!state.deck) {
    container.innerHTML = '<div style="color:var(--muted); font-size:12px; padding:16px 6px; text-align:center;">打开 .pptx 后将在此显示缩略图</div>';
    return;
  }
  const ratio = state.deck.width / state.deck.height;
  const thumbW = 176, thumbH = thumbW / ratio;
  const matchSet = new Set(state.searchMatches);

  state.deck.slides.forEach((slide, idx) => {
    const card = document.createElement('div');
    card.className = 'thumb-card' + (idx === state.slideIdx ? ' active' : '') + (matchSet.has(idx) ? ' search-hit' : '');
    card.dataset.idx = String(idx);

    const frame = document.createElement('div');
    frame.className = 'thumb-frame';
    frame.style.aspectRatio = `${state.deck.width} / ${state.deck.height}`;
    mountScaledSlide(frame, slide, state.deck, thumbW, thumbH, false);

    const footer = document.createElement('div');
    footer.className = 'thumb-footer';
    footer.innerHTML = `<span class="thumb-num">${idx + 1}</span><span class="thumb-title">${escapeHtml(slide.title)}</span>`;

    card.appendChild(frame);
    card.appendChild(footer);
    card.onclick = () => {
      state.gridMode = false;
      goToSlide(idx);
    };
    container.appendChild(card);
  });
}

function updateActiveThumb() {
  $('panelThumbs').querySelectorAll('.thumb-card').forEach((c) => {
    const isAct = Number(c.dataset.idx) === state.slideIdx;
    c.classList.toggle('active', isAct);
    if (isAct) c.scrollIntoView({ block: 'nearest' });
  });
}

function renderNotes() {
  const panel = $('notesPanel');
  panel.classList.toggle('open', state.notesOpen && Boolean(state.deck));
  if (!state.deck || !state.notesOpen) return;
  const slide = state.deck.slides[state.slideIdx];
  $('notesHeaderLabel').textContent = `演讲者备注 — 第 ${state.slideIdx + 1} 页`;
  const body = $('notesBody');
  if (slide?.notes?.trim()) {
    body.textContent = slide.notes;
    body.classList.remove('notes-empty');
  } else {
    body.textContent = '（当前页暂无演讲者备注）';
    body.classList.add('notes-empty');
  }
}

function showLoadingState(msg) {
  const stage = $('stage');
  stage.classList.remove('grid-mode');
  stage.innerHTML = `<div class="empty-state"><div class="empty-icon">⏳</div><div class="empty-title">${escapeHtml(msg)}</div></div>`;
}

function showErrorState(msg) {
  const stage = $('stage');
  stage.classList.remove('grid-mode');
  stage.innerHTML = `
    <div class="empty-state">
      <div class="empty-icon">⚠️</div>
      <div class="empty-title">无法直接读取该 PPTX</div>
      <div class="empty-sub">${escapeHtml(msg)}<br/>若文件大于 10 MiB，可粘贴本地绝对路径通过本地解析器打开：</div>
      <div class="path-opener" style="max-width:420px; margin:0 auto;">
        <input class="path-input" id="errPathInput" type="text" placeholder="/abs/path/to/deck.pptx" />
        <button class="btn btn-primary" id="errPathBtn">打开</button>
      </div>
    </div>`;
  const btn = $('errPathBtn');
  const inp = $('errPathInput');
  if (btn && inp) {
    btn.onclick = () => openByPath(inp.value.trim());
    inp.addEventListener('keydown', (e) => { if (e.key === 'Enter') openByPath(inp.value.trim()); });
  }
}

function renderStage() {
  const stage = $('stage');
  if (!state.deck?.slides?.length) {
    updateToolbar();
    return;
  }

  if (state.gridMode) {
    stage.classList.add('grid-mode');
    stage.innerHTML = '';
    const ratio = state.deck.width / state.deck.height;
    const cardW = 260, cardH = cardW / ratio;
    state.deck.slides.forEach((slide, idx) => {
      const card = document.createElement('div');
      card.className = 'grid-card' + (idx === state.slideIdx ? ' active' : '');
      const frame = document.createElement('div');
      frame.className = 'grid-frame';
      frame.style.aspectRatio = `${state.deck.width} / ${state.deck.height}`;
      mountScaledSlide(frame, slide, state.deck, cardW, cardH, false);
      const lbl = document.createElement('div');
      lbl.className = 'grid-label';
      lbl.innerHTML = `<strong>${idx + 1}</strong><span style="overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">${escapeHtml(slide.title)}</span>`;
      card.appendChild(frame);
      card.appendChild(lbl);
      card.onclick = () => {
        state.gridMode = false;
        goToSlide(idx);
      };
      stage.appendChild(card);
    });
    updateToolbar();
    renderNotes();
    return;
  }

  stage.classList.remove('grid-mode');
  stage.innerHTML = '';

  const slide = state.deck.slides[state.slideIdx];
  const pad = state.fullscreen ? 0 : 36;
  const availW = Math.max(220, stage.clientWidth - pad);
  const availH = Math.max(150, stage.clientHeight - pad);
  const scale = state.zoomMode === 'fit'
    ? Math.min(availW / state.deck.width, availH / state.deck.height)
    : state.zoomMode;

  const viewW = Math.round(state.deck.width * scale);
  const viewH = Math.round(state.deck.height * scale);

  const shell = document.createElement('div');
  shell.className = 'slide-shell';
  shell.style.width = `${viewW}px`;
  shell.style.height = `${viewH}px`;

  mountScaledSlide(shell, slide, state.deck, viewW, viewH, true);
  mountAnnotationOverlay(shell, slide, state.deck, scale);
  stage.appendChild(shell);

  updateToolbar();
  updateActiveThumb();
  renderNotes();
  renderAnnoDrawer();
}

function goToSlide(idx) {
  if (!state.deck) return;
  state.slideIdx = Math.max(0, Math.min(state.deck.slides.length - 1, idx));
  renderStage();
}

function switchSidebarTab(tab) {
  state.sidebarTab = tab;
  $('tabThumbs').classList.toggle('active', tab === 'thumbs');
  $('tabFiles').classList.toggle('active', tab === 'files');
  $('panelThumbs').style.display = tab === 'thumbs' ? 'block' : 'none';
  $('panelFiles').style.display = tab === 'files' ? 'block' : 'none';
}

// ---------- Data Actions ----------

function applyLoadedDeck(data, { keepSlide = false, targetSlide = null, silent = false } = {}) {
  const sameDeck = state.deck && state.deck.filename === data.filename && (!state.deck.path || state.deck.path === data.path);
  if (!sameDeck) {
    state.annotations = [];
    state.activeAnnoId = null;
    closeAnnoPopover();
  }
  state.deck = data;
  state.hasLibreOffice = Boolean(data.hasLibreOffice);
  state.renderMode = data.renderMode || 'native';
  if (targetSlide !== null) {
    state.slideIdx = Math.max(0, Math.min(data.slides.length - 1, targetSlide - 1));
  } else if (keepSlide) {
    state.slideIdx = Math.max(0, Math.min(data.slides.length - 1, state.slideIdx));
  } else {
    state.slideIdx = 0;
  }
  switchSidebarTab('thumbs');
  renderFileList();
  renderThumbnails();
  renderStage();
  showToast(silent ? '检测到文件已更新，已自动刷新' : `已加载 ${data.filename}（共 ${data.slideCount} 页）`);
}

let resolveConnected;
const connectedPromise = new Promise((r) => { resolveConnected = r; });

async function openFromResourceUri(name, resourceUri, { keepSlide = false, silent = false, preloadedBlob = '' } = {}) {
  if (!resourceUri || state.loading) return;
  state.loading = true;
  state.fileMode = true;
  state.currentResourceUri = resourceUri;
  if (!silent) showLoadingState(`正在读取 ${name || 'PPTX'}…`);
  try {
    await connectedPromise;
    let blob = preloadedBlob;
    if (!blob) {
      const res = await app.readServerResource({ uri: resourceUri });
      const item = res?.contents?.[0];
      blob = item && 'blob' in item ? item.blob : '';
    }
    if (!blob) throw new Error('宿主未返回二进制文件内容');
    state.currentBlobPayload = { filename: name || 'presentation.pptx', dataBase64: blob };
    const parsed = await app.callServerTool({
      name: 'parse_pptx_blob',
      arguments: {
        filename: state.currentBlobPayload.filename,
        dataBase64: blob,
        mode: state.renderMode,
      },
    });
    if (parsed.isError || !parsed.structuredContent) {
      throw new Error(parsed.content?.[0]?.text || '解析 PPTX 失败');
    }
    applyLoadedDeck(parsed.structuredContent, { keepSlide, silent });
  } catch (err) {
    if (!silent) showErrorState(err instanceof Error ? err.message : String(err));
  } finally {
    state.loading = false;
  }
}

async function openByPath(filePath, { keepSlide = false, targetSlide = null, silent = false } = {}) {
  if (!filePath || state.loading) return;
  state.loading = true;
  state.currentResourceUri = null;
  state.currentBlobPayload = null;
  if (!silent) showLoadingState(`正在解析 ${filePath.split('/').pop()}…`);
  try {
    await connectedPromise;
    const res = await app.callServerTool({
      name: 'open_pptx_path',
      arguments: { path: filePath, mode: state.renderMode },
    });
    if (res.isError || !res.structuredContent) {
      showToast(`打开失败: ${res.content?.[0]?.text || '未知错误'}`);
      return;
    }
    $('pathInput').value = filePath;
    applyLoadedDeck(res.structuredContent, { keepSlide, targetSlide, silent });
  } catch (err) {
    showToast(`打开失败: ${err instanceof Error ? err.message : String(err)}`);
  } finally {
    state.loading = false;
  }
}

async function uploadLocalFile(file) {
  if (!file || !file.name.toLowerCase().endsWith('.pptx')) {
    showToast('请选择 .pptx 文件');
    return;
  }
  state.loading = true;
  showLoadingState(`正在导入 ${file.name}…`);
  try {
    const bytes = new Uint8Array(await file.arrayBuffer());
    let bin = '';
    const chunk = 0x8000;
    for (let i = 0; i < bytes.length; i += chunk) {
      bin += String.fromCharCode(...bytes.subarray(i, i + chunk));
    }
    const dataBase64 = btoa(bin);
    state.currentResourceUri = null;
    state.currentBlobPayload = { filename: file.name, dataBase64 };
    const res = await app.callServerTool({
      name: 'parse_pptx_blob',
      arguments: { filename: file.name, dataBase64, mode: state.renderMode },
    });
    if (res.isError || !res.structuredContent) {
      throw new Error(res.content?.[0]?.text || '导入失败');
    }
    applyLoadedDeck(res.structuredContent);
  } catch (err) {
    showToast(`导入失败: ${err instanceof Error ? err.message : String(err)}`);
  } finally {
    state.loading = false;
  }
}

async function scanWorkspace(roots) {
  try {
    const res = await app.callServerTool({
      name: 'scan_pptx_files',
      arguments: roots && roots.length ? { roots } : {},
    });
    state.files = res?.structuredContent?.files || [];
    renderFileList();
    if (!state.deck && state.files.length > 0) switchSidebarTab('files');
  } catch {}
}

// ---------- Search ----------

function runSearch(q) {
  state.searchQuery = q.trim().toLowerCase();
  state.searchMatches = [];
  state.searchPos = 0;
  if (state.deck && state.searchQuery) {
    state.deck.slides.forEach((s, i) => {
      if ((s.searchText || '').toLowerCase().includes(state.searchQuery)) state.searchMatches.push(i);
    });
  }
  $('searchCount').textContent = state.searchMatches.length
    ? `${state.searchPos + 1} / ${state.searchMatches.length} 页`
    : '0 处匹配';
  renderThumbnails();
  if (state.searchMatches.length) {
    state.gridMode = false;
    goToSlide(state.searchMatches[0]);
  }
}

function stepSearch(delta) {
  if (!state.searchMatches.length) return;
  state.searchPos = (state.searchPos + delta + state.searchMatches.length) % state.searchMatches.length;
  $('searchCount').textContent = `${state.searchPos + 1} / ${state.searchMatches.length} 页`;
  state.gridMode = false;
  goToSlide(state.searchMatches[state.searchPos]);
}

// ---------- Auto-Reload Polling ----------

async function pollDiskChange() {
  if (state.loading || (typeof document !== 'undefined' && document.hidden)) return;
  if (state.currentResourceUri && state.deck) {
    try {
      const res = await app.readServerResource({ uri: state.currentResourceUri });
      const item = res?.contents?.[0];
      const blob = item && 'blob' in item ? item.blob : '';
      if (blob && blob !== state.currentBlobPayload?.dataBase64) {
        await openFromResourceUri(state.deck.filename || 'deck.pptx', state.currentResourceUri, {
          keepSlide: true,
          silent: true,
          preloadedBlob: blob,
        });
      }
    } catch {}
    return;
  }
  if (state.deck && state.deck.sourceKind === 'path' && state.deck.path) {
    try {
      const res = await app.callServerTool({ name: 'stat_pptx', arguments: { path: state.deck.path } });
      const st = res?.structuredContent;
      if (st?.exists && (st.mtimeMs !== state.deck.mtimeMs || st.size !== state.deck.size)) {
        await openByPath(state.deck.path, { keepSlide: true, silent: true });
      }
    } catch {}
  }
}

// ---------- Event Bindings ----------

$('btnSidebar').onclick = () => {
  state.sidebarOpen = !state.sidebarOpen;
  $('sidebar').classList.toggle('hidden', !state.sidebarOpen);
  setTimeout(renderStage, 20);
};
$('tabThumbs').onclick = () => switchSidebarTab('thumbs');
$('tabFiles').onclick = () => switchSidebarTab('files');
$('btnPrev').onclick = () => goToSlide(state.slideIdx - 1);
$('btnNext').onclick = () => goToSlide(state.slideIdx + 1);
$('fsPrev').onclick = () => goToSlide(state.slideIdx - 1);
$('fsNext').onclick = () => goToSlide(state.slideIdx + 1);

$('btnZoomOut').onclick = () => {
  const cur = state.zoomMode === 'fit' ? 1.0 : state.zoomMode;
  state.zoomMode = Math.max(0.3, Math.round((cur - 0.15) * 100) / 100);
  renderStage();
};
$('btnZoomIn').onclick = () => {
  const cur = state.zoomMode === 'fit' ? 1.0 : state.zoomMode;
  state.zoomMode = Math.min(2.5, Math.round((cur + 0.15) * 100) / 100);
  renderStage();
};
$('btnZoomFit').onclick = () => { state.zoomMode = 'fit'; renderStage(); };
$('btnGrid').onclick = () => { state.gridMode = !state.gridMode; renderStage(); };
$('btnNotes').onclick = () => {
  state.notesOpen = !state.notesOpen;
  renderNotes();
  updateToolbar();
  setTimeout(renderStage, 20);
};
$('btnSearch').onclick = () => {
  const bar = $('searchBar');
  bar.classList.toggle('open');
  if (bar.classList.contains('open')) $('searchInput').focus();
};
$('btnSearchClose').onclick = () => {
  $('searchBar').classList.remove('open');
  $('searchInput').value = '';
  runSearch('');
};
$('searchInput').addEventListener('input', (e) => runSearch(e.target.value));
$('searchInput').addEventListener('keydown', (e) => {
  if (e.key === 'Enter') stepSearch(e.shiftKey ? -1 : 1);
  if (e.key === 'Escape') $('btnSearchClose').click();
});
$('btnSearchPrev').onclick = () => stepSearch(-1);
$('btnSearchNext').onclick = () => stepSearch(1);

$('btnReload').onclick = () => {
  if (state.currentResourceUri) {
    openFromResourceUri(state.deck?.filename || 'deck.pptx', state.currentResourceUri, { keepSlide: true });
  } else if (state.deck?.sourceKind === 'path' && state.deck.path) {
    openByPath(state.deck.path, { keepSlide: true });
  }
};

$('btnRenderMode').onclick = async () => {
  state.renderMode = state.renderMode === 'libreoffice' ? 'native' : 'libreoffice';
  if (state.deck?.sourceKind === 'path' && state.deck.path) {
    await openByPath(state.deck.path, { keepSlide: true });
  } else if (state.currentBlobPayload) {
    state.loading = true;
    try {
      const res = await app.callServerTool({
        name: 'parse_pptx_blob',
        arguments: { ...state.currentBlobPayload, mode: state.renderMode },
      });
      if (!res.isError && res.structuredContent) applyLoadedDeck(res.structuredContent, { keepSlide: true });
    } finally {
      state.loading = false;
    }
  }
};

function setFullscreen(on) {
  state.fullscreen = on;
  $('app').classList.toggle('fullscreen', on);
  state.zoomMode = 'fit';
  setTimeout(renderStage, 30);
}
$('btnFullscreen').onclick = () => setFullscreen(!state.fullscreen);
$('fsExit').onclick = () => setFullscreen(false);

$('btnOpenPath').onclick = () => openByPath($('pathInput').value.trim());
$('pathInput').addEventListener('keydown', (e) => { if (e.key === 'Enter') openByPath($('pathInput').value.trim()); });
$('btnEmptyOpen').onclick = () => openByPath($('emptyPathInput').value.trim());
$('emptyPathInput').addEventListener('keydown', (e) => { if (e.key === 'Enter') openByPath($('emptyPathInput').value.trim()); });
$('btnRescan').onclick = () => scanWorkspace();
$('btnPickLocal').onclick = () => $('hiddenFileInput').click();
$('btnEmptyPick').onclick = () => $('hiddenFileInput').click();
$('hiddenFileInput').addEventListener('change', (e) => {
  if (e.target.files?.[0]) uploadLocalFile(e.target.files[0]);
  e.target.value = '';
});

$('btnCopySlideText').onclick = async () => {
  if (!state.deck) return;
  const slide = state.deck.slides[state.slideIdx];
  const txt = `# Slide ${slide.index}: ${slide.title}\n\n${slide.searchText || ''}`;
  try {
    await navigator.clipboard.writeText(txt);
    showToast('已复制本页文字与备注');
  } catch {
    showToast('复制失败（剪贴板受限）');
  }
};

// ---------- Windows Export / Copy / Download ----------

function closeExportMenu() {
  $('exportMenu')?.classList.remove('open');
}

async function runWindowsExport(action) {
  closeExportMenu();
  if (!state.deck?.key) return;
  const labels = {
    copy_clipboard: '正在复制到 Windows 剪贴板…',
    save_downloads: '正在保存到 Windows 下载目录…',
    save_desktop: '正在保存到 Windows 桌面…',
    reveal_downloads: '正在保存并打开 Windows 资源管理器…',
  };
  showToast(labels[action] || '正在导出…');
  try {
    const res = await app.callServerTool({
      name: 'export_pptx_to_windows',
      arguments: { key: state.deck.key, action },
    });
    if (res.isError || !res.structuredContent?.ok) {
      showToast(`导出失败: ${res.content?.[0]?.text || '未知错误'}`);
      return;
    }
    const { winPath } = res.structuredContent;
    if (action === 'copy_clipboard') {
      showToast('已复制到 Windows 剪贴板，可在资源管理器 / 微信直接 Ctrl+V');
    } else if (action === 'reveal_downloads') {
      showToast(`已保存并定位: ${winPath}`);
    } else {
      showToast(`已保存到: ${winPath}`);
    }
  } catch (err) {
    showToast(`导出失败: ${err instanceof Error ? err.message : String(err)}`);
  }
}

async function runBrowserDownload() {
  closeExportMenu();
  if (!state.deck?.key) return;
  showToast('正在准备下载…');
  try {
    let filename = state.deck.filename || 'presentation.pptx';
    let b64 = state.currentBlobPayload?.dataBase64 || '';
    const mime = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
    if (!b64) {
      const res = await app.callServerTool({
        name: 'get_pptx_file_blob',
        arguments: { key: state.deck.key },
      });
      if (res.isError || !res.structuredContent?.dataBase64) {
        throw new Error(res.content?.[0]?.text || '无法读取文件数据');
      }
      b64 = res.structuredContent.dataBase64;
      filename = res.structuredContent.filename || filename;
    }

    // Try host-native downloadFile first when supported
    if (app.getHostCapabilities()?.downloadFile) {
      const dl = await app.downloadFile({
        contents: [{
          type: 'resource',
          resource: {
            uri: `file:///${encodeURIComponent(filename)}`,
            mimeType: mime,
            blob: b64,
          },
        }],
      });
      if (!dl?.isError) {
        showToast(`已导出 ${filename}`);
        return;
      }
    }

    // Fallback to standard browser blob download
    const bin = atob(b64);
    const arr = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) arr[i] = bin.charCodeAt(i);
    const url = URL.createObjectURL(new Blob([arr], { type: mime }));
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 5000);
    showToast(`已开始下载 ${filename}`);
  } catch (err) {
    showToast(`下载失败: ${err instanceof Error ? err.message : String(err)}`);
  }
}

$('btnCopyWin').onclick = () => runWindowsExport('copy_clipboard');
$('btnExportMenu').onclick = (e) => {
  e.stopPropagation();
  $('exportMenu').classList.toggle('open');
};
$('actCopyWinClip').onclick = () => runWindowsExport('copy_clipboard');
$('actSaveDownloads').onclick = () => runWindowsExport('save_downloads');
$('actSaveDesktop').onclick = () => runWindowsExport('save_desktop');
$('actRevealExplorer').onclick = () => runWindowsExport('reveal_downloads');
$('actBrowserDownload').onclick = () => runBrowserDownload();
window.addEventListener('click', (e) => {
  if (!e.target?.closest?.('.dropdown-wrap')) closeExportMenu();
});

// ---------- Visual Element & Region Annotation Engine ----------

let annoUid = 1;

function pxToIn(px) {
  return (px / 96).toFixed(2);
}

function describeElementType(el) {
  if (!el) return '元素';
  if (el.type === 'image') return '图片';
  if (el.type === 'table') return '表格';
  if (el.type === 'chart') return '图表';
  if (el.type === 'line') return '连接线/线条';
  if (el.text?.plainText && (!el.fill || el.fill.type === 'none') && !el.line) return '文本框';
  const prstNames = {
    rect: '矩形', roundRect: '圆角卡片', ellipse: '椭圆/圆',
    rightArrow: '右箭头', leftArrow: '左箭头', downArrow: '下箭头', upArrow: '上箭头',
    chevron: '燕尾箭头', diamond: '菱形', triangle: '三角形',
  };
  return prstNames[el.prst] || (el.text?.plainText ? '文本形状' : '形状');
}

function getElementQuote(el) {
  if (!el) return '';
  if (el.type === 'shape' && el.text?.plainText) {
    return el.text.plainText.replace(/\s+/g, ' ').trim().slice(0, 140);
  }
  if (el.type === 'table') {
    const cells = [];
    for (const r of (el.rows || []).slice(0, 3)) {
      const rowTxt = (r.cells || []).map((c) => c.text?.plainText?.replace(/\s+/g, ' ').trim()).filter(Boolean).join(' | ');
      if (rowTxt) cells.push(rowTxt);
    }
    return cells.join(' / ').slice(0, 140);
  }
  if (el.type === 'chart') {
    return el.chart?.title ? `图表: ${el.chart.title}` : `图表 (${el.chart?.kind || 'chart'})`;
  }
  if (el.type === 'image') return `图片 (${el.media || 'image'})`;
  return '';
}

function pickElementAt(slide, sx, sy, deck) {
  const elems = slide.elements || [];
  const slideArea = Math.max(1, deck.width * deck.height);
  const hits = [];
  for (let i = elems.length - 1; i >= 0; i--) {
    const el = elems[i];
    const pad = el.type === 'line' ? 8 : 2;
    const x1 = el.x - pad, y1 = el.y - pad;
    const x2 = el.x + Math.max(4, el.w) + pad, y2 = el.y + Math.max(4, el.h) + pad;
    if (sx >= x1 && sx <= x2 && sy >= y1 && sy <= y2) {
      const area = Math.max(1, el.w * el.h);
      hits.push({ el, idx: i, area, isBg: area > slideArea * 0.65 });
    }
  }
  if (!hits.length) return null;
  const nonBg = hits.filter((h) => !h.isBg);
  const pool = nonBg.length ? nonBg : hits;
  // Prefer smaller/specific foreground elements (e.g., textbox sitting over a larger card)
  pool.sort((a, b) => {
    const aHasText = Boolean(a.el.text?.plainText || a.el.type === 'table' || a.el.type === 'chart');
    const bHasText = Boolean(b.el.text?.plainText || b.el.type === 'table' || b.el.type === 'chart');
    if (a.area < b.area * 0.6) return -1;
    if (b.area < a.area * 0.6) return 1;
    if (aHasText !== bHasText) return aHasText ? -1 : 1;
    return b.idx - a.idx;
  });
  return pool[0];
}

function findElementsInRegion(slide, box) {
  const out = [];
  for (const el of slide.elements || []) {
    const ix1 = Math.max(box.x, el.x);
    const iy1 = Math.max(box.y, el.y);
    const ix2 = Math.min(box.x + box.w, el.x + el.w);
    const iy2 = Math.min(box.y + box.h, el.y + el.h);
    if (ix2 > ix1 && iy2 > iy1) {
      const label = el.shapeName || describeElementType(el);
      const q = getElementQuote(el);
      out.push(q ? `${label}("${q.slice(0, 28)}")` : label);
    }
  }
  return out.slice(0, 8);
}

function openAnnoPopover(target, clientX, clientY, existingAnno = null) {
  state.draftTarget = target;
  state.editingAnnoId = existingAnno ? existingAnno.id : null;
  const pop = $('annoPopover');
  const title = target.kind === 'element'
    ? `第 ${target.slideIndex} 页 · ${target.elemType}${target.shapeName ? ` (${target.shapeName})` : ''}`
    : `第 ${target.slideIndex} 页 · 框选区域`;
  $('annoPopTitle').textContent = existingAnno ? `编辑批注 — ${title}` : title;

  const posStr = `位置: (${pxToIn(target.box.x)}", ${pxToIn(target.box.y)}", ${pxToIn(target.box.w)}" × ${pxToIn(target.box.h)}")`;
  const detail = target.quote
    ? `原文: ${target.quote}\n${posStr}`
    : (target.coveredNames?.length ? `覆盖元素: ${target.coveredNames.join('、')}\n${posStr}` : posStr);
  $('annoPopMeta').textContent = detail;

  const input = $('annoPopInput');
  input.value = existingAnno ? existingAnno.comment : '';
  $('btnAnnoPopSave').textContent = existingAnno ? '更新批注' : '加入批注';

  pop.classList.add('open');
  const pw = 320, ph = 250;
  const left = Math.max(12, Math.min(window.innerWidth - pw - 12, clientX + 12));
  const top = Math.max(48, Math.min(window.innerHeight - ph - 12, clientY + 12));
  pop.style.left = `${left}px`;
  pop.style.top = `${top}px`;
  setTimeout(() => input.focus(), 10);
}

function closeAnnoPopover() {
  $('annoPopover').classList.remove('open');
  state.draftTarget = null;
  state.editingAnnoId = null;
}

function saveCurrentPopoverAnno() {
  const comment = $('annoPopInput').value.trim();
  if (!comment) {
    showToast('请输入修改建议');
    $('annoPopInput').focus();
    return null;
  }
  if (!state.draftTarget) return null;

  let saved;
  if (state.editingAnnoId) {
    saved = state.annotations.find((a) => a.id === state.editingAnnoId);
    if (saved) saved.comment = comment;
  } else {
    saved = {
      id: `anno_${annoUid++}`,
      ...state.draftTarget,
      comment,
    };
    state.annotations.push(saved);
  }
  state.activeAnnoId = saved?.id || null;
  state.annoDrawerOpen = true;
  closeAnnoPopover();
  renderStage();
  return saved;
}

function buildAnnotationsPrompt(items) {
  if (!items.length || !state.deck) return '';
  const deckLoc = state.deck.sourceKind === 'path' && state.deck.path
    ? `\`${state.deck.filename}\`（路径：\`${state.deck.path}\`）`
    : `\`${state.deck.filename}\``;

  const lines = [
    `请根据以下 PPTX 可视化批注修改演示文稿 ${deckLoc}（画布尺寸 ${pxToIn(state.deck.width)}" × ${pxToIn(state.deck.height)}"），修改完成后保存并刷新预览：`,
    '',
  ];

  items.forEach((a, idx) => {
    const idTag = a.shapeId ? ` id=${a.shapeId}` : '';
    const nameTag = a.shapeName ? ` \`${a.shapeName}\`` : '';
    const header = a.kind === 'element'
      ? `${idx + 1}. **[第 ${a.slideIndex} 页 · ${a.elemType}${nameTag}${idTag ? ` (${idTag.trim()})` : ''}]**`
      : `${idx + 1}. **[第 ${a.slideIndex} 页 · 框选区域]**`;
    lines.push(header);
    lines.push(`   - 坐标(英寸)：\`left=${pxToIn(a.box.x)}", top=${pxToIn(a.box.y)}", width=${pxToIn(a.box.w)}", height=${pxToIn(a.box.h)}"\``);
    if (a.quote) {
      lines.push(`   - 原内容：\`${a.quote}\``);
    } else if (a.coveredNames?.length) {
      lines.push(`   - 区域内元素：${a.coveredNames.join('、')}`);
    }
    lines.push(`   - **修改建议**：${a.comment}`);
    lines.push('');
  });

  return lines.join('\n').trim();
}

async function copyPromptToClipboard(text, successMsg = '已复制批注修改指令，可直接粘贴发送给 Agent') {
  try {
    await navigator.clipboard.writeText(text);
    showToast(successMsg);
    return true;
  } catch {
    showToast('剪贴板受限，请手动复制');
    return false;
  }
}

async function dispatchAnnotationsToAgent(items, mode = 'send') {
  const prompt = buildAnnotationsPrompt(items);
  if (!prompt) return;

  if (mode === 'copy') {
    await copyPromptToClipboard(prompt);
    return;
  }

  if (mode === 'attach') {
    try {
      await app.updateModelContext({ content: [{ type: 'text', text: prompt }] });
      showToast(`已将 ${items.length} 条批注附加到对话输入框上下文`);
      return;
    } catch {
      await copyPromptToClipboard(prompt, '当前视图不支持上下文附加，已改为复制到剪贴板');
      return;
    }
  }

  try {
    const res = await app.sendMessage({ role: 'user', content: [{ type: 'text', text: prompt }] });
    if (res?.isError) throw new Error('Host declined message');
    showToast(`已将 ${items.length} 条批注发送给 Agent 执行修改`);
  } catch {
    await copyPromptToClipboard(prompt, '当前视图不支持直发消息，已复制批注指令到剪贴板');
  }
}

function renderAnnoDrawer() {
  const count = state.annotations.length;
  $('annoDrawerCount').textContent = String(count);
  $('annoCount').textContent = count ? String(count) : '';
  $('btnSendAnnos').disabled = count === 0;
  $('btnAttachAnnos').disabled = count === 0;
  $('btnCopyAnnos').disabled = count === 0;

  if (state.hostCaps) {
    $('btnSendAnnos').style.display = state.hostCaps.message ? '' : 'none';
    $('btnAttachAnnos').style.display = state.hostCaps.updateModelContext ? '' : 'none';
  }

  const list = $('annoList');
  list.innerHTML = '';
  if (!count) {
    list.innerHTML = '<div style="color:var(--muted); font-size:12px; padding:18px 8px; text-align:center; line-height:1.6;">开启左上角「✏️ 标注」后，点击幻灯片任意元素或拖拽框选区域即可添加修改建议。</div>';
    return;
  }

  state.annotations.forEach((a, i) => {
    const card = document.createElement('div');
    card.className = 'anno-item' + (a.id === state.activeAnnoId ? ' active' : '');
    const title = a.kind === 'element'
      ? `P${a.slideIndex} · ${a.shapeName || a.elemType}`
      : `P${a.slideIndex} · 框选区域`;
    card.innerHTML = `
      <div class="anno-item-top">
        <span class="anno-item-num">${i + 1}</span>
        <span class="anno-item-loc" title="${escapeHtml(title)}">${escapeHtml(title)}</span>
        <button class="anno-item-del" title="删除此条">✕</button>
      </div>
      ${a.quote ? `<div class="anno-item-quote" title="${escapeHtml(a.quote)}">“${escapeHtml(a.quote)}”</div>` : ''}
      <div class="anno-item-comment">${escapeHtml(a.comment)}</div>
    `;
    card.onclick = (e) => {
      if (e.target.closest('.anno-item-del')) return;
      state.activeAnnoId = a.id;
      state.gridMode = false;
      goToSlide(a.slideIndex - 1);
    };
    card.ondblclick = (e) => {
      if (e.target.closest('.anno-item-del')) return;
      state.activeAnnoId = a.id;
      goToSlide(a.slideIndex - 1);
      openAnnoPopover(a, e.clientX, e.clientY, a);
    };
    card.querySelector('.anno-item-del').onclick = (e) => {
      e.stopPropagation();
      state.annotations = state.annotations.filter((x) => x.id !== a.id);
      if (state.activeAnnoId === a.id) state.activeAnnoId = null;
      renderStage();
    };
    list.appendChild(card);
  });
}

function mountAnnotationOverlay(shell, slide, deck, scale) {
  const overlay = document.createElement('div');
  overlay.className = 'annotate-overlay' + (state.annotateMode ? ' interactive' : '');

  // Render existing annotation pins for this slide
  state.annotations.forEach((a, idx) => {
    if (a.slideIndex !== slide.index) return;
    const pin = document.createElement('div');
    pin.className = 'anno-pin-box' + (a.id === state.activeAnnoId ? ' active' : '');
    pin.style.left = `${a.box.x * scale}px`;
    pin.style.top = `${a.box.y * scale}px`;
    pin.style.width = `${Math.max(14, a.box.w * scale)}px`;
    pin.style.height = `${Math.max(14, a.box.h * scale)}px`;
    pin.title = `#${idx + 1}: ${a.comment}（点击编辑）`;
    const badge = document.createElement('div');
    badge.className = 'anno-pin-badge';
    badge.textContent = String(idx + 1);
    pin.appendChild(badge);
    pin.onclick = (e) => {
      e.stopPropagation();
      state.activeAnnoId = a.id;
      state.annoDrawerOpen = true;
      updateToolbar();
      renderAnnoDrawer();
      openAnnoPopover(a, e.clientX, e.clientY, a);
    };
    overlay.appendChild(pin);
  });

  if (state.annotateMode) {
    const hoverBox = document.createElement('div');
    hoverBox.className = 'anno-hover-box';
    const hoverTag = document.createElement('div');
    hoverTag.className = 'anno-hover-tag';
    hoverBox.appendChild(hoverTag);
    overlay.appendChild(hoverBox);

    const dragBox = document.createElement('div');
    dragBox.className = 'anno-drag-box';
    overlay.appendChild(dragBox);

    let dragging = false;
    let startClientX = 0, startClientY = 0;
    let startSX = 0, startSY = 0;
    let curSX = 0, curSY = 0;
    let isRegionDrag = false;
    let hoveredHit = null;

    function clientToSlide(cx, cy) {
      const rect = overlay.getBoundingClientRect();
      return {
        sx: Math.max(0, Math.min(deck.width, (cx - rect.left) / scale)),
        sy: Math.max(0, Math.min(deck.height, (cy - rect.top) / scale)),
      };
    }

    overlay.addEventListener('pointermove', (e) => {
      const { sx, sy } = clientToSlide(e.clientX, e.clientY);
      if (dragging) {
        curSX = sx;
        curSY = sy;
        const dist = Math.hypot(e.clientX - startClientX, e.clientY - startClientY);
        if (dist >= 8) {
          isRegionDrag = true;
          hoverBox.style.display = 'none';
          const rx = Math.min(startSX, curSX);
          const ry = Math.min(startSY, curSY);
          const rw = Math.abs(curSX - startSX);
          const rh = Math.abs(curSY - startSY);
          dragBox.style.display = 'block';
          dragBox.style.left = `${rx * scale}px`;
          dragBox.style.top = `${ry * scale}px`;
          dragBox.style.width = `${rw * scale}px`;
          dragBox.style.height = `${rh * scale}px`;
        }
        return;
      }

      const hit = pickElementAt(slide, sx, sy, deck);
      hoveredHit = hit;
      if (hit) {
        const el = hit.el;
        hoverBox.style.display = 'block';
        hoverBox.style.left = `${el.x * scale}px`;
        hoverBox.style.top = `${el.y * scale}px`;
        hoverBox.style.width = `${Math.max(8, el.w * scale)}px`;
        hoverBox.style.height = `${Math.max(8, el.h * scale)}px`;
        const q = getElementQuote(el);
        const typeName = describeElementType(el);
        hoverTag.textContent = q
          ? `${typeName}${el.shapeName ? ` · ${el.shapeName}` : ''} · "${q.slice(0, 24)}"`
          : `${typeName}${el.shapeName ? ` · ${el.shapeName}` : ''}`;
      } else {
        hoverBox.style.display = 'none';
      }
    });

    overlay.addEventListener('pointerleave', () => {
      if (!dragging) hoverBox.style.display = 'none';
    });

    overlay.addEventListener('pointerdown', (e) => {
      if (e.button !== 0 || e.target.closest('.anno-pin-box')) return;
      e.preventDefault();
      dragging = true;
      isRegionDrag = false;
      startClientX = e.clientX;
      startClientY = e.clientY;
      const pt = clientToSlide(e.clientX, e.clientY);
      startSX = curSX = pt.sx;
      startSY = curSY = pt.sy;
      overlay.setPointerCapture?.(e.pointerId);
    });

    overlay.addEventListener('pointerup', (e) => {
      if (!dragging) return;
      dragging = false;
      dragBox.style.display = 'none';
      try { overlay.releasePointerCapture?.(e.pointerId); } catch {}

      if (isRegionDrag) {
        const box = {
          x: Math.min(startSX, curSX),
          y: Math.min(startSY, curSY),
          w: Math.max(16, Math.abs(curSX - startSX)),
          h: Math.max(16, Math.abs(curSY - startSY)),
        };
        openAnnoPopover({
          slideIndex: slide.index,
          kind: 'region',
          box,
          coveredNames: findElementsInRegion(slide, box),
        }, e.clientX, e.clientY);
        return;
      }

      const pt = clientToSlide(e.clientX, e.clientY);
      const hit = hoveredHit || pickElementAt(slide, pt.sx, pt.sy, deck);
      if (hit) {
        const el = hit.el;
        openAnnoPopover({
          slideIndex: slide.index,
          kind: 'element',
          box: { x: el.x, y: el.y, w: Math.max(12, el.w), h: Math.max(12, el.h) },
          shapeId: el.shapeId || '',
          shapeName: el.shapeName || '',
          elemType: describeElementType(el),
          prst: el.prst || '',
          quote: getElementQuote(el),
        }, e.clientX, e.clientY);
      } else {
        const box = {
          x: Math.max(0, pt.sx - 45),
          y: Math.max(0, pt.sy - 28),
          w: 90,
          h: 56,
        };
        openAnnoPopover({
          slideIndex: slide.index,
          kind: 'region',
          box,
          coveredNames: [],
        }, e.clientX, e.clientY);
      }
    });
  }

  shell.appendChild(overlay);
}

function toggleAnnotateMode(force) {
  state.annotateMode = force !== undefined ? force : !state.annotateMode;
  if (state.annotateMode) {
    state.gridMode = false;
    state.annoDrawerOpen = true;
  } else {
    closeAnnoPopover();
  }
  renderStage();
}

$('btnAnnotate').onclick = () => toggleAnnotateMode();
$('btnExitAnnotate').onclick = () => toggleAnnotateMode(false);
$('btnToggleAnnoDrawer').onclick = () => {
  state.annoDrawerOpen = !state.annoDrawerOpen;
  updateToolbar();
  setTimeout(renderStage, 20);
};
$('btnCloseAnnoDrawer').onclick = () => {
  state.annoDrawerOpen = false;
  updateToolbar();
  setTimeout(renderStage, 20);
};
$('btnClearAnnos').onclick = () => {
  state.annotations = [];
  state.activeAnnoId = null;
  renderStage();
  showToast('已清空所有批注');
};

$('btnAnnoPopClose').onclick = () => closeAnnoPopover();
$('btnAnnoPopCancel').onclick = () => closeAnnoPopover();
$('btnAnnoPopSave').onclick = () => {
  const saved = saveCurrentPopoverAnno();
  if (saved) showToast(`已加入批注（共 ${state.annotations.length} 条）`);
};
$('btnAnnoPopSendNow').onclick = async () => {
  const saved = saveCurrentPopoverAnno();
  if (saved) await dispatchAnnotationsToAgent([saved], 'send');
};
$('annoPopInput').addEventListener('keydown', (e) => {
  if ((e.ctrlKey || e.metaKey) && e.key === 'Enter') {
    e.preventDefault();
    const saved = saveCurrentPopoverAnno();
    if (saved) showToast(`已加入批注（共 ${state.annotations.length} 条）`);
  } else if (e.key === 'Escape') {
    closeAnnoPopover();
  }
});
$('annoChips').addEventListener('click', (e) => {
  const chip = e.target.closest('.anno-chip');
  if (!chip) return;
  const inp = $('annoPopInput');
  const txt = chip.dataset.text || '';
  inp.value = inp.value.trim() ? `${inp.value.trim()}；${txt}` : txt;
  inp.focus();
});

$('btnSendAnnos').onclick = () => dispatchAnnotationsToAgent(state.annotations, 'send');
$('btnAttachAnnos').onclick = () => dispatchAnnotationsToAgent(state.annotations, 'attach');
$('btnCopyAnnos').onclick = () => dispatchAnnotationsToAgent(state.annotations, 'copy');

window.addEventListener('keydown', (e) => {
  const tag = e.target?.tagName || '';
  if (tag === 'INPUT' || tag === 'TEXTAREA') return;
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'f') {
    e.preventDefault();
    $('searchBar').classList.add('open');
    $('searchInput').focus();
    return;
  }
  if (!state.deck) return;
  if (e.key === 'ArrowRight' || e.key === 'PageDown' || e.key === ' ') { e.preventDefault(); goToSlide(state.slideIdx + 1); }
  else if (e.key === 'ArrowLeft' || e.key === 'PageUp') { e.preventDefault(); goToSlide(state.slideIdx - 1); }
  else if (e.key === 'Home') { e.preventDefault(); goToSlide(0); }
  else if (e.key === 'End') { e.preventDefault(); goToSlide(state.deck.slides.length - 1); }
  else if (e.key === 'g' || e.key === 'G') { state.gridMode = !state.gridMode; renderStage(); }
  else if (e.key === 'a' || e.key === 'A') { toggleAnnotateMode(); }
  else if (e.key === 'n' || e.key === 'N') { $('btnNotes').click(); }
  else if (e.key === 'f' || e.key === 'F') { setFullscreen(!state.fullscreen); }
  else if (e.key === 'Escape') {
    if ($('annoPopover').classList.contains('open')) closeAnnoPopover();
    else if (state.annotateMode) toggleAnnotateMode(false);
    else if (state.fullscreen) setFullscreen(false);
  }
  else if (e.key === '0') { state.zoomMode = 'fit'; renderStage(); }
  else if (e.key === '+' || e.key === '=') { $('btnZoomIn').click(); }
  else if (e.key === '-') { $('btnZoomOut').click(); }
});

let dragDepth = 0;
window.addEventListener('dragenter', (e) => { e.preventDefault(); dragDepth++; $('dropOverlay').classList.add('active'); });
window.addEventListener('dragover', (e) => e.preventDefault());
window.addEventListener('dragleave', () => { dragDepth = Math.max(0, dragDepth - 1); if (dragDepth === 0) $('dropOverlay').classList.remove('active'); });
window.addEventListener('drop', (e) => {
  e.preventDefault();
  dragDepth = 0;
  $('dropOverlay').classList.remove('active');
  const file = e.dataTransfer?.files?.[0];
  if (file) uploadLocalFile(file);
});

const ro = new ResizeObserver(() => {
  if (state.deck && !state.gridMode && state.zoomMode === 'fit') renderStage();
});
ro.observe($('stage'));

// ---------- MCP Apps Lifecycle ----------

function applyTheme(ctx) {
  if (!ctx) return;
  if (ctx.theme) applyDocumentTheme(ctx.theme);
  if (ctx.styles?.variables) applyHostStyleVariables(ctx.styles.variables);
}

let handledInputKey = '';

function handlePayload(payload) {
  if (!payload || typeof payload !== 'object') return;
  if (payload.hasLibreOffice !== undefined) state.hasLibreOffice = Boolean(payload.hasLibreOffice);

  // Case A: Custom file viewer entrypoint (host passes { file: { name, resourceUri } })
  if (payload.file?.resourceUri) {
    const key = `file:${payload.file.resourceUri}`;
    if (handledInputKey === key) return;
    handledInputKey = key;
    openFromResourceUri(payload.file.name, payload.file.resourceUri);
    return;
  }

  // Case B: Agent called preview_pptx({ path, slide })
  if (payload.path) {
    const key = `path:${payload.path}:${payload.targetSlide || payload.slide || 1}`;
    if (handledInputKey === key) return;
    handledInputKey = key;
    openByPath(payload.path, { targetSlide: payload.targetSlide || payload.slide || 1 });
    return;
  }

  // Case C: Manual launch with {} from sidebar / "+" menu
  if (!state.deck) {
    scanWorkspace(payload.cwd ? [payload.cwd] : []);
  }
}

app.ontoolinput = ({ arguments: args }) => {
  if (args?.file?.resourceUri) {
    handlePayload({ file: args.file });
  } else if (args?.path) {
    handlePayload({ path: args.path, slide: args.slide });
  }
};

app.ontoolresult = (result) => {
  if (result?.structuredContent) {
    handlePayload(result.structuredContent);
  }
};

app.onhostcontextchanged = (ctx) => applyTheme(ctx);

async function bootstrap() {
  updateToolbar();
  try {
    await app.connect();
    state.hostCaps = app.getHostCapabilities() || {};
    resolveConnected();
    applyTheme(app.getHostContext());
    renderAnnoDrawer();
    setInterval(pollDiskChange, 2500);
    window.addEventListener('focus', () => { void pollDiskChange(); });
    document.addEventListener?.('visibilitychange', () => {
      if (!document.hidden) void pollDiskChange();
    });
  } catch (err) {
    showErrorState(`MCP App 初始化失败: ${err instanceof Error ? err.message : String(err)}`);
  }
}

bootstrap();
