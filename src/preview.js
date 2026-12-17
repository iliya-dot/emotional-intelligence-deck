// رندر پیش‌نمایش از مدلِ مشترک؛ همان واحدی که PPTX استفاده می‌کند (اینچ)
import { buildView, THEME } from './layout.js';

const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));

function cssColor(c, opacity) {
  if (!c || c === 'none') return 'transparent';
  const h = c.replace('#', '');
  if (h.length === 8) {
    const a = parseInt(h.slice(6, 8), 16) / 255;
    return `rgba(${parseInt(h.slice(0, 2), 16)},${parseInt(h.slice(2, 4), 16)},${parseInt(h.slice(4, 6), 16)},${a.toFixed(3)})`;
  }
  if (opacity != null) {
    return `rgba(${parseInt(h.slice(0, 2), 16)},${parseInt(h.slice(2, 4), 16)},${parseInt(h.slice(4, 6), 16)},${(opacity / 100).toFixed(3)})`;
  }
  return '#' + h;
}

const box = (it) => `left:calc(var(--u) * ${it.x});top:calc(var(--u) * ${it.y});width:calc(var(--u) * ${it.w});height:calc(var(--u) * ${it.h})`;
const editAttrs = (it) => (it.edit ? ` data-edit="${it.edit}"` : '');

function renderItem(it) {
  switch (it.kind) {
    case 'shape': {
      const r = it.shape === 'ellipse' ? '50%' : (it.radius ? `calc(var(--u) * ${it.radius})` : '0');
      const bg = it.fill ? cssColor(it.fill, it.fillOpacity) : 'transparent';
      const bd = it.line ? `calc(var(--u) * ${(it.lineWidth || 1) / 72}) solid ${cssColor(it.line, it.lineOpacity)}` : 'none';
      return `<div class="el" style="${box(it)};background:${bg};border:${bd};border-radius:${r}"></div>`;
    }

    case 'rect': {
      const r = it.radius ? `calc(var(--u) * ${it.radius})` : '0';
      const bg = it.fill && it.fill !== 'none' ? cssColor(it.fill) : 'transparent';
      const bd = it.line ? `calc(var(--u) * ${0.75 / 72}) solid ${cssColor(it.line)}` : 'none';
      return `<div class="el" style="${box(it)};background:${bg};border:${bd};border-radius:${r}"></div>`;
    }

    case 'circle': {
      return `<div class="el circle"${editAttrs(it)} style="${box(it)};background:${cssColor(it.fill)};color:${cssColor(it.color)};font-size:calc(var(--u) * ${(it.size || 12) / 72})">${esc(it.text)}</div>`;
    }

    case 'pill': {
      const bg = cssColor(it.fill);
      const bd = it.line ? `calc(var(--u) * ${0.75 / 72}) solid ${cssColor(it.line)}` : 'none';
      return `<div class="el circle"${editAttrs(it)} style="${box(it)};background:${bg};border:${bd};color:${cssColor(it.color)};font-size:calc(var(--u) * ${11.5 / 72});font-weight:400">${esc(it.text)}</div>`;
    }

    case 'text': {
      const v = it.valign === 'middle' ? 'mid' : it.valign === 'bottom' ? 'bot' : '';
      const align = it.align || 'right';
      const inner = it.runs
        ? it.runs.map((r) => (r.b ? `<b style="color:${cssColor(r.c)}">${esc(r.t)}</b>` : `<span style="color:${cssColor(r.c)}">${esc(r.t)}</span>`)).join('')
        : esc(it.text);
      const color = it.runs ? '' : `color:${cssColor(it.color)};`;
      return `<div class="el tx ${v}"${editAttrs(it)} style="${box(it)};${color}font-size:calc(var(--u) * ${(it.size || 12) / 72});font-weight:${it.bold ? 800 : 400};line-height:1.5;text-align:${align};direction:rtl"><span style="display:block">${inner}</span></div>`;
    }
    default:
      return '';
  }
}

export function renderSlide(slide, index, { mini = false } = {}) {
  const view = buildView(slide, index);
  // زمینه از همان مدلی خوانده می‌شود که فایل‌های PPTX و PDF از آن ساخته می‌شوند
  const [s0, s1, s2] = view.bg.stops.map(([, c]) => `#${c}`);
  const bg = view.dark
    ? `radial-gradient(ellipse at 18% 18%,#${view.bg.glow} 0,transparent 38%),linear-gradient(${view.bg.angle}deg,${s0},${s1} 65%,${s2})`
    : `linear-gradient(${view.bg.angle}deg,${s0},${s1})`;
  const items = view.items.map(renderItem).join('');
  const footColor = view.dark ? 'rgba(255,255,255,.5)' : cssColor(THEME.muted);
  const foot = `
    <div class="ft" style="left:calc(var(--u) * 8.9);top:calc(var(--u) * 6.95);width:calc(var(--u) * 1.2);height:calc(var(--u) * .3);justify-content:center;color:${footColor}">${esc(view.footerRight)}</div>
    <div class="ft" style="left:calc(var(--u) * 3.2);top:calc(var(--u) * 6.95);width:calc(var(--u) * 5.5);height:calc(var(--u) * .3);justify-content:flex-start;color:${footColor}">${esc(view.footerLeft)}</div>`;

  return `<div class="slide ${mini ? 'mini' : ''} ${index === 0 ? '' : ''}" data-i="${index}" style="background:${bg}">
    <div class="layer">${items}${foot}</div>
  </div>`;
}
