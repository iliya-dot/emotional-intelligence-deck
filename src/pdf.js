// ساخت فایل PDF از همان مدلِ چیدمانی که پیش‌نمایش و فایل PPTX از آن ساخته
// می‌شوند؛ بنابراین هر سه خروجی یک چیدمان و یک رنگ‌بندی دارند.
import { buildView, THEME, FONTS, setCount } from './layout.js';
import { slides, META } from './content.js';

const SW = 13.333;
const SH = 7.5;
const DPI = 150; // کیفیت چاپ/نمایش

/* ---------- رنگ ---------- */

function rgba(c, opacity) {
  if (!c || c === 'none') return 'rgba(0,0,0,0)';
  const h = String(c).replace('#', '');
  const r = parseInt(h.slice(0, 2), 16);
  const g = parseInt(h.slice(2, 4), 16);
  const b = parseInt(h.slice(4, 6), 16);
  if (h.length === 8) {
    const a = parseInt(h.slice(6, 8), 16) / 255;
    return `rgba(${r},${g},${b},${a})`;
  }
  const a = opacity != null ? opacity / 100 : 1;
  return `rgba(${r},${g},${b},${a})`;
}

/* ---------- زمینه ---------- */

function linearGradient(ctx, w, h, angleDeg, stops) {
  const rad = (angleDeg * Math.PI) / 180;
  const dx = Math.sin(rad);
  const dy = -Math.cos(rad);
  const len = Math.abs(w * dx) + Math.abs(h * dy);
  const cx = w / 2;
  const cy = h / 2;
  const g = ctx.createLinearGradient(cx - (dx * len) / 2, cy - (dy * len) / 2, cx + (dx * len) / 2, cy + (dy * len) / 2);
  stops.forEach(([pos, color]) => g.addColorStop(pos, color));
  return g;
}

function drawBackground(ctx, view, w, h) {
  const stops = view.bg.stops.map(([pos, c]) => [pos, `#${c}`]);
  ctx.fillStyle = linearGradient(ctx, w, h, view.bg.angle, stops);
  ctx.fillRect(0, 0, w, h);

  if (view.dark) {
    const gx = w * 0.18;
    const gy = h * 0.18;
    const gr = Math.max(w, h) * 0.38;
    const glow = ctx.createRadialGradient(gx, gy, 0, gx, gy, gr);
    glow.addColorStop(0, `#${view.bg.glow}`);
    glow.addColorStop(1, 'rgba(0,0,0,0)');
    ctx.fillStyle = glow;
    ctx.fillRect(0, 0, w, h);
  }
}

/* ---------- شکل‌ها ---------- */

function roundRectPath(ctx, x, y, w, h, r) {
  const rr = Math.max(0, Math.min(r, Math.min(w, h) / 2));
  ctx.beginPath();
  if (rr <= 0) {
    ctx.rect(x, y, w, h);
    return;
  }
  ctx.moveTo(x + rr, y);
  ctx.lineTo(x + w - rr, y);
  ctx.arcTo(x + w, y, x + w, y + rr, rr);
  ctx.lineTo(x + w, y + h - rr);
  ctx.arcTo(x + w, y + h, x + w - rr, y + h, rr);
  ctx.lineTo(x + rr, y + h);
  ctx.arcTo(x, y + h, x, y + h - rr, rr);
  ctx.lineTo(x, y + rr);
  ctx.arcTo(x, y, x + rr, y, rr);
  ctx.closePath();
}

function drawShape(ctx, it, S) {
  const x = it.x * S;
  const y = it.y * S;
  const w = it.w * S;
  const h = it.h * S;

  ctx.save();
  if (it.shape === 'ellipse') {
    ctx.beginPath();
    ctx.ellipse(x + w / 2, y + h / 2, Math.abs(w / 2), Math.abs(h / 2), 0, 0, Math.PI * 2);
  } else {
    roundRectPath(ctx, x, y, w, h, (it.radius || 0) * S);
  }

  if (it.fill && it.fill !== 'none') {
    ctx.fillStyle = rgba(it.fill, it.fillOpacity);
    ctx.fill();
  }
  if (it.line) {
    ctx.strokeStyle = rgba(it.line, it.lineOpacity);
    ctx.lineWidth = ((it.lineWidth || 1) / 72) * S;
    ctx.stroke();
  }
  ctx.restore();
}

function drawCircle(ctx, it, S) {
  const x = it.x * S;
  const y = it.y * S;
  const w = it.w * S;
  const h = it.h * S;

  ctx.save();
  ctx.beginPath();
  ctx.ellipse(x + w / 2, y + h / 2, w / 2, h / 2, 0, 0, Math.PI * 2);
  ctx.fillStyle = rgba(it.fill);
  ctx.fill();
  ctx.restore();

  if (it.text) {
    ctx.save();
    ctx.fillStyle = rgba(it.color);
    ctx.font = `700 ${((it.size || 12) / 72) * S}px ${FONTS.display}`;
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    ctx.direction = 'rtl';
    ctx.fillText(String(it.text), x + w / 2, y + h / 2 + ((it.size || 12) / 72) * S * 0.04);
    ctx.restore();
  }
}

function drawPill(ctx, it, S) {
  const x = it.x * S;
  const y = it.y * S;
  const w = it.w * S;
  const h = it.h * S;

  ctx.save();
  roundRectPath(ctx, x, y, w, h, h / 2);
  if (it.fill && it.fill !== 'none') {
    ctx.fillStyle = rgba(it.fill);
    ctx.fill();
  }
  if (it.line) {
    ctx.strokeStyle = rgba(it.line);
    ctx.lineWidth = (0.75 / 72) * S;
    ctx.stroke();
  }
  ctx.restore();

  ctx.save();
  ctx.fillStyle = rgba(it.color);
  ctx.font = `400 ${(11.5 / 72) * S}px ${FONTS.body}`;
  ctx.textAlign = 'center';
  ctx.textBaseline = 'middle';
  ctx.direction = 'rtl';
  ctx.fillText(String(it.text), x + w / 2, y + h / 2);
  ctx.restore();
}

/* ---------- متن ---------- */

// متن به واژه‌هایی با سبک خودشان شکسته می‌شود تا هم پیچیدن درست باشد و هم
// بخش‌های ضخیم/رنگی در جای خودشان بنشینند.
function tokenize(runs) {
  const toks = [];
  // فاصلهٔ پایانِ یک بخش باید به واژهٔ آغازین بخش بعدی منتقل شود، پس این
  // نشانه بیرون از حلقهٔ بخش‌ها نگه داشته می‌شود.
  let pending = false;
  runs.forEach((r) => {
    const parts = String(r.t ?? '').split(/(\s+)/);
    parts.forEach((p) => {
      if (!p) return;
      if (/^\s+$/.test(p)) {
        pending = true;
        return;
      }
      toks.push({ text: p, bold: !!r.b, color: r.c, spaceBefore: pending });
      pending = false;
    });
  });
  return toks;
}

function fontFor(tok, sizePx) {
  return `${tok.bold ? 700 : 400} ${sizePx}px ${FONTS.body}`;
}

function wrapTokens(ctx, toks, maxWidth, sizePx) {
  const lines = [];
  let line = [];
  let width = 0;
  const spaceW = ctx.measureText(' ').width;

  toks.forEach((tok) => {
    ctx.font = fontFor(tok, sizePx);
    const w = ctx.measureText(tok.text).width;
    const add = (line.length && tok.spaceBefore ? spaceW : 0) + w;
    if (line.length && width + add > maxWidth) {
      lines.push({ toks: line, width });
      line = [tok];
      width = w;
    } else {
      line.push(tok);
      width += add;
    }
  });
  if (line.length) lines.push({ toks: line, width });
  return lines;
}

// آیا این خط متن فارسی/عربی است؟ (برای انتخاب جهت رسم)
const isRTL = (toks) => toks.some((t) => /[\u0600-\u06FF]/.test(t.text));

function drawLine(ctx, toks, lineWidth, rightEdge, baseline, sizePx) {
  const spaceW = ctx.measureText(' ').width;

  if (!isRTL(toks)) {
    // متن لاتین: از چپ به راست، بدون معکوس‌شدن ترتیب واژه‌ها
    let x = rightEdge - lineWidth;
    toks.forEach((tok, i) => {
      ctx.font = fontFor(tok, sizePx);
      if (i > 0 && tok.spaceBefore) x += spaceW;
      ctx.fillStyle = rgba(tok.color);
      ctx.textAlign = 'left';
      ctx.direction = 'ltr';
      ctx.fillText(tok.text, x, baseline);
      x += ctx.measureText(tok.text).width;
    });
    return;
  }

  let x = rightEdge;
  toks.forEach((tok, i) => {
    ctx.font = fontFor(tok, sizePx);
    if (i > 0 && tok.spaceBefore) x -= spaceW;
    ctx.fillStyle = rgba(tok.color);
    ctx.textAlign = 'right';
    ctx.direction = 'rtl';
    ctx.fillText(tok.text, x, baseline);
    x -= ctx.measureText(tok.text).width;
  });
}

function drawText(ctx, it, S) {
  const sizePx = ((it.size || 12) / 72) * S;
  const x = it.x * S;
  const y = it.y * S;
  const w = it.w * S;
  const h = it.h * S;

  const runs = it.runs || [{ t: it.text, b: it.bold, c: it.color }];
  const toks = tokenize(runs);
  if (!toks.length) return;

  ctx.save();
  ctx.font = fontFor(toks[0], sizePx);
  const lineHeight = sizePx * 1.5;
  const lines = wrapTokens(ctx, toks, w, sizePx);
  const total = lines.length * lineHeight;

  let top = y;
  if (it.valign === 'middle') top = y + (h - total) / 2;
  else if (it.valign === 'bottom') top = y + h - total;

  lines.forEach((ln, i) => {
    const baseline = top + i * lineHeight + lineHeight / 2 + sizePx * 0.36;
    // خط لاتین از چپ چیده می‌شود، خط فارسی از راست
    const rtl = isRTL(ln.toks);
    let rightEdge;
    if (it.align === 'center') rightEdge = x + w / 2 + ln.width / 2;
    else if (it.align === 'left') rightEdge = x + ln.width;
    else if (!rtl) rightEdge = x + ln.width;
    else rightEdge = x + w;
    drawLine(ctx, ln.toks, ln.width, rightEdge, baseline, sizePx);
  });

  ctx.restore();
}

/* ---------- پابرگ ---------- */

function drawFooters(ctx, view, S) {
  const sizePx = (9 / 72) * S;
  const color = view.dark ? 'rgba(168,188,198,1)' : rgba(THEME.muted);

  ctx.save();
  ctx.font = `400 ${sizePx}px ${FONTS.body}`;
  ctx.textBaseline = 'middle';
  ctx.direction = 'rtl';
  ctx.fillStyle = color;

  // شمارهٔ اسلاید: کادر ۸٫۹ تا ۱۰٫۱ اینچ، وسط‌چین. جهت LTR تا ترتیب
  // «۳ / ۲۱» جابه‌جا نشود.
  ctx.direction = 'ltr';
  ctx.textAlign = 'center';
  ctx.fillText(view.footerRight, (8.9 + 0.6) * S, 7.1 * S);

  // عنوان پایین: کادر ۳٫۲ تا ۸٫۷ اینچ، راست‌چین
  ctx.direction = 'rtl';
  ctx.textAlign = 'right';
  ctx.fillText(view.footerLeft, 8.7 * S, 7.1 * S);

  ctx.restore();
}

/* ---------- رندر یک اسلاید ---------- */

export function renderSlideCanvas(slide, index) {
  const S = DPI;
  const canvas = document.createElement('canvas');
  canvas.width = Math.round(SW * S);
  canvas.height = Math.round(SH * S);
  const ctx = canvas.getContext('2d');

  const view = buildView(slide, index);
  drawBackground(ctx, view, canvas.width, canvas.height);

  view.items.forEach((it) => {
    switch (it.kind) {
      case 'shape':
      case 'rect':
        drawShape(ctx, it, S);
        break;
      case 'circle':
        drawCircle(ctx, it, S);
        break;
      case 'pill':
        drawPill(ctx, it, S);
        break;
      case 'text':
        drawText(ctx, it, S);
        break;
    }
  });

  drawFooters(ctx, view, S);
  return canvas;
}

/* ---------- ساخت فایل ---------- */

export async function buildPdf(onProgress, list = slides) {
  const { jsPDF } = window.jspdf;

  // فونت باید پیش از رسم روی بوم آماده باشد
  await document.fonts.load(`400 16px ${FONTS.body}`);
  await document.fonts.load(`700 16px ${FONTS.body}`);
  await document.fonts.ready;

  setCount(list.length);

  const doc = new jsPDF({
    orientation: 'landscape',
    unit: 'in',
    format: [SW, SH],
    compress: true
  });

  for (let i = 0; i < list.length; i++) {
    const canvas = renderSlideCanvas(list[i], i);
    const data = canvas.toDataURL('image/jpeg', 0.94);
    if (i > 0) doc.addPage([SW, SH], 'landscape');
    doc.addImage(data, 'JPEG', 0, 0, SW, SH, undefined, 'FAST');
    onProgress?.(i + 1, list.length);
    // به مرورگر فرصت بده تا رابط کاربری پاسخ‌گو بماند
    if (i % 4 === 3) await new Promise((r) => setTimeout(r, 0));
  }

  doc.setProperties({
    title: `${META.title} — ${META.chapter}`,
    subject: 'ارائهٔ کلاسی · روان‌شناسی کاربردی',
    creator: 'ارائهٔ فصل هشتم'
  });

  return doc.output('blob');
}

export const PDF_MIME = 'application/pdf';

export function pdfFilename() {
  return META.fileName.replace(/\.pptx$/i, '.pdf');
}

export async function makePdf(onProgress, list = slides) {
  return buildPdf(onProgress, list);
}
