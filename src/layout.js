// مدلِ چیدمان مشترک: یک ساختار توصیفی تولید می‌شود که هم پیش‌نمایش HTML
// و هم فایل PPTX از آن ساخته می‌شوند؛ بنابراین آنچه می‌بینید همان است که
// دانلود می‌کنید.

// پالت پیش‌فرض: سرمه‌ای · فیروزه‌ای · طلایی
export const THEMES = {
  teal: {
    name: 'سرمه‌ای و فیروزه‌ای',
    navy:  '101C2C',
    navy2: '17283D',
    paper: 'F6F4EE',
    white: 'FFFFFF',
    ink:   '152438',
    teal:  '21A89A',
    tealL: '75D8C2',
    teal2: 'DFF4EF',
    softBorder: 'D6E2E4',
    calloutLine: 'BFE7DD',
    softText: '157F76',
    quoteTint: '21A89A1F',
    spark: '51D3B8',   // نور گوشهٔ اسلاید تیره
    spark2: '6FE3C4',
    ring: '1A4150',
    // روی زمینهٔ تیره
    dText:   'F4F7F5',
    dBody:   'C3D3D9',
    dMuted:  '8FA5B2',
    dCard:   'FFFFFF14',
    dBorder: 'FFFFFF22'
  },

  olive: {
    name: 'سبز زیتونی',
    navy:  '1E2A20',
    navy2: '26341F',
    paper: 'F7F5EC',
    white: 'FFFFFF',
    ink:   '23291D',
    teal:  '7C9A4E',
    tealL: 'C3DA92',
    teal2: 'ECF2DC',
    softBorder: 'DAE4C4',
    calloutLine: 'CFDDB2',
    softText: '4E6B2B',
    quoteTint: '7C9A4E1F',
    spark: 'B8D27E',
    spark2: 'D3E7A2',
    ring: '2E4630',
    dText:   'F4F6F0',
    dBody:   'CDD3C1',
    dMuted:  'A0AB93',
    dCard:   'FFFFFF14',
    dBorder: 'FFFFFF22'
  },

  violet: {
    name: 'بنفش و یاسی',
    navy:  '1E1733',
    navy2: '2A1F44',
    paper: 'F8F5FB',
    white: 'FFFFFF',
    ink:   '291E3B',
    teal:  '7C6BD6',
    tealL: 'C3B8F5',
    teal2: 'EFEAFB',
    softBorder: 'DED5F2',
    calloutLine: 'D3C7F0',
    softText: '5B4BAF',
    quoteTint: '7C6BD61F',
    spark: 'B39CF0',
    spark2: 'CDB9FA',
    ring: '362A5C',
    dText:   'F6F3FB',
    dBody:   'D1C9E2',
    dMuted:  'A79CB8',
    dCard:   'FFFFFF14',
    dBorder: 'FFFFFF22'
  },

  slate: {
    name: 'خاکستری روشن',
    navy:  '2F3A45',
    navy2: '3A4653',
    paper: 'F7F8F9',
    white: 'FFFFFF',
    ink:   '26313B',
    teal:  '4C7896',
    tealL: 'A9C6D8',
    teal2: 'E8EEF2',
    softBorder: 'D5DEE4',
    calloutLine: 'C9D6DE',
    softText: '3A6079',
    quoteTint: '4C78961F',
    spark: '9CBCD0',
    spark2: 'BFD5E2',
    ring: '3F4E5C',
    dText:   'F5F7F9',
    dBody:   'C8D2DA',
    dMuted:  '9AA7B2',
    dCard:   'FFFFFF14',
    dBorder: 'FFFFFF22'
  }
};

// پالتی که رندرها از آن استفاده می‌کنند؛ با setTheme عوض می‌شود.
export const THEME = { ...THEMES.teal };

export function setTheme(id) {
  const t = THEMES[id] || THEMES.teal;
  Object.assign(THEME, t);
  // رنگ‌های ثابت مشترک همهٔ پالت‌ها
  Object.assign(THEME, { gold: 'EFB45B', muted: '637286', pale: 'EAF0F2', line: 'DCE2E4', decoRing: 'C9D3D6' });
  if (id === 'slate') Object.assign(THEME, { gold: 'D9A25B', muted: '64717C', pale: 'EDF0F2', line: 'DCE2E6', decoRing: 'CBD3D8' });
  if (id === 'olive') Object.assign(THEME, { muted: '6B7160', pale: 'EDF0E4', line: 'DFE4D3', decoRing: 'CFD6C2' });
  if (id === 'violet') Object.assign(THEME, { muted: '6E647F', pale: 'EEEAF5', line: 'E2DCED', decoRing: 'D5CDE2' });
  THEME.id = THEMES[id] ? id : 'teal';
  return THEME;
}

const SW = 13.333;
const SH = 7.5;
const PX = 120; // px بر اینچ برای پیش‌نمایش

// فونت ارائه: وزیرمتن (Vazirmatn). فایل‌های فونت در پوشهٔ assets همراه پروژه
// هستند و برای نصب در دسترس‌اند؛ اگر روی رایانه‌ای نصب نباشد، PowerPoint فونت
// جانشین نشان می‌دهد و راهنمای نصب در همان صفحه آمده است.
export const FONTS = {
  display: 'Vazirmatn',
  body: 'Vazirmatn'
};

const FA_DIGITS = ['۰','۱','۲','۳','۴','۵','۶','۷','۸','۹'];
export const fa = (n) => String(n).replace(/[0-9]/g, (d) => FA_DIGITS[+d]);

const GAP = 0.16;

/* ---------- چیدمان بلوک‌ها ---------- */

function fitRows(avail, n, gap) {
  return (avail - gap * (n - 1)) / n;
}

function layoutBlocks(slide) {
  const C = { xl: 0.5, xr: 0.5, yt: 0.28, yb: 0.42 };
  const fe = 0.86; // ارتفاع eyebrow
  const fh = 0.72; // ارتفاع عنوان

  if (slide.cover) {
    const centerY = 1.15;
    const rows = [];
    let y = centerY;
    rows.push({ type: 'eyebrow', x: C.xl, y, w: SW - C.xl - C.xr, h: fe, text: slide.eyebrow });
    y += fe + 0.12;
    rows.push({ type: 'title', x: C.xl, y, w: SW - C.xl - C.xr, h: 1.5, text: slide.title });
    y += 1.5 + 0.12;
    rows.push({ type: 'rule', x: SW - C.xr - 1.4, y, w: 1.4, h: 0.06 });
    y += 0.06 + 0.3;
    rows.push({ type: 'lead', cover: true, x: C.xl, y, w: SW - C.xl - C.xr, h: 0.62, text: slide.lead });
    y += 0.62 + 0.1;
    rows.push({ type: 'small', cover: true, x: C.xl, y, w: 7.6, h: 0.62, text: slide.small });
    y += 0.62 + 0.22;
    rows.push({ type: 'chips', x: C.xl, y, w: SW - C.xl - C.xr, h: 0.46, items: slide.chips });
    return { rows, C };
  }

  const rows = [];
  let y = C.yt;
  rows.push({ type: 'eyebrow', x: C.xl, y, w: SW - C.xl - C.xr, h: fe, text: slide.eyebrow });
  y += fe;
  rows.push({ type: 'title', x: C.xl, y, w: SW - C.xl - C.xr, h: fh, text: slide.title });
  y += fh + 0.06;

  const bodyTop = y;
  const bodyBottom = SH - C.yb;
  const blocks = slide.blocks || [];
  const avail = bodyBottom - bodyTop - GAP * blocks.length;
  const flex = blocks.reduce((s, b) => s + (b.h || 0), 0);
  // بلوک‌ها فقط در صورت نیاز کوچک می‌شوند؛ کشش بیش از حد باعث فضای خالی
  // نامتوازن می‌شود، پس مازاد فضا به‌جای کشیدن، بالا و پایین تقسیم می‌شود.
  const scale = flex > 0 ? Math.min(1.06, avail / flex) : 1;
  const used = flex * scale + GAP * blocks.length;
  const offset = Math.max(0, (avail - flex * scale) / 2);

  let by = bodyTop + offset;
  blocks.forEach((b, bi) => {
    const h = (b.h || 0) * scale;
    // نوع بلوک زیر نام kind نگه داشته می‌شود تا با type خودِ بلوک قاطی نشود
    rows.push({ ...b, kind: b.type, bi, x: C.xl, y: by, w: SW - C.xl - C.xr, h });
    by += h + GAP;
  });
  return { rows, C };
}

/* ---------- سبک‌های رنگ بر پایهٔ زمینه ---------- */

function palette(dark) {
  if (dark) {
    return {
      title: THEME.dText, body: THEME.dBody, muted: THEME.dMuted, accent: THEME.tealL,
      gold: THEME.gold, eyebrow: THEME.tealL,
      cardFill: THEME.dCard, cardLine: THEME.dBorder, cardTitle: THEME.white, cardBody: THEME.dBody,
      softFill: 'FFFFFF1F', softBorder: 'FFFFFF33',
      calloutFill: 'FFFFFF0F', calloutLine: 'FFFFFF26',
      quoteFill: THEME.quoteTint, quoteLine: THEME.tealL, quoteText: THEME.dText,
      numFill: THEME.teal, numText: THEME.navy
    };
  }
  return {
    title: THEME.ink, body: THEME.ink, muted: THEME.muted, accent: THEME.teal,
    gold: THEME.gold, eyebrow: THEME.teal,
    cardFill: THEME.white, cardLine: THEME.line, cardTitle: THEME.ink, cardBody: THEME.ink,
    softFill: THEME.pale, softBorder: THEME.softBorder,
    calloutFill: THEME.teal2, calloutLine: THEME.calloutLine,
    quoteFill: THEME.pale, quoteLine: THEME.teal, quoteText: THEME.ink,
    numFill: THEME.teal2, numText: THEME.softText
  };
}

function cardColors(card, dark) {
  const p = palette(dark);
  if (dark) {
    return { fill: p.cardFill, line: p.cardLine, title: p.cardTitle, body: p.cardBody };
  }
  if (card.soft) {
    return { fill: p.softFill, line: p.softBorder, title: p.cardTitle, body: p.cardBody };
  }
  return { fill: p.cardFill, line: p.cardLine, title: p.cardTitle, body: p.cardBody };
}

/* ---------- ساخت نمای اسلاید (مستقل از خروجی) ---------- */

export function buildView(slide, index) {
  const dark = !!slide.dark;
  const p = palette(dark);
  const { rows, C } = layoutBlocks(slide);
  const items = [];

  // تزئینات زمینه
  if (dark) {
    items.push({ kind: 'shape', shape: 'ellipse', x: -0.95, y: 5.55, w: 2.6, h: 2.6, fill: 'FFFFFF', fillOpacity: 6, line: 'FFFFFF', lineOpacity: 12, lineWidth: 1 });
    items.push({ kind: 'shape', shape: 'ellipse', x: -0.95, y: 5.55, w: 3.5, h: 3.5, fill: null, line: 'FFFFFF', lineOpacity: 5, lineWidth: 1 });
    items.push({ kind: 'shape', shape: 'ellipse', x: 10.6, y: -0.85, w: 1.6, h: 1.6, fill: THEME.teal, fillOpacity: 14, line: null });
  } else {
    items.push({ kind: 'shape', shape: 'rect', x: 0, y: 0, w: SW, h: 0.1, fill: THEME.teal, line: null });
  }

  rows.forEach((r) => {
    // مسیر متن قابل ویرایش: «i.blocks.j.field» — ویرایشگر از همین برای
    // نوشتن تغییرات روی محتوا استفاده می‌کند. kind برای ردیف‌های بالای اسلاید
    // همان type است؛ برای بلوک‌ها نام نوع بلوک را جدا نگه می‌دارد.
    const layoutKind = r.kind || r.type;
    const pth = r.bi == null ? `${index}` : `${index}.blocks.${r.bi}`;
    r.editBase = pth;
    switch (layoutKind) {
      case 'eyebrow':
        items.push({ kind: 'text', edit: `${pth}.eyebrow`, text: r.text, x: r.x, y: r.y, w: r.w, h: r.h, size: 13, bold: true, color: p.eyebrow, valign: 'middle' });
        break;

      case 'title': {
        const size = slide.cover ? 46 : 30;
        items.push({ kind: 'text', edit: `${pth}.title`, text: r.text, x: r.x, y: r.y, w: r.w, h: r.h, size, bold: true, color: p.title, valign: 'middle' });
        break;
      }

      case 'rule':
        items.push({ kind: 'rect', x: r.x, y: r.y, w: r.w, h: r.h, fill: p.gold, radius: 0.03 });
        break;

      case 'lead':
        items.push({ kind: 'text', edit: `${pth}.${r.cover ? 'lead' : 'text'}`, text: r.text, x: r.x, y: r.y, w: r.w, h: r.h, size: slide.cover ? 19 : 16, color: slide.cover ? (dark ? THEME.dText : THEME.ink) : p.body, valign: 'top' });
        break;

      case 'small':
        items.push({ kind: 'text', edit: `${pth}.${r.cover ? 'small' : 'text'}`, text: r.text, x: r.x, y: r.y, w: r.w, h: r.h, size: 11, color: p.muted, valign: 'top' });
        break;

      case 'chips':
        pushChips(items, r, p);
        break;

      case 'grid':
        pushGrid(items, r, dark);
        break;

      case 'steps':
        pushSteps(items, r, dark);
        break;

      case 'timeline':
        pushTimeline(items, r, dark);
        break;

      case 'quote':
        items.push({ kind: 'rect', x: r.x, y: r.y, w: r.w, h: r.h, fill: p.quoteFill, radius: 0.1 });
        items.push({ kind: 'rect', x: r.x + 0.02, y: r.y + 0.12, w: 0.06, h: r.h - 0.24, fill: p.quoteLine, radius: 0.03 });
        items.push({ kind: 'text', edit: `${pth}.text`, text: r.text, x: r.x + 0.3, y: r.y, w: r.w - 0.5, h: r.h, size: 14, bold: true, color: p.quoteText, valign: 'middle' });
        break;

      case 'callout':
        items.push({ kind: 'rect', x: r.x, y: r.y, w: r.w, h: r.h, fill: p.calloutFill, radius: 0.09 });
        items.push({ kind: 'rect', x: r.x, y: r.y, w: r.w, h: r.h, fill: 'none', line: p.calloutLine, radius: 0.09 });
        items.push({
          kind: 'text', edit: `${pth}.text`, x: r.x + 0.24, y: r.y, w: r.w - 0.48, h: r.h, valign: 'middle', size: 13,
          color: p.body, runs: [{ t: r.label + ' ', b: true, c: dark ? THEME.tealL : THEME.softText }, { t: r.text, c: p.body }]
        });
        break;

      case 'case':
        items.push({ kind: 'rect', x: r.x, y: r.y, w: r.w, h: r.h, fill: dark ? 'FFFFFF0C' : THEME.white, radius: 0.09 });
        items.push({ kind: 'rect', x: r.x, y: r.y, w: r.w, h: r.h, fill: 'none', line: p.cardLine, radius: 0.09 });
        items.push({ kind: 'rect', x: r.x + 0.02, y: r.y + 0.14, w: 0.05, h: r.h - 0.28, fill: p.gold, radius: 0.025 });
        if (r.label) {
          items.push({ kind: 'text', edit: `${pth}.label`, text: r.label, x: r.x + 0.3, y: r.y + 0.1, w: r.w - 0.55, h: 0.3, size: 10.5, bold: true, color: p.gold, valign: 'middle' });
        }
        if (r.parts) {
          items.push({
            kind: 'text', x: r.x + 0.3, y: r.y + 0.4, w: r.w - 0.55, h: r.h - 0.5, valign: 'middle', size: 12.5,
            color: p.body, runs: r.parts.map((pt) => ({ t: pt.t, b: !!pt.b, c: pt.b ? (dark ? THEME.tealL : THEME.softText) : p.body }))
          });
        } else {
          items.push({ kind: 'text', edit: `${pth}.text`, text: r.text, x: r.x + 0.3, y: r.y + (r.label ? 0.4 : 0.1), w: r.w - 0.55, h: r.h - (r.label ? 0.5 : 0.2), size: 12.5, color: p.body, valign: 'middle' });
        }
        break;
    }
  });

  return {
    index,
    dark,
    background: dark ? THEME.navy : THEME.paper,
    // زمینهٔ اسلاید: گرادیان تیره یا کاغذی روشن
    bg: dark
      ? { kind: 'glow', angle: 135, stops: [[0, THEME.navy], [0.65, THEME.navy2], [1, THEME.navy2]], glow: THEME.ring }
      : { kind: 'paper', angle: 160, stops: [[0, 'F8F6F0'], [1, THEME.paper]] },
    footerLeft: slide.meta || '',
    footerRight: `${fa(index + 1)} / ${fa(META_COUNT)}`,
    items
  };
}

let META_COUNT = 21;
export function setCount(n) { META_COUNT = n; }

/* ---------- سازنده‌های بلوک ---------- */

function pushChips(items, r, p) {
  const widths = r.items.map((t) => Math.max(0.85, t.length * 0.13 + 0.46));
  let x = r.x + r.w;
  r.items.forEach((t, i) => {
    const w = widths[i];
    x -= w;
    items.push({ kind: 'pill', edit: `${r.editBase}.chips.${i}`, text: t, x, y: r.y, w, h: r.h, fill: 'FFFFFF1A', line: '75D8C24D', color: THEME.tealL });
    x -= 0.14;
  });
}

function pushGrid(items, r, dark) {
  const p = palette(dark);
  const n = r.cols;
  const rows = Math.ceil(r.cards.length / n);
  const gap = 0.14;
  const cw = (r.w - gap * (n - 1)) / n;
  const ch = (r.h - gap * (rows - 1)) / rows;

  r.cards.forEach((card, i) => {
    const base = `${r.editBase}.cards.${i}`;
    const col = n - 1 - (i % n); // چیدمان از راست به چپ
    const rowIdx = Math.floor(i / n);
    const x = r.x + col * (cw + gap);
    const y = r.y + rowIdx * (ch + gap);
    const cc = cardColors(card, dark);

    items.push({ kind: 'rect', x, y, w: cw, h: ch, fill: cc.fill, radius: 0.09 });
    items.push({ kind: 'rect', x, y, w: cw, h: ch, fill: 'none', line: cc.line, radius: 0.09 });

    const padX = 0.2;
    const innerW = cw - padX * 2;
    const badge = 0.36;

    // ابتدا ارتفاع محتوا اندازه‌گیری می‌شود تا در کارت میانه‌چین شود
    let need = 0;
    if (card.label) need += 0.3;
    need += card.num ? 0.44 : 0.4;
    if (card.body) need += 0.95;
    if (card.items) need += card.items.length * 0.46;
    if (card.case) need += 0.62;
    if (card.metric) need += 0.5;

    const spare = ch - need - 0.24;
    let ty = y + 0.12 + Math.max(0, Math.min(spare / 2, 0.5));

    if (card.label) {
      items.push({ kind: 'text', edit: `${base}.label`, text: card.label, x: x + padX, y: ty, w: innerW, h: 0.26, size: 10, bold: true, color: dark ? THEME.tealL : THEME.teal, valign: 'middle' });
      ty += 0.3;
    }

    if (card.num) {
      items.push({ kind: 'circle', x: x + cw - padX - badge, y: ty + 0.02, w: badge, h: badge, fill: p.numFill, color: p.numText, text: card.num, size: 12, bold: true });
      items.push({ kind: 'text', edit: `${base}.title`, text: card.title, x: x + padX, y: ty, w: innerW - badge - 0.14, h: 0.4, size: 14, bold: true, color: cc.title, valign: 'middle' });
      ty += 0.44;
    } else {
      items.push({ kind: 'text', edit: `${base}.title`, text: card.title, x: x + padX, y: ty, w: innerW, h: 0.4, size: 14, bold: true, color: cc.title, valign: 'middle' });
      ty += 0.4;
    }

    if (card.body) {
      items.push({ kind: 'text', edit: `${base}.body`, text: card.body, x: x + padX, y: ty, w: innerW, h: 0.95, size: 11, color: cc.body, valign: 'top' });
      ty += 0.95;
    }

    if (card.items) {
      card.items.forEach((it, k) => {
        items.push({ kind: 'circle', x: x + cw - padX - 0.26, y: ty + 0.04, w: 0.26, h: 0.26, fill: dark ? '75D8C226' : THEME.teal2, color: dark ? THEME.tealL : THEME.softText, text: it.mark, size: 9, bold: true });
        items.push({ kind: 'text', edit: `${base}.items.${k}.text`, text: it.text, x: x + padX, y: ty, w: innerW - 0.36, h: 0.44, size: 10.5, color: cc.body, valign: 'top' });
        ty += 0.46;
      });
    }

    if (card.case) {
      const csH = Math.max(0.56, Math.min(0.95, y + ch - ty - 0.14));
      items.push({ kind: 'rect', x: x + padX, y: ty, w: innerW, h: csH, fill: dark ? 'FFFFFF10' : 'FFFFFFB3', radius: 0.06 });
      items.push({ kind: 'rect', x: x + padX, y: ty, w: innerW, h: csH, fill: 'none', line: cc.line, radius: 0.06 });
      items.push({ kind: 'text', edit: `${base}.case.label`, text: card.case.label, x: x + padX + 0.12, y: ty + 0.06, w: innerW - 0.24, h: 0.24, size: 9.5, bold: true, color: THEME.gold, valign: 'middle' });
      items.push({ kind: 'text', edit: `${base}.case.text`, text: card.case.text, x: x + padX + 0.12, y: ty + 0.3, w: innerW - 0.24, h: Math.max(0.24, csH - 0.38), size: 10, color: cc.body, valign: 'top' });
      ty += csH;
    }

    if (card.metric) {
      items.push({ kind: 'text', edit: `${base}.metric`, text: card.metric, x: x + padX, y: ty + 0.04, w: innerW, h: 0.42, size: 19, bold: true, color: dark ? THEME.tealL : THEME.softText, valign: 'middle' });
    }
  });
}

function pushSteps(items, r, dark) {
  const p = palette(dark);
  const n = r.items.length;
  const gap = 0.14;
  const cw = (r.w - gap * (n - 1)) / n;

  // کارت به اندازهٔ محتوای خودش ساخته و در ارتفاع بلوک میانه‌چین می‌شود
  const contentH = 0.48 + 0.1 + 0.36 + 0.06 + 0.6;
  const cardH = Math.min(r.h, contentH + 0.34);
  const cardY = r.y + (r.h - cardH) / 2;
  const top = cardY + Math.max(0.12, (cardH - contentH) / 2);

  r.items.forEach((s, i) => {
    const base = `${r.editBase}.items.${i}`;
    const x = r.x + (n - 1 - i) * (cw + gap);
    items.push({ kind: 'rect', x, y: cardY, w: cw, h: cardH, fill: dark ? THEME.dCard : THEME.white, radius: 0.09 });
    items.push({ kind: 'rect', x, y: cardY, w: cw, h: cardH, fill: 'none', line: dark ? THEME.dBorder : THEME.line, radius: 0.09 });
    items.push({ kind: 'rect', x, y: cardY + 0.16, w: cw, h: 0.03, fill: THEME.gold, radius: 0 });
    items.push({ kind: 'circle', x: x + cw / 2 - 0.24, y: top, w: 0.48, h: 0.48, fill: p.numFill, color: p.numText, text: s.num, size: 15, bold: true });
    items.push({ kind: 'text', edit: `${base}.title`, text: s.title, x: x + 0.1, y: top + 0.58, w: cw - 0.2, h: 0.36, size: 14, bold: true, color: dark ? THEME.white : THEME.ink, align: 'center', valign: 'middle' });
    items.push({ kind: 'text', edit: `${base}.body`, text: s.body, x: x + 0.14, y: top + 1.0, w: cw - 0.28, h: 0.6, size: 10.5, color: dark ? THEME.dBody : THEME.muted, align: 'center', valign: 'top' });
  });
}

function pushTimeline(items, r, dark) {
  const p = palette(dark);
  const n = r.items.length;
  const gap = 0.14;
  const cw = (r.w - gap * (n - 1)) / n;

  const contentH = 0.46 + 0.06 + 0.34 + 0.04 + 0.5;
  const top = r.y + Math.max(0.06, (r.h - contentH) / 2);

  items.push({ kind: 'rect', x: r.x + 0.2, y: top + 0.22, w: r.w - 0.4, h: 0.025, fill: dark ? 'FFFFFF26' : 'CBD8DA', radius: 0 });

  r.items.forEach((t, i) => {
    const base = `${r.editBase}.items.${i}`;
    const x = r.x + (n - 1 - i) * (cw + gap);
    const cx = x + cw / 2;
    items.push({ kind: 'circle', x: cx - 0.23, y: top, w: 0.46, h: 0.46, fill: p.numFill, color: p.numText, text: t.num, size: 14, bold: true });
    items.push({ kind: 'text', edit: `${base}.title`, text: t.title, x, y: top + 0.52, w: cw, h: 0.34, size: 13, bold: true, color: dark ? THEME.white : THEME.ink, align: 'center', valign: 'middle' });
    items.push({ kind: 'text', edit: `${base}.body`, text: t.body, x: x + 0.08, y: top + 0.9, w: cw - 0.16, h: 0.5, size: 10, color: dark ? THEME.dMuted : THEME.muted, align: 'center', valign: 'top' });
  });
}
