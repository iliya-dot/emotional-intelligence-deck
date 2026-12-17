// ساخت فایل PPTX از همان مدلِ چیدمانی که پیش‌نمایش از آن ساخته می‌شود.
import { THEME, FONTS, buildView, setCount } from './layout.js';
import { slides, META } from './content.js';

const hex = (c) => String(c).replace('#', '');

// رنگ‌های ۸ رقمی (RRGGBBAA) باید به رنگ + شفافیت تبدیل شوند
function colorOf(c, extraOpacity) {
  const h = hex(c);
  if (h.length === 8) {
    const a = parseInt(h.slice(6, 8), 16) / 255;
    return { color: h.slice(0, 6), transparency: Math.round((1 - a) * 100) };
  }
  return extraOpacity != null ? { color: h, transparency: 100 - extraOpacity } : { color: h };
}

function fillOf(it) {
  if (!it.fill || it.fill === 'none') return { color: 'FFFFFF', transparency: 100 };
  return colorOf(it.fill, it.fillOpacity);
}

function lineOf(it) {
  if (!it.line) return { color: 'FFFFFF', transparency: 100, width: 0 };
  return { ...colorOf(it.line, it.lineOpacity), width: it.lineWidth || 0.75 };
}

function addText(slide, it) {
  const opts = {
    x: it.x, y: it.y, w: it.w, h: it.h,
    fontFace: it.size >= 26 ? FONTS.display : FONTS.body,
    fontSize: it.size || 12,
    color: hex(it.color || THEME.ink),
    bold: !!it.bold,
    align: it.align || 'right',
    valign: it.valign || 'top',
    margin: 0,
    wrap: true,
    rtlMode: true,
    fit: 'shrink',
    lineSpacingMultiple: 1.22
  };

  if (it.runs) {
    slide.addText(
      it.runs.map((r) => ({
        text: r.t,
        options: { fontFace: FONTS.body, fontSize: it.size || 12, color: hex(r.c), bold: !!r.b, rtlMode: true }
      })),
      opts
    );
  } else {
    slide.addText(String(it.text ?? ''), opts);
  }
}

// outputType را می‌توان عوض کرد تا همان ساخت در محیط Node هم فایل بدهد
// (ابزار tools/build-pptx.mjs با nodebuffer کار می‌کند).
export async function buildPptx(list = slides, outputType = 'blob') {
  const PptxGenJS = window.PptxGenJS;
  const pptx = new PptxGenJS();
  pptx.layout = 'LAYOUT_16x9';
  pptx.title = `${META.title} — ${META.chapter}`;
  pptx.subject = 'ارائهٔ کلاسی · روان‌شناسی کاربردی';
  pptx.author = 'ارائهٔ فصل هشتم';
  pptx.rtlMode = true;

  setCount(list.length);

  list.forEach((src, i) => {
    const view = buildView(src, i);
    const slide = pptx.addSlide();
    // این نسخه از PptxGenJS گرادیان را پشتیبانی نمی‌کند؛ رنگ پایهٔ پالت روی
    // اسلاید گذاشته می‌شود و تیره‌تر/روشن‌تر شدن را همان رنگ‌های شکل‌ها می‌سازند.
    slide.background = { color: hex(view.background) };

    view.items.forEach((it) => {
      switch (it.kind) {
        case 'shape': {
          const type = it.shape === 'ellipse' ? pptx.ShapeType.ellipse : pptx.ShapeType.rect;
          slide.addShape(type, {
            x: it.x, y: it.y, w: it.w, h: it.h,
            fill: fillOf(it),
            line: lineOf(it)
          });
          break;
        }

        case 'rect': {
          const rounded = it.radius > 0;
          slide.addShape(rounded ? pptx.ShapeType.roundRect : pptx.ShapeType.rect, {
            x: it.x, y: it.y, w: it.w, h: it.h,
            ...(rounded ? { rectRadius: Math.min(it.radius, Math.min(it.w, it.h) / 2) } : {}),
            fill: fillOf(it),
            line: lineOf(it)
          });
          break;
        }

        case 'circle': {
          slide.addShape(pptx.ShapeType.ellipse, {
            x: it.x, y: it.y, w: it.w, h: it.h,
            fill: fillOf(it),
            line: { color: hex(it.fill), width: 0 }
          });
          if (it.text) {
            slide.addText(String(it.text), {
              x: it.x, y: it.y, w: it.w, h: it.h,
              fontFace: FONTS.display, fontSize: it.size || 12, bold: true,
              color: hex(it.color), align: 'center', valign: 'middle',
              margin: 0, wrap: false, rtlMode: true
            });
          }
          break;
        }

        case 'pill': {
          slide.addShape(pptx.ShapeType.roundRect, {
            x: it.x, y: it.y, w: it.w, h: it.h, rectRadius: it.h / 2,
            fill: fillOf(it),
            line: lineOf(it)
          });
          slide.addText(String(it.text), {
            x: it.x, y: it.y, w: it.w, h: it.h,
            fontFace: FONTS.body, fontSize: 11.5, color: hex(it.color),
            align: 'center', valign: 'middle', margin: 0, rtlMode: true
          });
          break;
        }

        case 'text':
          addText(slide, it);
          break;
      }
    });

    // پابرگ
    const fc = view.dark ? 'A8BCC6' : THEME.muted;
    slide.addText(view.footerRight, {
      x: 8.9, y: 6.95, w: 1.2, h: 0.3,
      fontFace: FONTS.body, fontSize: 9, color: hex(fc),
      align: 'center', valign: 'middle', margin: 0, rtlMode: true
    });
    slide.addText(view.footerLeft, {
      x: 3.2, y: 6.95, w: 5.5, h: 0.3,
      fontFace: FONTS.body, fontSize: 9, color: hex(fc),
      align: 'right', valign: 'middle', margin: 0, rtlMode: true
    });

    if (src.notes) slide.addNotes(src.notes);
  });

  return pptx.write({ outputType });
}

// فایل ساخته می‌شود و تحویل داده می‌شود؛ ذخیره را کارت ذخیره انجام می‌دهد
// (کلیک خودکار روی لینک در آی‌فون نادیده گرفته می‌شود).
export const PPTX_MIME =
  'application/vnd.openxmlformats-officedocument.presentationml.presentation';

export function pptxFilename() {
  return META.fileName.replace(/\.pptx$/i, '.pptx');
}

export async function makePptx(list = slides) {
  return buildPptx(list);
}
