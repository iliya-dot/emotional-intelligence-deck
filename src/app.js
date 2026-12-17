import { META } from './content.js';
import { renderSlide } from './preview.js';
import { fa, setCount, THEMES, setTheme } from './layout.js';
import { makePptx, pptxFilename, PPTX_MIME } from './pptx.js';
import { makePdf, pdfFilename, PDF_MIME } from './pdf.js';
import { createEditor, fieldsOf } from './editor.js';
import { offerSave } from './save.js';

const editor = createEditor();
let slides = editor.slides;

/* ---------- پالت رنگ (در حافظهٔ مرورگر نگه داشته می‌شود) ---------- */
const THEME_KEY = 'eq-deck-theme-v1';

function readTheme() {
  try {
    const id = localStorage.getItem(THEME_KEY);
    return id && THEMES[id] ? id : 'teal';
  } catch {
    return 'teal';
  }
}

function applyTheme(id, persist = true) {
  const key = THEMES[id] ? id : 'teal';
  setTheme(key);
  if (persist) {
    try { localStorage.setItem(THEME_KEY, key); } catch { /* بی‌اهمیت */ }
  }
  document.querySelectorAll('.swatch[data-theme]').forEach((b) => {
    const on = b.dataset.theme === key;
    b.classList.toggle('on', on);
    b.setAttribute('aria-pressed', String(on));
  });
  document.documentElement.dataset.theme = key;
}

/* ---------- دکمه‌های پالت ---------- */
function buildSwatches() {
  const host = document.getElementById('swatches');
  host.innerHTML = Object.entries(THEMES).map(([id, t]) => `
    <button type="button" class="swatch" data-theme="${id}" aria-pressed="false">
      <span class="dots">
        <i class="dot" style="background:#${t.navy}"></i>
        <i class="dot" style="background:#${t.teal}"></i>
        <i class="dot" style="background:#${t.paper}"></i>
      </span>
      <span>${t.name}</span>
    </button>`).join('');
  host.addEventListener('click', (e) => {
    const b = e.target.closest('.swatch[data-theme]');
    if (!b) return;
    applyTheme(b.dataset.theme);
    renderAll();
  });
}

buildSwatches();
applyTheme(readTheme(), false);

setCount(slides.length);

const deck = document.getElementById('deck');
const thumbs = document.getElementById('thumbs');
const count = document.getElementById('count');
const progress = document.getElementById('progress');
const statusEl = document.getElementById('status');
const btn = document.getElementById('download');
const btnPdf = document.getElementById('downloadPdf');

const editToggle = document.getElementById('editToggle');
const editorEl = document.getElementById('editor');
const editorNo = document.getElementById('editorNo');
const editorInfo = document.getElementById('editorInfo');
const editorFields = document.getElementById('editorFields');
const editorReset = document.getElementById('editorReset');
const editorResetAll = document.getElementById('editorResetAll');

let i = 0;
let editing = false;

/* ---------- رندر ---------- */

function renderAll() {
  slides = editor.slides;
  setCount(slides.length);
  deck.innerHTML = slides.map((s, k) => renderSlide(s, k)).join('');
  thumbs.innerHTML = slides.map((s, k) => `
    <button class="thumb" data-i="${k}" aria-label="اسلاید ${fa(k + 1)}">
      <span class="frame"><span class="mini-wrap" style="position:absolute;inset:0;overflow:hidden;--u:calc(104px / 13.333)">${renderSlide(s, k, { mini: true })}</span></span>
      <span class="no">${fa(k + 1)}</span>
    </button>`).join('');
  slides.forEach((s, k) => {
    const el = deck.querySelector(`.slide[data-i="${k}"]`);
    if (editing) el?.classList.add('editing');
  });
  show(i, false);
  if (editing) renderFields();
}

function renderFields() {
  const slide = slides[i];
  const list = fieldsOf(slide, i, slides);
  const edits = editor.edits;
  const dirty = list.some((f) => edits[f.path] !== undefined);

  editorNo.textContent = fa(i + 1);
  editorInfo.textContent = Object.keys(edits).length
    ? `${fa(Object.keys(edits).length)} تغییر ذخیره شده · خودکار ذخیره می‌شود`
    : 'تغییرات خودکار ذخیره می‌شود';
  editorReset.disabled = !dirty;
  editorResetAll.hidden = Object.keys(edits).length === 0;

  editorFields.innerHTML = list.map((f, k) => {
    const changed = edits[f.path] !== undefined;
    const id = `fld-${k}`;
    return `<div class="field ${changed ? 'changed' : ''}">
      <label for="${id}">${f.label}${changed ? ' <span>· ویرایش‌شده</span>' : ''}</label>
      <textarea id="${id}" data-path="${f.path}" rows="${f.value.length > 90 ? 3 : f.value.length > 45 ? 2 : 1}">${escapeHtml(f.value)}</textarea>
    </div>`;
  }).join('');
}

function escapeHtml(s) {
  return String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

function show(n, scroll = true) {
  i = Math.max(0, Math.min(slides.length - 1, n));
  deck.querySelectorAll('.slide').forEach((el, k) => el.classList.toggle('on', k === i));
  thumbs.querySelectorAll('.thumb').forEach((el, k) => el.classList.toggle('on', k === i));
  count.textContent = `${fa(i + 1)} / ${fa(slides.length)}`;
  progress.style.width = `${((i + 1) / slides.length) * 100}%`;
  document.title = `${fa(i + 1)} · ${META.title}`;
  if (scroll) thumbs.querySelector(`.thumb[data-i="${i}"]`)?.scrollIntoView({ block: 'nearest', inline: 'center', behavior: 'smooth' });
  if (editing) renderFields();
}

document.getElementById('prev').onclick = () => show(i - 1);
document.getElementById('next').onclick = () => show(i + 1);
deck.addEventListener('click', (e) => {
  // در حالت ویرایش، کلیک روی متن همان فیلد را در پنل باز می‌کند
  if (editing) {
    const el = e.target.closest('[data-edit]');
    if (el) {
      e.stopPropagation();
      focusField(el.dataset.edit);
      return;
    }
  }
  show(i + 1);
});

function focusField(path) {
  const ta = editorFields.querySelector(`textarea[data-path="${path}"]`);
  if (!ta) return;
  ta.focus();
  ta.setSelectionRange(ta.value.length, ta.value.length);
  ta.scrollIntoView({ block: 'nearest', behavior: 'smooth' });
}
thumbs.addEventListener('click', (e) => {
  const t = e.target.closest('.thumb');
  if (t) show(+t.dataset.i);
});

window.addEventListener('keydown', (e) => {
  const inField = e.target.closest('textarea, input');
  if (inField) return;
  if (['ArrowRight', 'PageDown', ' '].includes(e.key)) { e.preventDefault(); show(i + 1); }
  else if (['ArrowLeft', 'PageUp'].includes(e.key)) { e.preventDefault(); show(i - 1); }
  else if (e.key === 'Home') show(0);
  else if (e.key === 'End') show(slides.length - 1);
});

let sx = 0;
deck.addEventListener('touchstart', (e) => { sx = e.changedTouches[0].screenX; }, { passive: true });
deck.addEventListener('touchend', (e) => {
  const d = e.changedTouches[0].screenX - sx;
  if (Math.abs(d) > 55) show(i + (d < 0 ? 1 : -1));
}, { passive: true });

/* ---------- ویرایش ---------- */

function setEditing(on) {
  editing = on;
  editorEl.hidden = !on;
  editToggle.setAttribute('aria-pressed', String(on));
  editToggle.classList.toggle('on', on);
  deck.querySelectorAll('.slide').forEach((el) => el.classList.toggle('editing', on));
  if (on) {
    renderFields();
    editorEl.scrollIntoView({ block: 'nearest', behavior: 'smooth' });
  }
}

editToggle.onclick = () => setEditing(!editing);
document.getElementById('editorClose').onclick = () => setEditing(false);

editorFields.addEventListener('input', (e) => {
  const ta = e.target.closest('textarea[data-path]');
  if (!ta) return;
  const original = fieldsOf(slides[i], i).find((f) => f.path === ta.dataset.path)?.value ?? '';
  editor.set(ta.dataset.path, ta.value);
  ta.closest('.field').classList.toggle('changed', ta.value !== original);

  // اسلاید و بندانگشتی همین اسلاید بی‌درنگ به‌روز می‌شوند
  slides = editor.slides;
  const fresh = deck.querySelector(`.slide[data-i="${i}"]`);
  if (fresh) {
    const tmp = document.createElement('div');
    tmp.innerHTML = renderSlide(slides[i], i);
    const next = tmp.firstElementChild;
    next.classList.add('on');
    if (editing) next.classList.add('editing');
    fresh.replaceWith(next);
  }
  const thumb = thumbs.querySelector(`.thumb[data-i="${i}"] .mini-wrap`);
  if (thumb) thumb.innerHTML = renderSlide(slides[i], i, { mini: true });
  editorInfo.textContent = Object.keys(editor.edits).length
    ? `${fa(Object.keys(editor.edits).length)} تغییر ذخیره شده · خودکار ذخیره می‌شود`
    : 'تغییرات خودکار ذخیره می‌شود';
  editorReset.disabled = false;
  editorResetAll.hidden = false;
});

editorReset.onclick = () => {
  fieldsOf(slides[i], i).forEach((f) => editor.reset(f.path));
  renderAll();
};

editorResetAll.onclick = () => {
  editor.reset();
  renderAll();
};

/* ---------- دانلود ---------- */
function setStatus(msg, kind) {
  if (!msg) { statusEl.hidden = true; return; }
  statusEl.hidden = false;
  statusEl.className = 'status' + (kind ? ' ' + kind : '');
  statusEl.textContent = msg;
}

btn.addEventListener('click', async () => {
  if (btn.disabled) return;
  btn.disabled = true;
  btn.classList.add('busy');
  btn.querySelector('span').textContent = 'در حال ساخت…';
  setStatus('در حال ساخت فایل PowerPoint…');
  try {
    const blob = await makePptx(editor.slides);
    setStatus(null);
    offerSave({
      blob,
      filename: pptxFilename(),
      mime: PPTX_MIME,
      host: document.querySelector('.bar')
    });
  } catch (err) {
    console.error(err);
    setStatus('ساخت فایل ناموفق بود: ' + (err?.message || 'خطای نامشخص'), 'err');
  } finally {
    btn.disabled = false;
    btn.classList.remove('busy');
    btn.querySelector('span').textContent = 'دانلود فایل PPTX';
  }
});

btnPdf.addEventListener('click', async () => {
  if (btnPdf.disabled) return;
  btnPdf.disabled = true;
  btnPdf.classList.add('busy');
  btnPdf.querySelector('span').textContent = 'در حال ساخت…';
  setStatus('در حال ساخت فایل PDF…');
  try {
    const blob = await makePdf((done, total) => {
      setStatus(`در حال ساخت فایل PDF… اسلاید ${fa(done)} از ${fa(total)}`);
    }, editor.slides);
    setStatus(null);
    offerSave({
      blob,
      filename: pdfFilename(),
      mime: PDF_MIME,
      host: document.querySelector('.bar')
    });
  } catch (err) {
    console.error(err);
    setStatus('ساخت PDF ناموفق بود: ' + (err?.message || 'خطای نامشخص'), 'err');
  } finally {
    btnPdf.disabled = false;
    btnPdf.classList.remove('busy');
    btnPdf.querySelector('span').textContent = 'دانلود PDF';
  }
});

renderAll();
