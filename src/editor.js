// ویرایش متن اسلایدها: تغییرات روی تک‌تک فیلدهای متنی اعمال می‌شود و در
// حافظهٔ مرورگر (localStorage) نگه داشته می‌شود تا بعد از بستن صفحه هم باقی بماند.
import { slides as baseSlides } from './content.js';
import { buildView, fa } from './layout.js';

const KEY = 'eq-deck-edits-v1';

/* ---------- راه‌های دسترسی ---------- */

function seg(k) {
  return /^\d+$/.test(k) ? +k : k;
}

function getAt(obj, path) {
  let cur = obj;
  for (const k of String(path).split('.')) {
    if (cur == null) return undefined;
    cur = cur[seg(k)];
  }
  return cur;
}

function setAt(obj, path, value) {
  const keys = String(path).split('.');
  const last = keys.pop();
  let host = obj;
  for (const k of keys) host = host[seg(k)];
  host[seg(last)] = value;
}

/* ---------- فهرست فیلدهای قابل ویرایش ---------- */

const SKIP_KEYS = new Set(['h', 'cols', 'soft', 'num', 'mark', 'label', 'parts', 'dark', 'cover', 'notes', 'bi']);

function collectTextPaths(value, path, out) {
  if (value == null) return;
  if (typeof value === 'string') {
    out.push(path);
    return;
  }
  if (Array.isArray(value)) {
    value.forEach((v, i) => collectTextPaths(v, `${path}.${i}`, out));
    return;
  }
  if (typeof value === 'object') {
    Object.keys(value).forEach((k) => {
      if (SKIP_KEYS.has(k)) return;
      collectTextPaths(value[k], `${path}.${k}`, out);
    });
  }
}

// فیلدهای متنی هر اسلاید، به ترتیبی که روی اسلاید دیده می‌شوند
export function fieldsOf(slide, index, current = baseSlides) {
  const paths = [];
  collectTextPaths(slide, String(index), paths);
  const order = new Map();
  buildView(slide, index).items.forEach((it, i) => {
    if (it.edit && !order.has(it.edit)) order.set(it.edit, i);
  });
  return paths
    .slice()
    .sort((a, b) => (order.get(a) ?? 999) - (order.get(b) ?? 999))
    .filter((p) => {
      // کلیدهای ساختاری متن ویرایش‌پذیر نیستند
      const key = p.split('.').pop();
      return order.has(p) || !(key === 'type' || key === 'meta');
    })
    .map((p) => ({ path: p, value: getAt(current, p) ?? '', bound: order.has(p), label: labelFor(p) }));
}

/* ---------- برچسب خوانا برای هر فیلد ---------- */

const NAMES = {
  eyebrow: 'بالانویس',
  title: 'عنوان',
  lead: 'متن مقدمه',
  small: 'متن کوچک',
  meta: 'پابرگ',
  text: 'متن',
  label: 'برچسب',
  body: 'توضیح',
  metric: 'عبارت پایانی',
  chips: 'برچسب کوتاه'
};

function labelFor(path) {
  const seg = path.split('.');
  const key = seg[seg.length - 1];
  const name = NAMES[key] || 'متن';

  const chipAt = seg.indexOf('chips');
  if (chipAt >= 0) return `${NAMES.chips} ${fa(+seg[chipAt + 1] + 1)}`;

  const cardAt = seg.indexOf('cards');
  const itemAt = seg.indexOf('items');
  const idx = cardAt >= 0 ? +seg[cardAt + 1] : itemAt >= 0 ? +seg[itemAt + 1] : null;
  if (idx == null) return name;
  return seg[cardAt - 1] === 'case' ? `${name} · نمونهٔ کارت ${fa(idx + 1)}` : `${name} · کارت ${fa(idx + 1)}`;
}

/* ---------- حافظهٔ مرورگر ---------- */

export function loadEdits() {
  try {
    const raw = localStorage.getItem(KEY);
    if (!raw) return {};
    const data = JSON.parse(raw);
    return data && typeof data === 'object' ? data : {};
  } catch {
    return {};
  }
}

function persist(edits) {
  try {
    if (Object.keys(edits).length) localStorage.setItem(KEY, JSON.stringify(edits));
    else localStorage.removeItem(KEY);
  } catch {
    /* اگر حافظه در دسترس نبود، ویرایش فقط تا پایان همین نشست می‌ماند */
  }
}

/* ---------- ساخت نسخهٔ ویرایش‌شده ---------- */

export function applyEdits(base, edits) {
  const copy = structuredClone(base);
  Object.entries(edits).forEach(([path, value]) => {
    try {
      if (getAt(copy, path) === undefined) return;
      setAt(copy, path, value);
    } catch {
      /* مسیر نامعتبر (مثلاً بعد از تغییر ساختار محتوا) نادیده گرفته می‌شود */
    }
  });
  return copy;
}

export function createEditor() {
  let edits = loadEdits();

  const api = {
    get edits() {
      return { ...edits };
    },

    get slides() {
      return applyEdits(baseSlides, edits);
    },

    count() {
      return Object.keys(edits).length;
    },

    set(path, value) {
      const original = getAt(baseSlides, path);
      if (value === original) delete edits[path];
      else edits[path] = value;
      persist(edits);
    },

    reset(path) {
      if (path) delete edits[path];
      else edits = {};
      persist(edits);
    }
  };

  return api;
}
