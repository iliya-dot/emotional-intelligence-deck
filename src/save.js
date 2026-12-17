// ذخیرهٔ فایل ساخته‌شده.
//
// نکتهٔ مهم: در مرورگرِ درون‌برنامه‌ای، لینک blob: با وجود download هیچ فایلی
// نمی‌نویسد و هیچ خطایی هم نمی‌دهد؛ به همین دلیل یک پیوند ثابت https به نسخهٔ
// ساخته‌شده در مخزن هم نشان داده می‌شود که واقعاً دانلود می‌شود.

// نسخهٔ ساخته‌شده در مخزن (با GitHub Actions از همین کد ساخته می‌شود)
export const REPO_URL = 'https://github.com/iliya-dot/emotional-intelligence-deck';
export const DIRECT_PPTX = `${REPO_URL}/raw/main/dist/emotional-intelligence-ch8.pptx`;

let lastUrl = null;

export function offerSave({ blob, filename, mime, host }) {
  if (lastUrl) {
    try { URL.revokeObjectURL(lastUrl); } catch { /* بی‌اهمیت */ }
  }
  const url = URL.createObjectURL(blob);
  lastUrl = url;

  let file = null;
  try {
    file = new File([blob], filename, { type: mime });
  } catch {
    file = null;
  }

  const canShare =
    file && navigator.canShare && navigator.canShare({ files: [file] });

  document.getElementById('savePanel')?.remove();

  const panel = document.createElement('div');
  panel.className = 'save-panel';
  panel.id = 'savePanel';
  panel.innerHTML = `
    <div class="save-head">
      <b>${escapeHtml(filename)}</b>
      <span>${faSize(blob.size)} · آمادهٔ ذخیره</span>
    </div>
    <div class="save-actions">
      ${canShare ? '<button type="button" class="btn primary" id="saveShare">ذخیره در «فایل‌ها»</button>' : ''}
      <a class="btn secondary" id="saveLink" href="${url}" download="${escapeHtml(filename)}">دانلود فایل</a>
    </div>
    <p class="save-hint">
      اگر دانلود شروع نشد، از پیوند مستقیم زیر استفاده کنید.
    </p>
    <a class="save-direct" href="${DIRECT_PPTX}">
      <span>پیوند دانلود مستقیم از GitHub</span>
      <i>${escapeHtml(DIRECT_PPTX.replace('https://github.com/', ''))}</i>
    </a>
    <button type="button" class="save-close" id="saveClose" aria-label="بستن">×</button>
  `;

  host.after(panel);

  const shareBtn = panel.querySelector('#saveShare');
  if (shareBtn) {
    shareBtn.onclick = async () => {
      try {
        await navigator.share({ files: [file], title: filename });
      } catch (err) {
        if (err && err.name === 'AbortError') return;
        panel.querySelector('.save-hint').textContent =
          'اشتراک‌گذاری ممکن نشد. از پیوند مستقیم پایین استفاده کنید.';
      }
    };
  }

  panel.querySelector('#saveClose').onclick = () => panel.remove();

  return panel;
}

function faSize(bytes) {
  const kb = bytes / 1024;
  const text = kb >= 1024 ? `${(kb / 1024).toFixed(1)} مگابایت` : `${Math.round(kb)} کیلوبایت`;
  return text.replace(/[0-9.]/g, (d) => '۰۱۲۳۴۵۶۷۸۹'['0123456789'.indexOf(d)] ?? d);
}

function escapeHtml(s) {
  return String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}
