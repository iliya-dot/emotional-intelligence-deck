// ساخت فایل PPTX بیرون از مرورگر، برای همان فایلی که در مخزن نگه داشته
// می‌شود و لینک دانلود مستقیم دارد. از همان src/pptx.js استفاده می‌کند تا
// فایل مخزن با آنچه دکمهٔ صفحه می‌سازد یکی باشد.
import { writeFile, mkdir } from 'node:fs/promises';
import PptxGenJS from 'pptxgenjs';

// src/pptx.js کتابخانه را از window می‌خواند؛ همان‌جا گذاشته می‌شود.
globalThis.window = globalThis.window || {};
globalThis.window.PptxGenJS = PptxGenJS;

const { buildPptx } = await import('../src/pptx.js');

// نام لاتین برای این‌که نشانی دانلود ساده و پایدار بماند
const OUT = 'dist/emotional-intelligence-ch8.pptx';

const blob = await buildPptx(undefined, 'nodebuffer');
const buf = Buffer.from(blob);

await mkdir('dist', { recursive: true });
await writeFile(OUT, buf);

console.log(`${OUT} — ${Math.round(buf.length / 1024)} KB`);
