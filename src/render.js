import { renderAsync } from 'docx-preview';
import * as pdfjs from 'pdfjs-dist';
import workerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';

pdfjs.GlobalWorkerOptions.workerSrc = workerUrl;

export const extOf = (name) => (name.includes('.') ? name.split('.').pop().toLowerCase() : '');
export const kindOf = (name) => ({ docx: 'word', pdf: 'pdf' }[extOf(name)] || null);

/** Rend un fichier Word ou PDF dans `container`. */
export async function renderFile(file, container, { scale = 2 } = {}) {
  container.innerHTML = '';
  const wrap = document.createElement('div');
  wrap.className = 'doc';
  wrap.dataset.name = file.name;
  container.appendChild(wrap);
  const buf = await file.arrayBuffer();
  if (kindOf(file.name) === 'pdf') await renderPdf(buf, wrap, scale);
  else await renderAsync(buf, wrap, wrap, {
    inWrapper: false, breakPages: true, renderHeaders: true, renderFooters: true,
    renderFootnotes: true, useBase64URL: true,
  });
  return wrap;
}

async function renderPdf(buf, wrap, scale) {
  const pdf = await pdfjs.getDocument({ data: buf }).promise;
  for (let n = 1; n <= pdf.numPages; n++) {
    const page = await pdf.getPage(n);
    const vp = page.getViewport({ scale });
    const canvas = document.createElement('canvas');
    canvas.width = Math.floor(vp.width);
    canvas.height = Math.floor(vp.height);
    await page.render({ canvasContext: canvas.getContext('2d'), viewport: vp }).promise;
    const sheet = document.createElement('div');
    sheet.className = 'pdf-page ' + (vp.width > vp.height ? 'land' : 'port');
    sheet.appendChild(canvas);
    wrap.appendChild(sheet);
    page.cleanup();
  }
  await pdf.destroy();
}

/** Attend polices et images avant impression. */
export async function settle(root) {
  if (document.fonts?.ready) await document.fonts.ready;
  await Promise.all([...root.querySelectorAll('img')].map((i) => (i.complete ? null : new Promise((r) => { i.onload = i.onerror = r; }))));
  await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
}
