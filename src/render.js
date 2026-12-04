import { renderAsync } from 'docx-preview';

export const isWord = (name) => /\.docx$/i.test(name);
export const extOf = (name) => (name.includes('.') ? name.split('.').pop().toLowerCase() : '');

/** Rend un .docx dans `container` (pages A4 fidèles à Word). */
export async function renderFile(file, container) {
  container.innerHTML = '';
  const wrap = document.createElement('div');
  wrap.className = 'doc';
  wrap.dataset.name = file.name;
  container.appendChild(wrap);
  await renderAsync(await file.arrayBuffer(), wrap, wrap, {
    inWrapper: false, breakPages: true, renderHeaders: true, renderFooters: true,
    renderFootnotes: true, useBase64URL: true,
  });
  return wrap;
}

/** Attend polices et images avant impression. */
export async function settle(root) {
  if (document.fonts?.ready) await document.fonts.ready;
  await Promise.all([...root.querySelectorAll('img')].map((i) => (i.complete ? null : new Promise((r) => { i.onload = i.onerror = r; }))));
  await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
}
