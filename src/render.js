import { renderAsync } from 'docx-preview';
import * as XLSX from 'xlsx';
import { init as initPptx } from 'pptx-preview';
import JSZip from 'jszip';

export const SUPPORTED = {
  docx: 'word',
  // Excel et PowerPoint : désactivés pour l'instant (code conservé plus bas)
  // xlsx: 'excel', xlsm: 'excel', xls: 'excel', csv: 'excel', pptx: 'ppt',
};

export function extOf(name) {
  const i = name.lastIndexOf('.');
  return i < 0 ? '' : name.slice(i + 1).toLowerCase();
}

export function kindOf(name) {
  return SUPPORTED[extOf(name)] || null;
}

// Largeur utile (px @96dpi) d'une page A4 avec 10 mm de marge
export const PAGE = { portraitW: 794, landscapeW: 1047 };

/**
 * Rend un fichier dans `container`. Retourne une promesse résolue quand le
 * contenu est prêt à être imprimé ou affiché.
 */
export async function renderFile(file, container) {
  const kind = kindOf(file.name);
  container.innerHTML = '';
  const wrap = document.createElement('div');
  wrap.className = `doc doc-${kind}`;
  wrap.dataset.name = file.name;
  container.appendChild(wrap);

  const buf = await file.arrayBuffer();
  if (kind === 'word') await renderWord(buf, wrap);
  else if (kind === 'excel') renderExcel(buf, wrap, extOf(file.name));
  else if (kind === 'ppt') await renderPpt(buf, wrap);
  else throw new Error('Format non pris en charge');
  return wrap;
}

async function renderWord(buf, wrap) {
  await renderAsync(buf, wrap, wrap, {
    inWrapper: false,
    ignoreWidth: false,
    ignoreHeight: false,
    breakPages: true,
    renderHeaders: true,
    renderFooters: true,
    renderFootnotes: true,
    useBase64URL: true,
  });
}

function renderExcel(buf, wrap, ext) {
  const wb = ext === 'csv'
    ? XLSX.read(new TextDecoder().decode(buf), { type: 'string' })
    : XLSX.read(buf, { type: 'array', cellStyles: true });
  for (const name of wb.SheetNames) {
    const sheet = wb.Sheets[name];
    if (!sheet || !sheet['!ref']) continue;
    const sec = document.createElement('section');
    sec.className = 'xl-sheet';
    const h = document.createElement('h3');
    h.textContent = name;
    const body = document.createElement('div');
    body.className = 'xl-body';
    body.innerHTML = XLSX.utils.sheet_to_html(sheet, { header: '', footer: '' });
    sec.append(h, body);
    wrap.appendChild(sec);
  }
  if (!wrap.children.length) wrap.textContent = '(classeur vide)';
}

async function renderPpt(buf, wrap) {
  // Lire le ratio réel des diapositives dans presentation.xml
  let ratio = 16 / 9;
  try {
    const zip = await JSZip.loadAsync(buf);
    const xml = await zip.file('ppt/presentation.xml').async('string');
    const m = xml.match(/<p:sldSz[^>]*cx="(\d+)"[^>]*cy="(\d+)"/);
    if (m) ratio = Number(m[1]) / Number(m[2]);
  } catch { /* on garde 16:9 */ }

  const width = PAGE.landscapeW;
  const height = Math.round(width / ratio);
  wrap.style.setProperty('--slide-w', width + 'px');
  wrap.style.setProperty('--slide-h', height + 'px');
  const host = document.createElement('div');
  host.className = 'ppt-host';
  wrap.appendChild(host);
  const viewer = initPptx(host, { width, height, mode: 'list' });
  await viewer.preview(buf);
}

/** Attend que polices et images soient chargées avant impression. */
export async function settle(root) {
  if (document.fonts?.ready) await document.fonts.ready;
  const imgs = [...root.querySelectorAll('img')];
  await Promise.all(imgs.map((i) => (i.complete ? null : new Promise((r) => { i.onload = i.onerror = r; }))));
  await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
}

/** Réduit les feuilles Excel trop larges pour tenir sur la largeur de page. */
export function fitSheets(root) {
  root.querySelectorAll('.xl-sheet').forEach((sec) => {
    const body = sec.querySelector('.xl-body');
    const table = body.querySelector('table');
    if (!table) return;
    table.style.zoom = '';
    const w = table.scrollWidth;
    if (w > PAGE.landscapeW) table.style.zoom = (PAGE.landscapeW / w).toFixed(3);
  });
}
