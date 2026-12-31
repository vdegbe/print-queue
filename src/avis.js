import JSZip from 'jszip';
import { renderAsync } from 'docx-preview';
import { norm } from './excel.js';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const NS = {
  wp: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
  r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
};
const parser = new DOMParser();
const ser = new XMLSerializer();
const xml = (s) => parser.parseFromString(s, 'application/xml');

/* ---------- Remplissage des signets Word ---------- */
function appendBookmarkValue(doc, textNode, value) {
  const parts = String(value ?? '').split(/\r?\n/);
  const run = textNode.parentNode;
  const rPr = run && [...run.children].find((c) => c.localName === 'rPr');
  textNode.textContent = parts[0] ?? '';
  textNode.setAttribute('xml:space', 'preserve');
  let anchor = run;
  for (const part of parts.slice(1)) {
    const nextRun = doc.createElementNS(W, 'w:r');
    if (rPr) nextRun.appendChild(rPr.cloneNode(true));
    nextRun.appendChild(doc.createElementNS(W, 'w:br'));
    const t = doc.createElementNS(W, 'w:t');
    t.setAttribute('xml:space', 'preserve');
    t.textContent = part;
    nextRun.appendChild(t);
    anchor.parentNode.insertBefore(nextRun, anchor.nextSibling);
    anchor = nextRun;
  }
}
function fillBookmarks(doc, values) {
  const active = new Map();
  const completed = new Set();
  const walker = doc.createTreeWalker(doc.documentElement, NodeFilter.SHOW_ELEMENT);
  for (let el = walker.currentNode; el; el = walker.nextNode()) {
    if (el.namespaceURI !== W) continue;
    const ln = el.localName;
    if (ln === 'bookmarkStart') {
      const key = (el.getAttributeNS(W, 'name') || '').toLowerCase();
      if (key in values) active.set(el.getAttributeNS(W, 'id'), { key, value: values[key], done: false });
    } else if (ln === 'bookmarkEnd') {
      const id = el.getAttributeNS(W, 'id');
      const b = active.get(id);
      if (b) {
        if (!b.done) {
          const run = doc.createElementNS(W, 'w:r');
          let prev = el.previousElementSibling;
          while (prev && prev.localName !== 'r') prev = prev.previousElementSibling;
          const rPr = prev && [...prev.children].find((c) => c.localName === 'rPr');
          if (rPr) run.appendChild(rPr.cloneNode(true));
          const lines = String(b.value ?? '').split(/\r?\n/);
          lines.forEach((line, index) => {
            if (index) run.appendChild(doc.createElementNS(W, 'w:br'));
            const t = doc.createElementNS(W, 'w:t');
            t.setAttribute('xml:space', 'preserve');
            t.textContent = line;
            run.appendChild(t);
          });
          el.parentNode.insertBefore(run, el);
        }
        completed.add(b.key);
        active.delete(id);
      }
    } else if (ln === 't' && active.size) {
      let first = true;
      for (const b of active.values()) {
        if (!b.done && first) { appendBookmarkValue(doc, el, b.value); b.done = true; }
        else if (first) el.textContent = '';
        first = false;
      }
    }
  }
  return completed;
}

/* ---------- Zones de texte Word ----------
   docx-preview n'affiche pas les zones de texte flottantes (titre, type, passage, adresse).
   On les remplace par un repère dans le paragraphe d'ancrage, puis on les redessine en HTML
   à la même position et à la même taille après le rendu. */
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const EMU = 9525;
const val = (el, ln) => { const c = el && [...el.children].find((x) => x.localName === ln); return c ? c.getAttributeNS(W, 'val') : null; };
const flag = (rPr, ln) => { const c = rPr && [...rPr.children].find((x) => x.localName === ln); return !!c && !['0', 'false', 'off'].includes(c.getAttributeNS(W, 'val') || '1'); };

function runStyle(rPr) {
  if (!rPr) return '';
  const st = [];
  if (flag(rPr, 'b')) st.push('font-weight:700');
  if (flag(rPr, 'i')) st.push('font-style:italic');
  if (flag(rPr, 'caps')) st.push('text-transform:uppercase');
  const u = val(rPr, 'u'); if (u && u !== 'none') st.push('text-decoration:underline');
  const sz = val(rPr, 'sz'); if (sz) st.push(`font-size:${Number(sz) / 2}pt`);
  const col = val(rPr, 'color'); if (col && col !== 'auto') st.push(`color:#${col}`);
  const f = [...rPr.children].find((x) => x.localName === 'rFonts');
  const fam = f && (f.getAttributeNS(W, 'ascii') || f.getAttributeNS(W, 'hAnsi'));
  if (fam) st.push(`font-family:'${fam}',Arial,sans-serif`);
  return st.join(';');
}
/** Propriétés de la marque de paragraphe reprises sur un caractère invisible (sans cadre ni ombrage). */
const markProp = (c) => !['bdr', 'shd', 'highlight'].includes(c.localName);
const q = (el, ln) => [...el.children].find((x) => x.localName === ln);

function extractTextBoxes(doc) {
  const boxes = [];
  for (const ac of [...doc.getElementsByTagNameNS(MC, 'AlternateContent')]) {
    const choice = [...ac.children].find((c) => c.localName === 'Choice');
    const txbx = choice && choice.getElementsByTagNameNS(WPS, 'txbx')[0];
    if (!txbx) continue;
    const anchor = choice.getElementsByTagNameNS(NS.wp, 'anchor')[0];
    if (!anchor) continue;
    const ext = q(anchor, 'extent');
    const posH = q(anchor, 'positionH'), posV = q(anchor, 'positionV');
    const align = posH && q(posH, 'align') && q(posH, 'align').textContent;
    const offH = posH && q(posH, 'posOffset') && Number(q(posH, 'posOffset').textContent);
    const offV = posV && q(posV, 'posOffset') && Number(q(posV, 'posOffset').textContent);
    const body = txbx.parentNode.getElementsByTagNameNS(WPS, 'bodyPr')[0];
    const pad = (a, d) => (body && body.getAttribute(a) != null ? Number(body.getAttribute(a)) : d) / EMU;
    const paras = [...txbx.getElementsByTagNameNS(W, 'p')].map((p) => {
      const pPr = q(p, 'pPr');
      const jc = pPr && val(pPr, 'jc');
      const runs = [...p.getElementsByTagNameNS(W, 'r')].map((r) => ({
        style: runStyle(q(r, 'rPr')),
        text: [...r.children].map((c) => (c.localName === 't' ? c.textContent : c.localName === 'br' ? '\n' : c.localName === 'tab' ? '\t' : '')).join(''),
      }));
      return { align: { center: 'center', right: 'right', both: 'justify', end: 'right' }[jc] || 'left', runs, pStyle: pPr && q(pPr, 'rPr') ? runStyle(q(pPr, 'rPr')) : '' };
    });
    const id = boxes.length;
    boxes.push({ id, w: ext.getAttribute('cx') / EMU, h: ext.getAttribute('cy') / EMU, align, left: (offH || 0) / EMU, top: (offV || 0) / EMU,
      padL: pad('lIns', 91440), padT: pad('tIns', 45720), padR: pad('rIns', 91440), padB: pad('bIns', 45720), paras });
    // repère : un texte invisible qui conserve la hauteur du paragraphe d'ancrage
    const t = doc.createElementNS(W, 'w:t');
    t.setAttribute('xml:space', 'preserve');
    t.textContent = `\u2060[[TB${id}]]\u2060`;
    // Word ne compte pas la taille du run qui ne porte que la zone de texte : on prend celle de la marque de paragraphe
    const run = ac.parentNode;
    const para = run.parentNode;
    const mark = q(para, 'pPr') && q(q(para, 'pPr'), 'rPr');
    const oldRPr = q(run, 'rPr');
    if (oldRPr) run.removeChild(oldRPr);
    if (mark) { const rPr = doc.createElementNS(W, 'w:rPr'); [...mark.children].filter(markProp).forEach((c) => rPr.appendChild(c.cloneNode(true))); run.insertBefore(rPr, run.firstChild); }
    run.replaceChild(t, ac);
  }
  return boxes;
}

/** Word donne une hauteur aux paragraphes vides (taille de la marque de paragraphe) ; docx-preview les écrase.
 *  On y met un caractère invisible, avec la même taille de police, pour garder la mise en page d'origine. */
function keepEmptyParagraphHeight(doc) {
  for (const p of doc.getElementsByTagNameNS(W, 'p')) {
    if (p.getElementsByTagNameNS(W, 'drawing').length || p.getElementsByTagNameNS(W, 'pict').length
      || p.getElementsByTagNameNS(W, 'br').length || p.getElementsByTagNameNS(W, 'sectPr').length) continue;
    const text = [...p.getElementsByTagNameNS(W, 't')].map((t) => t.textContent).join('')
      .replace(/\u2060\[\[TB\d+\]\]\u2060/g, '').replace(/[\u200b\s]/g, '');
    if (text) continue;
    const pPr = q(p, 'pPr');
    const mark = pPr && q(pPr, 'rPr');
    const run = doc.createElementNS(W, 'w:r');
    if (mark) { const rPr = doc.createElementNS(W, 'w:rPr'); [...mark.children].filter(markProp).forEach((c) => rPr.appendChild(c.cloneNode(true))); run.appendChild(rPr); }
    const t = doc.createElementNS(W, 'w:t');
    t.textContent = '\u200b';
    run.appendChild(t);
    p.appendChild(run);
  }
}

/** Word fusionne en un seul cadre les paragraphes consécutifs qui ont les mêmes bordures. */
function mergeBorders(doc) {
  const body = doc.getElementsByTagNameNS(W, 'body')[0];
  if (!body) return;
  const paras = [...body.children].filter((c) => c.localName === 'p');
  const bdr = (p) => { const pPr = q(p, 'pPr'); return pPr && q(pPr, 'pBdr'); };
  const setNil = (b, side) => { const e = q(b, side); if (e) e.setAttributeNS(W, 'w:val', 'nil'); };
  const sig = paras.map((p) => { const b = bdr(p); return b ? ser.serializeToString(b) : ''; }); // avant toute modification
  for (let i = 1; i < paras.length; i++) {
    if (sig[i] && sig[i] === sig[i - 1]) { setNil(bdr(paras[i - 1]), 'bottom'); setNil(bdr(paras[i]), 'top'); }
  }
}

/** Si l'avis déborde de la page à cause de paragraphes vides en fin de page, on retire ces vides. */
function trimOverflow(wrap) {
  for (const sec of wrap.querySelectorAll('section.docx')) {
    const art = sec.querySelector('article');
    if (!art) continue;
    const cs = getComputedStyle(sec);
    const pageH = parseFloat(cs.minHeight) || 0;
    const padB = parseFloat(cs.paddingBottom) || 0;
    const limit = () => sec.getBoundingClientRect().top + pageH - padB;
    const over = () => pageH > 0 && art.lastElementChild && art.lastElementChild.getBoundingClientRect().bottom > limit() + 1;
    let guard = 60;
    while (guard-- > 0 && over()) {
      const empty = [...art.children].reverse().find((p) => p.tagName === 'P' && !p.querySelector('img,svg,canvas') && !p.textContent.replace(/[\u200b\s]/g, ''));
      if (!empty) break;
      empty.remove();
    }
  }
}

function drawTextBoxes(wrap, boxes) {
  for (const b of boxes) {
    const token = `[[TB${b.id}]]`;
    const walker = document.createTreeWalker(wrap, NodeFilter.SHOW_TEXT);
    let node;
    while ((node = walker.nextNode())) if (node.nodeValue.includes(token)) break;
    if (!node) continue;
    node.nodeValue = node.nodeValue.replace(/\u2060?\[\[TB\d+\]\]\u2060?/, '\u200b');
    const para = node.parentElement.closest('p');
    if (!para) continue;
    para.style.position = 'relative';
    // Word mesure le décalage depuis le haut du paragraphe, bordure comprise ; le CSS depuis l'intérieur de la bordure
    const borderTop = parseFloat(getComputedStyle(para).borderTopWidth) || 0;
    const div = document.createElement('div');
    div.className = 'tbox' + (b.paras.map(p => p.runs.map(r => r.text).join('')).join(' ').includes("CURAGE ET NETTOYAGE DES") ? ' tbox-title' : '');
    // Pour le titre centré, prendre toute la largeur du paragraphe-cadre :
    // le centrage Word est relatif au cadre, pas à la largeur de la zone flottante.
    const pos = b.align === 'right' ? 'right:0' : b.align === 'center' ? 'left:0;right:0;width:auto' : `left:${b.left}px`;
    div.style.cssText = `position:absolute;${pos};top:${b.top - borderTop}px;`
      + (b.align === 'center' ? `height:${b.h}px;display:flex;flex-direction:column;justify-content:center;` : `width:${b.w}px;min-height:${b.h}px;`)
      + `box-sizing:border-box;padding:${b.padT}px ${b.padR}px ${b.padB}px ${b.padL}px;line-height:normal;text-indent:0;`;
    for (const p of b.paras) {
      const line = document.createElement('div');
      line.style.cssText = `text-align:${p.align};${p.pStyle};hyphens:none;overflow-wrap:normal;word-break:keep-all`;
      for (const r of p.runs) {
        const span = document.createElement('span');
        span.style.cssText = r.style;
        span.style.whiteSpace = 'pre-wrap';
        // Conserver strictement le texte extrait de la zone de texte Word.
        // Le titre est un paragraphe unique dans le modèle V4 : sa mise en ligne
        // doit être assurée par les dimensions et styles de la zone, pas par
        // une réécriture du contenu.
        span.textContent = r.text;
        line.appendChild(span);
      }
      if (!line.textContent) line.innerHTML = '&nbsp;';
      div.appendChild(line);
    }
    para.appendChild(div);
  }
}

/* ---------- Logos dans les signets SignetImage1 / SignetImage2 ---------- */
async function imageInfo(blob) {
  const bmp = await createImageBitmap(blob);
  const info = { w: bmp.width, h: bmp.height };
  bmp.close();
  return info;
}
const EXT = { 'image/png': 'png', 'image/jpeg': 'jpeg', 'image/jpg': 'jpeg', 'image/gif': 'gif' };

function drawingXml(rid, id, cx, cy) {
  return `<w:r xmlns:w="${W}" xmlns:wp="${NS.wp}" xmlns:r="${NS.r}"><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">
<wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${id}" name="Logo ${id}"/>
<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${id}" name="logo${id}"/><pic:cNvPicPr/></pic:nvPicPr>
<pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>
</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
}

async function insertLogos(zip, logos) {
  const parts = Object.keys(zip.files).filter((n) => /^word\/(document|header\d*)\.xml$/.test(n));
  for (const part of parts) {
    const doc = xml(await zip.file(part).async('string'));
    let changed = false;
    for (const el of [...doc.getElementsByTagNameNS(W, 'bookmarkStart')]) {
      const m = /^signetimage([12])$/i.exec(el.getAttributeNS(W, 'name') || '');
      const logo = m && logos[m[1]];
      if (!logo) continue;
      const ext = EXT[logo.blob.type] || 'png';
      const media = `word/media/logo${m[1]}.${ext}`;
      zip.file(media, await logo.blob.arrayBuffer());
      // relation
      const relPath = part.replace('word/', 'word/_rels/') + '.rels';
      const relDoc = zip.file(relPath) ? xml(await zip.file(relPath).async('string'))
        : xml('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>');
      const rid = `rIdLogo${m[1]}`;
      const rel = relDoc.createElementNS(relDoc.documentElement.namespaceURI, 'Relationship');
      rel.setAttribute('Id', rid);
      rel.setAttribute('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image');
      rel.setAttribute('Target', `media/logo${m[1]}.${ext}`);
      relDoc.documentElement.appendChild(rel);
      zip.file(relPath, ser.serializeToString(relDoc));
      // type de contenu
      const ct = xml(await zip.file('[Content_Types].xml').async('string'));
      if (![...ct.getElementsByTagName('Default')].some((d) => d.getAttribute('Extension') === ext)) {
        const d = ct.createElementNS(ct.documentElement.namespaceURI, 'Default');
        d.setAttribute('Extension', ext);
        d.setAttribute('ContentType', logo.blob.type === 'image/jpg' ? 'image/jpeg' : logo.blob.type);
        ct.documentElement.appendChild(d);
        zip.file('[Content_Types].xml', ser.serializeToString(ct));
      }
      // Logos harmonisés pour l'impression : même cadre maximal, proportions conservées.
      // Cadre compact de 1,35 × 0,55 pouces, quelle que soit la taille du fichier source.
      const maxW = 1.35 * 914400;
      const maxH = 0.55 * 914400;
      const scale = Math.min(maxW / (logo.w * 9525), maxH / (logo.h * 9525), 1);
      const logoW = Math.round(logo.w * 9525 * scale);
      const logoH = Math.round(logo.h * 9525 * scale);
      const id = el.getAttributeNS(W, 'id');
      for (let n = el.nextSibling; n && !(n.localName === 'bookmarkEnd' && n.getAttributeNS(W, 'id') === id);) {
        const next = n.nextSibling;
        if (n.localName === 'r') n.parentNode.removeChild(n);
        n = next;
      }
      const run = doc.importNode(xml(drawingXml(rid, 100 + Number(m[1]), logoW, logoH)).documentElement, true);
      el.parentNode.insertBefore(run, el.nextSibling);
      changed = true;
    }
    if (changed) zip.file(part, ser.serializeToString(doc));
  }
}

/** Prépare un modèle : y insère les logos du bailleur (une seule fois par modèle). */
export async function prepareTemplate(blob, profile) {
  const zip = await JSZip.loadAsync(await blob.arrayBuffer());
  const logos = {};
  for (const [k, field] of [['1', 'logoEntity'], ['2', 'logoClient']]) {
    const b = profile[field];
    if (b) logos[k] = { blob: b, ...(await imageInfo(b)) };
  }
  if (Object.keys(logos).length) await insertLogos(zip, logos);
  return zip.generateAsync({ type: 'uint8array' });
}

/** Valeurs des signets pour une ligne de données. */
export function valuesFor(row) {
  return {
    znnumpassage: row.passage,
    zndateintervention: row.dateLong,
    zncreneau: row.horaire,
    zncodeprogramme: row.code,
    znadresse1: row.adresse1,
    zncpcommune: row.cp,
    zntypeintervention: row.type,
    znadresseintervention: row.adresse,
  };
}

export async function fillTemplate(preparedBytes, row) {
  const zip = await JSZip.loadAsync(preparedBytes);
  const values = valuesFor(row);
  const parts = Object.keys(zip.files).filter((n) => /^word\/(document|header\d*|footer\d*)\.xml$/.test(n));
  let boxes = [];
  for (const part of parts) {
    const doc = xml(await zip.file(part).async('string'));
    fillBookmarks(doc, values);
    if (part === 'word/document.xml') { mergeBorders(doc); boxes = extractTextBoxes(doc); keepEmptyParagraphHeight(doc); }
    zip.file(part, ser.serializeToString(doc));
  }
  return { bytes: await zip.generateAsync({ type: 'uint8array' }), boxes };
}

/** Les puces des modèles utilisent la police Wingdings/Symbol, absente des navigateurs : on les remplace par des symboles Unicode. */
const BULLETS = { f0d8: '➢', f0a7: '▪', f0fc: '✓', f0b7: '•', f06c: '●', f06e: '■', f0a8: '◻', f076: '❖', f0e0: '➔' };
function fixSymbolBullets(host) {
  host.querySelectorAll('style').forEach((st) => {
    const css = st.textContent;
    if (!/[\uF000-\uF0FF]/.test(css)) return;
    st.textContent = css.replace(/[^{}]*:before\s*\{[^}]*\}/g, (rule) => {
      const m = /content:\s*"([\uF000-\uF0FF])/.exec(rule);
      const ch = m && BULLETS[m[1].codePointAt(0).toString(16)];
      return ch ? rule.replace(m[1], ch).replace(/font-family:[^;}]*;?/i, '') : rule;
    });
  });
}

/** Les styles d'un modèle sont identiques pour tous les avis : on ne les garde qu'une fois (styleHost). */
/** Fichier Word complet (comme la macro du V5) : signets remplis, logos en place, zones de texte intactes. */
export async function filledDocx(preparedBytes, row) {
  if (!row?.dateLong) throw new Error('Date d’intervention absente de la ligne Excel importée.');
  const zip = await JSZip.loadAsync(preparedBytes);
  const values = valuesFor(row);
  const completed = new Set();
  for (const part of Object.keys(zip.files).filter((n) => /^word\/(document|header\d*|footer\d*)\.xml$/.test(n))) {
    const doc = xml(await zip.file(part).async('string'));
    for (const key of fillBookmarks(doc, values)) completed.add(key);
    zip.file(part, ser.serializeToString(doc));
  }
  // Ne jamais laisser une ancienne date inscrite dans le modèle Word être exportée.
  if (!completed.has('zndateintervention')) {
    throw new Error('Le modèle Word ne contient pas le signet de date « zndateintervention ». Vérifie le modèle : aucun avis ne sera généré avec une ancienne date.');
  }
  return zip.generateAsync({ type: 'uint8array' });
}

export async function renderAvis(preparedBytes, row, container, styleHost) {
  const { bytes, boxes } = await fillTemplate(preparedBytes, row);
  const wrap = document.createElement('div');
  wrap.className = 'doc';
  const measure = document.getElementById('measure'); // zone hors écran : la mise en page doit être calculée
  measure.appendChild(wrap);
  await renderAsync(bytes, wrap, styleHost || document.createElement('div'), {
    inWrapper: false, breakPages: false, renderHeaders: true, renderFooters: true,
    renderFootnotes: true, useBase64URL: true,
  });
  if (styleHost) fixSymbolBullets(styleHost);
  // Logo de droite : Word le cale sur un taquet de tabulation à droite, que docx-preview ignore
  wrap.querySelectorAll('header p').forEach((p) => {
    const imgs = p.querySelectorAll('img');
    if (imgs.length >= 2) { p.style.display = 'flow-root'; const last = imgs[imgs.length - 1]; (last.closest('div') || last).style.cssFloat = 'right'; }
  });
  // Interligne « simple » de Word = interligne naturel de la police (docx-preview le fige à 1)
  wrap.querySelectorAll('p').forEach((p) => { if (p.style.lineHeight === '1') p.style.lineHeight = 'normal'; });
  drawTextBoxes(wrap, boxes);
  trimOverflow(wrap);
  container.innerHTML = '';
  container.appendChild(wrap);
  return wrap;
}

/** Modèle du profil correspondant à une ligne : règle précise (type + passage) avant règle générale. */
export function pickTemplate(profile, row) {
  const t = norm(row.type), p = norm(row.passage);
  const list = profile.templates || [];
  return list.find((x) => norm(x.type) === t && x.passage && norm(x.passage) === p)
    || list.find((x) => norm(x.type) === t && !x.passage) || null;
}
