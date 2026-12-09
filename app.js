/*
 * app.js: combines PDFs, images, emails (.eml) and Outlook messages (.msg)
 * into ONE downloadable PDF. Everything runs in the user's browser.
 *
 * CDN dependencies
 *  1. pdf-lib 1.17.1 (classic <script> in index.html, global window.PDFLib)
 *     Builds the output PDF: copies pages, places images, draws text, saves the file.
 *  2. postal-mime 2.7.6 (ES module, loaded on demand from jsdelivr)
 *     Parses standard .eml email files: headers, text/HTML body, attachments.
 *  3. @kenjiuno/msgreader 1.22.0 (ES module, loaded on demand from jsdelivr)
 *     Parses Outlook .msg files, which use Microsoft's binary OLE (CFB) format.
 *
 * The two parsers load only when an .eml or .msg file is processed, so a
 * CDN problem with one of them does not stop PDFs or images from working.
 */

const { PDFDocument, PDFName, StandardFonts, rgb } = window.PDFLib || {};

// ---------------------------------------------------------------------------
// Settings
// ---------------------------------------------------------------------------
const PAGE_SIZES = { A4: [595.28, 841.89], LETTER: [612, 792] }; // points (72 per inch)
const MARGIN = 24;            // page margin in points (about 1/3 inch)
const LINE_FACTOR = 1.35;     // line height relative to font size
const MAX_IMAGE_SIDE = 2000;  // images are shrunk so the longest side is at most this many pixels
const JPEG_QUALITY = 0.85;    // 0 to 1; lower gives a smaller file

const CDN = {
  postalMime: 'https://cdn.jsdelivr.net/npm/postal-mime@2.7.6/+esm',
  msgReader: 'https://cdn.jsdelivr.net/npm/@kenjiuno/msgreader@1.22.0/+esm',
};

const IMAGE_TYPES = {
  jpg: 'image/jpeg', jpeg: 'image/jpeg', png: 'image/png', gif: 'image/gif', webp: 'image/webp',
};

// ---------------------------------------------------------------------------
// State and DOM references
// ---------------------------------------------------------------------------
const $ = (selector) => document.querySelector(selector);
const els = {
  fileInput: $('#fileInput'),
  dropzone: $('#dropzone'),
  rows: $('#fileRows'),
  empty: $('#emptyMsg'),
  count: $('#fileCount'),
  pageSize: $('#pageSize'),
  attachments: $('#includeAttachments'),
  process: $('#processBtn'),
  download: $('#downloadBtn'),
  clear: $('#clearBtn'),
  progressWrap: $('#progressWrap'),
  progressBar: $('#progressBar'),
  progressText: $('#progressText'),
  result: $('#resultBox'),
  indexTitle: $('#indexTitle'),
  indexNote: $('#indexNote'),
};

const STATUS_TEXT = { ready: 'Ready', done: 'Included', skipped: 'Skipped' };

let items = [];      // { id, file, name, size, type, status, error }
let nextId = 1;
let busy = false;    // true while a PDF is being created
let output = null;   // { blob, url, name, pages } once a PDF is ready
let dragFrom = null; // row index being dragged

class UserError extends Error {} // errors whose message is safe to show to the user

// ---------------------------------------------------------------------------
// Small helpers
// ---------------------------------------------------------------------------
const tick = () => new Promise((resolve) => setTimeout(resolve, 0)); // lets the UI repaint

/** Tiny DOM builder: h('button', {onclick: fn}, 'Text') */
function h(tag, props = {}, ...children) {
  const node = document.createElement(tag);
  for (const [key, value] of Object.entries(props)) {
    if (value === false || value === null || value === undefined) continue;
    if (key.startsWith('on')) node.addEventListener(key.slice(2), value);
    else if (key === 'class') node.className = value;
    else node.setAttribute(key, value === true ? '' : value);
  }
  for (const child of children.flat()) {
    if (child === null || child === undefined || child === false) continue;
    node.append(child instanceof Node ? child : document.createTextNode(String(child)));
  }
  return node;
}

function extOf(name) {
  return (String(name).split('.').pop() || '').toLowerCase();
}

function formatBytes(n) {
  if (n === null || n === undefined) return '';
  if (n < 1024) return `${n} B`;
  if (n < 1024 * 1024) return `${(n / 1024).toFixed(1)} KB`;
  return `${(n / 1024 / 1024).toFixed(1)} MB`;
}

function fileStamp() {
  const d = new Date();
  const p = (n) => String(n).padStart(2, '0');
  return `${d.getFullYear()}${p(d.getMonth() + 1)}${p(d.getDate())}-${p(d.getHours())}${p(d.getMinutes())}`;
}

function formatDate(value) {
  if (!value) return '';
  const d = value instanceof Date ? value : new Date(value);
  return Number.isNaN(d.getTime()) ? String(value) : d.toLocaleString();
}

function formatAddress(a) {
  if (!a) return '';
  if (typeof a === 'string') return a;
  if (a.group) return `${a.name || 'Group'}: ${formatAddressList(a.group)}`;
  if (a.name && a.address) return `${a.name} <${a.address}>`;
  return a.address || a.name || '';
}

function formatAddressList(list) {
  return (list || []).map(formatAddress).filter(Boolean).join(', ');
}

function toBytes(content) {
  if (!content) return null;
  return content instanceof Uint8Array ? content : new Uint8Array(content);
}

/** Converts text to characters that the built-in PDF fonts can draw (WinAnsi set). */
function sanitize(value) {
  return String(value ?? '')
    .replace(/\t/g, '    ')
    .replace(/\r\n?/g, '\n')
    .replace(/[‘’]/g, "'")
    .replace(/[“”]/g, '"')
    .replace(/[–—]/g, '-')
    .replace(/…/g, '...')
    .replace(/•/g, '*')
    .replace(/€/g, 'EUR')
    .replace(/[^\n\x20-\x7E\xA0-\xFF]/g, '?');
}

/** Word-wraps text to a maximum width, breaking very long words if needed. */
function wrapText(text, font, size, maxWidth) {
  const lines = [];
  for (const paragraph of String(text).split('\n')) {
    if (paragraph.trim() === '') { lines.push(''); continue; }
    let line = '';
    for (const word of paragraph.split(/\s+/).filter(Boolean)) {
      const candidate = line ? `${line} ${word}` : word;
      if (font.widthOfTextAtSize(candidate, size) <= maxWidth) { line = candidate; continue; }
      if (line) lines.push(line);
      line = '';
      for (const ch of word) {
        const test = line + ch;
        if (line && font.widthOfTextAtSize(test, size) > maxWidth) { lines.push(line); line = ch; }
        else line = test;
      }
    }
    lines.push(line);
  }
  return lines;
}

/** Shortens text with "..." so it fits within maxWidth. */
function fit(value, font, size, maxWidth) {
  let t = sanitize(value);
  if (font.widthOfTextAtSize(t, size) <= maxWidth) return t;
  while (t.length > 1 && font.widthOfTextAtSize(`${t}...`, size) > maxWidth) t = t.slice(0, -1);
  return `${t}...`;
}

/** Converts an HTML email body into plain text (formatting is simplified). */
function htmlToText(html) {
  if (!html) return '';
  const doc = new DOMParser().parseFromString(String(html), 'text/html'); // scripts do not run
  doc.querySelectorAll('script, style, head, title, meta, link').forEach((n) => n.remove());
  doc.querySelectorAll('br').forEach((n) => n.replaceWith('\n'));
  doc.querySelectorAll('p, div, tr, li, h1, h2, h3, h4, h5, h6, table, blockquote')
    .forEach((n) => { n.before('\n'); n.after('\n'); });
  doc.querySelectorAll('td, th').forEach((n) => n.after(' | '));
  return (doc.body ? doc.body.textContent : '')
    .replace(/[ \t]+\n/g, '\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

/** Loads an ES module from a CDN once and caches it. */
const moduleCache = {};
function loadModule(url, label) {
  if (!moduleCache[url]) {
    moduleCache[url] = import(url).catch(() => {
      delete moduleCache[url];
      throw new UserError(`The ${label} did not load. Check your internet connection and try again.`);
    });
  }
  return moduleCache[url];
}

// ---------------------------------------------------------------------------
// File type detection
// ---------------------------------------------------------------------------
function detectType(file) {
  const ext = extOf(file.name);
  if (ext === 'pdf' || file.type === 'application/pdf') return { kind: 'pdf', label: 'PDF' };
  if (ext === 'msg') return { kind: 'msg', label: 'Outlook message (.msg)' };
  if (ext === 'eml' || file.type === 'message/rfc822') return { kind: 'eml', label: 'Email (.eml)' };
  if (IMAGE_TYPES[ext]) return { kind: 'image', label: `Image (${ext.toUpperCase()})` };
  return { kind: 'unsupported', label: ext ? `.${ext} file` : 'Unknown file' };
}

function kindFromName(name) {
  const ext = extOf(name);
  if (ext === 'pdf') return 'pdf';
  if (IMAGE_TYPES[ext]) return 'image';
  return null;
}

function mimeFor(name, fallback = '') {
  return IMAGE_TYPES[extOf(name)] || fallback;
}

// ---------------------------------------------------------------------------
// Adding, reordering and removing files
// ---------------------------------------------------------------------------
function addFiles(fileList) {
  if (busy) return showResult('Please wait until the current PDF finishes.', 'info');
  const files = Array.from(fileList || []); // copy now; the input is cleared afterwards
  if (!files.length) return;
  for (const file of files) {
    const type = detectType(file);
    const unsupported = type.kind === 'unsupported';
    items.push({
      id: nextId++,
      file,
      name: file.name,
      size: file.size,
      type,
      status: unsupported ? 'skipped' : 'ready',
      error: unsupported ? 'Unsupported file type. It will be skipped.' : '',
      description: '', // optional text shown in the index
    });
  }
  itemsChanged();
}

function moveItem(from, to) {
  if (busy || from === to || to < 0 || to >= items.length) return;
  const [moved] = items.splice(from, 1);
  items.splice(to, 0, moved);
  itemsChanged();
}

function removeItem(index) {
  if (busy) return;
  items.splice(index, 1);
  itemsChanged();
}

function clearAll() {
  if (busy) return;
  items = [];
  itemsChanged();
}

/** Called whenever the list or options change: the old output no longer matches. */
function itemsChanged() {
  invalidateOutput();
  render();
}

function invalidateOutput() {
  if (output) URL.revokeObjectURL(output.url);
  output = null;
  items.forEach((item) => {
    if (item.type.kind !== 'unsupported') { item.status = 'ready'; item.error = ''; }
  });
  els.result.hidden = true;
}

// ---------------------------------------------------------------------------
// Rendering the file table
// ---------------------------------------------------------------------------
function render() {
  els.rows.replaceChildren(...items.map((item, index) => buildRow(item, index)));
  els.empty.hidden = items.length > 0;
  els.count.textContent = items.length ? `${items.length} file${items.length === 1 ? '' : 's'}` : '';
  updateControls();
}

function buildRow(item, index) {
  const last = items.length - 1;
  const row = h('tr', {
    draggable: 'true',
    class: 'row-item',
  },
    h('td', { class: 'num' }, index + 1),
    h('td', {},
      h('input', {
        type: 'text', class: 'desc-input', maxlength: '200', placeholder: 'Optional',
        value: item.description || '', disabled: busy, 'aria-label': `Description for ${item.name}`,
        oninput: (e) => { item.description = e.target.value; markOutputStale(); },
      }),
    ),
    h('td', { class: 'name', title: item.name }, item.name),
    h('td', {}, item.type.label),
    h('td', { class: 'num' }, formatBytes(item.size)),
    h('td', {},
      h('span', { class: `badge badge-${item.status}` }, STATUS_TEXT[item.status]),
      item.error ? h('div', { class: 'error-text' }, item.error) : null,
    ),
    h('td', { class: 'actions' },
      h('button', {
        class: 'icon', title: 'Move up', 'aria-label': 'Move up',
        disabled: index === 0 || busy, onclick: () => moveItem(index, index - 1),
      }, '▲'),
      ' ',
      h('button', {
        class: 'icon', title: 'Move down', 'aria-label': 'Move down',
        disabled: index === last || busy, onclick: () => moveItem(index, index + 1),
      }, '▼'),
    ),
    h('td', {},
      h('button', {
        class: 'icon danger', title: 'Remove', 'aria-label': 'Remove file',
        disabled: busy, onclick: () => removeItem(index),
      }, '✕'),
    ),
  );

  // Drag-and-drop reordering (desktop browsers; on phones use the ▲ ▼ buttons)
  row.addEventListener('dragstart', (e) => {
    dragFrom = index;
    e.dataTransfer.effectAllowed = 'move';
    e.dataTransfer.setData('text/plain', item.name); // needed by Firefox
    row.classList.add('dragging');
  });
  row.addEventListener('dragend', () => {
    dragFrom = null;
    row.classList.remove('dragging');
    els.rows.querySelectorAll('.drop-target').forEach((r) => r.classList.remove('drop-target'));
  });
  row.addEventListener('dragover', (e) => {
    if (dragFrom === null) return; // ignore files dragged from the desktop here
    e.preventDefault();
    row.classList.add('drop-target');
  });
  row.addEventListener('dragleave', () => row.classList.remove('drop-target'));
  row.addEventListener('drop', (e) => {
    if (dragFrom === null) return;
    e.preventDefault();
    const from = dragFrom;
    dragFrom = null;
    moveItem(from, index);
  });
  return row;
}

function updateControls() {
  const hasSupported = items.some((i) => i.type.kind !== 'unsupported');
  els.process.disabled = busy || !hasSupported;
  els.download.disabled = busy || !output;
  els.clear.disabled = busy || items.length === 0;
  els.pageSize.disabled = busy;
  els.attachments.disabled = busy;
  els.indexTitle.disabled = busy;
  els.indexNote.disabled = busy;
}

/** Typing a description changes the index, so any finished PDF is out of date. */
function markOutputStale() {
  if (!output) return;
  URL.revokeObjectURL(output.url);
  output = null;
  els.result.hidden = true;
  updateControls();
}

function showResult(text, kind = 'info') {
  els.result.textContent = text;
  els.result.className = `result ${kind}`;
  els.result.hidden = false;
}

function setProgress(fraction, text) {
  els.progressBar.style.width = `${Math.round(fraction * 100)}%`;
  els.progressText.textContent = text;
}

// ---------------------------------------------------------------------------
// Building the combined PDF
// ---------------------------------------------------------------------------
async function createPdf() {
  if (busy) return;
  if (!items.some((i) => i.type.kind !== 'unsupported')) {
    return showResult('Add at least one supported file first.', 'error');
  }
  if (!PDFDocument) {
    return showResult('The PDF engine did not load. Check your internet connection and reload the page.', 'error');
  }

  busy = true;
  invalidateOutput();
  const opts = {
    pageSize: els.pageSize.value,
    includeAttachments: els.attachments.checked,
    indexTitle: els.indexTitle.value.trim(),
    indexNote: els.indexNote.value.trim(),
  };
  els.progressWrap.hidden = false;
  setProgress(0, 'Starting…');
  render();

  try {
    // 1) Turn each file into its own small PDF, in the user's order
    const parts = [];
    for (let i = 0; i < items.length; i++) {
      const item = items[i];
      setProgress(0.8 * (i / items.length), `Processing ${item.name} (${i + 1} of ${items.length})…`);
      if (item.type.kind === 'unsupported') continue;
      await tick();
      try {
        const part = await renderItem(item, opts);
        parts.push({ item, doc: part.doc, subs: part.subs, pages: part.doc.getPageCount() });
        item.status = 'done';
        item.error = '';
      } catch (err) {
        console.error(`Failed to process ${item.name}:`, err);
        item.status = 'skipped';
        item.error = err instanceof UserError
          ? err.message
          : 'Could not read this file. It may be corrupted or in an unsupported format.';
      }
      render();
    }
    if (!parts.length) {
      throw new UserError('None of the files could be processed. See the Status column for reasons.');
    }

    // 2) Build the index page (its size depends on the page numbers, so it is laid out first)
    setProgress(0.85, 'Building the index page…');
    await tick();
    const { doc: indexDoc, links } = await buildIndex(parts, opts.pageSize, opts);

    // 3) Assemble: index first, then each file in order
    const out = await PDFDocument.create();
    out.setTitle('Combined document');
    out.setCreator('Combine Files into One PDF');
    out.setCreationDate(new Date());
    for (const page of await out.copyPages(indexDoc, indexDoc.getPageIndices())) out.addPage(page);

    for (let k = 0; k < parts.length; k++) {
      setProgress(0.85 + 0.12 * (k / parts.length), `Adding ${parts[k].item.name} to the PDF…`);
      await tick();
      const pages = await out.copyPages(parts[k].doc, parts[k].doc.getPageIndices());
      for (const page of pages) out.addPage(page);
    }

    // 3b) Make each index row a clickable link to its file's first page.
    // The index was copied in as the first pages, so the link positions still match.
    for (const link of links) {
      const [x1, y1, x2, y2] = link.rect;
      const target = out.getPage(link.to);
      const annot = out.context.register(out.context.obj({
        Type: PDFName.of('Annot'),
        Subtype: PDFName.of('Link'),
        Rect: [x1, y1, x2, y2],
        Border: [0, 0, 0],
        Dest: [target.ref, PDFName.of('Fit')],
      }));
      out.getPage(link.from).node.addAnnot(annot);
    }

    // 4) Save, optimised with object streams for a smaller file
    setProgress(0.98, 'Saving PDF…');
    await tick();
    const bytes = await out.save({ useObjectStreams: true });
    const blob = new Blob([bytes], { type: 'application/pdf' });
    output = {
      blob,
      url: URL.createObjectURL(blob),
      name: `combined-${fileStamp()}.pdf`,
      pages: out.getPageCount(),
    };

    setProgress(1, 'Done');
    const skipped = items.filter((i) => i.status === 'skipped').length;
    showResult(
      `Done! Created a ${output.pages}-page PDF (${formatBytes(blob.size)}) from ${parts.length} file(s).` +
      (skipped ? ` ${skipped} file(s) were skipped. See the Status column for details.` : ''),
      skipped ? 'warn' : 'ok',
    );
  } catch (err) {
    console.error(err);
    showResult(
      err instanceof UserError ? err.message : 'Something went wrong while creating the PDF. Try fewer or smaller files.',
      'error',
    );
  } finally {
    busy = false;
    els.progressWrap.hidden = true;
    render();
  }
}

/** Turns one item into a PDF document. Returns { doc, subs }. */
async function renderItem(item, opts) {
  const bytes = new Uint8Array(await item.file.arrayBuffer());
  switch (item.type.kind) {
    case 'pdf':
      return { doc: await loadPdf(bytes), subs: [] };
    case 'image':
      return { doc: await imageDoc(bytes, mimeFor(item.name, item.file.type), opts.pageSize), subs: [] };
    case 'eml':
      return renderMail(await parseEml(bytes), opts);
    case 'msg':
      return renderMail(await parseMsg(bytes), opts);
    default:
      throw new UserError('Unsupported file type.');
  }
}

async function loadPdf(bytes) {
  let doc;
  try {
    doc = await PDFDocument.load(bytes, { ignoreEncryption: true });
  } catch {
    throw new UserError('This PDF could not be read. It may be corrupted or damaged.');
  }
  if (doc.getPageCount() === 0) throw new UserError('This PDF has no pages.');
  return doc;
}

// ---------------------------------------------------------------------------
// Images
// ---------------------------------------------------------------------------
/** Decodes any browser-readable image, shrinks it, and re-encodes it as JPEG (smaller file). */
async function prepareImage(bytes, mime) {
  const url = URL.createObjectURL(new Blob([bytes], { type: mime }));
  try {
    const img = await new Promise((resolve, reject) => {
      const el = new Image();
      el.onload = () => resolve(el);
      el.onerror = () => reject(new UserError('This image could not be opened. It may be corrupted or unsupported.'));
      el.src = url;
    });
    const w0 = img.naturalWidth;
    const h0 = img.naturalHeight;
    if (!w0 || !h0) throw new UserError('This image is empty or could not be decoded.');

    const scale = Math.min(1, MAX_IMAGE_SIDE / Math.max(w0, h0));
    const width = Math.max(1, Math.round(w0 * scale));
    const height = Math.max(1, Math.round(h0 * scale));

    const canvas = document.createElement('canvas');
    canvas.width = width;
    canvas.height = height;
    const ctx = canvas.getContext('2d');
    ctx.fillStyle = '#ffffff';           // transparent areas (PNG, GIF, WEBP) become white
    ctx.fillRect(0, 0, width, height);
    ctx.drawImage(img, 0, 0, width, height);

    const jpeg = await new Promise((resolve, reject) => canvas.toBlob(
      (b) => (b ? resolve(b) : reject(new UserError('This image could not be converted.'))),
      'image/jpeg',
      JPEG_QUALITY,
    ));
    return { bytes: new Uint8Array(await jpeg.arrayBuffer()), width, height };
  } finally {
    URL.revokeObjectURL(url);
  }
}

/** Creates a one-page PDF with the image scaled to fit the page (aspect ratio kept). */
async function imageDoc(bytes, mime, pageSize) {
  const image = await prepareImage(bytes, mime);
  const doc = await PDFDocument.create();
  const embedded = await doc.embedJpg(image.bytes);
  placeImagePage(doc, embedded, image.width, image.height, pageSize);
  return doc;
}

function placeImagePage(doc, embedded, imgW, imgH, pageSize) {
  const [pw, ph] = PAGE_SIZES[pageSize];
  const page = doc.addPage([pw, ph]);
  const scale = Math.min((pw - 2 * MARGIN) / imgW, (ph - 2 * MARGIN) / imgH);
  const dw = imgW * scale;
  const dh = imgH * scale;
  page.drawImage(embedded, { x: (pw - dw) / 2, y: (ph - dh) / 2, width: dw, height: dh });
}

// ---------------------------------------------------------------------------
// Email parsing (.eml via postal-mime, .msg via msgreader)
// Both produce the same shape: { from, to, cc, date, subject, body, attachments: [{name, bytes, size}] }
// ---------------------------------------------------------------------------
async function parseEml(bytes) {
  const mod = await loadModule(CDN.postalMime, 'email (.eml) reader');
  const PostalMime = mod.default || mod;
  let email;
  try {
    email = await PostalMime.parse(bytes);
  } catch {
    throw new UserError('This .eml file could not be read. It may be corrupted.');
  }
  return {
    from: formatAddress(email.from),
    to: formatAddressList(email.to),
    cc: formatAddressList(email.cc),
    date: formatDate(email.date),
    subject: email.subject || '(no subject)',
    body: email.text || htmlToText(email.html) || '',
    attachments: (email.attachments || []).map((a) => {
      const data = toBytes(a.content);
      return { name: a.filename || 'attachment', bytes: data, size: data ? data.byteLength : 0 };
    }),
  };
}

/** Reads the From/To/Cc/Date lines of an internet-style header block (first value wins). */
function parseHeaders(raw) {
  const out = {};
  let current = null;
  for (const line of String(raw || '').split(/\r?\n/)) {
    if (/^\s/.test(line) && current) { out[current] += ` ${line.trim()}`; continue; } // folded line
    const m = line.match(/^([A-Za-z-]+):\s*(.*)$/);
    if (m) {
      current = m[1].toLowerCase();
      if (!(current in out)) out[current] = m[2];
    } else {
      current = null;
    }
  }
  return { from: out.from, to: out.to, cc: out.cc, date: out.date };
}

async function parseMsg(bytes) {
  const mod = await loadModule(CDN.msgReader, 'Outlook (.msg) reader');
  const MsgReader = [mod.default, mod.default && mod.default.default, mod]
    .find((x) => typeof x === 'function');
  let reader;
  let info;
  try {
    reader = new MsgReader(bytes);
    info = reader.getFileData();
  } catch {
    throw new UserError('This .msg file could not be read. It may be corrupted or not an Outlook message.');
  }
  if (info.error) throw new UserError(`This .msg file could not be read: ${info.error}`);

  const headers = parseHeaders(info.headers);
  const recipientsOf = (type) => (info.recipients || [])
    .filter((r) => String(r.recipType || '').toLowerCase() === type)
    .map((r) => formatAddress({ name: r.name, address: r.email || r.smtpAddress }));

  const attachments = (info.attachments || []).map((a) => {
    let data = null;
    let name = a.fileName || 'attachment';
    try {
      const att = reader.getAttachment(a);
      data = toBytes(att.content);
      if (att.fileName) name = att.fileName;
    } catch (err) {
      console.warn('Could not read an attachment from the .msg file:', err);
    }
    return { name, bytes: data, size: data ? data.byteLength : a.contentLength || 0 };
  });

  const sender = formatAddress({
    name: info.senderName,
    address: info.senderEmail || info.senderSmtpAddress || info.sentRepresentingSmtpAddress,
  });
  if (!sender && !headers.from) {
    console.warn('.msg sender not found. Fields the reader returned:', Object.keys(info));
  }

  return {
    from: sender || headers.from || '',
    to: recipientsOf('to').join(', ') || headers.to || '',
    cc: recipientsOf('cc').join(', ') || headers.cc || '',
    date: formatDate(info.clientSubmitTime || info.messageDeliveryTime || info.creationTime || headers.date),
    subject: info.subject || '(no subject)',
    body: (info.body || '').trim(),
    attachments,
  };
}

// ---------------------------------------------------------------------------
// Email rendering
// ---------------------------------------------------------------------------
/** Lays out text on pages, adding new pages as needed. */
class PageWriter {
  constructor(doc, pageSize, fonts) {
    this.doc = doc;
    const [w, h] = PAGE_SIZES[pageSize];
    this.w = w;
    this.h = h;
    this.fonts = fonts;
    this.newPage();
  }

  newPage() {
    this.page = this.doc.addPage([this.w, this.h]);
    this.y = this.h - MARGIN;
  }

  get textWidth() {
    return this.w - 2 * MARGIN;
  }

  need(height) {
    if (this.y - height < MARGIN) this.newPage();
  }

  gap(points) {
    this.y -= points;
    if (this.y < MARGIN) this.newPage();
  }

  write(text, { font = 'regular', size = 10, indent = 0 } = {}) {
    const f = this.fonts[font];
    const lh = size * LINE_FACTOR;
    for (const line of wrapText(sanitize(text), f, size, this.textWidth - indent)) {
      this.need(lh);
      if (line) {
        this.page.drawText(line, { x: MARGIN + indent, y: this.y - size, size, font: f, color: rgb(0, 0, 0) });
      }
      this.y -= lh;
    }
  }

  /** A "Label: value" line with the value indented and wrapped. */
  row(label, value) {
    const size = 10;
    const lh = size * LINE_FACTOR;
    const valueX = MARGIN + 64;
    const lines = wrapText(sanitize(value || '-'), this.fonts.regular, size, this.textWidth - 64);
    lines.forEach((line, i) => {
      this.need(lh);
      if (i === 0) {
        this.page.drawText(sanitize(label), { x: MARGIN, y: this.y - size, size, font: this.fonts.bold, color: rgb(0, 0, 0) });
      }
      if (line) {
        this.page.drawText(line, { x: valueX, y: this.y - size, size, font: this.fonts.regular, color: rgb(0, 0, 0) });
      }
      this.y -= lh;
    });
  }

  rule() {
    this.need(12);
    const y = this.y - 4;
    this.page.drawLine({
      start: { x: MARGIN, y },
      end: { x: this.w - MARGIN, y },
      thickness: 0.8,
      color: rgb(0.7, 0.7, 0.7),
    });
    this.y -= 12;
  }
}

/** Decides what happens to each attachment: append (PDF/image), or only list it. */
async function prepareAttachments(list, opts) {
  const result = [];
  for (const att of list) {
    const kind = kindFromName(att.name);
    const base = { name: att.name, size: att.size, kind, doc: null };
    if (!att.bytes) {
      result.push({ ...base, status: 'could not be read' });
    } else if (!kind) {
      result.push({ ...base, status: 'listed only (file type not included)' });
    } else if (!opts.includeAttachments) {
      result.push({ ...base, status: 'listed only (option turned off)' });
    } else {
      try {
        const doc = kind === 'pdf'
          ? await loadPdf(att.bytes)
          : await imageDoc(att.bytes, mimeFor(att.name), opts.pageSize);
        result.push({ ...base, doc, status: 'included after this email' });
      } catch (err) {
        console.warn(`Could not include attachment ${att.name}:`, err);
        result.push({ ...base, status: 'could not be included' });
      }
    }
  }
  return result;
}

/** Creates the email pages, then appends any included attachments after them. */
async function renderMail(mail, opts) {
  const attachments = await prepareAttachments(mail.attachments, opts);

  const doc = await PDFDocument.create();
  const fonts = {
    regular: await doc.embedFont(StandardFonts.Helvetica),
    bold: await doc.embedFont(StandardFonts.HelveticaBold),
  };
  const w = new PageWriter(doc, opts.pageSize, fonts);

  w.write(mail.subject, { font: 'bold', size: 14 });
  w.gap(6);
  w.row('From:', mail.from);
  w.row('To:', mail.to);
  if (mail.cc) w.row('Cc:', mail.cc);
  w.row('Date:', mail.date);
  w.rule();
  w.write(mail.body || '(This message has no body text.)', { size: 10 });

  if (attachments.length) {
    w.gap(12);
    w.write(`Attachments (${attachments.length})`, { font: 'bold', size: 10 });
    for (const a of attachments) {
      w.write(`- ${a.name} (${formatBytes(a.size)}): ${a.status}`, { size: 10, indent: 12 });
    }
  }

  const subs = [];
  let offset = doc.getPageCount(); // attachment pages start after the email pages
  for (const a of attachments) {
    if (!a.doc) continue;
    const pages = await doc.copyPages(a.doc, a.doc.getPageIndices());
    for (const page of pages) doc.addPage(page);
    subs.push({ name: a.name, type: a.kind === 'pdf' ? 'PDF attachment' : 'Image attachment', offset });
    offset += pages.length;
  }
  return { doc, subs };
}

// ---------------------------------------------------------------------------
// Index page (table of contents)
// ---------------------------------------------------------------------------
/** Builds the start-page list. Each entry's page number is relative to the whole PDF. */
function makeEntries(parts, indexPages) {
  let page = indexPages + 1;
  return parts.map((p) => {
    const entry = {
      name: p.item.name,
      description: p.item.description || '',
      type: p.item.type.label,
      page,
      subs: p.subs.map((s) => ({ name: s.name, type: s.type, page: page + s.offset })),
    };
    page += p.pages;
    return entry;
  });
}

/** Repeats the layout until the index's own page count stops changing. */
async function buildIndex(parts, pageSize, meta = {}) {
  let indexPages = 1;
  for (let attempt = 0; attempt < 5; attempt++) {
    const entries = makeEntries(parts, indexPages);
    const total = indexPages + parts.reduce((sum, p) => sum + p.pages, 0);
    const { doc, links } = await drawIndex(entries, total, pageSize, meta);
    if (doc.getPageCount() === indexPages) return { doc, links };
    indexPages = doc.getPageCount();
  }
  throw new UserError('Could not lay out the index page.');
}

async function drawIndex(entries, totalPages, pageSize, meta = {}) {
  const doc = await PDFDocument.create();
  const regular = await doc.embedFont(StandardFonts.Helvetica);
  const bold = await doc.embedFont(StandardFonts.HelveticaBold);
  const [w, h] = PAGE_SIZES[pageSize];
  const black = rgb(0, 0, 0);
  const grey = rgb(0.4, 0.42, 0.47);
  const ROW = 18;
  // Column widths fit their content; the file name column takes the remaining space.
  const GAP = 14;
  const rightX = w - MARGIN;
  const usable = w - 2 * MARGIN;
  const widest = (values, font, size) =>
    Math.max(...values.map((v) => font.widthOfTextAtSize(sanitize(v), size)));
  const allRows = entries.flatMap((e) => [e, ...e.subs]);

  const noW = Math.max(bold.widthOfTextAtSize('No.', 10), widest(entries.map((_, i) => String(i + 1)), regular, 10)) + GAP;
  const descW = Math.min( // capped at 35% of the width so long descriptions do not squeeze the file name
    Math.max(bold.widthOfTextAtSize('Description', 10), widest(entries.map((e) => e.description || ''), regular, 9)) + GAP,
    usable * 0.35,
  );
  const pageW = Math.max(bold.widthOfTextAtSize('Start page', 10), widest(allRows.map((r) => String(r.page)), regular, 10));
  const typeW = Math.min( // capped at 25% of the width
    Math.max(bold.widthOfTextAtSize('Type', 10), widest(allRows.map((r) => r.type), regular, 9)) + GAP,
    usable * 0.25,
  );

  const noX = MARGIN;
  const descX = noX + noW;
  const nameX = descX + descW;
  const typeX = rightX - pageW - GAP - typeW;
  const nameW = typeX - nameX - GAP;
  const links = []; // clickable regions: { from, to, rect } (0-based page indexes)

  let page;
  let y;
  const newPage = () => { page = doc.addPage([w, h]); y = h - MARGIN; };
  const text = (str, x, baseline, font, size, color = black) => {
    if (!str) return;
    page.drawText(sanitize(str), { x, y: baseline, size, font, color });
  };
  const textRight = (str, rx, baseline, font, size, color = black) => {
    const t = sanitize(str);
    page.drawText(t, { x: rx - font.widthOfTextAtSize(t, size), y: baseline, size, font, color });
  };
  const ensure = (height) => { if (y - height < MARGIN) newPage(); };
  const drawRow = (no, desc, name, type, pageNo, font, size, color) => {
    const base = y - 13;
    text(no, noX, base, font, size, color);
    text(fit(desc, font, size - 1, descW), descX, base, font, size - 1, color);
    text(fit(name, font, size, nameW), nameX, base, font, size, color);
    text(fit(type, font, size, typeW - 10), typeX, base, font, size, color);
    textRight(String(pageNo), rightX, base, font, size, color);
    // The whole row is clickable and jumps to the file's first page
    links.push({ from: doc.getPageCount() - 1, to: pageNo - 1, rect: [MARGIN, y - ROW, rightX, y] });
  };

  newPage();
  // Top left: heading, then optional description, then the summary line
  text(fit(meta.indexTitle || 'Index', bold, 22, usable), MARGIN, y - 22, bold, 22);
  y -= 40;
  for (const line of wrapText(sanitize(meta.indexNote || ''), regular, 10, usable)) {
    if (!line) continue;
    text(line, MARGIN, y - 10, regular, 10);
    y -= 14;
  }
  if (meta.indexNote) y -= 14; // clear space below the description before the summary line
  text(`${entries.length} file(s), ${totalPages} page(s) in total, including this index`, MARGIN, y, regular, 10, grey);
  y -= 26;
  text('No.', noX, y - 12, bold, 10);
  text('Description', descX, y - 12, bold, 10);
  text('File name', nameX, y - 12, bold, 10);
  text('Type', typeX, y - 12, bold, 10);
  textRight('Start page', rightX, y - 12, bold, 10);
  page.drawLine({ start: { x: MARGIN, y: y - 16 }, end: { x: rightX, y: y - 16 }, thickness: 0.8, color: rgb(0.7, 0.7, 0.7) });
  y -= 22;

  entries.forEach((entry, i) => {
    ensure(ROW);
    drawRow(String(i + 1), entry.description, entry.name, entry.type, entry.page, regular, 10, black);
    y -= ROW;
    for (const sub of entry.subs) {
      ensure(ROW);
      drawRow('', '', `    ${sub.name}`, sub.type, sub.page, regular, 9, grey);
      y -= ROW;
    }
  });

  return { doc, links };
}

// ---------------------------------------------------------------------------
// Download
// ---------------------------------------------------------------------------
function downloadOutput() {
  if (!output) return;
  const a = h('a', { href: output.url, download: output.name });
  document.body.append(a);
  a.click();
  a.remove();
}

// ---------------------------------------------------------------------------
// Event wiring
// ---------------------------------------------------------------------------
els.dropzone.addEventListener('click', () => els.fileInput.click());
els.dropzone.addEventListener('keydown', (e) => {
  if (e.key === 'Enter' || e.key === ' ') {
    e.preventDefault();
    els.fileInput.click();
  }
});
els.fileInput.addEventListener('change', (e) => {
  addFiles(e.target.files);
  e.target.value = ''; // lets the same file be chosen again later
});

// Drag files from the desktop anywhere on the page
const hasFiles = (e) => e.dataTransfer && Array.from(e.dataTransfer.types || []).includes('Files');
window.addEventListener('dragenter', (e) => {
  if (!hasFiles(e)) return;
  e.preventDefault();
  els.dropzone.classList.add('active');
});
window.addEventListener('dragover', (e) => {
  if (!hasFiles(e)) return;
  e.preventDefault();
  e.dataTransfer.dropEffect = 'copy';
});
window.addEventListener('dragleave', (e) => {
  if (!e.relatedTarget) els.dropzone.classList.remove('active');
});
window.addEventListener('drop', (e) => {
  if (!hasFiles(e)) return;
  e.preventDefault();
  els.dropzone.classList.remove('active');
  addFiles(e.dataTransfer.files);
});

els.pageSize.addEventListener('change', itemsChanged);
els.attachments.addEventListener('change', itemsChanged);
els.indexTitle.addEventListener('input', markOutputStale);
els.indexNote.addEventListener('input', markOutputStale);
els.process.addEventListener('click', createPdf);
els.download.addEventListener('click', downloadOutput);
els.clear.addEventListener('click', clearAll);

render();
