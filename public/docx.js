// Fills the tokenised Seventy7 call sheet template (assets/call-sheet-template.docx).
// Works in the browser (DOMParser, XMLSerializer, window.JSZip) and in Node tests
// when those three are passed in.
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const LISTS = ['crew', 'talent', 'client', 'schedule'];

function textNodes(el) { return [...el.getElementsByTagNameNS(W, 't')]; }
function paraOf(node) { let p = node; while (p && p.localName !== 'p') p = p.parentNode; return p; }

function writeText(t, value) {
  const lines = String(value ?? '').split('\n');
  t.textContent = lines[0];
  t.setAttribute('xml:space', 'preserve');
  const run = t.parentNode;
  let after = t;
  for (const line of lines.slice(1)) {
    const br = run.ownerDocument.createElementNS(W, 'w:br');
    const next = run.ownerDocument.createElementNS(W, 'w:t');
    next.setAttribute('xml:space', 'preserve');
    next.textContent = line;
    run.insertBefore(br, after.nextSibling);
    run.insertBefore(next, br.nextSibling);
    after = next;
  }
}

// Replace {{key}} tokens inside one element. A paragraph whose only content is an
// empty optional token (detail lines) is removed so blank lines do not appear.
function fill(el, values, optional) {
  for (const t of textNodes(el)) {
    const raw = t.textContent;
    if (!raw.includes('{{')) continue;
    const whole = raw.match(/^\{\{([\w.]+)\}\}$/);
    if (whole) {
      const value = values[whole[1]] ?? '';
      if (!String(value).trim() && optional.has(whole[1])) {
        const p = paraOf(t);
        const cell = p?.parentNode;
        // keep at least one paragraph in a table cell
        if (p && cell && cell.getElementsByTagNameNS(W, 'p').length > 1) { cell.removeChild(p); continue; }
      }
      writeText(t, value);
    } else {
      writeText(t, raw.replace(/\{\{([\w.]+)\}\}/g, (_, k) => values[k] ?? ''));
    }
  }
}

function repeatRows(doc, name, items) {
  const rows = [...doc.getElementsByTagNameNS(W, 'tr')].filter(tr => textNodes(tr).some(t => t.textContent.includes(`{{${name}.`)));
  for (const template of rows) {
    const table = template.parentNode;
    const list = items.length ? items : [{}];
    for (const item of list) {
      const row = template.cloneNode(true);
      const values = Object.fromEntries(Object.entries(item).map(([k, v]) => [`${name}.${k}`, v]));
      fill(row, values, new Set([`${name}.detail`]));
      table.insertBefore(row, template);
    }
    table.removeChild(template);
  }
}

// Client logo, top right. The template gives it a 4.3cm wide slot level with the Seventy7 logo.
// Every logo gets about the same area, so a round crest and a long wordmark carry equal weight.
const EMU = 360000; // Word units per cm
const LOGO = { width: 4.327, height: 1.7, area: 3.45, right: 19.897, middle: 1.417 };
export function logoSize(w, h) {
  const ratio = w / h;
  let width = Math.sqrt(LOGO.area * ratio);
  width = Math.min(width, LOGO.width, LOGO.height * ratio);
  return { width, height: width / ratio }; // cm
}
async function placeLogo(zip, logo, env) {
  const path = 'word/header1.xml';
  const doc = new env.DOMParser().parseFromString(await zip.file(path).async('string'), 'application/xml');
  const props = [...doc.getElementsByTagNameNS(WP, 'docPr')].find(n => n.getAttribute('name') === 'ClientLogo');
  if (!props) return;
  const anchor = props.parentNode;
  if (!logo) {
    let run = anchor; while (run.localName !== 'r') run = run.parentNode;
    run.parentNode.removeChild(run);
  } else {
    const size = logoSize(logo.w, logo.h), emu = cm => String(Math.round(cm * EMU));
    const sized = [...anchor.getElementsByTagNameNS(WP, 'extent'), ...[...anchor.getElementsByTagNameNS(A, 'ext')].filter(n => n.hasAttribute('cx'))];
    for (const n of sized) { n.setAttribute('cx', emu(size.width)); n.setAttribute('cy', emu(size.height)); }
    const [across, down] = [...anchor.getElementsByTagNameNS(WP, 'posOffset')];
    across.textContent = emu(LOGO.right - size.width);
    down.textContent = emu(LOGO.middle - size.height / 2);
    props.setAttribute('descr', `${logo.name || 'Client'} logo`);
    zip.file('word/media/client-logo.png', logo.bytes);
  }
  zip.file(path, new env.XMLSerializer().serializeToString(doc));
}

export async function buildCallSheetDocx(template, data, env = globalThis) {
  const JSZip = env.JSZip;
  const zip = await JSZip.loadAsync(template);
  const xml = await zip.file('word/document.xml').async('string');
  const doc = new env.DOMParser().parseFromString(xml, 'application/xml');
  for (const name of LISTS) repeatRows(doc, name, data[name] || []);
  fill(doc.documentElement, data.fields || {}, new Set());
  zip.file('word/document.xml', new env.XMLSerializer().serializeToString(doc));
  await placeLogo(zip, data.logo, env);
  // Sensible document title for the file properties.
  const core = zip.file('docProps/core.xml');
  if (core) {
    const c = await core.async('string');
    const safe = String(data.fields?.title || 'Call sheet').replace(/[&<>]/g, s => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' }[s]));
    zip.file('docProps/core.xml', /<dc:title>/.test(c) ? c.replace(/<dc:title>[\s\S]*?<\/dc:title>/, `<dc:title>${safe}</dc:title>`) : c);
  }
  return zip.generateAsync({ type: env.Blob ? 'blob' : 'nodebuffer', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
}
