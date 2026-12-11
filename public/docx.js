// Fills the tokenised Seventy7 call sheet template (assets/call-sheet-template.docx).
// Works in the browser (DOMParser, XMLSerializer, window.JSZip) and in Node tests
// when those three are passed in.
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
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

export async function buildCallSheetDocx(template, data, env = globalThis) {
  const JSZip = env.JSZip;
  const zip = await JSZip.loadAsync(template);
  const xml = await zip.file('word/document.xml').async('string');
  const doc = new env.DOMParser().parseFromString(xml, 'application/xml');
  for (const name of LISTS) repeatRows(doc, name, data[name] || []);
  fill(doc.documentElement, data.fields || {}, new Set());
  zip.file('word/document.xml', new env.XMLSerializer().serializeToString(doc));
  // Sensible document title for the file properties.
  const core = zip.file('docProps/core.xml');
  if (core) {
    const c = await core.async('string');
    const safe = String(data.fields?.title || 'Call sheet').replace(/[&<>]/g, s => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' }[s]));
    zip.file('docProps/core.xml', /<dc:title>/.test(c) ? c.replace(/<dc:title>[\s\S]*?<\/dc:title>/, `<dc:title>${safe}</dc:title>`) : c);
  }
  return zip.generateAsync({ type: env.Blob ? 'blob' : 'nodebuffer', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
}
