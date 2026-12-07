/* XlsxPatch · edita un .xlsx existente a nivel XML conservando formato, formas, imágenes y gráficos.
   Funciona en navegador (DOMParser nativo) y en Node (con @xmldom/xmldom). Usa PizZip. */
(function (root) {
'use strict';
const isNode = typeof module !== 'undefined' && module.exports;
const PZ = () => root.PizZip || (isNode ? require('pizzip') : null);
const DP = () => root.DOMParser ? new root.DOMParser() : new (require('@xmldom/xmldom').DOMParser)();
const XS = () => root.XMLSerializer ? new root.XMLSerializer() : new (require('@xmldom/xmldom').XMLSerializer)();

const NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const NS_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS_PKG = 'http://schemas.openxmlformats.org/package/2006/relationships';
const NS_XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';

/* ---------- utilidades de referencias ---------- */
function colNum(s) { let n = 0; for (const ch of s.toUpperCase()) n = n * 26 + ch.charCodeAt(0) - 64; return n; }
function colName(n) { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
function splitRef(ref) { const m = /^\$?([A-Z]+)\$?(\d+)$/.exec(ref.toUpperCase()); if (!m) throw new Error('Referencia inválida: ' + ref); return { c: colNum(m[1]), r: +m[2] }; }
const refOf = (c, r) => colName(c) + r;
const xmlEsc = s => String(s).replace(/[&<>"]/g, ch => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[ch]));
const sheetKey = s => s.replace(/^'|'$/g, '').replace(/''/g, "'").toUpperCase();

/* Recorre las referencias A1 de una fórmula fuera de las cadenas. fn(sheetName|null, colAbs, col, rowAbs, row) -> texto */
const REF_RE = /((?:'(?:[^']|'')+'|[A-Za-z_][\w.]*)!)?(\$?)([A-Z]{1,3})(\$?)(\d{1,7})(?![\w(])/g;
function mapRefs(formula, fn) {
  const parts = formula.split('"');
  for (let i = 0; i < parts.length; i += 2) {
    parts[i] = parts[i].replace(REF_RE, (m, sh, ca, c, ra, r, off, str) => {
      const prev = off > 0 ? str[off - 1] : '';
      if (/[A-Za-z0-9_.]/.test(prev) && !sh) return m;      // parte de un nombre
      const sheet = sh ? sh.slice(0, -1) : null;
      return fn(sheet, ca, c, ra, +r, sh || '') ;
    });
  }
  return parts.join('"');
}
/* traslada referencias relativas (para copiar fórmulas de una fila a otra) */
function translateFormula(f, dRow, dCol) {
  return mapRefs(f, (sheet, ca, c, ra, r, sh) => {
    const nc = ca ? c : colName(colNum(c) + (dCol || 0));
    const nr = ra ? r : r + dRow;
    return sh + ca + nc + ra + nr;
  });
}

/* ---------- Libro ---------- */
class Workbook {
  constructor(buf) {
    const Z = PZ(); this.zip = new Z(buf);
    this.parser = DP(); this.ser = XS();
    this.docs = {};
    const wb = this.xml('xl/workbook.xml');
    const rels = this.xml('xl/_rels/workbook.xml.rels');
    const relMap = {};
    for (const r of Array.from(rels.getElementsByTagName('Relationship'))) relMap[r.getAttribute('Id')] = r.getAttribute('Target');
    this.sheetList = Array.from(wb.getElementsByTagNameNS(NS_MAIN, 'sheet')).map(s => {
      let t = relMap[s.getAttributeNS(NS_REL, 'id') || s.getAttribute('r:id')];
      t = t.startsWith('/') ? t.slice(1) : 'xl/' + t;
      return { name: s.getAttribute('name'), path: t };
    });
    this.sheets = {};
    this._sst = null;
  }
  has(p) { return !!this.zip.file(p); }
  text(p) { const f = this.zip.file(p); return f ? f.asText() : null; }
  xml(p) {
    if (!this.docs[p]) { const t = this.text(p); if (t == null) return null; this.docs[p] = this.parser.parseFromString(t, 'application/xml'); }
    return this.docs[p];
  }
  sharedStrings() {
    if (this._sst) return this._sst;
    const d = this.xml('xl/sharedStrings.xml'); this._sst = [];
    if (d) for (const si of Array.from(d.getElementsByTagNameNS(NS_MAIN, 'si'))) this._sst.push(Array.from(si.getElementsByTagNameNS(NS_MAIN, 't')).map(t => t.textContent).join(''));
    return this._sst;
  }
  sheet(name) {
    const k = name.toUpperCase();
    if (this.sheets[k]) return this.sheets[k];
    const s = this.sheetList.find(x => x.name.toUpperCase() === k);
    if (!s) throw new Error('No existe la hoja ' + name);
    return (this.sheets[k] = new Sheet(this, s.name, s.path));
  }
  relsOf(path) { const i = path.lastIndexOf('/'); return path.slice(0, i) + '/_rels/' + path.slice(i + 1) + '.rels'; }
  resolve(base, target) {
    if (target.startsWith('/')) return target.slice(1);
    const parts = base.split('/'); parts.pop();
    for (const seg of target.split('/')) { if (seg === '..') parts.pop(); else if (seg !== '.') parts.push(seg); }
    return parts.join('/');
  }
  relTargets(path, type) {
    const d = this.xml(this.relsOf(path)); if (!d) return [];
    return Array.from(d.getElementsByTagName('Relationship')).filter(r => !type || r.getAttribute('Type').endsWith('/' + type))
      .map(r => ({ id: r.getAttribute('Id'), path: this.resolve(path, r.getAttribute('Target')), el: r }));
  }
  /* aplica fn a todas las fórmulas del libro: fn(formula, ownerSheetName) */
  eachFormula(fn) {
    for (const s of this.sheetList) {
      const sh = this.sheet(s.name);
      for (const f of Array.from(sh.doc.getElementsByTagNameNS(NS_MAIN, 'f'))) {
        if (f.textContent) f.textContent = fn(f.textContent, s.name);
      }
    }
    const wb = this.xml('xl/workbook.xml');
    for (const dn of Array.from(wb.getElementsByTagNameNS(NS_MAIN, 'definedName'))) dn.textContent = fn(dn.textContent, null);
    for (const p of Object.keys(this.zip.files)) if (/^xl\/charts\/chart\d+\.xml$/.test(p)) {
      const d = this.xml(p);
      for (const f of Array.from(d.getElementsByTagName('c:f'))) f.textContent = fn(f.textContent, null);
    }
  }
  /* recalcula los valores en caché de las fórmulas (SUM, AVERAGE, IFERROR, MIN, MAX, ROUND, aritmética) para que
     el archivo muestre los números correctos aunque se abra sin recalcular (vista protegida, visores, celulares).
     Si una fórmula no se puede evaluar, se borra su valor viejo en vez de dejar un número equivocado. */
  recalcular() {
    for (const sh of this.sheetList) {
      const S = this.sheet(sh.name); if (!S || !S.doc) continue;
      if (S._expandShared) S._expandShared();
      const vals = new Map(), forms = [];
      for (const c of Array.from(S.doc.getElementsByTagNameNS(NS_MAIN, 'c'))) {
        const ref = c.getAttribute('r'); const f = c.getElementsByTagNameNS(NS_MAIN, 'f')[0];
        if (f && f.getAttribute('t') !== 'array' && f.textContent) { forms.push({ c, ref, f: f.textContent }); vals.set(ref, null); continue; }
        if (f) continue;
        const v = S.get(ref); if (v != null && v !== '') vals.set(ref, v);
      }
      if (!forms.length) continue;
      const res = new Map();
      for (let pass = 0; pass < 40; pass++) {
        let cambio = false;
        for (const x of forms) {
          let r; try { r = evalFormula(x.f, ref => vals.get(ref)); } catch (e) { r = { unsup: true }; }
          const prev = res.get(x.ref);
          if (!prev || !mismo(prev, r)) { res.set(x.ref, r); vals.set(x.ref, r && r.err ? r : (r && r.unsup ? null : r)); cambio = true; }
        }
        if (!cambio) break;
      }
      for (const x of forms) {
        const r = res.get(x.ref); const c = x.c;
        for (const v of Array.from(c.getElementsByTagNameNS(NS_MAIN, 'v'))) c.removeChild(v);
        c.removeAttribute('t');
        if (r == null || (r && r.unsup)) continue;
        const v = S.doc.createElementNS(NS_MAIN, 'v');
        if (r && r.err) { c.setAttribute('t', 'e'); v.textContent = r.err; }
        else if (typeof r === 'number') v.textContent = String(r);
        else if (typeof r === 'boolean') { c.setAttribute('t', 'b'); v.textContent = r ? '1' : '0'; }
        else { c.setAttribute('t', 'str'); v.textContent = String(r); }
        c.appendChild(v);
      }
    }
  }
  finalize() {
    try { this.recalcular(); } catch (e) { if (typeof console !== 'undefined') console.warn('recalcular', e); }
    // fuerza recálculo al abrir y elimina la cadena de cálculo (se reconstruye sola)
    const wb = this.xml('xl/workbook.xml');
    let cp = wb.getElementsByTagNameNS(NS_MAIN, 'calcPr')[0];
    if (!cp) { cp = wb.createElementNS(NS_MAIN, 'calcPr'); wb.documentElement.appendChild(cp); }
    cp.setAttribute('fullCalcOnLoad', '1');
    if (this.has('xl/calcChain.xml')) {
      this.zip.remove('xl/calcChain.xml');
      const rels = this.xml('xl/_rels/workbook.xml.rels');
      for (const r of Array.from(rels.getElementsByTagName('Relationship'))) if (/calcChain/.test(r.getAttribute('Type'))) r.parentNode.removeChild(r);
      const ct = this.xml('[Content_Types].xml');
      for (const o of Array.from(ct.getElementsByTagName('Override'))) if (/calcChain/.test(o.getAttribute('PartName'))) o.parentNode.removeChild(o);
    }
    for (const p in this.docs) this.zip.file(p, this.ser.serializeToString(this.docs[p]));
  }
  generate(type) { this.finalize(); return this.zip.generate({ type: type || 'uint8array', compression: 'DEFLATE', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }); }

  /* inserta n filas en la hoja `name` antes de la fila `at` (1-based), copiando el formato de la fila `tpl` */
  insertRows(name, at, n, tpl) {
    if (n <= 0) return;
    const S = this.sheet(name), key = name.toUpperCase();
    const shiftRow = r => (r >= at ? r + n : r);
    // 1. fórmulas y nombres definidos de todo el libro
    this.eachFormula((f, owner) => mapRefs(f, (sheet, ca, c, ra, r, sh) => {
      const target = sheet ? sheetKey(sheet) : (owner ? owner.toUpperCase() : null);
      if (target !== key) return sh + ca + c + ra + r;
      return sh + ca + c + ra + shiftRow(r);
    }));
    // 2. filas y celdas de la hoja
    const rows = S.rowEls();
    for (let i = rows.length - 1; i >= 0; i--) {
      const row = rows[i], r = +row.getAttribute('r');
      if (r >= at) {
        row.setAttribute('r', r + n);
        for (const c of Array.from(row.getElementsByTagNameNS(NS_MAIN, 'c'))) { const p = splitRef(c.getAttribute('r')); c.setAttribute('r', refOf(p.c, p.r + n)); }
      }
    }
    // 3. rangos (combinadas, formatos condicionales, validaciones, etc.)
    const shiftSq = sq => sq.split(/\s+/).filter(Boolean).map(rg => rg.split(':').map(x => { const p = splitRef(x); return refOf(p.c, shiftRow(p.r)); }).join(':')).join(' ');
    for (const tag of ['mergeCell', 'hyperlink', 'conditionalFormatting', 'dataValidation', 'autoFilter', 'protectedRange', 'selection']) {
      for (const el of Array.from(S.doc.getElementsByTagNameNS(NS_MAIN, tag))) {
        for (const at2 of ['ref', 'sqref']) if (el.getAttribute(at2)) { try { el.setAttribute(at2, shiftSq(el.getAttribute(at2))); } catch (e) {} }
      }
    }
    for (const el of Array.from(S.doc.getElementsByTagName('xm:sqref'))) { try { el.textContent = shiftSq(el.textContent); } catch (e) {} }
    for (const el of Array.from(S.doc.getElementsByTagName('xm:f'))) el.textContent = mapRefs(el.textContent, (sheet, ca, c, ra, r, sh) => sh + ca + c + ra + shiftRow(r));
    for (const br of Array.from(S.doc.getElementsByTagNameNS(NS_MAIN, 'brk'))) if (S.doc.getElementsByTagNameNS(NS_MAIN, 'rowBreaks')[0] && br.parentNode.localName === 'rowBreaks') br.setAttribute('id', shiftRow(+br.getAttribute('id')));
    // 4. dibujos (anclajes 0-based)
    for (const d of this.relTargets(S.path, 'drawing')) {
      const dd = this.xml(d.path);
      for (const tag of ['from', 'to']) for (const el of Array.from(dd.getElementsByTagNameNS(NS_XDR, tag))) {
        const rEl = el.getElementsByTagNameNS(NS_XDR, 'row')[0]; const r0 = +rEl.textContent;
        if (r0 + 1 >= at) rEl.textContent = r0 + n;
      }
    }
    // 5. nuevas filas con el formato de la plantilla
    const tplRow = S.row(tpl >= at ? tpl + n : tpl, false);
    const merges = S.merges().filter(m => { const a = splitRef(m.split(':')[0]), b = splitRef(m.split(':')[1] || m.split(':')[0]); return a.r === b.r && a.r === (tpl >= at ? tpl + n : tpl); });
    for (let k = 0; k < n; k++) {
      const rr = at + k, row = S.row(rr, true);
      if (tplRow) {
        for (const a of ['ht', 'customHeight', 'spans', 's', 'customFormat']) if (tplRow.getAttribute(a)) row.setAttribute(a, tplRow.getAttribute(a));
        const src = tplRow.getAttribute('r');
        for (const c of Array.from(tplRow.getElementsByTagNameNS(NS_MAIN, 'c'))) {
          const p = splitRef(c.getAttribute('r'));
          const nc = S.cell(refOf(p.c, rr), true);
          if (c.getAttribute('s')) nc.setAttribute('s', c.getAttribute('s'));
          const f = c.getElementsByTagNameNS(NS_MAIN, 'f')[0];
          if (f && f.textContent) S.setFormula(refOf(p.c, rr), translateFormula(f.textContent, rr - +src, 0));
        }
      }
      for (const m of merges) { const [a, b] = m.split(':'); const pa = splitRef(a), pb = splitRef(b); S.addMerge(refOf(pa.c, rr) + ':' + refOf(pb.c, rr)); }
    }
    S.fixDimension();
  }
  /* agrega una imagen PNG/JPEG anclada a un rango de celdas de la hoja */
  addImage(name, bytes, ext, anchor) {
    const S = this.sheet(name);
    let dr = this.relTargets(S.path, 'drawing')[0];
    if (!dr) dr = this._newDrawing(S);
    const media = 'xl/media/img_' + Math.random().toString(36).slice(2, 9) + '.' + ext;
    this.zip.file(media, bytes);
    this._ensureDefault(ext, ext === 'png' ? 'image/png' : 'image/jpeg');
    const rels = this.xml(this.relsOf(dr.path)) || this._newRels(this.relsOf(dr.path));
    const id = this._addRel(rels, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image', '../media/' + media.split('/').pop());
    const dd = this.xml(dr.path);
    const nid = 1000 + dd.getElementsByTagNameNS(NS_XDR, 'pic').length + dd.getElementsByTagNameNS(NS_XDR, 'graphicFrame').length + Math.floor(Math.random() * 1000);
    const a = anchor;
    const xml = `<xdr:twoCellAnchor xmlns:xdr="${NS_XDR}" xmlns:a="${NS_A}" xmlns:r="${NS_REL}" editAs="oneCell"><xdr:from><xdr:col>${a.c1}</xdr:col><xdr:colOff>${a.x1 || 0}</xdr:colOff><xdr:row>${a.r1}</xdr:row><xdr:rowOff>${a.y1 || 0}</xdr:rowOff></xdr:from><xdr:to><xdr:col>${a.c2}</xdr:col><xdr:colOff>${a.x2 || 0}</xdr:colOff><xdr:row>${a.r2}</xdr:row><xdr:rowOff>${a.y2 || 0}</xdr:rowOff></xdr:to><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${nid}" name="Foto ${nid}"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="${id}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${a.cx || 0}" cy="${a.cy || 0}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:twoCellAnchor>`;
    const frag = this.parser.parseFromString(xml, 'application/xml').documentElement;
    dd.documentElement.appendChild(dd.importNode(frag, true));
  }
  /* quita imágenes (no gráficos) cuyo anclaje superior está en las filas [r1,r2] (1-based) */
  removeImages(name, r1, r2) {
    const S = this.sheet(name);
    for (const dr of this.relTargets(S.path, 'drawing')) {
      const dd = this.xml(dr.path); const rels = this.xml(this.relsOf(dr.path));
      const anchors = Array.from(dd.documentElement.childNodes).filter(n => n.nodeType === 1);
      for (const an of anchors) {
        if (!an.getElementsByTagNameNS(NS_XDR, 'pic').length) continue;
        const from = an.getElementsByTagNameNS(NS_XDR, 'from')[0]; if (!from) continue;
        const r0 = +from.getElementsByTagNameNS(NS_XDR, 'row')[0].textContent + 1;
        if (r0 < r1 || r0 > r2) continue;
        const blip = an.getElementsByTagNameNS(NS_A, 'blip')[0];
        const rid = blip && (blip.getAttributeNS(NS_REL, 'embed') || blip.getAttribute('r:embed'));
        an.parentNode.removeChild(an);
        if (rid && rels) {
          const still = Array.from(dd.getElementsByTagNameNS(NS_A, 'blip')).some(b => (b.getAttributeNS(NS_REL, 'embed') || b.getAttribute('r:embed')) === rid);
          if (!still) for (const r of Array.from(rels.getElementsByTagName('Relationship'))) if (r.getAttribute('Id') === rid) {
            const p = this.resolve(dr.path, r.getAttribute('Target')); r.parentNode.removeChild(r);
            const used = Object.keys(this.zip.files).some(f => f !== p && /\.rels$/.test(f) && this.text(f).includes(p.split('/').pop()) && !(f === this.relsOf(dr.path)));
            if (!used) this.zip.remove(p);
          }
        }
      }
    }
  }
  _ensureDefault(ext, ct) {
    const d = this.xml('[Content_Types].xml');
    if (Array.from(d.getElementsByTagName('Default')).some(x => x.getAttribute('Extension').toLowerCase() === ext)) return;
    const el = d.createElementNS(d.documentElement.namespaceURI, 'Default'); el.setAttribute('Extension', ext); el.setAttribute('ContentType', ct);
    d.documentElement.insertBefore(el, d.documentElement.firstChild);
  }
  _newRels(path) { this.zip.file(path, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${NS_PKG}"></Relationships>`); return this.xml(path); }
  _addRel(rels, type, target) {
    const ids = Array.from(rels.getElementsByTagName('Relationship')).map(r => +String(r.getAttribute('Id')).replace(/\D/g, '') || 0);
    const id = 'rId' + (Math.max(0, ...ids) + 1);
    const el = rels.createElementNS(NS_PKG, 'Relationship'); el.setAttribute('Id', id); el.setAttribute('Type', type); el.setAttribute('Target', target);
    rels.documentElement.appendChild(el); return id;
  }
  _newDrawing(S) {
    let i = 1; while (this.has('xl/drawings/drawing' + i + '.xml')) i++;
    const p = 'xl/drawings/drawing' + i + '.xml';
    this.zip.file(p, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="${NS_XDR}" xmlns:a="${NS_A}"></xdr:wsDr>`);
    const ct = this.xml('[Content_Types].xml');
    const o = ct.createElementNS(ct.documentElement.namespaceURI, 'Override'); o.setAttribute('PartName', '/' + p); o.setAttribute('ContentType', 'application/vnd.openxmlformats-officedocument.drawing+xml'); ct.documentElement.appendChild(o);
    const rp = this.relsOf(S.path); const rels = this.xml(rp) || this._newRels(rp);
    const id = this._addRel(rels, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing', '../drawings/drawing' + i + '.xml');
    const dEl = S.doc.createElementNS(NS_MAIN, 'drawing'); dEl.setAttributeNS(NS_REL, 'r:id', id);
    const ws = S.doc.documentElement; const after = ['headerFooter', 'rowBreaks', 'colBreaks', 'customProperties', 'cellWatches', 'ignoredErrors', 'smartTags', 'pageSetup', 'printOptions', 'pageMargins'];
    let ref = null; for (const n of Array.from(ws.childNodes)) if (n.nodeType === 1 && ['legacyDrawing', 'legacyDrawingHF', 'picture', 'oleObjects', 'controls', 'webPublishItems', 'tableParts', 'extLst'].includes(n.localName)) { ref = n; break; }
    ws.insertBefore(dEl, ref); void after;
    return { id, path: p };
  }
}

/* ---------- Hoja ---------- */
class Sheet {
  constructor(wb, name, path) {
    this.wb = wb; this.name = name; this.path = path; this.doc = wb.xml(path);
    this.data = this.doc.getElementsByTagNameNS(NS_MAIN, 'sheetData')[0];
    this._expandShared();
  }
  rowEls() { return Array.from(this.data.getElementsByTagNameNS(NS_MAIN, 'row')); }
  row(r, create) {
    for (const el of this.rowEls()) { const n = +el.getAttribute('r'); if (n === r) return el; if (n > r) { if (!create) return null; const nr = this.doc.createElementNS(NS_MAIN, 'row'); nr.setAttribute('r', r); this.data.insertBefore(nr, el); return nr; } }
    if (!create) return null;
    const nr = this.doc.createElementNS(NS_MAIN, 'row'); nr.setAttribute('r', r); this.data.appendChild(nr); return nr;
  }
  cell(ref, create) {
    const p = splitRef(ref); const row = this.row(p.r, create); if (!row) return null;
    for (const c of Array.from(row.getElementsByTagNameNS(NS_MAIN, 'c'))) {
      const q = splitRef(c.getAttribute('r'));
      if (q.c === p.c) return c;
      if (q.c > p.c) { if (!create) return null; const nc = this._newCell(ref, row); row.insertBefore(nc, c); return nc; }
    }
    if (!create) return null;
    const nc = this._newCell(ref, row); row.appendChild(nc); return nc;
  }
  _newCell(ref, row) {
    const c = this.doc.createElementNS(NS_MAIN, 'c'); c.setAttribute('r', ref);
    // hereda estilo de columna/fila si existe
    if (row.getAttribute('s') && row.getAttribute('customFormat') === '1') c.setAttribute('s', row.getAttribute('s'));
    return c;
  }
  _clear(c) { for (const n of Array.from(c.childNodes)) c.removeChild(n); c.removeAttribute('t'); }
  /* valor: número, texto, Date, null (vacía) o {f:'=...'} */
  set(ref, v, style) {
    if (v && typeof v === 'object' && !(v instanceof Date) && 'f' in v) return this.setFormula(ref, v.f, style);
    const c = this.cell(ref, true); this._clear(c);
    if (style != null) c.setAttribute('s', style);
    if (v == null || v === '') return c;
    if (v instanceof Date) v = (Date.UTC(v.getFullYear(), v.getMonth(), v.getDate()) / 864e5) + 25569;
    if (typeof v === 'number' && isFinite(v)) { const e = this.doc.createElementNS(NS_MAIN, 'v'); e.textContent = String(v); c.appendChild(e); return c; }
    c.setAttribute('t', 'inlineStr');
    const is = this.doc.createElementNS(NS_MAIN, 'is'), t = this.doc.createElementNS(NS_MAIN, 't');
    t.setAttribute('xml:space', 'preserve'); t.textContent = String(v); is.appendChild(t); c.appendChild(is); return c;
  }
  setFormula(ref, f, style) {
    const c = this.cell(ref, true); this._clear(c);
    if (style != null) c.setAttribute('s', style);
    const e = this.doc.createElementNS(NS_MAIN, 'f'); e.textContent = String(f).replace(/^=/, ''); c.appendChild(e); return c;
  }
  get(ref) {
    const c = this.cell(ref, false); if (!c) return null;
    const t = c.getAttribute('t'); const v = c.getElementsByTagNameNS(NS_MAIN, 'v')[0];
    if (t === 'inlineStr') return Array.from(c.getElementsByTagNameNS(NS_MAIN, 't')).map(x => x.textContent).join('');
    if (!v) return null;
    if (t === 's') return this.wb.sharedStrings()[+v.textContent];
    if (t === 'str' || t === 'e') return v.textContent;
    if (t === 'b') return v.textContent === '1';
    return +v.textContent;
  }
  formula(ref) { const c = this.cell(ref, false); const f = c && c.getElementsByTagNameNS(NS_MAIN, 'f')[0]; return f ? f.textContent : null; }
  style(ref) { const c = this.cell(ref, false); return c ? c.getAttribute('s') : null; }
  merges() { return Array.from(this.doc.getElementsByTagNameNS(NS_MAIN, 'mergeCell')).map(m => m.getAttribute('ref')); }
  addMerge(ref) {
    let mc = this.doc.getElementsByTagNameNS(NS_MAIN, 'mergeCells')[0];
    if (!mc) { mc = this.doc.createElementNS(NS_MAIN, 'mergeCells'); const after = this.data.nextSibling; this.doc.documentElement.insertBefore(mc, after); }
    if (this.merges().includes(ref)) return;
    const m = this.doc.createElementNS(NS_MAIN, 'mergeCell'); m.setAttribute('ref', ref); mc.appendChild(m); mc.setAttribute('count', this.merges().length);
  }
  removeMerge(ref) { for (const m of Array.from(this.doc.getElementsByTagNameNS(NS_MAIN, 'mergeCell'))) if (m.getAttribute('ref') === ref) m.parentNode.removeChild(m); }
  setRowHeight(r, ht) { const row = this.row(r, true); row.setAttribute('ht', ht); row.setAttribute('customHeight', '1'); }
  hideRow(r, hidden) { const row = this.row(r, true); if (hidden) row.setAttribute('hidden', '1'); else row.removeAttribute('hidden'); }
  fixDimension() {
    const d = this.doc.getElementsByTagNameNS(NS_MAIN, 'dimension')[0]; if (!d) return;
    const rows = this.rowEls(); if (!rows.length) return;
    const ref = d.getAttribute('ref').split(':'); const a = splitRef(ref[0]); const b = ref[1] ? splitRef(ref[1]) : a;
    const last = +rows[rows.length - 1].getAttribute('r'); d.setAttribute('ref', refOf(a.c, a.r) + ':' + refOf(b.c, Math.max(b.r, last)));
  }
  _expandShared() {
    const masters = {};
    for (const f of Array.from(this.doc.getElementsByTagNameNS(NS_MAIN, 'f'))) {
      if (f.getAttribute('t') !== 'shared') continue;
      const si = f.getAttribute('si'); const ref = f.parentNode.getAttribute('r');
      if (f.textContent) masters[si] = { f: f.textContent, at: splitRef(ref) };
    }
    for (const f of Array.from(this.doc.getElementsByTagNameNS(NS_MAIN, 'f'))) {
      if (f.getAttribute('t') !== 'shared') continue;
      const m = masters[f.getAttribute('si')]; const p = splitRef(f.parentNode.getAttribute('r'));
      if (m && !f.textContent) f.textContent = translateFormula(m.f, p.r - m.at.r, p.c - m.at.c);
      f.removeAttribute('t'); f.removeAttribute('si'); f.removeAttribute('ref');
    }
    // los valores en caché de las fórmulas se recalculan al abrir
  }
}

/* ---- evaluador pequeño de fórmulas (misma hoja) ---- */
function mismo(a, b) { if (a && typeof a === 'object' && b && typeof b === 'object') return a.err === b.err && a.unsup === b.unsup; return a === b; }
function evalFormula(src, get) {
  const toks = []; let i = 0; const s = String(src).replace(/^=/, '');
  while (i < s.length) {
    const ch = s[i];
    if (/\s/.test(ch)) { i++; continue; }
    let m;
    if ((m = /^\$?[A-Z]{1,3}\$?\d+(:\$?[A-Z]{1,3}\$?\d+)?/.exec(s.slice(i))) && !/^[A-Z]+\(/.test(s.slice(i))) { toks.push({ t: 'ref', v: m[0].replace(/\$/g, '') }); i += m[0].length; continue; }
    if ((m = /^\d+(\.\d+)?([eE][+-]?\d+)?%?/.exec(s.slice(i)))) { let n = parseFloat(m[0]); if (m[0].endsWith('%')) n /= 100; toks.push({ t: 'num', v: n }); i += m[0].length; continue; }
    if ((m = /^[A-Z][A-Z0-9.]*(?=\()/.exec(s.slice(i)))) { toks.push({ t: 'fn', v: m[0] }); i += m[0].length; continue; }
    if (ch === '"') { const j = s.indexOf('"', i + 1); if (j < 0) throw 0; toks.push({ t: 'str', v: s.slice(i + 1, j) }); i = j + 1; continue; }
    if ((m = /^(<=|>=|<>|[-+*/^(),&=<>])/.exec(s.slice(i)))) { toks.push({ t: 'op', v: m[0] }); i += m[0].length; continue; }
    throw new Error('token');
  }
  let p = 0; const peek = () => toks[p], next = () => toks[p++];
  // 1) árbol
  function prim() {
    const t = next(); if (!t) throw new Error('fin');
    if (t.t === 'num' || t.t === 'str') return { k: 'lit', v: t.v };
    if (t.t === 'ref') return t.v.includes(':') ? { k: 'rng', v: t.v } : { k: 'ref', v: t.v };
    if (t.t === 'fn') { next(); const a = []; if (peek() && peek().v === ')') { next(); return { k: 'fn', v: t.v, a }; }
      for (;;) { a.push(comp()); const q = next(); if (!q) throw new Error('fin'); if (q.v === ')') break; if (q.v !== ',') throw new Error('arg'); } return { k: 'fn', v: t.v, a }; }
    if (t.v === '(') { const v = comp(); if (!next() || toks[p - 1].v !== ')') throw new Error(')'); return v; }
    if (t.v === '-') return { k: 'neg', a: pow() }; if (t.v === '+') return pow();
    throw new Error('prim');
  }
  function bin(sub, ops) { return () => { let v = sub(); while (peek() && ops.includes(peek().v)) { const o = next().v; v = { k: 'op', o, a: v, b: sub() }; } return v; }; }
  const pow = bin(prim, ['^']), mul = bin(pow, ['*', '/']), add = bin(mul, ['+', '-']), cat = bin(add, ['&']), comp = bin(cat, ['=', '<>', '<', '>', '<=', '>=']);
  const ast = comp(); if (p !== toks.length) throw new Error('resto');
  // 2) evaluación
  const ERR = e => ({ err: e }); const isErr = x => x && typeof x === 'object' && x.err;
  const num = x => { if (isErr(x)) throw x; if (x == null || x === '') return 0; if (typeof x === 'number') return x; if (typeof x === 'boolean') return x ? 1 : 0; const n = Number(x); if (isNaN(n)) throw ERR('#VALUE!'); return n; };
  const rango = r => { const [a, b] = r.split(':'); const A = splitRef(a), B = splitRef(b); const out = [];
    for (let rr = Math.min(A.r, B.r); rr <= Math.max(A.r, B.r); rr++) for (let cc = Math.min(A.c, B.c); cc <= Math.max(A.c, B.c); cc++) out.push(get(refOf(cc, rr))); return out; };
  const lista = a => { const out = []; for (const n of a) { if (n.k === 'rng') out.push(...rango(n.v).map(v => ({ v, r: true }))); else out.push({ v: ev(n), r: false }); } return out; };
  const nums = a => { const o = []; for (const x of lista(a)) { if (isErr(x.v)) throw x.v; if (x.r) { if (typeof x.v === 'number') o.push(x.v); } else o.push(num(x.v)); } return o; };
  const FN = {
    SUM: a => nums(a).reduce((t, x) => t + x, 0),
    AVERAGE: a => { const v = nums(a); if (!v.length) throw ERR('#DIV/0!'); return v.reduce((t, x) => t + x, 0) / v.length; },
    MIN: a => { const v = nums(a); return v.length ? Math.min(...v) : 0; },
    MAX: a => { const v = nums(a); return v.length ? Math.max(...v) : 0; },
    COUNT: a => lista(a).filter(x => typeof x.v === 'number').length,
    ROUND: a => { const k = Math.pow(10, num(ev(a[1]))); return Math.round(num(ev(a[0])) * k) / k; },
    ABS: a => Math.abs(num(ev(a[0]))),
    IFERROR: a => { let v; try { v = ev(a[0]); } catch (e) { if (isErr(e)) v = e; else throw e; } return isErr(v) ? ev(a[1]) : v; },
    IF: a => { const c = ev(a[0]); if (isErr(c)) throw c; const ok = typeof c === 'string' ? c !== '' : !!num(c); return ok ? (a[1] ? ev(a[1]) : true) : (a[2] ? ev(a[2]) : false); }
  };
  function ev(n) {
    switch (n.k) {
      case 'lit': return n.v;
      case 'ref': { const v = get(n.v); if (isErr(v)) throw v; return v == null ? 0 : v; }
      case 'rng': throw new Error('rango suelto');
      case 'neg': return -num(ev(n.a));
      case 'fn': { const f = FN[n.v]; if (!f) throw new Error('fn ' + n.v); return f(n.a); }
      case 'op': {
        if (n.o === '&') { const a = ev(n.a), b = ev(n.b); if (isErr(a)) throw a; if (isErr(b)) throw b; return String(a) + String(b); }
        if (['=', '<>', '<', '>', '<=', '>='].includes(n.o)) { const a = ev(n.a), b = ev(n.b); if (isErr(a)) throw a; if (isErr(b)) throw b;
          return n.o === '=' ? a == b : n.o === '<>' ? a != b : n.o === '<' ? a < b : n.o === '>' ? a > b : n.o === '<=' ? a <= b : a >= b; }
        const a = num(ev(n.a)), b = num(ev(n.b));
        if (n.o === '+') return a + b; if (n.o === '-') return a - b; if (n.o === '*') return a * b; if (n.o === '^') return Math.pow(a, b);
        if (b === 0) throw ERR('#DIV/0!'); return a / b;
      }
    }
    throw new Error('nodo');
  }
  let r; try { r = ev(ast); } catch (e) { if (isErr(e)) return e; throw e; }
  if (typeof r === 'number' && !isFinite(r)) return { err: '#NUM!' };
  return r;
}

const api = { evalFormula, Workbook, colNum, colName, splitRef, refOf, translateFormula, mapRefs, xmlEsc };
if (isNode) module.exports = api; else root.XlsxPatch = api;
})(typeof window !== 'undefined' ? window : globalThis);
