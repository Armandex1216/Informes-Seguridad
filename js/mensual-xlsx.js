/* Escritura de los entregables Excel del informe mensual sobre las plantillas oficiales (Anexos MEM, Indicadores y CPI). */
(function (root) {
'use strict';
const isNode = typeof module !== 'undefined' && module.exports;
const XP = isNode ? require('./xlsxpatch.js') : root.XlsxPatch;
const M = isNode ? require('./mensual.js') : root.Mensual;
const { key, clean, MESES } = M;
const RX_MES = /(ENERO|FEBRERO|MARZO|ABRIL|MAYO|JUNIO|JULIO|AGOSTO|SETIEMBRE|SEPTIEMBRE|OCTUBRE|NOVIEMBRE|DICIEMBRE)(\s+(?:DEL?\s+)?)(20\d\d)/i;

function cap(s) { return s.charAt(0) + s.slice(1).toLowerCase(); }
/* reemplaza "OCTUBRE DEL 2026" por el mes/año nuevo en las primeras filas de la hoja */
function retitular(S, mes, anio, maxRow) {
  for (const row of S.rowEls()) {
    const r = +row.getAttribute('r'); if (r > (maxRow || 12)) break;
    for (const c of Array.from(row.getElementsByTagName('c'))) {
      const ref = c.getAttribute('r'); const v = S.get(ref);
      if (typeof v !== 'string') continue;
      if (RX_MES.test(v)) { const nv = v.replace(RX_MES, (m, a, b) => (a === a.toUpperCase() ? MESES[mes - 1] : cap(MESES[mes - 1])) + b + anio); if (nv !== v) S.set(ref, nv); }
      else if (MESES.includes(key(v)) || ['SEPTIEMBRE', 'AGSOTO', 'SETIEMRE', 'OCTUBE', 'NOVIEMRE'].includes(key(v))) S.set(ref, MESES[mes - 1]);
      else if (/^A[NÑ]O\s*:?$/.test(key(v).replace('Ñ', 'N'))) { /* año en la celda siguiente */ }
    }
  }
}
function setYearNext(S, label, anio, maxRow) {
  for (const row of S.rowEls()) { const r = +row.getAttribute('r'); if (r > (maxRow || 12)) break;
    const cells = Array.from(row.getElementsByTagName('c'));
    cells.forEach((c, i) => { const v = S.get(c.getAttribute('r')); if (typeof v === 'string' && key(v).replace(/\s/g, '') === label) { const n = cells[i + 1]; if (n && typeof S.get(n.getAttribute('r')) === 'number') S.set(n.getAttribute('r'), anio); } });
  }
}
/* rango de datos a partir de la fórmula SUM de la fila TOTAL, columna col */
function rango(S, col, desde) {
  for (const row of S.rowEls()) {
    const r = +row.getAttribute('r'); if (r < (desde || 6)) continue;
    const b = S.get('B' + r);
    if (typeof b === 'string' && /^TOTAL/.test(key(b))) {
      const f = S.formula(col + r) || '';
      const m = /SUM\(\$?[A-Z]+\$?(\d+):\$?[A-Z]+\$?(\d+)\)/i.exec(f);
      if (m) return { start: +m[1], end: +m[2], total: r };
      return { start: null, end: r - 1, total: r };
    }
  }
  return null;
}
/* asegura `need` filas de datos en [start,end]; inserta filas dentro del rango si faltan. Devuelve el rango final. */
function asegurar(wb, name, R, need) {
  const have = R.end - R.start + 1;
  if (need > have) { const n = need - have; wb.insertRows(name, R.end, n, R.end - 1 >= R.start ? R.end - 1 : R.end); R = { start: R.start, end: R.end + n, total: R.total + n }; }
  return R;
}
const C = XP.colName, N = XP.colNum;

/* ===================== ANEXOS MEM ===================== */
function escribirAnexos(buf, mdl, extra) {
  extra = extra || {};
  const wb = new XP.Workbook(buf); const mes = mdl.mes, anio = mdl.anio, dias = mdl.dias;
  const has = n => wb.sheetList.some(s => key(s.name) === key(n));
  // ---- Anexo A
  if (has('Anexo A')) {
    const n = wb.sheetList.find(s => key(s.name) === 'ANEXO A').name; const S = wb.sheet(n);
    let R = rango(S, 'E', 7); R = asegurar(wb, n, R, mdl.anexoA.length);
    for (let r = R.start; r <= R.end; r++) {
      const x = mdl.anexoA[r - R.start];
      if (!x) { ['B', 'C', 'D'].forEach(c => S.set(c + r, null)); for (let k = 0; k < 16; k++) S.set(C(5 + k) + r, null); continue; }
      S.set('B' + r, x.tipo); S.set('C' + r, x.ruc ? +x.ruc : null); S.set('D' + r, x.nombre);
      x.v.forEach((v, k) => S.set(C(5 + k) + r, v));
      S.setFormula('U' + r, 'W' + r + '*' + dias + '*8'); S.setFormula('W' + r, 'SUM(E' + r + ':T' + r + ')');
    }
    for (let k = 0; k <= 16; k++) S.setFormula(C(5 + k) + R.total, 'SUM(' + C(5 + k) + R.start + ':' + C(5 + k) + R.end + ')');
  }
  // ---- HORAS H. ACUM
  const hhName = (wb.sheetList.find(s => /^HORAS H/.test(key(s.name))) || {}).name;
  const filas = mdl.filas;
  if (hhName) {
    const S = wb.sheet(hhName);
    const t = S.get('B4'); if (typeof t === 'string') S.set('B4', t.replace(/20\d\d/, anio));
    let R = rango(S, 'S', 8); if (!R.start) R.start = 10;
    R = asegurar(wb, hhName, R, filas.length);
    for (let r = R.start; r <= R.end; r++) {
      const f = filas[r - R.start];
      if (r === R.start) S.set('A' + r, 1); else S.setFormula('A' + r, 'A' + (r - 1) + '+1');
      S.setFormula('B' + r, 'R' + r);
      if (!f) { for (let k = 0; k < 12; k++) S.set(C(3 + k) + r, null); ['R', 'S', 'T', 'V'].forEach(c => S.set(c + r, null)); S.setFormula('U' + r, 'S' + r + '+T' + r); S.set('W' + r, null); S.setFormula('O' + r, 'SUM(C' + r + ':N' + r + ')'); continue; }
      f.meses.forEach((v, k) => S.set(C(3 + k) + r, k < mes ? v : null));
      S.setFormula('O' + r, 'SUM(C' + r + ':N' + r + ')');
      S.set('R' + r, f.nombre); S.set('S' + r, f.empFL); S.set('T' + r, f.obr); S.setFormula('U' + r, 'S' + r + '+T' + r); S.set('V' + r, f.ev);
      S.setFormula('W' + r, f.formula.replace(/^=/, '').replace('{r}', r));
    }
    for (let k = 3; k <= 15; k++) S.setFormula(C(k) + R.total, 'SUM(' + C(k) + R.start + ':' + C(k) + R.end + ')');
    ['S', 'T', 'V', 'W'].forEach(c => S.setFormula(c + R.total, 'SUM(' + c + R.start + ':' + c + R.end + ')'));
    S.setFormula('U' + R.total, 'SUM(U' + R.start + ':U' + R.end + ')+V' + R.total);
  }
  // ---- Anexos 24 a 27 (por tipo de evento)
  const porTipo = { 'ANEXO 24': ['INC'], 'ANEXO 25': ['INCP'], 'ANEXO 26': ['LEVE'], 'ANEXO 27': ['ATP', 'MORTAL'] };
  for (const s of wb.sheetList) {
    const k = key(s.name);
    if (porTipo[k]) {
      const S = wb.sheet(s.name); retitular(S, mes, anio, 12);
      let R = rango(S, 'C', 12); R = asegurar(wb, s.name, R, filas.length);
      for (let r = R.start; r <= R.end; r++) {
        const f = filas[r - R.start];
        for (let c = 6; c <= 27; c++) S.set(C(c) + r, f ? 0 : null);
        if (!f) { ['B', 'C', 'D'].forEach(c => S.set(c + r, null)); continue; }
        S.set('B' + r, f.nombre); S.set('C' + r, f.emp); S.set('D' + r, f.obr); S.setFormula('E' + r, 'SUM(C' + r + ':D' + r + ')');
        for (const e of f.eventos.filter(e => porTipo[k].includes(e.clase))) {
          const tt = +e.tipoTabla; if (tt >= 1 && tt <= 22) { const ref = C(5 + tt) + r; S.set(ref, (+S.get(ref) || 0) + 1); }
        }
        S.setFormula('AB' + r, 'SUM(F' + r + ':AA' + r + ')');
      }
      for (let c = 3; c <= 28; c++) S.setFormula(C(c) + R.total, 'SUM(' + C(c) + R.start + ':' + C(c) + R.end + ')');
    }
    if (k === 'ANEXO 28') {
      const S = wb.sheet(s.name); retitular(S, mes, anio, 12);
      let R = rango(S, 'C', 12); retitular(S, mes, anio, R.start - 1); R = asegurar(wb, s.name, R, filas.length);
      for (let r = R.start; r <= R.end; r++) {
        const f = filas[r - R.start];
        if (!f) { for (let c = 2; c <= 21; c++) S.set(C(c) + r, null); continue; }
        const vals = { B: f.nombre, C: f.emp, D: f.obr, F: f.inc, G: f.incA, H: f.incp, I: f.incpA, J: f.leve, K: f.leveA, L: f.incap, M: f.mortal, O: f.incapA, P: f.mortalA, R: f.dias, S: f.diasA, T: f.hh, U: f.hhA };
        for (const c in vals) S.set(c + r, vals[c]);
        S.setFormula('E' + r, 'SUM(C' + r + ':D' + r + ')'); S.setFormula('N' + r, 'L' + r + '+M' + r); S.setFormula('Q' + r, 'O' + r + '+P' + r);
        S.setFormula('V' + r, 'IFERROR(N' + r + '*1000000/T' + r + ',0)'); S.setFormula('W' + r, 'IFERROR(Q' + r + '*1000000/U' + r + ',0)');
        S.setFormula('X' + r, 'IFERROR(R' + r + '*1000000/T' + r + ',0)'); S.setFormula('Y' + r, 'IFERROR(S' + r + '*1000000/U' + r + ',0)');
        S.setFormula('Z' + r, 'V' + r + '*X' + r + '/1000'); S.setFormula('AA' + r, 'W' + r + '*Y' + r + '/1000');
      }
      const T = R.total;
      for (let c = 3; c <= 21; c++) S.setFormula(C(c) + T, 'SUM(' + C(c) + R.start + ':' + C(c) + R.end + ')');
      S.setFormula('V' + T, 'IFERROR(N' + T + '*1000000/T' + T + ',0)'); S.setFormula('W' + T, 'IFERROR(Q' + T + '*1000000/U' + T + ',0)');
      S.setFormula('X' + T, 'IFERROR(R' + T + '*1000000/T' + T + ',0)'); S.setFormula('Y' + T, 'IFERROR(S' + T + '*1000000/U' + T + ',0)');
      S.setFormula('Z' + T, 'V' + T + '*X' + T + '/1000'); S.setFormula('AA' + T, 'W' + T + '*Y' + T + '/1000');
    }
    if (k === 'ANEXO 29' || k === 'ANEXO 30') {
      const S = wb.sheet(s.name); retitular(S, mes, anio, 8); setYearNext(S, 'ANO:', anio, 8); setYearNext(S, 'AÑO:', anio, 8);
    }
    if (k === 'ANEXO 30') {
      const S = wb.sheet(s.name);
      const atp = (extra.anexo30 || []);
      // filas de datos: desde la 14 hasta antes de las notas; columnas B..U
      const cols = { empresa: 'B', edad: 'C', civil: 'D', instruccion: 'E', experiencia: 'F', hora: 'G', dia: 'H', mes: 'I', lesion: 'J', diasPerdidos: 'L', anexo33: 'M', diasCargo: 'O', incapacidad: 'P', ocupacion: 'R', remuneracion: 'U' };
      for (let i = 0; i < Math.max(atp.length, 1); i++) {
        const r = 14 + i; const a = atp[i] || {};
        for (const [fk, c] of Object.entries(cols)) S.set(c + r, a[fk] == null || a[fk] === '' ? null : (/^\d+(\.\d+)?$/.test(String(a[fk])) && ['L', 'U', 'O'].includes(c) ? +a[fk] : a[fk]));
      }
    }
  }
  return wb.generate();
}

/* ===================== INDICADORES DE SEGURIDAD ===================== */
/* ind: { mes, anio, unidad, leves, atp, mortales, dias, hht, incidentes, insp:{realizadas, observaciones, A,M,B, levA,levM,levB, procA,procM,procB} } */
function escribirIndicadores(buf, ind) {
  const wb = new XP.Workbook(buf); const S = wb.sheet(wb.sheetList[0].name);
  const mes = ind.mes, anio = ind.anio;
  const b1 = S.get('B1'); const yPrev = typeof b1 === 'string' && /20\d\d/.test(b1) ? +b1.match(/20\d\d/)[0] : anio;
  S.set('B1', typeof b1 === 'string' && /20\d\d/.test(b1) ? b1.replace(/20\d\d/, anio) : M.UNIDADES[ind.unidad].nombre.toUpperCase() + ' - ' + anio);
  const nuevoAnio = yPrev !== anio;
  const colMes = m => C(2 + m);           // C..N (enero..diciembre)
  if (nuevoAnio) for (let m = 1; m <= 12; m++) for (const r of [4, 5, 6, 7, 8]) S.set(colMes(m) + r, null);
  const cI = m => C(3 + m);
  if (nuevoAnio) { for (let m = 1; m <= 12; m++) { S.set('C' + (13 + m), null); for (const r of [37, 39, 41, 42, 43, 45, 46, 48, 49, 51, 52]) S.set(cI(m) + r, null); } }
  // historial de inspecciones: si una celda de un mes trae una fórmula heredada (p. ej. enero '=C33' que apunta al
  // cuadro de clasificación del mes), se deja su valor fijo para que no cambie al llenar el mes actual
  for (const r of [37, 39, 41, 42, 43, 45, 46, 48, 49, 51, 52]) for (let m = 1; m <= 12; m++) {
    const ref = cI(m) + r; const c = S.cell(ref, false);
    if (c && c.getElementsByTagNameNS(c.namespaceURI, 'f').length) { const v = S.get(ref); S.set(ref, v == null || v === '' ? null : v); }
  }
  const putMes = (m, x) => {
    S.set(colMes(m) + 4, x.leves || 0); S.set(colMes(m) + 5, x.atp || 0); S.set(colMes(m) + 6, x.mortales || 0); S.set(colMes(m) + 7, x.dias || 0); S.set(colMes(m) + 8, x.hht || 0);
    S.set('C' + (13 + m), x.incidentes || 0);
    const i = x.insp || {}; const put = (r, v) => S.set(cI(m) + r, v || 0);
    put(37, i.realizadas); put(39, i.observaciones); put(41, i.A); put(42, i.M); put(43, i.B);
    put(45, i.levA); put(46, i.procA); put(48, i.levM); put(49, i.procM); put(51, i.levB); put(52, i.procB);
  };
  for (const [m, x] of Object.entries(ind.historial || {})) if (+m < mes) putMes(+m, x);
  for (let m = mes + 1; m <= 12; m++) { for (const r of [4, 5, 6, 7]) S.set(colMes(m) + r, 0); S.set(colMes(m) + 8, null); S.set('C' + (13 + m), null); for (const r of [37, 39, 41, 42, 43, 45, 46, 48, 49, 51, 52]) S.set(cI(m) + r, null); }
  putMes(mes, ind);
  S.set('B13', anio);
  // bloque de clasificación de observaciones (mes en curso)
  const i = ind.insp || {};
  S.set('B28', MESES[mes - 1]);
  S.set('C30', i.A || 0); S.set('C31', i.M || 0); S.set('C32', i.B || 0);
  [['30', i.A, i.levA], ['31', i.M, i.levM], ['32', i.B, i.levB]].forEach(([r, t, l]) => {
    if (t) { S.set('D' + r, (l || 0) / t); S.setFormula('E' + r, '1-D' + r); if (typeof S.get('F' + r) === 'string') S.set('F' + r, 0); return; }
    const d = S.get('D' + r);
    if (typeof d === 'string' && /N\.?\s*A/i.test(d)) { S.set('E' + r, 'N.A.'); return; }   // el formato usa N.A cuando no hay observaciones
    S.set('D' + r, 1); S.setFormula('E' + r, '1-D' + r);
  });
  return wb.generate();
}

/* ===================== CPI CONSOLIDADO ===================== */
/* cpi: { mes, anio, areas: [[I,II,III,IV]|null x 11], poblacion: [11], resultado } */
function escribirCPI(buf, cpi) {
  const wb = new XP.Workbook(buf); const mes = cpi.mes, anio = cpi.anio;
  const hojaMes = wb.sheetList.find(s => MESES.includes(key(s.name)) || key(s.name) === 'SEPTIEMBRE');
  if (hojaMes) {
    renombrarHoja(wb, hojaMes.name, MESES[mes - 1]);
    const S = wb.sheet(MESES[mes - 1]);
    S.set('J3', MESES[mes - 1]); S.set('J25', MESES[mes - 1]);
    const t = S.get('B2'); if (typeof t === 'string') S.set('B2', t.replace(/20\d\d/, anio));
    // columnas G..Q = MANTENIMIENTO, MEDIO AMBIENTE, GESTIÓN HUMANA, LOGISTICA, PLAN/INFRA, PROYECTOS, SEG. CIVIL, SALUD E HIGIENE, GESTIÓN SOCIAL, GEOLOGÍA BF, TECNOLOGÍA
    const orden = ['MANTENIMIENTO', 'MEDIO AMBIENTE', 'GESTIÓN HUMANA', 'LOGISTICA', 'PLAN/INFRA', 'PROYECTOS', 'SEG. CIVIL', 'SALUD E HIGIENE', 'GESTIÓN SOCIAL', 'GEOLOGÍA BF', 'TECNOLOGÍA'];
    orden.forEach((nm, j) => {
      const idx = M.CPI_AREAS.findIndex(a => a[0] === nm); const v = cpi.areas[idx];
      for (let q = 0; q < 4; q++) S.set(C(7 + j) + (28 + q), v ? (+v[q] || 0) : 0);
      S.set(C(7 + j) + 35, v ? 'OK' : '');
    });
    // población (filas 39..49 en el orden del formato)
    const pobOrden = ['MANTENIMIENTO', 'MEDIO AMBIENTE', 'GESTIÓN HUMANA', 'LOGISTICA', 'PLAN/INFRA', 'PROYECTOS', 'SEG. CIVIL', 'TECNOLOGÍA', 'GESTIÓN SOCIAL', 'GEOLOGÍA BF', 'SALUD E HIGIENE'];
    pobOrden.forEach((nm, j) => { const idx = M.CPI_AREAS.findIndex(a => a[0] === nm); S.set('C' + (39 + j), +cpi.poblacion[idx] || 0); });
  }
  const R = wb.sheetList.find(s => /RESUMEN/.test(key(s.name)));
  if (R) {
    const S = wb.sheet(R.name);
    const t = S.get('B2'); const y = typeof t === 'string' && /20\d\d/.test(t) ? +t.match(/20\d\d/)[0] : anio;
    if (typeof t === 'string') S.set('B2', t.replace(/20\d\d/, anio));
    for (let m = 1; m <= 12; m++) {
      const r = 4 + m;
      if (y !== anio && m !== mes) S.set('C' + r, null);
      if (cpi.meses && cpi.meses[m - 1] != null && m < mes) S.set('C' + r, +cpi.meses[m - 1]);
      if (m === mes) S.set('C' + r, +cpi.resultado);
      if (m > mes) S.set('C' + r, null);
    }
  }
  return wb.generate();
}
function renombrarHoja(wb, viejo, nuevo) {
  if (viejo === nuevo) return;
  const d = wb.xml('xl/workbook.xml');
  for (const s of Array.from(d.getElementsByTagName('sheet'))) if (s.getAttribute('name') === viejo) s.setAttribute('name', nuevo);
  const q = n => /[^A-Za-z0-9_]/.test(n) ? "'" + n.replace(/'/g, "''") + "'" : n;
  wb.eachFormula(f => XP.mapRefs(f, (sheet, ca, c, ra, r, sh) => (sheet && key(sheet.replace(/^'|'$/g, '')) === key(viejo) ? q(nuevo) + '!' : sh) + ca + c + ra + r));
  const s = wb.sheetList.find(x => x.name === viejo); if (s) s.name = nuevo;
  const k = viejo.toUpperCase(); if (wb.sheets[k]) { wb.sheets[nuevo.toUpperCase()] = wb.sheets[k]; wb.sheets[nuevo.toUpperCase()].name = nuevo; delete wb.sheets[k]; }
  const app = wb.text('docProps/app.xml'); if (app) wb.zip.file('docProps/app.xml', app.split('>' + viejo + '<').join('>' + nuevo + '<'));
}


/* ---------- 5.- Resumen de AL, AInc, Inc, DAP (un bloque por mes en cada hoja) ---------- */
const MES_RES = ['ENERO', 'FEBRERO', 'MARZO', 'ABRIL', 'MAYO', 'JUNIO', 'JULIO', 'AGOSTO', 'SEPTIEMBRE', 'OCTUBRE', 'NOVIEMBRE', 'DICIEMBRE'];
const DIAS_SEM = ['Domingo', 'Lunes', 'Martes', 'Miércoles', 'Jueves', 'Viernes', 'Sábado'];
const RX_MES_RES = /(ENERO|FEBRERO|MARZO|ABRIL|MAYO|JUNIO|JULIO|AGOSTO|SETIEMBRE|SEPTIEMBRE|OCTUBRE|NOVIEMBRE|DICIEMBRE)/i;
function claseHoja(n) { const k = key(n); if (/MORTAL/.test(k)) return ['MORTAL']; if (/TIEMPO PERD|INCAPACIT/.test(k)) return ['ATP']; if (/LEVE/.test(k)) return ['LEVE']; if (/DANO|PROP/.test(k)) return ['DAP']; if (/INCIDENTE/.test(k)) return ['INC', 'INCP']; return null; }
const titulo = s => String(s || '').toLowerCase().replace(/(^|[\s(\/.-])(\p{L})/gu, (m, a, b) => a + b.toUpperCase());
const oracion = s => { s = clean(s).toLowerCase(); return s.charAt(0).toUpperCase() + s.slice(1); };
const mayus = t => (t && t === t.toUpperCase() ? oracion(t) : (t || ''));   // texto en MAYÚSCULAS de Safety HOC → oración
function horaNum(h) { const m = String(h || '').match(/(\d{1,2})\s*[:.h]\s*(\d{2})/); return m ? (+m[1] * 60 + +m[2]) / 1440 : null; }
/* valores de una fila del resumen a partir del evento (ConsultaEvento + ficha del PPT, si la hay) */
function filaResumen(e, unidadTxt) {
  const F = (e.ficha && e.ficha.campos) || {}, I = (e.ficha && e.ficha.inv) || {};
  const f = re => { for (const k in F) if (re.test(k)) return F[k]; return ''; };
  const iv = re => { for (const k in I) if (re.test(k)) return I[k]; return ''; };
  const areaF = f(/^AREA/); const pm = areaF.match(/\(([^)]+)\)/);
  let cia = pm ? pm[1] : (e.empresa && e.empresa !== 'CIA' ? e.empresa : 'CIA');
  if (/^(EC|E\.C\.?)\s/i.test(cia)) cia = 'E.C. ' + cia.replace(/^(EC|E\.C\.?)\s*/i, '').toUpperCase();
  const hora = f(/^HORA$|^HORA DEL/); const hn = horaNum(hora);
  const d = new Date(e.fecha + 'T12:00:00');
  let tipo = f(/SEGUN EL TIPO/); if (tipo) tipo = tipo.replace(/^0(\d)/, '$1');
  else if (e.tipoTabla) tipo = String(e.tipoTabla);
  const inc = /INC/.test(e.clase) || e.clase === 'DAP';
  const tServ = iv(/TIEMPO EN (LA UNIDAD|PALLANCATA|SELENE|EL PROYECTO)/) || iv(/TIEMPO EN EL CARGO/);
  return {
    unidad: unidadTxt, cia, labor: f(/^LUGAR/) || mayus(e.lugar) || '', hora: hn != null ? hn : (hora || ''), fecha: d, circ: e.descripcion || '',
    diag: f(/DIAGNOSTICO/), tipo, lesion: f(/SEGUN (LA )?LESION|TIPO DE LESION|NATURALEZA/) || (inc ? 'N.A.' : ''), origen: f(/SEGUN (EL )?ORIGEN/), prev: f(/SEGUN (LA )?PREVISION/),
    parte: f(/PARTE DEL CUERPO/) || (inc ? 'N.A.' : ''), guardia: e.guardia || f(/ING\.? (DE )?GUARDIA/), nombre: titulo(iv(/NOMBRES? Y APELLIDOS|APELLIDOS Y NOMBRES?/)),
    nac: e.nac ? new Date(e.nac + 'T12:00:00') : iv(/FECHA DE NACIMIENTO/), ocup: oracion(iv(/^OCUPACION/)), serv: tServ ? oracion(tServ).replace(/^0(\d)/, '$1') : '',
    area: areaF ? clean(areaF.replace(/\(.*\)/, '')) : titulo(e.areaEv || ''), turno: f(/^TURNO/) || (hn != null ? (hn >= 0.25 && hn < 0.75 ? 'Día' : 'Noche') : ''),
    dia: DIAS_SEM[d.getDay()], grado: oracion(iv(/GRADO DE INSTRUCCION/)), incap: inc ? 0 : (+e.dias || 0)
  };
}
const COLS_RES = [['unidad', /^UNIDAD/], ['cia', /^CIA/], ['labor', /^LABOR/], ['hora', /^HORA/], ['fecha', /^FECHA$/], ['circ', /^CIRCUNST/], ['diag', /^DIAGNOST/], ['tipo', /SEGUN EL TIPO/], ['lesion', /SEGUN LA LESION/],
  ['origen', /SEGUN EL ORIGEN/], ['prev', /PREVISION/], ['parte', /PARTE DEL CUERPO/], ['guardia', /GUARDIA/], ['nombre', /APELLIDOS/], ['nac', /NACIMIENTO/], ['ocup', /OCUPACION/], ['serv', /TIEMPO DE SERVICIO/],
  ['area', /^AREA/], ['turno', /^TURNO/], ['dia', /^DIA/], ['grado', /GRADO/], ['incap', /INCAPACIDAD/]];
/* nombres "N. texto" de la columna SEGÚN EL TIPO ya usados en un resumen (para completar los eventos sin PPT) */
function tiposResumen(buf) {
  const out = {}; try {
    const wb = new XP.Workbook(buf);
    for (const sh of wb.sheetList) { const S = wb.sheet(sh.name);
      for (const row of S.rowEls()) for (const c of Array.from(row.getElementsByTagName('c'))) { const v = S.get(c.getAttribute('r'));
        const m = typeof v === 'string' && v.match(/^\s*0?(\d{1,2})\s*[.)-]\s*(\D.{2,})$/); if (m && /[a-z]/.test(m[2]) && +m[1] <= 22 && !out[+m[1]]) out[+m[1]] = +m[1] + '. ' + clean(m[2]); } }
  } catch (e) {}
  return out;
}
/* opts: { unidad: 'Pallancata', anio, mes, eventosPorMes: {1..12: [evento]}, tipos: {n: 'n. texto'} } */
function escribirResumen(buf, opts) {
  const wb = new XP.Workbook(buf); const avisos = []; const tipos = Object.assign({}, opts.tipos || {}, tiposResumen(buf));
  for (const sn of wb.sheetList.map(x => x.name)) {
    const clases = claseHoja(sn); if (!clases) continue;
    const S = wb.sheet(sn); S._expandShared && S._expandShared();
    const filas = S.rowEls().map(r => +r.getAttribute('r'));
    const txt = (r, c) => { const v = S.get(colRef(c, r)); return v == null ? '' : v; };
    const rowVals = r => { const row = S.row(r, false); if (!row) return []; return Array.from(row.getElementsByTagName('c')).map(c => S.get(c.getAttribute('r'))).filter(v => v != null && String(v).trim() !== ''); };
    const bloques = [];
    for (const r of filas) { const v = String(txt(r, 2)); if (/MES\s*\/\s*A/.test(key(v)) && RX_MES_RES.test(v)) { const m = M.mesDeTexto(v.match(RX_MES_RES)[1]); const y = +(v.match(/20\d\d/) || [opts.anio])[0]; bloques.push({ r, m, y, v }); } }
    if (!bloques.length) { avisos.push(sn + ': no se encontró ningún bloque "MES / AÑO"'); continue; }
    const finDatos = b => { let r = b.r + 3; while (rowVals(r + 1).length && !bloques.some(x => x.r === r + 1)) r++; return r; };
    // separación entre bloques (filas vacías) según la plantilla
    let gap = 1; if (bloques.length > 1) { const a = bloques[bloques.length - 2]; gap = Math.max(0, bloques[bloques.length - 1].r - finDatos(a) - 1); }
    // si el último bloque ya es del mes (o posterior), se borra y se vuelve a escribir
    let last = bloques[bloques.length - 1];
    while (last && last.y === opts.anio && last.m >= opts.mes) {
      for (const row of S.rowEls()) if (+row.getAttribute('r') >= last.r) row.parentNode.removeChild(row);
      for (const m of S.merges()) if (+m.match(/\d+/)[0] >= last.r) S.removeMerge(m);
      bloques.pop(); last = bloques[bloques.length - 1];
    }
    if (!last) { avisos.push(sn + ': la plantilla no tiene meses anteriores'); continue; }
    // filas modelo: título, secciones, encabezados, fila con evento y fila "-"
    const T0 = last.r, hdr = T0 + 2;
    const cols = {}; const hrow = S.row(hdr, false);
    for (const c of Array.from(hrow.getElementsByTagName('c'))) { const v = key(S.get(c.getAttribute('r')) || ''); if (!v) continue; const ci = colNumOf(c.getAttribute('r'));
      for (const [k, re] of COLS_RES) if (!cols[k] && re.test(v)) { cols[k] = ci; break; } }
    if (!cols.unidad) { avisos.push(sn + ': no se reconocen los encabezados'); continue; }
    const colN = cols.unidad - 1;
    let filaEv = null, filaGuion = null, maxN = 0;
    for (const b of bloques) for (let r = b.r + 3; r <= finDatos(b); r++) {
      const u = String(txt(r, cols.unidad)).trim(), n = txt(r, colN);
      if (u && u !== '-' && u !== '_') filaEv = r; else if (rowVals(r).length) filaGuion = r;
      if (typeof n === 'number') maxN = Math.max(maxN, n); else if (/^\d+$/.test(String(n).trim())) maxN = Math.max(maxN, +n);
    }
    filaGuion = filaGuion || T0 + 3; filaEv = filaEv || filaGuion;
    let at = finDatos(last) + 1 + gap;
    for (let m = (last.y < opts.anio ? 1 : last.m + 1); m <= opts.mes; m++) {
      const evs = ((opts.eventosPorMes || {})[m] || []).filter(e => clases.includes(e.clase));
      copiarFila(S, T0, at); copiarFila(S, T0 + 1, at + 1); copiarFila(S, T0 + 2, at + 2);
      S.set(colRef(2, at), last.v.replace(RX_MES_RES, MES_RES[m - 1]).replace(/20\d\d/, opts.anio), S.style(colRef(2, at)));
      if (!evs.length) { copiarFila(S, filaGuion, at + 3); at += 4 + gap; continue; }
      evs.forEach((e, k) => {
        const r = at + 3 + k; copiarFila(S, filaEv, r, true);
        const v = filaResumen(e, opts.unidad); { const tn = String(v.tipo).match(/^\s*(\d{1,2})\b/); if (tn && tipos[+tn[1]] && +tn[1] !== 22) v.tipo = tipos[+tn[1]]; }
        S.set(colRef(colN, r), ++maxN, S.style(colRef(colN, r)));
        for (const [kk] of COLS_RES) if (cols[kk] && v[kk] !== undefined && v[kk] !== '') S.set(colRef(cols[kk], r), v[kk], S.style(colRef(cols[kk], r)));
        const largo = Math.max(String(v.circ).length / 45, 1); const ht = Math.min(400, Math.max(60, Math.ceil(largo) * 15));
        S.setRowHeight(r, ht);
        const falta = ['hora', 'origen', 'prev', 'guardia', 'nombre', 'ocup', 'grado'].filter(x => cols[x] && !v[x] && v[x] !== 0);
        if (falta.length) avisos.push(sn.trim() + ' · ' + (e.codigo || e.fecha) + ': sin PPT del evento, faltan datos (' + falta.join(', ') + ')');
      });
      at += 3 + evs.length + gap;
    }
    S.fixDimension();
    ajustarAreaImpresion(wb, sn, at);
  }
  return { bytes: wb.generate(), avisos };
}
function colNumOf(ref) { let n = 0; for (const ch of ref.replace(/\d+/g, '').toUpperCase()) n = n * 26 + ch.charCodeAt(0) - 64; return n; }
function colRef(c, r) { let s = ''; while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s + r; }
/* copia una fila (formato, alto, valores y celdas combinadas) a otra fila; vacio = sin valores */
function copiarFila(S, src, dst, vacio) {
  const a = S.row(src, false); if (!a) return; const b = S.row(dst, true);
  for (const n of Array.from(b.childNodes)) b.removeChild(n);
  for (const at of ['ht', 'customHeight', 's', 'customFormat', 'spans']) { if (a.getAttribute(at)) b.setAttribute(at, a.getAttribute(at)); else b.removeAttribute(at); }
  for (const c of Array.from(a.getElementsByTagName('c'))) {
    const n = c.cloneNode(!vacio); n.setAttribute('r', colRef(colNumOf(c.getAttribute('r')), dst));
    if (vacio) n.removeAttribute('t');
    else for (const f of Array.from(n.getElementsByTagName('f'))) f.parentNode.removeChild(f);
    b.appendChild(n);
  }
  for (const m of S.merges()) { const [x, y] = m.split(':'); if (!y) continue; if (+x.match(/\d+/)[0] === src && +y.match(/\d+/)[0] === src) S.addMerge(x.replace(/\d+/, dst) + ':' + y.replace(/\d+/, dst)); }
}
function ajustarAreaImpresion(wb, sn, hasta) {
  const d = wb.xml('xl/workbook.xml'); const idx = wb.sheetList.findIndex(x => x.name === sn);
  for (const dn of Array.from(d.getElementsByTagName('definedName'))) {
    if (dn.getAttribute('name') !== '_xlnm.Print_Area' || +dn.getAttribute('localSheetId') !== idx) continue;
    dn.textContent = dn.textContent.replace(/(\$[A-Z]+\$)(\d+)(?!.*\$\d)/, (m, a, n) => a + Math.max(+n, hasta));
  }
}

const api = { escribirAnexos, escribirIndicadores, escribirCPI, escribirResumen, filaResumen, tiposResumen, renombrarHoja };
if (isNode) module.exports = api; else root.MensualXlsx = api;
})(typeof window !== 'undefined' ? window : globalThis);
