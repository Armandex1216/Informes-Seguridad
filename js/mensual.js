/* Motor del Informe Mensual · fuerza laboral, Anexos MEM, horas hombre, eventos, indicadores, inspecciones y CPI.
   Lee con SheetJS (XLSX). Funciona en navegador y en Node. */
(function (root) {
'use strict';

const MESES = ['ENERO', 'FEBRERO', 'MARZO', 'ABRIL', 'MAYO', 'JUNIO', 'JULIO', 'AGOSTO', 'SETIEMBRE', 'OCTUBRE', 'NOVIEMBRE', 'DICIEMBRE'];
const MESES_ALT = { SEPTIEMBRE: 8, SETIEMBRE: 8, AGOSTO: 7, AGOS: 7, SET: 8, SEP: 8 };
const mesNom = m => MESES[m - 1];
const mesCap = m => { const s = MESES[m - 1].toLowerCase(); return s[0].toUpperCase() + s.slice(1); };
const diasMes = (y, m) => new Date(Date.UTC(y, m, 0)).getUTCDate();

const clean = s => String(s == null ? '' : s).replace(/[ \s]+/g, ' ').trim();
const key = s => clean(s).toUpperCase().normalize('NFD').replace(/[̀-ͯ]/g, '');
const num = v => { if (v == null || v === '') return 0; if (typeof v === 'number') return v; const n = parseFloat(String(v).replace(',', '.')); return isFinite(n) ? n : 0; };

/* ---------- Unidades ---------- */
const UNIDADES = {
  PALLANCATA: { id: 'PALLANCATA', nombre: 'Pallancata', region: 'AYACUCHO', hoc: 'U.O. PALLANCATA', uea: 'UNIDAD PALLANCATA DE CIA ARES S.A.C', titularHH: 'CIA MINERA ARES- U.O. PALLANCATA', prefijo: 'PAL' },
  SELENE: { id: 'SELENE', nombre: 'Selene', region: 'APURIMAC', hoc: 'U. SELENE', uea: 'UNIDAD SELENE DE CIA ARES S.A.C', titularHH: 'CIA MINERA ARES', prefijo: 'SEL' }
};
const TITULAR = { ruc: 20192779333, nombre: 'COMPAÑIA MINERA ARES S.A.C.' };
/* RUC y nombre oficial de empresas (del Anexo A de octubre 2026); se amplía en Configuración */
const RUCS = {"AUSENCO PERU S.R.L.": 20421421669, "COMIN SAC": 20453668984, "CONSUR SAC": 20498174958, "CORPORACIÓN SAYMAR": 20613052977, "ECOQORIS": 20611196696, "EPICA": 20608407821, "ET Y MULTISERVICIOS F.O.C. EIRL": 20610131400, "GEOXPERT SAC": 20487332471, "GESTIÓN DE SERVICIOS AMBIENTALES SAC": 20507850091, "GRUPO RAMOS Y PANUERA SRL": 20603770669, "J&V RESGUARDO SAC.": 20100901481, "MB RENTING SA": 20605414410, "TRASHUMANTES S.A.C.": 20507157794, "INVERSIONES GRUPO JOFAEL S.R.L": 20613165917, "GEOTECNICA Y CONSTRUCCIONES DEL PERU SAC": 20601537193, "GRAMSA CONSULTORIA E INGENIERIA SAC": 20453656200, "EMPRESA DE TRANSMISION AYMARAES SAC": 20547365331, "HUGO MARINO CASTRO ALBA": 10090423644, "PIONEERING COMPANY S.R.L.": 20609090295, "SMETAL GROUP SAC": 20600209991, "ESFAMIN": 20612332585, "EXTILSA PERU SAC": 20501649008};

/* Provincias y ciudades → departamento (para que "ANDAHUAYLAS" cuente como Apurímac, "TRUJILLO" como La Libertad, etc.) */
const DEPTOS = ['AMAZONAS', 'ANCASH', 'APURIMAC', 'AREQUIPA', 'AYACUCHO', 'CAJAMARCA', 'CALLAO', 'CUSCO', 'HUANCAVELICA', 'HUANUCO', 'ICA', 'JUNIN', 'LA LIBERTAD', 'LAMBAYEQUE', 'LIMA', 'LORETO', 'MADRE DE DIOS', 'MOQUEGUA', 'PASCO', 'PIURA', 'PUNO', 'SAN MARTIN', 'TACNA', 'TUMBES', 'UCAYALI'];
const PROV = {
  AYACUCHO: ['HUAMANGA', 'CANGALLO', 'HUANCA SANCOS', 'HUANTA', 'LA MAR', 'LUCANAS', 'PARINACOCHAS', 'PAUCAR DEL SARA SARA', 'SUCRE', 'VICTOR FAJARDO', 'VILCAS HUAMAN', 'CORACORA', 'PUQUIO', 'PAUZA', 'QUEROBAMBA', 'SAN JAVIER DE ALPABAMBA', 'PULLO', 'CHUMPI', 'OYOLO', 'SAN FRANCISCO'],
  APURIMAC: ['ABANCAY', 'ANDAHUAYLAS', 'ANTABAMBA', 'AYMARAES', 'COTABAMBAS', 'CHINCHEROS', 'GRAU', 'CHALHUANCA', 'CHUQUIBAMBILLA', 'TAMBOBAMBA', 'TALAVERA', 'SAN JERONIMO', 'HUAQUIRCA', 'IZCAHUACA', 'ISCAHUACA', 'COTARUSE', 'PAMPAMARCA'],
  CUSCO: ['CUZCO', 'SICUANI', 'ESPINAR', 'QUILLABAMBA', 'URUBAMBA', 'CALCA', 'ANTA', 'CANCHIS', 'CHUMBIVILCAS', 'SANTO TOMAS'],
  'LA LIBERTAD': ['TRUJILLO', 'CHEPEN', 'PACASMAYO', 'OTUZCO', 'HUAMACHUCO'],
  AREQUIPA: ['CAMANA', 'CAYLLOMA', 'CHIVAY', 'ORCOPAMPA', 'CASTILLA', 'CONDESUYOS', 'ISLAY', 'MOLLENDO', 'LA UNION', 'CARAVELI', 'CHALA', 'APLAO'],
  LIMA: ['HUACHO', 'HUARAL', 'CAÑETE', 'CANETE', 'BARRANCA', 'HUAURA', 'CHANCAY'],
  JUNIN: ['HUANCAYO', 'TARMA', 'JAUJA', 'LA OROYA', 'SATIPO', 'CHANCHAMAYO'],
  PUNO: ['JULIACA', 'AZANGARO', 'ILAVE', 'MELGAR', 'AYAVIRI'],
  ANCASH: ['HUARAZ', 'CHIMBOTE', 'CASMA', 'HUARI'],
  ICA: ['NAZCA', 'NASCA', 'PISCO', 'CHINCHA'],
  MOQUEGUA: ['ILO'], TACNA: [], HUANCAVELICA: [], CAJAMARCA: ['JAEN', 'CHOTA'], PIURA: ['SULLANA', 'TALARA', 'PAITA'], LAMBAYEQUE: ['CHICLAYO'], CALLAO: [], HUANUCO: ['TINGO MARIA'], LORETO: ['IQUITOS'], UCAYALI: ['PUCALLPA'], 'SAN MARTIN': ['TARAPOTO', 'MOYOBAMBA']
};
const PAISES = ['VENEZUELA', 'CHILE', 'COLOMBIA', 'BOLIVIA', 'ECUADOR', 'ARGENTINA', 'BRASIL', 'BRAZIL', 'MEXICO', 'ESPAÑA', 'ESPANA', 'ESTADOS UNIDOS', 'USA', 'EEUU', 'CANADA', 'CHINA', 'AUSTRALIA', 'SUDAFRICA', 'REINO UNIDO', 'INGLATERRA', 'ALEMANIA', 'FRANCIA', 'ITALIA', 'CUBA', 'PARAGUAY', 'URUGUAY', 'PANAMA', 'COSTA RICA', 'FINLANDIA', 'SUECIA', 'JAPON', 'INDIA', 'EXTRANJERO'];
function deptoDe(lugar) {
  const k = key(lugar).replace(/[.\-]/g, ' ').replace(/\s+/g, ' ').trim();
  if (!k) return '';
  if (DEPTOS.includes(k)) return k;
  for (const d of DEPTOS) if (k.startsWith(d + ' ') || k.endsWith(' ' + d)) return d;
  for (const d in PROV) if (PROV[d].some(p => k === p || k.startsWith(p + ' ') || k.endsWith(' ' + p))) return d;
  if (PAISES.some(p => k === key(p) || k.includes(key(p)))) return 'EXTRANJERO';
  return k;
}
/* LOCAL = pertenece a comunidad · REGIONAL = nació en el departamento de la unidad · EXTRANJERO = otro país · NACIONAL = resto */
function clasificar(comunidad, lugar, region) {
  if (key(comunidad) === 'SI') return 'L';
  const d = deptoDe(lugar);
  if (d === region) return 'R';
  if (d === 'EXTRANJERO') return 'X';
  return 'N';
}

/* ---------- utilidades de hojas ---------- */
function aoaOf(XLSX, ws) {
  // siempre desde A1, para que los índices de columna sean absolutos (A=0, B=1, …)
  if (!ws || !ws['!ref']) return [];
  const r = XLSX.utils.decode_range(ws['!ref']); r.s.c = 0; r.s.r = 0;
  return XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '', range: r });
}
function findHeader(aoa, must) {
  for (let i = 0; i < Math.min(aoa.length, 30); i++) { const r = aoa[i].map(key); if (must.every(m => r.some(c => c === m || c.startsWith(m)))) return i; }
  return -1;
}
function colIdx(head, names, from) { const H = head.map(key); for (const n of names) { const i = H.findIndex((h, j) => j >= (from || 0) && (h === key(n))); if (i >= 0) return i; } for (const n of names) { const i = H.findIndex((h, j) => j >= (from || 0) && h.startsWith(key(n))); if (i >= 0) return i; } return -1; }
function findSheet(wb, pats) { return wb.SheetNames.find(n => pats.some(p => p.test(key(n)))); }
function parseD(v) {
  if (v == null || v === '') return null;
  if (typeof v === 'number') return new Date(Math.round((v - 25569) * 864e5));
  if (v instanceof Date) return new Date(Date.UTC(v.getFullYear(), v.getMonth(), v.getDate()));
  const m = String(v).match(/(\d{1,2})\/(\d{1,2})\/(\d{4})/); return m ? new Date(Date.UTC(+m[3], +m[2] - 1, +m[1])) : null;
}

/* ---------- Nombres de empresas: normalización y emparejamiento ---------- */
const STOP = new Set(['SAC', 'SA', 'SRL', 'EIRL', 'SCRL', 'SAA', 'S', 'A', 'C', 'E', 'I', 'R', 'L', 'DE', 'DEL', 'LA', 'LOS', 'Y', 'E', 'EL', 'EMPRESA', 'CONTRATISTAS', 'CONTRATISTA', 'GENERALES', 'GENERAL', 'GRUPO', 'PERU', 'SERVICIOS', 'SERVICIO', 'MULTISERVICIOS', 'INGENIERIA', 'CONSTRUCTORA', 'CORPORACION', 'COMPANY', 'CIA', 'INVERSIONES', 'CONSULTORES', 'CONSULTORIA', 'MINEROS', 'MINERA', 'MINERIA', 'Y', 'COMPANIA', 'SOLUCIONES', 'SOLUTIONS', 'GROUP', 'TRANSPORTES', 'OF', 'LIMA']);
function toks(name) {
  return key(name).replace(/\(.*?\)/g, m => ' ' + m.slice(1, -1) + ' ').replace(/(^|[^A-Z])S\.?\s?A\.?\s?C\.?(?![A-Z])/g, '$1 SAC ').replace(/(^|[^A-Z])E\.?\s?I\.?\s?R\.?\s?L\.?(?![A-Z])/g, '$1 EIRL ').replace(/(^|[^A-Z])S\.?\s?C?\.?\s?R\.?\s?L\.?(?![A-Z])/g, '$1 SRL ')
    .replace(/&/g, ' Y ').replace(/[^A-Z0-9 ]/g, ' ').split(/\s+/).filter(Boolean)
    .reduce((acc, t) => { if (t.length === 1 && acc.length && acc[acc.length - 1].solo) { acc[acc.length - 1].t += t; } else acc.push({ t, solo: t.length === 1 }); return acc; }, [])
    .map(x => x.t);
}
const sig = name => toks(name).filter(t => !STOP.has(t) && t.length > 1);
function lev(a, b) { const m = a.length, n = b.length; if (Math.abs(m - n) > 2) return 9; const d = Array.from({ length: m + 1 }, (_, i) => [i]); for (let j = 1; j <= n; j++) d[0][j] = j; for (let i = 1; i <= m; i++) for (let j = 1; j <= n; j++) d[i][j] = Math.min(d[i - 1][j] + 1, d[i][j - 1] + 1, d[i - 1][j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1)); return d[m][n]; }
const tokEq = (a, b) => a === b || (a.length >= 5 && b.length >= 5 && lev(a, b) <= (Math.min(a.length, b.length) >= 8 ? 2 : 1));
function acronym(name) { return toks(name).filter(t => !['SAC', 'SA', 'SRL', 'EIRL', 'SCRL', 'DE', 'DEL', 'LA', 'Y', 'E', 'EL', 'S', 'A', 'C'].includes(t)).map(t => t[0]).join(''); }
function score(a, b) {
  if (key(a) === key(b)) return 1;
  const A = sig(a), B = sig(b);
  if (A.length && B.length) {
    const hit = A.filter(x => B.some(y => tokEq(x, y))).length;
    const s = hit / Math.min(A.length, B.length);
    if (s > 0) return s * (hit >= 1 ? 1 : 0.5);
  }
  const ta = toks(a).filter(t => !['SAC', 'SA', 'SRL', 'EIRL', 'SCRL'].includes(t)), tb = toks(b).filter(t => !['SAC', 'SA', 'SRL', 'EIRL', 'SCRL'].includes(t));
  if (ta.length === 1 && ta[0].length >= 3 && ta[0] === acronym(b)) return 0.9;
  if (tb.length === 1 && tb[0].length >= 3 && tb[0] === acronym(a)) return 0.9;
  return 0;
}
function esTitular(name) { const k = key(name); return /^CIA\b|^CIA -|COMPA[NÑ]IA MINERA ARES|^ARES\b|MINERA ARES|CIA MINERA|CIA\. MINERA|OF\. LIMA/.test(k) || k === 'CIA'; }
/* empareja un nombre contra una lista de nombres; devuelve índice o -1. `map` = alias guardados {KEY(nombre): nombreDestino} */
function matchEmpresa(name, list, map) {
  if (map) { const d = map[key(name)]; if (d) { const i = list.findIndex(x => key(x) === key(d)); if (i >= 0) return i; } }
  let best = -1, bs = 0;
  list.forEach((x, i) => { const s = score(name, x); if (s > bs) { bs = s; best = i; } });
  return bs >= 0.99 || (bs >= 0.5 && sig(name).length) ? best : -1;
}

/* ---------- Fuerza laboral ---------- */
function leerFuerzaLaboral(XLSX, wb, unidadId) {
  const U = UNIDADES[unidadId]; const warn = [];
  const out = { cia: [], eecc: [], visitas: [], eventuales: [], warn };
  // compañía
  const shC = findSheet(wb, [/^CIA\b/, /CIA MINERA/, /^COMPA/]);
  if (shC) {
    const a = aoaOf(XLSX, wb.Sheets[shC]); const h = findHeader(a, ['APELLIDOS Y NOMBRES']);
    if (h >= 0) {
      const H = a[h]; const iN = colIdx(H, ['APELLIDOS Y NOMBRES']), iT = colIdx(H, ['TIPO (EMPLEADO U OBRERO)', 'TIPO', 'CATEGORIA']), iS = colIdx(H, ['SEXO']), iC = colIdx(H, ['PERTENECE A COMUNIDAD', 'COMUNIDAD']), iD = colIdx(H, ['DEPARTAMENTO']), iDni = colIdx(H, ['DNI']), iSub = colIdx(H, ['SUB DIVISION']), iCese = colIdx(H, ['FECHA DE CESE']);
      for (const r of a.slice(h + 1)) {
        if (!clean(r[iN])) continue;
        const tipo = key(r[iT]);
        const cat = tipo.startsWith('OBR') ? 'O' : tipo.startsWith('EMP') ? 'E' : tipo.startsWith('PRACT') ? 'P' : '?';
        out.cia.push({ nombre: clean(r[iN]), dni: clean(r[iDni]), cat, sexo: sexoDe(r[iS]), com: clean(r[iC]), lugar: clean(r[iD]), area: clean(r[iSub]), cese: clean(r[iCese]) });
      }
    }
  } else warn.push('No se encontró la hoja de personal de compañía (CIA).');
  // contratistas
  const shE = findSheet(wb, [/^HC EECC/, /EECC/, /CONTRAT/]);
  if (shE) {
    const a = aoaOf(XLSX, wb.Sheets[shE]); const h = findHeader(a, ['APELLIDOS Y NOMBRES', 'EMPRESA']);
    if (h >= 0) {
      const H = a[h]; const iE = colIdx(H, ['EMPRESA']), iN = colIdx(H, ['APELLIDOS Y NOMBRES']), iT = colIdx(H, ['CATEGORIA (EMPLEADO U OBRERO)', 'CATEGORIA', 'TIPO']), iS = colIdx(H, ['SEXO']), iC = colIdx(H, ['COMUNIDAD']), iD = colIdx(H, ['DEPARTAMENTO']), iDni = colIdx(H, ['NRO. DE DNI', 'DNI']);
      let last = '';
      for (const r of a.slice(h + 1)) {
        if (!clean(r[iN])) continue;
        const emp = clean(r[iE]) || last; last = emp;
        const tipo = key(r[iT]);
        out.eecc.push({ empresa: emp, nombre: clean(r[iN]), dni: clean(r[iDni]), cat: tipo.startsWith('OBR') ? 'O' : 'E', sexo: sexoDe(r[iS]), com: clean(r[iC]), lugar: clean(r[iD]) });
      }
    }
  } else warn.push('No se encontró la hoja HC EECC de contratistas.');
  // visitas y eventuales
  for (const [pats, dest] of [[[/VISITA/], 'visitas'], [[/EVENTUAL/], 'eventuales']]) {
    const sh = findSheet(wb, pats); if (!sh) continue;
    const a = aoaOf(XLSX, wb.Sheets[sh]); const h = findHeader(a, ['EMPRESA', 'DIAS']); if (h < 0) continue;
    const H = a[h]; const iE = colIdx(H, ['EMPRESA']), iR = colIdx(H, ['RUC']), iN = colIdx(H, ['APELLIDOS Y NOMBRES']), iD = colIdx(H, ['DIAS']);
    for (const r of a.slice(h + 1)) {
      const emp = clean(r[iE]); if (!emp) continue;
      const dias = num(r[iD]);
      out[dest].push({ empresa: emp, ruc: clean(r[iR]), nombre: clean(r[iN]), dias: dias > 0 ? Math.round(dias) : 1 });
    }
  }
  const sinSexo = [...out.cia, ...out.eecc].filter(p => !p.sexo);
  for (const p of sinSexo) { p.sexo = adivinaSexo(p.nombre); p.sexoAdivinado = true; }
  if (sinSexo.length) warn.push(sinSexo.length + ' trabajador(es) sin sexo en la fuerza laboral: se asignó por el nombre (' + sinSexo.filter(p => p.sexo === 'F').length + ' mujeres). Revísalos en la tabla de personal sin sexo.');
  out.sinSexo = sinSexo.map(p => ({ dni: p.dni, nombre: p.nombre, empresa: p.empresa || 'CIA', sexo: p.sexo }));
  return out;
}
function sexoDe(v) { const k = key(v); return k.startsWith('F') ? 'F' : k.startsWith('M') ? 'M' : ''; }
/* cuando falta el sexo se sugiere por el nombre (se marca para revisión) */
const FEM = new Set('MILAGROS ROSARIO CARMEN RUTH LUZ ISABEL MARIBEL NOEMI BEATRIZ INES DOLORES MERCEDES SOLEDAD MARLENE KATHERINE KATHERIN KAREN JENNIFER LIZ NANCY ELIZABETH RAQUEL ESTHER EDITH JUDITH MIRIAM MARISOL LISBETH YENNY JENNY GLADYS ROCIO PILAR CONSUELO AMPARO MARGOT LOURDES IRIS ABIGAIL SHIRLEY EVELYN MADELEYNE YAMILE NATALY NATALI NAYELI ARACELI DEYSI DAISY SUSAN GISELLE GISELL MARYORI MAYUMI NOHEMI ZORAIDA YAQUELIN JAQUELINE JACKELINE MERY MARY BETTY KELLY SHEYLA ROSMERY LIZBETH YESENIA'.split(' '));
const MASC_A = new Set('BAUTISTA JOSHUA LUCA NICOLA ZACARIAS ELIAS GARCIA'.split(' '));
function adivinaSexo(nombre) {
  const t = key(nombre).split(/\s+/).filter(Boolean); if (!t.length) return 'M';
  const isF = w => FEM.has(w) || (w.length > 2 && w.endsWith('A') && !MASC_A.has(w));
  const last = t[t.length - 1], prev = t.length >= 4 ? t[t.length - 2] : '';
  return (isF(last) || FEM.has(prev)) ? 'F' : 'M';
}

/* ---------- Anexo A (clasificación) ---------- */
const COLS16 = []; for (const c of ['O', 'E']) for (const s of ['M', 'F']) for (const l of ['L', 'R', 'N', 'X']) COLS16.push(c + s + l);
function conteo16(personas, region, sexoFix) {
  const v = Array(16).fill(0);
  for (const p of personas) {
    const sx = (sexoFix && sexoFix[p.dni]) || p.sexo || 'M';
    const i = COLS16.indexOf((p.cat === 'O' ? 'O' : 'E') + sx + clasificar(p.com, p.lugar, region));
    if (i >= 0) v[i]++;
  }
  return v;
}
/* devuelve filas del Anexo A: titular + contratistas (orden alfabético) */
function anexoA(fl, unidadId, cfg, ordenPrevio) {
  cfg = cfg || {}; const U = UNIDADES[unidadId];
  const rucs = {}, disp = {}; for (const [k, v] of Object.entries(Object.assign({}, RUCS, cfg.rucs || {}))) { rucs[key(k)] = v; disp[key(k)] = clean(k); } delete rucs[key(TITULAR.nombre)];
  const ciaPers = fl.cia.filter(p => p.cat === 'E' || p.cat === 'O');
  const rows = [{ tipo: 'TITULAR', ruc: TITULAR.ruc, nombre: TITULAR.nombre, v: conteo16(ciaPers, U.region, cfg.sexoFix), titular: true }];
  const by = new Map();
  for (const p of fl.eecc) { const k = key(p.empresa); if (!by.has(k)) by.set(k, { nombre: p.empresa, pers: [] }); by.get(k).pers.push(p); }
  const visRuc = {}; for (const x of [...fl.visitas, ...fl.eventuales]) if (/^\d{11}$/.test(x.ruc)) visRuc[key(x.empresa)] = +x.ruc;
  const cont = [...by.values()].map(e => {
    const canon = Object.keys(rucs);
    let nombre = (cfg.anexoNombre || {})[key(e.nombre)] || '';
    let ruc = '';
    if (!nombre) { const i = matchEmpresa(e.nombre, canon, null); if (i >= 0) { nombre = disp[canon[i]]; ruc = rucs[canon[i]]; } }
    if (!ruc && nombre) ruc = rucs[key(nombre)] || '';
    if (!ruc) ruc = visRuc[key(e.nombre)] || '';
    return { tipo: 'EMPRESA CONEXA', ruc, nombre: nombre || e.nombre.toUpperCase(), fuente: e.nombre, v: conteo16(e.pers, U.region, cfg.sexoFix) };
  });
  // mismo orden del Anexo A anterior; las empresas nuevas van al final en orden alfabético
  const ord = (ordenPrevio || []).filter(o => !esTitular(o.nombre) && key(o.nombre) !== key(TITULAR.nombre));
  const pos = x => { let i = ord.findIndex(o => key(o.nombre) === key(x.nombre)); if (i < 0) i = matchEmpresa(x.nombre, ord.map(o => o.nombre)); if (i < 0 && x.fuente) i = matchEmpresa(x.fuente, ord.map(o => o.nombre)); return i; };
  for (const x of cont) { const i = pos(x); if (i >= 0) { x.nombre = ord[i].nombre; if (!x.ruc && ord[i].ruc) x.ruc = ord[i].ruc; } x._o = i < 0 ? 1e6 : i; }
  cont.sort((a, b) => a._o - b._o || key(a.nombre).localeCompare(key(b.nombre)));
  return rows.concat(cont);
}

/* ---------- Horas hombre del mes por empresa ---------- */
/* lista = nombres de empresas del cuadro acumulado (fila "HORAS H. ACUM"); devuelve filas emparejadas y nuevas */
function horasHombre(fl, unidadId, year, month, lista, cfg) {
  cfg = cfg || {}; const U = UNIDADES[unidadId]; const dias = diasMes(year, month);
  const map = Object.assign({}, cfg.empresaMap || {});
  const rows = (lista || []).map(n => ({ nombre: n, emp: 0, obr: 0, ev: 0, evDias: 0, fuentes: [] }));
  const titIdx = () => { let i = rows.findIndex(r => esTitular(r.nombre)); if (i < 0) { rows.unshift({ nombre: U.titularHH, emp: 0, obr: 0, ev: 0, evDias: 0, fuentes: [], nuevo: true }); i = 0; } return i; };
  const get = (name, isTit) => {
    if (isTit || esTitular(name)) return rows[titIdx()];
    let i = matchEmpresa(name, rows.map(r => r.nombre), map);
    if (i < 0) { rows.push({ nombre: clean(name).toUpperCase(), emp: 0, obr: 0, ev: 0, evDias: 0, fuentes: [], nuevo: true }); i = rows.length - 1; }
    const r = rows[i]; if (!r.fuentes.includes(clean(name))) r.fuentes.push(clean(name)); return r;
  };
  const t = get(U.titularHH, true);
  for (const p of fl.cia) { if (p.cat === 'O') t.obr++; else t.emp++; }   // practicantes cuentan como empleados
  t.fuentes.push('Personal de compañía');
  for (const p of fl.eecc) { const r = get(p.empresa); if (p.cat === 'O') r.obr++; else r.emp++; }
  const excl = (cfg.excluirVisitas || EXCLUIR_VISITAS).map(key);
  const excluidas = [];
  for (const v of [...fl.visitas, ...fl.eventuales]) {
    if (excl.some(x => x && (key(v.empresa) === x || key(v.empresa).startsWith(x + ' ') || sig(v.empresa).includes(x)))) { excluidas.push(v); continue; }
    const r = get(v.empresa); r.ev++; r.evDias += v.dias;
  }
  for (const r of rows) { r.hh = (r.emp + r.obr) * 8 * dias + r.evDias * 8; r.formula = '=(U{r}*8*' + dias + ')' + (r.evDias ? '+(' + r.evDias + '*8)' : ''); }
  return { dias, rows: rows, excluidas };
}
/* visitas de autoridades que no suman horas hombre (fiscalizaciones); editable en Configuración */
const EXCLUIR_VISITAS = ['OSINERGMIN', 'SUNAFIL', 'OEFA', 'ANA', 'SENACE', 'MINEM', 'DREM', 'DIRESA', 'SUCAMEC', 'DIGESA'];

/* ---------- Anexos del mes anterior (historial acumulado) ---------- */
function totalRange(aoa, col) {
  // busca la fila TOTAL en la columna B y lee el rango del SUM de la columna indicada
  for (let i = 5; i < aoa.length; i++) if (/^TOTAL/.test(key(aoa[i][1]))) return { totalRow: i };
  return null;
}
function leerAnexosPrevios(XLSX, wb) {
  const res = { companias: [], anio: null, mes: null };
  const sh = findSheet(wb, [/^HORAS H/]); if (!sh) return null;
  const a = aoaOf(XLSX, wb.Sheets[sh]);
  const tit = a.slice(0, 6).map(r => r.map(clean).join(' ')).join(' ');
  const my = tit.match(/(20\d\d)/); if (my) res.anio = +my[1];
  const h = a.findIndex(r => key(r[2]) === 'ENERO'); if (h < 0) return null;
  for (let i = h + 1; i < a.length; i++) {
    const r = a[i]; const n = clean(r[17]) ? String(r[17]) : String(r[1] || '');
    if (/^TOTAL/.test(key(r[1])) || /^TOTAL/.test(key(r[17]))) break;
    if (!clean(n) || /^=/.test(n)) continue;
    res.companias.push({ nombre: n, meses: Array.from({ length: 12 }, (_, k) => num(r[2 + k])) });
  }
  // último mes con datos
  let last = 0; for (let k = 0; k < 12; k++) if (res.companias.some(c => c.meses[k] > 0)) last = k + 1;
  res.mes = last;
  // orden y nombres del Anexo A anterior
  const sA = wb.SheetNames.find(n => key(n) === 'ANEXO A');
  res.ordenA = [];
  if (sA) { const b = aoaOf(XLSX, wb.Sheets[sA]); for (let i = 6; i < b.length; i++) { if (/^TOTAL/.test(key(b[i][1]))) break; const nm = String(b[i][3] || '').trim(); if (nm) res.ordenA.push({ nombre: nm, ruc: b[i][2] }); } }
  // acumulados del Anexo 28
  const s28 = findSheet(wb, [/ANEXO 28/]);
  if (s28) {
    const b = aoaOf(XLSX, wb.Sheets[s28]);
    const hh = b.findIndex(r => key(r[2]) === 'EMPLEADOS');
    for (let i = hh + 1; i < b.length; i++) {
      const r = b[i]; if (/^TOTAL/.test(key(r[1]))) break; if (!clean(r[1])) continue;
      const c = res.companias.find(x => key(x.nombre) === key(r[1])) || res.companias[matchEmpresa(r[1], res.companias.map(x => x.nombre))];
      const acum = { inc: num(r[6]), incp: num(r[8]), leve: num(r[10]), incap: num(r[14]), mortal: num(r[15]), dias: num(r[18]) };
      acum.mes = { inc: num(r[5]), incp: num(r[7]), leve: num(r[9]), incap: num(r[11]), mortal: num(r[12]), dias: num(r[17]) };
      if (c) c.acum = acum; else res.companias.push({ nombre: clean(r[1]), meses: Array(12).fill(0), acum });
    }
  }
  return res;
}

/* ---------- Eventos (accidentes / incidentes) desde ConsultaEvento ---------- */
const CLASES = { INC: 'Incidente', INCP: 'Incidente peligroso', LEVE: 'Accidente leve', ATP: 'Accidente con tiempo perdido', MORTAL: 'Accidente mortal', DAP: 'Daño a la propiedad', NO: 'No se reporta' };
function eventosMes(rows, unidadId, year, month) {
  const U = UNIDADES[unidadId]; const g = (o, k) => { for (const x in o) if (key(x) === key(k)) return o[x]; return ''; };
  return rows.filter(r => !/HALLAZGO/.test(key(g(r, 'TIPO DE EVENTO'))) && key(g(r, 'UNIDAD/DEPENDENCIA')) === key(U.hoc)).map(r => {
    const d = parseD(g(r, 'FECHA DEL EVENTO')) || parseD(g(r, 'FECHA DEL REPORTE'));
    return { r, d };
  }).filter(x => x.d && x.d.getUTCFullYear() === year && x.d.getUTCMonth() + 1 === month).map(({ r, d }) => {
    const te = key(g(r, 'TIPO DE EVENTO')), cl = key(g(r, 'CLASIFICACION') || g(r, 'CLASIFICACIÓN'));
    let clase = 'INC';
    if (/TRANSITO|FUERA DE LA UNIDAD/.test(te)) clase = 'NO';
    else if (/MORTAL/.test(cl)) clase = 'MORTAL';
    else if (/TIEMPO PERDIDO|INCAPACIT/.test(cl)) clase = 'ATP';
    else if (/LEVE/.test(cl)) clase = 'LEVE';
    else if (/PELIGROSO/.test(cl)) clase = 'INCP';
    else if (/DANO|PROPIEDAD/.test(cl)) clase = 'DAP';
    const rep = clean(g(r, 'REPORTADO POR')); const i = rep.indexOf(' - ');
    const empresa = /CONTRA/.test(key(g(r, 'TIPO USUARIO'))) && i > 0 ? rep.slice(i + 3) : 'CIA';
    return { codigo: clean(g(r, 'CÓDIGO') || g(r, 'CODIGO')), fecha: d.toISOString().slice(0, 10), tipoEvento: clean(g(r, 'TIPO DE EVENTO')), clasificacion: clean(g(r, 'CLASIFICACIÓN') || g(r, 'CLASIFICACION')),
      clase, empresa, reporta: rep, lugar: clean(g(r, 'LUGAR DEL EVENTO')), areaEv: clean(g(r, 'ÁREA DEL EVENTO') || g(r, 'AREA DEL EVENTO')), descripcion: clean(g(r, 'DESCRIPCIÓN DEL EVENTO') || g(r, 'DESCRIPCION DEL EVENTO')), riesgo: clean(g(r, 'RIESGO CRÍTICO ASOCIADO')), tipoTabla: '', dias: 0,
      nota: !cl && /ACCIDENTE/.test(te) ? 'Accidente sin clasificación en Safety HOC: revisa la clase.' : '' };
  }).sort((a, b) => a.fecha.localeCompare(b.fecha));
}

/* ---------- Inspecciones planeadas (INPListaExcel) ---------- */
function inspecciones(rows, unidadId, year, month) {
  const U = UNIDADES[unidadId]; const g = (o, k) => { for (const x in o) if (key(x) === key(k)) return o[x]; return ''; };
  // líneas numeradas "1. …", "2) …" → {n, texto}
  const lines = s => String(s || '').replace(/\r/g, '').split('\n').map(x => x.trim()).filter(x => /^\d+\s*[.)-]/.test(x)).map(x => ({ n: +x.match(/^\d+/)[0], texto: x.replace(/^\d+\s*[.)-]\s*/, '') }));
  const obsLista = [];
  const lst = rows.filter(r => key(g(r, 'UNIDAD/DEPENDENCIA')) === key(U.hoc) && /PLANEADA/.test(key(g(r, 'TIPO DE INSPECCION'))))
    .filter(r => { const d = parseD(g(r, 'FECHA INSPECCION') || g(r, 'FECHA INSPECCIÓN')); return d && d.getUTCFullYear() === year && d.getUTCMonth() + 1 === month; })
    .map(r => {
      const codigo = clean(g(r, 'CODIGO') || g(r, 'CÓDIGO')), area = clean(g(r, 'AREA INSPECCIONADA') || g(r, 'ÁREA INSPECCIONADA'));
      const obs = lines(g(r, 'PROBLEMA'));
      const est = lines(g(r, 'ESTADO PLAN ACCION') || g(r, 'ESTADO PLAN ACCIÓN'));
      // cada observación toma el estado de su plan de acción con el mismo número (si no hay, el estado de la inspección)
      const cerradaInsp = /CERRAD/.test(key(g(r, 'ESTADO')));
      obs.forEach((o, i) => { const e = est.find(x => x.n === o.n) || est[i]; const cerrada = e ? /CERRAD/.test(key(e.texto)) : cerradaInsp;
        obsLista.push({ id: codigo + '#' + o.n, codigo, area, n: o.n, texto: o.texto, cerrada }); });
      const cerr = obsLista.filter(x => x.codigo === codigo && x.cerrada).length;
      return { codigo, area, fecha: clean(g(r, 'FECHA INSPECCION') || g(r, 'FECHA INSPECCIÓN')), tipo: clean(g(r, 'TIPO DE INSPECCION PLANEADA') || g(r, 'TIPO DE INSPECCIÓN PLANEADA')), estado: clean(g(r, 'ESTADO')), obs: obs.length, cerradas: cerr };
    });
  const obs = obsLista.length, lev = obsLista.filter(x => x.cerrada).length;
  // inspecciones realizadas = áreas inspeccionadas sin repetir (varias inspecciones a la misma área cuentan una);
  // las observaciones sí se cuentan todas
  const areas = [...new Set(lst.map(x => key(x.area)).filter(Boolean))];
  lst.forEach(x => { x.repetida = lst.findIndex(y => key(y.area) === key(x.area)) !== lst.indexOf(x); });
  return { lista: lst, observacionesLista: obsLista, realizadas: areas.length, inspeccionesTotal: lst.length, areas, observaciones: obs, levantadas: lev, enProceso: obs - lev };
}
/* ---------- PPT de eventos del mes (reporte flash / investigación) ---------- */
// ¿el texto de un PPT es de salud e higiene o de un evento?
function tipoPPT(texto, tablasHigiene) {
  const k = key(texto);
  if (tablasHigiene > 0 || /HIGIENE INDUSTRIAL|MONITOREO DE (GASES|AGENTES)|SALUD OCUPACIONAL|EXAMENES MEDICOS|AUSENTISMO/.test(k)) return 'salud';
  if (/INCIDENTE|ACCIDENTE|REPORTE FLASH|FLASH REPORT|ALERTA DE SEGURIDAD|INVESTIGACION|CUASI ?ACCIDENTE|EVENTO/.test(k)) return 'evento';
  return null;
}
// datos que se pueden leer de un PPT de evento
function datosPPTEvento(texto) {
  const k = key(texto); const fechas = [];
  for (const m of String(texto).matchAll(/(\d{1,2})\s*[\/.-]\s*(\d{1,2})\s*[\/.-]\s*(\d{2,4})/g)) { let y = +m[3]; if (y < 100) y += 2000; fechas.push(y + '-' + String(+m[2]).padStart(2, '0') + '-' + String(+m[1]).padStart(2, '0')); }
  const mm = k.match(/(\d{1,2}) DE (ENERO|FEBRERO|MARZO|ABRIL|MAYO|JUNIO|JULIO|AGOSTO|SETIEMBRE|SEPTIEMBRE|OCTUBRE|NOVIEMBRE|DICIEMBRE)( DEL?)? (20\d\d)/g) || [];
  for (const x of mm) { const r = x.match(/(\d{1,2}) DE (\w+)(?: DEL?)? (20\d\d)/); const mi = mesDeTexto(r[2]); if (mi) fechas.push(r[3] + '-' + String(mi).padStart(2, '0') + '-' + String(+r[1]).padStart(2, '0')); }
  const codigos = (k.match(/\b[A-Z]{2,5}-?\d{3,}[-\d]*\b/g) || []);
  const d = k.match(/(\d{1,3})\s*DIAS?\s*(PERDIDOS|DE DESCANSO|DE INCAPACIDAD|DE DESCANSO MEDICO)|DESCANSO MEDICO (DE |POR )?(\d{1,3})\s*DIAS?/);
  const dias = d ? +(d[1] || d[4]) : null;
  // "Según el tipo : 06. Choques contra ..." = tipo de la Tabla 10 del Anexo 31
  const t = k.match(/SEGUN EL TIPO\s*:?\s*(\d{1,2})\b/); const tipo = t && +t[1] >= 1 && +t[1] <= 22 ? +t[1] : null;
  const n = k.match(/(INCIDENTE|ACCIDENTE[A-Z ]*|ACTP|ATP)\s*N\s*[°ºO.]*\s*(\d{1,3})/); const numero = n ? n[0].replace(/\s+/g, ' ') : null;
  return { fechas: [...new Set(fechas)], codigos, dias, tipo, numero };
}
// ficha del evento leída de las tablas del PPT: {campos: {ETIQUETA: valor}, inv: {ETIQUETA: valor del primer involucrado}}
function fichaPPTEvento(slides) {
  const campos = {}, inv = {};
  for (const sl of slides || []) for (const tb of sl.tablas || []) {
    const rows = (tb.rows || []).map(r => (r.cells || r).map(c => clean(typeof c === 'string' ? c : c.text)));
    if (!rows.length) continue;
    if (/NOMBRES? Y APELLIDOS|APELLIDOS Y NOMBRES?/.test(key(rows[0][0]))) { for (const r of rows) if (r[0] && r[1] && !inv[key(r[0])]) inv[key(r[0])] = r[1]; continue; }
    for (const r of rows) { const c = r.filter(x => x !== ''); if (c.length < 2) continue; const v = c[c.length - 1]; if (v === ':' || /^EVIDENCIA|^HALLAZGO/.test(key(c[0]))) continue; if (!campos[key(c[0])]) campos[key(c[0])] = v.replace(/^:\s*/, ''); }
  }
  // datos generales escritos como texto: "Etiqueta<tab>: valor"
  for (const sl of slides || []) for (const l of sl.lineas || []) {
    const m = String(l).match(/^\s*([^:]{2,60}?)\s*:\s*(\S.*)$/); if (!m) continue;
    const k = key(m[1].replace(/\s+/g, ' ')); if (!campos[k]) campos[k] = clean(m[2]);
  }
  return { campos, inv };
}
// asigna cada PPT al evento que corresponde (código, fecha o empresa)
function emparejarPPTEventos(eventos, ppts) {
  const usados = new Set();
  return eventos.map(e => {
    let mejor = null, pts = 0;
    ppts.forEach((p, i) => { const d = p.datos || datosPPTEvento(p.texto); const k = key(p.texto + ' ' + p.name); let s = 0;
      if (e.codigo && k.includes(key(e.codigo))) s += 10;
      if (e.codigo && /\d{3,}/.test(e.codigo) && k.includes(e.codigo.match(/\d{3,}[-\d]*$/)[0])) s += 4;
      if (d.fechas.includes(e.fecha)) s += 5;
      const dm = e.fecha.slice(8, 10) + '.' + e.fecha.slice(5, 7); if (k.includes(dm) || k.includes(e.fecha.slice(8, 10) + '-' + e.fecha.slice(5, 7))) s += 2;
      const emp = key(e.empresa || '').split(' ').filter(w => w.length > 3)[0]; if (emp && k.includes(emp)) s += 2;
      if (s > pts && !usados.has(i)) { pts = s; mejor = i; } });
    if (mejor != null && pts >= 5) { usados.add(mejor); return mejor; }
    return null;
  });
}

/* ---------- Clasificación automática del peligro (A / M / B) ----------
   Criterio: severidad potencial de la observación.
   A = puede causar muerte o lesión grave (rocas, caídas de altura/borde, energía eléctrica expuesta,
       espacios confinados y gases, explosivos, equipo pesado en maniobra de riesgo, carga suspendida).
   M = puede causar lesión con tiempo perdido o daño moderado (guardas, herramientas y equipos defectuosos,
       EPP, sustancias químicas, extintores, tropiezos y caídas al mismo nivel, objetos que pueden caer).
   B = orden y limpieza, señalización, rotulado, documentos, residuos e infraestructura menor.
   Se revisa en orden A → M; si no coincide nada, B. La persona puede cambiar cualquier clase. */
const REGLAS_PELIGRO = [
  ['A', 'Desprendimiento de rocas', /ROCA(S)? (COLGADA|SUELTA|SOBRE)|DESPRENDIMIENTO DE ROCA|CAIDA DE ROCA|SOSTENIMIENTO|DESATADO|PLANCHON/],
  ['A', 'Caída a distinto nivel', /DISTINTO NIVEL|DIFERENTE NIVEL|CAIDA(S)? A DESNIVEL|BORDE DE (TALUD|EXCAVACION|PLATAFORMA)|SIN (BARANDA|BARANDAS|PARAPETO|LINEA DE VIDA|ARNES)|TRABAJO(S)? EN ALTURA|ABERTURA EN (EL )?PISO|ESPACIOS? VACIOS? AL COSTADO/],
  ['A', 'Energía eléctrica expuesta', /CABLE(S)? (DE ENERGIA |ELECTRICO(S)? |SUELTOS )?EXPUESTO|CONEXION(ES)? EXPUESTA|PUNTO DE CONEXION EXPUESTO|CORTO ?CIRCUITO|EMPALME(S)? (EXPUESTO|SIN AISLA)|TABLERO (ELECTRICO )?(SIN TAPA|ABIERTO|EN EL PISO)|RIESGO DE CONTACTO|BLOQUEO Y ETIQUETADO|SIN BLOQUEO|ENERGIA(S)? PELIGROSA|ALTA TENSION|ELECTROCUCION/],
  ['A', 'Espacio confinado / gases', /ESPACIO(S)? CONFINADO|GASES TOXICO|INTOXICACION|MONOXIDO|ATMOSFERA|DEFICIENCIA DE OXIGENO/],
  ['A', 'Explosivos', /EXPLOSIVO|VOLADURA|POLVORIN|DETONADOR|TIRO CORTADO|TIRO FALLADO/],
  ['A', 'Equipo pesado en maniobra de riesgo', /(VOLQUETE|EXCAVADORA|TRACTOR|CARGADOR|SCOOP|CAMION).{0,80}(DESNIVEL|TALUD|CUESTA|MANIOBRA|SIN (VIGIA|ILUMINACION))/],
  ['A', 'Carga suspendida / izaje', /CARGA SUSPENDIDA|IZAJE|ESLINGA|GRUA/],
  ['M', 'Partes móviles sin guarda', /\bGUARDAS?\b|HOMBRE MUERTO|PARTES MOVILES|FAJA(S)? SIN/],
  ['M', 'Herramientas o equipos defectuosos', /DISCO DE (CORTE|DESBASTE)|AMOLADORA|HERRAMIENTA(S)? (MANUAL(ES)? )?(DEFECTUOSA|DESGASTADA|HECHIZA|EN MAL ESTADO)|INTERRUPTOR EN MAL ESTADO|TOMACORRIENTE|ENCHUFE|EXTENSION(ES)? (ELECTRICA|EN MAL)|ESTUFA|CALEFACTOR|BLOQUE RETRACTIL|DRIZA|ESCALERA/],
  ['M', 'Equipo de protección personal', /\bEPP|RESPIRADOR|CASCO|LENTES DE SEGURIDAD|GUANTES|PROTECCION (AUDITIVA|RESPIRATORIA)|POLUCION|POLVO/],
  ['M', 'Sustancias químicas / derrames', /QUIMIC|NFPA|MSDS|HOJA(S)? DE (DATOS DE )?SEGURIDAD|DERRAME|ANTIDERRAME|COMBUSTIBLE|ACEITE|CIANURO|ACIDO|REACTIVO|INFLAMABLE/],
  ['M', 'Emergencias / extintores', /EXTINTOR|LAVA ?OJOS|DUCHA DE EMERGENCIA|BOTIQUIN|CAMILLA|LUZ DE EMERGENCIA|LUCES DE EMERGENCIA|RUTA DE EVACUACION/],
  ['M', 'Caídas al mismo nivel / tropiezos', /MISMO NIVEL|TROPIEZO|DESNIVEL|PISO (IRREGULAR|LEVANTADO|RESBALADIZO|MOJADO)|TERRENO IRREGULAR|PELDANO|ACCESO (PEATONAL )?(OBSTRUIDO|EN MAL ESTADO|SIN PASOS)|OBSTRUYE (EL )?ACCESO|SIN ILUMINACION|DEFICIENCIA DE ILUMINACION|INSUFICIENTE ILUMINACION|ILUMINACION (DEFICIENTE|INSUFICIENTE)/],
  ['M', 'Objetos que pueden caer o cortar', /SIN (SUJECION|ASEGURAR)|APILAD|APILAMIENTO|DESPRENDID|RIESGO DE CAIDA DE (MATERIAL|OBJETO)|FILOS|PUNZOCORTANTE|CLAVOS EXPUESTOS|VIDRIO|ALAMBRES? (CORTADO|EXPUESTO)/],
  ['M', 'Vías y tránsito vehicular', /MURO DE SEGURIDAD|BERMA DE SEGURIDAD|TRANSITO (DE EQUIPOS|VEHICULAR)|PASE PEATONAL|SIN VIGIA|\bCONOS?\b|\bTACOS\b|SENALIZACION REFLECTIVA/]
];
function clasificarObservacion(texto) {
  const k = key(texto);
  for (const [c, motivo, re] of REGLAS_PELIGRO) if (re.test(k)) return { clase: c, motivo };
  return { clase: 'B', motivo: 'Orden, señalización, documentos o infraestructura menor' };
}

/* ---------- Inspecciones del mes: planeadas (INP) + gerenciales de los líderes (IGE) ----------
   - Planeadas: varias filas de la misma área el mismo día son una inspección (modo 'areaDia');
     con modo 'area' se cuenta una por área en el mes.
   - Gerenciales: una por área y día, sin las de las personas excluidas (jefe de seguridad).
   - Observaciones: solo las de las inspecciones planeadas (repetidas en la misma área cuentan una vez); levantada = "Cerrado" en ESTADO PLAN ACCIÓN. */
function inspeccionesMes(inpRows, igeRows, unidadId, year, month, opts) {
  opts = opts || {}; const modo = opts.modo === 'area' ? 'area' : 'areaDia';
  const excl = (opts.excluir || []).map(key).filter(Boolean);
  const U = UNIDADES[unidadId]; const g = (o, k) => { for (const x in o) if (key(x) === key(k)) return o[x]; return ''; };
  const lines = s => String(s || '').replace(/\r/g, '').split('\n').map(x => x.trim()).filter(x => /^\d+\s*[.)-]/.test(x)).map(x => ({ n: +x.match(/^\d+/)[0], texto: x.replace(/^\d+\s*[.)-]\s*/, '') }));
  const enMes = r => { const d = parseD(g(r, 'FECHA INSPECCION')); return d && d.getUTCFullYear() === year && d.getUTCMonth() + 1 === month; };
  const deUnidad = r => key(g(r, 'UNIDAD/DEPENDENCIA')) === key(U.hoc);
  const excluido = por => { const k = key(por); return excl.find(e => e.split(' ').filter(Boolean).every(w => k.includes(w))) || null; };
  const lista = [], obsLista = [];
  const add = (r, fuente) => {
    const codigo = clean(g(r, 'CODIGO')), area = clean(g(r, 'AREA INSPECCIONADA')), fecha = clean(g(r, 'FECHA INSPECCION')), por = clean(g(r, 'INSPECCIONADO POR'));
    const ex = fuente === 'IGE' ? excluido(por) : null;
    const obs = lines(g(r, 'PROBLEMA')), est = lines(g(r, 'ESTADO PLAN ACCION'));
    const cerradaInsp = /CERRAD|FECHAD/.test(key(g(r, 'ESTADO')) + ' ' + key(g(r, 'ESTADO IGE')));
    const it = { codigo, fuente, area, fecha, por, sector: clean(g(r, 'SECTOR')), tipo: clean(g(r, 'TIPO DE INSPECCION PLANEADA') || g(r, 'INSPECCION SOBRE')), obs: obs.length, excluida: ex, cerradas: 0 };
    // las observaciones solo se cuentan de las inspecciones planeadas (las IGE solo suman en inspecciones realizadas)
    if (!ex && fuente === 'PLANEADA') obs.forEach((o, i) => { const e = est.find(x => x.n === o.n) || est[i]; const cerrada = e ? /CERRAD|FECHAD/.test(key(e.texto)) : cerradaInsp;
      const c = clasificarObservacion(o.texto); if (cerrada) it.cerradas++;
      obsLista.push({ id: codigo + '#' + o.n, codigo, fuente, area, n: o.n, texto: o.texto, cerrada, auto: c.clase, motivo: c.motivo }); });
    lista.push(it);
  };
  (inpRows || []).filter(r => deUnidad(r) && /PLANEADA/.test(key(g(r, 'TIPO DE INSPECCION'))) && enMes(r)).forEach(r => add(r, 'PLANEADA'));
  (igeRows || []).filter(r => deUnidad(r) && enMes(r)).forEach(r => add(r, 'IGE'));
  // agrupar: planeadas por área+día (o área); gerenciales por área+día
  const grupos = new Map();
  for (const it of lista) { if (it.excluida) continue;
    const k = it.fuente + '|' + key(it.area) + (it.fuente === 'PLANEADA' && modo === 'area' ? '' : '|' + it.fecha);
    if (!grupos.has(k)) { grupos.set(k, it); it.cuenta = true; } else { it.cuenta = false; it.agrupadaCon = grupos.get(k).codigo; } }
  const planeadas = lista.filter(x => x.fuente === 'PLANEADA'), ige = lista.filter(x => x.fuente === 'IGE');
  // observaciones repetidas: mismo texto en la misma área (registros duplicados en el Safety HOC) cuentan una vez
  const normObs = t => key(t).replace(/^(MMAA|SSCC|RRHH|SSOMA)\s+/, '').replace(/[^A-Z0-9 ]/g, ' ').replace(/\b(SE|EVIDENCIA|EVIDENCIO|OBSERVA|OBSERVO|DURANTE|LA|EL|LOS|LAS|DE|DEL|EN|CON|Y|A|UN|UNA|POR|PARA|QUE)\b/g, ' ').replace(/\s+/g, ' ').trim();
  const vistas = new Map();
  for (const o of obsLista) { const k = key(o.area) + '|' + normObs(o.texto); if (vistas.has(k)) { o.repetida = true; o.repiteA = vistas.get(k); } else vistas.set(k, o.id); }
  const val = obsLista.filter(o => !o.repetida);
  const obs = val.length, lev = val.filter(x => x.cerrada).length;
  return { lista, observacionesLista: obsLista, repetidas: obsLista.length - val.length, modo,
    realizadas: lista.filter(x => x.cuenta).length,
    detalle: { planeadasFilas: planeadas.length, planeadasCuentan: planeadas.filter(x => x.cuenta).length, igeFilas: ige.length, igeExcluidas: ige.filter(x => x.excluida).length, igeCuentan: ige.filter(x => x.cuenta).length },
    observaciones: obs, levantadas: lev, enProceso: obs - lev };
}
/* conteos por clase a partir de la clasificación de cada observación ({id: 'A'|'M'|'B'}) */
function conteoClases(obsLista, clases) {
  const r = { A: 0, M: 0, B: 0, levA: 0, levM: 0, levB: 0, procA: 0, procM: 0, procB: 0, sinClase: 0 };
  // el nivel de riesgo se elige a mano; si alguna queda sin elegir se usa la sugerencia del sistema (para que el cuadro cuadre)
  for (const o of obsLista) { if (o.repetida) continue; let c = clases && clases[o.id]; if (!c) { r.sinClase++; c = o.auto || 'B'; } r[c]++; const est = clases && clases[o.id + '@est']; const cerrada = est ? est === 'L' : o.cerrada; if (cerrada) r['lev' + c]++; else r['proc' + c]++; }
  return r;
}
/* incidentes/accidentes del año hasta el mes, por clase (para cruzar con los acumulados) */
function eventosAnio(rows, unidadId, year, month) {
  const out = { INC: 0, INCP: 0, LEVE: 0, ATP: 0, MORTAL: 0, DAP: 0, NO: 0 };
  for (let m = 1; m <= month; m++) for (const e of eventosMes(rows, unidadId, year, m)) out[e.clase]++;
  return out;
}
/* ---------- CPI ---------- */
/* CPI de un área. Usa la hoja resumen del mes ("FORMATO DE PUNTUACIÓN POR ÁREAS : AREA Y EC."), que ya pondera
   el área con su contratista (p. ej. Mantenimiento 90 % + MITTA 10 %) y trae la población. Si no existe, usa la primera hoja. */
function hojaResumenCpi(wb) {
  return wb.SheetNames.find(n => { const a = aoaOf(XLSX_(), wb.Sheets[n]).slice(0, 4).map(r => r.join(' ')).join(' '); return /PUNTACION POR AREAS|PUNTUACION POR AREAS/.test(key(a)); });
}
let _X = null; const XLSX_ = () => _X;
const RX_AREA = /^AREA\s*\/?\s*(E\.?\s*C|EE\.?\s*CC|EMPRESA)/;
// ¿el texto de las primeras filas es de un CPI de área? (etiqueta AREA/EC, o el bloque I. CUMPLIMIENTO … IV. REVISIÓN)
function esCpiArea(flat) { const k = key(flat); return /AREA\s*\/\s*(E\.?\s*C|EE\.?\s*CC)/.test(k) || (/I\.\s*CUMPLIMIENTO/.test(k) && /II\.\s*SEGUIMIENTO/.test(k)); }
// área a partir del nombre del archivo: "5. CPI - MANTENIMIENTO - OCTUBRE (1).xlsx" -> MANTENIMIENTO
function areaDeNombre(n) { let k = key(String(n).replace(/\.[a-z0-9]+$/i, '')); k = k.replace(/\(\d+\)/g, ' ').replace(/^\s*\d+\s*[.\-)]*\s*/, ' ').replace(/\bCPI\b/g, ' ').replace(/\b20\d\d\b/g, ' ');
  for (const m of MESES.concat(['SEPTIEMBRE'])) k = k.replace(new RegExp('\\b' + m + '\\b', 'g'), ' ');
  return clean(k.replace(/[-_.]+/g, ' ')); }
const MES_ABR = ['ENE', 'FEB', 'MAR', 'ABR', 'MAY', 'JUN', 'JUL', 'AGO', 'SET', 'OCT', 'NOV', 'DIC'];
// número de mes (1-12) de un nombre de hoja o texto ("NOVIEMBRE", "NOV 2026", "SEPTIEMBRE"), o 0
function mesDeTexto(t) { const k = key(t); if (/SEPTIEMBRE|^SEP\b/.test(k)) return 9; let i = MESES.findIndex(m => k.startsWith(m)); if (i >= 0) return i + 1; i = MES_ABR.findIndex(m => new RegExp('^' + m + '\\b|^' + m + '[ .\\-_]').test(k)); return i + 1; }
// hoja del mes en un libro de CPI de área (prefiere el mes pedido)
function hojaMesCpi(names, mes) { const c = names.filter(n => mesDeTexto(n) > 0); return c.find(n => mesDeTexto(n) === mes) || c[c.length - 1] || null; }
function leerCpiArea(XLSX, wb, wbFirst) {
  _X = XLSX;
  const w1 = wbFirst || wb; const a1 = aoaOf(XLSX, w1.Sheets[w1.SheetNames[0]]);
  let area = '', mes = '';
  for (const r of a1.slice(0, 15)) for (const c of r) { const k = key(c); if (RX_AREA.test(k) && !area) area = clean(String(c).split(':').slice(1).join(':')); if (/^FECHA\s*:/.test(k) && !mes) mes = clean(String(c).split(':').slice(1).join(':')); }
  const find = (a, re, P) => { for (let i = 0; i < a.length; i++) if (re.test(key(a[i][0]) + ' ' + key(a[i][1]))) { for (let j = i; j < i + 4 && j < a.length; j++) if (typeof a[j][P] === 'number') return a[j][P]; } return null; };
  const RX = [/I\. CUMPLIMIENTO/, /II\. SEGUIMIENTO/, /III\. ENTREVISTAS/, /IV\. REVISION/];
  let v = RX.map(re => find(a1, new RegExp('^' + re.source), 15)), poblacion = null, combinado = false, partes = [];
  const hr = hojaResumenCpi(wb);
  if (hr) {
    const a = aoaOf(XLSX, wb.Sheets[hr]);
    const filas = RX.map(re => a.find(r => re.test(key(r[1]))));
    if (filas.every(Boolean)) {
      // última columna numérica de cada fila = promedio ponderado final
      const last = r => { for (let j = r.length - 1; j >= 2; j--) if (typeof r[j] === 'number') return r[j]; return null; };
      const vv = filas.map(last); if (vv.every(x => x != null)) { v = vv; combinado = true; }
    }
    // tabla de población: filas con nombre en B, número en C y peso en D, cerrada por la suma
    const pi = a.findIndex((r, i) => i > 11 && typeof r[2] === 'number' && typeof r[3] === 'number' && clean(r[1]));
    if (pi >= 0) { let tot = 0; for (let i = pi; i < a.length && typeof a[i][2] === 'number'; i++) { if (/^TOTAL/.test(key(a[i][1])) || !clean(a[i][1])) { tot = a[i][2]; break; } partes.push({ nombre: clean(a[i][1]), n: a[i][2] }); tot += 0; }
      poblacion = tot || partes.reduce((s, x) => s + x.n, 0); }
  }
  if (!mes && hr) mes = hr;
  return { area, mes, v, total: v.reduce((s, x) => s + (+x || 0), 0), poblacion, combinado, partes, hoja: hr || '' };
}
const CPI_AREAS = [['MANTENIMIENTO', /MANTEN/], ['MEDIO AMBIENTE', /MEDIO AMB/], ['GESTIÓN HUMANA', /GESTION HUMANA|GEST\. HUMANA|RECURSOS HUMANOS/], ['LOGISTICA', /LOGIST/], ['PLAN/INFRA', /PLANEAM|INFRAEST/], ['PROYECTOS', /PROYECT/], ['SEG. CIVIL', /SEGURIDAD CIVIL|SEG\. CIVIL|SSCC/], ['SALUD E HIGIENE', /SALUD/], ['GESTIÓN SOCIAL', /GESTION SOCIAL|RELAC/], ['GEOLOGÍA BF', /GEOLOG/], ['TECNOLOGÍA', /TECNOLOG/]];
function areaCpiIdx(area) { const k = key(area); if (!k) return -1; const i = CPI_AREAS.findIndex(([, re]) => re.test(k)); if (i >= 0) return i; if (/\bSSCC\b|SS\.?CC|SEG\.? CIVIL/.test(k)) return 6; if (/MANTTO|MITTA/.test(k)) return 0; if (/RRHH|RR\.?HH|EPICA/.test(k)) return 2; if (/MMAA|AMBIPAR/.test(k)) return 1; if (/\bTI\b|SISTEMAS/.test(k)) return 10; if (/HIGIENE|MEDIC/.test(k)) return 7; if (/COMUNIDAD|SOCIAL/.test(k)) return 8; return -1; }
const CPI_REQ = CPI_AREAS.map((_, i) => i).filter(i => CPI_AREAS[i][0] !== 'GEOLOGÍA BF');
function cpiPonderado(areas, poblacion) {
  // areas: array alineado a CPI_AREAS con total (o null); poblacion: array alineado
  let tot = 0, pt = 0;
  CPI_AREAS.forEach(([n], i) => { const p = +poblacion[i] || 0; pt += p; });
  CPI_AREAS.forEach(([n], i) => { if (n === 'GEOLOGÍA BF') return; const t = areas[i] == null ? 0 : areas[i]; tot += t * ((+poblacion[i] || 0) / (pt || 1)); });
  return tot;
}
function leerCpiFinal(XLSX, wb) {
  const out = { meses: Array(12).fill(null), poblacion: null, anio: null };
  const r = wb.SheetNames.find(n => /RESUMEN/.test(key(n)));
  if (r) { const a = aoaOf(XLSX, wb.Sheets[r]); for (const row of a) { const k = key(row[1]); const m = MESES.findIndex(x => k.startsWith(x)) >= 0 ? MESES.findIndex(x => k.startsWith(x)) : (MESES_ALT[k] != null ? MESES_ALT[k] : -1); if (m >= 0 && typeof row[2] === 'number') out.meses[m] = row[2]; }
    const t = a.slice(0, 4).map(x => x.join(' ')).join(' ').match(/20\d\d/); if (t) out.anio = +t[0]; }
  const m = wb.SheetNames.find(n => MESES.some(x => key(n).startsWith(x)) || /SEPTIEMBRE/.test(key(n)));
  if (m) { const a = aoaOf(XLSX, wb.Sheets[m]); const hi = a.findIndex(row => key(row[1]).startsWith('POBLACION'));
    if (hi >= 0) { out.poblacion = CPI_AREAS.map(() => 0); for (let i = hi + 1; i < hi + 14 && i < a.length; i++) { const ix = areaCpiIdx(a[i][1]); if (ix >= 0 && typeof a[i][2] === 'number') out.poblacion[ix] = a[i][2]; } } }
  return out;
}

/* ---------- Control: Indicadores del mes anterior vs Anexos del mes anterior ---------- */
// suma de enero..hasta en el archivo de Indicadores (filas 4 leves, 5 ATP, 6 mortales, 7 días; incidentes en C14..C25)
function leerIndicadoresPrevios(XLSX, wb, hasta) {
  const a = aoaOf(XLSX, wb.Sheets[wb.SheetNames[0]]); const n = v => typeof v === 'number' ? v : num(v);
  const fila = r => { let t = 0; for (let m = 1; m <= hasta; m++) t += n((a[r - 1] || [])[1 + m]); return t; };
  let inc = 0; for (let m = 1; m <= hasta; m++) inc += n((a[12 + m] || [])[2]);
  return { leve: fila(4), incap: fila(5), mortal: fila(6), dias: fila(7), inc };
}
// acumulado del Anexo 28 hasta el mes anterior al informe (si el archivo es del mismo mes, se descuenta ese mes)
function acumuladoPrevio(previo, mes) {
  const t = { leve: 0, incap: 0, mortal: 0, dias: 0, inc: 0 }; if (!previo) return null;
  for (const c of previo.companias || []) { const a = c.acum || {}, m = previo.mes === mes ? (a.mes || {}) : {}; for (const k in t) t[k] += (a[k] || 0) - (m[k] || 0); }
  return t;
}
function compararPrevios(ind, ax) {
  if (!ind || !ax) return [];
  const N = { leve: 'accidentes leves', incap: 'accidentes con tiempo perdido', mortal: 'accidentes mortales', dias: 'días perdidos', inc: 'incidentes' };
  return Object.keys(N).filter(k => Math.round(ind[k]) !== Math.round(ax[k])).map(k => N[k] + ': Indicadores ' + ind[k] + ' · Anexos ' + ax[k]);
}

/* ---------- Totales del Anexo 28 e índices ---------- */
function totales28(rows) {
  const T = { emp: 0, obr: 0, inc: 0, incA: 0, incp: 0, incpA: 0, leve: 0, leveA: 0, incap: 0, mortal: 0, incapA: 0, mortalA: 0, dias: 0, diasA: 0, hh: 0, hhA: 0, dap: 0 };
  for (const r of rows) for (const k in T) T[k] += +r[k] || 0;
  T.IF = T.hh ? (T.incap + T.mortal) * 1e6 / T.hh : 0; T.IFA = T.hhA ? (T.incapA + T.mortalA) * 1e6 / T.hhA : 0;
  T.IS = T.hh ? T.dias * 1e6 / T.hh : 0; T.ISA = T.hhA ? T.diasA * 1e6 / T.hhA : 0;
  T.IA = T.IF * T.IS / 1000; T.IAA = T.IFA * T.ISA / 1000;
  return T;
}

/* ---------- Modelo completo del mes ---------- */
/* entradas: { fl (leerFuerzaLaboral), previo (leerAnexosPrevios|null), eventos (array editado), insp, cpi:{areas:[...], poblacion:[...], previo} } */
function construirMes(unidadId, year, month, ent, cfg) {
  cfg = cfg || {}; const warn = [...((ent.fl && ent.fl.warn) || [])];
  const prev = ent.previo && ent.previo.anio === year ? ent.previo : null;
  if (ent.previo && ent.previo.anio !== year) warn.push('Los anexos anteriores son de ' + ent.previo.anio + ': se inicia un año nuevo y los acumulados empiezan en cero.');
  if (prev && prev.mes > month) warn.push('Los anexos cargados llegan hasta ' + mesCap(prev.mes) + ': se reemplaza ' + mesCap(month) + ' y se ignoran los meses posteriores. Lo ideal es cargar los anexos del mes anterior.');
  if (prev && prev.mes === month) warn.push('Los anexos cargados ya son de ' + mesCap(month) + ': se regenera el mes y los acumulados se recalculan descontando lo que ese archivo tenía en el mes.');
  if (prev && prev.mes < month - 1) warn.push('Los anexos cargados llegan hasta ' + mesCap(prev.mes) + ' y falta ' + mesCap(month - 1) + ': los acumulados podrían quedar incompletos.');
  const lista = prev ? prev.companias.map(c => c.nombre) : [];
  const A = anexoA(ent.fl, unidadId, cfg, ent.previo && ent.previo.ordenA);
  const HH = horasHombre(ent.fl, unidadId, year, month, lista, cfg);
  // eventos por empresa
  const evs = (ent.eventos || []).filter(e => e.clase !== 'NO');
  const nombres = HH.rows.map(r => r.nombre);
  const empOf = e => { if (!e.empresa || e.empresa === 'CIA' || esTitular(e.empresa)) return HH.rows.findIndex(r => esTitular(r.nombre)); return matchEmpresa(e.empresa, nombres, cfg.empresaMap); };
  const filas = HH.rows.map((r, i) => {
    const p = prev && prev.companias.find(c => key(c.nombre) === key(r.nombre));
    const meses = p ? p.meses.slice() : Array(12).fill(0);
    for (let k = month - 1; k < 12; k++) meses[k] = 0;
    meses[month - 1] = r.hh;
    const pa = (p && p.acum) || {};
    const mine = evs.filter(e => empOf(e) === i);
    const cnt = c => mine.filter(e => e.clase === c).length;
    const f = { nombre: r.nombre, nuevo: !!r.nuevo, fuentes: r.fuentes, emp: r.emp + r.ev, empFL: r.emp, obr: r.obr, ev: r.ev, evDias: r.evDias, hh: r.hh, formula: r.formula, meses,
      inc: cnt('INC'), incp: cnt('INCP'), leve: cnt('LEVE'), incap: cnt('ATP'), mortal: cnt('MORTAL'), dap: cnt('DAP'), dias: mine.reduce((s, e) => s + (+e.dias || 0), 0), eventos: mine };
    // si el archivo previo es del mismo mes (se regenera), se descuenta lo que ese archivo tenía en el mes
    const mismo = prev && prev.mes === month, pm = (mismo && pa.mes) || {};
    const base = k => Math.max(0, (pa[k] || 0) - (pm[k] || 0));
    f.incA = base('inc') + f.inc; f.incpA = base('incp') + f.incp; f.leveA = base('leve') + f.leve;
    f.incapA = base('incap') + f.incap; f.mortalA = base('mortal') + f.mortal; f.diasA = base('dias') + f.dias;
    f.hhA = meses.slice(0, month).reduce((s, x) => s + x, 0);
    f.IF = f.hh ? (f.incap + f.mortal) * 1e6 / f.hh : 0; f.IFA = f.hhA ? (f.incapA + f.mortalA) * 1e6 / f.hhA : 0;
    f.IS = f.hh ? f.dias * 1e6 / f.hh : 0; f.ISA = f.hhA ? f.diasA * 1e6 / f.hhA : 0;
    f.IA = f.IF * f.IS / 1000; f.IAA = f.IFA * f.ISA / 1000;
    return f;
  });
  const sinEmpresa = evs.filter(e => empOf(e) < 0);
  if (sinEmpresa.length) warn.push(sinEmpresa.length + ' evento(s) sin empresa reconocida: asígnalos en la tabla de eventos.');
  const sinTipo = evs.filter(e => ['INC', 'INCP', 'LEVE', 'ATP', 'MORTAL'].includes(e.clase) && !e.tipoTabla);
  if (sinTipo.length) warn.push(sinTipo.length + ' evento(s) sin tipo de la Tabla 9/10 del Anexo 31: elige el tipo para que aparezca en los Anexos 24–27.');
  const T = totales28(filas);
  return { unidad: unidadId, anio: year, mes: month, dias: HH.dias, anexoA: A, filas, T, eventos: ent.eventos || [], warn };
}

const api = { RUCS, EXCLUIR_VISITAS, MESES, mesNom, mesCap, diasMes, UNIDADES, TITULAR, CLASES, CPI_AREAS, COLS16, key, clean, num, parseD, deptoDe, clasificar, score, matchEmpresa, esTitular,
  leerFuerzaLaboral, anexoA, horasHombre, leerAnexosPrevios, eventosMes, eventosAnio, inspecciones, conteoClases, tipoPPT, datosPPTEvento, fichaPPTEvento, emparejarPPTEventos, inspeccionesMes, clasificarObservacion, REGLAS_PELIGRO, leerIndicadoresPrevios, acumuladoPrevio, compararPrevios, leerCpiArea, leerCpiFinal, areaCpiIdx, esCpiArea, areaDeNombre, mesDeTexto, hojaMesCpi, CPI_REQ, cpiPonderado, totales28, construirMes, aoaOf, findSheet };
if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.Mensual = api;
})(typeof window !== 'undefined' ? window : globalThis);
