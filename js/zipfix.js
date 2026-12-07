/* Reparación de .xlsx/.docx/.pptx incompletos (ZIP cortado: falta el índice final).
   Pasa cuando el archivo se copió o descargó a medias (OneDrive, correo, USB) o se subió mientras Excel aún lo guardaba.
   Reconstruye el índice a partir de las cabeceras locales de cada parte, sin descomprimir nada,
   y descarta solo las partes cortadas (normalmente la última imagen). */
(function (root) {
  const u32 = (d, i) => (d[i] | d[i + 1] << 8 | d[i + 2] << 16 | d[i + 3] << 24) >>> 0;
  const u16 = (d, i) => d[i] | d[i + 1] << 8;
  const esZip = d => d.length > 4 && d[0] === 0x50 && d[1] === 0x4b && d[2] === 3 && d[3] === 4;
  function tieneIndice(d) { // firma del fin del directorio central en los últimos 64 KB
    for (let i = d.length - 22, lim = Math.max(0, d.length - 65558); i >= lim; i--) if (d[i] === 0x50 && d[i + 1] === 0x4b && d[i + 2] === 5 && d[i + 3] === 6) return true;
    return false;
  }
  function buscar(d, a, b, c, e, desde) { for (let i = desde; i < d.length - 3; i++) if (d[i] === a && d[i + 1] === b && d[i + 2] === c && d[i + 3] === e) return i; return -1; }
  // devuelve { data, partes, descartadas:[nombres] } o null si no hay nada que salvar
  function reparar(d) {
    const ents = []; const descartadas = []; let i = 0;
    while ((i = buscar(d, 0x50, 0x4b, 3, 4, i)) >= 0) {
      if (i + 30 > d.length) break;
      const flag = u16(d, i + 6), meth = u16(d, i + 8), tim = u16(d, i + 10), dat = u16(d, i + 12);
      let crc = u32(d, i + 14), cs = u32(d, i + 18), us = u32(d, i + 22); const nl = u16(d, i + 26), el = u16(d, i + 28);
      const nameB = d.subarray(i + 30, i + 30 + nl); const st = i + 30 + nl + el; let fin;
      let nombre = ''; try { nombre = new TextDecoder().decode(nameB); } catch (e) { nombre = '?'; }
      if (flag & 8) { // tamaños en el descriptor de datos que sigue a la parte
        const dd = buscar(d, 0x50, 0x4b, 7, 8, st);
        if (dd < 0 || dd + 16 > d.length) { descartadas.push(nombre); break; }
        crc = u32(d, dd + 4); cs = u32(d, dd + 8); us = u32(d, dd + 12); fin = dd + 16;
        if (st + cs !== dd) { descartadas.push(nombre); i = fin; continue; }
      } else fin = st + cs;
      if (fin > d.length || !nombre) { descartadas.push(nombre || '?'); break; }
      ents.push({ nameB, flag: flag & ~8, meth, tim, dat, crc, cs, us, st }); i = fin;
    }
    if (!ents.length) return null;
    // armar ZIP nuevo: cabeceras locales + datos tal cual + directorio central
    let tam = 22; for (const e of ents) tam += 30 + e.nameB.length + e.cs + 46 + e.nameB.length;
    const out = new Uint8Array(tam); const dv = new DataView(out.buffer); let p = 0; const offs = [];
    const w16 = v => { dv.setUint16(p, v, true); p += 2; }, w32 = v => { dv.setUint32(p, v >>> 0, true); p += 4; };
    for (const e of ents) {
      offs.push(p); w32(0x04034b50); w16(20); w16(e.flag); w16(e.meth); w16(e.tim); w16(e.dat); w32(e.crc); w32(e.cs); w32(e.us); w16(e.nameB.length); w16(0);
      out.set(e.nameB, p); p += e.nameB.length; out.set(d.subarray(e.st, e.st + e.cs), p); p += e.cs;
    }
    const cd = p;
    ents.forEach((e, k) => { w32(0x02014b50); w16(20); w16(20); w16(e.flag); w16(e.meth); w16(e.tim); w16(e.dat); w32(e.crc); w32(e.cs); w32(e.us); w16(e.nameB.length); w16(0); w16(0); w16(0); w16(0); w32(0); w32(offs[k]);
      out.set(e.nameB, p); p += e.nameB.length; });
    const cdl = p - cd; w32(0x06054b50); w16(0); w16(0); w16(ents.length); w16(ents.length); w32(cdl); w32(cd); w16(0);
    return { data: out.subarray(0, p), partes: ents.length, descartadas };
  }
  // si el archivo es un ZIP sin índice, lo repara; si no, lo devuelve igual
  function revisar(d) {
    if (!esZip(d) || tieneIndice(d)) return { data: d, reparado: false };
    const r = reparar(d); if (!r) return { data: d, reparado: false, roto: true };
    return { data: r.data, reparado: true, descartadas: r.descartadas };
  }
  const api = { revisar, reparar, tieneIndice };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.ZipFix = api;
})(typeof window !== 'undefined' ? window : globalThis);
