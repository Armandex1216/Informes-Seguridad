/* Dibuja un metarchivo EMF (p. ej. una tabla de Excel pegada como imagen en el PPT de salud) en un canvas.
   Cubre los registros que usan Excel/Office al pegar celdas: rellenos (BitBlt), líneas, texto, fuentes, plumas, pinceles y recortes. */
(function (root) {
'use strict';
function rgb(dv, o) { return 'rgb(' + dv.getUint8(o) + ',' + dv.getUint8(o + 1) + ',' + dv.getUint8(o + 2) + ')'; }
const STOCK = {
  0x80000000: { t: 'brush', style: 0, color: '#fff' }, 0x80000001: { t: 'brush', style: 0, color: '#c0c0c0' }, 0x80000002: { t: 'brush', style: 0, color: '#808080' },
  0x80000003: { t: 'brush', style: 0, color: '#404040' }, 0x80000004: { t: 'brush', style: 0, color: '#000' }, 0x80000005: { t: 'brush', style: 1 },
  0x80000006: { t: 'pen', style: 0, w: 0, color: '#fff' }, 0x80000007: { t: 'pen', style: 0, w: 0, color: '#000' }, 0x80000008: { t: 'pen', style: 5 },
  0x8000000A: { t: 'font', h: -12, weight: 400, italic: 0, face: 'Arial' }, 0x8000000D: { t: 'font', h: -12, weight: 400, italic: 0, face: 'Arial' }
};
function esEMF(u8) { return u8 && u8.length > 44 && u8[0] === 1 && u8[1] === 0 && u8[40] === 0x20 && u8[41] === 0x45 && u8[42] === 0x4D && u8[43] === 0x46; }
/* devuelve un canvas con el dibujo (escala = píxeles por unidad de dispositivo) */
function dibujar(u8, escala) {
  const dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
  if (!esEMF(u8)) throw new Error('No es un EMF');
  const bl = dv.getInt32(8, true), bt = dv.getInt32(12, true), br = dv.getInt32(16, true), bb = dv.getInt32(20, true);
  const W = br - bl + 1, H = bb - bt + 1;
  const S = escala || Math.max(1, Math.min(3, 1800 / Math.max(W, 1)));
  const cv = document.createElement('canvas'); cv.width = Math.max(1, Math.round(W * S)); cv.height = Math.max(1, Math.round(H * S));
  const c = cv.getContext('2d'); c.fillStyle = '#fff'; c.fillRect(0, 0, cv.width, cv.height);
  const objs = {};
  let st = { pen: STOCK[0x80000007], brush: STOCK[0x80000000], font: STOCK[0x8000000A], txt: '#000', bk: '#fff', bkMode: 2, align: 0,
    wox: 0, woy: 0, wex: 1, wey: 1, vox: 0, voy: 0, vex: 1, vey: 1, map: 1, clip: null, cx: 0, cy: 0 };
  const pila = [];
  const sx = x => st.map === 1 ? (x - st.wox + st.vox) : ((x - st.wox) * st.vex / st.wex + st.vox);
  const sy = y => st.map === 1 ? (y - st.woy + st.voy) : ((y - st.woy) * st.vey / st.wey + st.voy);
  const scX = () => st.map === 1 ? 1 : Math.abs(st.vex / st.wex), scY = () => st.map === 1 ? 1 : Math.abs(st.vey / st.wey);
  const px = x => (x - bl) * S, py = y => (y - bt) * S;   // dispositivo → canvas
  function conClip(fn) {
    c.save();
    if (st.clip) { const k = st.clip; c.beginPath(); c.rect(px(k[0]), py(k[1]), (k[2] - k[0]) * S, (k[3] - k[1]) * S); c.clip(); }
    fn(); c.restore();
  }
  function rectClip(l, t, r, b) { // en coordenadas de dispositivo
    if (!st.clip) st.clip = [l, t, r, b];
    else st.clip = [Math.max(st.clip[0], l), Math.max(st.clip[1], t), Math.min(st.clip[2], r), Math.min(st.clip[3], b)];
  }
  function linea(x1, y1, x2, y2) {
    const p = st.pen; if (!p || p.style === 5) return;
    conClip(() => {
      c.strokeStyle = p.color; c.lineWidth = Math.max(1, (p.w || 1) * scX() * S);
      const off = c.lineWidth % 2 ? 0.5 : 0;
      c.beginPath(); c.moveTo(Math.round(px(sx(x1))) + off, Math.round(py(sy(y1))) + off); c.lineTo(Math.round(px(sx(x2))) + off, Math.round(py(sy(y2))) + off); c.stroke();
    });
  }
  let i = 0;
  while (i + 8 <= dv.byteLength) {
    const t = dv.getUint32(i, true), n = dv.getUint32(i + 4, true); if (n < 8 || i + n > dv.byteLength) break;
    const g = o => dv.getInt32(i + o, true), gu = o => dv.getUint32(i + o, true);
    switch (t) {
      case 9: st.wex = g(8) || 1; st.wey = g(12) || 1; break;            // SETWINDOWEXTEX
      case 10: st.wox = g(8); st.woy = g(12); break;                       // SETWINDOWORGEX
      case 11: st.vex = g(8) || 1; st.vey = g(12) || 1; break;            // SETVIEWPORTEXTEX
      case 12: st.vox = g(8); st.voy = g(12); break;                       // SETVIEWPORTORGEX
      case 17: st.map = g(8); break;                                       // SETMAPMODE
      case 18: st.bkMode = g(8); break;                                    // SETBKMODE
      case 22: st.align = gu(8); break;                                    // SETTEXTALIGN
      case 24: st.txt = rgb(dv, i + 8); break;                             // SETTEXTCOLOR
      case 25: st.bk = rgb(dv, i + 8); break;                              // SETBKCOLOR
      case 27: st.cx = g(8); st.cy = g(12); break;                         // MOVETOEX
      case 54: linea(st.cx, st.cy, g(8), g(12)); st.cx = g(8); st.cy = g(12); break; // LINETO
      case 30: rectClip(sx(g(8)), sy(g(12)), sx(g(16)), sy(g(20))); break; // INTERSECTCLIPRECT
      case 75: { const cb = gu(8), mode = gu(12);                          // EXTSELECTCLIPRGN
        if (!cb) { st.clip = null; break; }
        const nr = dv.getUint32(i + 16 + 8, true); const o = i + 16 + 32;   // RgnDataHeader (32 bytes) + rects
        if (nr) { let l = 1e9, tt = 1e9, r = -1e9, b = -1e9;
          for (let k = 0; k < nr; k++) { const q = o + k * 16; l = Math.min(l, dv.getInt32(q, true)); tt = Math.min(tt, dv.getInt32(q + 4, true)); r = Math.max(r, dv.getInt32(q + 8, true)); b = Math.max(b, dv.getInt32(q + 12, true)); }
          if (mode === 1 && st.clip) rectClip(l, tt, r, b); else st.clip = [l, tt, r, b]; }
        break; }
      case 33: pila.push(Object.assign({}, st)); break;                    // SAVEDC
      case 34: { let k = g(8); let s = null; while (k++ < 0 && pila.length) s = pila.pop(); if (s) st = s; break; } // RESTOREDC
      case 37: { const h = gu(8); const o = objs[h] || STOCK[h]; if (o) st[o.t] = o; break; } // SELECTOBJECT
      case 40: delete objs[gu(8)]; break;                                  // DELETEOBJECT
      case 38: objs[gu(8)] = { t: 'pen', style: gu(12) & 0xF, w: g(16), color: rgb(dv, i + 24) }; break; // CREATEPEN
      case 95: objs[gu(8)] = { t: 'pen', style: gu(28) & 0xF, w: gu(32), color: rgb(dv, i + 40) }; break; // EXTCREATEPEN
      case 39: objs[gu(8)] = { t: 'brush', style: gu(12), color: rgb(dv, i + 16) }; break; // CREATEBRUSHINDIRECT
      case 82: { let face = ''; for (let k = 0; k < 32; k++) { const ch = dv.getUint16(i + 40 + k * 2, true); if (!ch) break; face += String.fromCharCode(ch); }
        objs[gu(8)] = { t: 'font', h: g(12), weight: g(28), italic: dv.getUint8(i + 32), under: dv.getUint8(i + 33), face: face || 'Arial' }; break; } // EXTCREATEFONTINDIRECTW
      case 76: { // BITBLT
        const x = g(24), y = g(28), w = g(32), h = g(36), rop = gu(40), cbBmi = gu(88);
        if (cbBmi) { pintarDIB(i, x, y, w, h); break; }
        let col = null; if (rop === 0x00FF0062) col = '#fff'; else if (rop === 0x00000042) col = '#000'; else if (st.brush && st.brush.style !== 1) col = st.brush.color;
        if (col) conClip(() => { c.fillStyle = col; const X1 = px(sx(x)), Y1 = py(sy(y)); c.fillRect(Math.round(X1), Math.round(Y1), Math.round(px(sx(x + w)) - X1), Math.round(py(sy(y + h)) - Y1)); });
        break; }
      case 81: { // STRETCHDIBITS
        const x = g(24), y = g(28), offBmi = gu(48), cbBmi = gu(52), offBits = gu(56), cbBits = gu(60), w = g(72), h = g(76);
        if (cbBmi) pintarBits(i + offBmi, i + offBits, x, y, w, h); break; }
      case 43: case 42: { // RECTANGLE / ELLIPSE (solo rectángulo relleno + borde)
        const l = sx(g(8)), tt = sy(g(12)), r = sx(g(16)), b = sy(g(20));
        conClip(() => { if (st.brush && st.brush.style !== 1) { c.fillStyle = st.brush.color; c.fillRect(px(l), py(tt), (r - l) * S, (b - tt) * S); }
          if (st.pen && st.pen.style !== 5) { c.strokeStyle = st.pen.color; c.lineWidth = Math.max(1, S); c.strokeRect(px(l), py(tt), (r - l) * S, (b - tt) * S); } });
        break; }
      case 85: case 86: case 87: case 88: case 89: { // POLYBEZIER16/POLYGON16/POLYLINE16/…TO16: polígono o línea
        const np = gu(24); const pts = []; for (let k = 0; k < np; k++) pts.push([dv.getInt16(i + 28 + k * 4, true), dv.getInt16(i + 30 + k * 4, true)]);
        if (!pts.length) break;
        conClip(() => { c.beginPath(); pts.forEach((p, k) => (k ? c.lineTo : c.moveTo).call(c, px(sx(p[0])), py(sy(p[1]))));
          if (t === 86 && st.brush && st.brush.style !== 1) { c.closePath(); c.fillStyle = st.brush.color; c.fill(); }
          if (st.pen && st.pen.style !== 5) { c.strokeStyle = st.pen.color; c.lineWidth = Math.max(1, (st.pen.w || 1) * S); c.stroke(); } });
        break; }
      case 84: texto(i); break;                                            // EXTTEXTOUTW
      case 14: i = dv.byteLength; continue;                                // EOF
    }
    i += n;
  }
  function texto(i0) {
    const g = o => dv.getInt32(i0 + o, true), gu = o => dv.getUint32(i0 + o, true);
    const rx = g(36), ry = g(40), nch = gu(44), offStr = gu(48), opts = gu(52), offDx = gu(72);
    let s = ''; for (let k = 0; k < nch; k++) s += String.fromCharCode(dv.getUint16(i0 + offStr + k * 2, true));
    const f = st.font || STOCK[0x8000000A];
    const hpx = Math.abs(f.h || 12) * scY() * (f.h > 0 ? 0.8 : 1) * S;
    const fam = /calibri/i.test(f.face) ? 'Calibri, Carlito, Arial, sans-serif' : /times/i.test(f.face) ? '"Times New Roman", serif' : '"' + f.face + '", Arial, sans-serif';
    conClip(() => {
      if ((opts & 2) && gu(56) !== gu(64)) { // ETO_OPAQUE: fondo del rectángulo
        c.fillStyle = st.bk; c.fillRect(px(sx(g(56))), py(sy(g(60))), (sx(g(64)) - sx(g(56))) * S, (sy(g(68)) - sy(g(60))) * S);
      }
      if ((opts & 4) && gu(56) !== gu(64)) { c.beginPath(); c.rect(px(sx(g(56))), py(sy(g(60))), (sx(g(64)) - sx(g(56))) * S, (sy(g(68)) - sy(g(60))) * S); c.clip(); }
      c.font = (f.italic ? 'italic ' : '') + (f.weight >= 600 ? 'bold ' : '') + hpx.toFixed(1) + 'px ' + fam;
      c.fillStyle = st.txt;
      const va = st.align & 24; c.textBaseline = va === 24 ? 'alphabetic' : va === 8 ? 'bottom' : 'top';
      const dx = []; let tot = 0; for (let k = 0; k < nch; k++) { const d = offDx ? dv.getInt32(i0 + offDx + k * 4, true) : null; dx.push(d); tot += d || 0; }
      let x0 = sx(rx); const ha = st.align & 6;
      const totPx = offDx ? tot * scX() : c.measureText(s).width / S;
      if (ha === 6) x0 -= totPx / 2; else if (ha === 2) x0 -= totPx;
      const y0 = py(sy(ry));
      if (offDx) { let x = x0; for (let k = 0; k < nch; k++) { c.fillText(s[k], px(x), y0); x += dx[k] * scX(); } }
      else c.fillText(s, px(x0), y0);
    });
  }
  function pintarDIB(i0, x, y, w, h) { const offBmi = dv.getUint32(i0 + 84, true), offBits = dv.getUint32(i0 + 92, true); pintarBits(i0 + offBmi, i0 + offBits, x, y, w, h); }
  function pintarBits(ob, obits, x, y, w, h) {
    try {
      const bw = dv.getInt32(ob + 4, true), bh0 = dv.getInt32(ob + 8, true), bpp = dv.getUint16(ob + 14, true), comp = dv.getUint32(ob + 16, true), hs = dv.getUint32(ob, true);
      if (comp !== 0 && comp !== 3) return; const bh = Math.abs(bh0); const abajo = bh0 > 0;
      const nPal = bpp <= 8 ? (dv.getUint32(ob + 32, true) || (1 << bpp)) : 0; const pal = [];
      for (let k = 0; k < nPal; k++) pal.push([dv.getUint8(ob + hs + k * 4 + 2), dv.getUint8(ob + hs + k * 4 + 1), dv.getUint8(ob + hs + k * 4)]);
      const stride = Math.floor((bw * bpp + 31) / 32) * 4;
      const tmp = document.createElement('canvas'); tmp.width = bw; tmp.height = bh; const tc = tmp.getContext('2d'); const im = tc.createImageData(bw, bh);
      for (let r = 0; r < bh; r++) { const row = obits + (abajo ? bh - 1 - r : r) * stride;
        for (let q = 0; q < bw; q++) { let R, G, B;
          if (bpp === 24 || bpp === 32) { const o = row + q * (bpp / 8); B = dv.getUint8(o); G = dv.getUint8(o + 1); R = dv.getUint8(o + 2); }
          else if (bpp === 8) [R, G, B] = pal[dv.getUint8(row + q)] || [0, 0, 0];
          else if (bpp === 4) [R, G, B] = pal[(dv.getUint8(row + (q >> 1)) >> (q & 1 ? 0 : 4)) & 15] || [0, 0, 0];
          else if (bpp === 1) [R, G, B] = pal[(dv.getUint8(row + (q >> 3)) >> (7 - (q & 7))) & 1] || [0, 0, 0];
          else return;
          const o = (r * bw + q) * 4; im.data[o] = R; im.data[o + 1] = G; im.data[o + 2] = B; im.data[o + 3] = 255; } }
      tc.putImageData(im, 0, 0);
      conClip(() => c.drawImage(tmp, px(sx(x)), py(sy(y)), w * scX() * S, h * scY() * S));
    } catch (e) { /* mapa de bits no soportado: se omite */ }
  }
  return cv;
}
root.EMF = { esEMF, dibujar };
})(typeof window !== 'undefined' ? window : globalThis);
