/* Historial de ventas para todas las apps: calendario por mes, semana y día, y un Excel de lo vendido (mes o año)
   que ayuda a llenar la declaración con SUNAT. Es el mismo archivo en todas: si se corrige aquí, se copia igual a las demás.
   Uso: Historial.montar(elemento, { negocio, lee, avisa, ... }). Lo que debe devolver «lee» está explicado más abajo. */
(function (g) {
  'use strict';
  /* ---------- Excel (.xlsx) sin librerías ---------- */
  const TE = new TextEncoder();
  const TAB = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
  const crc = b => { let c = 0xFFFFFFFF; for (let i = 0; i < b.length; i++) c = TAB[(c ^ b[i]) & 255] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; };
  const corre = async (b, C) => new Uint8Array(await new Response(new Blob([b]).stream().pipeThrough(new C('deflate-raw'))).arrayBuffer());
  const comprime = async b => { try { return typeof CompressionStream === 'undefined' ? null : await corre(b, CompressionStream); } catch { return null; } };

  async function zip(archivos) {
    const partes = [], centro = []; let pos = 0, tam = 0;
    for (const [nombre, txt] of archivos) {
      const n = TE.encode(nombre), b = TE.encode(txt), z = await comprime(b), d = z && z.length < b.length ? z : b, m = d === b ? 0 : 8, k = crc(b);
      const cab = (firma, largo) => { const v = new DataView(new ArrayBuffer(largo)); v.setUint32(0, firma, true); return v; };
      const comun = (v, o) => { v.setUint16(o, 20, true); v.setUint16(o + 2, 0, true); v.setUint16(o + 4, m, true); v.setUint16(o + 6, 0, true); v.setUint16(o + 8, 0x21, true); v.setUint32(o + 10, k, true); v.setUint32(o + 14, d.length, true); v.setUint32(o + 18, b.length, true); v.setUint16(o + 22, n.length, true); };
      const l = cab(0x04034b50, 30); comun(l, 4); partes.push(new Uint8Array(l.buffer), n, d);
      const c = cab(0x02014b50, 46); c.setUint16(4, 20, true); comun(c, 6); c.setUint32(42, pos, true); centro.push(new Uint8Array(c.buffer), n);
      pos += 30 + n.length + d.length; tam += 46 + n.length;
    }
    const f = new DataView(new ArrayBuffer(22)); f.setUint32(0, 0x06054b50, true); f.setUint16(8, archivos.length, true); f.setUint16(10, archivos.length, true); f.setUint32(12, tam, true); f.setUint32(16, pos, true);
    return new Blob([...partes, ...centro, new Uint8Array(f.buffer)]);
  }
  const xml = s => String(s ?? '').replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g, '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const col = n => { let s = ''; for (n++; n; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + (n - 1) % 26) + s; return s; };
  /* Estilos: el nombre se usa en cada celda como { v: valor, s: 'soles' }. */
  const EST = { normal: 0, cab: 1, fecha: 2, soles: 3, pct: 4, titulo: 5, fuerte: 6, num: 7, solesF: 8, hora: 9, nota: 10, cabD: 11, texto: 12 };
  const ESTILOS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="4"><numFmt numFmtId="164" formatCode="dd/mm/yyyy"/><numFmt numFmtId="165" formatCode="&quot;S/&quot;\\ #,##0.00"/><numFmt numFmtId="166" formatCode="#,##0.##"/><numFmt numFmtId="167" formatCode="hh:mm"/></numFmts><fonts count="5"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font><font><b/><sz val="18"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font><font><sz val="11"/><color rgb="FF5B6670"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF1F5FC4"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="13">${[[0, 0, 0], [0, 1, 2, 'horizontal="left" indent="1" vertical="center" wrapText="1"'], [164, 0, 0], [165, 0, 0], [9, 0, 0], [0, 2, 0], [0, 3, 0], [166, 0, 0], [165, 3, 0], [167, 0, 0], [0, 4, 0], [0, 1, 2, 'horizontal="right" vertical="center" wrapText="1"'], [0, 0, 0, 'horizontal="left" indent="1"']].map(([n, f, l, a]) => `<xf numFmtId="${n}" fontId="${f}" fillId="${l}" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1"${a ? ` applyAlignment="1"><alignment ${a}/></xf>` : '/>'}`).join('')}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;
  const serie = f => (Date.parse(f + 'T00:00:00Z') - Date.UTC(1899, 11, 30)) / 864e5;
  const fecha = f => /^\d{4}-\d{2}-\d{2}$/.test(f || '') ? { v: serie(f), s: 'fecha' } : '';
  const hora = h => { const d = new Date(h); return { v: (d.getHours() * 60 + d.getMinutes()) / 1440, s: 'hora' }; };

  /* hojas: [{ n: nombre, an: [anchos], f: [[celdas]], cab: fila de encabezado (desde 1) }]. */
  async function libro(hojas) {
    const idx = new Map(), txt = []; let usos = 0;
    const cadena = s => { usos++; let i = idx.get(s); if (i === undefined) { i = txt.length; idx.set(s, i); txt.push(s); } return i; };
    const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"', CAB = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
    const paginas = hojas.map((h, k) => {
      const nc = Math.max(1, h.an.length), esNum = j => h.f.slice(h.cab || 0).some(r => typeof (r[j] && typeof r[j] === 'object' ? r[j].v : r[j]) === 'number');
      const der = h.cab ? h.an.map((_, j) => esNum(j)) : [];
      const filas = h.f.map((r, i) => `<row r="${i + 1}">${r.map((c, j) => {
        const o = c && typeof c === 'object' ? c : { v: c }, e = EST[o.s === 'fuerte' && typeof o.v === 'string' ? 'fuerte' : o.s || (h.cab === i + 1 ? (der[j] ? 'cabD' : 'cab') : h.cab && i + 1 > h.cab && typeof o.v === 'string' ? 'texto' : 'normal')], ref = col(j) + (i + 1);
        if (o.v === '' || o.v === null || o.v === undefined) return h.cab === i + 1 ? `<c r="${ref}" s="${e}"/>` : '';
        return typeof o.v === 'number' ? (Number.isFinite(o.v) ? `<c r="${ref}" s="${e}"><v>${Math.round(o.v * 1e8) / 1e8}</v></c>` : '') : `<c r="${ref}" s="${e}" t="s"><v>${cadena(String(o.v))}</v></c>`;
      }).join('')}</row>`).join('');
      return `${CAB}<worksheet ${NS}><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><sheetViews><sheetView workbookViewId="0"${k ? '' : ' tabSelected="1"'}>${h.cab ? `<pane ySplit="${h.cab}" topLeftCell="A${h.cab + 1}" activePane="bottomLeft" state="frozen"/>` : ''}</sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/><cols>${h.an.map((a, i) => `<col min="${i + 1}" max="${i + 1}" width="${a}" customWidth="1"/>`).join('')}</cols><sheetData>${filas}</sheetData>${h.cab && !h.sinFiltro && h.f.length > h.cab ? `<autoFilter ref="A${h.cab}:${col(nc - 1)}${h.f.length}"/>` : ''}<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/></worksheet>`;
    });
    const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships', P = 'http://schemas.openxmlformats.org/package/2006';
    return zip([
      ['[Content_Types].xml', `${CAB}<Types xmlns="${P}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>${hojas.map((h, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')}<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>`],
      ['_rels/.rels', `${CAB}<Relationships xmlns="${P}/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
      ['xl/workbook.xml', `${CAB}<workbook ${NS} xmlns:r="${R}"><bookViews><workbookView activeTab="0"/></bookViews><sheets>${hojas.map((h, i) => `<sheet name="${xml(h.n)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}</sheets></workbook>`],
      ['xl/_rels/workbook.xml.rels', `${CAB}<Relationships xmlns="${P}/relationships">${hojas.map((h, i) => `<Relationship Id="rId${i + 1}" Type="${R}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('')}<Relationship Id="rId${hojas.length + 1}" Type="${R}/styles" Target="styles.xml"/><Relationship Id="rId${hojas.length + 2}" Type="${R}/sharedStrings" Target="sharedStrings.xml"/></Relationships>`],
      ['xl/styles.xml', ESTILOS],
      ['xl/sharedStrings.xml', `${CAB}<sst ${NS} count="${usos}" uniqueCount="${txt.length}">${txt.map(s => `<si><t xml:space="preserve">${xml(s)}</t></si>`).join('')}</sst>`],
      ...paginas.map((x, i) => [`xl/worksheets/sheet${i + 1}.xml`, x])
    ]);
  }

  /* ---------- fechas y montos ---------- */
  const MES = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'setiembre', 'octubre', 'noviembre', 'diciembre'], DIA = ['domingo', 'lunes', 'martes', 'miércoles', 'jueves', 'viernes', 'sábado'];
  const dos = n => String(n).padStart(2, '0'), iso = d => `${d.getFullYear()}-${dos(d.getMonth() + 1)}-${dos(d.getDate())}`, de = f => { const [a, m, d] = f.split('-').map(Number); return new Date(a, m - 1, d); };
  const mas = (f, n) => { const d = de(f); d.setDate(d.getDate() + n); return iso(d); }, lunes = f => mas(f, -((de(f).getDay() + 6) % 7)), cent = n => Math.round((+n || 0) * 100) / 100;
  const Mayus = s => s[0].toUpperCase() + s.slice(1), mesTxt = m => `${Mayus(MES[+m.slice(5, 7) - 1])} ${m.slice(0, 4)}`, corta = f => `${+f.slice(8)} ${MES[+f.slice(5, 7) - 1].slice(0, 3)}`, larga = f => `${DIA[de(f).getDay()]} ${+f.slice(8)} de ${MES[+f.slice(5, 7) - 1]}`;
  const sol = n => 'S/\u00a0' + cent(n).toLocaleString('es-PE', { minimumFractionDigits: cent(n) % 1 ? 2 : 0, maximumFractionDigits: 2 }), chico = n => n >= 9999.5 ? (n / 1000).toFixed(1) + 'k' : Math.round(n).toLocaleString('es-PE');
  const esc = s => String(s ?? '').replace(/[&<>"']/g, c => `&#${c.charCodeAt(0)};`), pl = (n, u) => `${n} ${n === 1 ? u[0] : u[1]}`, can = n => (+n || 0).toLocaleString('es-PE', { maximumFractionDigits: 2 });
  const reloj = h => typeof h === 'number' ? `${dos(new Date(h).getHours())}:${dos(new Date(h).getMinutes())}` : h || '';

  /* ---------- cuentas ----------
     op.lee(desde, hasta) devuelve { '2026-12-24': { v: ventas, o: lo que se pidió o compró, g: ganancia si se conoce } }.
     Cada venta: { h: hora, q: cliente o mesa, i: [{ d: detalle, n: cantidad, u: precio }], t: total, p: forma de pago }.
     Si una línea junta varias ventas: c = cuántas son, m5 = cuánto suman las de S/ 5 o menos. */
  const cuantas = L => (L || []).reduce((s, x) => s + (x.c ?? 1), 0);
  const resume = (D, desde, hasta) => {
    const r = { t: 0, n: 0, g: 0, hayG: false, o: 0, no: 0, dias: 0, top: new Map() };
    for (const f in D) { if (f < desde || f > hasta) continue; const x = D[f], v = x.v || [], o = x.o || [];
      if (v.length) r.dias++; r.n += cuantas(v); for (const s of v) { r.t += +s.t || 0; for (const i of s.i || []) { const k = i.d || 'Sin detalle', a = r.top.get(k) || { n: 0, t: 0 }; a.n += +i.n || 0; a.t += (+i.n || 0) * (+i.u || 0); r.top.set(k, a); } }
      for (const s of o) { r.o += +s.m || 0; r.no++; } if (x.g != null) { r.g += x.g; r.hayG = true; } }
    r.t = cent(r.t); r.g = cent(r.g); r.o = cent(r.o); return r;
  };

  /* ---------- Excel de lo vendido: por mes o por año ---------- */
  function hojas(D, desde, hasta, op, titulo) {
    const $s = v => ({ v: cent(v), s: 'soles' }), F = Object.keys(D).filter(f => f >= desde && f <= hasta && D[f].v?.length).sort(), anual = desde.slice(0, 7) !== hasta.slice(0, 7), U = Mayus(op.unidad[1]);
    const hoy = iso(new Date()), nota = [{ v: `Descargado el ${hoy.slice(8)}/${hoy.slice(5, 7)}/${hoy.slice(0, 4)}. Es una ayuda para llenar tu declaración: no reemplaza tus boletas, facturas ni registros en SUNAT.`, s: 'nota' }];
    const suma = f => D[f].v.reduce((s, x) => s + (+x.t || 0), 0), min = f => D[f].v.reduce((s, x) => s + (x.m5 ?? (x.t > 0 && x.t <= 5 ? +x.t : 0)), 0), conMin = !op.sinMinimas && F.some(f => min(f) > 0);
    const cab = t => [[{ v: op.negocio || 'Mi negocio', s: 'titulo' }], [{ v: `${t}, ${titulo}`, s: 'nota' }], nota, []], fu = v => ({ v, s: 'fuerte' }), fs = v => ({ v: cent(v), s: 'solesF' });
    const dias = [...cab(`${op.vendido} por día`), ['Fecha', 'Día', U, `Total ${op.vendido.toLowerCase()}`, ...(conMin ? ['De S/ 5 o menos'] : [])], ...F.map(f => [fecha(f), Mayus(DIA[de(f).getDay()]), cuantas(D[f].v), $s(suma(f)), ...(conMin ? [$s(min(f))] : [])]), [fu('Total'), '', F.reduce((s, f) => s + cuantas(D[f].v), 0), fs(F.reduce((s, f) => s + suma(f), 0)), ...(conMin ? [fs(F.reduce((s, f) => s + min(f), 0))] : [])]];
    if (conMin) dias.splice(3, 0, [{ v: 'De S/ 5 o menos: si no diste boleta por esas ventas, SUNAT pide una sola boleta al final del día por el total.', s: 'nota' }]);
    const H = [{ n: 'Por día', an: [14, 13, 10, 18, 18], f: dias, cab: conMin ? 6 : 5, sinFiltro: true }];
    if (anual) {
      const M = [...new Set(F.map(f => f.slice(0, 7)))].map(m => { const L = F.filter(f => f.startsWith(m)); return [Mayus(MES[+m.slice(5) - 1]), L.length, L.reduce((s, f) => s + cuantas(D[f].v), 0), L.reduce((s, f) => s + suma(f), 0)]; });
      H.unshift({ n: 'Por mes', an: [16, 16, 10, 18], f: [...cab(`${op.vendido} por mes`), ['Mes', 'Días con ventas', U, `Total ${op.vendido.toLowerCase()}`], ...M.map(m => [m[0], m[1], m[2], $s(m[3])]), [fu('Total'), M.reduce((s, m) => s + m[1], 0), M.reduce((s, m) => s + m[2], 0), fs(M.reduce((s, m) => s + m[3], 0))]], cab: 5, sinFiltro: true });
    }
    const det = []; for (const f of F) for (const s0 of D[f].v) { const s = op.enExcel ? op.enExcel(s0) : s0, I = s.i?.length ? s.i : [{ d: '', n: 1, u: s.t }], ti = I.reduce((a, i) => a + (+i.n || 0) * (+i.u || 0), 0); for (const i of I) det.push([fecha(f), reloj(s.h), s.q || '', i.d || '', +i.n || 0, $s(i.u), $s((+i.n || 0) * (+i.u || 0)), s.p || '']); if (Math.abs(ti - s.t) > .009) det.push([fecha(f), reloj(s.h), s.q || '', s.t < ti ? 'Descuento o redondeo' : 'Adicional', 1, $s(s.t - ti), $s(s.t - ti), s.p || '']); }
    H.push({ n: 'Detalle', an: [12, 8, 24, 38, 10, 12, 13, 14], f: [['Fecha', 'Hora', op.quien || 'Cliente', 'Detalle', 'Cantidad', 'Precio', 'Importe', 'Pago'], ...det], cab: 1 });
    return H;
  }
  let DL = null; try { g.claude?.use?.('downloads').then(x => { DL = x; }).catch(() => {}); } catch { /* fuera de Claude */ }
  async function guardar(f, avisa) {
    if (DL) { try { await DL.save({ filename: f.name, data: f }); return true; } catch { avisa('No se guardó el archivo.'); return false; } }
    if (g.claude) { avisa('Desde aquí no se puede descargar. Ábrela en el navegador.'); return false; }
    const a = document.createElement('a'); a.href = URL.createObjectURL(f); a.download = f.name; document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 20000); return true;
  }
  const limpio = s => String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[^\w]+/g, '_').replace(/^_|_$/g, '') || 'mi_negocio';
  async function descargar(op, desde, hasta) {
    const anual = desde.slice(0, 7) !== hasta.slice(0, 7), titulo = anual ? `año ${desde.slice(0, 4)}` : mesTxt(desde).toLowerCase(), D = await op.lee(desde, hasta), n = resume(D, desde, hasta).n;
    if (!n) { op.avisa(`No hay ${op.unidad[1]} en ${anual ? 'el ' : ''}${titulo}.`); return false; }
    const b = await libro(hojas(D, desde, hasta, op, titulo)), f = new File([b], `${op.vendido}_${limpio(op.negocio)}_${anual ? desde.slice(0, 4) : desde.slice(0, 7)}.xlsx`, { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    if (await (op.guardar || guardar)(f, op.avisa)) { op.avisa('Archivo guardado en Descargas'); return true; } return false;
  }

  /* ---------- pantalla ---------- */
  const CSS = `.hi{--hi-a:#1f6f5c;--hi-s:#fff;--hi-l:color-mix(in srgb,currentColor 18%,transparent);--hi-f:color-mix(in srgb,currentColor 6%,transparent);--hi-r:12px;display:grid;gap:14px;font-variant-numeric:tabular-nums}.hi *{box-sizing:border-box;min-width:0}
.hi button{font:inherit;color:inherit;cursor:pointer;touch-action:manipulation}.hi :focus-visible{outline:3px solid var(--hi-a);outline-offset:2px}.hi small,.hi b,.hi span{color:inherit}.hi p,.hi h3,.hi h4,.hi h5,.hi ul{margin:0;padding:0}.hi ul{list-style:none}
.hi-m{display:flex;align-items:center;gap:6px}.hi-m h3{flex:1;font-size:20px;line-height:1.2}.hi-b{min-width:44px;min-height:44px;padding:0 12px;border:1px solid var(--hi-l);border-radius:var(--hi-r);background:none;font-weight:700}.hi-b:disabled{opacity:.35;cursor:default}.hi-b svg{width:20px;height:20px;display:block;margin:auto}
.hi-t{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:6px}.hi-t button{min-height:64px;padding:8px 10px;border:1px solid var(--hi-l);border-radius:var(--hi-r);background:none;text-align:left;line-height:1.2}.hi-t span{display:block;font-size:13px}.hi-t b{display:block;font-size:clamp(16px,4.9vw,22px);margin-top:3px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}.hi-t [aria-pressed=true]{background:var(--hi-a);border-color:var(--hi-a);color:var(--hi-s)}
.hi-c{display:grid;grid-template-columns:repeat(7,minmax(0,1fr));gap:3px}.hi-c>span{text-align:center;font-size:13px;font-weight:700;padding:2px 0}.hi-c button{position:relative;min-height:52px;padding:4px 1px;border:2px solid transparent;border-radius:calc(var(--hi-r)*.7);background:color-mix(in srgb,var(--hi-a) calc(var(--v)*1%),var(--hi-f));text-align:center;line-height:1.15}.hi-c b{display:block;font-size:15px;font-weight:600}.hi-c small{display:block;font-size:12px;font-weight:700;letter-spacing:-.02em;white-space:nowrap;min-height:14px}
.hi-c .nada b{opacity:.62}.hi-c .hoy{border-color:var(--hi-l);border-style:dashed}.hi-c .sem{border-color:color-mix(in srgb,var(--hi-a) 45%,transparent)}.hi-c [aria-pressed=true]{background:var(--hi-a);border-color:var(--hi-a);color:var(--hi-s)}.hi-c [aria-pressed=true] b{opacity:1}.hi-c .o::after{content:'';position:absolute;top:6px;right:6px;width:7px;height:7px;border-radius:50%;background:var(--hi-o,currentColor)}
.hi-n{font-size:14px;line-height:1.45}.hi-n i{display:inline-block;width:8px;height:8px;border-radius:50%;background:var(--hi-o,currentColor);margin-right:5px}
.hi-d{border:1px solid var(--hi-l);border-radius:var(--hi-r);padding:14px}.hi-d h4{font-size:17px}.hi-g{display:flex;flex-wrap:wrap;gap:8px 22px;margin:10px 0 4px}.hi-g div{font-size:14px}.hi-g b{display:block;font-size:22px;line-height:1.15}.hi-d h5{margin:16px 0 2px;font-size:15px}
.hi-f{display:grid;grid-template-columns:minmax(0,1fr) auto;gap:2px 12px;width:100%;padding:10px 0;border:0;border-top:1px solid var(--hi-l);background:none;text-align:left;font-size:15px;line-height:1.35}.hi-f small{display:block;font-size:14px;opacity:.8;overflow-wrap:anywhere}.hi-f>b{white-space:nowrap}button.hi-f{min-height:48px;align-items:center}.hi-f u{grid-column:1/-1;height:5px;border-radius:3px;background:var(--hi-a);text-decoration:none}
.hi-x{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:8px;margin-top:10px}.hi-x button{min-height:50px;padding:6px 10px;border:1px solid var(--hi-a);border-radius:var(--hi-r);background:none;font-weight:700}.hi-x button:first-child{background:var(--hi-a);color:var(--hi-s)}.hi-x button:disabled{opacity:.5}
@media(min-width:760px){.hi.ancho{grid-template-columns:minmax(0,1fr) minmax(0,1fr);align-items:start}.hi.ancho .hi-m,.hi.ancho .hi-t{grid-column:1/-1}.hi.ancho .hi-izq{grid-row:span 2}}`;
  const FLE = d => `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="${d < 0 ? 'M15 5l-7 7 7 7' : 'M9 5l7 7-7 7'}"/></svg>`;
  const GUARDA = {}; // qué se estaba mirando, para que al volver a dibujar la app siga en el mismo día

  async function montar(el, opc) {
    const op = { vendido: 'Vendido', unidad: ['venta', 'ventas'], pedido: 'Compras', avisa: t => alert(t), id: 'h', ...opc }, hoy = op.hoy || iso(new Date()), st = GUARDA[op.id] ||= { dia: hoy, nivel: 'dia', todo: false }, vez = el._hi = (el._hi || 0) + 1;
    if (!document.getElementById('hi-css')) { const s = document.createElement('style'); s.id = 'hi-css'; s.textContent = CSS; document.head.append(s); }
    const mes = st.dia.slice(0, 7), a = mes + '-01', z = iso(new Date(+mes.slice(0, 4), +mes.slice(5), 0)), l = lunes(st.dia), dm = mas(l, 6), g0 = lunes(a), g1 = mas(lunes(z), 6), D = await op.lee(g0, g1); if (el._hi !== vez) return;
    const M = resume(D, a, z), S = resume(D, l, dm), X = resume(D, st.dia, st.dia), max = Math.max(1, ...Object.keys(D).filter(f => f >= a && f <= z).map(f => resume(D, f, f).t)), esteMes = mes === hoy.slice(0, 7), estaSem = l === lunes(hoy);
    const cel = []; for (let f = a; f <= z; f = mas(f, 1)) { const r = resume(D, f, f), on = st.nivel === 'dia' && f === st.dia; cel.push(`<button type="button" data-f="${f}" class="${[!r.n && 'nada', f === hoy && 'hoy', st.nivel === 'semana' && f >= l && f <= dm && 'sem', r.no && 'o'].filter(Boolean).join(' ')}" style="--v:${r.t > 0 ? Math.round(10 + 26 * r.t / max) : 0}" aria-pressed="${on}" aria-label="${larga(f)}: ${r.n ? `${op.vendido.toLowerCase()} ${sol(r.t)}, ${pl(r.n, op.unidad)}` : `sin ${op.unidad[1]}`}${r.no ? `, ${op.pedido.toLowerCase()}` : ''}"${f === a ? ` ` : ''}><b>${+f.slice(8)}</b><small>${r.t > 0 ? chico(r.t) : ''}</small></button>`); }
    const cif = (r, ex = '') => `<div class="hi-g"><div><b>${sol(r.t)}</b>${op.vendido} en ${pl(r.n, op.unidad)}</div>${r.hayG ? `<div><b>${sol(r.g)}</b>Ganancia</div>` : ''}${r.no ? `<div><b>${r.o ? sol(r.o) : r.no}</b>${op.pedido}</div>` : ''}${ex}</div>`;
    let det = '';
    if (st.nivel === 'dia') {
      const x = D[st.dia] || {}, V = (x.v || []).slice().sort((p, q) => reloj(q.h).localeCompare(reloj(p.h))), ver = st.todo ? V : V.slice(0, 12);
      det = `<div class="hi-m"><h4 style="flex:1">${Mayus(larga(st.dia))}</h4><button type="button" class="hi-b" data-d="-1" aria-label="Día anterior">${FLE(-1)}</button><button type="button" class="hi-b" data-d="1" aria-label="Día siguiente">${FLE(1)}</button></div>${V.length || x.o?.length ? cif(X) : `<p class="hi-n" style="padding-top:8px">No hay ${op.unidad[1]} este día.</p>`}
      ${V.length ? `<ul>${ver.map(s => `<li class="hi-f"><span>${esc([reloj(s.h), s.q].filter(Boolean).join(', ') || (s.c > 1 ? pl(s.c, op.unidad) : Mayus(op.unidad[0])))}<small>${esc((s.i || []).map(i => (+i.n !== 1 ? can(i.n) + ' ' : '') + i.d).join(', '))}${s.p ? esc(`${s.i?.length ? '. ' : ''}${s.p}`) : ''}</small></span><b>${sol(s.t)}</b></li>`).join('')}</ul>${V.length > ver.length ? `<button type="button" class="hi-b" data-todo style="width:100%">Ver las ${V.length}</button>` : ''}` : ''}
      ${x.o?.length ? `<h5>${op.pedido}</h5><ul>${x.o.map(o => `<li class="hi-f"><span>${esc(o.d)}</span><b>${o.m ? sol(o.m) : ''}</b></li>`).join('')}</ul>` : ''}`;
    } else if (st.nivel === 'semana') {
      const L = Array.from({ length: 7 }, (_, i) => mas(l, i)), mx = Math.max(1, ...L.map(f => resume(D, f, f).t));
      det = `<h4>Semana del ${corta(l)} al ${corta(dm)}</h4>${cif(S)}<div>${L.map(f => { const r = resume(D, f, f); return `<button type="button" class="hi-f" data-f="${f}"><span>${Mayus(DIA[de(f).getDay()])} ${+f.slice(8)}<small>${r.n ? pl(r.n, op.unidad) : f > hoy ? '' : `Sin ${op.unidad[1]}`}</small></span><b>${r.t ? sol(r.t) : ''}</b>${r.t > 0 ? `<u style="width:${Math.max(2, 100 * r.t / mx)}%"></u>` : ''}</button>`; }).join('')}</div>`;
    } else {
      const W = []; for (let f = g0; f <= z; f = mas(f, 7)) { const i = f < a ? a : f, e = mas(f, 6) > z ? z : mas(f, 6); W.push([i, e, resume(D, i, e)]); } const mx = Math.max(1, ...W.map(w => w[2].t)), T = [...M.top].sort((p, q) => q[1].t - p[1].t || q[1].n - p[1].n).slice(0, 5);
      det = `<h4>${mesTxt(mes)}</h4>${cif(M, M.dias ? `<div><b>${sol(M.t / M.dias)}</b>Por día abierto</div>` : '')}<h5>Por semana</h5><div>${W.map(([i, e, r]) => `<button type="button" class="hi-f" data-s="${i}"><span>${+i.slice(8) === +e.slice(8) ? corta(i) : `Del ${+i.slice(8)} al ${corta(e)}`}<small>${r.n ? pl(r.n, op.unidad) : ''}</small></span><b>${r.t ? sol(r.t) : ''}</b>${r.t > 0 ? `<u style="width:${Math.max(2, 100 * r.t / mx)}%"></u>` : ''}</button>`).join('')}</div>${T.length ? `<h5>Lo que más dejó</h5><ul>${T.map(([n, x]) => `<li class="hi-f"><span>${esc(n)}<small>${can(x.n)}</small></span><b>${sol(x.t)}</b></li>`).join('')}</ul>` : ''}`;
    }
    const conO = Object.keys(D).some(f => f >= a && f <= z && D[f].o?.length), hueco = (de(a).getDay() + 6) % 7;
    el.classList.add('hi'); el.classList.toggle('ancho', el.clientWidth >= 740); for (const k in op.tema || {}) el.style.setProperty('--hi-' + k, op.tema[k]);
    el.innerHTML = `<div class="hi-m"><h3>${mesTxt(mes)}</h3>${st.dia === hoy ? '' : '<button type="button" class="hi-b" data-hoy>Hoy</button>'}<button type="button" class="hi-b" data-m="-1" aria-label="Mes anterior">${FLE(-1)}</button><button type="button" class="hi-b" data-m="1" aria-label="Mes siguiente"${esteMes && !op.futuro ? ' disabled' : ''}>${FLE(1)}</button></div>
    <div class="hi-t" role="group" aria-label="Qué quieres ver">${[['mes', esteMes ? 'Este mes' : Mayus(MES[+mes.slice(5) - 1]), M], ['semana', estaSem ? 'Esta semana' : `${l.slice(0, 7) === dm.slice(0, 7) ? +l.slice(8) : corta(l)} al ${corta(dm)}`, S], ['dia', st.dia === hoy ? 'Hoy' : corta(st.dia), X]].map(([k, n, r]) => `<button type="button" data-n="${k}" aria-pressed="${st.nivel === k}"><span>${n}</span><b>${sol(r.t >= 100 ? Math.round(r.t) : r.t)}</b></button>`).join('')}</div>
    <div class="hi-izq"><div class="hi-c">${['L', 'M', 'M', 'J', 'V', 'S', 'D'].map(d => `<span aria-hidden="true">${d}</span>`).join('')}${hueco ? `<i style="grid-column:span ${hueco}"></i>` : ''}${cel.join('')}</div>${conO ? `<p class="hi-n" style="margin-top:8px"><i></i>Hubo ${op.pedido.toLowerCase()}</p>` : ''}</div>
    <div class="hi-d" aria-live="polite">${det}</div>
    <div class="hi-d"><h4>Descargar lo ${op.vendido.toLowerCase()}</h4><p class="hi-n" style="margin-top:4px">Un Excel con el total de cada día y el detalle. ${op.ayuda || 'Te ayuda a llenar tu declaración con SUNAT; no reemplaza tus boletas ni facturas.'}${op.notaExcel ? ' ' + op.notaExcel : ''}</p><div class="hi-x"><button type="button" data-x="mes">${mesTxt(mes)}</button><button type="button" data-x="ano">Todo ${mes.slice(0, 4)}</button></div></div>`;
    el.onclick = async e => {
      const b = e.target.closest('button'); if (!b || !el.contains(b)) return; const d = b.dataset; e.stopPropagation();
      if (d.x) { const T = b.textContent; b.disabled = true; b.textContent = 'Preparando…'; try { d.x === 'mes' ? await descargar(op, a, z) : await descargar(op, mes.slice(0, 4) + '-01-01', mes.slice(0, 4) + '-12-31'); } catch { op.avisa('No se pudo armar el archivo. Prueba otra vez.'); } b.disabled = false; b.textContent = T; return; }
      const foco = d.f ? `[data-f="${d.f}"]` : d.n ? `[data-n="${d.n}"]` : d.m ? `[data-m="${d.m}"]` : d.d ? `[data-d="${d.d}"]` : ''; st.todo = 'todo' in d;
      if (d.f) { st.dia = d.f; st.nivel = 'dia'; } else if (d.s) { st.dia = d.s; st.nivel = 'semana'; } else if (d.n) st.nivel = d.n; else if (d.d) st.dia = mas(st.dia, +d.d); else if ('hoy' in d) st.dia = hoy;
      else if (d.m) { const n = new Date(+mes.slice(0, 4), +mes.slice(5) - 1 + +d.m, 1), k = iso(n).slice(0, 7); st.dia = k === hoy.slice(0, 7) ? hoy : k + '-01'; st.nivel = 'mes'; }
      const y = b.closest('.hi-d') && (d.f || d.s) ? el.querySelector('.hi-d') : null; await montar(el, opc); if (st.dia.slice(0, 7) !== mes) op.alMes?.(st.dia.slice(0, 7)); if (foco) el.querySelector(foco)?.focus({ preventScroll: true }); if (y) el.querySelector('.hi-d').scrollIntoView({ block: 'nearest' });
    };
  }
  /* Mes que se está mirando en un calendario, por su id */
  const mesVisto = id => (GUARDA[id]?.dia || iso(new Date())).slice(0, 7);
  g.Historial = { montar, descargar, guardar, resume, iso, mas, mesVisto };
})(typeof window === 'undefined' ? globalThis : window);
