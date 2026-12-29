"use strict";
/*
 * Mis Inversiones Jose — pagina web (solo la carcasa).
 * Esta pagina NO trae ningun dato de Jose: entra con su cuenta de
 * Google y elige su archivo Excel de Drive una vez (Picker, alcance
 * drive.readonly para bajar + drive.file para guardar el elegido). Guardar = bajar ese mismo archivo, fusionar
 * cambio por cambio y subirlo; nunca se sobrescribe sin leer y el
 * valor que pierde un conflicto queda guardado. La app jala esos
 * cambios al sincronizar su matriz.
 */
const HOJA_META = "SINCRONIZACION";

// ---------- zip minimo (leer deflate, escribir stored) ----------
const CRC_TABLA = (() => {
  const t = new Int32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    t[n] = c;
  }
  return t;
})();
function crc32(bytes) {
  let c = -1;
  for (let i = 0; i < bytes.length; i++)
    c = (c >>> 8) ^ CRC_TABLA[(c ^ bytes[i]) & 0xff];
  return (c ^ -1) >>> 0;
}
async function inflar(bytes) {
  if (typeof require !== "undefined") {
    let zlib = null;
    try { zlib = require("zlib"); } catch (e) { /* navegador */ }
    if (zlib) return new Uint8Array(zlib.inflateRawSync(Buffer.from(bytes)));
  }
  const ds = new DecompressionStream("deflate-raw");
  const buf = await new Response(new Blob([bytes]).stream().pipeThrough(ds)).arrayBuffer();
  return new Uint8Array(buf);
}
async function descomprimirZip(datos) {
  const dv = new DataView(datos.buffer, datos.byteOffset, datos.byteLength);
  const partes = new Map();
  // Leer por el directorio central: los xlsx que escribe la app (Java)
  // usan descriptor de datos y la cabecera local trae tamanos en cero;
  // ahi estan los tamanos reales y el desplazamiento de cada parte.
  let eocd = -1;
  for (let i = datos.length - 22; i >= Math.max(0, datos.length - 66000); i--) {
    if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd >= 0) {
    const total = dv.getUint16(eocd + 10, true);
    let i = dv.getUint32(eocd + 16, true);
    for (let n = 0; n < total && i + 46 <= datos.length
        && dv.getUint32(i, true) === 0x02014b50; n++) {
      const metodo = dv.getUint16(i + 10, true);
      let tamComp = dv.getUint32(i + 20, true);
      let tamReal = dv.getUint32(i + 24, true);
      const nNombre = dv.getUint16(i + 28, true);
      const nExtra = dv.getUint16(i + 30, true);
      const nComentario = dv.getUint16(i + 32, true);
      let local = dv.getUint32(i + 42, true);
      const nombre = new TextDecoder().decode(datos.subarray(i + 46, i + 46 + nNombre));
      // ZIP64: tamanos/desplazamiento reales en el campo extra 0x0001.
      let extra = i + 46 + nNombre;
      const finExtra = extra + nExtra;
      while (extra + 4 <= finExtra) {
        const id = dv.getUint16(extra, true), tam = dv.getUint16(extra + 2, true);
        if (id === 0x0001) {
          let p = extra + 4;
          if (tamReal === 0xffffffff) { tamReal = Number(dv.getBigUint64(p, true)); p += 8; }
          if (tamComp === 0xffffffff) { tamComp = Number(dv.getBigUint64(p, true)); p += 8; }
          if (local === 0xffffffff) local = Number(dv.getBigUint64(p, true));
        }
        extra += 4 + tam;
      }
      if (local + 30 <= datos.length && dv.getUint32(local, true) === 0x04034b50) {
        const ini = local + 30 + dv.getUint16(local + 26, true)
          + dv.getUint16(local + 28, true);
        const comp = datos.subarray(ini, ini + tamComp);
        if (comp.length === tamComp)
          partes.set(nombre, metodo === 8 ? await inflar(comp) : new Uint8Array(comp));
      }
      i += 46 + nNombre + nExtra + nComentario;
    }
  }
  if (!partes.size) {  // respaldo: cabeceras locales con tamanos
    let i = 0;
    while (i + 30 <= datos.length && dv.getUint32(i, true) === 0x04034b50) {
      const metodo = dv.getUint16(i + 8, true);
      const tamComp = dv.getUint32(i + 18, true);
      const nNombre = dv.getUint16(i + 26, true);
      const nExtra = dv.getUint16(i + 28, true);
      const nombre = new TextDecoder().decode(datos.subarray(i + 30, i + 30 + nNombre));
      const ini = i + 30 + nNombre + nExtra;
      const comp = datos.subarray(ini, ini + tamComp);
      partes.set(nombre, metodo === 8 ? await inflar(comp) : new Uint8Array(comp));
      i = ini + tamComp;
    }
  }
  if (!partes.size || !partes.has("xl/workbook.xml"))
    throw new Error("El archivo bajado no es un Excel valido.");
  return partes;
}
function comprimirZip(partes) {
  const enc = new TextEncoder();
  const trozos = [], central = [];
  let offset = 0;
  for (const [nombre, datos] of partes) {
    const nb = enc.encode(nombre), crc = crc32(datos);
    const cab = new DataView(new ArrayBuffer(30));
    cab.setUint32(0, 0x04034b50, true); cab.setUint16(4, 20, true);
    cab.setUint32(14, crc, true);
    cab.setUint32(18, datos.length, true); cab.setUint32(22, datos.length, true);
    cab.setUint16(26, nb.length, true);
    trozos.push(new Uint8Array(cab.buffer), nb, datos);
    const cen = new DataView(new ArrayBuffer(46));
    cen.setUint32(0, 0x02014b50, true); cen.setUint16(4, 20, true);
    cen.setUint16(6, 20, true); cen.setUint32(16, crc, true);
    cen.setUint32(20, datos.length, true); cen.setUint32(24, datos.length, true);
    cen.setUint16(28, nb.length, true); cen.setUint32(42, offset, true);
    central.push(new Uint8Array(cen.buffer), nb);
    offset += 30 + nb.length + datos.length;
  }
  let tamCentral = 0; central.forEach(t => tamCentral += t.length);
  const fin = new DataView(new ArrayBuffer(22));
  fin.setUint32(0, 0x06054b50, true);
  fin.setUint16(8, partes.size, true); fin.setUint16(10, partes.size, true);
  fin.setUint32(12, tamCentral, true); fin.setUint32(16, offset, true);
  const todo = [...trozos, ...central, new Uint8Array(fin.buffer)];
  const salida = new Uint8Array(todo.reduce((a, t) => a + t.length, 0));
  let p = 0; todo.forEach(t => { salida.set(t, p); p += t.length; });
  return salida;
}

// ---------- leer el libro (valores tal cual, formulas con su cache) ----------
function desescaparXml(s) {
  return repararXml(s).replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#(\d+);|&#x([0-9a-fA-F]+);/g,
      (_, n, x) => String.fromCodePoint(n ? +n : parseInt(x, 16)))
    .replace(/&amp;/g, "&");
}
/*
 * Misma reparacion que la app v2.1.0 (Excel.repararXml): los Excel
 * viejos de la app traen los emojis de las formulas como referencias
 * de surrogados UTF-16 (&#55357;&#56628;), XML 1.0 invalido que
 * Sheets tolera pero Excel y este parser no. Antes de parsear se
 * recompone el par al caracter real y se quitan referencias sueltas
 * invalidas y controles crudos. Los datos no cambian; al guardar,
 * el archivo ya sale con XML valido.
 */
function repararXml(xml) {
  let salida = String(xml).replace(
    /&#(\d+);&#(\d+);|&#x([0-9a-fA-F]+);&#x([0-9a-fA-F]+);/g,
    (todo, dHi, dLo, xHi, xLo) => {
      const hi = dHi ? +dHi : parseInt(xHi, 16);
      const lo = dLo ? +dLo : parseInt(xLo, 16);
      if (hi >= 0xd800 && hi <= 0xdbff && lo >= 0xdc00 && lo <= 0xdfff)
        return String.fromCodePoint(0x10000 + ((hi - 0xd800) << 10) + (lo - 0xdc00));
      return todo;
    });
  salida = salida.replace(/&#(\d+);|&#x([0-9a-fA-F]+);/g, (todo, n, x) => {
    const cp = n ? +n : parseInt(x, 16);
    const ok = cp === 9 || cp === 10 || cp === 13
      || (cp >= 0x20 && cp <= 0xd7ff)
      || (cp >= 0xe000 && cp <= 0xfffd)
      || (cp >= 0x10000 && cp <= 0x10ffff);
    return ok ? todo : "";
  });
  return salida.replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\u007f]/g, "");
}
function escaparXml(s) {
  return String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}
function attr(tag, nombre) {
  const m = tag.match(new RegExp(nombre.replace(":", "\\:") + '="([^"]*)"'));
  return m ? desescaparXml(m[1]) : "";
}
function textoDe(bytes) { return repararXml(new TextDecoder().decode(bytes)); }

function estilosFecha(partes) {
  // indices de estilo (s="n") cuyo formato es fecha: para mostrar dd/mm/aaaa
  const fechas = new Set();
  const xml = partes.has("xl/styles.xml") ? textoDe(partes.get("xl/styles.xml")) : "";
  if (!xml) return fechas;
  const formatos = {};
  for (const m of xml.matchAll(/<numFmt[^>]*numFmtId="(\d+)"[^>]*formatCode="([^"]*)"/g))
    formatos[m[1]] = desescaparXml(m[2]);
  const xfs = (xml.match(/<cellXfs[\s\S]*?<\/cellXfs>/) || [""])[0];
  const lista = [...xfs.matchAll(/<xf\b[^>]*>/g)];
  lista.forEach((m, idx) => {
    const id = attr(m[0], "numFmtId");
    const codigo = formatos[id] || "";
    if ((+id >= 14 && +id <= 22) || /[dmy]/i.test(codigo.replace(/"[^"]*"/g, "")))
      fechas.add(idx);
  });
  return fechas;
}

async function leerLibro(datos) {
  const partes = await descomprimirZip(datos);
  // Reparar en memoria el XML invalido viejo (emojis surrogados) en
  // todas las partes: se parsea bien y al guardar sale XML valido.
  for (const [nombre, bytes] of partes) {
    if (!/\.(xml|rels)$/i.test(nombre)) continue;
    const texto = new TextDecoder().decode(bytes);
    const reparado = repararXml(texto);
    if (reparado !== texto) partes.set(nombre, new TextEncoder().encode(reparado));
  }
  const compartidos = [];
  if (partes.has("xl/sharedStrings.xml")) {
    const xml = textoDe(partes.get("xl/sharedStrings.xml"));
    for (const si of xml.matchAll(/<si>([\s\S]*?)<\/si>/g)) {
      let t = "";
      for (const m of si[1].matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)) t += desescaparXml(m[1]);
      compartidos.push(t);
    }
  }
  const rels = {};
  if (partes.has("xl/_rels/workbook.xml.rels")) {
    const xml = textoDe(partes.get("xl/_rels/workbook.xml.rels"));
    for (const m of xml.matchAll(/<Relationship\b[^>]*>/g)) {
      let destino = attr(m[0], "Target").replace(/^\//, "");
      if (!destino.startsWith("xl/")) destino = "xl/" + destino;
      rels[attr(m[0], "Id")] = destino;
    }
  }
  const wb = textoDe(partes.get("xl/workbook.xml") || new Uint8Array());
  const fechas = estilosFecha(partes);
  const hojas = [];
  for (const m of wb.matchAll(/<sheet\b[^>]*>/g)) {
    const nombre = attr(m[0], "name");
    const archivo = rels[attr(m[0], "r:id")] || "";
    const celdas = {};
    const xml = partes.has(archivo) ? textoDe(partes.get(archivo)) : "";
    for (const c of xml.matchAll(/<c\b([^>]*)>([\s\S]*?)<\/c>|<c\b([^>]*)\/>/g)) {
      const attrs = c[1] || c[3] || "", dentro = c[2] || "";
      const coord = attr(attrs, "r");
      if (!coord) continue;
      const tipo = attr(attrs, "t"), estilo = attr(attrs, "s");
      const f = dentro.match(/<f[^>]*>([\s\S]*?)<\/f>/);
      const v = dentro.match(/<v>([\s\S]*?)<\/v>/);
      let celda = null;
      if (f) celda = { t: "f", v: desescaparXml(f[1]),
                       cache: v ? desescaparXml(v[1]) : null };
      else if (tipo === "s" && v)
        celda = { t: "s", v: compartidos[parseInt(v[1], 10)] ?? "" };
      else if (tipo === "inlineStr") {
        let t = "";
        for (const mm of dentro.matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)) t += desescaparXml(mm[1]);
        celda = { t: "s", v: t };
      } else if ((tipo === "str" || tipo === "e") && v)
        celda = { t: "s", v: desescaparXml(v[1]) };
      else if (v && v[1].trim() !== "") celda = { t: "n", v: parseFloat(v[1]) };
      if (celda) {
        if (estilo !== "") celda.s = +estilo;
        if (celda.t === "n" && fechas.has(+estilo)) celda.esFecha = true;
        celdas[coord] = celda;
      }
    }
    hojas.push({ nombre, archivo, celdas });
  }
  return { partes, hojas };
}

function metadatosDe(libro) {
  const hoja = libro.hojas.find(h => h.nombre === HOJA_META);
  if (!hoja) return null;
  let sb = "";
  for (let fila = 1; ; fila++) {
    const c = hoja.celdas["A" + fila];
    if (!c) break;
    sb += c.v;
  }
  try { return sb ? JSON.parse(sb) : null; } catch (e) { return null; }
}

// ---------- fechas tal cual: serial Excel <-> dd/mm/aaaa, sin mover ----------
function serialAFecha(serial) {
  const d = new Date(Date.UTC(1899, 11, 30) + Math.round(serial) * 86400000);
  const dd = String(d.getUTCDate()).padStart(2, "0");
  const mm = String(d.getUTCMonth() + 1).padStart(2, "0");
  return dd + "/" + mm + "/" + d.getUTCFullYear();
}
function fechaASerial(texto) {
  const m = String(texto).trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (!m) return null;
  const ms = Date.UTC(+m[3], +m[2] - 1, +m[1]);
  const d = new Date(ms);
  if (d.getUTCDate() !== +m[1] || d.getUTCMonth() !== +m[2] - 1) return null;
  return Math.round((ms - Date.UTC(1899, 11, 30)) / 86400000);
}

// ---------- aplicar ediciones sobre el libro fresco (formato intacto) ----------
function aplicarEdiciones(partes, libro, ediciones) {
  // ediciones: {"HOJA!A1": {t:"n"|"s"|"x", v}} — solo se toca esa celda,
  // conservando su estilo (s="n") y todo lo demas del libro.
  const porHoja = {};
  for (const clave of Object.keys(ediciones)) {
    const i = clave.lastIndexOf("!");
    (porHoja[clave.slice(0, i)] = porHoja[clave.slice(0, i)] || {})[clave.slice(i + 1)]
      = ediciones[clave];
  }
  for (const hoja of libro.hojas) {
    const cambios = porHoja[hoja.nombre];
    if (!cambios || !partes.has(hoja.archivo)) continue;
    let xml = textoDe(partes.get(hoja.archivo));
    for (const [coord, cambio] of Object.entries(cambios)) {
      const fila = coord.replace(/[^0-9]/g, "");
      const re = new RegExp('<c\\b[^>]*\\br="' + coord + '"[^>]*(?:/>|>[\\s\\S]*?</c>)');
      const actual = xml.match(re);
      const estilo = actual ? attr(actual[0], "s") : "";
      const sAttr = estilo !== "" ? ' s="' + estilo + '"' : "";
      let nueva;
      if (cambio.t === "n") nueva = '<c r="' + coord + '"' + sAttr + "><v>" + cambio.v + "</v></c>";
      else if (cambio.t === "s") nueva = '<c r="' + coord + '"' + sAttr
        + ' t="inlineStr"><is><t>' + escaparXml(cambio.v) + "</t></is></c>";
      else nueva = '<c r="' + coord + '"' + sAttr + "/>";
      if (actual) xml = xml.replace(re, nueva);
      else {
        const reFila = new RegExp('(<row\\b[^>]*\\br="' + fila + '"[^>]*>)');
        if (reFila.test(xml)) xml = xml.replace(reFila, "$1" + nueva);
        else xml = xml.replace("</sheetData>",
          '<row r="' + fila + '">' + nueva + "</row></sheetData>");
      }
    }
    partes.set(hoja.archivo, new TextEncoder().encode(xml));
  }
  partes.delete("xl/calcChain.xml");
  return partes;
}

function ponerMetadatos(partes, libro, meta) {
  const json = JSON.stringify(meta);
  const hoja = libro.hojas.find(h => h.nombre === HOJA_META);
  let xml = '<?xml version="1.0" encoding="UTF-8"?>'
    + '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>';
  let fila = 1;
  for (let i = 0; i < json.length; i += 30000, fila++)
    xml += '<row r="' + fila + '"><c r="A' + fila + '" t="inlineStr"><is><t>'
      + escaparXml(json.slice(i, i + 30000)) + "</t></is></c></row>";
  xml += "</sheetData></worksheet>";
  if (hoja && partes.has(hoja.archivo)) {
    partes.set(hoja.archivo, new TextEncoder().encode(xml));
    return partes;
  }
  // Primera vez desde la web: hoja muy oculta, como hace la app.
  let n = 1;
  while (partes.has("xl/worksheets/sheet" + n + ".xml")) n++;
  const archivo = "xl/worksheets/sheet" + n + ".xml";
  let wb = textoDe(partes.get("xl/workbook.xml"));
  const ids = [...wb.matchAll(/sheetId="(\d+)"/g)].map(m => +m[1]);
  const nuevoId = Math.max(0, ...ids) + 1, rid = "rIdFusion" + nuevoId;
  wb = wb.replace("</sheets>", '<sheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" name="' + HOJA_META + '" sheetId="' + nuevoId
    + '" state="veryHidden" r:id="' + rid + '"/></sheets>');
  partes.set("xl/workbook.xml", new TextEncoder().encode(wb));
  const relRuta = "xl/_rels/workbook.xml.rels";
  let rels = textoDe(partes.get(relRuta));
  rels = rels.replace("</Relationships>", '<Relationship Id="' + rid
    + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"'
    + ' Target="' + archivo.slice(3) + '"/></Relationships>');
  partes.set(relRuta, new TextEncoder().encode(rels));
  let ct = textoDe(partes.get("[Content_Types].xml"));
  ct = ct.replace("</Types>", '<Override PartName="/' + archivo
    + '" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>');
  partes.set("[Content_Types].xml", new TextEncoder().encode(ct));
  partes.set(archivo, new TextEncoder().encode(xml));
  return partes;
}

// ---------- fusion: lo de la web + lo que cambio fuera, sin borrar ----------
function valoresIguales(a, b) {
  if (!a && !b) return true;
  if (!a || !b) return false;
  if (a.t !== b.t) return false;
  if (a.t === "x") return true;
  if (a.t === "n") return Math.abs(a.v - b.v) < 1e-9;
  return String(a.v) === String(b.v);
}
function celdasDe(libro) {
  const salida = {};
  for (const hoja of libro.hojas) {
    if (hoja.nombre === HOJA_META) continue;
    for (const [coord, c] of Object.entries(hoja.celdas))
      if (c.t !== "f") salida[hoja.nombre + "!" + coord] = { t: c.t, v: c.v };
  }
  return salida;
}
/**
 * foto = celdas como se cargaron; edicionesWeb = {clave:{t,v,cuando}};
 * libroFresco = recien bajado. Devuelve {aplicar, conflictos}:
 * cambios de fuera y de la web en celdas distintas sobreviven todos;
 * misma celda: gana el mas reciente y el perdedor queda guardado.
 */
function fusionarWeb(foto, edicionesWeb, libroFresco) {
  const frescas = celdasDe(libroFresco);
  const meta = metadatosDe(libroFresco) || {};
  const registros = meta.registros || {};
  const aplicar = {}, conflictos = [], noAplicadas = [];
  for (const [clave, ed] of Object.entries(edicionesWeb)) {
    // Vacio sin borrado expreso confirmado NUNCA borra (29-dic-2026).
    if (ed.t === "x" && !ed.borradoExpreso) continue;
    const fuera = frescas[clave] || { t: "x" };
    const antes = foto[clave] || { t: "x" };
    const cambioFuera = !valoresIguales(fuera, antes);
    if (!cambioFuera || valoresIguales(fuera, ed)) { aplicar[clave] = ed; continue; }
    const reg = registros["celda:" + clave];
    const cuandoFuera = reg ? reg.cuando || 0 : 0;
    const ganaWeb = (ed.cuando || 0) >= cuandoFuera;
    const gana = ganaWeb ? ed : fuera, pierde = ganaWeb ? fuera : ed;
    if (ganaWeb) aplicar[clave] = ed; else noAplicadas.push(clave);
    conflictos.push({
      clave: "celda:" + clave,
      valorGuardado: pierde, cuandoGuardado: ganaWeb ? cuandoFuera : ed.cuando || 0,
      equipoGuardado: ganaWeb ? "Drive" : "Página web",
      valorActual: gana, cuandoActual: ganaWeb ? ed.cuando || 0 : cuandoFuera,
      equipoActual: ganaWeb ? "Página web" : "Drive",
      motivo: "La misma celda se cambió en la página web y fuera de ella; quedó el cambio más reciente.",
      detectado: Date.now(),
    });
  }
  return { aplicar, conflictos, noAplicadas };
}

// ---------- guardar en el MISMO archivo de Drive ----------
// adaptador = { bajar():Promise<Uint8Array>, subir(xlsx):Promise<void> }
// En la pagina lo da Drive API (archivo elegido con Picker); en la
// prueba local, un Excel ficticio en memoria.
async function guardarCambios(adaptador, foto, edicionesWeb) {
  const datos = await adaptador.bajar();
  const libro = await leerLibro(datos);
  const { aplicar, conflictos, noAplicadas } = fusionarWeb(foto, edicionesWeb, libro);
  // Guardar sin cambios no reescribe el archivo: reescribirlo con
  // metadatos nuevos hacia que la app viera «ediciones externas».
  // Ojo: si no se aplico nada porque fuera habia un cambio mas
  // reciente en la misma celda, NO es «guardado»: se reporta en
  // noAplicadas para decirlo en simple, nunca darlo por hecho.
  if (!Object.keys(aplicar).length)
    return { aplicadas: 0, conflictos, noAplicadas, sinCambios: true,
             libroVerificado: libro };
  const meta = metadatosDe(libro) || { versionFusion: 1, registros: {}, conflictos: [] };
  meta.versionFusion = 1; meta.versionApp = "web";
  meta.equipo = "web"; meta.equipoNombre = "Página web";
  meta.cuando = Date.now();
  meta.registros = meta.registros || {};
  for (const [claveCelda, ed] of Object.entries(aplicar)) {
    meta.registros["celda:" + claveCelda] = {
      v: { t: ed.t, ...(ed.t === "x" ? {} : { v: ed.v }) },
      cuando: ed.cuando || Date.now(), equipo: "web",
      equipoNombre: "Página web",
      opId: "web-" + Date.now() + "-" + Math.random().toString(36).slice(2),
      ...(ed.t === "x" && ed.borradoExpreso ? { borrado: true } : {}),
    };
  }
  meta.conflictos = [...(meta.conflictos || []), ...conflictos].slice(-100);
  let partes = aplicarEdiciones(libro.partes, libro, aplicar);
  partes = ponerMetadatos(partes, libro, meta);
  const xlsx = comprimirZip(partes);
  const releido = await leerLibro(xlsx);
  const visibles = releido.hojas.filter(h => h.nombre !== HOJA_META);
  if (!visibles.length || visibles.every(h => !Object.keys(h.celdas).length))
    throw new Error("El Excel salio en blanco; no se subio nada.");
  // Freno anti-borrado masivo: si el resultado pierde muchas celdas
  // con dato frente al archivo bajado, no se sube nada.
  const conDato = l => Object.values(celdasDe(l))
    .filter(c => c.t !== "x").length;
  const antesN = conDato(libro), despuesN = conDato(releido);
  if (antesN >= 20 && despuesN < antesN * 0.8)
    throw new Error("Guardar perdería información; no se subió nada. "
      + "Tu Excel de Drive sigue como estaba.");
  await adaptador.subir(xlsx);
  // v2026-12-29j: verificar en Drive que el cambio SI quedo en el
  // archivo encadenado antes de decir «Guardado». Si no aparece, se
  // avisa en simple en vez de darlo por hecho.
  const releidoDrive = await leerLibro(await adaptador.bajar());
  const celdasDrive = celdasDe(releidoDrive);
  for (const [clave, ed] of Object.entries(aplicar)) {
    const enDrive = celdasDrive[clave] || { t: "x" };
    if (!valoresIguales(enDrive, ed))
      throw new Error("El cambio no quedó en tu Excel de Drive. "
        + "Revisa que elegiste INV_IA_LM.xlsx de tu carpeta "
        + "de respaldo y toca Guardar otra vez.");
  }
  return { aplicadas: Object.keys(aplicar).length, conflictos, noAplicadas,
           libroVerificado: releidoDrive };
}

// ---------- bajar de Drive con reintentos ----------
// La descarga alt=media redirige a otro dominio de Google y en el
// navegador esa redireccion a veces corta la peticion («Failed to
// fetch») aunque el archivo y el permiso esten bien. Por eso:
// reintentos con espera, tiempo limite por intento y errores en
// simple. Un 401/403/404 no se reintenta: es permiso o archivo.
async function bajarDeDrive(fetchImpl, archivoId, token, opciones) {
  const op = opciones || {};
  const intentos = op.intentos || 2;
  const limiteMs = op.limiteMs || 20000;
  const esperar = op.esperar || (ms => new Promise(r => setTimeout(r, ms)));
  const base = "https://content.googleapis.com/drive/v3/files/"
    + encodeURIComponent(archivoId);
  let ultimoError = null;
  for (let intento = 1; intento <= intentos; intento++) {
    const controlador = typeof AbortController !== "undefined"
      ? new AbortController() : null;
    const temporizador = controlador
      ? setTimeout(() => controlador.abort(), limiteMs) : null;
    try {
      const r = await fetchImpl(base + "?alt=media&supportsAllDrives=true", {
        headers: { Authorization: "Bearer " + token },
        credentials: "omit",
        mode: "cors",
        cache: "no-store",
        ...(controlador ? { signal: controlador.signal } : {}),
      });
      if (r.ok) return new Uint8Array(await r.arrayBuffer());
      if (r.status === 401 || r.status === 403)
        throw new Error("Google no dio permiso para abrir ese archivo. "
          + "Entra otra vez con tu cuenta y elige INV_IA_LM.xlsx de tu carpeta de respaldo.");
      if (r.status === 404)
        throw new Error("Ese archivo ya no está en tu Drive. "
          + "Elige INV_IA_LM.xlsx de tu carpeta de respaldo.");
      ultimoError = new Error("Drive respondió " + r.status + " al bajar tu Excel.");
    } catch (e) {
      if (/no dio permiso|ya no está/.test(e.message)) throw e;
      ultimoError = e && e.name === "AbortError"
        ? new Error("Drive tardó demasiado en entregar tu Excel.")
        : new Error("Se cortó la conexión al bajar tu Excel de Drive.");
    } finally {
      if (temporizador) clearTimeout(temporizador);
    }
    if (intento < intentos) await esperar(800);
  }
  throw ultimoError || new Error("No se pudo bajar tu Excel de Drive.");
}

// ---------- archivo encadenado: siempre el MAS RECIENTE ----------
// En Drive puede haber duplicados con el mismo nombre (la app y la
// web crearon varios DondeInvertirJose.xlsx / INV_IA_LM.xlsx). El id
// recordado en el navegador puede apuntar a un duplicado VIEJO y la
// pagina jalaba la version vieja (29-dic-2026). Por eso, al entrar
// con Google se busca por nombre en todo Drive y se abre el de
// modifiedTime mas reciente; el recordado se actualiza a ese.
const NOMBRE_ENCADENADO = "INV_IA_LM.xlsx";
function elegirMasReciente(archivos, nombre) {
  const buscado = nombre || NOMBRE_ENCADENADO;
  const candidatos = (archivos || []).filter(a => a && a.id
    && a.name === buscado && !a.trashed);
  candidatos.sort((a, b) => {
    const ta = Date.parse(a.modifiedTime || "") || 0;
    const tb = Date.parse(b.modifiedTime || "") || 0;
    if (tb !== ta) return tb - ta;
    return (Number(b.size) || 0) - (Number(a.size) || 0);
  });
  return { archivo: candidatos[0] || null, total: candidatos.length };
}
async function buscarEncadenadoEnDrive(fetchImpl, token, nombre) {
  const buscado = nombre || NOMBRE_ENCADENADO;
  const todos = [];
  let pagina = "";
  do {
    const params = new URLSearchParams({
      q: "name = '" + buscado.replace(/'/g, "\\'") + "' and trashed = false",
      fields: "nextPageToken,files(id,name,modifiedTime,mimeType,size,trashed)",
      orderBy: "modifiedTime desc",
      pageSize: "100",
      supportsAllDrives: "true",
      includeItemsFromAllDrives: "true",
      spaces: "drive",
    });
    if (pagina) params.set("pageToken", pagina);
    const r = await fetchImpl(
      "https://www.googleapis.com/drive/v3/files?" + params.toString(), {
        headers: { Authorization: "Bearer " + token },
        credentials: "omit",
        mode: "cors",
        cache: "no-store",
      });
    if (!r.ok) {
      const e = new Error(r.status === 401 || r.status === 403
        ? "Google no dio permiso para buscar tu archivo. Entra otra vez con tu cuenta."
        : "Drive respondió " + r.status + " al buscar tu archivo.");
      e.codigo = r.status; throw e;
    }
    const datos = await r.json();
    for (const a of datos.files || []) todos.push(a);
    pagina = datos.nextPageToken || "";
  } while (pagina);
  return elegirMasReciente(todos, buscado);
}

if (typeof module !== "undefined" && module.exports) {
  module.exports = { leerLibro, metadatosDe, celdasDe, fusionarWeb,
    guardarCambios, serialAFecha, fechaASerial, HOJA_META, bajarDeDrive,
    repararXml, descomprimirZip, comprimirZip, NOMBRE_ENCADENADO,
    elegirMasReciente, buscarEncadenadoEnDrive };
}

// Ruta principal en navegador: cliente JS oficial de Google (gapi).
// La peticion directa con fetch a alt=media redirige a otro dominio
// de Google y Chrome Android la corta («Failed to fetch») aunque el
// permiso este bien; gapi hace la misma llamada por su transporte.
async function bajarConGapi(gapi, archivoId, token) {
  await new Promise((ok, mal) => gapi.load("client", { callback: ok, onerror: mal }));
  await gapi.client.load("https://www.googleapis.com/discovery/v1/apis/drive/v3/rest");
  gapi.client.setToken({ access_token: token });
  const r = await gapi.client.drive.files.get({
    fileId: archivoId, alt: "media", supportsAllDrives: true });
  const cuerpo = r && r.body ? r.body : "";
  if (!cuerpo) throw new Error("Drive entrego el archivo vacio.");
  const bytes = new Uint8Array(cuerpo.length);
  for (let i = 0; i < cuerpo.length; i++) bytes[i] = cuerpo.charCodeAt(i) & 0xff;
  return bytes;
}
function errorSimpleDrive(e, paso) {
  const m = e && e.message ? e.message : "";
  if (/permiso|ya no está|tardó|Se cortó|vacio|vacío/.test(m)) return m;
  const codigo = e && (e.status || (e.result && e.result.error && e.result.error.code));
  if (codigo === 401 || codigo === 403)
    return "Paso permiso: Google no dio permiso para ese archivo. Entra otra vez con tu cuenta.";
  if (codigo === 404)
    return "Paso archivo: ese Excel ya no está en tu Drive. Elige INV_IA_LM.xlsx de tu carpeta de respaldo.";
  return "Paso " + paso + ": no se pudo bajar tu Excel de Drive. "
    + "Toca Reintentar, o usa «Abrir mi Excel desde este aparato».";
}
if (typeof module !== "undefined" && module.exports) {
  module.exports.bajarConGapi = bajarConGapi;
  module.exports.errorSimpleDrive = errorSimpleDrive;
}
