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

// ---------- Compras y gasto minimo forzoso (formato compartido) ----------
// En los metadatos SINCRONIZACION del INV_IA_LM:
//   compras[]: {id, tarjeta (nombre exacto de la fila en PAGOS),
//     cantidad, concepto, fecha "yyyy-MM-dd", cuando, equipo, borrada}
//   comprasAplicadas[]: opIds ya sumados a la celda de PAGOS.
//     crear = id · editar = id+":e"+cuando · borrar = id+":x"+cuando
//   minimos: { "<tarjeta>": {minimo, diaInicio, diaLimite, cuando, equipo} }
// Al guardar: bajar, fusionar por id/tarjeta (gana el cuando mayor,
// vacio nunca borra), aplicar a PAGOS solo ops no aplicadas y
// marcarlas, subir el mismo archivo. Nunca doble conteo aunque la
// app ya haya sumado: si la op ya esta en comprasAplicadas, no se
// vuelve a sumar.
function redondearCentavos(n) {
  return Math.round((Number(n) || 0) * 100) / 100;
}
function normalizarTexto(s) {
  return String(s == null ? "" : s).toLowerCase()
    .normalize("NFD").replace(/[\u0300-\u036f]/g, "")
    .replace(/ñ/g, "n").replace(/[^a-z0-9]+/g, " ").trim()
    .replace(/\s+/g, " ");
}
const TOKENS_GENERICOS_TARJETA = new Set(["tarjeta", "credito", "card",
  "banco", "de", "la", "el", "cuenta", "debito", "the"]);
function tokensTarjeta(nombre) {
  return normalizarTexto(nombre).split(" ").filter(t => t
    && !TOKENS_GENERICOS_TARJETA.has(t));
}
// Semilla de gasto minimo forzoso mensual (editable; la clave que
// se guarda es el nombre exacto de la fila en PAGOS). Sin minimo:
// BBVA, Stori, MP, DiDi y cualquier otra no listada.
// El grupo se reconoce por raiz/alias, NO por tokens exactos: las
// filas reales traen numero y sufijo (KLAR-1776-V, REVOLUT3990,
// SFREE-3216-F, LIKEU-1338-F, PLATA8441, OPENBANK2589,
// UALA-9274-F) y la semilla debe aplicarles igual que a «Klar».
const MINIMOS_SEMILLA = [
  // Klar empieza el 1-ene-2027 (Jose 31-dic-2026): antes de esa
  // fecha no es rojo, es «empieza 1 ene». Desde ahi ciclo dia 1
  // a fin de mes.
  { minimo: 2500, diaInicio: 1, diaLimite: null, desde: "2027-01-01",
    claves: ["klar", "clark"], alias: [["klar"], ["clark"]] },
  // Antes del dia 20 (Jose 31-dic-2026: 4 compras de $50 antes
  // del 20): ciclo del 20 anterior al 19, igual que la app.
  { minimo: 200, diaInicio: 20, diaLimite: 19,
    claves: ["revolut"], alias: [["revolut"]] },
  // Antes del 5: ciclo del 5 anterior al 4.
  { minimo: 220, diaInicio: 5, diaLimite: 4,
    claves: ["likeu", "likeq", "santanderlike"],
    alias: [["likeu"], ["like", "u"], ["like", "q"],
      ["santander", "like"], ["santander", "likeu"],
      ["santander", "like", "u"]] },
  { minimo: 220, diaInicio: 5, diaLimite: 4,
    claves: ["sfree", "santanderfree"],
    alias: [["sfree"], ["s", "free"], ["santander", "free"],
      ["santander", "sfree"], ["santander", "s", "free"]] },
  // Antes del 30: ciclo del 30 anterior al 29.
  { minimo: 100, diaInicio: 30, diaLimite: 29,
    claves: ["plata"], alias: [["plata"]] },
  // OpenBank y Uala se cumplen el dia 1 (Jose 31-dic-2026):
  // ciclo del dia 2 al dia 1 del mes siguiente, rojo cerca del 1.
  { minimo: 10, diaInicio: 2, diaLimite: 1, duda: true,
    claves: ["openbank", "open"],
    alias: [["openbank"], ["open", "bank"], ["open"]] },
  { minimo: 6000, diaInicio: 2, diaLimite: 1,
    claves: ["uala", "guala"], alias: [["uala"], ["guala"]] },
];
function grupoSemillaDe(nombre) {
  const toks = tokensTarjeta(nombre);
  if (!toks.length) return null;
  const compacto = toks.join("");
  // Raices inconfundibles que pueden venir pegadas a otra palabra
  // en la fila (SantanderSFree, SantanderLikeU, SantanderOpenBank).
  // Las cortas (klar, plata, open, uala) no van aqui: «plataforma»
  // o «klarina» no son la tarjeta.
  const pegadas = new Set(["sfree", "santanderfree", "likeu",
    "likeq", "santanderlike", "revolut", "openbank"]);
  for (const g of MINIMOS_SEMILLA) {
    // Alias como secuencia dentro del nombre: la fila puede traer
    // numero/sufijo despues (KLAR-1776-V, LIKEU-1338-F).
    for (const alias of g.alias)
      for (let i = 0; i + alias.length <= toks.length; i++)
        if (alias.every((t, k) => toks[i + k] === t)) return g;
    // Raiz pegada al numero (REVOLUT3990, PLATA8441, OPENBANK2589)
    // o a otra palabra si es inconfundible.
    for (const clave of g.claves) {
      const raizNumero = new RegExp("^" + clave + "\\d");
      if (toks.some(t => raizNumero.test(t))
          || raizNumero.test(compacto)) return g;
      if (pegadas.has(clave) && compacto.includes(clave)) return g;
    }
  }
  return null;
}
function coincidenNombresTarjeta(a, b) {
  if (!a || !b) return false;
  if (String(a) === String(b)) return true;
  const ta = tokensTarjeta(a), tb = tokensTarjeta(b);
  if (!ta.length || !tb.length) return false;
  if (ta.join(" ") === tb.join(" ")) return true;
  const ga = grupoSemillaDe(a), gb = grupoSemillaDe(b);
  if (ga && ga === gb) return true;
  const sub = (x, y) => x.every(t => y.includes(t));
  return sub(ta, tb) || sub(tb, ta);
}
function minimosSemilla(nombresPagos) {
  const salida = {};
  for (const nombre of nombresPagos || []) {
    const g = grupoSemillaDe(nombre);
    if (g) salida[nombre] = { minimo: g.minimo, diaInicio: g.diaInicio,
      diaLimite: g.diaLimite, cuando: 0, equipo: "semilla",
      ...(g.desde ? { desde: g.desde } : {}),
      ...(g.duda ? { duda: true } : {}) };
  }
  return salida;
}
function esMinimoVacio(reg) {
  return !reg || reg.minimo === null || reg.minimo === undefined
    || reg.minimo === "" || isNaN(Number(reg.minimo));
}
function normalizarDiaLimite(dia) {
  const n = Number(dia);
  return Number.isInteger(n) && n >= 1 && n <= 31 ? n : null;
}
// Ciclo desde dia 1 = mes calendario: su limite es el fin de mes
// (null), no el dia 1. Un registro guardado inicio 1 / limite 1
// (de «antes del dia uno») se lee como fin de mes.
function normalizarLimiteDeCiclo(diaInicio, diaLimite) {
  const limite = normalizarDiaLimite(diaLimite);
  return normalizarDiaLimite(diaInicio) === 1 && limite === 1
    ? null : limite;
}
function fusionarMinimos(locales, remotos) {
  const salida = {};
  for (const fuente of [remotos || {}, locales || {}]) {
    for (const [tarjeta, reg] of Object.entries(fuente)) {
      if (esMinimoVacio(reg)) continue;  // vacio nunca borra
      const actual = salida[tarjeta];
      if (!actual || (reg.cuando || 0) > (actual.cuando || 0))
        salida[tarjeta] = { minimo: Number(reg.minimo),
          diaInicio: normalizarDiaLimite(reg.diaInicio),
          diaLimite: normalizarLimiteDeCiclo(reg.diaInicio,
            reg.diaLimite),
          cuando: reg.cuando || 0, equipo: reg.equipo || "",
          ...(reg.desde ? { desde: reg.desde } : {}),
          ...(reg.duda ? { duda: true } : {}) };
    }
  }
  return salida;
}
// Minimo vigente de una tarjeta: registro exacto o por alias (gana
// el cuando mayor); si no hay registro, la semilla si aplica. Sin
// semilla = sin minimo (BBVA, Stori, MP, DiDi, ...).
function minimoDeTarjeta(nombre, minimos) {
  let mejor = null;
  for (const [tarjeta, reg] of Object.entries(minimos || {})) {
    if (esMinimoVacio(reg)) continue;
    if (!coincidenNombresTarjeta(tarjeta, nombre)) continue;
    // Semillas viejas guardadas (solo cuando=0; un minimo editado
    // por Jose, cuando>0, manda tal cual y no se toca):
    // - Revolut 21/20 se lee 20/19 («antes del dia 20»).
    // - OpenBank/Uala 1/fin-de-mes se lee 2/1 (se cumplen dia 1).
    // - Klar gana su fecha de arranque 1-ene-2027.
    const grupo = grupoSemillaDe(nombre);
    const esSemilla = (reg.cuando || 0) === 0;
    const semillaRevolutVieja = esSemilla && grupo
      && grupo.claves.includes("revolut")
      && Number(reg.diaInicio) === 21 && Number(reg.diaLimite) === 20;
    const semillaDiaUnoVieja = esSemilla && grupo
      && (grupo.claves.includes("openbank")
        || grupo.claves.includes("uala"))
      && Number(reg.diaInicio) === 1
      && !normalizarDiaLimite(reg.diaLimite);
    const cand = { minimo: Number(reg.minimo),
      diaInicio: semillaRevolutVieja ? 20
        : semillaDiaUnoVieja ? 2
        : normalizarDiaLimite(reg.diaInicio),
      diaLimite: semillaRevolutVieja ? 19
        : semillaDiaUnoVieja ? 1
        : normalizarLimiteDeCiclo(reg.diaInicio, reg.diaLimite),
      cuando: reg.cuando || 0, equipo: reg.equipo || "",
      semilla: esSemilla, duda: !!reg.duda,
      ...(esSemilla && grupo && grupo.desde
        ? { desde: grupo.desde }
        : reg.desde ? { desde: reg.desde } : {}),
      exacto: tarjeta === nombre };
    if (!mejor || cand.cuando > mejor.cuando
        || (cand.cuando === mejor.cuando && cand.exacto && !mejor.exacto))
      mejor = cand;
  }
  if (mejor) return mejor;
  const g = grupoSemillaDe(nombre);
  return g ? { minimo: g.minimo, diaInicio: g.diaInicio,
    diaLimite: g.diaLimite, cuando: 0,
    equipo: "semilla", semilla: true, duda: !!g.duda, exacto: true,
    ...(g.desde ? { desde: g.desde } : {}) } : null;
}
function isoDeFechaLocal(d) {
  return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0")
    + "-" + String(d.getDate()).padStart(2, "0");
}
// Ciclo del minimo: empieza el diaInicio (inclusive) y cierra el
// dia antes del siguiente inicio; ese cierre es la fecha limite.
// Con diaInicio=1 el ciclo es el mes calendario: empieza el 1 del
// mes en curso y cierra su ultimo dia (28-31 segun el mes), sin
// importar un diaLimite guardado. Klar va asi desde 1-ene-2027.
// OpenBank/Uala: inicio 2, limite dia 1 del mes siguiente.
// Revolut antes del
// 20 = del 20 al 19. LikeU/Santander Free antes del 5 = del 5 al 4.
// Plata antes del 30 = del 30 al 29. Las compras cuentan desde el
// inicio del ciclo de cada tarjeta.
function cicloMinimo(reg, hoy) {
  const base = hoy instanceof Date ? hoy : new Date();
  const hoySolo = new Date(base.getFullYear(), base.getMonth(), base.getDate());
  let diaInicio = reg ? normalizarDiaLimite(reg.diaInicio) : null;
  if (!diaInicio && reg && normalizarDiaLimite(reg.diaLimite))
    diaInicio = reg.diaLimite >= 31 ? 1 : reg.diaLimite + 1;
  if (!diaInicio) diaInicio = 1;
  const inicioEnMes = (anio, mes) => {
    const ultimo = new Date(anio, mes + 1, 0).getDate();
    return new Date(anio, mes, Math.min(diaInicio, ultimo));
  };
  let inicio = inicioEnMes(hoySolo.getFullYear(), hoySolo.getMonth());
  if (inicio > hoySolo)
    inicio = inicioEnMes(hoySolo.getFullYear(), hoySolo.getMonth() - 1);
  // Arranque futuro (Klar 1-ene-2027): el primer ciclo todavia no
  // empieza; no cuenta como vencido ni rojo, empieza ese dia.
  let empieza = null;
  const mDesde = reg && String(reg.desde || "")
    .match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (mDesde) {
    const desde = new Date(+mDesde[1], +mDesde[2] - 1, +mDesde[3]);
    if (hoySolo < desde) { inicio = desde; empieza = isoDeFechaLocal(desde); }
  }
  const siguiente = inicioEnMes(inicio.getFullYear(), inicio.getMonth() + 1);
  const fin = new Date(siguiente.getFullYear(), siguiente.getMonth(),
    siguiente.getDate() - 1);
  return { diaInicio, inicio: isoDeFechaLocal(inicio),
    fechaLimite: isoDeFechaLocal(fin), empieza,
    diasParaEmpezar: empieza
      ? Math.round((inicio - hoySolo) / 86400000) : 0,
    diasRestantes: Math.round((fin - hoySolo) / 86400000) };
}
function fechaLimiteProxima(diaLimite, hoy) {
  const ciclo = cicloMinimo({ diaLimite }, hoy);
  return { fecha: ciclo.fechaLimite, diasRestantes: ciclo.diasRestantes };
}
// Avance del minimo mensual: compras desde el inicio del ciclo de
// la tarjeta hasta su fecha limite, inclusive. El proceso/
// autocompra SI cuenta aqui (Uala lo detecta como compra) en
// cualquier estado (pendiente/completada/retornada); solo deja de
// contar si se borra o su fecha sale del ciclo. No suma deuda a
// Pagos (contribucionCompra = 0). Igual que la app.
function esRevolutNombre(nombre) {
  const g = grupoSemillaDe(nombre);
  return !!g && g.claves.includes("revolut");
}
// Casillas Revolut: 0 -> ○○○○, 1 -> ●○○○, 4 o mas -> ●●●●.
function textoCasillasRevolut(hechas) {
  let t = "";
  for (let i = 0; i < 4; i++) t += i < hechas ? "\u25cf" : "\u25cb";
  return t;
}
function avanceMinimo(nombre, compras, reg, hoy, nombresPagos) {
  const ciclo = cicloMinimo(reg, hoy);
  let gastado = 0;
  // Revolut (Jose 31-dic-2026): el minimo $200 se cumple con 4
  // compras de $50 antes del dia 20; cada compra del ciclo de
  // $50 o mas marca UNA casilla (una de $200 marca una, no
  // cuatro; menos de $50 no marca), ademas del $ gastado/falta.
  // La plantilla recurrente no marca; su cargo mensual si.
  let casillasRevolut = esRevolutNombre(nombre) ? 0 : null;
  for (const c of compras || []) {
    if (!c || c.borrada) continue;
    const exacta = c.tarjeta === nombre;
    const porAlias = !exacta && coincidenNombresTarjeta(c.tarjeta, nombre)
      && !(nombresPagos || []).includes(c.tarjeta);
    if (!exacta && !porAlias) continue;
    if (String(c.fecha || "") >= ciclo.inicio
        && String(c.fecha || "") <= ciclo.fechaLimite) {
      gastado += Number(c.cantidad) || 0;
      if (casillasRevolut !== null && !c.recurrente && !esProceso(c)
          && Number(c.cantidad) >= 50)
        casillasRevolut++;
    }
  }
  return { gastado: redondearCentavos(gastado), casillasRevolut,
    fechaLimite: ciclo.fechaLimite, diasRestantes: ciclo.diasRestantes,
    periodoInicio: ciclo.inicio, periodoFin: ciclo.fechaLimite,
    empieza: ciclo.empieza, diasParaEmpezar: ciclo.diasParaEmpezar,
    diaInicio: ciclo.diaInicio };
}
// Semaforo del minimo forzoso (Jose 1-ene-2027): verde = cumplio,
// rojo = pendiente. Sin amarillo de «en camino»; solo el arranque
// futuro (empieza) va amarillo neutro porque aun no toca gastar.
function semaforoMinimo(gastado, minimo, diasRestantes, casillasRevolut,
    empieza) {
  const g = redondearCentavos(gastado);
  if (!(Number(minimo) > 0))
    return { nivel: "gris", gastado: g, minimo: 0, falta: null,
      logrado: false, porcentaje: null };
  const m = Number(minimo);
  const falta = Math.max(0, redondearCentavos(m - g));
  // Revolut logrado exige ademas las 4 compras de $50.
  const logrado = falta === 0
    && (casillasRevolut === null || casillasRevolut === undefined
        || casillasRevolut >= 4);
  // Todavia no empieza (Klar antes del 1-ene-2027): amarillo
  // neutro, nunca rojo aunque el ciclo anterior cerrara hoy.
  return { nivel: logrado ? "verde"
      : empieza ? "amarillo" : "rojo",
    gastado: g, minimo: m, falta, logrado,
    empieza: empieza || null,
    porcentaje: m ? g / m * 100 : null };
}
// Nombre corto para las tablas compactas: quita el codigo que va
// despues del guion y recorta nombres largos por palabras completas.
function nombreCortoTarjeta(nombre) {
  const limpio = String(nombre || "").trim().replace(/\s+/g, " ");
  if (!limpio) return "";
  const sinCodigo = limpio.split(/\s*[-–—]\s*/)[0].trim();
  if (sinCodigo.length <= 18) return sinCodigo;
  let corto = "";
  for (const palabra of sinCodigo.split(" ")) {
    const candidato = corto ? corto + " " + palabra : palabra;
    if (candidato.length > 18) break;
    corto = candidato;
  }
  return corto || sinCodigo.slice(0, 18).trim();
}
// Pagos resumidos: solo la fecha de pago real guardada, la mas
// cercana primero. Sin fecha va al final; el renglon original
// desempata para que un refresh nunca cambie el orden.
function ordenarPagosPorVencimiento(lista) {
  return (lista || []).slice().sort((a, b) => {
    const pa = a && a.pago !== null && a.pago !== undefined
      && isFinite(Number(a.pago)) ? Number(a.pago) : Infinity;
    const pb = b && b.pago !== null && b.pago !== undefined
      && isFinite(Number(b.pago)) ? Number(b.pago) : Infinity;
    if (pa !== pb) return pa - pb;
    return ((a && a.fila) || 0) - ((b && b.fila) || 0);
  });
}
// Compras con minimo: solo la fecha limite, la mas cercana
// primero, sin agrupar por semaforo ni por minimo logrado. El
// renglon original desempata para que el orden sea estable.
function ordenarComprasPorLimite(lista) {
  const fecha = x => String((x && x.info && x.info.fechaLimite)
    || (x && x.fechaLimite) || "");
  const dias = x => {
    const d = x && x.info && x.info.diasLimite !== null
      && x.info.diasLimite !== undefined ? x.info.diasLimite
      : x ? x.diasLimite : null;
    return d === null || d === undefined || !isFinite(Number(d))
      ? Infinity : Number(d);
  };
  const fila = x => (x && x.p && x.p.fila) || (x && x.fila) || 0;
  return (lista || []).slice().sort((a, b) => {
    const fa = fecha(a), fb = fecha(b);
    if (fa && fb && fa !== fb) return fa < fb ? -1 : 1;
    if (!!fa !== !!fb) return fa ? -1 : 1;
    const da = dias(a), db = dias(b);
    if (da !== db) return da - db;
    return fila(a) - fila(b);
  });
}
// Mejor tarjeta para comprar hoy considerando el minimo: primero
// las que faltan y estan en rojo, luego las que faltan (fecha mas
// cercana primero), al final logradas/sin minimo por dias que gana.
function ordenarTarjetasParaComprar(lista) {
  const grupo = x => (x.falta > 0 || x.logrado === false)
    ? (x.nivel === "rojo" ? 0 : 1) : 2;
  return (lista || []).slice().sort((a, b) => {
    if (grupo(a) !== grupo(b)) return grupo(a) - grupo(b);
    if (grupo(a) < 2) {
      const da = a.diasLimite == null ? 999 : a.diasLimite;
      const db = b.diasLimite == null ? 999 : b.diasLimite;
      if (da !== db) return da - db;
    }
    return (b.dias == null ? -1 : b.dias) - (a.dias == null ? -1 : a.dias);
  });
}
// Total de compras vivas de la tarjeta, sin procesos: el proceso
// cuenta para el minimo pero no es deuda ni compra normal (app).
function totalComprasDe(nombre, compras, nombresPagos) {
  let total = 0;
  for (const c of compras || []) {
    if (!c || c.borrada || esProceso(c)) continue;
    const exacta = c.tarjeta === nombre;
    const porAlias = !exacta && coincidenNombresTarjeta(c.tarjeta, nombre)
      && !(nombresPagos || []).includes(c.tarjeta);
    if (exacta || porAlias) total += Number(c.cantidad) || 0;
  }
  return redondearCentavos(total);
}

// Semilla compras recurrentes mensuales (dic-2026): BBVA del
// ciclo mas reciente (Seg Banorte 7-dic, Allianz 9-dic; noviembre
// es el ciclo anterior, no se duplica) y dictados por Jose
// 31-dic-2026: $369 «bebbia» en Klar dia 13 (concepto tal cual,
// editable), $550 Totalplay dia 25 SIN tarjeta asignada (no
// estaba en ninguna fila PAGOS; editable para asignarle una) y
// $100 saldo en Stori dia 21. Id estable y cuando=0: editar/
// borrar gana y no revive. Sus opId base nacen en
// comprasAplicadas SIN sumar a Pagos: la deuda actual ya incluia
// el cargo base (BBVA $559.91 + $1,700.00, con los MSI
// $4,295.91 pendientes) y no se duplica; los meses siguientes
// suman en su diaCargo una vez por opId (generarRecurrentes
// Vencidos). mesBase = mes del cargo base ya contado.
function comprasSemilla() {
  return [
    { id: "semilla-bbva-recurrente-seg-banorte-08455263",
      tarjeta: "BBVA-5101-F", cantidad: 559.91,
      concepto: "Seg Banorte 08455263 · recurrente mensual",
      fecha: "2026-12-07", cuando: 0, equipo: "semilla",
      borrada: false, recurrente: true, diaCargo: 7,
      mesBase: "2026-12" },
    { id: "semilla-bbva-recurrente-allianz-mexico-cr",
      tarjeta: "BBVA-5101-F", cantidad: 1700.00,
      concepto: "Allianz Mexico cr · recurrente mensual",
      fecha: "2026-12-09", cuando: 0, equipo: "semilla",
      borrada: false, recurrente: true, diaCargo: 9,
      mesBase: "2026-12" },
    { id: "semilla-klar-recurrente-bebbia",
      tarjeta: "KLAR-1776-V", cantidad: 369.00,
      concepto: "bebbia",
      fecha: "2026-12-13", cuando: 0, equipo: "semilla",
      borrada: false, recurrente: true, diaCargo: 13,
      mesBase: "2026-12" },
    { id: "semilla-recurrente-totalplay",
      tarjeta: "", cantidad: 550.00,
      concepto: "Totalplay",
      fecha: "2026-12-25", cuando: 0, equipo: "semilla",
      borrada: false, recurrente: true, diaCargo: 25,
      mesBase: "2026-12" },
    { id: "semilla-stori-recurrente-saldo",
      tarjeta: "STORI-6123-F", cantidad: 100.00,
      concepto: "saldo",
      fecha: "2026-12-21", cuando: 0, equipo: "semilla",
      borrada: false, recurrente: true, diaCargo: 21,
      mesBase: "2026-12" },
  ];
}
function comprasSemillaAplicadas() {
  return comprasSemilla().map(c => c.id);
}
function conSemillaCompras(guardadas) {
  return fusionarCompras(comprasSemilla(), guardadas || []);
}
// Cargos mensuales vencidos de los recurrentes vivos con tarjeta:
// una compra real por mes, id plantilla+":rAAAA-MM", fecha =
// diaCargo de ese mes (mes corto: su ultimo dia), desde el mes
// siguiente a mesBase hasta hoy inclusive. Devuelve compras con
// los cargos que faltaban y las ops por aplicar a PAGOS (una por
// opId; si el opId ya esta aplicado no se suma otra vez, y un
// cargo borrado no se regenera). Sin tarjeta (Totalplay) no
// genera nada hasta que Jose le asigne una. Igual que la app.
function generarRecurrentesVencidos(compras, aplicadas, hoyIso) {
  const ya = new Set(aplicadas || []);
  const porId = new Map((compras || []).filter(c => c && c.id)
    .map(c => [c.id, c]));
  const generadas = [], ops = [];
  const hoy = String(hoyIso || "");
  if (!/^\d{4}-\d{2}-\d{2}$/.test(hoy))
    return { compras: compras || [], generadas, ops };
  for (const t of compras || []) {
    if (!t || t.borrada || !t.recurrente || esProceso(t)) continue;
    const tarjeta = String(t.tarjeta || "").trim();
    const dia = Number(t.diaCargo);
    if (!tarjeta || !(dia >= 1 && dia <= 31)
        || !(Number(t.cantidad) > 0)) continue;
    let mesBase = /^\d{4}-\d{2}$/.test(t.mesBase || "")
      ? t.mesBase : String(t.fecha || "").slice(0, 7);
    if (!/^\d{4}-\d{2}$/.test(mesBase)) continue;
    let [anio, mes] = mesBase.split("-").map(Number);
    for (let n = 0; n < 240; n++) {
      mes++; if (mes > 12) { mes = 1; anio++; }
      const mesTxt = anio + "-" + String(mes).padStart(2, "0");
      if (mesTxt > hoy.slice(0, 7)) break;
      const ultimo = new Date(Date.UTC(anio, mes, 0)).getUTCDate();
      const fecha = mesTxt + "-"
        + String(Math.min(dia, ultimo)).padStart(2, "0");
      if (fecha > hoy) break;
      const idCargo = t.id + ":r" + mesTxt;
      const existente = porId.get(idCargo);
      if (existente) {
        if (!existente.borrada && !ya.has(idCargo))
          ops.push({ opId: idCargo, compraId: idCargo,
            clase: "compra", tipo: "recurrente", cuando: 0,
            ajustes: [{ tarjeta: existente.tarjeta,
              delta: redondearCentavos(existente.cantidad) }] });
        continue;
      }
      const cargo = { id: idCargo, tarjeta,
        cantidad: redondearCentavos(t.cantidad),
        concepto: String(t.concepto || ""), fecha, cuando: 0,
        equipo: "recurrente", borrada: false,
        recurrenteDe: t.id, mesCargo: mesTxt };
      generadas.push(cargo);
      porId.set(idCargo, cargo);
      if (!ya.has(idCargo))
        ops.push({ opId: idCargo, compraId: idCargo,
          clase: "compra", tipo: "recurrente", cuando: 0,
          ajustes: [{ tarjeta, delta: cargo.cantidad }] });
    }
  }
  return { compras: generadas.length
      ? fusionarCompras(compras || [], generadas) : (compras || []),
    generadas, ops };
}
function totalRecurrenteMensualDe(nombre, compras, nombresPagos) {
  let total = 0;
  for (const c of compras || []) {
    if (!c || c.borrada || !c.recurrente) continue;
    const exacta = c.tarjeta === nombre;
    const porAlias = !exacta && coincidenNombresTarjeta(c.tarjeta, nombre)
      && !(nombresPagos || []).includes(c.tarjeta);
    if (exacta || porAlias) total += Number(c.cantidad) || 0;
  }
  return redondearCentavos(total);
}
function nuevoIdCompra() {
  return "web-" + Date.now().toString(36) + "-"
    + Math.random().toString(36).slice(2, 10);
}
function esProceso(c) { return !!c && c.tipo === "proceso"; }
const ESTADOS_PROCESO = ["pendiente", "completada", "retornada"];
function estadoProcesoDe(c) {
  return ESTADOS_PROCESO.includes(c && c.estadoProceso)
    ? c.estadoProceso : "pendiente";
}
function crearCompra(datos, opciones) {
  const op = opciones || {};
  const compra = {
    id: op.id || nuevoIdCompra(),
    tarjeta: String(datos.tarjeta || ""),
    cantidad: redondearCentavos(datos.cantidad),
    concepto: String(datos.concepto || ""),
    fecha: String(datos.fecha || ""),
    cuando: op.cuando || Date.now(),
    equipo: op.equipo || "web",
    borrada: false,
    tipo: datos.tipo === "proceso" ? "proceso"
      : datos.recurrente ? "recurrente" : "normal",
  };
  if (compra.tipo === "proceso") {
    // Autocompra/proceso: vive en compras[] para fusionar y
    // sincronizar igual que una compra (mismo id/opId) y cuenta
    // para el minimo de su tarjeta, pero NO suma deuda a Pagos:
    // su op va sin ajustes (igual que la app).
    compra.estadoProceso = ESTADOS_PROCESO.includes(datos.estadoProceso)
      ? datos.estadoProceso : "pendiente";
    compra.origen = String(datos.origen || compra.tarjeta || "");
    compra.destino = String(datos.destino || "");
  }
  return { compra, op: { opId: compra.id, compraId: compra.id,
    clase: "compra", tipo: "crear", cuando: compra.cuando,
    ajustes: compra.tipo === "proceso" ? []
      : [{ tarjeta: compra.tarjeta, delta: compra.cantidad }] } };
}
function editarCompra(anterior, datos, opciones) {
  const op = opciones || {};
  const cuando = op.cuando || Date.now();
  const compra = { ...anterior,
    tarjeta: String(datos.tarjeta != null ? datos.tarjeta : anterior.tarjeta),
    cantidad: redondearCentavos(datos.cantidad != null
      ? datos.cantidad : anterior.cantidad),
    concepto: String(datos.concepto != null
      ? datos.concepto : anterior.concepto || ""),
    fecha: String(datos.fecha != null ? datos.fecha : anterior.fecha || ""),
    cuando, equipo: op.equipo || "web", borrada: false };
  if (datos.tipo != null) compra.tipo = datos.tipo;
  if (esProceso(compra) || datos.tipo === "proceso") {
    compra.tipo = "proceso";
    compra.estadoProceso = ESTADOS_PROCESO.includes(datos.estadoProceso)
      ? datos.estadoProceso : estadoProcesoDe(anterior);
    compra.origen = String(datos.origen != null ? datos.origen
      : anterior.origen || compra.tarjeta || "");
    compra.destino = String(datos.destino != null ? datos.destino
      : anterior.destino || "");
  }
  if (anterior.recurrente) {
    compra.recurrente = true;
    const dia = Number(datos.diaCargo);
    compra.diaCargo = dia >= 1 && dia <= 31
      ? dia : anterior.diaCargo;
    // Asignar tarjeta por primera vez (Totalplay) no suma de
    // golpe ni retroactivo: mesBase se mueve al ultimo cargo ya
    // pasado y el proximo diaCargo es el primero que suma (si se
    // asigna el mismo diaCargo, ese dia si suma). Igual app.
    if (!String(anterior.tarjeta || "").trim()
        && compra.tarjeta.trim() && compra.diaCargo >= 1) {
      const hoy = new Date(cuando);
      let anio = hoy.getFullYear(), mes = hoy.getMonth() + 1;
      if (hoy.getDate() <= compra.diaCargo) {
        mes--; if (mes < 1) { mes = 12; anio--; }
      }
      compra.mesBase = anio + "-" + String(mes).padStart(2, "0");
    }
  }
  // Asignar/quitar la tarjeta de un recurrente no ajusta PAGOS;
  // sin tarjeta no hay fila que sumar ni restar.
  const recurrenteSinTarjeta = anterior.recurrente
    && compra.tarjeta !== anterior.tarjeta
    && (!String(anterior.tarjeta || "").trim()
        || !compra.tarjeta.trim());
  // Proceso antes o despues: Pagos no se mueve (app
  // operacionesParaGuardar); solo cambia su avance del minimo.
  const ajustes = (esProceso(anterior) || esProceso(compra)
      || recurrenteSinTarjeta) ? []
    : compra.tarjeta === anterior.tarjeta
    ? [{ tarjeta: compra.tarjeta,
        delta: redondearCentavos(compra.cantidad
          - (anterior.borrada ? 0 : Number(anterior.cantidad) || 0)) }]
    : [{ tarjeta: anterior.tarjeta,
          delta: anterior.borrada ? 0
            : -redondearCentavos(anterior.cantidad) },
       { tarjeta: compra.tarjeta, delta: compra.cantidad }];
  return { compra, op: { opId: compra.id + ":e" + cuando,
    compraId: compra.id, clase: "compra", tipo: "editar", cuando,
    ajustes: ajustes.filter(a => a.delta !== 0
      && String(a.tarjeta || "").trim()) } };
}
function borrarCompra(anterior, opciones) {
  const op = opciones || {};
  const cuando = op.cuando || Date.now();
  const compra = { ...anterior, cuando, equipo: op.equipo || "web",
    borrada: true };
  return { compra, op: { opId: compra.id + ":x" + cuando,
    compraId: compra.id, clase: "compra", tipo: "borrar", cuando,
    ajustes: anterior.borrada || esProceso(anterior)
        || !String(anterior.tarjeta || "").trim() ? []
      : [{ tarjeta: anterior.tarjeta,
           delta: -redondearCentavos(anterior.cantidad) }] } };
}
// Cambiar el estado de un proceso NO ajusta Pagos: nunca sumo
// deuda; completada/retornada solo marca el estado y sigue
// contando para el minimo. La op sin ajustes, al fusionar contra
// el archivo fresco, da neto cero (contribucion proceso = 0),
// asi nunca suma aunque la app ya lo haya marcado.
function cambiarEstadoProceso(anterior, estado, opciones) {
  const op = opciones || {};
  const cuando = op.cuando || Date.now();
  const compra = { ...anterior, tipo: "proceso",
    estadoProceso: ESTADOS_PROCESO.includes(estado)
      ? estado : estadoProcesoDe(anterior),
    origen: String(anterior.origen || anterior.tarjeta || ""),
    destino: String(anterior.destino || ""),
    cuando, equipo: op.equipo || "web", borrada: false };
  return { compra, op: { opId: compra.id + ":p" + cuando,
    compraId: compra.id, clase: "compra", tipo: "proceso-estado",
    cuando, ajustes: [] } };
}
function esCompraVacia(c) {
  // Un recurrente sin tarjeta asignada (Totalplay) no es vacio.
  return !c || !c.id
    || (!String(c.tarjeta || "").trim() && !c.recurrente
        && !(esProceso(c) && String(c.origen || "").trim()))
    || c.cantidad === null || c.cantidad === undefined
    || c.cantidad === "" || isNaN(Number(c.cantidad));
}
function fusionarCompras(locales, remotas) {
  const porId = new Map();
  for (const fuente of [remotas || [], locales || []]) {
    for (const c of fuente) {
      if (!c || !c.id) continue;
      const actual = porId.get(c.id);
      if (!actual) { porId.set(c.id, { ...c }); continue; }
      if (esCompraVacia(c) && !esCompraVacia(actual)) continue;
      if (!esCompraVacia(c) && esCompraVacia(actual)) {
        porId.set(c.id, { ...c }); continue;
      }
      const cc = c.cuando || 0, ca = actual.cuando || 0;
      if (cc > ca || (cc === ca && c.borrada && !actual.borrada))
        porId.set(c.id, { ...c });
    }
  }
  return [...porId.values()].sort((a, b) =>
    String(a.fecha || "").localeCompare(String(b.fecha || ""))
    || (a.cuando || 0) - (b.cuando || 0));
}
function fusionarAplicadas(locales, remotas) {
  return [...new Set([...(remotas || []), ...(locales || [])]
    .filter(x => typeof x === "string" && x))];
}
// Aporte a la deuda de Pagos: el proceso/autocompra aporta 0
// (cuenta para el minimo, no suma deuda; igual que la app).
function contribucionCompra(c) {
  return !c || c.borrada || esProceso(c)
    ? 0 : redondearCentavos(c.cantidad);
}
/**
 * Plan de guardado de compras contra el archivo fresco.
 * locales/opsPendientes = estado de esta pagina; remotas/
 * aplicadasRemotas = lo que trae el INV_IA_LM recien bajado.
 * Devuelve compras fusionadas, aplicadas fusionadas (con las ops
 * nuevas marcadas), ajustes netos por tarjeta para la celda PAGOS
 * y las ops que se marcan en este guardado. El ajuste neto es
 * contribucion fusionada menos contribucion remota: si la app ya
 * sumo (op marcada) no se suma otra vez; si un cambio local pierde
 * contra uno remoto mas nuevo, su delta no se aplica; si gana,
 * solo se suma la diferencia contra lo que ya estaba en PAGOS.
 */
function planAplicarGenerico(entrada, fusionar, contribucion, monto) {
  const locales = entrada.locales || [];
  const remotas = entrada.remotas || [];
  const aplicadasRemotas = new Set(entrada.aplicadasRemotas || []);
  const aplicadas = new Set(fusionarAplicadas(
    entrada.aplicadasLocales, entrada.aplicadasRemotas));
  const fusionadas = fusionar(locales, remotas);
  const remotaPorId = new Map(remotas.filter(c => c && c.id)
    .map(c => [c.id, c]));
  const opsPorId = new Map();
  for (const op of entrada.opsPendientes || []) {
    if (!op || !op.opId) continue;
    const registroId = op.compraId || String(op.opId).split(":")[0];
    if (!opsPorId.has(registroId)) opsPorId.set(registroId, []);
    opsPorId.get(registroId).push(op);
  }
  const ajustesMap = new Map();
  const sumar = (tarjeta, delta) => {
    if (!tarjeta || !delta) return;
    ajustesMap.set(tarjeta, redondearCentavos(
      (ajustesMap.get(tarjeta) || 0) + delta));
  };
  const opsMarcadas = [];
  const marcar = opId => {
    if (!aplicadas.has(opId)) { aplicadas.add(opId); opsMarcadas.push(opId); }
  };
  for (const registro of fusionadas) {
    const remota = remotaPorId.get(registro.id) || null;
    const todasOps = opsPorId.get(registro.id) || [];
    // Cargo mensual recurrente: suma su delta una sola vez por
    // opId, aunque el registro ya viniera en el archivo sin
    // marcar aplicado (la app lo genero y aun no sumaba). Si el
    // cargo esta borrado, no suma y solo se marca.
    for (const op of todasOps.filter(o => o.tipo === "recurrente")) {
      if (aplicadasRemotas.has(op.opId)) continue;
      if (!registro.borrada)
        for (const a of op.ajustes || []) sumar(a.tarjeta, a.delta);
      marcar(op.opId);
    }
    const ops = todasOps.filter(o => o.tipo !== "recurrente");
    const opsSinAplicar = ops.filter(op => !aplicadasRemotas.has(op.opId));
    if (todasOps.length) {
      if (!ops.length) continue;
      if (opsSinAplicar.length) {
        if (remota) sumar(remota.tarjeta, -contribucion(remota));
        sumar(registro.tarjeta, contribucion(registro));
        for (const op of opsSinAplicar) marcar(op.opId);
      }
      continue;
    }
    // Sin ops locales: si el archivo trae el registro pero su crear
    // o su borrar no estan marcados, esa suma falta en PAGOS.
    if (!aplicadas.has(registro.id)) {
      sumar(registro.tarjeta, contribucion(registro));
      marcar(registro.id);
      if (!registro.borrada) marcar(registro.id + ":e" + (registro.cuando || 0));
      else marcar(registro.id + ":x" + (registro.cuando || 0));
    } else if (registro.borrada
        && !aplicadas.has(registro.id + ":x" + (registro.cuando || 0))) {
      sumar(registro.tarjeta, -monto(registro));
      marcar(registro.id + ":x" + (registro.cuando || 0));
    }
  }
  const idsFusionadas = new Set(fusionadas.map(c => c.id));
  for (const [registroId, ops] of opsPorId)
    if (!idsFusionadas.has(registroId))
      for (const op of ops) marcar(op.opId);
  const ajustes = [...ajustesMap.entries()]
    .filter(([, delta]) => delta !== 0)
    .map(([tarjeta, delta]) => ({ tarjeta, delta }));
  return { registros: fusionadas, aplicadas: [...aplicadas],
    ajustes, opsMarcadas };
}
function planAplicarCompras(entrada) {
  // La semilla recurrente BBVA entra solo si no existe y sus opId
  // ya van aplicados: registrarla no suma a Pagos. Un proceso
  // tampoco: crear/editar/estado/borrar dan ajuste neto cero
  // (contribucion 0) y su opId se marca aplicado sin sumar; si
  // venia de la app sin marcar, se marca igual sin sumar deuda.
  const plan = planAplicarGenerico({
    locales: conSemillaCompras(entrada.comprasLocales),
    remotas: entrada.comprasRemotas,
    aplicadasLocales: fusionarAplicadas(entrada.aplicadasLocales,
      comprasSemillaAplicadas()),
    aplicadasRemotas: entrada.aplicadasRemotas,
    opsPendientes: entrada.opsPendientes,
  }, fusionarCompras, contribucionCompra,
    c => esProceso(c) ? 0 : redondearCentavos(c.cantidad));
  return { compras: plan.registros, comprasAplicadas: plan.aplicadas,
    ajustes: plan.ajustes, opsMarcadas: plan.opsMarcadas };
}
// ---------- MSI por tarjeta (+ semilla MP-3624-F 31-dic-2026) ----------
// En metadatos SINCRONIZACION:
//   msi[]: {id, tarjeta, concepto, total, meses, mensualidad,
//     mesesFaltantes, fecha "yyyy-MM-dd", cuando, equipo, borrada}
//   msiAplicadas[]: opIds ya sumados a PAGOS. Al registrar se suma
//     SOLO la mensualidad del ciclo (no el total), una vez por opId:
//     crear = id · editar = id+":e"+cuando (delta de mensualidad) ·
//     borrar = id+":x"+cuando (resta la mensualidad) + tombstone.
// mesesFaltantes incluye el mes actual (Mes x de y: faltan y-x+1,
// igual que la app); en cero ya no aporta. La mensualidad puede ser
// negativa: el reembolso precargado resta -$17.90.
function contribucionMsi(m) {
  return !m || m.borrada || !(Number(m.mesesFaltantes) > 0)
    ? 0 : redondearCentavos(m.mensualidad);
}
// Semilla MSI Mercado Pago MP-3624-F de su estado 31-dic-2026:
// [fecha, mensualidad, Mes x, de y]. mesesFaltantes = y-x+1 y total
// = mensualidad * y. El 13-nov va al final de la lista del estado
// (despues del 21-jun): es 13-nov-2025, Mes 14 de 15. El reembolso
// del 6-dic resta. 17 MSI suman $3,107.52; menos el reembolso,
// $3,089.62/mes. Id estable por renglon (fecha+cantidad+mes) y
// cuando=0: entra solo si no existe; editarlo/borrarlo gana en la
// fusion y no revive. Sus opId nacen en msiAplicadas SIN sumar a
// Pagos (la deuda MP ya incluia estas mensualidades); editar/borrar
// un precargado solo ajusta el delta contra esa base.
const MSI_SEMILLA_MP = [
  ["2026-12-30", 254.38, 1, 4],
  ["2026-12-24", 281.04, 1, 4],
  ["2026-12-06", -17.90, 1, 1],
  ["2026-12-06", 348.30, 2, 4],
  ["2026-11-29", 94.75, 2, 4],
  ["2026-11-29", 180.25, 2, 4],
  ["2026-11-29", 149.75, 2, 4],
  ["2026-11-16", 159.29, 2, 4],
  ["2026-11-14", 398.74, 2, 4],
  ["2026-11-07", 44.50, 3, 4],
  ["2026-11-02", 142.00, 3, 4],
  ["2026-10-29", 139.97, 3, 4],
  ["2026-10-29", 61.60, 3, 4],
  ["2026-10-19", 176.73, 3, 10],
  ["2026-10-08", 118.50, 4, 4],
  ["2026-09-27", 137.25, 4, 4],
  ["2026-06-21", 229.89, 7, 15],
  ["2025-11-13", 190.58, 14, 15],
];
// Semilla MSI BBVA-5101-F (ciclo 20-dic-2026): solo el ciclo mas
// reciente visible; meses anteriores y capturas traslapadas son
// el mismo MSI un mes antes y no se duplican, el total financiado
// Devlyn $6,598.02 tampoco (mensualidad $367, mes 2 de 18) y los
// pagos Bmovil negativos se excluyen. 12 MSI = $2,036.00/mes; con
// los recurrentes, $4,295.91 pendientes.
// [idSufijo, concepto, mensualidad, Mes x, de y]
const MSI_SEMILLA_BBVA = [
  ["bodega-3400-20de20", "Bodega venta en linea", 34.00, 20, 20],
  ["bodega-5200-20de20", "Bodega venta en linea", 52.00, 20, 20],
  ["bodega-7500-15de20", "Bodega venta en linea", 75.00, 15, 20],
  ["bodega-5100-15de20", "Bodega venta en linea", 51.00, 15, 20],
  ["bodega-5000-15de20", "Bodega venta en linea", 50.00, 15, 20],
  ["bodega-5100-14de20", "Bodega venta en linea", 51.00, 14, 20],
  ["paypal-liverpool-5200-14de18", "PayPal *Liverpool", 52.00, 14, 18],
  ["bodega-7200-13de20", "Bodega venta en linea", 72.00, 13, 20],
  ["chedraui-13000-12de13", "Chedraui tienda en linea", 130.00, 12, 13],
  ["paypal-liverpool-4200-11de18", "PayPal *Liverpool", 42.00, 11, 18],
  ["farmacias-guadalajara-106000-8de13", "Farmacias Guadalajara", 1060.00, 8, 13],
  ["devlyn-36700-2de18", "451 Devlyn Leon cto i", 367.00, 2, 18],
];
function msiSemilla() {
  const bbva = MSI_SEMILLA_BBVA.map(([sufijo, concepto, mensualidad, x, y]) => ({
    id: "semilla-bbva-20261220-" + sufijo,
    tarjeta: "BBVA-5101-F",
    concepto: concepto + " · mes " + x + " de " + y,
    total: redondearCentavos(mensualidad * y),
    meses: y,
    mensualidad: redondearCentavos(mensualidad),
    mesesFaltantes: y - x + 1,
    fecha: "2026-12-20", cuando: 0, equipo: "semilla", borrada: false,
  }));
  // DiDi: Jose confirmo que la captura de $99.00 con pagos 27 ene,
  // 27 feb y 27 mar 2027 es DiDi (3 meses, total $297.00).
  // Klar (captura de Jose): Bodega Aurrera $2,451.00 a 18 MSI el
  // 6-may-2026, mensualidad $136.17, pagadas 7/18, faltan 11.
  const klar = [{
    id: "semilla-klar-20260506-bodega-aurrera-13617-8de18",
    tarjeta: "KLAR-1776-V",
    concepto: "Bodega Aurrera · pagadas 7 de 18, faltan 11",
    total: 2451.00, meses: 18, mensualidad: 136.17, mesesFaltantes: 11,
    fecha: "2026-05-06", cuando: 0, equipo: "semilla", borrada: false,
  }];
  const didi = [{
    id: "semilla-didi-20270127-9900-1de3",
    tarjeta: "DIDI-9974-F",
    concepto: "DiDi · pagos 27 ene, 27 feb y 27 mar 2027",
    total: 297.00, meses: 3, mensualidad: 99.00, mesesFaltantes: 3,
    fecha: "2027-01-27", cuando: 0, equipo: "semilla", borrada: false,
  }];
  return bbva.concat(klar, didi, MSI_SEMILLA_MP.map(([fecha, mensualidad, x, y]) => ({
    id: "semilla-mp-" + fecha.replace(/-/g, "")
      + (mensualidad < 0 ? "-reembolso-" : "-")
      + Math.round(Math.abs(mensualidad) * 100) + "-" + x + "de" + y,
    tarjeta: "MP-3624-F",
    concepto: mensualidad < 0 ? "Mercado Libre · Reembolso"
      : "Mercado Libre",
    total: redondearCentavos(mensualidad * y),
    meses: y,
    mensualidad: redondearCentavos(mensualidad),
    mesesFaltantes: y - x + 1,
    fecha, cuando: 0, equipo: "semilla", borrada: false,
  })));
}
function msiSemillaAplicadas() {
  return msiSemilla().map(m => m.id);
}
// MSI guardados + semilla que falte (editado/borrado gana, no revive).
function conSemillaMsi(guardados) {
  return fusionarMsi(msiSemilla(), guardados || []);
}
function crearMsi(datos, opciones) {
  const op = opciones || {};
  const msi = {
    id: op.id || nuevoIdCompra().replace(/^web-/, "msi-"),
    tarjeta: String(datos.tarjeta || ""),
    concepto: String(datos.concepto || ""),
    total: redondearCentavos(datos.total),
    meses: Math.max(1, Math.round(Number(datos.meses) || 1)),
    mensualidad: redondearCentavos(datos.mensualidad),
    mesesFaltantes: Math.max(0, Math.round(Number(datos.mesesFaltantes) || 0)),
    fecha: String(datos.fecha || ""),
    cuando: op.cuando || Date.now(),
    equipo: op.equipo || "web",
    borrada: false,
  };
  return { msi, op: { opId: msi.id, compraId: msi.id, clase: "msi",
    tipo: "crear", cuando: msi.cuando,
    ajustes: [{ tarjeta: msi.tarjeta, delta: contribucionMsi(msi) }]
      .filter(a => a.delta !== 0) } };
}
function editarMsi(anterior, datos, opciones) {
  const op = opciones || {};
  const cuando = op.cuando || Date.now();
  const msi = { ...anterior,
    tarjeta: String(datos.tarjeta != null ? datos.tarjeta : anterior.tarjeta),
    concepto: String(datos.concepto != null
      ? datos.concepto : anterior.concepto || ""),
    total: redondearCentavos(datos.total != null
      ? datos.total : anterior.total),
    meses: Math.max(1, Math.round(Number(datos.meses != null
      ? datos.meses : anterior.meses) || 1)),
    mensualidad: redondearCentavos(datos.mensualidad != null
      ? datos.mensualidad : anterior.mensualidad),
    mesesFaltantes: Math.max(0, Math.round(Number(
      datos.mesesFaltantes != null
        ? datos.mesesFaltantes : anterior.mesesFaltantes) || 0)),
    fecha: String(datos.fecha != null ? datos.fecha : anterior.fecha || ""),
    cuando, equipo: op.equipo || "web", borrada: false };
  const ajustes = msi.tarjeta === anterior.tarjeta
    ? [{ tarjeta: msi.tarjeta, delta: redondearCentavos(
        contribucionMsi(msi) - contribucionMsi(anterior)) }]
    : [{ tarjeta: anterior.tarjeta, delta: -contribucionMsi(anterior) },
       { tarjeta: msi.tarjeta, delta: contribucionMsi(msi) }];
  return { msi, op: { opId: msi.id + ":e" + cuando, compraId: msi.id,
    clase: "msi", tipo: "editar", cuando,
    ajustes: ajustes.filter(a => a.delta !== 0) } };
}
function borrarMsi(anterior, opciones) {
  const op = opciones || {};
  const cuando = op.cuando || Date.now();
  const msi = { ...anterior, cuando, equipo: op.equipo || "web",
    borrada: true };
  return { msi, op: { opId: msi.id + ":x" + cuando, compraId: msi.id,
    clase: "msi", tipo: "borrar", cuando,
    ajustes: contribucionMsi(anterior)
      ? [{ tarjeta: anterior.tarjeta, delta: -contribucionMsi(anterior) }]
      : [] } };
}
function esMsiVacio(m) {
  return !m || !m.id || !String(m.tarjeta || "").trim()
    || m.mensualidad === null || m.mensualidad === undefined
    || m.mensualidad === "" || isNaN(Number(m.mensualidad));
}
function fusionarMsi(locales, remotos) {
  const porId = new Map();
  for (const fuente of [remotos || [], locales || []]) {
    for (const m of fuente) {
      if (!m || !m.id) continue;
      const actual = porId.get(m.id);
      if (!actual) { porId.set(m.id, { ...m }); continue; }
      if (esMsiVacio(m) && !esMsiVacio(actual)) continue;
      if (!esMsiVacio(m) && esMsiVacio(actual)) {
        porId.set(m.id, { ...m }); continue;
      }
      const cm = m.cuando || 0, ca = actual.cuando || 0;
      if (cm > ca || (cm === ca && m.borrada && !actual.borrada))
        porId.set(m.id, { ...m });
    }
  }
  return [...porId.values()].sort((a, b) =>
    String(a.fecha || "").localeCompare(String(b.fecha || ""))
    || (a.cuando || 0) - (b.cuando || 0));
}
function planAplicarMsi(entrada) {
  // Las semillas MP/BBVA/DiDi entran solo si no existen y sus opId ya van
  // aplicados: registrarla no suma a Pagos (la deuda ya la incluia);
  // editar/borrar un precargado llega como op y solo va su delta.
  const plan = planAplicarGenerico({
    locales: conSemillaMsi(entrada.msiLocales),
    remotas: entrada.msiRemotas,
    aplicadasLocales: fusionarAplicadas(entrada.aplicadasLocales,
      msiSemillaAplicadas()),
    aplicadasRemotas: entrada.aplicadasRemotas,
    opsPendientes: entrada.opsPendientes,
  }, fusionarMsi, contribucionMsi, m => redondearCentavos(m.mensualidad));
  return { msi: plan.registros, msiAplicadas: plan.aplicadas,
    ajustes: plan.ajustes, opsMarcadas: plan.opsMarcadas };
}
function totalMsiDe(nombre, listaMsi, nombresPagos) {
  let total = 0;
  for (const m of listaMsi || []) {
    if (!m || m.borrada) continue;
    const exacta = m.tarjeta === nombre;
    const porAlias = !exacta && coincidenNombresTarjeta(m.tarjeta, nombre)
      && !(nombresPagos || []).includes(m.tarjeta);
    if (exacta || porAlias) total += contribucionMsi(m);
  }
  return redondearCentavos(total);
}
// Pago pendiente mensual: mensualidades MSI + recurrentes.
function totalPendienteMensualDe(nombre, compras, listaMsi, nombresPagos) {
  return redondearCentavos(
    totalMsiDe(nombre, listaMsi, nombresPagos)
    + totalRecurrenteMensualDe(nombre, compras, nombresPagos));
}

// Ultimas compras agregadas: normales, recurrentes, procesos y MSI
// en una sola lista, ultimas 5 por agregado (cuando se agrego; las
// semillas con cuando=0 se ordenan por su fecha). Cada renglon trae
// tarjeta/concepto/cantidad/fecha/tipo; el MSI trae mensualidad y
// meses, el proceso su estado y origen/destino.
function ultimasCompras(compras, listaMsi, limite) {
  // Semillas cuando=0: son lo mas viejo agregado; entre ellas
  // desempata la fecha. Una fecha futura (primer pago MSI) no
  // finge ser recien agregada.
  const agregadoDe = x => x.cuando || 0;
  const deCompras = (compras || []).filter(c => c && !c.borrada)
    .map(c => ({
      id: c.id, tarjeta: c.tarjeta || "", concepto: c.concepto || "",
      cantidad: redondearCentavos(c.cantidad), fecha: c.fecha || "",
      cuando: c.cuando || 0, agregado: agregadoDe(c),
      tipo: esProceso(c) ? "proceso"
        : (c.recurrente || c.recurrenteDe) ? "recurrente" : "normal",
      recurrente: !!c.recurrente, diaCargo: c.diaCargo || null,
      estadoProceso: esProceso(c) ? estadoProcesoDe(c) : null,
      origen: c.origen || "", destino: c.destino || "",
    }));
  const deMsi = (listaMsi || []).filter(m => m && !m.borrada)
    .map(m => ({
      id: m.id, tarjeta: m.tarjeta || "", concepto: m.concepto || "",
      cantidad: redondearCentavos(m.mensualidad),
      mensualidad: redondearCentavos(m.mensualidad),
      total: redondearCentavos(m.total), meses: m.meses,
      mesesFaltantes: m.mesesFaltantes, fecha: m.fecha || "",
      cuando: m.cuando || 0, agregado: agregadoDe(m), tipo: "msi",
    }));
  return deCompras.concat(deMsi).sort((a, b) =>
    b.agregado - a.agregado
    || String(b.fecha).localeCompare(String(a.fecha))
    || String(b.id).localeCompare(String(a.id)))
    .slice(0, limite || 5);
}
// Resumen con normales y MSI separados (no se mezclan): normales
// sin plantilla recurrente ni procesos, recurrentes como
// mensualidad de plantilla, procesos aparte con su estado
// (cuentan para el minimo, no suman deuda ni normales) y MSI su
// mensualidad.
function resumenComprasMsi(compras, listaMsi) {
  const r = { normales: { cantidad: 0, conteo: 0 },
    recurrentes: { cantidad: 0, conteo: 0 },
    procesos: { cantidad: 0, conteo: 0, pendientes: 0,
      completadas: 0, retornadas: 0 },
    msi: { mensualidad: 0, conteo: 0, total: 0 } };
  for (const c of compras || []) {
    if (!c || c.borrada) continue;
    if (esProceso(c)) {
      r.procesos.cantidad += Number(c.cantidad) || 0;
      r.procesos.conteo++;
      r.procesos[estadoProcesoDe(c) === "completada" ? "completadas"
        : estadoProcesoDe(c) === "retornada" ? "retornadas"
        : "pendientes"]++;
    } else if (c.recurrente) {
      r.recurrentes.cantidad += Number(c.cantidad) || 0;
      r.recurrentes.conteo++;
    } else {
      r.normales.cantidad += Number(c.cantidad) || 0;
      r.normales.conteo++;
    }
  }
  for (const m of listaMsi || []) {
    if (!m || m.borrada) continue;
    r.msi.conteo++;
    r.msi.mensualidad += contribucionMsi(m);
    r.msi.total += Number(m.total) || 0;
  }
  r.normales.cantidad = redondearCentavos(r.normales.cantidad);
  r.recurrentes.cantidad = redondearCentavos(r.recurrentes.cantidad);
  r.procesos.cantidad = redondearCentavos(r.procesos.cantidad);
  r.msi.mensualidad = redondearCentavos(r.msi.mensualidad);
  r.msi.total = redondearCentavos(r.msi.total);
  return r;
}

// ---------- Buscar alternativas (Inicio) ----------
// Con la cantidad que Jose pone, sus PAGOS/SUELDO del libro y los
// catalogos: PRIORIDAD COBERTURA. Primero se reserva a la vista lo
// que vence antes de que entren los sueldos; solo lo libre puede ir
// a plazo o a GBM. Da 3 opciones semaforo: verde la mejor, amarillo
// la media (GBM fraccion extranjera si hay libre) y rojo la tercera.
// Fuentes que el dio: Mifel 10, Klar DepGar 13, OpenBank 13; Mifel
// y OpenBank se confirman contra catalogo.json en la vista, Klar
// DepGar no esta en el catalogo y va marcado como su dato. Nada se
// inventa: ingreso o saldo no localizado llega en faltantes, el
// rendimiento de una accion GBM no se estima y una vigencia ya
// vencida segun su texto no entra a las opciones.
const FUENTES_ALTERNATIVAS = [
  { nombre: "Mifel", producto: "Cuenta Digital/Evoluciona a la vista",
    tipo: "BANCO", tasa: 10, tope: 500000, excedente: 0, plazoDias: 0,
    minimo: 0, requiereCondicion: false,
    condiciones: "Promo vig. al 31-ene-2027 (catalogo.json).",
    vigencia: "promo vig. al 31-ene-2027", verificado: "25-dic-2026",
    origenDato: "catalogo.json", esFuenteJose: true },
  { nombre: "Klar DepGar", producto: "Depósito Garantizado",
    tipo: "SOFIPO", tasa: 13, tope: 200000, excedente: null, plazoDias: 0,
    minimo: 0, requiereCondicion: false,
    condiciones: "Tope $200,000: dato de Jose.", vigencia: "", verificado: "",
    origenDato: "dato de Jose (no está en catalogo.json)",
    esFuenteJose: true },
  { nombre: "OpenBank", producto: "Apartados Open",
    tipo: "BANCO", tasa: 13, tope: 30000, excedente: 6.4, plazoDias: 0,
    minimo: 0.01, requiereCondicion: true,
    condiciones: "1 compra/pago/recarga al mes; sin compra: 6.4% (catalogo.json).",
    vigencia: "vig. al 2-jun-2027", verificado: "25-dic-2026",
    origenDato: "catalogo.json", esFuenteJose: true },
];
// GBM empresa de alto valor por accion / fraccion extranjera.
// Datos de la web oficial de GBM consultada el 1-ene-2027 y del
// catalogo local; sin precio de una empresa concreta en ninguna de
// las dos fuentes no se nombra una como recomendada ni se estima
// rendimiento: la fraccion permite entrar por monto a una accion
// cara de NYSE/Nasdaq, pero su precio sube y baja igual que la
// accion completa y va en dolares.
const GBM_ALTERNATIVA = {
  nombre: "GBM Trading USA",
  producto: "Fracción de acción extranjera de alto valor por acción (NYSE/Nasdaq, la empresa que elijas en la app)",
  tipo: "CASA_BOLSA",
  minimoTexto: "desde $1 USD (sitio oficial GBM)",
  minimoMxnReferencia: 100,
  condiciones: "Cuenta en dólares; títulos completos o fraccionados de NYSE/Nasdaq y ADRs. Sin precio ni rendimiento en el catálogo: no se estima ganancia.",
  costos: "Comisión Trading USA no publicada en la FAQ oficial consultada; comparadores de dic-2026 dicen 0.25% por compra/venta y difieren en el IVA: confirma el total en la orden antes de operar. Smart Cash Dólares: 1.5% anual + IVA si dejas dólares estacionados (FAQ oficial). Trading MX/SIC en pesos, título completo: corretaje 0.25% hasta $1,000,000 operado en promedio de 3 meses (FAQ oficial; confirma IVA/total en la orden).",
  vigencia: "web oficial consultada el 1-ene-2027",
  verificado: "1-ene-2027 (web oficial GBM)",
  origenDato: "gbm.com/trading y gbm.com/faqs (consulta 1-ene-2027); Smart Cash/GBMGUBL en catalogo.json 28-dic-2026",
  url: "https://gbm.com/trading",
};
const MESES_ALT = { ene: 1, enero: 1, feb: 2, febrero: 2, mar: 3,
  marzo: 3, abr: 4, abril: 4, may: 5, mayo: 5, jun: 6, junio: 6,
  jul: 7, julio: 7, ago: 8, agosto: 8, sep: 9, sept: 9,
  septiembre: 9, oct: 10, octubre: 10, nov: 11, noviembre: 11,
  dic: 12, diciembre: 12 };
// ¿La vigencia escrita ya vencio a hoyIso? Solo cuando el texto trae
// una fecha de fin clara (al/hasta/a/rango/mes de promo). «Desde X
// sin fecha de fin», «subasta el...» o «captura el...» no vencen por
// esa fecha: se muestran tal cual y se confirman en la app.
function vigenciaVencidaAlt(vigencia, hoyIso) {
  const texto = String(vigencia || "").toLowerCase();
  if (!texto || /sin fecha de fin|sin fecha.*publicada|fin por consultar/.test(texto))
    return false;
  if (/captura|subasta|tasa mostrada|calculad/.test(texto)
      && !/al \d|hasta|terminos|términos/.test(texto)) return false;
  const fechas = [];
  const rxDia = /(\d{1,2})[- ]?(ene|feb|mar|abr|may|jun|jul|ago|sep|sept|oct|nov|dic)[a-z]*[- ](\d{4})/g;
  let m;
  while ((m = rxDia.exec(texto)))
    fechas.push(m[3] + "-" + String(MESES_ALT[m[2]]).padStart(2, "0")
      + "-" + String(+m[1]).padStart(2, "0"));
  const rxIso = /(\d{4})-(\d{2})-(\d{2})/g;
  while ((m = rxIso.exec(texto))) fechas.push(m[0]);
  if (!fechas.length) {
    // «promo dic-2026» / «Diciembre 2026»: vence al fin de ese mes.
    const mm = texto.match(/(ene|feb|mar|abr|may|jun|jul|ago|sep|sept|oct|nov|dic)[a-z]*[- ](\d{4})/);
    if (mm && /promo|vig|diciembre|enero/.test(texto)) {
      const ultimo = new Date(Date.UTC(+mm[2], MESES_ALT[mm[1]], 0))
        .getUTCDate();
      fechas.push(mm[2] + "-" + String(MESES_ALT[mm[1]]).padStart(2, "0")
        + "-" + ultimo);
    }
  }
  if (!fechas.length) return false;
  if (/^desde/.test(texto.trim()) && !/al \d|hasta/.test(texto))
    return false;
  const fin = fechas.sort()[fechas.length - 1];
  return fin < hoyIso;
}
function isoDeFechaUtc(d) {
  return d.getUTCFullYear() + "-"
    + String(d.getUTCMonth() + 1).padStart(2, "0") + "-"
    + String(d.getUTCDate()).padStart(2, "0");
}
function eventosIngresos(ingresos, hoyIso, dias) {
  const hoy = new Date(hoyIso + "T12:00:00Z");
  const fin = new Date(hoy.getTime() + (dias || 62) * 86400000);
  const eventos = [];
  for (const ing of ingresos || []) {
    if (!(Number(ing.monto) > 0)) continue;
    for (let k = 0; k < 4; k++) {
      const anio = hoy.getUTCFullYear(), mes = hoy.getUTCMonth() + k;
      const ultimo = new Date(Date.UTC(anio, mes + 1, 0)).getUTCDate();
      const diasPago = ing.periodicidad === "quincenal"
        ? [15, ultimo] : [Math.min(Number(ing.dia) || 30, ultimo)];
      for (const dia of diasPago) {
        const f = new Date(Date.UTC(anio, mes, dia));
        if (f >= new Date(Date.UTC(hoy.getUTCFullYear(),
              hoy.getUTCMonth(), hoy.getUTCDate())) && f <= fin)
          eventos.push({ nombre: ing.nombre,
            monto: redondearCentavos(ing.monto),
            fecha: isoDeFechaUtc(f),
            periodicidad: ing.periodicidad || "mensual" });
      }
    }
  }
  return eventos.sort((a, b) => a.fecha.localeCompare(b.fecha));
}
function tasaEfectivaAlt(monto, p) {
  if (p.tope && monto > p.tope) {
    const exc = p.excedente !== null && p.excedente !== undefined
      ? p.excedente : 0;
    return (p.tasa * p.tope + exc * (monto - p.tope)) / monto;
  }
  return p.tasa;
}
function gananciaDiasAlt(monto, p, dias) {
  // Aprox., neta con ISR provisional 0.90% anual, igual que
  // calcularOpciones de la vista. Solo para tasas conocidas.
  return redondearCentavos(monto * tasaEfectivaAlt(monto, p) / 100
    * dias / 365 - monto * 0.009 * dias / 365);
}
function ganancia30Alt(monto, p) { return gananciaDiasAlt(monto, p, 30); }
function claveProductoAlt(p) {
  return normalizarTexto(p.nombre) + "|" + normalizarTexto(p.producto)
    + "|" + p.tasa + "|" + (p.plazoDias || 0);
}
// Clave unica por institucion con alias de Jose (ML=Mercado Pago,
// KLARK DepGar, guala=Uala...). Saldo real ya invertido por clave.
function claveInstitucionAlt(nombre) {
  const n = normalizarTexto(nombre || "");
  if (n === "ml" || n.includes("mercado pago")
      || n.includes("mercado libre")) return "mercado-pago";
  if (n.includes("didi") || n.includes("di di")) return "didi";
  if ((n.includes("klar") || n.includes("klark"))
      && (n.includes("depgar") || n.includes("dep gar")
          || n.includes("garantia"))) return "klar-depgar";
  if (n.includes("klar") || n.includes("klark")) return "klar";
  if (n.includes("uala") || n.includes("guala")) return "uala";
  if (n.includes("openbank") || n.includes("open bank"))
    return "openbank";
  if (n.includes("plata af")) return "plata-af";
  if (n.includes("plata")) return "plata";
  if (n.includes("revolut")) return "revolut";
  if (n.includes("mifel")) return "mifel";
  if (n.includes("finsus")) return "finsus";
  if (n.includes("stori")) return "stori";
  if (n === "nu" || n.startsWith("nu ")) return "nu";
  if (n.includes("gbm")) return "gbm";
  if (n.includes("cetes")) return "cetes";
  if (n.includes("hey")) return "hey";
  return n.split(" ")[0] || n;
}
function buscarAlternativas(entrada) {
  const e = entrada || {};
  const cantidad = redondearCentavos(e.cantidad);
  const hoyIso = e.hoyIso || isoDeFechaLocal(new Date());
  const eventos = eventosIngresos(e.ingresos, hoyIso, 62);
  const ingresosHasta = fecha => redondearCentavos(eventos
    .filter(x => x.fecha <= fecha)
    .reduce((a, x) => a + x.monto, 0));
  let acumulado = 0, faltaMaxima = 0;
  const cobertura = (e.pagos || [])
    .filter(p => p && Number(p.monto) > 0 && p.fecha)
    .map(p => ({ nombre: p.nombre || "",
      monto: redondearCentavos(p.monto), fecha: p.fecha,
      corte: p.corte || null,
      montoBase: p.montoBase !== undefined && p.montoBase !== null
        ? redondearCentavos(p.montoBase) : null,
      arrastrado: redondearCentavos(p.arrastrado || 0),
      gastado: p.gastado !== undefined && p.gastado !== null
        ? redondearCentavos(p.gastado) : null,
      minimo: p.minimo ? redondearCentavos(p.minimo) : 0,
      faltaMinimo: p.faltaMinimo ? redondearCentavos(p.faltaMinimo) : 0,
      fechaEfectiva: p.fecha < hoyIso ? hoyIso : p.fecha,
      vencido: p.fecha < hoyIso }))
    .sort((a, b) => a.fechaEfectiva.localeCompare(b.fechaEfectiva))
    .map(p => {
      acumulado = redondearCentavos(acumulado + p.monto);
      const ingresos = ingresosHasta(p.fechaEfectiva);
      const falta = Math.max(0, redondearCentavos(acumulado - ingresos));
      if (falta > faltaMaxima) faltaMaxima = falta;
      return { ...p, acumulado, ingresosHasta: ingresos, falta,
        faltaTrasCantidad: Math.max(0,
          redondearCentavos(falta - cantidad)),
        cubierto: falta === 0 };
    });
  const reserva = Math.min(cantidad, faltaMaxima);
  const libre = redondearCentavos(cantidad - reserva);
  const faltaTrasCantidad = Math.max(0,
    redondearCentavos(faltaMaxima - cantidad));
  // Compromisos: por vencer y arrastrado ya van DENTRO del monto de
  // PAGOS (montoBase + delta pendiente); gastos/MSI/recurrentes se
  // muestran pero no se suman otra vez a la reserva.
  const diasEntre = iso => Math.round(
    (Date.parse(iso + "T12:00:00Z") - Date.parse(hoyIso + "T12:00:00Z"))
    / 86400000);
  const sumaSi = fn => redondearCentavos(cobertura
    .filter(fn).reduce((a, x) => a + x.monto, 0));
  const gastosIn = e.gastos || {};
  const compromisos = {
    porVencer: {
      vencidos: sumaSi(x => x.vencido),
      en7Dias: sumaSi(x => !x.vencido && diasEntre(x.fecha) <= 7),
      en30Dias: sumaSi(x => !x.vencido && diasEntre(x.fecha) <= 30),
      total: sumaSi(() => true),
      conteo: cobertura.length,
    },
    arrastrado: redondearCentavos(cobertura
      .reduce((a, x) => a + x.arrastrado, 0)),
    arrastradosConteo: cobertura.filter(x => x.arrastrado !== 0).length,
    gastos: {
      gastadoMinimos: redondearCentavos(gastosIn.gastadoMinimos || 0),
      metaMinimos: redondearCentavos(gastosIn.metaMinimos || 0),
      faltaMinimos: redondearCentavos(gastosIn.faltaMinimos || 0),
      normales: redondearCentavos(gastosIn.normales || 0),
      recurrentesMes: redondearCentavos(gastosIn.recurrentesMes || 0),
      msiMensualidad: redondearCentavos(gastosIn.msiMensualidad || 0),
      msiTotal: redondearCentavos(gastosIn.msiTotal || 0),
      procesosPendientes: gastosIn.procesosPendientes || 0,
    },
    nota: "El arrastrado (delta pendiente) ya va dentro del monto de PAGOS y los MSI/recurrentes ya se suman a Pagos: se muestran para comparar, no se cuentan dos veces en la reserva.",
  };
  const fuentes = (e.fuentes && e.fuentes.length
    ? e.fuentes : FUENTES_ALTERNATIVAS).map(f => ({ ...f }));
  const deCatalogo = [];
  for (const inst of (e.catalogo && e.catalogo.instituciones) || [])
    for (const prod of inst.productos || []) {
      if (prod.tasa === null || prod.tasa === undefined) continue;
      deCatalogo.push({ nombre: inst.nombre, producto: prod.nombre,
        tipo: inst.tipo || "", tasa: prod.tasa,
        tope: prod.tope || null, excedente: prod.excedente,
        plazoDias: prod.plazoDias || 0, minimo: prod.minimo || 0,
        gat: prod.gat !== undefined ? prod.gat : null,
        liquidez: prod.liquidez || "",
        requiereCondicion: !!prod.requiereCondicion,
        condiciones: prod.condiciones || "",
        vigencia: prod.vigencia || "",
        verificado: inst.verificado || "",
        proteccion: inst.proteccion || "",
        nicap: inst.nicap !== undefined ? inst.nicap : null,
        nicapCat: inst.nicapCat || "", nicapCorte: inst.nicapCorte || "",
        origenDato: "catalogo.json" });
    }
  // Sin duplicar: la fuente de Jose manda sobre su gemela del
  // catalogo (Mifel/OpenBank); Klar DepGar no tiene gemela.
  const clavesFuente = new Set(fuentes.map(f =>
    normalizarTexto(f.nombre.replace(/ DepGar$/, "")) + "|" + f.tasa
    + "|" + (f.plazoDias || 0)));
  const pool = fuentes.concat(deCatalogo.filter(p => {
    const base = normalizarTexto(p.nombre).split(" ")[0];
    return ![...clavesFuente].some(c => c.startsWith(base + "|")
      && c.endsWith("|" + p.tasa + "|" + (p.plazoDias || 0)));
  })).map(p => {
    const clave = claveInstitucionAlt(p.nombre);
    const reg = (e.saldos || {})[clave];
    const yaTienes = reg && reg.saldo !== null
      && reg.saldo !== undefined ? redondearCentavos(reg.saldo) : null;
    const libreEspacio = p.tope
      ? Math.max(0, redondearCentavos(p.tope
          - (yaTienes === null ? 0 : yaTienes))) : null;
    return { ...p, clave, yaTienes, libreEspacio,
      llena: libreEspacio !== null && libreEspacio <= 0.01
        && yaTienes !== null,
      vencida: vigenciaVencidaAlt(p.vigencia, hoyIso) };
  });
  const llenas = [];
  { const vistas = new Set();
    for (const p of pool) if (p.llena && !vistas.has(p.clave)) {
      vistas.add(p.clave);
      llenas.push({ nombre: p.nombre, clave: p.clave,
        yaTienes: p.yaTienes, tope: p.tope, libre: 0 });
    } }
  const evaluar = (monto, p) => ({ ...p,
    monto: redondearCentavos(p.libreEspacio !== null
      && p.libreEspacio !== undefined
      ? Math.min(monto, p.libreEspacio) : monto),
    tasaEfectiva: Math.round(tasaEfectivaAlt(monto, p) * 100) / 100,
    ganancia30: ganancia30Alt(p.libreEspacio !== null
      && p.libreEspacio !== undefined
      ? Math.min(monto, p.libreEspacio) : monto, p),
    gananciaPlazo: p.plazoDias ? gananciaDiasAlt(
      p.libreEspacio !== null && p.libreEspacio !== undefined
        ? Math.min(monto, p.libreEspacio) : monto, p, p.plazoDias)
      : null });
  // Orden de recomendacion: primero sin costo/condicion por cumplir
  // (o fuente ya suya) y plazo corto; dentro de eso, mayor ganancia.
  // Una promo con membresia/gasto no gana solo por su tasa bruta.
  const nivelAlt = p => {
    const conCondicion = p.requiereCondicion && !p.esFuenteJose;
    const plazoLargo = (p.plazoDias || 0) > 180;
    return (conCondicion ? 1 : 0) + (plazoLargo ? 1 : 0);
  };
  const ordenarAlt = lista => lista.sort((a, b) =>
    nivelAlt(a) - nivelAlt(b) || b.tasaEfectiva - a.tasaEfectiva
    || b.ganancia30 - a.ganancia30
    || (a.plazoDias || 0) - (b.plazoDias || 0));
  const candidatos = (monto, filtro) => ordenarAlt(pool
    .filter(p => monto > 0 && !p.vencida && !p.llena
      && !(p.minimo && Math.min(monto,
        p.libreEspacio === null || p.libreEspacio === undefined
          ? monto : p.libreEspacio) < p.minimo) && filtro(p))
    .map(p => evaluar(monto, p)));
  // Reparte SOLO hasta el espacio libre de cada tope; la llena
  // (DiDi/Mercado Pago/DepGar/OpenBank/Uala al maximo) no entra
  // y el resto pasa a la siguiente opcion.
  const asignarAlt = (monto, filtro, excluir) => {
    const partes = [];
    let restante = redondearCentavos(monto);
    const usadas = new Set(excluir || []);
    for (const c of candidatos(monto, filtro)) {
      if (restante <= 0.01) break;
      if (usadas.has(c.clave)) continue;
      const mete = redondearCentavos(Math.min(restante, c.monto));
      if (mete <= 0.01) continue;
      partes.push({ ...evaluar(mete, c), monto: mete });
      usadas.add(c.clave);
      restante = redondearCentavos(restante - mete);
    }
    return { partes, restante };
  };
  const mejorDe = (monto, filtro, excluir) => candidatos(monto, filtro)
    .find(p => !excluir || !excluir.has(claveProductoAlt(p))) || null;
  const partesReserva = () => asignarAlt(reserva,
    p => !p.plazoDias).partes
    .map(v => ({ uso: "reserva para pagos (a la vista)", ...v }));
  const parteReserva = () => partesReserva()[0] || null;
  const armarOpcion = (nivel, titulo, motivo, partes) => ({
    nivel, titulo, motivo, partes,
    ganancia30: redondearCentavos(partes
      .reduce((a, x) => a + (x.ganancia30 || 0), 0)),
    gananciaConocida30: redondearCentavos(partes
      .reduce((a, x) => a + (x.ganancia30 || 0), 0)),
    tieneVariable: partes.some(x => x.variable),
    cobertura: { reserva, libre, faltaTrasCantidad,
      cubrePagos: faltaTrasCantidad === 0 },
  });
  const opciones = [];
  if (cantidad > 0) {
    const usados = new Set();
    // VERDE: cobertura + libre a la mejor tasa conocida (vista o
    // plazo corto, sin condicion por cumplir primero).
    const partesVerde = partesReserva();
    for (const v of partesVerde) usados.add(v.clave);
    if (libre > 0) {
      for (const g of asignarAlt(libre, () => true).partes) {
        partesVerde.push({ uso: "libre", ...g });
        usados.add(g.clave);
      }
    }
    if (!partesVerde.length) {
      for (const v of asignarAlt(cantidad, p => !p.plazoDias).partes)
        partesVerde.push({ uso: "todo a la vista", ...v });
    }
    opciones.push(armarOpcion("verde",
      reserva > 0 && libre > 0
        ? "Cobertura primero + libre a la mejor tasa conocida"
        : reserva > 0 ? "Todo en reserva a la vista (cobertura)"
        : "Libre a la mejor tasa conocida del catálogo",
      "Reserva lo que vence antes de tus sueldos y lo libre va a la mejor tasa conocida sin condición por cumplir primero.",
      partesVerde));
    // AMARILLO: cobertura + libre a GBM fraccion extranjera. Sin
    // libre (todo es reserva) o libre muy chico, segunda a la vista:
    // la cobertura manda sobre la bolsa.
    const partesAmarillo = partesReserva();
    let tituloAmarillo, motivoAmarillo;
    if (libre >= GBM_ALTERNATIVA.minimoMxnReferencia) {
      partesAmarillo.push({ uso: "libre en bolsa (variable)",
        ...GBM_ALTERNATIVA, monto: libre, tasa: null,
        tasaEfectiva: null, ganancia30: null, gananciaPlazo: null,
        plazoDias: 0, variable: true, vencida: false });
      tituloAmarillo = "Cobertura + libre en GBM: fracción extranjera";
      motivoAmarillo = "Media: puede ganar más o bajar; rendimiento no estimado y en dólares. Solo con lo libre, nunca con la reserva.";
    } else {
      partesAmarillo.length = 0;
      for (const segunda of asignarAlt(
          reserva > 0 ? reserva : cantidad,
          p => !p.plazoDias, usados).partes) {
        partesAmarillo.push({
          uso: reserva > 0 ? "reserva para pagos (a la vista)"
            : "todo a la vista", ...segunda });
        usados.add(segunda.clave);
      }
      if (reserva > 0 && libre > 0) {
        for (const libreVista of asignarAlt(libre,
            p => !p.plazoDias).partes)
          partesAmarillo.push(
            { uso: "libre a la vista", ...libreVista });
      }
      tituloAmarillo = libre > 0
        ? "Cobertura a la vista (libre muy chico para GBM)"
        : "Cobertura a la vista, segunda opción";
      motivoAmarillo = libre > 0
        ? "Lo libre no llega a la referencia de $100 MXN para GBM Trading USA; queda a la vista."
        : "Todo es reserva para pagos: GBM no entra sin romper la cobertura.";
    }
    opciones.push(armarOpcion("amarillo", tituloAmarillo,
      motivoAmarillo, partesAmarillo));
    // ROJO: tercera. Con libre, plazo largo de mayor tasa conocida
    // (amarra el dinero); sin plazo largo distinto, todo a la vista.
    const partesRojo = partesReserva();
    let tituloRojo, motivoRojo;
    const plazoLargoPartes = libre > 0
      ? asignarAlt(libre, p => (p.plazoDias || 0) > 180,
          usados).partes : [];
    if (plazoLargoPartes.length) {
      for (const plazoLargo of plazoLargoPartes)
        partesRojo.push({ uso: "libre a plazo largo", ...plazoLargo });
      tituloRojo = "Cobertura + libre a plazo largo";
      motivoRojo = "Tercera: tasa conocida, pero el libre queda amarrado al plazo; si surge un pago, no está a la vista.";
    } else {
      partesRojo.length = 0;
      let terceras = asignarAlt(cantidad, p => !p.plazoDias,
        usados).partes;
      if (!terceras.length)
        terceras = asignarAlt(cantidad, p => !p.plazoDias).partes;
      for (const tercera of terceras)
        partesRojo.push({ uso: "todo a la vista", ...tercera });
      tituloRojo = "Todo a la vista (liquidez total)";
      motivoRojo = "Tercera: liquidez total para cualquier pago, pero rinde menos que la verde.";
    }
    opciones.push(armarOpcion("rojo", tituloRojo, motivoRojo, partesRojo));
    opciones.forEach((o, i) => { o.puesto = i + 1; o.mejor = i === 0; });
  }
  // Comparativa por categoria con el monto libre (o la cantidad si
  // todo es reserva): mejor a la vista y mejor a plazo, con fecha,
  // vigencia y costos/condiciones tal cual el catalogo.
  const montoComparar = libre > 0 ? libre : cantidad;
  const mejorCategoria = (tipo, esPlazo) => {
    const lista = pool.filter(p => p.tipo === tipo && !p.llena
      && (esPlazo ? (p.plazoDias || 0) > 0 : !(p.plazoDias || 0))
      && montoComparar > 0 && !(p.minimo && Math.min(montoComparar,
        p.libreEspacio === null || p.libreEspacio === undefined
          ? montoComparar : p.libreEspacio) < p.minimo))
      .map(p => evaluar(montoComparar, p))
      .sort((a, b) => (a.vencida ? 1 : 0) - (b.vencida ? 1 : 0)
        || b.ganancia30 - a.ganancia30);
    return lista[0] || null;
  };
  const notaSofom = ((e.catalogo && e.catalogo.instituciones) || [])
    .find(i => i.tipo === "SOFOM");
  const categorias = [
    ["SOFIPO", "SOFIPOs"], ["BANCO", "Bancos"], ["IFPE", "Fintech/IFPE"],
    ["GOBIERNO", "Gobierno (CETES)"], ["CASA_BOLSA", "Casas de bolsa"],
    ["SOFOM", "SOFOM / antes SOFOLES"],
  ].map(([tipo, etiqueta]) => ({ tipo, etiqueta,
    vista: mejorCategoria(tipo, false),
    plazo: mejorCategoria(tipo, true),
    nota: tipo === "SOFOM" && notaSofom
      ? (notaSofom.nota || notaSofom.proteccion || "")
      : tipo === "CASA_BOLSA"
        ? "Smart Cash/fondo de deuda del catálogo; la fracción de acción extranjera va en la opción amarilla, sin rendimiento estimado."
        : "" }));
  const gbmCatalogo = pool.filter(p => !p.llena
    && p.tipo === "CASA_BOLSA"
    && normalizarTexto(p.nombre) === "gbm")
    .map(p => evaluar(montoComparar || cantidad, p));
  // Tarjetas: cashback/promos/MSI no son rendimiento de la cantidad;
  // solo convienen en gasto que ya ibas a hacer (y para minimos).
  const tarjetasIn = (e.tarjetasCatalogo
    && e.tarjetasCatalogo.tarjetas) || [];
  const catDe = t => {
    const m = String(t.cat_texto || "").match(/([\d.]+)\s*%/);
    return m ? Number(m[1]) : null;
  };
  const mejoresCashback = tarjetasIn.map(t => {
    const entradas = Object.entries(t.cashback || {});
    const mejor = entradas.sort((a, b) => b[1] - a[1])[0];
    return mejor ? { nombre: t.nombre, categoria: mejor[0],
      pct: mejor[1], topeMes: t.tope_cashback_mes || null,
      anualidad: t.anualidad || 0,
      anualidadTexto: t.anualidad_texto || "", cat: catDe(t),
      catTexto: t.cat_texto || "", vigenciaPromo: t.vigencia_promo || "",
      verificado: t.verificado || "",
      vencida: vigenciaVencidaAlt(t.vigencia_promo, hoyIso) } : null;
  }).filter(Boolean).sort((a, b) => (a.vencida ? 1 : 0) - (b.vencida ? 1 : 0)
      || b.pct - a.pct).slice(0, 3);
  const promos = [];
  for (const t of tarjetasIn) for (const x of t.promos || [])
    promos.push({ tarjeta: t.nombre, pct: x.pct, comercio: x.comercio,
      categoria: x.categoria, titulo: x.titulo, vigencia: x.vigencia,
      condiciones: x.condiciones, fuente: x.fuente,
      vencida: vigenciaVencidaAlt(x.vigencia, hoyIso) });
  promos.sort((a, b) => (a.vencida ? 1 : 0) - (b.vencida ? 1 : 0)
    || (b.pct === null ? -1 : b.pct) - (a.pct === null ? -1 : a.pct));
  const menorCat = tarjetasIn.map(t => ({ nombre: t.nombre,
      cat: catDe(t), catTexto: t.cat_texto || "",
      anualidadTexto: t.anualidad_texto || "",
      verificado: t.verificado || "" }))
    .filter(x => x.cat !== null).sort((a, b) => a.cat - b.cat)[0] || null;
  const comparativa = {
    fechaCatalogo: (e.catalogo && e.catalogo.fecha) || "",
    notaCatalogo: (e.catalogo && e.catalogo.nota) || "",
    fechaTarjetas: (e.tarjetasCatalogo && e.tarjetasCatalogo.fecha) || "",
    montoComparar, categorias,
    gbm: { ...GBM_ALTERNATIVA, catalogo: gbmCatalogo,
      entraEnAmarillo: libre >= GBM_ALTERNATIVA.minimoMxnReferencia,
      montoLibre: libre },
    tarjetas: { mejoresCashback, promos: promos.slice(0, 5),
      totalPromos: promos.length, menorCat,
      sinAnualidad: tarjetasIn.filter(t => !t.anualidad).length,
      total: tarjetasIn.length,
      nota: "Cashback y promos no rinden sobre la cantidad guardada: solo regresan en gasto que ya ibas a hacer o para cumplir mínimos. Paga el total; el CAT es el costo si arrastras saldo." },
  };
  return { cantidad, hoyIso, reserva, libre, faltaTrasCantidad,
    cobertura, compromisos, eventos, fuentes, opciones, comparativa,
    llenas,
    faltantes: e.faltantes || [] };
}

// Evento .ics de un pago: alerta un dia antes (VALARM -P1D), en
// la fecha de pago tal cual esta en PAGOS. Sin fecha no aplica.
function generarIcsPago(pago) {
  if (!pago || !/^\d{4}-\d{2}-\d{2}$/.test(pago.fecha || "")) return "";
  const dia = pago.fecha.replace(/-/g, "");
  const siguiente = new Date(Date.parse(pago.fecha + "T12:00:00Z")
    + 86400000);
  const fin = isoDeFechaUtc(siguiente).replace(/-/g, "");
  const monto = redondearCentavos(pago.monto);
  const escIcs = t => String(t || "").replace(/\\/g, "\\\\")
    .replace(/;/g, "\\;").replace(/,/g, "\\,").replace(/\n/g, "\\n");
  const uid = "pago-" + normalizarTexto(pago.nombre).replace(/ /g, "-")
    + "-" + dia + "@mis-inversiones-jose";
  return ["BEGIN:VCALENDAR", "VERSION:2.0",
    "PRODID:-//Mis Inversiones Jose//Pagos//ES", "BEGIN:VEVENT",
    "UID:" + uid, "DTSTAMP:" + dia + "T120000Z",
    "DTSTART;VALUE=DATE:" + dia, "DTEND;VALUE=DATE:" + fin,
    "SUMMARY:" + escIcs("Pagar " + (pago.nombre || "tarjeta")
      + " $" + monto.toFixed(2)),
    "DESCRIPTION:" + escIcs("Pago de " + (pago.nombre || "")
      + " por $" + monto.toFixed(2)
      + " (fecha tal cual en PAGOS de INV_IA_LM)."),
    "BEGIN:VALARM", "ACTION:DISPLAY",
    "DESCRIPTION:" + escIcs("Mañana paga " + (pago.nombre || "")
      + " $" + monto.toFixed(2)),
    "TRIGGER:-P1D", "END:VALARM", "END:VEVENT",
    "END:VCALENDAR"].join("\r\n") + "\r\n";
}

function filasPagosDe(libro) {
  const hoja = libro.hojas.find(h => h.nombre === "PAGOS");
  const filas = [];
  if (!hoja) return filas;
  for (const [coord, c] of Object.entries(hoja.celdas)) {
    const m = coord.match(/^B(\d+)$/);
    if (!m || c.t !== "s" || !String(c.v).trim()) continue;
    const fila = +m[1];
    const monto = hoja.celdas["C" + fila];
    filas.push({ nombre: String(c.v).trim(), fila,
      conMonto: !!(monto && monto.t === "n") });
  }
  return filas.sort((a, b) => a.fila - b.fila);
}
function filaPagosParaTarjeta(libro, tarjeta) {
  const filas = filasPagosDe(libro);
  const exactas = filas.filter(f => f.nombre === tarjeta);
  const candidatas = exactas.length ? exactas
    : filas.filter(f => coincidenNombresTarjeta(f.nombre, tarjeta));
  if (!candidatas.length) return null;
  return candidatas.find(f => f.conMonto) || candidatas[0];
}

// ---------- captura rapida: texto dictado pegado o escrito ----------
// «doscientos cincuenta punto sesenta y cinco pagado con DiDi»
// «trescientos pesos con DiDi alimentos»
// «quince de septiembre» opcional; sin fecha, hoy.
// «minimo Klar dos mil quinientos antes del dia uno» pone el
// gasto minimo forzoso, no es compra.
// No inventa cantidad ni tarjeta: si faltan, quedan vacias para
// que la vista previa editable las pida.
const PALABRAS_NUMERO = {
  cero: 0, un: 1, uno: 1, una: 1, dos: 2, tres: 3, cuatro: 4,
  cinco: 5, seis: 6, siete: 7, ocho: 8, nueve: 9, diez: 10,
  once: 11, doce: 12, trece: 13, catorce: 14, quince: 15,
  dieciseis: 16, diecisiete: 17, dieciocho: 18, diecinueve: 19,
  veinte: 20, veintiuno: 21, veintiun: 21, veintiuna: 21,
  veintidos: 22, veintitres: 23, veinticuatro: 24, veinticinco: 25,
  veintiseis: 26, veintisiete: 27, veintiocho: 28, veintinueve: 29,
  treinta: 30, cuarenta: 40, cincuenta: 50, sesenta: 60,
  setenta: 70, ochenta: 80, noventa: 90,
  cien: 100, ciento: 100, doscientos: 200, doscientas: 200,
  trescientos: 300, trescientas: 300, cuatrocientos: 400,
  cuatrocientas: 400, quinientos: 500, quinientas: 500,
  seiscientos: 600, seiscientas: 600, setecientos: 700,
  setecientas: 700, ochocientos: 800, ochocientas: 800,
  novecientos: 900, novecientas: 900,
};
const MESES_TEXTO = { enero: 1, febrero: 2, marzo: 3, abril: 4,
  mayo: 5, junio: 6, julio: 7, agosto: 8, septiembre: 9,
  setiembre: 9, octubre: 10, noviembre: 11, diciembre: 12 };
// Grupo menor que 1000 desde tokens[i]; devuelve {valor, fin} o null.
function grupoPalabras(tokens, i) {
  let valor = 0, j = i, hubo = false;
  const t = tokens[j];
  if (t in PALABRAS_NUMERO && PALABRAS_NUMERO[t] >= 100) {
    valor += PALABRAS_NUMERO[t]; j++; hubo = true;
    if (t === "cien") return { valor, fin: j };
  }
  const d = tokens[j];
  if (d in PALABRAS_NUMERO && PALABRAS_NUMERO[d] >= 30
      && PALABRAS_NUMERO[d] % 10 === 0) {
    valor += PALABRAS_NUMERO[d]; j++; hubo = true;
    if (tokens[j] === "y" && tokens[j + 1] in PALABRAS_NUMERO
        && PALABRAS_NUMERO[tokens[j + 1]] < 10
        && PALABRAS_NUMERO[tokens[j + 1]] > 0) {
      valor += PALABRAS_NUMERO[tokens[j + 1]]; j += 2;
    }
    return { valor, fin: j };
  }
  if (d in PALABRAS_NUMERO && PALABRAS_NUMERO[d] < 30) {
    valor += PALABRAS_NUMERO[d]; j++; hubo = true;
  }
  return hubo ? { valor, fin: j } : null;
}
// Numero en palabras con mil/millones desde tokens[i].
function numeroPalabras(tokens, i) {
  let j = i, total = 0, hubo = false;
  const g1 = grupoPalabras(tokens, j);
  if (g1 && (tokens[g1.fin] === "millon" || tokens[g1.fin] === "millones")) {
    total += g1.valor * 1000000; j = g1.fin + 1; hubo = true;
  } else if (tokens[j] === "millon" || tokens[j] === "millones") {
    total += 1000000; j++; hubo = true;
  }
  const g2 = grupoPalabras(tokens, j);
  if (g2 && tokens[g2.fin] === "mil") {
    total += g2.valor * 1000; j = g2.fin + 1; hubo = true;
  } else if (tokens[j] === "mil") {
    total += 1000; j++; hubo = true;
  }
  const g3 = grupoPalabras(tokens, j);
  if (g3) { total += g3.valor; j = g3.fin; hubo = true; }
  return hubo ? { valor: total, fin: j } : null;
}
// Alias SOLO de captura (dictado/texto) por tarjeta de PAGOS:
//   MP-3624-F = Mercado Pago / Mercado Libre
//   BBVA-5101-F = Bancomer / BBVA
//   STORI-6123-F = Stori / Story
//   KLAR-1776-V = Klar / Clark
//   REVOLUT3990 = Revolut
//   SFREE-3216-F = Santander / S Free
//   LIKEU-1338-F = LikeU / Like Q / Santander Like (NO Aeromexico)
//   DIDI-9974-F = DiDi
//   PLATA8441 = Plata
//   OPENBANK2589 = Open / OpenBank
//   UALA-9274-F = Uala / guala
// «Santander» a secas va en las dos Santander (SFree y LikeU): hay
// duda, empatan en buscarTarjetaEnTokens y la tarjeta queda vacia
// para que Jose elija en la vista previa; «Santander Like» y
// «Santander Free»/«S Free» si resuelven por ser mas largos.
// Las claves reconocen la fila por su raiz (con o sin terminacion
// numerica), no cambian minimos ni nombres guardados.
const ALIAS_CAPTURA = [
  { claves: ["mp", "mercadopago", "mercadolibre"],
    alias: [["mp"], ["mercado", "pago"], ["mercado", "libre"]] },
  { claves: ["bbva", "bancomer"],
    alias: [["bbva"], ["bancomer"]] },
  { claves: ["stori", "story"],
    alias: [["stori"], ["story"]] },
  { claves: ["klar", "clark"],
    alias: [["klar"], ["clark"]] },
  { claves: ["revolut"], alias: [["revolut"]] },
  { claves: ["sfree", "santanderfree"],
    alias: [["sfree"], ["s", "free"], ["santander", "free"],
      ["santander", "sfree"], ["santander", "s", "free"],
      ["santander"]] },
  { claves: ["likeu", "likeq", "santanderlike"],
    alias: [["likeu"], ["like", "u"], ["like", "q"],
      ["santander", "like"], ["santander", "likeu"],
      ["santander", "like", "u"], ["santander"]] },
  { claves: ["didi"], alias: [["didi"], ["di", "di"]] },
  { claves: ["plata"], alias: [["plata"]] },
  { claves: ["openbank", "open"],
    alias: [["openbank"], ["open", "bank"], ["open"]] },
  { claves: ["uala", "guala"],
    alias: [["uala"], ["guala"]] },
];
function aliasCapturaDe(nombre) {
  const toks = tokensTarjeta(nombre);
  const compacto = toks.join("");
  // Raices inconfundibles que pueden venir pegadas a otra palabra
  // en la fila (SantanderOpenBank, SantanderSFree, MercadoPago).
  const pegadas = new Set(["mercadopago", "mercadolibre", "bancomer",
    "sfree", "santanderfree", "likeu", "likeq", "santanderlike",
    "revolut", "openbank"]);
  const salida = [];
  for (const grupo of ALIAS_CAPTURA) {
    const esDeGrupo = grupo.claves.some(clave =>
      toks.includes(clave)
      || (pegadas.has(clave) && compacto.includes(clave))
      || toks.some(t => new RegExp("^" + clave + "\\d").test(t)));
    if (esDeGrupo) salida.push(...grupo.alias);
  }
  return salida;
}
function aliasTarjeta(nombre) {
  const toks = tokensTarjeta(nombre);
  const lista = [toks];
  const g = grupoSemillaDe(nombre);
  if (g) for (const alias of g.alias) lista.push(alias);
  lista.push(...aliasCapturaDe(nombre));
  if (toks.includes("didi")) lista.push(["di", "di"]);
  if (toks.includes("likeu")) lista.push(["like", "u"]);
  const vistos = new Set();
  return lista.filter(a => {
    if (!a.length) return false;
    const clave = a.join(" ");
    if (vistos.has(clave)) return false;
    vistos.add(clave);
    return true;
  });
}
// Busca la tarjeta de PAGOS en los tokens normalizados. Gana la
// coincidencia mas larga; empate entre tarjetas distintas = no se
// inventa, devuelve null.
function buscarTarjetaEnTokens(tokens, nombresPagos) {
  let mejor = null, empate = false;
  for (const nombre of nombresPagos || []) {
    for (const alias of aliasTarjeta(nombre)) {
      for (let i = 0; i + alias.length <= tokens.length; i++) {
        if (!alias.every((t, k) => tokens[i + k] === t)) continue;
        const puntos = alias.length * 100 + alias.join("").length;
        if (!mejor || puntos > mejor.puntos) {
          mejor = { nombre, inicio: i, fin: i + alias.length, puntos };
          empate = false;
        } else if (puntos === mejor.puntos && nombre !== mejor.nombre) {
          empate = true;
        }
      }
    }
  }
  return empate ? null : mejor;
}
function fechaIso(anio, mes, dia) {
  const d = new Date(Date.UTC(anio, mes - 1, dia));
  if (d.getUTCFullYear() !== anio || d.getUTCMonth() !== mes - 1
      || d.getUTCDate() !== dia) return null;
  return anio + "-" + String(mes).padStart(2, "0") + "-"
    + String(dia).padStart(2, "0");
}
function parsearCapturaRapida(texto, nombresPagos, hoy) {
  const hoyFecha = hoy instanceof Date ? hoy : new Date();
  const hoyIso = fechaIso(hoyFecha.getFullYear(), hoyFecha.getMonth() + 1,
    hoyFecha.getDate());
  let trabajo = " " + String(texto || "") + " ";
  let fecha = null, fechaExplicita = false;
  // Fechas numericas dd/mm/aaaa o aaaa-mm-dd en el texto crudo.
  trabajo = trabajo.replace(
    /\b(\d{4})-(\d{1,2})-(\d{1,2})\b|\b(\d{1,2})[\/-](\d{1,2})(?:[\/-](\d{2,4}))?\b/g,
    (todo, a1, m1, d1, d2, m2, a2) => {
      if (fecha) return todo;
      const anio = a1 ? +a1 : a2 ? (+a2 < 100 ? 2000 + +a2 : +a2)
        : hoyFecha.getFullYear();
      const f = fechaIso(anio, +(m1 || m2), +(d1 || d2));
      if (!f) return todo;
      fecha = f; fechaExplicita = true;
      return " ";
    });
  // Tokens con su forma original para reconstruir el concepto.
  const crudos = trabajo.match(/\$?\d[\d.,]*|[^\s$.,;:()]+/g) || [];
  const tokens = crudos.map(t => {
    const limpio = t.replace(/^\$/, "");
    return /^[\d.,]+$/.test(limpio) ? limpio : normalizarTexto(limpio);
  });
  const usados = new Array(tokens.length).fill(false);
  const usar = (i, fin) => { for (let k = i; k < fin; k++) usados[k] = true; };
  let tipo = "compra", diaLimite = null, diaInicio = null;
  const iMinimo = tokens.findIndex(t => t === "minimo" || t === "minima"
    || t === "limite");
  if (iMinimo >= 0) { tipo = "minimo"; usados[iMinimo] = true; }
  if (tipo === "minimo") {
    const leerDia = j => {
      if (/^\d{1,2}$/.test(tokens[j] || ""))
        return { dia: +tokens[j], fin: j + 1 };
      const n = numeroPalabras(tokens, j);
      return n && n.valor >= 1 && n.valor <= 31
        ? { dia: n.valor, fin: n.fin } : null;
    };
    for (let i = 0; i < tokens.length; i++) {
      if (tokens[i] === "sin" && tokens[i + 1] === "fecha") {
        usados[i] = usados[i + 1] = true;
        diaInicio = 1; diaLimite = null; break;
      }
      // «desde el dia uno»: el ciclo empieza ese dia.
      if (tokens[i] === "desde") {
        let j = i + 1;
        if (tokens[j] === "el" || tokens[j] === "del") j++;
        if (tokens[j] === "dia") j++;
        const leido = leerDia(j);
        if (leido) { diaInicio = leido.dia; diaLimite = null;
          usar(i, leido.fin); break; }
      }
      // «antes del dia cinco»: fecha limite el 4, ciclo desde el 5.
      // «antes del dia uno» (Klar): antes del 1 del mes siguiente,
      // o sea ciclo desde el dia 1 y limite fin de mes (null); no
      // es limite dia 1 con ciclo desde el 2.
      if (tokens[i] === "antes") {
        let j = i + 1;
        if (tokens[j] === "del" || tokens[j] === "de") j++;
        if (tokens[j] === "dia") j++;
        const leido = leerDia(j);
        if (leido) { diaInicio = leido.dia;
          diaLimite = leido.dia === 1 ? null : leido.dia - 1;
          usar(i, leido.fin); break; }
      }
      // «limite dia 20» / «dia 20»: fecha limite 20, ciclo desde 21.
      if (tokens[i] === "dia") {
        const leido = leerDia(i + 1);
        if (leido) { diaLimite = leido.dia;
          diaInicio = leido.dia >= 31 ? 1 : leido.dia + 1;
          usar(i, leido.fin); break; }
      }
    }
  }
  // Fecha en palabras: «quince de septiembre [de 2026]», hoy, ayer.
  if (!fecha) {
    for (let i = 0; i < tokens.length && !fecha; i++) {
      if (tokens[i] === "hoy" || tokens[i] === "ayer"
          || tokens[i] === "antier" || tokens[i] === "anteayer") {
        const dias = tokens[i] === "hoy" ? 0 : tokens[i] === "ayer" ? 1 : 2;
        const d = new Date(hoyFecha.getFullYear(), hoyFecha.getMonth(),
          hoyFecha.getDate() - dias);
        fecha = fechaIso(d.getFullYear(), d.getMonth() + 1, d.getDate());
        fechaExplicita = true; usados[i] = true;
        break;
      }
      let dia = null, finDia = i;
      if (/^\d{1,2}$/.test(tokens[i])) { dia = +tokens[i]; finDia = i + 1; }
      else {
        const n = numeroPalabras(tokens, i);
        if (n && n.valor >= 1 && n.valor <= 31) { dia = n.valor; finDia = n.fin; }
      }
      if (!dia) continue;
      let j = finDia;
      if (tokens[j] === "de") j++;
      const mes = MESES_TEXTO[tokens[j]];
      if (!mes) continue;
      j++;
      let anio = hoyFecha.getFullYear(), conAnio = false;
      let k = j;
      if (tokens[k] === "de") k++;
      if (/^\d{4}$/.test(tokens[k] || "")) {
        anio = +tokens[k]; conAnio = true; j = k + 1;
      }
      let f = fechaIso(anio, mes, dia);
      if (f && !conAnio && f > hoyIso) f = fechaIso(anio - 1, mes, dia);
      if (f) { fecha = f; fechaExplicita = true; usar(i, j); }
    }
  }
  // Tarjeta (nombre exacto de PAGOS) en lo que queda.
  const tokensLibres = tokens.map((t, i) => usados[i] ? "" : t);
  const hallada = buscarTarjetaEnTokens(tokensLibres, nombresPagos);
  const tarjeta = hallada ? hallada.nombre : "";
  if (hallada) usar(hallada.inicio, hallada.fin);
  // Cantidad: numero o palabras, con punto/centavos.
  let cantidad = null;
  const candidatos = [];
  const decimalDesde = j => {
    // tokens[j] es «punto»/«coma» o el entero va seguido de centavos
    if (tokens[j] === "punto" || tokens[j] === "coma") {
      if (/^\d+$/.test(tokens[j + 1] || ""))
        return { texto: tokens[j + 1], fin: j + 2 };
      if (tokens[j + 1] === "cero" && tokens[j + 2] in PALABRAS_NUMERO
          && PALABRAS_NUMERO[tokens[j + 2]] > 0
          && PALABRAS_NUMERO[tokens[j + 2]] < 10)
        return { texto: "0" + PALABRAS_NUMERO[tokens[j + 2]], fin: j + 3 };
      const n = numeroPalabras(tokens, j + 1);
      if (n) return { texto: String(n.valor), fin: n.fin };
    }
    return null;
  };
  for (let i = 0; i < tokens.length; i++) {
    if (usados[i]) continue;
    const t = tokens[i];
    let entero = null, fin = i;
    if (/^\d{1,3}(,\d{3})+(\.\d+)?$/.test(t)) {
      entero = parseFloat(t.replace(/,/g, "")); fin = i + 1;
    } else if (/^\d+[.,]\d+$/.test(t)) {
      entero = parseFloat(t.replace(",", ".")); fin = i + 1;
    } else if (/^\d+$/.test(t)) {
      entero = parseInt(t, 10); fin = i + 1;
    } else if (t === "mil" || t === "millon" || t === "millones"
        || (t in PALABRAS_NUMERO
            && !(("un una uno".split(" ").includes(t))
              && !["mil", "millon", "millones", "peso", "pesos"]
                .includes(tokens[i + 1])))) {
      const n = numeroPalabras(tokens, i);
      if (n && n.valor > 0) { entero = n.valor; fin = n.fin; }
    }
    if (entero === null || !(entero > 0)) continue;
    let valor = entero, finTotal = fin, puntos = 0;
    const dec = Number.isInteger(entero) ? decimalDesde(fin) : null;
    if (dec) {
      valor = entero + parseFloat("0." + dec.texto);
      finTotal = dec.fin; puntos += 5;
    }
    // «<entero> pesos con <n> centavos» / «<entero> con <n> centavos»
    let j = finTotal;
    if (tokens[j] === "peso" || tokens[j] === "pesos"
        || tokens[j] === "mxn") { puntos += 10; j++; }
    if (!dec && tokens[j] === "con") {
      const n = /^\d+$/.test(tokens[j + 1] || "")
        ? { valor: +tokens[j + 1], fin: j + 2 }
        : numeroPalabras(tokens, j + 1);
      if (n && tokens[n.fin] === "centavos" && n.valor < 100) {
        valor = entero + n.valor / 100; finTotal = n.fin + 1; puntos += 8;
        j = finTotal;
      }
    }
    if (tokens[finTotal] === "centavos" && entero < 100 && !dec) {
      valor = entero / 100; finTotal += 1; puntos += 8;
    }
    if (crudos[i].startsWith("$")) puntos += 10;
    candidatos.push({ valor: redondearCentavos(valor), inicio: i,
      fin: finTotal, puntos });
    i = fin - 1;
  }
  candidatos.sort((a, b) => b.puntos - a.puntos || a.inicio - b.inicio);
  if (candidatos.length) {
    cantidad = candidatos[0].valor;
    usar(candidatos[0].inicio, candidatos[0].fin);
  }
  // Concepto: lo que queda, sin frases de relleno.
  const relleno = new Set(["pagado", "pagada", "pague", "pago", "con",
    "tarjeta", "peso", "pesos", "mxn", "compra", "compre", "gaste",
    "gasto", "limite", "minimo", "minima", "desde", "antes", "dia", "de", "en", "el", "la", "los", "las", "un",
    "una", "por", "para", "a", "al", "del", "centavos"]);
  const concepto = crudos.filter((t, i) => !usados[i]
      && !relleno.has(tokens[i]))
    .join(" ").replace(/\s+/g, " ").trim();
  const falta = [];
  if (cantidad === null) falta.push("cantidad");
  if (!tarjeta) falta.push("tarjeta");
  return { tipo, cantidad, tarjeta, concepto: tipo === "minimo" ? ""
      : concepto,
    fecha: fecha || hoyIso, fechaExplicita, diaLimite, diaInicio, falta,
    textoOriginal: String(texto || "") };
}

// ---------- guardar en el MISMO archivo de Drive ----------
// adaptador = { bajar():Promise<Uint8Array>, subir(xlsx):Promise<void> }
// En la pagina lo da Drive API (archivo elegido con Picker); en la
// prueba local, un Excel ficticio en memoria.
async function guardarCambios(adaptador, foto, edicionesWeb, opciones) {
  const op = opciones || {};
  const datos = await adaptador.bajar();
  const libro = await leerLibro(datos);
  const { aplicar, conflictos, noAplicadas } = fusionarWeb(foto, edicionesWeb, libro);
  const metaPrevia = metadatosDe(libro) || {};
  // Compras y minimos: fusionar contra lo recien bajado y aplicar a
  // PAGOS solo las ops no aplicadas (nunca doble conteo).
  let planCompras = null, planMsi = null, minimosFusionados = null, metaCambia = false;
  if (op.comprasLocales || op.opsPendientes || op.minimosLocales || op.msiLocales) {
    planCompras = planAplicarCompras({
      comprasLocales: op.comprasLocales || [],
      comprasRemotas: metaPrevia.compras || [],
      aplicadasLocales: op.comprasAplicadasLocales || [],
      aplicadasRemotas: metaPrevia.comprasAplicadas || [],
      opsPendientes: (op.opsPendientes || [])
        .filter(x => x.clase !== "msi"),
    });
    planMsi = planAplicarMsi({
      msiLocales: op.msiLocales || [],
      msiRemotas: metaPrevia.msi || [],
      aplicadasLocales: op.msiAplicadasLocales || [],
      aplicadasRemotas: metaPrevia.msiAplicadas || [],
      opsPendientes: (op.opsPendientes || [])
        .filter(x => x.clase === "msi"),
    });
    minimosFusionados = fusionarMinimos(op.minimosLocales,
      metaPrevia.minimos);
    metaCambia = JSON.stringify(planCompras.compras)
        !== JSON.stringify(metaPrevia.compras || [])
      || JSON.stringify(planCompras.comprasAplicadas.slice().sort())
        !== JSON.stringify((metaPrevia.comprasAplicadas || []).slice().sort())
      || JSON.stringify(minimosFusionados)
        !== JSON.stringify(metaPrevia.minimos || {})
      || JSON.stringify(planMsi.msi)
        !== JSON.stringify(metaPrevia.msi || [])
      || JSON.stringify(planMsi.msiAplicadas.slice().sort())
        !== JSON.stringify((metaPrevia.msiAplicadas || []).slice().sort());
    const ajustesTodos = new Map();
    for (const ajuste of [...planCompras.ajustes, ...planMsi.ajustes])
      ajustesTodos.set(ajuste.tarjeta, redondearCentavos(
        (ajustesTodos.get(ajuste.tarjeta) || 0) + ajuste.delta));
    for (const [tarjetaAjuste, deltaAjuste] of ajustesTodos) {
      const ajuste = { tarjeta: tarjetaAjuste, delta: deltaAjuste };
      if (!ajuste.delta) continue;
      const filaInfo = filaPagosParaTarjeta(libro, ajuste.tarjeta);
      if (!filaInfo)
        throw new Error("No encontre la tarjeta «" + ajuste.tarjeta
          + "» en PAGOS de tu Excel; no se subio nada. "
          + "Corrige la tarjeta de la compra y guarda otra vez.");
      const clave = "PAGOS!C" + filaInfo.fila;
      const hojaPagos = libro.hojas.find(h => h.nombre === "PAGOS");
      const celdaFresca = hojaPagos.celdas["C" + filaInfo.fila];
      if (!aplicar[clave] && celdaFresca && celdaFresca.t === "f")
        throw new Error("La deuda de «" + ajuste.tarjeta
          + "» en PAGOS es una formula y no se puede sumar la compra "
          + "sin pisarla; no se subio nada.");
      const base = aplicar[clave] && aplicar[clave].t === "n"
        ? aplicar[clave].v
        : celdaFresca && celdaFresca.t === "n" ? celdaFresca.v : 0;
      aplicar[clave] = { t: "n",
        v: redondearCentavos(base + ajuste.delta), cuando: Date.now() };
    }
  }
  const estadoCompras = planCompras ? {
    compras: planCompras.compras,
    comprasAplicadas: planCompras.comprasAplicadas,
    minimos: minimosFusionados,
    ajustesCompras: planCompras.ajustes,
    msi: planMsi.msi, msiAplicadas: planMsi.msiAplicadas,
    ajustesMsi: planMsi.ajustes,
    opsMarcadas: [...planCompras.opsMarcadas, ...planMsi.opsMarcadas],
  } : {};
  // Guardar sin cambios no reescribe el archivo: reescribirlo con
  // metadatos nuevos hacia que la app viera «ediciones externas».
  // Ojo: si no se aplico nada porque fuera habia un cambio mas
  // reciente en la misma celda, NO es «guardado»: se reporta en
  // noAplicadas para decirlo en simple, nunca darlo por hecho.
  if (!Object.keys(aplicar).length && !metaCambia)
    return { aplicadas: 0, conflictos, noAplicadas, sinCambios: true,
             metaGuardada: false, ...estadoCompras,
             libroVerificado: libro };
  const meta = metadatosDe(libro) || { versionFusion: 1, registros: {}, conflictos: [] };
  if (planCompras) {
    meta.compras = planCompras.compras;
    meta.comprasAplicadas = planCompras.comprasAplicadas;
    meta.msi = planMsi.msi;
    meta.msiAplicadas = planMsi.msiAplicadas;
    meta.minimos = minimosFusionados;
  }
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
  if (planCompras) {
    const metaDrive = metadatosDe(releidoDrive) || {};
    const idsDrive = new Set((metaDrive.compras || []).map(c => c.id));
    const aplicadasDrive = new Set(metaDrive.comprasAplicadas || []);
    for (const c of planCompras.compras)
      if (!idsDrive.has(c.id))
        throw new Error("La compra no quedo en tu Excel de Drive. "
          + "Toca Guardar otra vez; no se sumo dos veces.");
    for (const opId of planCompras.opsMarcadas)
      if (!aplicadasDrive.has(opId))
        throw new Error("La compra no quedo marcada en tu Excel de "
          + "Drive. Toca Guardar otra vez; no se sumo dos veces.");
    const idsMsiDrive = new Set((metaDrive.msi || []).map(m => m.id));
    const aplicadasMsiDrive = new Set(metaDrive.msiAplicadas || []);
    for (const m of planMsi.msi)
      if (!idsMsiDrive.has(m.id))
        throw new Error("El MSI no quedo en tu Excel de Drive. "
          + "Toca Guardar otra vez; no se sumo dos veces.");
    for (const opId of planMsi.opsMarcadas)
      if (!aplicadasMsiDrive.has(opId))
        throw new Error("El MSI no quedo marcado en tu Excel de "
          + "Drive. Toca Guardar otra vez; no se sumo dos veces.");
  }
  return { aplicadas: Object.keys(aplicar).length, conflictos, noAplicadas,
           metaGuardada: true, ...estadoCompras,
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
    elegirMasReciente, buscarEncadenadoEnDrive,
    redondearCentavos, normalizarTexto, coincidenNombresTarjeta,
    minimosSemilla, fusionarMinimos, minimoDeTarjeta, semaforoMinimo,
    avanceMinimo, fechaLimiteProxima, cicloMinimo,
    nombreCortoTarjeta, ordenarPagosPorVencimiento,
    ordenarComprasPorLimite,
    ordenarTarjetasParaComprar, totalComprasDe, crearCompra,
    editarCompra, borrarCompra, fusionarCompras, fusionarAplicadas,
    planAplicarCompras, crearMsi, editarMsi, borrarMsi,
    fusionarMsi, planAplicarMsi, totalMsiDe, msiSemilla,
    msiSemillaAplicadas, conSemillaMsi, contribucionMsi,
    comprasSemilla, comprasSemillaAplicadas, conSemillaCompras,
    generarRecurrentesVencidos, esRevolutNombre, textoCasillasRevolut,
    totalRecurrenteMensualDe, totalPendienteMensualDe,
    esProceso, estadoProcesoDe, cambiarEstadoProceso,
    contribucionCompra,
    ultimasCompras, resumenComprasMsi, buscarAlternativas,
    claveInstitucionAlt,
    eventosIngresos, generarIcsPago, FUENTES_ALTERNATIVAS,
    GBM_ALTERNATIVA, vigenciaVencidaAlt,
    filasPagosDe, filaPagosParaTarjeta,
    parsearCapturaRapida, buscarTarjetaEnTokens, numeroPalabras,
    aliasTarjeta };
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
