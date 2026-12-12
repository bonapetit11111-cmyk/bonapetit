/**
 * Bon Appétit · Ventas y Caja — conexión con Google Sheets (versión 3)
 *
 * Qué hacer (una sola vez):
 *  1. Cambia la CLAVE de abajo por una palabra secreta tuya, sin espacios
 *     (por ejemplo: fresas-de-la-abuela-2026). Es la misma que pondrás en la app.
 *  2. Guarda (ícono del disquete) y ejecuta la función "preparar" (botón ▶ Ejecutar). Da los permisos.
 *  3. Implementar → Nueva implementación → Tipo: Aplicación web.
 *     Ejecutar como: Yo. Quién tiene acceso: Cualquier usuario. → Implementar.
 *  4. Copia la "URL de la aplicación web": es la que pondrás en la app.
 *
 * Para ACTUALIZAR este código (si ya lo tenías): pega el nuevo, vuelve a poner tu CLAVE, guarda y ve a
 *     Implementar → Administrar implementaciones → ✏️ Editar → Versión: Nueva versión → Implementar.
 *     Así la URL sigue siendo la misma y no hay que tocar los teléfonos.
 *
 * Esta hoja es para VER y sumar tus ventas. Los cambios se hacen en la app:
 * si escribes en una celda, la app no se entera y puede volver a escribir encima.
 * No cambies los nombres de las pestañas ni borres columnas.
 */
const CLAVE = "cambia-esta-clave";

const VERSION = 3;
const LIMITE = 1000; // registros por respuesta
const SIN_CLAVE = "cambia-esta-clave";

// Ventas y movimientos: primero las columnas para ver; al final, ocultas, las que usa la app.
const HOJAS = {
  s: { nombre: "Ventas", vista: ["Fecha", "Hora", "Orden", "Productos", "Total", "Pago", "Efectivo", "Transferencia", "Estado"], dinero: [5, 7, 8] },
  m: { nombre: "Movimientos", vista: ["Fecha", "Hora", "Tipo", "Cartera", "Menú", "Concepto", "Categoría", "Monto", "Estado"], dinero: [8] }
};
const SIS = ["id", "rev", "u", "borrada", "datos"];
// Caja: una fila por día con el capital inicial y el corte.
const CAJA = { nombre: "Caja", cols: ["Fecha", "Capital inicial", "Corte", "Efectivo contado", "Diferencia", "id", "rev", "u capital", "u corte", "corte"], visibles: 5, dinero: [2, 4, 5] };
const CONFIG = { nombre: "Config", cols: ["id", "rev", "u", "datos"] };
// Lo que se eliminó en la app: la fila se quita de Ventas/Movimientos y aquí queda solo la constancia
// (oculta), para que los demás teléfonos también lo quiten.
const BORRADAS = { nombre: "Borradas", cols: ["tipo", "id", "rev", "u", "fecha"] };

/* ---------- Preparar la hoja (botón ▶ Ejecutar) ---------- */
function preparar() {
  if (CLAVE === SIN_CLAVE || !CLAVE) throw new Error("Primero cambia la CLAVE (arriba, en la línea que dice const CLAVE) por una palabra secreta tuya.");
  prepararHojas_();
  Logger.log("Listo ✓ Ya están las pestañas Ventas, Movimientos y Caja. Sigue: Implementar → Nueva implementación → Aplicación web.");
}

function prepararHojas_() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(HOJAS).forEach(function (k) {
    const H = HOJAS[k];
    hoja_(H.nombre, H.vista.concat(SIS), H.vista.length);
  });
  hoja_(CAJA.nombre, CAJA.cols, CAJA.visibles);
  hoja_(CONFIG.nombre, CONFIG.cols, CONFIG.cols.length).hideSheet();
  hojaBorradas_();
  // Quita la pestaña vacía que trae una hoja nueva.
  ["Hoja 1", "Hoja1", "Sheet1"].forEach(function (n) {
    const h = ss.getSheetByName(n);
    if (h && h.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(h);
  });
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty("epoca")) p.setProperties({ epoca: Utilities.getUuid(), rev: "0" });
}

function hoja_(nombre, cols, visibles) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(nombre);
  if (!sh) sh = ss.insertSheet(nombre);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight("bold");
    sh.setFrozenRows(1);
    if (visibles < cols.length) sh.hideColumns(visibles + 1, cols.length - visibles);
  }
  return sh;
}

function hojaBorradas_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(BORRADAS.nombre);
  if (!sh) {
    sh = hoja_(BORRADAS.nombre, BORRADAS.cols, BORRADAS.cols.length);
    sh.getRange("A:E").setNumberFormat("@");
    sh.hideSheet();
  }
  return sh;
}

function leerBorradas_() {
  const sh = hojaBorradas_(), n = Math.max(0, sh.getLastRow() - 1);
  const filas = n ? sh.getRange(2, 1, n, 5).getValues() : [];
  const idx = {};
  filas.forEach(function (r, i) { idx[r[0] + ":" + r[1]] = i; });
  return { sh: sh, filas: filas, idx: idx, nuevas: [] };
}

// Anota que algo se eliminó (o lo actualiza) con un número de cambio nuevo.
function anotarBorrada_(ctx, tipo, id, u, fecha) {
  const B = ctx.bor, key = tipo + ":" + id;
  ctx.rev++;
  const fila = [tipo, id, String(ctx.rev), String(u), String(fecha || "")];
  const i = B.idx[key];
  if (i === undefined) { B.idx[key] = B.filas.length; B.filas.push(fila); B.nuevas.push(B.filas.length - 1); }
  else { B.filas[i] = fila; B.cambiadas = B.cambiadas || {}; B.cambiadas[i] = 1; }
}

function guardarBorradas_(B) {
  const sh = B.sh, cambiadas = Object.keys(B.cambiadas || {}).map(Number);
  B.nuevas.forEach(function (i) { cambiadas.push(i); });
  if (!cambiadas.length) return;
  const a = Math.min.apply(null, cambiadas), b = Math.max.apply(null, cambiadas);
  asegurarFilas_(sh, b + 2);
  sh.getRange(a + 2, 1, b - a + 1, 5).setNumberFormat("@").setValues(B.filas.slice(a, b + 1));
}

// Quita filas de una pestaña (de abajo hacia arriba, juntando las seguidas).
function quitarFilas_(sh, indices) {
  indices.sort(function (a, b) { return b - a; });
  let k = 0;
  while (k < indices.length) {
    let fin = indices[k], ini = fin;
    while (k + 1 < indices.length && indices[k + 1] === ini - 1) { k++; ini = indices[k]; }
    sh.deleteRows(ini + 2, fin - ini + 1);
    k++;
  }
}

// Una sola vez: las filas que antes se quedaban como "Borrada" pasan a la pestaña oculta.
function migrarBorradas_(ctx) {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty("borradas2")) return;
  ["s", "m"].forEach(function (tipo) {
    const H = HOJAS[tipo], sh = hojaDe_(H.nombre), nv = H.vista.length, n = Math.max(0, sh.getLastRow() - 1);
    if (!n) return;
    const sis = sh.getRange(2, nv + 1, n, SIS.length).getValues(), quitar = [];
    sis.forEach(function (r, i) {
      if (r[0] === "" || r[3] !== true) return;
      let f = ""; try { f = (JSON.parse(r[4]) || {}).date || ""; } catch (err) {}
      if (ctx.bor.idx[tipo + ":" + r[0]] === undefined) anotarBorrada_(ctx, tipo, String(r[0]), Number(r[2]) || 0, f);
      quitar.push(i);
    });
    if (quitar.length) quitarFilas_(sh, quitar);
  });
  props.setProperty("borradas2", "1");
}

function hojaDe_(nombre) {
  const sh = SpreadsheetApp.getActive().getSheetByName(nombre);
  if (!sh) throw new Error("Falta la pestaña " + nombre + ". Ejecuta preparar de nuevo.");
  return sh;
}

/* ---------- Para probar el enlace en el navegador ---------- */
function doGet() {
  return ContentService.createTextOutput("Bon Appétit: la conexión con tu hoja está lista ✓").setMimeType(ContentService.MimeType.TEXT);
}

/* ---------- Lo que usa la app ---------- */
// Pide: { k, v, epoca, since, push: { s:[...], m:[...], cap:[...], co:[...], cfg } }
// Responde: { ok, v, epoca, rev, more, s:[...], m:[...], cap:[...], co:[...], cfg }
function doPost(e) {
  let q;
  try { q = JSON.parse(e.postData.contents); } catch (err) { return salida_({ ok: false, error: "formato" }); }
  if (!q || CLAVE === SIN_CLAVE || q.k !== CLAVE) return salida_({ ok: false, error: "clave" });
  const props = PropertiesService.getScriptProperties();
  const push = q.push || {};
  const hayPush = ["s", "m", "cap", "co"].some(function (t) { return Array.isArray(push[t]) && push[t].length; }) || !!push.cfg;

  // Consulta rápida: si no hay nada nuevo, contesta sin abrir la hoja.
  const ep0 = props.getProperty("epoca"), rev0 = Number(props.getProperty("rev")) || 0;
  // (Después de actualizar este código, la primera vez sí abre la hoja para revisarla.)
  if (!hayPush && ep0 && q.epoca === ep0 && Number(q.since) === rev0 && props.getProperty("version") === String(VERSION)) {
    return salida_({ ok: true, v: VERSION, epoca: ep0, rev: rev0, more: false, s: [], m: [], cap: [], co: [], cfg: null });
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return salida_({ ok: false, error: "ocupado" });
  const ctx = { rev: 0, escritos: { s: {}, m: {}, caja: {}, cfg: false }, conflictos: { s: {}, m: {}, caja: {}, cfg: false } };
  let rev = 0;
  try {
    if (!props.getProperty("epoca")) prepararHojas_();
    const epoca = props.getProperty("epoca");
    rev = Number(props.getProperty("rev")) || 0;
    ctx.rev = rev;
    const since = q.epoca === epoca ? Number(q.since) || 0 : 0;
    ctx.bor = leerBorradas_();
    migrarBorradas_(ctx);
    aplicar_("s", push.s, ctx);
    aplicar_("m", push.m, ctx);
    guardarBorradas_(ctx.bor);
    aplicarCaja_(push.cap, push.co, ctx);
    aplicarConfig_(push.cfg, ctx);
    const res = leer_(since, ctx);
    if (props.getProperty("version") !== String(VERSION)) props.setProperty("version", String(VERSION));
    res.ok = true; res.v = VERSION; res.epoca = epoca;
    return salida_(res);
  } catch (err) {
    return salida_({ ok: false, error: "hoja", detalle: String((err && err.message) || err) });
  } finally {
    if (ctx.rev !== rev) props.setProperty("rev", String(ctx.rev));
    lock.releaseLock();
  }
}

function salida_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// Fecha "AAAA-MM-DD" → fecha de la hoja (a mediodía, para que no se corra de día por la zona horaria).
function fecha_(d) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(d || ""));
  return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), 12) : String(d || "");
}

function vista_(v, n) {
  const out = [];
  for (let i = 0; i < n; i++) {
    const x = Array.isArray(v) ? v[i] : "";
    out.push(x === null || x === undefined ? "" : x);
  }
  out[0] = fecha_(out[0]);
  return out;
}

function formatos_(sh, fila, n, dinero) {
  sh.getRange(fila, 1, n, 1).setNumberFormat("dd/mm/yyyy");
  dinero.forEach(function (c) { sh.getRange(fila, c, n, 1).setNumberFormat("$#,##0.00"); });
}

function asegurarFilas_(sh, hasta) {
  const max = sh.getMaxRows();
  if (hasta > max) sh.insertRowsAfter(max, hasta - max);
}

// Ventas o movimientos: gana el cambio más reciente; lo borrado se queda borrado.
function aplicar_(tipo, lista, ctx) {
  if (!Array.isArray(lista) || !lista.length) return;
  const H = HOJAS[tipo], sh = hojaDe_(H.nombre), nv = H.vista.length, ancho = nv + SIS.length;
  const n = Math.max(0, sh.getLastRow() - 1);
  const sis = n ? sh.getRange(2, nv + 1, n, 4).getValues() : []; // id, rev, u, borrada
  const fila = {};
  sis.forEach(function (r, i) { if (r[0] !== "") fila[String(r[0])] = i; });
  const nuevas = [];
  const quitar = [];
  lista.forEach(function (x) {
    if (!x || !x.id) return;
    const id = String(x.id), u = Number(x.u) || 0, del = !!x.del;
    const datos = del ? { _del: true, _u: u, date: x.d } : x.datos;
    const i = fila[id], yaBorrada = ctx.bor.idx[tipo + ":" + id] !== undefined;
    // Lo eliminado se queda eliminado: si un teléfono lo manda otra vez, se le avisa que ya no existe.
    if (yaBorrada) { if (!del) ctx.conflictos[tipo][id] = 1; if (i !== undefined && i >= 0) quitar.push(i); fila[id] = -1; return; }
    if (del) {
      anotarBorrada_(ctx, tipo, id, u, x.d || (datos && datos.date));
      ctx.escritos[tipo][id] = 1;
      if (i !== undefined && i >= 0) quitar.push(i);
      fila[id] = -1;
      return;
    }
    if (i === undefined) {
      ctx.rev++;
      fila[id] = -1;
      nuevas.push(vista_(x.vista, nv).concat([id, ctx.rev, u, "", JSON.stringify(datos)]));
      ctx.escritos[tipo][id] = 1;
      return;
    }
    if (i < 0) return; // repetido en el mismo envío
    const uOld = Number(sis[i][2]) || 0;
    if (u > uOld) {
      ctx.rev++;
      sh.getRange(i + 2, 1, 1, ancho).setValues([vista_(x.vista, nv).concat([id, ctx.rev, u, "", JSON.stringify(datos)])]);
      formatos_(sh, i + 2, 1, H.dinero);
      sis[i] = [id, ctx.rev, u, ""];
      ctx.escritos[tipo][id] = 1;
    } else {
      ctx.conflictos[tipo][id] = 1; // la hoja tiene algo más nuevo (o igual): se lo devolvemos
    }
  });
  if (nuevas.length) {
    const desde = sh.getLastRow() + 1;
    asegurarFilas_(sh, desde + nuevas.length - 1);
    sh.getRange(desde, 1, nuevas.length, ancho).setValues(nuevas);
    formatos_(sh, desde, nuevas.length, H.dinero);
  }
  if (quitar.length) quitarFilas_(sh, quitar);
}

// La clave del día ("AAAA-MM-DD"). Google Sheets a veces convierte ese texto en fecha por su cuenta:
// aquí se regresa a texto para poder encontrar la fila.
function claveDia_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, SpreadsheetApp.getActive().getSpreadsheetTimeZone(), "yyyy-MM-dd");
  return String(v === null || v === undefined ? "" : v).trim();
}

// Escribe filas de Caja dejando la columna del día como texto (para que Sheets no la cambie).
function escribirCaja_(sh, desde, filas) {
  if (!filas.length) return;
  asegurarFilas_(sh, desde + filas.length - 1);
  sh.getRange(desde, 6, filas.length, 1).setNumberFormat("@");
  sh.getRange(desde, 1, filas.length, CAJA.cols.length).setValues(filas);
  formatos_(sh, desde, filas.length, CAJA.dinero);
}

function leerCaja_(ctx) {
  const sh = hojaDe_(CAJA.nombre), n = Math.max(0, sh.getLastRow() - 1);
  const filas = n ? sh.getRange(2, 1, n, CAJA.cols.length).getValues() : [];
  const idx = {}, repetidas = [];
  let arreglar = false;
  filas.forEach(function (r, i) {
    if (r[5] === "") return;
    const d = claveDia_(r[5]);
    if (r[5] !== d) { r[5] = d; arreglar = true; }
    const j = idx[d];
    if (j === undefined) { idx[d] = i; return; }
    // El mismo día en dos filas (por la conversión de arriba): se juntan, gana lo más reciente.
    const a = filas[j], uc = r[7] === "" ? -1 : Number(r[7]) || 0, ucA = a[7] === "" ? -1 : Number(a[7]) || 0;
    if (uc > ucA) { a[1] = r[1]; a[7] = r[7]; }
    const uo = r[8] === "" ? -1 : Number(r[8]) || 0, uoA = a[8] === "" ? -1 : Number(a[8]) || 0;
    if (uo > uoA) { a[2] = r[2]; a[3] = r[3]; a[4] = r[4]; a[8] = r[8]; a[9] = r[9]; }
    repetidas.push(i); arreglar = true;
  });
  if (arreglar && ctx) {
    // Se guarda arreglado y con un número de cambio nuevo, para que todos los teléfonos lo reciban.
    repetidas.sort(function (a, b) { return b - a; });
    const limpias = filas.filter(function (r, i) { return repetidas.indexOf(i) < 0; });
    limpias.forEach(function (r) { if (r[5] !== "") { ctx.rev++; r[6] = ctx.rev; } });
    if (limpias.length) escribirCaja_(sh, 2, limpias);
    if (repetidas.length) sh.deleteRows(limpias.length + 2, repetidas.length);
    return leerCaja_(null);
  }
  return { sh: sh, filas: filas, idx: idx };
}

// Caja: el capital y el corte de cada día, cada uno con su propia hora de cambio.
function aplicarCaja_(caps, cos, ctx) {
  caps = Array.isArray(caps) ? caps : []; cos = Array.isArray(cos) ? cos : [];
  if (!caps.length && !cos.length) return;
  const C = leerCaja_(ctx), filas = C.filas, cambiadas = {};
  function filaDe(d) {
    let i = C.idx[d];
    if (i === undefined) {
      i = filas.length; C.idx[d] = i;
      filas.push([fecha_(d), "", "", "", "", d, 0, "", "", ""]);
    }
    return i;
  }
  caps.forEach(function (c) {
    if (!c || !c.d) return;
    const d = String(c.d), u = Number(c.u) || 0, i = filaDe(d), r = filas[i];
    const uOld = r[7] === "" ? -1 : Number(r[7]) || 0;
    if (u > uOld) { ctx.rev++; r[1] = Number(c.v) || 0; r[7] = u; r[6] = ctx.rev; cambiadas[i] = 1; ctx.escritos.caja[d + ":cap"] = 1; }
    else if (u < uOld || (u === uOld && Number(r[1]) !== Number(c.v))) ctx.conflictos.caja[i] = 1;
  });
  cos.forEach(function (c) {
    if (!c || !c.d || !c.datos) return;
    const d = String(c.d), u = Number(c.u) || 0, i = filaDe(d), r = filas[i];
    const uOld = r[8] === "" ? -1 : Number(r[8]) || 0;
    if (u > uOld) {
      ctx.rev++;
      const v = Array.isArray(c.vista) ? c.vista : [];
      r[2] = v[0] == null ? "" : v[0]; r[3] = v[1] == null ? "" : v[1]; r[4] = v[2] == null ? "" : v[2];
      r[8] = u; r[9] = JSON.stringify(c.datos); r[6] = ctx.rev; cambiadas[i] = 1; ctx.escritos.caja[d + ":co"] = 1;
    } else if (u <= uOld) ctx.conflictos.caja[i] = 1;
  });
  const ks = Object.keys(cambiadas).map(Number);
  if (!ks.length) return;
  const a = Math.min.apply(null, ks), b = Math.max.apply(null, ks);
  escribirCaja_(C.sh, a + 2, filas.slice(a, b + 1));
}

function aplicarConfig_(cfg, ctx) {
  if (!cfg || typeof cfg !== "object") return;
  const sh = hojaDe_(CONFIG.nombre), n = Math.max(0, sh.getLastRow() - 1);
  const r = n ? sh.getRange(2, 1, 1, 4).getValues()[0] : null;
  const u = Number(cfg.u) || 0, uOld = r ? Number(r[2]) || 0 : -1;
  if (u > uOld) {
    ctx.rev++;
    asegurarFilas_(sh, 2);
    sh.getRange(2, 1, 1, 4).setValues([["main", ctx.rev, u, JSON.stringify(cfg.datos || {})]]);
    ctx.escritos.cfg = true;
  } else ctx.conflictos.cfg = true;
}

// Todo lo que cambió después de "since" (y lo que la app mandó pero la hoja tenía más nuevo).
function leer_(since, ctx) {
  const res = { s: [], m: [], cap: [], co: [], cfg: null, more: false, rev: ctx.rev };
  const cand = [];
  ["s", "m"].forEach(function (tipo) {
    const H = HOJAS[tipo], sh = hojaDe_(H.nombre), nv = H.vista.length, n = Math.max(0, sh.getLastRow() - 1);
    if (!n) return;
    const col = sh.getRange(2, nv + 1, n, 2).getValues(); // id, rev
    col.forEach(function (r, i) {
      const rv = Number(r[1]) || 0, conf = ctx.conflictos[tipo][String(r[0])];
      if (conf || (rv > since && !ctx.escritos[tipo][String(r[0])])) cand.push({ rev: conf ? 0 : rv, tipo: tipo, i: i });
    });
  });
  const C = leerCaja_(ctx);
  C.filas.forEach(function (r, i) {
    const rv = Number(r[6]) || 0, d = String(r[5]), conf = ctx.conflictos.caja[i];
    // No devolver lo que esta misma app acaba de mandar (si todo lo del día lo mandó ella).
    const wCap = ctx.escritos.caja[d + ":cap"], wCo = ctx.escritos.caja[d + ":co"];
    const mio = (wCap || wCo) && (r[7] === "" || wCap) && (r[8] === "" || wCo);
    if (conf || (rv > since && !mio)) cand.push({ rev: conf ? 0 : rv, tipo: "caja", i: i });
  });
  ctx.bor.filas.forEach(function (r, i) {
    const tipo = r[0], id = String(r[1]), rv = Number(r[2]) || 0;
    if (tipo !== "s" && tipo !== "m") return;
    const conf = ctx.conflictos[tipo][id];
    if (conf || (rv > since && !ctx.escritos[tipo][id])) cand.push({ rev: conf ? 0 : rv, tipo: "bor", i: i });
  });
  const shc = hojaDe_(CONFIG.nombre);
  if (shc.getLastRow() > 1) {
    const r = shc.getRange(2, 1, 1, 4).getValues()[0], rv = Number(r[1]) || 0;
    if (ctx.conflictos.cfg || (rv > since && !ctx.escritos.cfg)) cand.push({ rev: ctx.conflictos.cfg ? 0 : rv, tipo: "cfg", fila: r });
  }
  cand.sort(function (a, b) { return a.rev - b.rev; });
  const toma = cand.slice(0, LIMITE);
  if (cand.length > LIMITE) { res.more = true; res.rev = Math.max(since, toma[toma.length - 1].rev); }

  ["s", "m"].forEach(function (tipo) {
    const mias = toma.filter(function (c) { return c.tipo === tipo; });
    if (!mias.length) return;
    const H = HOJAS[tipo], sh = hojaDe_(H.nombre), nv = H.vista.length;
    const a = Math.min.apply(null, mias.map(function (c) { return c.i; }));
    const b = Math.max.apply(null, mias.map(function (c) { return c.i; }));
    const bloque = sh.getRange(a + 2, nv + 1, b - a + 1, SIS.length).getValues(); // id, rev, u, borrada, datos
    mias.forEach(function (c) {
      const r = bloque[c.i - a];
      let datos = null;
      try { datos = JSON.parse(r[4]); } catch (err) { return; }
      res[tipo].push({ id: String(r[0]), u: Number(r[2]) || 0, del: r[3] === true, datos: datos });
    });
  });
  toma.forEach(function (c) {
    if (c.tipo === "caja") {
      const r = C.filas[c.i], d = String(r[5]);
      if (r[7] !== "") res.cap.push({ d: d, v: Number(r[1]) || 0, u: Number(r[7]) || 0 });
      if (r[8] !== "" && r[9]) { try { res.co.push({ d: d, u: Number(r[8]) || 0, datos: JSON.parse(r[9]) }); } catch (err) {} }
    } else if (c.tipo === "bor") {
      const r = ctx.bor.filas[c.i], u = Number(r[3]) || 0;
      res[r[0]].push({ id: String(r[1]), u: u, del: true, datos: { _del: true, _u: u, date: String(r[4]) } });
    } else if (c.tipo === "cfg") {
      try { res.cfg = { u: Number(c.fila[2]) || 0, datos: JSON.parse(c.fila[3]) }; } catch (err) {}
    }
  });
  return res;
}
