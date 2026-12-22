/**
 * Control diario de proteína — Tasty Poke Mataró
 * Guarda los pesajes en una hoja de Google, lee las ventas de Ágora,
 * calcula la desviación y envía el reporte semanal los lunes.
 *
 * PUESTA EN MARCHA
 *   1) Comprobar los datos de AJUSTES.
 *   2) Elegir la función "instalar" arriba y pulsar Ejecutar. Autorizar.
 *   3) Implementar > Nueva implementación > Aplicación web
 *      (Ejecutar como: yo · Acceso: cualquier usuario) y copiar la URL.
 */
const AJUSTES = {
  AGORA_CLAVE: "",    // Clave (Api-key) de Ágora
  AGORA_URL: "",      // Dirección de Ágora, sin barra al final
  CORREOS: "mataro@tastypokebar.com"  // Separados por comas
};

const ZONA = "Europe/Madrid";
const APP = "https://francohack1.github.io/Inventario-Tasty-Poke-Mataro/proteina/";
const AVISO_PCT = 5;      // Aviso si la desviación pasa de este %
const AVISO_GRAMOS = 100; // ...y además de estos gramos (evita avisos por ruido de balanza)

// venta:true = se compara con Ágora. El aguacate todavía no (falta la lista de recetas que lo llevan).
// Lista inicial. Después manda la hoja Productos, que se cambia desde Configuración en la app.
// baja = primer día en que ya no figura en el control. Lo pesado antes se conserva.
const PRODUCTOS_BASE = [
  { id: "salmon", nombre: "Salmón", unidad: "g", venta: true, limpieza: true },
  { id: "atun", nombre: "Atún", unidad: "g", venta: true, limpieza: true },
  { id: "pollo", nombre: "Pollo", unidad: "g", venta: true },
  { id: "heura", nombre: "Heura", unidad: "g", venta: true },
  { id: "langostino", nombre: "Langostino", unidad: "g", venta: true },
  { id: "aguacate", nombre: "Aguacate", unidad: "g", venta: false },
  { id: "mango", nombre: "Mango", unidad: "ud", venta: false, baja: "2026-12-22" },
  { id: "edamame", nombre: "Edamame", unidad: "ud", venta: false, baja: "2026-12-22" },
  { id: "wakame", nombre: "Wakame", unidad: "ud", venta: false, baja: "2026-12-22" }
];
const TIPOS = ["apertura", "produccion", "merma", "cierre"];

const HOJAS = {
  Registros: ["ID", "Fecha", "Hora", "Persona", "Tipo", "Producto", "Unidad", "Peso con recipiente", "Recipiente", "Peso recipiente", "Neto", "Peso antes de limpiar", "Motivo", "Nota", "Anulado por", "Correcciones"],
  Correcciones: ["Clave", "Fecha", "Hora", "Producto", "Tipo", "Neto anterior", "Neto nuevo", "Detalle", "Motivo", "Persona", "Corregido el"],
  Diario: ["Clave", "Fecha", "Producto", "Apertura (g)", "Producción (g)", "Merma (g)", "Cierre (g)", "Consumo real (g)", "Ventas Ágora (g)", "Diferencia (g)", "Diferencia (%)", "Cambio en la noche (g)", "Pérdida al limpiar (%)", "Origen del cierre", "Estado"],
  Semanal: ["Clave", "Semana desde", "Producto", "Días completos", "Consumo real (g)", "Ventas Ágora (g)", "Diferencia (g)", "Diferencia (%)", "Merma (g)", "Estado", "Correcciones"],
  Ventas: ["Clave", "Fecha", "Producto", "Gramos", "Raciones", "Actualizado", "Sin reconocer"],
  Recipientes: ["ID", "Nombre", "Peso (g)"],
  Productos: ["ID", "Nombre", "Unidad", "Comparar con ventas", "Pesar antes de limpiar", "Alta", "Baja desde", "Sin recipiente"]
};

/* ───────────── Instalación ───────────── */

function instalar() {
  const p = PropertiesService.getScriptProperties();
  ["AGORA_CLAVE", "AGORA_URL", "CORREOS"].forEach(function (k) {
    const v = String(AJUSTES[k] || "").trim();
    if (v) p.setProperty(k, k === "AGORA_URL" ? v.replace(/\/+$/, "") : v);
  });

  let ss = p.getProperty("HOJA_ID") ? SpreadsheetApp.openById(p.getProperty("HOJA_ID")) : null;
  if (!ss) {
    ss = SpreadsheetApp.create("Control de proteína — Tasty Poke Mataró");
    p.setProperty("HOJA_ID", ss.getId());
  }
  ss.setSpreadsheetTimeZone(ZONA);
  Object.keys(HOJAS).forEach(function (n) { // también pone al día los títulos de las hojas que ya existían
    crearHoja(ss, n).getRange(1, 1, 1, HOJAS[n].length).setValues([HOJAS[n]]).setFontWeight("bold").setBackground("#1D4E3F").setFontColor("#FFFFFF");
  });
  ["Hoja 1", "Hoja1", "Sheet1"].forEach(function (n) { const h = ss.getSheetByName(n); if (h) ss.deleteSheet(h); });

  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (["tareaDiaria", "reporteSemanal"].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
  });
  // Ventas de ayer listas a las 8:00 (Google lo ejecuta entre las 7:30 y las 8:00). A las 11 se repite por si Ágora falló.
  ScriptApp.newTrigger("tareaDiaria").timeBased().everyDays(1).atHour(7).nearMinute(45).inTimezone(ZONA).create();
  ScriptApp.newTrigger("tareaDiaria").timeBased().everyDays(1).atHour(11).inTimezone(ZONA).create();
  ScriptApp.newTrigger("reporteSemanal").timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(12).inTimezone(ZONA).create();

  Logger.log("Hoja: " + ss.getUrl());
  probarAgora();
}

function crearHoja(ss, n) {
  let h = ss.getSheetByName(n);
  if (h) return h;
  h = ss.insertSheet(n);
  const cab = HOJAS[n];
  h.getRange(1, 1, 1, cab.length).setValues([cab]).setFontWeight("bold").setBackground("#1D4E3F").setFontColor("#FFFFFF");
  h.setFrozenRows(1);
  // Texto en claves, fechas y horas para que Google no las convierta
  cab.forEach(function (c, i) {
    if (/^(ID|Clave|Fecha|Hora|Semana desde|Actualizado|Alta|Baja desde|Corregido el)$/.test(c)) h.getRange(1, i + 1, h.getMaxRows(), 1).setNumberFormat("@");
  });
  if (cab[0] === "ID" && n === "Registros" || cab[0] === "Clave") h.hideColumns(1);
  return h;
}

/** Comprueba que Google puede leer las ventas de ayer en Ágora. */
function probarAgora() {
  try {
    const f = sumarDias(hoy(), -1), v = pedirVentas(f);
    Logger.log("ÁGORA OK. Ventas del " + f + " en gramos: " + JSON.stringify(v.gramos));
  } catch (e) {
    Logger.log("ÁGORA NO RESPONDE: " + e.message + ". El pesaje y la hoja funcionan igual.");
  }
}

/* ───────────── Entrada de la app ───────────── */

function doGet() { return salida({ ok: true, app: "proteina" }); }

function doPost(e) {
  let d; _productos = null;
  try { d = JSON.parse(e.postData.contents); } catch (x) { d = null; }
  if (!d || typeof d !== "object") return salida({ ok: false, error: "Petición no válida" });
  try {
    if (d.accion === "estado") return salida(estado(fechaValida(d.fecha)));
    if (d.accion === "semana") return salida({ ok: true, semana: calcularSemana(lunesDe(fechaValida(d.fecha))) });
    if (d.accion === "ventas") {
      const f = fechaValida(d.fecha);
      actualizarVentas(f); conBloqueo(function () { recalcular(f); });
      return salida(estado(f));
    }
    if (d.accion === "guardar") { conBloqueo(function () { guardar(d.registros || []); }); return salida({ ok: true }); }
    if (d.accion === "aviso") { PropertiesService.getScriptProperties().setProperty("AVISO_DIARIO", d.activo === true ? "si" : "no"); return salida({ ok: true, avisoDiario: avisoActivo() }); }
    if (d.accion === "anular") { conBloqueo(function () { anularPesaje(d); }); return salida({ ok: true }); }
    if (d.accion === "corregir") { conBloqueo(function () { corregirPesaje(d); }); return salida({ ok: true }); }
    if (d.accion === "tara") { conBloqueo(function () { corregirPesaje({ id: d.id, tara: d.tara, recipiente: d.recipiente, persona: d.persona, k: [d.id, d.marca, d.tara].join("|") }); }); return salida({ ok: true }); } // versión anterior de la app
    if (d.accion === "recipientes") { conBloqueo(function () { guardarRecipientes(d.lista || []); }); return salida({ ok: true, recipientes: leerRecipientes() }); }
    if (d.accion === "recipiente") { conBloqueo(function () { cambiarRecipientes(d.cambios || []); }); return salida({ ok: true, recipientes: leerRecipientes() }); }
    if (d.accion === "producto") { const f = fechaGuardar(d.fecha); conBloqueo(function () { cambiarProducto(d, f); }); return salida(estado(f)); }
    return salida({ ok: false, error: "Acción desconocida" });
  } catch (x) {
    return salida({ ok: false, error: x.message });
  }
}

function salida(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function prop(k) { return PropertiesService.getScriptProperties().getProperty(k) || ""; }
function conBloqueo(fn) {
  // Varios dispositivos a la vez: se guarda de uno en uno. Si no llega el turno, la app reintenta sola.
  const l = LockService.getScriptLock();
  try { l.waitLock(30000); } catch (x) { throw new Error("Otro dispositivo está guardando. Se reintenta solo."); }
  try { fn(); SpreadsheetApp.flush(); } finally { l.releaseLock(); }
}

/* ───────────── Datos en la hoja ───────────── */

function hoja(n) { return SpreadsheetApp.openById(prop("HOJA_ID")).getSheetByName(n); }
function filas(n) {
  const h = hoja(n), u = h.getLastRow();
  return u < 2 ? [] : h.getRange(2, 1, u - 1, HOJAS[n].length).getValues();
}
function texto(v, formato) { return v instanceof Date ? Utilities.formatDate(v, ZONA, formato || "yyyy-MM-dd") : String(v); }
function limpio(v, max) {
  const s = String(v == null ? "" : v).replace(/[\u0000-\u001f]/g, " ").trim().slice(0, max || 120);
  return /^[=+\-@]/.test(s) ? "'" + s : s; // que nadie meta fórmulas en la hoja
}
function numero(v) { return v === "" || v == null ? null : Number(v); }

function leerRegistros(desde, hasta) {
  return filas("Registros").map(function (r) {
    return { id: String(r[0]), fecha: texto(r[1]), hora: texto(r[2], "HH:mm"), persona: String(r[3]), tipo: r[4], producto: idProducto(r[5]), unidad: r[6],
      bruto: numero(r[7]), recipiente: String(r[8]), tara: numero(r[9]), neto: Number(r[10]), antes: numero(r[11]), motivo: String(r[12]), nota: String(r[13]), anulado: String(r[14]), ajustes: String(r[15]) };
  }).filter(function (r) { return r.fecha >= desde && r.fecha <= hasta && !r.anulado; });
}

/* ───────────── Productos ───────────── */

let _productos = null;
function productos() {
  if (_productos) return _productos;
  const f = hoja("Productos") ? filas("Productos").filter(function (r) { return r[0] && r[1]; }) : [];
  _productos = f.length ? f.map(function (r) {
    return { id: String(r[0]), nombre: String(r[1]), unidad: r[2] === "ud" ? "ud" : "g", venta: r[3] === "Sí", limpieza: r[4] === "Sí", alta: texto(r[5]), baja: texto(r[6]), sinRec: r[7] === "Sí" };
  }) : PRODUCTOS_BASE;
  return _productos;
}
function visible(p, f) { return (!p.alta || f >= p.alta) && (!p.baja || f < p.baja); }
function visiblesEn(f) { return productos().filter(function (p) { return visible(p, f); }); }
function sinTildes(t) { return String(t).normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase().replace(/\s+/g, " ").trim(); }

/** Cambia un solo producto cada vez, así dos dispositivos no se pisan. */
function cambiarProducto(d, fecha) {
  _productos = null;
  const lista = productos().map(function (p) { return Object.assign({}, p); });
  let p = lista.filter(function (x) { return x.id === d.id; })[0];
  if (d.op === "agregar") {
    const nombre = String(d.nombre || "").replace(/\s+/g, " ").trim(), clave = sinTildes(nombre);
    if (nombre.length < 2 || nombre.length > 30 || !/^[a-zñ0-9][a-zñ0-9 .'-]*$/.test(clave)) throw new Error("Nombre no válido: usa entre 2 y 30 letras o números");
    p = lista.filter(function (x) { return sinTildes(x.nombre) === clave; })[0];
    if (p && !p.baja) throw new Error(p.nombre + " ya está en el control");
    if (p) p.baja = ""; // ya existió: vuelve con su historial
    else {
      if (lista.length >= 40) throw new Error("Hay demasiados productos");
      const ud = d.unidad === "ud";
      p = { id: "p-" + clave.replace(/[^a-z0-9]+/g, "-") + "-" + Date.now().toString(36), nombre: nombre, unidad: ud ? "ud" : "g", venta: !ud && !!d.venta, limpieza: !ud && !!d.limpieza, alta: fecha, baja: "" };
      lista.push(p);
    }
  } else if (!p) throw new Error("No se encontró ese producto");
  else if (d.op === "activar") p.baja = "";
  else if (d.op === "recipiente") p.sinRec = !!d.sinRec;
  else if (d.op === "quitar") {
    if (p.baja) return; // ya lo quitó otro dispositivo
    if (lista.filter(function (x) { return !x.baja; }).length < 2) throw new Error("Tiene que quedar al menos un producto");
    p.baja = fecha;
  } else throw new Error("Acción desconocida");

  const h = crearHoja(SpreadsheetApp.openById(prop("HOJA_ID")), "Productos");
  asegurarFilas(h, lista.length);
  h.getRange(1, 1, 1, HOJAS.Productos.length).setValues([HOJAS.Productos]);
  h.getRange(2, 1, lista.length, 8).setValues(lista.map(function (x) { return [x.id, x.nombre, x.unidad, x.venta ? "Sí" : "No", x.limpieza ? "Sí" : "No", x.alta || "", x.baja || "", x.sinRec ? "Sí" : "No"]; }));
  SpreadsheetApp.flush(); _productos = null;
  if (p.baja) filas("Diario").forEach(function (r, i) { if (r[2] === p.nombre && texto(r[1]) >= p.baja) hoja("Diario").getRange(i + 2, 15).setValue("Quitado del control"); });
  else recalcular(fecha);
}

function idProducto(nombre) { const p = productos().filter(function (x) { return x.nombre === nombre; })[0]; return p ? p.id : String(nombre); }

function guardar(lista) {
  if (!lista.length) return;
  if (lista.length > 200) throw new Error("Demasiados registros juntos");
  const ya = {}; filas("Registros").forEach(function (r) { ya[String(r[0])] = 1; });
  const nuevas = [], fechas = {};
  lista.forEach(function (r) {
    const id = String(r.id || "");
    if (!idValido(id)) throw new Error("Registro no válido");
    if (ya[id]) return; // reenvío de algo ya guardado
    const p = productos().filter(function (x) { return x.id === r.producto; })[0];
    if (!p || TIPOS.indexOf(r.tipo) < 0) throw new Error("Registro no válido");
    const f = fechaGuardar(r.fecha);
    let bruto = numero(r.bruto), tara = numero(r.tara) || 0, neto;
    if (p.unidad === "g") { neto = Math.round(bruto - tara); } else { neto = bruto; tara = 0; }
    if (bruto == null || !isFinite(neto) || tara < 0 || neto < 0 || neto > 100000) throw new Error("Peso no válido en " + p.nombre);
    const antes = numero(r.antes);
    ya[id] = 1; fechas[f] = 1;
    nuevas.push([id, f, /^\d\d:\d\d$/.test(r.hora) ? r.hora : Utilities.formatDate(new Date(), ZONA, "HH:mm"), limpio(r.persona, 40), r.tipo, p.nombre, p.unidad,
      bruto, limpio(r.recipiente, 60), tara, neto, antes > 0 ? antes : "", limpio(r.motivo, 60), limpio(r.nota, 200), "", ""]);
  });
  if (!nuevas.length) return;
  const h = hoja("Registros");
  asegurarFilas(h, nuevas.length);
  h.getRange(h.getLastRow() + 1, 1, nuevas.length, nuevas[0].length).setValues(nuevas);
  SpreadsheetApp.flush();
  Object.keys(fechas).forEach(recalcularConVecinos);
}

/**
 * Corrige un pesaje ya guardado. Lo anterior no se pierde: queda en la fila, en la hoja Correcciones y en el reporte semanal.
 * Para descartar un pesaje entero, escribir un nombre en "Anulado por" en la hoja Registros.
 */
function corregirPesaje(d) {
  const f = filas("Registros"); let i = 0;
  while (i < f.length && (String(f[i][0]) !== String(d.id) || f[i][14])) i++;
  if (i === f.length) throw new Error("No se encontró ese pesaje");
  const r = f[i], g = r[6] === "g", falta = function (v) { return v === "" || v == null; };
  const b0 = Number(r[7]), t0 = Number(r[9]) || 0, n0 = Number(r[10]), a0 = Number(r[11]) || 0;
  const b = falta(d.bruto) ? b0 : Math.round(Number(d.bruto)), t = !g ? 0 : falta(d.tara) ? t0 : Math.round(Number(d.tara)), n = b - t, a = falta(d.antes) ? a0 : Math.round(Number(d.antes));
  if (!isFinite(n) || !isFinite(a) || b < 0 || t < 0 || n < 0 || n > (g ? 100000 : 50)) throw new Error("Peso no válido en " + r[5]);
  if (a > 0 && a < n) throw new Error("Peso no válido en " + r[5] + ": antes de limpiar tiene que pesar más");
  if (b === b0 && t === t0 && a === a0) return; // sin cambios o reenvío

  const u = g ? " g" : " ud", quien = limpio(d.persona, 40), motivo = limpio(d.motivo, 100).replace(/\|/g, "/"), ahora = Utilities.formatDate(new Date(), ZONA, "yyyy-MM-dd HH:mm");
  const cambios = [];
  if (b !== b0) cambios.push((g ? "balanza" : "unidades") + " de " + b0 + " a " + b + u);
  if (t !== t0) cambios.push("recipiente de " + t0 + " a " + t + u);
  if (a !== a0) cambios.push("antes de limpiar de " + a0 + " a " + a + u);
  const detalle = cambios.join(", "), linea = detalle + ". " + quien + ", " + dm(ahora.slice(0, 10)) + " " + ahora.slice(11) + (motivo ? ". " + motivo : "");

  const c = crearHoja(SpreadsheetApp.openById(prop("HOJA_ID")), "Correcciones"), clave = String(d.k || "").replace(/[^\w|:/ -]/g, "").slice(0, 120) || Utilities.getUuid();
  if (!filas("Correcciones").some(function (x) { return String(x[0]) === clave; })) {
    asegurarFilas(c, 1);
    c.getRange(c.getLastRow() + 1, 1, 1, 11).setValues([[clave, texto(r[1]), texto(r[2], "HH:mm"), r[5], r[4], n0, n, detalle, motivo, quien, ahora]]);
  }
  const h = hoja("Registros");
  h.getRange(i + 2, 8, 1, 5).setValues([[b, falta(d.recipiente) ? r[8] : limpio(d.recipiente, 60), t, n, a || ""]]);
  h.getRange(i + 2, 16).setValue(r[15] ? r[15] + " | " + linea : linea);
  SpreadsheetApp.flush();
  recalcularConVecinos(texto(r[1]));
}
/** Descarta un pesaje: deja de contar, pero sigue en la hoja y sale en el reporte. Para recuperarlo, borrar el nombre en "Anulado por". */
function anularPesaje(d) {
  const f = filas("Registros"); let i = 0;
  while (i < f.length && String(f[i][0]) !== String(d.id)) i++;
  if (i === f.length) throw new Error("No se encontró ese pesaje");
  const r = f[i]; if (r[14]) return; // ya anulado o reenvío
  const quien = limpio(d.persona, 40) || "App", motivo = limpio(d.motivo, 100).replace(/\|/g, "/"), ahora = Utilities.formatDate(new Date(), ZONA, "yyyy-MM-dd HH:mm");
  const detalle = "anulado, eran " + r[10] + (r[6] === "g" ? " g" : " ud"), clave = "anular " + r[0];
  const c = crearHoja(SpreadsheetApp.openById(prop("HOJA_ID")), "Correcciones");
  if (!filas("Correcciones").some(function (x) { return String(x[0]) === clave && String(x[10]) === ahora; })) {
    asegurarFilas(c, 1);
    c.getRange(c.getLastRow() + 1, 1, 1, 11).setValues([[clave, texto(r[1]), texto(r[2], "HH:mm"), r[5], r[4], r[10], "", detalle, motivo, quien, ahora]]);
  }
  hoja("Registros").getRange(i + 2, 15).setValue(quien);
  SpreadsheetApp.flush();
  recalcularConVecinos(texto(r[1]));
}
/** Correcciones de pesajes de esas fechas, más las hechas en esas fechas sobre pesajes anteriores (para que ninguna falte en el reporte). */
function leerCorrecciones(desde, hasta) {
  if (!hoja("Correcciones")) return [];
  return filas("Correcciones").map(function (r) {
    return { fecha: texto(r[1]), hora: texto(r[2], "HH:mm"), nombre: String(r[3]), producto: idProducto(r[3]), tipo: r[4], antes: Number(r[5]), ahora: Number(r[6]), detalle: String(r[7]), motivo: String(r[8]), persona: String(r[9]), el: texto(r[10], "yyyy-MM-dd HH:mm") };
  }).filter(function (c) { const e = c.el.slice(0, 10); return c.fecha <= hasta && (c.fecha >= desde || e >= desde && e <= hasta); });
}
// La apertura de un día sirve de cierre de emergencia del anterior, y su cierre afecta a la noche siguiente
function recalcularConVecinos(f) { [sumarDias(f, -1), f, sumarDias(f, 1)].forEach(recalcular); }

function asegurarFilas(h, n) {
  const faltan = h.getLastRow() + n - h.getMaxRows();
  if (faltan > 0) h.insertRowsAfter(h.getMaxRows(), faltan + 200);
}

/** Escribe filas por clave: actualiza las que existen y agrega las nuevas. */
function escribirPorClave(n, nuevas) {
  if (!nuevas.length) return;
  const h = hoja(n), pos = {};
  filas(n).forEach(function (r, i) { pos[String(r[0])] = i + 2; });
  const alta = [];
  nuevas.forEach(function (r) {
    if (pos[r[0]]) h.getRange(pos[r[0]], 1, 1, r.length).setValues([r]); else alta.push(r);
  });
  if (alta.length) { asegurarFilas(h, alta.length); h.getRange(h.getLastRow() + 1, 1, alta.length, alta[0].length).setValues(alta); }
}

function leerRecipientes() {
  return filas("Recipientes").map(function (r) { return { id: String(r[0]), nombre: String(r[1]), peso: Number(r[2]) }; }).filter(function (r) { return r.nombre; });
}
/** Cambia solo los recipientes indicados (peso 0 = borrar) y respeta lo que haya puesto otro dispositivo. */
function cambiarRecipientes(cambios) {
  const m = leerRecipientes();
  cambios.forEach(function (c) {
    const i = m.map(function (r) { return r.id; }).indexOf(String(c.id)), n = { id: c.id, nombre: c.nombre, peso: Number(c.peso) };
    if (n.peso === 0) { if (i >= 0) m.splice(i, 1); } else if (i >= 0) m[i] = n; else m.push(n);
  });
  guardarRecipientes(m);
}
function guardarRecipientes(lista) {
  const v = lista.slice(0, 60).map(function (r) {
    const peso = Number(r.peso);
    if (!idValido(r.id) || !(peso > 0 && peso < 20000)) throw new Error("Peso de recipiente no válido");
    return [String(r.id).slice(0, 60), limpio(r.nombre, 60), Math.round(peso)];
  });
  const h = hoja("Recipientes"), u = h.getLastRow();
  if (u > 1) h.getRange(2, 1, u - 1, 3).clearContent();
  if (v.length) h.getRange(2, 1, v.length, 3).setValues(v);
}

function leerVentas(desde, hasta) {
  const o = {};
  filas("Ventas").forEach(function (r) {
    const f = texto(r[1]); if (f < desde || f > hasta) return;
    o[f] = o[f] || { gramos: {}, raciones: {}, sin: String(r[6] || ""), hora: texto(r[5], "yyyy-MM-dd HH:mm") };
    o[f].gramos[idProducto(r[2])] = Number(r[3]); o[f].raciones[idProducto(r[2])] = Number(r[4]);
  });
  return o;
}

/* ───────────── Ventas de Ágora → gramos teóricos ───────────── */

function pedirVentas(fecha) {
  if (!prop("AGORA_URL") || !prop("AGORA_CLAVE")) throw new Error("Falta configurar Ágora");
  const r = UrlFetchApp.fetch(prop("AGORA_URL") + "/api/export/?business-day=" + fecha + "&include-processed=true&filter=Invoices",
    { headers: { "Api-Token": prop("AGORA_CLAVE"), "Accept": "application/json" }, muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) throw new Error("Ágora respondió " + r.getResponseCode());
  return gramosTeoricos(JSON.parse(r.getContentText()));
}
function actualizarVentas(fecha) {
  const v = pedirVentas(fecha), ahora = Utilities.formatDate(new Date(), ZONA, "yyyy-MM-dd HH:mm");
  conBloqueo(function () {
    escribirPorClave("Ventas", visiblesEn(fecha).filter(function (p) { return p.venta; }).map(function (p) {
      return [fecha + "|" + p.id, fecha, p.nombre, Math.round(v.gramos[p.id]), v.raciones[p.id], ahora, limpio(v.sin.join(", "), 400)];
    }));
  });
}

const RACION = { P: 50, M: 70, G: 100 };
const GRAMOS_EXTRA = 70;
const ESPECIALIDADES = [
  [/philly salmon|mr salmon|mister salmon|salm.?on fire|cream teriyaki|tasty california/, "salmon"],
  [/spicy tuna|fresh tuna|ms tuna|miss tuna|tuna burrat/, "atun"],
  [/chicken volcano|chill?i chicken|mediterranean pesto|doble tasty|farmers? bowl/, "pollo"],
  [/heura and cream/, "heura"]
];
function tamano(n) {
  if (/\b(gd|gde|grande|1000 ?ml|g)\b/i.test(n)) return "G";
  if (/\b(pq|500 ?ml)\b|peque/i.test(n)) return "P";
  if (/\b(md|med|median[oa]|750 ?ml|m)\b/i.test(n)) return "M";
  return "";
}
function proteinaDe(n) {
  // Proteínas agregadas desde la app: se reconocen por su nombre, primero la más larga
  const t = sinTildes(n), propias = productos().filter(function (p) {
    return p.venta && !PRODUCTOS_BASE.some(function (b) { return b.id === p.id; }) && new RegExp("(^|[^a-z0-9])" + sinTildes(p.nombre).replace(/[.*+?^$()|[\]{}\\-]/g, "\\$&") + "([^a-z0-9]|$)").test(t);
  }).sort(function (a, b) { return b.nombre.length - a.nombre.length; });
  if (propias.length) return propias[0].id;
  if (/ahumad|smoked/i.test(n)) return "";
  const m = [[/salm[oó]n/i, "salmon"], [/at[uú]n/i, "atun"], [/pollo/i, "pollo"], [/heura/i, "heura"], [/langostino/i, "langostino"]];
  for (let i = 0; i < m.length; i++) if (m[i][0].test(n)) return m[i][1];
  return "";
}
/** Reglas del escandallo: 50/70/100 g; Diseña tu poke, media ración por proteína; extra, 70 g; cambio en especialidad, sustituye. */
function gramosTeoricos(datos) {
  const g = {}, rac = {}, sin = {};
  productos().forEach(function (p) { if (p.venta) { g[p.id] = 0; rac[p.id] = 0; } });
  function suma(id, gramos, q) { if (!(id in g)) return; g[id] += gramos * q; rac[id] += q; }
  (datos.Invoices || []).forEach(function (f) {
    (f.InvoiceItems || []).forEach(function (t) {
      (t.Lines || []).forEach(function (l) {
        if (l.Type === "MenuHeader") return;
        const q = Number(l.Quantity) || 0, nom = l.ProductName || "", fam = l.FamilyName || "", adds = l.Addins || [];
        if (/^extra\b/i.test(nom)) { const p = proteinaDe(nom); if (p) suma(p, GRAMOS_EXTRA, q); return; }
        const cambios = [];
        adds.forEach(function (a) {
          const p = proteinaDe(a.ProductName || ""); if (!p) return;
          if (/^extra\b/i.test(a.ProductName)) suma(p, GRAMOS_EXTRA, q);
          else if (a.FamilyName === "PROTEÍNAS") cambios.push(p);
        });
        const propia = fam === "DISEÑO TU POKE", posible = ["ESPECIALIDADES", "LIMITED EDITION", "DELIVERY/TAKE AWAY"].indexOf(fam) >= 0;
        if (!propia && !posible) return;
        const tam = tamano(nom), racion = RACION[tam] || RACION.M;
        if (propia) {
          cambios.forEach(function (p) { suma(p, racion / 2, q); });
          if (!tam) sin[nom] = 1; // sin proteínas elegidas = bowl vegetal, no suma
          return;
        }
        const e = ESPECIALIDADES.filter(function (x) { return x[0].test(nom.toLowerCase()); })[0];
        if (!e) { if (fam !== "DELIVERY/TAKE AWAY" && !/koreana/i.test(nom)) sin[nom] = 1; return; }
        if (!tam) sin[nom] = 1;
        if (cambios.length) cambios.forEach(function (p) { suma(p, racion / cambios.length, q); });
        else suma(e[1], racion, q);
      });
    });
  });
  return { gramos: g, raciones: rac, sin: Object.keys(sin) };
}

/* ───────────── Cálculo del día y de la semana ───────────── */

/** Diferencia = ventas − consumo real. Negativa = falta producto. */
function calcularDia(fecha, regs, ventas) { // solo los productos que figuran ese día
  const ayer = sumarDias(fecha, -1), manana = sumarDias(fecha, 1);
  function s(f, tipo, id) {
    const l = regs.filter(function (r) { return r.fecha === f && r.tipo === tipo && r.producto === id; });
    return l.length ? l.reduce(function (a, r) { return a + r.neto; }, 0) : null;
  }
  return visiblesEn(fecha).map(function (p) {
    const o = { id: p.id, nombre: p.nombre, unidad: p.unidad, venta: p.venta };
    o.produccion = s(fecha, "produccion", p.id) || 0;
    if (p.unidad !== "g") return o;
    o.apertura = s(fecha, "apertura", p.id);
    o.merma = s(fecha, "merma", p.id) || 0;
    o.cierre = s(fecha, "cierre", p.id); o.origen = o.cierre == null ? "" : "Pesado";
    if (o.cierre == null) { const m = s(manana, "apertura", p.id); if (m != null) { o.cierre = m; o.origen = "Apertura del día siguiente"; } }
    const cAyer = s(ayer, "cierre", p.id);
    o.noche = o.apertura != null && cAyer != null ? o.apertura - cAyer : null;
    const limp = regs.filter(function (r) { return r.fecha === fecha && r.tipo === "produccion" && r.producto === p.id && r.antes > 0; });
    if (limp.length) {
      const antes = limp.reduce(function (a, r) { return a + r.antes; }, 0), despues = limp.reduce(function (a, r) { return a + r.neto; }, 0);
      o.limpieza = Math.round((antes - despues) / antes * 1000) / 10;
    }
    o.real = o.apertura != null && o.cierre != null ? o.apertura + o.produccion - o.merma - o.cierre : null;
    o.teorico = p.venta && ventas && ventas.gramos[p.id] != null ? ventas.gramos[p.id] : null;
    comparar(o);
    return o;
  });
}
function comparar(o) {
  o.dif = o.real != null && o.teorico != null ? Math.round(o.teorico - o.real) : null;
  o.pct = o.dif != null && o.teorico > 0 ? Math.round(o.dif / o.teorico * 1000) / 10 : null;
  if (o.real == null) o.estado = o.apertura == null && o.cierre == null ? "Sin pesar" : o.apertura == null ? "Apertura pendiente" : "Cierre pendiente";
  else if (o.real < 0) o.estado = "Revisar pesajes";
  else if (o.teorico == null) o.estado = o.venta ? "Sin ventas de Ágora" : "Solo consumo";
  else if (Math.abs(o.dif) > AVISO_GRAMOS && (o.pct == null || Math.abs(o.pct) > AVISO_PCT)) o.estado = o.dif < 0 ? "Falta" : "Sobra";
  else o.estado = "Cuadra";
}
function vacio(v) { return v == null ? "" : v; }

function recalcular(fecha) {
  const regs = leerRegistros(sumarDias(fecha, -1), sumarDias(fecha, 1));
  if (!regs.some(function (r) { return r.fecha === fecha; }) && !filas("Diario").some(function (r) { return texto(r[1]) === fecha; })) return;
  const dia = calcularDia(fecha, regs, leerVentas(fecha, fecha)[fecha]);
  escribirPorClave("Diario", dia.filter(function (o) { return o.unidad === "g"; }).map(function (o) {
    return [fecha + "|" + o.id, fecha, o.nombre, vacio(o.apertura), o.produccion, o.merma, vacio(o.cierre), vacio(o.real), vacio(o.teorico), vacio(o.dif), vacio(o.pct), vacio(o.noche), vacio(o.limpieza), o.origen, o.estado];
  }));
}

/** Peso habitual (mediana de las últimas 4 semanas) por tipo y producto, para avisar de números raros. Con menos de 5 pesajes no opina. */
function habituales(regs, fecha) {
  const l = {}, o = {};
  regs.forEach(function (r) { if (r.unidad === "g" && r.neto > 0 && r.fecha < fecha) { const k = r.tipo + "|" + r.producto; (l[k] = l[k] || []).push(r.neto); } });
  Object.keys(l).forEach(function (k) { if (l[k].length >= 5) o[k] = l[k].sort(function (a, b) { return a - b; })[Math.floor(l[k].length / 2)]; });
  return o;
}

function estado(fecha) {
  const ayer = sumarDias(fecha, -1), todos = leerRegistros(sumarDias(fecha, -28), sumarDias(fecha, 1)), ventas = leerVentas(ayer, fecha), v = ventas[fecha];
  const regs = todos.filter(function (r) { return r.fecha >= ayer; });
  const personas = {}; regs.forEach(function (r) { personas[r.persona] = 1; });
  return { ok: true, fecha: fecha, ahora: Date.now(), avisoDiario: avisoActivo(), productos: visiblesEn(fecha), catalogo: productos().map(function (p) { return { id: p.id, nombre: p.nombre, unidad: p.unidad, venta: p.venta, sinRec: !!p.sinRec, activo: !p.baja }; }), recipientes: leerRecipientes(), registros: regs.filter(function (r) { return r.fecha === fecha; }),
    dia: calcularDia(fecha, regs, v), habitual: habituales(todos, fecha), hoja: SpreadsheetApp.openById(prop("HOJA_ID")).getUrl(),
    ayer: { fecha: ayer, filas: calcularDia(ayer, todos, ventas[ayer]).filter(function (x) { return x.venta; }).map(function (x) { return { id: x.id, nombre: x.nombre, dif: x.dif, pct: x.pct, estado: x.estado }; }) },
    ventasHora: v ? v.hora : "", sinReconocer: v ? v.sin : "", personas: Object.keys(personas) };
}

/** Suma solo los días con apertura, cierre y ventas, para comparar siempre lo mismo con lo mismo. */
function calcularSemana(lunes) {
  const fin = sumarDias(lunes, 6), regs = leerRegistros(sumarDias(lunes, -1), sumarDias(fin, 1)), ventas = leerVentas(lunes, fin);
  const dias = []; for (let i = 0; i < 7; i++) { const f = sumarDias(lunes, i); dias.push({ fecha: f, filas: calcularDia(f, regs, ventas[f]) }); }
  const sin = {}; Object.keys(ventas).forEach(function (f) { if (ventas[f].sin) ventas[f].sin.split(", ").forEach(function (x) { sin[x] = 1; }); });
  const lista = productos().filter(function (p) { return dias.some(function (d) { return visible(p, d.fecha); }); }).map(function (p) {
    const o = { id: p.id, nombre: p.nombre, unidad: p.unidad, venta: p.venta, dias: 0, posibles: 0, real: null, teorico: null, merma: 0, produccion: 0, limpieza: null, noche: 0 };
    const limp = [];
    dias.forEach(function (d) {
      const x = d.filas.filter(function (y) { return y.id === p.id; })[0]; if (!x) return;
      o.posibles++; o.produccion += x.produccion; if (p.unidad !== "g") return;
      o.merma += x.merma; if (x.noche != null) o.noche += x.noche; if (x.limpieza != null) limp.push(x.limpieza);
      if (x.real == null || x.real < 0 || (p.venta && x.teorico == null)) return;
      o.dias++; o.real = (o.real || 0) + x.real; if (p.venta) o.teorico = (o.teorico || 0) + x.teorico;
    });
    if (limp.length) o.limpieza = Math.round(limp.reduce(function (a, b) { return a + b; }, 0) / limp.length * 10) / 10;
    if (p.unidad === "g") { comparar(o); if (!o.dias) o.estado = "Sin días completos"; }
    return o;
  });
  return { lunes: lunes, domingo: fin, productos: lista, correcciones: leerCorrecciones(lunes, fin), sinReconocer: Object.keys(sin),
    dias: dias.map(function (d) { return { fecha: d.fecha, filas: d.filas.filter(function (x) { return x.venta; }).map(function (x) { return { id: x.id, dif: x.dif, pct: x.pct, estado: x.estado }; }) }; }) };
}

/* ───────────── Tareas automáticas ───────────── */

function tareaDiaria() {
  for (let i = 3; i >= 1; i--) {
    const f = sumarDias(hoy(), -i);
    try { actualizarVentas(f); } catch (e) { Logger.log(f + ": " + e.message); }
    conBloqueo(function () { recalcular(f); });
  }
  // En el repaso de las 11, con la apertura de hoy ya pesada, avisa si ayer quedó algo por mirar
  if (Number(Utilities.formatDate(new Date(), ZONA, "HH")) >= 10) try { avisarAyer(); } catch (e) { Logger.log("Aviso: " + e.message); }
}
/** Se enciende y se apaga desde los ajustes de la app. De entrada está apagado. */
function avisoActivo() { return prop("AVISO_DIARIO") === "si"; }
/** Correo solo si ayer faltó un pesaje o la diferencia fue alta. Uno al día como mucho. */
function avisarAyer() {
  const f = sumarDias(hoy(), -1); if (!avisoActivo() || prop("AVISO_ENVIADO") === f) return;
  const regs = leerRegistros(sumarDias(f, -1), sumarDias(f, 1)), v = leerVentas(f, f)[f], pesado = regs.some(function (r) { return r.fecha === f; });
  if (!pesado && !(v && Object.keys(v.gramos).some(function (k) { return v.gramos[k] > 0; }))) return; // local cerrado
  const dia = calcularDia(f, regs, v).filter(function (x) { return x.unidad === "g"; });
  const falta = dia.filter(function (x) { return /pendiente|Sin pesar/.test(x.estado); }), dif = dia.filter(function (x) { return /^(Falta|Sobra|Revisar)/.test(x.estado); });
  if (!falta.length && !dif.length && v) return;
  const l = dif.map(function (x) { return x.estado === "Revisar pesajes" ? x.nombre + ": el consumo sale negativo. Revisa los pesajes." : x.nombre + ": " + (x.dif < 0 ? "faltan " : "sobran ") + kg(Math.abs(x.dif)) + (x.pct == null ? "" : " (" + pc(x.pct) + ")") + "."; });
  if (!pesado) l.push("No se pesó nada en todo el día.");
  else falta.forEach(function (x) { l.push(x.nombre + ": " + ({ "Apertura pendiente": "faltó pesar la apertura.", "Cierre pendiente": "falta el cierre, y hoy todavía no se ha pesado la apertura." }[x.estado] || "no se pesó.")); });
  if (!v) l.push("No se han podido leer las ventas de Ágora.");
  const res = [dif.length ? dif.map(function (x) { return x.nombre.toLowerCase(); }).join(", ") + " con diferencia" : "", falta.length ? (falta.length === 1 ? "1 producto" : falta.length + " productos") + " sin completar" : "", v ? "" : "sin ventas"].filter(String).join(" y ");
  MailApp.sendEmail({ to: prop("CORREOS"), name: "Control de proteína · Tasty Poke Mataró", subject: "Proteína, aviso del " + dm(f) + ": " + res,
    htmlBody: '<div style="font-family:Arial,Helvetica,sans-serif;font-size:14px;color:#1c2723;max-width:640px"><h2 style="color:#1D4E3F;margin:0 0 8px">Aviso del ' + dm(f) + '</h2><ul style="padding-left:18px;line-height:1.6"><li>' + l.map(esc).join("</li><li>") + '</li></ul><p><a href="' + APP + '" style="color:#1D4E3F;font-weight:bold">Abrir la app</a></p></div>' });
  PropertiesService.getScriptProperties().setProperty("AVISO_ENVIADO", f);
}
function reporteSemanal() { enviarReporte(sumarDias(lunesDe(hoy()), -7)); }
/** Para probar el correo sin esperar al lunes: envía la semana en curso. */
function probarReporte() { enviarReporte(lunesDe(hoy())); }

function enviarReporte(lunes) {
  let fallo = "";
  for (let i = 0; i < 7; i++) {
    const f = sumarDias(lunes, i); if (f > hoy()) break;
    try { actualizarVentas(f); } catch (e) { fallo = e.message; }
    conBloqueo(function () { recalcular(f); });
  }
  const s = calcularSemana(lunes);
  conBloqueo(function () {
    escribirPorClave("Semanal", s.productos.filter(function (p) { return p.unidad === "g"; }).map(function (p) {
      return [lunes + "|" + p.id, lunes, p.nombre, p.dias, vacio(p.real), vacio(p.teorico), vacio(p.dif), vacio(p.pct), p.merma, p.estado, s.correcciones.filter(function (c) { return c.producto === p.id; }).length];
    }));
  });
  MailApp.sendEmail({ to: prop("CORREOS"), name: "Control de proteína · Tasty Poke Mataró", subject: asunto(s),
    htmlBody: correoHtml(s, fallo, SpreadsheetApp.openById(prop("HOJA_ID")).getUrl()) });
}
function asunto(s) {
  const f = s.productos.filter(function (p) { return p.estado === "Falta"; }).sort(function (a, b) { return a.dif - b.dif; });
  const r = f.length ? "falta " + f.map(function (p) { return p.nombre.toLowerCase() + " (" + kg(-p.dif) + ")"; }).join(", ")
    : s.productos.some(function (p) { return p.venta && p.dias; }) ? "sin faltantes" : "sin datos completos";
  return "Proteína, semana del " + dm(s.lunes) + " al " + dm(s.domingo) + ": " + r;
}
function dm(f) { return f.slice(8) + "/" + f.slice(5, 7); }
function kg(g) { return (g / 1000).toFixed(2).replace(".", ",") + " kg"; }
function kgs(g) { return (g > 0 ? "+" : g < 0 ? "−" : "") + kg(Math.abs(g)); }
function pc(v) { return v == null ? "" : (v > 0 ? "+" : v < 0 ? "−" : "") + String(Math.abs(v)).replace(".", ",") + " %"; }
function esc(t) { return String(t).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;"); }

function correoHtml(s, fallo, url) {
  const th = 'style="padding:8px 10px;text-align:right;font-size:12px;color:#5b6b63;border-bottom:2px solid #1D4E3F"', td = 'style="padding:9px 10px;text-align:right;border-bottom:1px solid #E4EFE9;white-space:nowrap"';
  const izq = function (x) { return x.replace("text-align:right", "text-align:left"); };
  const color = { "Falta": "#B3261E", "Sobra": "#8A5A00", "Cuadra": "#1D6B4F" };
  const prot = s.productos.filter(function (p) { return p.venta; }), solos = s.productos.filter(function (p) { return p.unidad === "g" && !p.venta && p.real != null; }), uds = s.productos.filter(function (p) { return p.unidad === "ud"; });
  let h = '<div style="font-family:Arial,Helvetica,sans-serif;font-size:14px;color:#1c2723;max-width:640px"><h2 style="color:#1D4E3F;margin:0 0 4px">Control de proteína</h2><p style="margin:0 0 16px;color:#5b6b63">Semana del ' + dm(s.lunes) + " al " + dm(s.domingo) + "</p>";
  h += '<table cellspacing="0" style="border-collapse:collapse;width:100%"><tr><th ' + izq(th) + ">Producto</th><th " + th + ">Días</th><th " + th + ">Consumo real</th><th " + th + ">Según ventas</th><th " + th + ">Diferencia</th><th " + izq(th) + ">Estado</th></tr>";
  prot.forEach(function (p) {
    h += "<tr><td " + izq(td) + "><b>" + esc(p.nombre) + "</b></td><td " + td + ">" + p.dias + "/" + p.posibles + "</td><td " + td + ">" + (p.real == null ? "—" : kg(p.real)) + "</td><td " + td + ">" + (p.teorico == null ? "—" : kg(p.teorico)) + "</td><td " + td + ">" + (p.dif == null ? "—" : kgs(p.dif) + (p.pct == null ? "" : " (" + pc(p.pct) + ")")) + "</td><td " + izq(td) + '><b style="color:' + (color[p.estado] || "#5b6b63") + '">' + p.estado + "</b></td></tr>";
  });
  h += '</table><p style="font-size:12px;color:#5b6b63">Diferencia negativa = se gastó más de lo que explican las ventas. Solo se suman los días con apertura, cierre y ventas de Ágora.</p>';
  const notas = [];
  prot.forEach(function (p) { if (p.limpieza != null) notas.push(p.nombre + ": pierde de media un " + String(p.limpieza).replace(".", ",") + " % al limpiarlo."); });
  const mermas = s.productos.filter(function (p) { return p.unidad === "g" && p.merma > 0; });
  if (mermas.length) notas.push("Merma anotada: " + mermas.map(function (p) { return p.nombre.toLowerCase() + " " + kg(p.merma); }).join(", ") + ".");
  s.productos.forEach(function (p) { if (p.unidad === "g" && Math.abs(p.noche) > AVISO_GRAMOS) notas.push(p.nombre + ": entre el cierre y la apertura siguiente hay " + kgs(p.noche) + " en la semana."); });
  solos.forEach(function (p) { notas.push(p.nombre + ": " + kg(p.real) + " consumidos en " + p.dias + " días."); });
  if (uds.some(function (p) { return p.produccion; })) notas.push("Unidades abiertas: " + uds.map(function (p) { return p.nombre.toLowerCase() + " " + p.produccion; }).join(", ") + ".");
  const incompletos = prot.filter(function (p) { return p.dias < p.posibles; });
  if (incompletos.length) notas.push("Faltan días completos: " + incompletos.map(function (p) { return p.nombre.toLowerCase() + " " + (p.posibles - p.dias); }).join(", ") + ".");
  if (s.sinReconocer.length) notas.push("Platos de Ágora que la app no reconoce y no están bien contados: " + s.sinReconocer.join(", ") + ".");
  if (fallo) notas.push("Ágora no respondió para algún día (" + fallo + ").");
  if (notas.length) h += "<ul style=\"padding-left:18px;line-height:1.6\"><li>" + notas.map(esc).join("</li><li>") + "</li></ul>";
  if (s.correcciones.length) {
    h += '<h3 style="color:#1D4E3F;margin:18px 0 4px">Pesajes corregidos o anulados: ' + s.correcciones.length + '</h3><ul style="padding-left:18px;line-height:1.6">' + s.correcciones.map(function (c) {
      return "<li>" + esc(dm(c.fecha) + " " + c.hora + ", " + c.nombre + ", " + (c.tipo === "produccion" ? "producción" : c.tipo) + ": " + c.detalle + ". " + c.persona + ", el " + dm(c.el.slice(0, 10)) + " a las " + c.el.slice(11) + (c.motivo ? ". Motivo: " + c.motivo : "")) + "</li>";
    }).join("") + "</ul>";
  }
  return h + '<p><a href="' + url + '" style="color:#1D4E3F;font-weight:bold">Abrir la hoja con el detalle por día</a></p></div>';
}

/* ───────────── Fechas ───────────── */

function hoy() { return Utilities.formatDate(new Date(), ZONA, "yyyy-MM-dd"); }
function fechaValida(f) { if (!/^20\d\d-(0[1-9]|1[0-2])-\d\d$/.test(String(f)) || sumarDias(String(f), 0) !== String(f)) throw new Error("Fecha no válida"); return String(f); }
/** Para guardar: ni días que no existen ni días futuros (móvil con la fecha mal puesta). */
function fechaGuardar(f) { f = fechaValida(f); if (f > hoy()) throw new Error("Fecha no válida: revisa la fecha y la hora del dispositivo"); return f; }
/** Los identificadores los crea la app: solo letras, números y guiones, para que nadie meta fórmulas en la hoja. */
function idValido(v) { return /^[\w-]{1,60}$/.test(String(v)); }
function sumarDias(f, n) { const p = f.split("-"); return new Date(Date.UTC(+p[0], +p[1] - 1, +p[2] + n)).toISOString().slice(0, 10); }
function lunesDe(f) { const p = f.split("-"), d = new Date(Date.UTC(+p[0], +p[1] - 1, +p[2])).getUTCDay(); return sumarDias(f, -((d + 6) % 7)); }
