/**
 * Ganancia por producto para los Informes de la app.
 *
 * Lee la pestaña «Productos» de la hoja «Cierres Profugos» y devuelve, entre dos fechas de venta,
 * cuánto se vendió de cada producto (cantidad y total en lempiras) y de qué grupo es.
 *
 * CÓMO INSTALARLO (en el mismo proyecto de script.google.com que ya tenés):
 *  1) Archivo nuevo (+ → Secuencia de comandos) llamado ganancia, y pegá TODO este archivo.
 *  2) En Código.gs, dentro de doPost, justo DESPUÉS del bloque que revisa la clave
 *       if (d.clave !== CLAVE) { ... }
 *     pegá esta línea:
 *       if (d.accion === "ganancia") return salida(gananciaPorProducto(d.desde, d.hasta));
 *  3) Implementar → Administrar implementaciones → lápiz → Versión: «Nueva versión» → Implementar.
 *     La URL del script no cambia.
 */
const GAN_CIERRES_ID = "11mM0gjOxPiz74QcUHCuZufeFvP_3uYRL4ul2BELBgPY";

function gananciaPorProducto(desde, hasta) {
  const fmt = /^\d{4}-\d{2}-\d{2}$/;
  if (!fmt.test(String(desde)) || !fmt.test(String(hasta))) {
    return { ok: false, error: "Las fechas no son válidas." };
  }
  let hoja;
  try {
    hoja = SpreadsheetApp.openById(GAN_CIERRES_ID).getSheetByName("Productos");
  } catch (err) {
    return { ok: false, error: "No pude abrir la hoja Cierres Profugos: " + err.message };
  }
  if (!hoja) return { ok: false, error: "No encontré la pestaña Productos en Cierres Profugos." };

  const ult = hoja.getLastRow();
  const prods = {};
  if (ult >= 2) {
    const ini = Math.max(2, ult - 19999);
    const datos = hoja.getRange(ini, 1, ult - ini + 1, 6).getValues();
    datos.forEach(function (r) {
      const f = ganFecha_(r[0]);
      if (!f || f < desde || f > hasta) return;
      const nombre = String(r[2] || "").trim();
      if (!nombre) return;
      const grupo = String(r[5] || "").trim();
      const cant = ganNum_(r[3]);
      const total = ganNum_(r[4]);
      const k = grupo + "|" + nombre;
      if (!prods[k]) prods[k] = { n: nombre, g: grupo, q: 0, t: 0 };
      prods[k].q += cant;
      prods[k].t += total;
    });
  }
  const lista = Object.keys(prods).map(function (k) { return prods[k]; });
  return { ok: true, ganancia: true, desde: desde, hasta: hasta, productos: lista };
}

function ganNum_(v) {
  if (typeof v === "number") return v;
  const n = Number(String(v || "").replace(/[^0-9.\-]/g, ""));
  return isNaN(n) ? 0 : n;
}

function ganFecha_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, "America/Tegucigalpa", "yyyy-MM-dd");
  const s = String(v || "").trim();
  return /^\d{4}-\d{2}-\d{2}/.test(s) ? s.slice(0, 10) : "";
}
