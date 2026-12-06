/**
 * Ventas del POS para el cuadre del cierre de inventario.
 *
 * Lee la pestaña «Productos» de la hoja «Cierres Profugos» (la que llena el correo del POS)
 * y devuelve cuánto se vendió de cada producto del bar entre dos fechas de venta.
 *
 * CÓMO INSTALARLO (en el mismo proyecto de script.google.com que ya tenés):
 *  1) Archivo nuevo (+ → Secuencia de comandos) llamado ventas, y pegá TODO este archivo.
 *  2) En Código.gs, dentro de doPost, justo DESPUÉS del bloque que revisa la clave
 *       if (d.clave !== CLAVE) { ... }
 *     pegá esta línea:
 *       if (d.accion === "ventas") return salida(ventasPorProducto(d.desde, d.hasta));
 *  3) Implementar → Administrar implementaciones → lápiz → Versión: «Nueva versión» → Implementar.
 *     La URL del script no cambia.
 *
 * La cuenta que publica el script (orlesep@gmail.com) tiene que poder ver la hoja Cierres Profugos.
 */
const CIERRES_ID = "11mM0gjOxPiz74QcUHCuZufeFvP_3uYRL4ul2BELBgPY";

function ventasPorProducto(desde, hasta) {
  const fmt = /^\d{4}-\d{2}-\d{2}$/;
  if (!fmt.test(String(desde)) || !fmt.test(String(hasta))) {
    return { ok: false, error: "Las fechas de ventas no son válidas." };
  }
  let hoja;
  try {
    hoja = SpreadsheetApp.openById(CIERRES_ID).getSheetByName("Productos");
  } catch (err) {
    return { ok: false, error: "No pude abrir la hoja Cierres Profugos: " + err.message };
  }
  if (!hoja) return { ok: false, error: "No encontré la pestaña Productos en Cierres Profugos." };

  const ult = hoja.getLastRow();
  const productos = {};
  const turnos = {};
  if (ult >= 2) {
    // Solo las últimas filas (unos 45 turnos); la pestaña crece cada día.
    const ini = Math.max(2, ult - 7999);
    const datos = hoja.getRange(ini, 1, ult - ini + 1, 6).getValues();
    datos.forEach(function (r) {
      const f = fechaVenta_(r[0]);
      if (!f || f < desde || f > hasta) return;
      turnos[f + "|" + r[1]] = { fecha: f, turno: String(r[1]) };
      // Solo bebidas del bar: sin restaurante ni consumo de empleados.
      if (String(r[5] || "").toUpperCase().indexOf("BAR") < 0) return;
      const nombre = String(r[2] || "").trim();
      const cant = Number(String(r[3]).replace(/,/g, ""));
      if (!nombre || isNaN(cant)) return;
      productos[nombre] = (productos[nombre] || 0) + cant;
    });
  }
  const lista = Object.keys(turnos).map(function (k) { return turnos[k]; });
  lista.sort(function (a, b) { return a.fecha < b.fecha ? -1 : a.fecha > b.fecha ? 1 : Number(a.turno) - Number(b.turno); });
  return { ok: true, desde: desde, hasta: hasta, productos: productos, turnos: lista };
}

// La fecha puede venir como fecha de Google Sheets o como texto 2026-12-05.
function fechaVenta_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, "America/Tegucigalpa", "yyyy-MM-dd");
  const s = String(v || "").trim();
  return /^\d{4}-\d{2}-\d{2}/.test(s) ? s.slice(0, 10) : "";
}
