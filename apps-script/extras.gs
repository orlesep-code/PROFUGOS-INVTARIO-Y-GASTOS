/**
 * EXTRAS de la app de inventario de Prófugos: informes, correo a quien elijas (con PDF) y cuadres.
 *
 * CÓMO INSTALARLO (en el mismo proyecto de script.google.com que ya tenés):
 *  1) Toca «+» → Secuencia de comandos, ponle de nombre extras y pega TODO este archivo.
 *  2) Abre Código.gs. Dentro de doPost, busca el bloque que revisa la clave:
 *        if (d.clave !== CLAVE) { ... }
 *     y justo DEBAJO de ese bloque pega esta línea (una sola vez):
 *        if (d.accion && EXTRAS[d.accion]) return salida(EXTRAS[d.accion](d));
 *  3) Guarda. Implementar → Administrar implementaciones → lápiz → Versión: «Nueva versión» → Implementar.
 *     La primera vez Google pide permiso para enviar correos: acéptalo. La URL no cambia.
 *
 * No toca lo que ya funciona: conteos, gastos, compras y ventas siguen igual.
 */
const X_CIERRES_ID = "11mM0gjOxPiz74QcUHCuZufeFvP_3uYRL4ul2BELBgPY";
const X_INV_ID = "1KAR5JjIlTzduMF-lj6zz2AsAaRe75Gfe_ddQpQa25uo";
const X_CAJA_ID = "1XcVOfvUITeRhjUhY5KWpx7OkA12NgaianrEYN_7vWuI";
const X_TZ = "America/Tegucigalpa";
const X_CUADRE_COLS = ["Fecha", "Turnos", "Momento", "Responsable", "Categoría", "Producto", "Unidad",
  "Inicio", "Compras", "Vendido POS", "Debería haber", "Contado", "Diferencia", "Sencillos", "Dobles", "Botellas"];

const EXTRAS = {
  ping: function () { return { ok: true, extras: 2 }; },
  correo: function (d) { return xCorreo_(d); },
  cuadre: function (d) { return xCuadre_(d); },
  informe: function (d) { return xInforme_(d); }
};

/* ---------- Correo a los destinatarios que elige la app, con PDF adjunto ---------- */
function xCorreo_(d) {
  const re = /^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/;
  const to = (d.to || []).map(function (x) { return String(x).trim(); }).filter(function (x) { return re.test(x); });
  if (!to.length) return { ok: false, error: "No hay ningún correo válido." };
  if (to.length > 15) return { ok: false, error: "Máximo 15 correos por envío." };
  const asunto = String(d.subject || "Informe Prófugos").slice(0, 200);
  const html = String(d.html || "");
  const opts = { to: to.join(","), subject: asunto, body: String(d.text || ""), htmlBody: html, name: "Prófugos" };
  if (d.pdf && html) {
    try {
      const doc = '<html><head><meta charset="utf-8"></head><body style="font-family:Arial,sans-serif">' + html + "</body></html>";
      const nombre = asunto.replace(/[^\wáéíóúñÁÉÍÓÚÑ \-]/g, "").trim() || "Informe";
      opts.attachments = [Utilities.newBlob(doc, "text/html", nombre + ".html").getAs("application/pdf").setName(nombre + ".pdf")];
    } catch (err) {
      // Si el PDF falla, el correo sale igual sin adjunto.
    }
  }
  try {
    MailApp.sendEmail(opts);
  } catch (err) {
    return { ok: false, error: "Gmail no pudo enviar: " + err.message };
  }
  return { ok: true, enviados: to.length, pdf: !!opts.attachments };
}

/* ---------- Cuadre de cada cierre (debería haber vs contado) ---------- */
function xCuadre_(d) {
  const filas = d.filas || [];
  if (!filas.length) return { ok: true, cuadre: 0 };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.openById(X_INV_ID);
    let h = ss.getSheetByName("Cuadres");
    if (!h) {
      h = ss.insertSheet("Cuadres");
      h.getRange(1, 1, 1, X_CUADRE_COLS.length).setValues([X_CUADRE_COLS]).setFontWeight("bold");
      h.setFrozenRows(1);
    }
    const datos = filas.map(function (f) {
      const r = f.slice(0, X_CUADRE_COLS.length);
      while (r.length < X_CUADRE_COLS.length) r.push("");
      return r;
    });
    h.getRange(h.getLastRow() + 1, 1, datos.length, X_CUADRE_COLS.length).setValues(datos);
    return { ok: true, cuadre: datos.length };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- Informe: ventas (cierres del POS), gastos y cuadres entre dos fechas ---------- */
function xInforme_(d) {
  const fmt = /^\d{4}-\d{2}-\d{2}$/;
  const desde = String(d.desde || ""), hasta = String(d.hasta || "");
  if (!fmt.test(desde) || !fmt.test(hasta) || desde > hasta) return { ok: false, error: "Fechas no válidas." };
  const dias = {};
  const dia = function (f) {
    return dias[f] || (dias[f] = { fecha: f, ventas: 0, alimentos: 0, bebidas: 0, otros: 0, turnos: 0, gastos: 0, revisar: 0 });
  };
  const out = { ok: true, desde: desde, hasta: hasta, gastos: [], gastosCat: {}, cuadres: [], avisos: [] };

  // Ventas: pestaña Turnos (Fecha de venta, Turno, Correo, Total, Alimentos, Bebidas, Otros, Estado)
  try {
    const t = SpreadsheetApp.openById(X_CIERRES_ID).getSheetByName("Turnos");
    const n = t.getLastRow();
    if (n > 1) {
      t.getRange(2, 1, n - 1, 8).getValues().forEach(function (r) {
        const f = xFecha_(r[0]);
        if (!f || f < desde || f > hasta) return;
        const x = dia(f);
        const est = String(r[7] || "").toUpperCase();
        if (est === "REVISAR") { x.revisar++; return; }
        x.turnos++;
        x.ventas += xNum_(r[3]); x.alimentos += xNum_(r[4]); x.bebidas += xNum_(r[5]); x.otros += xNum_(r[6]);
      });
    }
  } catch (err) {
    out.avisos.push("Ventas: " + err.message);
  }

  // Gastos: Caja diaria → Diario (Fecha, Concepto, Categoría, Pago, Entrada, Salida)
  try {
    const g = SpreadsheetApp.openById(X_CAJA_ID).getSheetByName("Diario");
    const n = g.getLastRow();
    if (n > 1) {
      g.getRange(2, 1, n - 1, 6).getValues().forEach(function (r) {
        const f = xFecha_(r[0]);
        const m = xNum_(r[5]);
        if (!f || f < desde || f > hasta || !(m > 0)) return;
        dia(f).gastos += m;
        const cat = String(r[2] || "Otro");
        out.gastosCat[cat] = (out.gastosCat[cat] || 0) + m;
        out.gastos.push([f, String(r[1] || ""), cat, String(r[3] || ""), m]);
      });
    }
  } catch (err) {
    out.avisos.push("Gastos: " + err.message);
  }

  // Cuadres guardados por la app
  try {
    const c = SpreadsheetApp.openById(X_INV_ID).getSheetByName("Cuadres");
    if (c && c.getLastRow() > 1) {
      c.getRange(2, 1, c.getLastRow() - 1, X_CUADRE_COLS.length).getValues().forEach(function (r) {
        const f = xFecha_(r[0]);
        if (!f || f < desde || f > hasta) return;
        r[0] = f;
        out.cuadres.push(r.map(function (v) { return v instanceof Date ? xFecha_(v) : v; }));
      });
    }
  } catch (err) {
    out.avisos.push("Cuadres: " + err.message);
  }

  out.dias = Object.keys(dias).sort().map(function (k) {
    const x = dias[k];
    ["ventas", "alimentos", "bebidas", "otros", "gastos"].forEach(function (p) { x[p] = Math.round(x[p] * 100) / 100; });
    return x;
  });
  return out;
}

// Acepta fecha de Sheets, "2026-12-05" o "05/12/2026".
function xFecha_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, X_TZ, "yyyy-MM-dd");
  const s = String(v || "").trim();
  let m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return m[1] + "-" + m[2] + "-" + m[3];
  m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (m) return m[3] + "-" + ("0" + m[2]).slice(-2) + "-" + ("0" + m[1]).slice(-2);
  return "";
}

// "L 13,164.00" → 13164
function xNum_(v) {
  if (typeof v === "number") return v;
  const n = Number(String(v || "").replace(/[^0-9.\-]/g, ""));
  return isNaN(n) ? 0 : n;
}
