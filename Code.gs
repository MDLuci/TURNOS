/**
 * BACKEND GOOGLE SHEETS — CONSOLIDADO DE TURNOS MÉDICOS & PILA (COP)
 * Instrucciones:
 * 1. Abre una hoja nueva en Google Sheets (sheets.new) y nómbrala "Turnos Médicos".
 * 2. Ve a Extensiones > Apps Script.
 * 3. Borra el contenido actual y pega todo este código.
 * 4. (Opcional) Define una clave personal en SECRET_TOKEN (ej: "mi-clave-2026") y pon la misma en la app.
 * 5. Haz clic en Implementar > Nueva implementación > Tipo: Aplicación web.
 *    - Ejecutar como: Yo
 *    - Quién tiene acceso: Cualquier persona
 * 6. Copia la URL terminada en /exec y pégala en el botón "☁️ Google Sheets" de tu app.
 */

const SECRET_TOKEN = ""; // Opcional: pon un PIN o clave aquí si quieres proteger el acceso
const SHEET_TURNOS = "Turnos";
const SHEET_CONFIG = "Configuracion";

function getOrInitSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let shTurnos = ss.getSheetByName(SHEET_TURNOS);
  if (!shTurnos) {
    shTurnos = ss.insertSheet(SHEET_TURNOS);
    shTurnos.appendRow([
      "ID", "Año", "Mes", "Día", "Fecha", "Sede", "Tipo_Turno", "Horas", "Notas", "Actualizado"
    ]);
    const header = shTurnos.getRange(1, 1, 1, 10);
    header.setFontWeight("bold").setBackground("#1E293B").setFontColor("#FFFFFF");
    shTurnos.setFrozenRows(1);
  }

  let shConfig = ss.getSheetByName(SHEET_CONFIG);
  if (!shConfig) {
    shConfig = ss.insertSheet(SHEET_CONFIG);
    shConfig.appendRow(["Clave", "Valor_JSON", "Actualizado"]);
    const headerC = shConfig.getRange(1, 1, 1, 3);
    headerC.setFontWeight("bold").setBackground("#1E293B").setFontColor("#FFFFFF");
    shConfig.setFrozenRows(1);
  }

  return { shTurnos, shConfig };
}

function validateToken_(token) {
  if (!SECRET_TOKEN) return true;
  return String(token || "") === String(SECRET_TOKEN);
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function readAllData_() {
  const { shTurnos, shConfig } = getOrInitSheets_();

  const lastRowT = shTurnos.getLastRow();
  const shifts = [];
  if (lastRowT >= 2) {
    const values = shTurnos.getRange(2, 1, lastRowT - 1, 10).getValues();
    for (let i = 0; i < values.length; i++) {
      const r = values[i];
      if (!r[0] && !r[5]) continue;
      shifts.push({
        id: String(r[0] || ("sh-" + i)),
        year: Number(r[1]),
        month: Number(r[2]),
        day: Number(r[3]),
        sede: String(r[5] || "CPO BOGOTÁ"),
        type: String(r[6] || "D"),
        hours: Number(r[7] || 0),
        notes: String(r[8] || "")
      });
    }
  }

  let config = null;
  let updatedAt = "";
  const lastRowC = shConfig.getLastRow();
  if (lastRowC >= 2) {
    const cVals = shConfig.getRange(2, 1, lastRowC - 1, 3).getValues();
    for (let i = 0; i < cVals.length; i++) {
      if (cVals[i][0] === "pila_config" && cVals[i][1]) {
        try { config = JSON.parse(cVals[i][1]); } catch (err) {}
      }
      if (cVals[i][0] === "last_sync" && cVals[i][1]) {
        updatedAt = String(cVals[i][1]);
      }
    }
  }

  return { ok: true, shifts: shifts, config: config, updatedAt: updatedAt };
}

function doGet(e) {
  try {
    const token = (e && e.parameter && e.parameter.token) ? e.parameter.token : "";
    if (!validateToken_(token)) {
      return jsonResponse_({ ok: false, error: "Token inválido" });
    }
    const action = (e && e.parameter && e.parameter.action) ? e.parameter.action : "get_all";
    if (action === "ping") {
      getOrInitSheets_();
      return jsonResponse_({ ok: true, message: "Conexión exitosa con Google Sheets" });
    }
    return jsonResponse_(readAllData_());
  } catch (err) {
    return jsonResponse_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : "{}";
    const payload = JSON.parse(raw);

    if (!validateToken_(payload.token)) {
      return jsonResponse_({ ok: false, error: "Token inválido" });
    }

    if (payload.action === "ping") {
      getOrInitSheets_();
      return jsonResponse_({ ok: true, message: "Conexión POST exitosa" });
    }

    const { shTurnos, shConfig } = getOrInitSheets_();
    const nowIso = new Date().toISOString();

    if (Array.isArray(payload.shifts)) {
      // Ordenar cronológicamente antes de guardar en la hoja
      const sorted = payload.shifts.slice().sort(function(a, b) {
        return (a.year - b.year) || (a.month - b.month) || (a.day - b.day) || String(a.sede).localeCompare(String(b.sede));
      });

      const lastRow = shTurnos.getLastRow();
      if (lastRow >= 2) {
        shTurnos.getRange(2, 1, lastRow - 1, 10).clearContent();
      }

      if (sorted.length > 0) {
        const rows = sorted.map(function(s) {
          const y = Number(s.year);
          const m = Number(s.month);
          const d = Number(s.day);
          const pad = function(n) { return n < 10 ? "0" + n : String(n); };
          const fechaStr = y + "-" + pad(m) + "-" + pad(d);
          return [
            String(s.id || ""),
            y,
            m,
            d,
            fechaStr,
            String(s.sede || ""),
            String(s.type || ""),
            Number(s.hours || 0),
            String(s.notes || ""),
            nowIso
          ];
        });
        shTurnos.getRange(2, 1, rows.length, 10).setValues(rows);
      }
    }

    // Guardar configuración PILA y marca de tiempo
    const configRows = [
      ["last_sync", nowIso, nowIso]
    ];
    if (payload.config) {
      configRows.push(["pila_config", JSON.stringify(payload.config), nowIso]);
    }

    const lastRowC = shConfig.getLastRow();
    if (lastRowC >= 2) {
      shConfig.getRange(2, 1, lastRowC - 1, 3).clearContent();
    }
    shConfig.getRange(2, 1, configRows.length, 3).setValues(configRows);

    return jsonResponse_({
      ok: true,
      count: Array.isArray(payload.shifts) ? payload.shifts.length : 0,
      updatedAt: nowIso
    });
  } catch (err) {
    return jsonResponse_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}
