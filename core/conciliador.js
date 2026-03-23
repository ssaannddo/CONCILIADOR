const XLSX = require("xlsx");
const ExcelJS = require("exceljs");

function die(msg) {
  throw new Error(msg);
}

function normalizeRFC(v) {
  if (v == null) return "";
  return String(v).trim().toUpperCase();
}

function toNumber(v) {
  if (v == null) return 0;
  if (typeof v === "number") return v;

  const s = String(v).trim();
  if (s === "" || s === "-") return 0;

  const cleaned = s
    .replace(/[$€£¥]/g, "")
    .replace(/[%]/g, "")
    .replace(/[^\d.,()\-]/g, "")
    .replace(/,/g, "")
    .replace(/\s+/g, "");

  if (/^\(\d+(\.\d+)?\)$/.test(cleaned)) {
    return -Number(cleaned.replace(/[()]/g, ""));
  }

  const n = Number(cleaned);
  return Number.isFinite(n) ? n : 0;
}

function toDate(v) {
  if (v == null || v === "") return null;
  if (v instanceof Date && !isNaN(v)) return v;

  if (typeof v === "number") {
    const o = XLSX.SSF.parse_date_code(v);
    if (!o) return null;
    return new Date(o.y, o.m - 1, o.d);
  }

  const s = String(v).trim();
  const m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})(?:\s+.*)?$/);
  if (m) {
    const dd = parseInt(m[1], 10);
    const mm = parseInt(m[2], 10);
    const yy = parseInt(m[3], 10);
    return new Date(yy, mm - 1, dd);
  }

  const ymd = s.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})(?:\s+.*)?$/);
  if (ymd) {
    const yy = parseInt(ymd[1], 10);
    const mm = parseInt(ymd[2], 10);
    const dd = parseInt(ymd[3], 10);
    return new Date(yy, mm - 1, dd);
  }

  const iso = new Date(s);
  if (!isNaN(iso)) return iso;

  return null;
}

function inMonth(d, year, month) {
  if (!d) return false;
  return d.getFullYear() === year && (d.getMonth() + 1) === month;
}

function valueInMonth(v, year, month) {
  const d = toDate(v);
  if (d) return inMonth(d, year, month);

  const s = String(v ?? "").trim();
  const dmy = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})/);
  if (dmy) {
    return parseInt(dmy[3], 10) === year && parseInt(dmy[2], 10) === month;
  }

  const ymd = s.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
  if (ymd) {
    return parseInt(ymd[1], 10) === year && parseInt(ymd[2], 10) === month;
  }

  return false;
}

function findColIndex(headers, patterns) {
  const H = headers.map((h) => String(h ?? "").replace(/\s+/g, " ").trim().toUpperCase());
  for (const p of patterns) {
    const re = p instanceof RegExp ? p : new RegExp(String(p), "i");
    const idx = H.findIndex((h) => re.test(h));
    if (idx >= 0) return idx;
  }
  return -1;
}

function findColIndexExact(headers, exactNames) {
  const H = headers.map((h) => String(h ?? "").replace(/\s+/g, " ").trim().toUpperCase());
  for (const name of exactNames) {
    const idx = H.indexOf(String(name).replace(/\s+/g, " ").trim().toUpperCase());
    if (idx >= 0) return idx;
  }
  return -1;
}

function sheetToAOA(workbook, sheetName) {
  const ws = workbook.Sheets[sheetName];
  if (!ws) die(`No existe la hoja "${sheetName}"`);
  return XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: "" });
}

function round2(n) {
  return Math.round((n + Number.EPSILON) * 100) / 100;
}

// ---------- EXCELJS styling helpers ----------
function applyThinBorder(cell) {
  cell.border = {
    top: { style: "thin" },
    left: { style: "thin" },
    bottom: { style: "thin" },
    right: { style: "thin" },
  };
}

function fillCell(cell, argb) {
  cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb } };
}

function styleHeaderCell(cell, argbFill, argbFont = "FFFFFFFF") {
  fillCell(cell, argbFill);
  cell.font = { bold: true, color: { argb: argbFont } };
  cell.alignment = { vertical: "middle", horizontal: "center", wrapText: true };
  applyThinBorder(cell);
}

async function writeWorkbookStyled(
  outPath,
  satAOA,
  saeAOA,
  satFiltradasAOA,
  saeFiltradasAOA,
  hoja5Rows,
  erroresAOA
) {
  const wb = new ExcelJS.Workbook();
  wb.creator = "ICONET Conciliación";
  wb.created = new Date();

  const wsSatRaw = wb.addWorksheet("SAT_R");
  const wsSaeRaw = wb.addWorksheet("SAE_R");
  const wsSatF = wb.addWorksheet("SAT_R_FILTRADAS");
  const wsSaeF = wb.addWorksheet("SAE_R_FILTRADAS");
  const wsErr = wb.addWorksheet("ERRORES", { views: [{ state: "frozen", ySplit: 1 }] });

  function addAOA(ws, aoa) {
    for (const row of aoa) ws.addRow(row);
  }

  addAOA(wsSatRaw, satAOA);
  addAOA(wsSaeRaw, saeAOA);
  addAOA(wsSatF, satFiltradasAOA);
  addAOA(wsSaeF, saeFiltradasAOA);
  addAOA(wsErr, erroresAOA);

  // ---- Estilo hoja ERRORES
  wsErr.getRow(1).height = 20;
  for (let c = 1; c <= wsErr.columnCount; c++) {
    styleHeaderCell(wsErr.getRow(1).getCell(c), "FF111111");
  }
  for (let r = 2; r <= wsErr.rowCount; r++) {
    for (let c = 1; c <= wsErr.columnCount; c++) {
      const cell = wsErr.getRow(r).getCell(c);
      applyThinBorder(cell);
      if (c === 1 || c === 4) {
        cell.alignment = { vertical: "middle", horizontal: "left" };
      } else {
        cell.alignment = { vertical: "middle", horizontal: "right" };
        cell.numFmt = "#,##0.00";
      }
    }
  }
  wsErr.autoFilter = { from: "A1", to: "F1" };

  // ---- Hoja5 compacta DIFERENCIAS
  const ws = wb.addWorksheet("DIFERENCIAS", { views: [{ state: "frozen", ySplit: 2 }] });

  // Definir columnas con anchos
  ws.columns = [
    { width: 22 }, // A RFC SAT
    { width: 14 }, // B SubTotal
    { width: 14 }, // C Base IVA 16
    { width: 14 }, // D Base IVA 8
    { width: 14 }, // E Base IVA 0
    { width: 16 }, // F Base IVA Exento
    { width: 14 }, // G Base IEPS
    { width: 12 }, // H Descuento
    { width: 12 }, // I IVA
    { width: 12 }, // J IEPS
    { width: 16 }, // K Total Trasladados
    { width: 14 }, // L IVA Retenido
    { width: 14 }, // M ISR Retenido
    { width: 16 }, // N Total Retenciones
    { width: 16 }, // O Total Original XML
    { width: 14 }, // P DIF SubTotal
    { width: 12 }, // Q DIF IVA
    { width: 14 }, // R DIF Total
    { width: 22 }, // S RFC SAE
    { width: 14 }, // T SAE Subtotal
    { width: 12 }, // U SAE IEPS
    { width: 12 }, // V SAE IVA
    { width: 14 }, // W SAE ISR RET
    { width: 14 }, // X SAE IVA RET
    { width: 16 }, // Y SAE Descuento total
    { width: 14 }, // Z SAE Total
  ];

  // Encabezado nivel 1
  ws.mergeCells("A1:O1");
  ws.mergeCells("P1:R1");
  ws.mergeCells("S1:Z1");

  ws.getCell("A1").value = "SAT";
  ws.getCell("P1").value = "DIFERENCIAS";
  ws.getCell("S1").value = "SAE";

  styleHeaderCell(ws.getCell("A1"), "FF0B5394");
  for (let c = 2; c <= 15; c++)
    styleHeaderCell(ws.getCell(1, c), "FF0B5394");

  styleHeaderCell(ws.getCell("P1"), "FF595959");
  for (let c = 17; c <= 18; c++)
    styleHeaderCell(ws.getCell(1, c), "FF595959");

  styleHeaderCell(ws.getCell("S1"), "FFC00000");
  for (let c = 20; c <= 26; c++)
    styleHeaderCell(ws.getCell(1, c), "FFC00000");

  ws.getRow(1).height = 22;

  // Encabezado nivel 2 (nombres de columnas)
  ws.addRow([
    "RFC",
    "Subtotal",
    "Base IVA 16",
    "Base IVA 8",
    "Base IVA 0",
    "Base IVA Exento",
    "Base IEPS",
    "Descuento",
    "IVA",
    "IEPS",
    "Total Trasladados",
    "IVA Retenido",
    "ISR Retenido",
    "Total Retenciones",
    "Total Original XML",
    "SUBTOTAL",
    "IVA",
    "TOTAL",
    "RFC",
    "Subtotal",
    "I.E.P.S",
    "IVA",
    "ISR RET",
    "IVA RET",
    "Descuento total",
    "Total"
  ]);

  ws.getRow(2).height = 22;
  for (let col = 1; col <= 26; col++) {
    const cell = ws.getRow(2).getCell(col);
    if (col <= 15) styleHeaderCell(cell, "FF0B5394");
    else if (col <= 18) styleHeaderCell(cell, "FF7F7F7F");
    else styleHeaderCell(cell, "FFC00000");
  }

  // Agregar datos
  for (const item of hoja5Rows) {
    ws.addRow([
      `Total ${item.rfc}`,
      item.sat.subTotal,
      item.sat.baseIVA16,
      item.sat.baseIVA8,
      item.sat.baseIVA0,
      item.sat.baseIVAExento,
      item.sat.baseIEPS,
      item.sat.descuento,
      item.sat.iva,
      item.sat.ieps,
      item.sat.totalTrasladados,
      item.sat.ivaRetenido,
      item.sat.isrRetenido,
      item.sat.totalRetenciones,
      item.sat.totalOriginalXML,
      item.dif.subTotal,
      item.dif.iva,
      item.dif.total,
      `Total ${item.rfc}`,
      item.sae.subtotal,
      item.sae.ieps,
      item.sae.iva,
      item.sae.isrRetenido,
      item.sae.ivaRetenido,
      item.sae.descuentoTotal,
      item.sae.total
    ]);
  }

  // Calcular totales de columnas
  const totals = {
    satSubTotal: 0,
    satBaseIVA16: 0,
    satBaseIVA8: 0,
    satBaseIVA0: 0,
    satBaseIVAExento: 0,
    satBaseIEPS: 0,
    satDescuento: 0,
    satIVA: 0,
    satIEPS: 0,
    satTotalTrasladados: 0,
    satIVARetenido: 0,
    satISRRetenido: 0,
    satTotalRetenciones: 0,
    satTotalOriginalXML: 0,
    difSubTotal: 0,
    difIVA: 0,
    difTotal: 0,
    saeSubtotal: 0,
    saeIEPS: 0,
    saeIVA: 0,
    saeISRRetenido: 0,
    saeIVARetenido: 0,
    saeDescuentoTotal: 0,
    saeTotal: 0
  };

  for (const item of hoja5Rows) {
    totals.satSubTotal += item.sat.subTotal;
    totals.satBaseIVA16 += item.sat.baseIVA16;
    totals.satBaseIVA8 += item.sat.baseIVA8;
    totals.satBaseIVA0 += item.sat.baseIVA0;
    totals.satBaseIVAExento += item.sat.baseIVAExento;
    totals.satBaseIEPS += item.sat.baseIEPS;
    totals.satDescuento += item.sat.descuento;
    totals.satIVA += item.sat.iva;
    totals.satIEPS += item.sat.ieps;
    totals.satTotalTrasladados += item.sat.totalTrasladados;
    totals.satIVARetenido += item.sat.ivaRetenido;
    totals.satISRRetenido += item.sat.isrRetenido;
    totals.satTotalRetenciones += item.sat.totalRetenciones;
    totals.satTotalOriginalXML += item.sat.totalOriginalXML;
    totals.difSubTotal += item.dif.subTotal;
    totals.difIVA += item.dif.iva;
    totals.difTotal += item.dif.total;
    totals.saeSubtotal += item.sae.subtotal;
    totals.saeIEPS += item.sae.ieps;
    totals.saeIVA += item.sae.iva;
    totals.saeISRRetenido += item.sae.isrRetenido;
    totals.saeIVARetenido += item.sae.ivaRetenido;
    totals.saeDescuentoTotal += item.sae.descuentoTotal;
    totals.saeTotal += item.sae.total;
  }

  // Agregar fila de TOTALES
  ws.addRow([
    "TOTAL GENERAL",
    round2(totals.satSubTotal),
    round2(totals.satBaseIVA16),
    round2(totals.satBaseIVA8),
    round2(totals.satBaseIVA0),
    round2(totals.satBaseIVAExento),
    round2(totals.satBaseIEPS),
    round2(totals.satDescuento),
    round2(totals.satIVA),
    round2(totals.satIEPS),
    round2(totals.satTotalTrasladados),
    round2(totals.satIVARetenido),
    round2(totals.satISRRetenido),
    round2(totals.satTotalRetenciones),
    round2(totals.satTotalOriginalXML),
    round2(totals.difSubTotal),
    round2(totals.difIVA),
    round2(totals.difTotal),
    "TOTAL GENERAL",
    round2(totals.saeSubtotal),
    round2(totals.saeIEPS),
    round2(totals.saeIVA),
    round2(totals.saeISRRetenido),
    round2(totals.saeIVARetenido),
    round2(totals.saeDescuentoTotal),
    round2(totals.saeTotal)
  ]);

  // Formato para todas las filas de datos
  for (let row = 3; row <= ws.rowCount; row++) {
    for (let col = 1; col <= 26; col++) {
      const cell = ws.getRow(row).getCell(col);
      applyThinBorder(cell);
      if (col === 1 || col === 19) {
        cell.alignment = { vertical: "middle", horizontal: "left" };
      } else {
        cell.alignment = { vertical: "middle", horizontal: "right" };
        cell.numFmt = "#,##0.00";
      }
      
      // Destacar fila de totales
      if (row === ws.rowCount) {
        cell.font = { bold: true };
        if (col <= 15 || col >= 19) {
          fillCell(cell, "FFFFCCCC");
        } else {
          fillCell(cell, "FFE6E6E6");
        }
      }
    }
  }

  ws.autoFilter = { from: "A2", to: "Z2" };

  await wb.xlsx.writeFile(outPath);
}

async function runConciliation({ satPath, saePath, mes, outPath }) {
  if (!satPath || !saePath || !mes || !outPath) die("Parámetros incompletos");

  const mm = String(mes).match(/^(\d{4})-(\d{2})$/);
  if (!mm) die("Mes inválido. Usa YYYY-MM (ej. 2025-08)");
  const year = parseInt(mm[1], 10);
  const month = parseInt(mm[2], 10);

  const satWb = XLSX.readFile(satPath, { cellDates: true });
  const saeWb = XLSX.readFile(saePath, { cellDates: true });

  const satAOA = sheetToAOA(satWb, satWb.SheetNames[0]);
  const saeAOA = sheetToAOA(saeWb, saeWb.SheetNames[0]);

  if (satAOA.length < 6) die("SAT: el archivo no tiene suficientes filas. Ahora se espera header en fila 5.");
  if (saeAOA.length < 2) die("SAE: hoja sin datos suficientes");

  // ============================================================
  // SAT: AHORA LOS HEADERS ESTÁN EN FILA 5 (índice 4)
  // DATOS DESDE FILA 6 (índice 5)
  // ============================================================
  const satHeaders = satAOA[4];
  const satDataRows = satAOA.slice(5);

  const saeHeaders = saeAOA[0];
  const saeDataRows = saeAOA.slice(1);

  // ----------------------------
  // SAT: columnas
  // ----------------------------
  const satIdxRFC =
    findColIndexExact(satHeaders, ["RFC emisor", "RFC EMISOR", "RFC_EMISOR","Emisor RFC"]) >= 0
      ? findColIndexExact(satHeaders, ["RFC emisor", "RFC EMISOR", "RFC_EMISOR", "Emisor RFC"])
      : findColIndex(satHeaders, [/RFC\s*EMIS/i, /RFC\s*EMISOR/i]);

  let satIdxFecha = findColIndexExact(satHeaders, [
    "Fecha de emisión",
    "Fecha de Emisión",
    "FECHA DE EMISIÓN",
    "FECHA DE EMISION",
    "Emisión"
  ]);
  if (satIdxFecha < 0) {
    satIdxFecha = findColIndex(satHeaders, [/FECHA.*EMISI/i, /EMISI[ÓO]N/i]);
  }

  let satIdxSubTotal = findColIndexExact(satHeaders, ["SubTotal", "SUBTOTAL","Subtotal"]);
  if (satIdxSubTotal < 0) {
    satIdxSubTotal = findColIndex(satHeaders, [/SUBTOTAL/i, /SUB\s*TOTAL/i]);
  }

  // NUEVA LÓGICA: SAT usa columna "IVA"
  let satIdxIVA = findColIndexExact(satHeaders, ["IVA"]);
  if (satIdxIVA < 0) {
    satIdxIVA = findColIndex(satHeaders, [/^IVA$/i]);
  }

  let satIdxTotal = findColIndexExact(satHeaders, ["Total", "TOTAL"]);
  if (satIdxTotal < 0) {
    satIdxTotal = findColIndex(satHeaders, [/^TOTAL$/i]);
  }

  const satIdxEstado = findColIndex(satHeaders, [/ESTADO.*CFDI/i, /ESTATUS.*CFDI/i, /^ESTADO$/i]);

  // Nuevas columnas SAT
  let satIdxBaseIVA16 = findColIndex(satHeaders, [/BASE.*IVA.*16/i, /BASE.*16/i]);
  let satIdxBaseIVA8 = findColIndex(satHeaders, [/BASE.*IVA.*8/i, /BASE.*8/i]);
  let satIdxBaseIVA0 = findColIndex(satHeaders, [/BASE.*IVA.*0/i, /BASE.*0/i]);
  let satIdxBaseIVAExento = findColIndex(satHeaders, [/BASE.*EXENTO/i, /BASE.*IVA.*EXENTO/i]);
  let satIdxBaseIEPS = findColIndex(satHeaders, [/BASE.*IEPS/i]);
  let satIdxDescuento = findColIndex(satHeaders, [/DESCUENTO/i]);
  let satIdxIEPS = findColIndex(satHeaders, [/^IEPS$/i, /IMPUESTO.*IEPS/i]);
  let satIdxTotalTrasladados = findColIndex(satHeaders, [/TOTAL.*TRASLADADO/i, /IMPUESTO.*TRASLADADO/i]);
  let satIdxIVARetenido = findColIndex(satHeaders, [/IVA.*RETENIDO/i, /RETENIDO.*IVA/i]);
  let satIdxISRRetenido = findColIndex(satHeaders, [/ISR.*RETENIDO/i, /RETENIDO.*ISR/i]);
  let satIdxTotalRetenciones = findColIndex(satHeaders, [/TOTAL.*RETENCI[ÓO]N/i, /RETENCIONES/i]);
  let satIdxTotalOriginalXML = findColIndex(satHeaders, [/TOTAL.*ORIGINAL/i, /ORIGINAL.*XML/i]);

  if (satIdxRFC < 0) {
    const headersPretty = satHeaders.map((h) => String(h ?? "").replace(/\s+/g, " ").trim());
    die('SAT: no encontré columna "RFC emisor". Headers detectados:\n- ' + headersPretty.join("\n- "));
  }

  if (satIdxFecha < 0) {
    const headersPretty = satHeaders.map((h) => String(h ?? "").replace(/\s+/g, " ").trim());
    die('SAT: no encontré columna de fecha (Emisión). Headers detectados:\n- ' + headersPretty.join("\n- "));
  }

  if (satIdxSubTotal < 0) {
    const headersPretty = satHeaders.map((h) => String(h ?? "").replace(/\s+/g, " ").trim());
    die('SAT: no encontré columna "SubTotal". Headers detectados:\n- ' + headersPretty.join("\n- "));
  }

  if (satIdxIVA < 0) {
    const headersPretty = satHeaders.map((h) => String(h ?? "").replace(/\s+/g, " ").trim());
    die('SAT: no encontré columna "IVA". Headers detectados:\n- ' + headersPretty.join("\n- "));
  }

  if (satIdxTotal < 0) {
    const headersPretty = satHeaders.map((h) => String(h ?? "").replace(/\s+/g, " ").trim());
    die('SAT: no encontré columna "Total". Headers detectados:\n- ' + headersPretty.join("\n- "));
  }

  // ----------------------------
  // SAE: columnas (Fecha de recepción)
  // ----------------------------
  const saeIdxRFC = findColIndex(saeHeaders, [/^RFC$/i, /RFC\s*$/i]);

  let saeIdxFechaRec = findColIndexExact(saeHeaders, [
    "Fecha de recepción",
    "Fecha de Recepción",
    "FECHA DE RECEPCIÓN",
    "FECHA DE RECEPCION",
    "Fecha recepción",
    "Fecha recepcion",
  ]);
  if (saeIdxFechaRec < 0) {
    saeIdxFechaRec = findColIndex(saeHeaders, [/FECHA.*RECEP/i, /RECEPCI/i, /FECHA.*RECEPC/i]);
  }

  let saeIdxFechaDoc = findColIndexExact(saeHeaders, [
    "Fecha de documento",
    "Fecha de documento ",
    "FECHA DE DOCUMENTO",
  ]);
  if (saeIdxFechaDoc < 0) {
    saeIdxFechaDoc = findColIndex(saeHeaders, [/FECHA.*DOCUMENTO/i]);
  }

  const saeIdxSubtotal = findColIndex(saeHeaders, [/SUBTOTAL/i, /SUB\s*TOTAL/i]);

  let saeIdxIEPS = findColIndexExact(saeHeaders, ["I.E.P.S.", "I.E.P.S", "IEPS"]);
  if (saeIdxIEPS < 0) saeIdxIEPS = findColIndex(saeHeaders, [/I\.?E\.?P\.?S\.?/i, /^IEPS$/i]);

  let saeIdxIVARE = findColIndexExact(saeHeaders, ["IVARE", "I V A R E"]);
  if (saeIdxIVARE < 0) saeIdxIVARE = findColIndex(saeHeaders, [/IVARE/i]);

  let saeIdxISR = findColIndexExact(saeHeaders, ["ISR"]);
  if (saeIdxISR < 0) saeIdxISR = findColIndex(saeHeaders, [/^ISR$/i]);

  let saeIdxIVA = findColIndexExact(saeHeaders, ["I.V.A.", "I.V.A", "IVA"]);
  if (saeIdxIVA < 0) saeIdxIVA = findColIndex(saeHeaders, [/^I\.?V\.?A\.?$/i, /^IVA$/i]);

  let saeIdxTotal = findColIndexExact(saeHeaders, ["Importe total", "IMPORTE TOTAL", "Importe to", "IMPORTE TO", "Total", "TOTAL", "Total del documento", "TOTAL DEL DOCUMENTO"]);
  if (saeIdxTotal < 0) saeIdxTotal = findColIndex(saeHeaders, [/TOTAL.*DOCUMENTO/i, /IMPORTE\s*TO/i, /IMPORTE\s*TOTAL/i, /^TOTAL$/i]);

  // Nuevas columnas SAE
  let saeIdxIVARetenido = findColIndex(saeHeaders, [/^IVA\s*RET$/i, /IVA.*RETENIDO/i, /RET.*IVA/i, /IMPUESTO.*RETENIDO.*IVA/i]);
  let saeIdxISRRetenido = findColIndex(saeHeaders, [/^ISR\s*RET$/i, /ISR.*RETENIDO/i, /RET.*ISR/i, /IMPUESTO.*RETENIDO.*ISR/i]);
  let saeIdxDescuentoTotal = findColIndex(saeHeaders, [/DESCUENTO.*TOTAL/i, /TOTAL.*DESCUENTO/i, /^DESCUENTO$/i]);
  let saeIdxTotalRetenciones = findColIndex(saeHeaders, [/TOTAL.*RETENCI[ÓO]N/i, /RETENCIONES/i]);

  const saeIdxEstatus = findColIndex(saeHeaders, [/ESTATUS/i, /STATUS/i]);

  if (saeIdxRFC < 0) die("SAE: no encontré columna RFC");
  if (saeIdxFechaRec < 0) {
    const headersPretty = saeHeaders.map((h) => String(h ?? "").replace(/\s+/g, " ").trim());
    die('SAE: no encontré columna de fecha (Recepción). Headers detectados:\n- ' + headersPretty.join("\n- "));
  }
  if (saeIdxSubtotal < 0) die('SAE: no encontré columna "Subtotal"');
  if (saeIdxIVA < 0) die('SAE: no encontré columna "I.V.A."');
  if (saeIdxTotal < 0) die('SAE: no encontré columna "Importe total/Total"');

  // ----------------------------
  // Filtrado SAT por mes
  // ----------------------------
  const satRowsMonth = satDataRows.filter((r) => {
    if (!valueInMonth(r[satIdxFecha], year, month)) return false;

    if (satIdxEstado >= 0) {
      const est = String(r[satIdxEstado] ?? "").trim().toUpperCase();
      if (est.includes("CANCEL")) return false;
    }

    return true;
  });

  // SAT agrupado por RFC: SubTotal + IVA + Total + campos nuevos
  const satGrouped = new Map();

  for (const r of satRowsMonth) {
    const rfc = normalizeRFC(r[satIdxRFC]);
    if (!rfc) continue;

    if (!satGrouped.has(rfc)) {
      satGrouped.set(rfc, {
        subTotal: 0,
        baseIVA16: 0,
        baseIVA8: 0,
        baseIVA0: 0,
        baseIVAExento: 0,
        baseIEPS: 0,
        descuento: 0,
        iva: 0,
        ieps: 0,
        totalTrasladados: 0,
        ivaRetenido: 0,
        isrRetenido: 0,
        totalRetenciones: 0,
        total: 0,
        totalOriginalXML: 0,
      });
    }

    const a = satGrouped.get(rfc);
    a.subTotal += toNumber(r[satIdxSubTotal]);
    a.baseIVA16 += satIdxBaseIVA16 >= 0 ? toNumber(r[satIdxBaseIVA16]) : 0;
    a.baseIVA8 += satIdxBaseIVA8 >= 0 ? toNumber(r[satIdxBaseIVA8]) : 0;
    a.baseIVA0 += satIdxBaseIVA0 >= 0 ? toNumber(r[satIdxBaseIVA0]) : 0;
    a.baseIVAExento += satIdxBaseIVAExento >= 0 ? toNumber(r[satIdxBaseIVAExento]) : 0;
    a.baseIEPS += satIdxBaseIEPS >= 0 ? toNumber(r[satIdxBaseIEPS]) : 0;
    a.descuento += satIdxDescuento >= 0 ? toNumber(r[satIdxDescuento]) : 0;
    a.iva += toNumber(r[satIdxIVA]);
    a.ieps += satIdxIEPS >= 0 ? toNumber(r[satIdxIEPS]) : 0;
    a.totalTrasladados += satIdxTotalTrasladados >= 0 ? toNumber(r[satIdxTotalTrasladados]) : 0;
    a.ivaRetenido += satIdxIVARetenido >= 0 ? toNumber(r[satIdxIVARetenido]) : 0;
    a.isrRetenido += satIdxISRRetenido >= 0 ? toNumber(r[satIdxISRRetenido]) : 0;
    a.totalRetenciones += satIdxTotalRetenciones >= 0 ? toNumber(r[satIdxTotalRetenciones]) : 0;
    a.total += toNumber(r[satIdxTotal]);
    a.totalOriginalXML += satIdxTotalOriginalXML >= 0 ? toNumber(r[satIdxTotalOriginalXML]) : 0;
  }

  // SAT_R_FILTRADAS
  const satFiltradasAOA = [["RFC emisor", "SubTotal", "IVA", "Total"]];
  const satGroupedArr = Array.from(satGrouped.entries())
    .sort((a, b) => a[0].localeCompare(b[0]))
    .map(([rfc, v]) => [
      rfc,
      round2(v.subTotal),
      round2(v.iva),
      round2(v.total),
    ]);

  satFiltradasAOA.push(...satGroupedArr.map((r) => [`Total ${r[0]}`, r[1], r[2], r[3]]));

  // ----------------------------
  // Filtrado SAE por mes
  // ----------------------------
  function saeRowIsActive(r) {
    if (saeIdxEstatus >= 0) {
      const est = String(r[saeIdxEstatus] ?? "").trim().toUpperCase();
      if (est.includes("CANCEL")) return false;
    }
    return true;
  }

  let saeRowsMonth = saeDataRows.filter((r) => saeRowIsActive(r) && valueInMonth(r[saeIdxFechaRec], year, month));

  if (saeRowsMonth.length === 0 && saeIdxFechaDoc >= 0) {
    saeRowsMonth = saeDataRows.filter((r) => saeRowIsActive(r) && valueInMonth(r[saeIdxFechaDoc], year, month));
  }

  if (saeRowsMonth.length === 0) {
    saeRowsMonth = saeDataRows.filter((r) => saeRowIsActive(r));
  }

  const saeGrouped = new Map();

  for (const r of saeRowsMonth) {
    const rfc = normalizeRFC(r[saeIdxRFC]);
    if (!rfc) continue;

    if (!saeGrouped.has(rfc)) {
      saeGrouped.set(rfc, {
        subtotal: 0,
        ieps: 0,
        ivare: 0,
        isr: 0,
        iva: 0,
        ivaRetenido: 0,
        isrRetenido: 0,
        descuentoTotal: 0,
        totalRetenciones: 0,
        total: 0,
      });
    }

    const a = saeGrouped.get(rfc);
    a.subtotal += toNumber(r[saeIdxSubtotal]);
    a.ieps += saeIdxIEPS >= 0 ? toNumber(r[saeIdxIEPS]) : 0;
    a.ivare += saeIdxIVARE >= 0 ? toNumber(r[saeIdxIVARE]) : 0;
    a.isr += saeIdxISR >= 0 ? toNumber(r[saeIdxISR]) : 0;
    a.iva += toNumber(r[saeIdxIVA]);
    a.ivaRetenido += saeIdxIVARetenido >= 0 ? toNumber(r[saeIdxIVARetenido]) : 0;
    a.isrRetenido += saeIdxISRRetenido >= 0 ? toNumber(r[saeIdxISRRetenido]) : 0;
    a.descuentoTotal += saeIdxDescuentoTotal >= 0 ? toNumber(r[saeIdxDescuentoTotal]) : 0;
    a.totalRetenciones += saeIdxTotalRetenciones >= 0 ? toNumber(r[saeIdxTotalRetenciones]) : 0;
    a.total += toNumber(r[saeIdxTotal]);
  }

  // SAE_R_FILTRADAS
  const saeFiltradasAOA = [["RFC", "Subtotal", "I.V.A.", "Importe total"]];
  const saeGroupedArr = Array.from(saeGrouped.entries())
    .sort((a, b) => a[0].localeCompare(b[0]))
    .map(([rfc, v]) => [rfc, round2(v.subtotal), round2(v.iva), round2(v.total)]);

  saeFiltradasAOA.push(...saeGroupedArr.map((r) => [`Total ${r[0]}`, r[1], r[2], r[3]]));

  // ----------------------------
  // ERRORES
  // ----------------------------
  const erroresAOA = [[
    "RFC_NO_EN_SAT", "SAE_Importe_total", "SAE_Subtotal",
    "RFC_NO_EN_SAE", "SAT_Total", "SAT_SubTotal"
  ]];

  const noEnSatList = [];
  for (const [rfc, v] of saeGrouped.entries()) {
    if (!satGrouped.has(rfc)) {
      noEnSatList.push({ rfc, saeTotal: round2(v.total), saeSub: round2(v.subtotal) });
    }
  }

  const noEnSaeList = [];
  for (const [rfc, v] of satGrouped.entries()) {
    if (!saeGrouped.has(rfc)) {
      noEnSaeList.push({ rfc, satTotal: round2(v.total), satSub: round2(v.subTotal) });
    }
  }

  noEnSatList.sort((a, b) => Math.abs(b.saeTotal) - Math.abs(a.saeTotal));
  noEnSaeList.sort((a, b) => Math.abs(b.satTotal) - Math.abs(a.satTotal));

  const maxLen = Math.max(noEnSatList.length, noEnSaeList.length);
  for (let i = 0; i < maxLen; i++) {
    const L = noEnSatList[i] || {};
    const R = noEnSaeList[i] || {};
    erroresAOA.push([
      L.rfc ? `Total ${L.rfc}` : "",
      L.saeTotal ?? "",
      L.saeSub ?? "",
      R.rfc ? `Total ${R.rfc}` : "",
      R.satTotal ?? "",
      R.satSub ?? ""
    ]);
  }

  // ----------------------------
  // Hoja5
  // ----------------------------
  const allRFCs = new Set([...satGrouped.keys(), ...saeGrouped.keys()]);
  const hoja5Rows = [];

  let ok = 0;
  let revisar = 0;
  let noEnSat = 0;
  let noEnSae = 0;

  for (const rfc of Array.from(allRFCs).sort()) {
    const s = satGrouped.get(rfc) || {
      subTotal: 0,
      baseIVA16: 0,
      baseIVA8: 0,
      baseIVA0: 0,
      baseIVAExento: 0,
      baseIEPS: 0,
      descuento: 0,
      iva: 0,
      ieps: 0,
      totalTrasladados: 0,
      ivaRetenido: 0,
      isrRetenido: 0,
      totalRetenciones: 0,
      total: 0,
      totalOriginalXML: 0,
    };
    const e = saeGrouped.get(rfc) || {
      subtotal: 0,
      ieps: 0,
      ivare: 0,
      isr: 0,
      iva: 0,
      ivaRetenido: 0,
      isrRetenido: 0,
      descuentoTotal: 0,
      totalRetenciones: 0,
      total: 0,
    };

    const difSub = round2(s.subTotal - e.subtotal);
    const difBaseIVA16 = round2(s.baseIVA16 - 0);
    const difBaseIVA8 = round2(s.baseIVA8 - 0);
    const difBaseIVA0 = round2(s.baseIVA0 - 0);
    const difBaseIVAExento = round2(s.baseIVAExento - 0);
    const difBaseIEPS = round2(s.baseIEPS - 0);
    const difDescuento = round2(s.descuento - 0);
    const difIva = round2(s.iva - e.iva);
    const difIeps = round2(s.ieps - e.ieps);
    const difTotalTrasladados = round2(s.totalTrasladados - 0);
    const difTotalOriginalXML = round2(s.totalOriginalXML - 0);
    const difTot = round2(s.total - e.total);

    let est = "REVISAR";
    if (s.total === 0 && e.total !== 0) est = "NO_EN_SAT";
    else if (e.total === 0 && s.total !== 0) est = "NO_EN_SAE";
    else if (difTot === 0) est = "OK";

    if (est === "OK") ok++;
    else if (est === "REVISAR") revisar++;
    else if (est === "NO_EN_SAT") noEnSat++;
    else if (est === "NO_EN_SAE") noEnSae++;

    hoja5Rows.push({
      rfc,
      sat: {
        subTotal: round2(s.subTotal),
        baseIVA16: round2(s.baseIVA16),
        baseIVA8: round2(s.baseIVA8),
        baseIVA0: round2(s.baseIVA0),
        baseIVAExento: round2(s.baseIVAExento),
        baseIEPS: round2(s.baseIEPS),
        descuento: round2(s.descuento),
        iva: round2(s.iva),
        ieps: round2(s.ieps),
        totalTrasladados: round2(s.totalTrasladados),
        ivaRetenido: round2(s.ivaRetenido),
        isrRetenido: round2(s.isrRetenido),
        totalRetenciones: round2(s.totalRetenciones),
        total: round2(s.total),
        totalOriginalXML: round2(s.totalOriginalXML),
      },
      dif: {
        subTotal: difSub,
        baseIVA16: difBaseIVA16,
        baseIVA8: difBaseIVA8,
        baseIVA0: difBaseIVA0,
        baseIVAExento: difBaseIVAExento,
        baseIEPS: difBaseIEPS,
        descuento: difDescuento,
        iva: difIva,
        ieps: difIeps,
        totalTrasladados: difTotalTrasladados,
        total: difTot,
        totalOriginalXML: difTotalOriginalXML,
      },
      sae: {
        ieps: round2(e.ieps),
        ivare: round2(e.ivare),
        isr: round2(e.isr),
        iva: round2(e.iva),
        subtotal: round2(e.subtotal),
        ivaRetenido: round2(e.ivaRetenido),
        isrRetenido: round2(e.isrRetenido),
        descuentoTotal: round2(e.descuentoTotal),
        totalRetenciones: round2(e.totalRetenciones),
        total: round2(e.total),
      },
      est,
    });
  }

  await writeWorkbookStyled(
    outPath,
    satAOA,
    saeAOA,
    satFiltradasAOA,
    saeFiltradasAOA,
    hoja5Rows,
    erroresAOA
  );

  return {
    outPath,
    counts: {
      rfc_sat: satGrouped.size,
      rfc_sae: saeGrouped.size,
      rfc_total: allRFCs.size,
      ok,
      revisar,
      no_en_sat: noEnSat,
      no_en_sae: noEnSae,
    },
  };
}

module.exports = { runConciliation };
