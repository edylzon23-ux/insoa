import ExcelJS from "exceljs";

const HEADERS = [
  "Número",
  "Nombre",
  "Carnet",
  "Celular",
  "Carrera",
  "Fecha",
  "Pago",
  "Mes que pagó",
  "Mes que debe",
  "Observación",
  "Beca",
];

function norm(s) {
  return String(s ?? "")
    .trim()
    .toLowerCase()
    .normalize("NFD")
    .replace(/\p{M}/gu, "")
    .replace(/\s+/g, " ");
}

const HEADER_MAP = [
  { keys: ["numero", "n", "no", "#", "id registro"], field: "numero" },
  { keys: ["nombre", "alumno", "estudiante"], field: "nombre" },
  { keys: ["carnet", "cedula", "identificacion", "id estudiantil"], field: "carnet" },
  { keys: ["celular", "telefono", "movil", "tel"], field: "celular" },
  { keys: ["carrera", "programa"], field: "carrera" },
  { keys: ["fecha", "fecha registro"], field: "fecha" },
  { keys: ["pago", "monto pago", "importe"], field: "pago" },
  { keys: ["mes que pago", "mes pago", "mes pagado"], field: "mesQuePago" },
  { keys: ["mes que debe", "mes debe", "deuda mes"], field: "mesQueDebe" },
  { keys: ["observacion", "notas", "comentario"], field: "observacion" },
  { keys: ["beca", "tipo beca", "beca si/no"], field: "beca" },
];

function mapHeader(cellText) {
  const n = norm(cellText);
  for (const { keys, field } of HEADER_MAP) {
    if (keys.some((k) => n === k || n.includes(k))) return field;
  }
  return null;
}

function parseDate(val) {
  if (val == null || val === "") return null;
  if (val instanceof Date && !isNaN(val.getTime())) return val;
  if (typeof val === "number") {
    const d = new Date(Math.round((val - 25569) * 86400 * 1000));
    return isNaN(d.getTime()) ? null : d;
  }
  const s = String(val).trim();
  const m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})/);
  if (m) {
    const d = parseInt(m[1], 10);
    const mo = parseInt(m[2], 10) - 1;
    let y = parseInt(m[3], 10);
    if (y < 100) y += 2000;
    const dt = new Date(y, mo, d);
    return isNaN(dt.getTime()) ? null : dt;
  }
  const dt = new Date(s);
  return isNaN(dt.getTime()) ? null : dt;
}

function thinBorder() {
  return {
    top: { style: "thin" },
    left: { style: "thin" },
    bottom: { style: "thin" },
    right: { style: "thin" },
  };
}

function applyHeaderStyle(cell) {
  cell.font = { bold: true, color: { argb: "FFFFFFFF" } };
  cell.fill = {
    type: "pattern",
    pattern: "solid",
    fgColor: { argb: "FF1F4E79" },
  };
  cell.alignment = { vertical: "middle", horizontal: "center", wrapText: true };
  cell.border = thinBorder();
}

function cloneCellStyleFrom(sourceCell, targetCell) {
  if (!sourceCell || !targetCell) return;
  const s = sourceCell.style;
  if (s?.font) targetCell.font = JSON.parse(JSON.stringify(s.font));
  if (s?.fill) targetCell.fill = JSON.parse(JSON.stringify(s.fill));
  if (s?.alignment) targetCell.alignment = JSON.parse(JSON.stringify(s.alignment));
  if (s?.border) targetCell.border = JSON.parse(JSON.stringify(s.border));
  if (s?.numFmt) targetCell.numFmt = s.numFmt;
}

/**
 * Exporta estudiantes a Excel con formato institucional.
 * Si se pasa workbookBuffer (archivo importado), se reutiliza la primera hoja
 * y se copian estilos de la primera fila de datos encontrada como plantilla de fila.
 */
export async function buildStudentsWorkbook(students, workbookBuffer = null) {
  const wb = new ExcelJS.Workbook();
  let ws;
  let templateRow = null;
  let headerRowIndex = 1;
  let colIndexByField = null;

  if (workbookBuffer) {
    const tpl = new ExcelJS.Workbook();
    await tpl.xlsx.load(workbookBuffer);
    const src = tpl.worksheets[0];
    if (src) {
      ws = wb.addWorksheet(src.name || "Estudiantes");
      const maxCol = src.columnCount || 20;
      const maxRow = Math.min(src.rowCount || 2000, 5000);
      let headerMap = null;
      for (let r = 1; r <= Math.min(maxRow, 50); r++) {
        const row = src.getRow(r);
        const map = {};
        let hits = 0;
        for (let c = 1; c <= maxCol; c++) {
          const cell = row.getCell(c);
          const txt = cell.text ?? cell.value;
          const f = mapHeader(txt);
          if (f) {
            map[f] = c;
            hits++;
          }
        }
        if (hits >= 3) {
          headerMap = map;
          headerRowIndex = r;
          const dataRow = src.getRow(r + 1);
          if (dataRow && dataRow.hasValues) templateRow = dataRow;
          break;
        }
      }
      if (headerMap && templateRow) {
        colIndexByField = headerMap;
        const headerRow = src.getRow(headerRowIndex);
        for (let c = 1; c <= maxCol; c++) {
          const sc = headerRow.getCell(c);
          const tc = ws.getRow(1).getCell(c);
          tc.value = sc.value;
          cloneCellStyleFrom(sc, tc);
        }
        ws.getRow(1).height = headerRow.height;
        let outRow = 2;
        for (const st of students) {
          const srcR = templateRow;
          const dstR = ws.getRow(outRow);
          for (let c = 1; c <= maxCol; c++) {
            const tc = dstR.getCell(c);
            cloneCellStyleFrom(srcR.getCell(c), tc);
          }
          if (colIndexByField.numero != null)
            dstR.getCell(colIndexByField.numero).value = st.numero;
          if (colIndexByField.nombre != null)
            dstR.getCell(colIndexByField.nombre).value = st.nombre;
          if (colIndexByField.carnet != null)
            dstR.getCell(colIndexByField.carnet).value = st.carnet;
          if (colIndexByField.celular != null)
            dstR.getCell(colIndexByField.celular).value = st.celular;
          if (colIndexByField.carrera != null)
            dstR.getCell(colIndexByField.carrera).value = st.carrera;
          if (colIndexByField.fecha != null)
            dstR.getCell(colIndexByField.fecha).value = st.fecha
              ? new Date(st.fecha)
              : null;
          if (colIndexByField.pago != null)
            dstR.getCell(colIndexByField.pago).value = st.pago;
          if (colIndexByField.mesQuePago != null)
            dstR.getCell(colIndexByField.mesQuePago).value = st.mesQuePago;
          if (colIndexByField.mesQueDebe != null)
            dstR.getCell(colIndexByField.mesQueDebe).value = st.mesQueDebe;
          if (colIndexByField.observacion != null)
            dstR.getCell(colIndexByField.observacion).value = st.observacion;
          if (colIndexByField.beca != null)
            dstR.getCell(colIndexByField.beca).value = st.beca;
          dstR.height = srcR.height;
          outRow++;
        }
        for (let c = 1; c <= maxCol; c++) {
          const w = src.getColumn(c).width;
          if (w) ws.getColumn(c).width = w;
        }
        const buf = await wb.xlsx.writeBuffer();
        return Buffer.from(buf);
      }
    }
  }

  ws = wb.addWorksheet("Estudiantes");
  const hr = ws.addRow(HEADERS);
  hr.eachCell((cell) => applyHeaderStyle(cell));
  const widths = [10, 28, 14, 14, 22, 12, 12, 14, 14, 30, 14];
  widths.forEach((w, i) => {
    ws.getColumn(i + 1).width = w;
  });

  for (const st of students) {
    const row = ws.addRow([
      st.numero,
      st.nombre,
      st.carnet,
      st.celular,
      st.carrera,
      st.fecha ? new Date(st.fecha) : "",
      st.pago,
      st.mesQuePago,
      st.mesQueDebe,
      st.observacion,
      st.beca,
    ]);
    row.eachCell((cell) => {
      cell.border = thinBorder();
      cell.alignment = { vertical: "middle", wrapText: true };
    });
    const fechaCell = row.getCell(6);
    if (st.fecha) fechaCell.numFmt = "dd/mm/yyyy";
  }

  const buf = await wb.xlsx.writeBuffer();
  return Buffer.from(buf);
}

export async function parseImportWorkbook(buffer) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buffer);
  const ws = wb.worksheets[0];
  if (!ws) return { rows: [], headerRow: 0, colMap: {} };

  const maxCol = ws.columnCount || 30;
  const maxRow = ws.rowCount || 0;
  let headerRow = 0;
  let colMap = {};

  for (let r = 1; r <= Math.min(maxRow, 80); r++) {
    const row = ws.getRow(r);
    const map = {};
    let hits = 0;
    for (let c = 1; c <= maxCol; c++) {
      const cell = row.getCell(c);
      const txt = cell.text ?? cell.value;
      const f = mapHeader(txt);
      if (f) {
        map[f] = c;
        hits++;
      }
    }
    if (hits >= 2) {
      colMap = map;
      headerRow = r;
      break;
    }
  }

  if (!headerRow || !colMap.nombre) {
    throw new Error(
      "No se encontraron columnas reconocibles. Use encabezados como: Nombre, Carnet, Carrera..."
    );
  }

  const rows = [];
  for (let r = headerRow + 1; r <= maxRow; r++) {
    const row = ws.getRow(r);
    const get = (field) => {
      const ci = colMap[field];
      if (!ci) return "";
      const v = row.getCell(ci).value;
      if (v == null) return "";
      if (typeof v === "object" && v.text) return String(v.text);
      if (typeof v === "object" && "result" in v && v.result != null)
        return String(v.result);
      return v;
    };

    const nombre = String(get("nombre") ?? "").trim();
    if (!nombre) continue;

    const numeroRaw = get("numero");
    let numero = null;
    if (numeroRaw !== "" && numeroRaw != null) {
      const n = parseInt(String(numeroRaw).replace(/\D/g, ""), 10);
      if (!isNaN(n)) numero = n;
    }

    rows.push({
      numero,
      nombre,
      carnet: String(get("carnet") ?? "").trim(),
      celular: String(get("celular") ?? "").trim(),
      carrera: String(get("carrera") ?? "").trim(),
      fecha: colMap.fecha ? parseDate(row.getCell(colMap.fecha).value) : null,
      pago: String(get("pago") ?? "").trim(),
      mesQuePago: String(get("mesQuePago") ?? "").trim(),
      mesQueDebe: String(get("mesQueDebe") ?? "").trim(),
      observacion: String(get("observacion") ?? "").trim(),
      beca: String(get("beca") ?? "").trim(),
    });
  }

  return { rows, headerRow, colMap, sheetName: ws.name };
}
