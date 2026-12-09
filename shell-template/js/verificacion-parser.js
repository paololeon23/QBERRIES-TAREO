/**
 * Parsers de las 4 bases de Verificación (Agri, Molinete, Almuerzo, Jarras).
 */

function xlsx() {
  if (!window.XLSX) throw new Error("SheetJS no está disponible");
  return window.XLSX;
}

export function readFileBuffer(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result);
    reader.onerror = () => reject(new Error(`No se pudo leer ${file?.name || "archivo"}`));
    reader.readAsArrayBuffer(file);
  });
}

function sheetToMatrix(buffer) {
  const XLSX = xlsx();
  const wb = XLSX.read(buffer, { type: "array", cellDates: true });
  const name = wb.SheetNames[0];
  const sheet = wb.Sheets[name];
  const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "", raw: false });
  return { sheetName: name, rows, workbook: wb };
}

/** DNI a 8 dígitos (o null si inválido). */
export function normalizeDni(value) {
  const digits = String(value ?? "").replace(/\D/g, "");
  if (!digits) return null;
  // Tomar últimos 8 si viene con prefijo/país
  const eight = digits.length > 8 ? digits.slice(-8) : digits;
  return eight.length === 8 ? eight : null;
}

export function isDniValido(value) {
  return Boolean(normalizeDni(value));
}

/** Filas basura: Total, subtítulos, textos sin documento real. */
export function isNoiseDoc(value) {
  const s = String(value ?? "")
    .trim()
    .toLowerCase();
  if (!s) return true;
  if (/^(total|suma|subtotal|cantidad|reservas?|dni|codigo|código|documento)$/i.test(s)) return true;
  if (/reserva/i.test(s)) return true;
  // Solo letras / sin dígitos → no es DNI
  if (!/\d/.test(s)) return true;
  return false;
}

/** Intento de DNI con dígitos pero no 8 válidos (sí reportar). */
export function isBadDniAttempt(value) {
  if (isNoiseDoc(value)) return false;
  const digits = String(value ?? "").replace(/\D/g, "");
  if (!digits) return false;
  return !normalizeDni(value);
}

function pad2(n) {
  return String(n).padStart(2, "0");
}

/** Normaliza fecha a DD/MM/YYYY. */
export function normalizeFecha(value) {
  if (value == null || value === "") return null;

  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return `${pad2(value.getDate())}/${pad2(value.getMonth() + 1)}/${value.getFullYear()}`;
  }

  const s = String(value).trim();
  if (!s) return null;

  // Excel serial como número en texto
  if (/^\d+(\.\d+)?$/.test(s)) {
    const n = Number(s);
    if (n > 20000 && n < 80000) {
      const utc = Math.round((n - 25569) * 86400 * 1000);
      const d = new Date(utc);
      if (!Number.isNaN(d.getTime())) {
        return `${pad2(d.getUTCDate())}/${pad2(d.getUTCMonth() + 1)}/${d.getUTCFullYear()}`;
      }
    }
  }

  // DD/MM/YYYY o D/M/YYYY
  let m = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})/);
  if (m) {
    let y = Number(m[3]);
    if (y < 100) y += 2000;
    return `${pad2(Number(m[1]))}/${pad2(Number(m[2]))}/${y}`;
  }

  // YYYY-MM-DD
  m = s.match(/^(\d{4})[\/\-.](\d{1,2})[\/\-.](\d{1,2})/);
  if (m) {
    return `${pad2(Number(m[3]))}/${pad2(Number(m[2]))}/${Number(m[1])}`;
  }

  // "07/12/2026 18:00" o "07/12/2026 18:00:00"
  m = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})\s+\d/);
  if (m) {
    let y = Number(m[3]);
    if (y < 100) y += 2000;
    return `${pad2(Number(m[1]))}/${pad2(Number(m[2]))}/${y}`;
  }

  // "Lunes, 7 de Diciembre de 2026"
  const months = {
    enero: 1,
    febrero: 2,
    marzo: 3,
    abril: 4,
    mayo: 5,
    junio: 6,
    julio: 7,
    agosto: 8,
    setiembre: 9,
    septiembre: 9,
    octubre: 10,
    noviembre: 11,
    diciembre: 12
  };
  m = s.match(/(\d{1,2})\s+de\s+([A-Za-záéíóúñ]+)\s+de\s+(\d{4})/i);
  if (m) {
    const mon = months[m[2].toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "")];
    if (mon) return `${pad2(Number(m[1]))}/${pad2(mon)}/${Number(m[3])}`;
  }

  return null;
}

function findHeaderRow(rows, requiredNames, maxScan = 12) {
  const need = requiredNames.map((n) => n.toLowerCase());
  for (let r = 0; r < Math.min(rows.length, maxScan); r += 1) {
    const row = rows[r] || [];
    const cells = row.map((c) =>
      String(c ?? "")
        .trim()
        .toLowerCase()
    );
    if (need.every((n) => cells.some((c) => c === n || c.includes(n)))) {
      return r;
    }
  }
  return -1;
}

function colIndex(headerRow, ...aliases) {
  const cells = (headerRow || []).map((c) =>
    String(c ?? "")
      .trim()
      .toLowerCase()
  );
  // 1) Match exacto
  for (const alias of aliases) {
    const a = alias.toLowerCase();
    const exact = cells.findIndex((c) => c === a);
    if (exact >= 0) return exact;
  }
  // 2) Includes, evitando “código/cód. …” cuando buscamos el nombre
  for (const alias of aliases) {
    const a = alias.toLowerCase();
    const soft = cells.findIndex((c) => {
      if (!c.includes(a)) return false;
      if (/^c[oó]d/.test(c) && !/^c[oó]d/.test(a)) return false;
      return true;
    });
    if (soft >= 0) return soft;
  }
  return -1;
}

/** "07/12/2026 07:30" | "18:38" | Date → minutos desde 00:00 (permite >1440 si cruza día). */
export function parseClockToMinutes(value, { allowNextDay = false } = {}) {
  if (value == null || value === "") return null;
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return value.getHours() * 60 + value.getMinutes();
  }
  const s = String(value).trim();
  let m = s.match(/(?:^|\s)(\d{1,2}):(\d{2})(?::\d{2})?\s*$/);
  if (!m) m = s.match(/^(\d{1,2}):(\d{2})(?::\d{2})?$/);
  if (!m) return null;
  let min = Number(m[1]) * 60 + Number(m[2]);
  if (!Number.isFinite(min)) return null;
  if (allowNextDay && min < 0) min += 1440;
  return min;
}

export function formatMinutesClock(min) {
  if (min == null || !Number.isFinite(Number(min))) return "—";
  let n = ((Number(min) % 1440) + 1440) % 1440;
  const h = Math.floor(n / 60);
  const m = n % 60;
  return `${String(h).padStart(2, "0")}:${String(m).padStart(2, "0")}`;
}

export const HORA_TOTAL_BASE = 9.6;

/** Formato de horas pago: 9.6 / 10.1 / etc. */
export function formatHoraTotal(hours) {
  if (hours == null || !Number.isFinite(Number(hours))) return "—";
  const n = Math.round(Number(hours) * 1000) / 1000;
  if (Math.abs(n - HORA_TOTAL_BASE) <= 0.02) return "9.6";
  const s = String(n);
  return s.includes(".") ? s.replace(/\.?0+$/, "") || "0" : s;
}

function parseHorasPagoCell(value) {
  if (value == null || value === "") return null;
  if (typeof value === "number" && Number.isFinite(value)) return value;
  const s = String(value).trim().replace(",", ".");
  // "09:36" estilo reloj → horas decimales
  const clock = s.match(/^(\d{1,2}):(\d{2})(?::\d{2})?$/);
  if (clock) return Number(clock[1]) + Number(clock[2]) / 60;
  const n = Number(s);
  return Number.isFinite(n) ? n : null;
}

function cell(row, idx) {
  if (idx < 0) return "";
  return row?.[idx] ?? "";
}

/** Agri Tracer · Sheet1 · Documento + fecha de Hora Inicio (AB). */
export async function parseAgriFile(file) {
  const buffer = await readFileBuffer(file);
  const XLSX = xlsx();
  const wb = XLSX.read(buffer, { type: "array", cellDates: true });
  // Prefer Sheet1 (detalle); si no, primera hoja con Documento/Fecha
  let sheetName =
    wb.SheetNames.find((n) => /^sheet1$/i.test(n)) ||
    wb.SheetNames.find((n) => {
      const rows = XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, defval: "" });
      return findHeaderRow(rows, ["documento"]) >= 0;
    }) ||
    wb.SheetNames[0];
  const rows = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], {
    header: 1,
    defval: "",
    raw: false
  });
  const h = findHeaderRow(rows, ["documento"]);
  if (h < 0) throw new Error("Agri Tracer: no se encontró cabecera con Documento.");

  const header = rows[h];
  const iDoc = colIndex(header, "documento");
  const iCod = colIndex(header, "código trabajador", "codigo trabajador");
  const iNom = colIndex(header, "trabajador");
  const iSup = colIndex(header, "supervisor");
  const iFundo = colIndex(header, "fundo");
  const iActividad = colIndex(header, "actividad");
  const iFecha = colIndex(header, "fecha");
  const iHorasPago = colIndex(header, "horas pago");
  // Preferir "Hora Inicio" / "Hora Fin" (no Real)
  const headerCells = header.map((c) => String(c ?? "").trim().toLowerCase());
  let iHoraInicio = headerCells.findIndex((c) => c === "hora inicio");
  let iHoraFin = headerCells.findIndex((c) => c === "hora fin");
  if (iHoraInicio < 0) {
    iHoraInicio = headerCells.findIndex((c) => c.includes("hora inicio") && !c.includes("real"));
  }
  if (iHoraFin < 0) {
    iHoraFin = headerCells.findIndex((c) => c.includes("hora fin") && !c.includes("real"));
  }

  const people = new Map();
  const fechas = new Set();
  const fundos = new Set();
  const actividades = new Set();

  for (let r = h + 1; r < rows.length; r += 1) {
    const row = rows[r];
    if (!row || !row.length) continue;
    const rawDoc = cell(row, iDoc) || cell(row, iCod);
    if (isNoiseDoc(rawDoc)) continue;
    const dni = normalizeDni(rawDoc);
    const fecha =
      normalizeFecha(cell(row, iHoraInicio)) || normalizeFecha(cell(row, iFecha));
    if (!dni && !isBadDniAttempt(rawDoc)) continue;
    const nombre = String(cell(row, iNom) || "").trim();
    const supervisor = String(cell(row, iSup) || "").trim();
    const fundo = String(cell(row, iFundo) || "").trim();
    const actividad = String(cell(row, iActividad) || "").trim();
    const horaInicioTexto = String(cell(row, iHoraInicio) || "").trim();
    const horaFinTexto = String(cell(row, iHoraFin) || "").trim();
    let horaInicioMin = parseClockToMinutes(cell(row, iHoraInicio));
    let horaFinMin = parseClockToMinutes(cell(row, iHoraFin));
    if (
      horaInicioMin != null &&
      horaFinMin != null &&
      horaFinMin < horaInicioMin
    ) {
      horaFinMin += 1440; // turno noche
    }
    let horasPago = parseHorasPagoCell(cell(row, iHorasPago));
    if (
      (horasPago == null || horasPago <= 0) &&
      horaInicioMin != null &&
      horaFinMin != null
    ) {
      horasPago = Math.round(((horaFinMin - horaInicioMin) / 60) * 1000) / 1000;
    }

    const key = `${dni || `raw:${String(rawDoc).trim()}`}|${fecha || "?"}`;
    if (!people.has(key)) {
      people.set(key, {
        dni,
        dniRaw: String(rawDoc).trim(),
        trabajador: nombre,
        supervisor,
        fundo,
        actividad,
        fecha,
        horaInicioTexto,
        horaFinTexto,
        horaInicioMin,
        horaFinMin,
        turns: [],
        seenIni: new Set(),
        totalHoras: 0,
        base: "Agri Tracer",
        dniInvalido: !dni
      });
    }
    const prev = people.get(key);
    if (supervisor && !prev.supervisor) prev.supervisor = supervisor;
    if (fundo && !prev.fundo) prev.fundo = fundo;
    if (actividad && !prev.actividad) prev.actividad = actividad;
    if (nombre && (!prev.trabajador || /^\d+$/.test(prev.trabajador))) prev.trabajador = nombre;

    const iniKey =
      horaInicioMin != null ? String(horaInicioMin) : `row-${r}`;
    if (!prev.seenIni.has(iniKey)) {
      prev.seenIni.add(iniKey);
      prev.turns.push({
        ini: horaInicioMin,
        fin: horaFinMin,
        horas: horasPago,
        iniTxt: formatMinutesClock(horaInicioMin),
        finTxt: formatMinutesClock(horaFinMin)
      });
      if (horasPago != null && Number.isFinite(horasPago)) {
        prev.totalHoras = Math.round((prev.totalHoras + horasPago) * 1000) / 1000;
      }
    }

    if (
      horaInicioMin != null &&
      (prev.horaInicioMin == null || horaInicioMin < prev.horaInicioMin)
    ) {
      prev.horaInicioMin = horaInicioMin;
      prev.horaInicioTexto = horaInicioTexto;
    }
    if (
      horaFinMin != null &&
      (prev.horaFinMin == null || horaFinMin > prev.horaFinMin)
    ) {
      prev.horaFinMin = horaFinMin;
      prev.horaFinTexto = horaFinTexto;
    }

    if (fecha) fechas.add(fecha);
    if (fundo) fundos.add(fundo);
    if (actividad) actividades.add(actividad);
  }

  // Normalizar turnos: orden · (06:30|07:30)→12:00 + 13:00→18:06 = 9.6
  const AM_STARTS = new Set([6 * 60 + 30, 7 * 60 + 30]);
  const AM_END = 12 * 60;
  const PM_START = 13 * 60;
  const PM_END = 18 * 60 + 6;
  const near = (a, b, tol = 8) => a != null && b != null && Math.abs(a - b) <= tol;

  people.forEach((p) => {
    p.turns = (p.turns || [])
      .slice()
      .sort((a, b) => (a.ini ?? 9999) - (b.ini ?? 9999));

    const vals = p.turns.map((t) => t.horas).filter((n) => n != null && n > 0);
    if (
      vals.length >= 2 &&
      vals.every((h) => Math.abs(h - vals[0]) <= 0.02) &&
      Math.abs(vals[0] - HORA_TOTAL_BASE) <= 0.05
    ) {
      p.totalHoras = HORA_TOTAL_BASE;
    }

    const am = p.turns.find(
      (t) => AM_STARTS.has(t.ini) && near(t.fin % 1440, AM_END)
    );
    const pm = p.turns.find(
      (t) => near(t.ini, PM_START) && (t.fin % 1440) >= PM_END - 5
    );
    // 07:30→12:00 (4.5) + 13:00→18:06 (5.1) = 9.6 · 06:30 mañana va junto al mismo esquema
    if (am && pm && am.ini === 7 * 60 + 30) {
      p.totalHoras = HORA_TOTAL_BASE;
    } else if (am && pm) {
      const amH = (AM_END - am.ini) / 60;
      const pmH = (PM_END - PM_START) / 60;
      p.totalHoras = Math.round((amH + pmH) * 1000) / 1000;
      if (Math.abs(p.totalHoras - HORA_TOTAL_BASE) <= 0.05) {
        p.totalHoras = HORA_TOTAL_BASE;
      }
    } else if (!p.totalHoras && vals.length) {
      p.totalHoras = Math.round(vals.reduce((s, n) => s + n, 0) * 1000) / 1000;
    }

    if (Math.abs((p.totalHoras || 0) - HORA_TOTAL_BASE) <= 0.05) {
      p.totalHoras = HORA_TOTAL_BASE;
    }
    p.horaTotal = formatHoraTotal(p.totalHoras);
    p.horaTotalNum = p.totalHoras;
    delete p.seenIni;
  });

  return {
    base: "agri",
    fileName: file.name,
    sheetName,
    people: [...people.values()],
    fechas: [...fechas],
    fundos: [...fundos].sort((a, b) => a.localeCompare(b, "es")),
    actividades: [...actividades].sort((a, b) => a.localeCompare(b, "es")),
    count: people.size
  };
}

/** Molinete · RptAsistencias · CODIGO + FECHA (col K). */
export async function parseMolineteFile(file) {
  const buffer = await readFileBuffer(file);
  const { rows, sheetName } = sheetToMatrix(buffer);
  const h = findHeaderRow(rows, ["codigo", "fecha"]);
  if (h < 0) throw new Error("CAS: no se encontró cabecera CODIGO/FECHA.");

  const header = rows[h];
  const iCod = colIndex(header, "codigo", "código");
  const iNom = colIndex(header, "trabajador");
  const iFecha = colIndex(header, "fecha");
  const iEnt = colIndex(header, "h.entrada", "entrada");
  const iSal = colIndex(header, "h.salida", "salida");

  const people = new Map();
  const fechas = new Set();

  for (let r = h + 1; r < rows.length; r += 1) {
    const row = rows[r];
    if (!row || !row.length) continue;
    const raw = cell(row, iCod);
    if (isNoiseDoc(raw)) continue;
    const dni = normalizeDni(raw);
    const fecha = normalizeFecha(cell(row, iFecha));
    if (!dni && !isBadDniAttempt(raw)) continue;
    const nombre = String(cell(row, iNom) || "").trim();
    const horaEntradaTexto = String(cell(row, iEnt) || "").trim();
    const horaSalidaTexto = String(cell(row, iSal) || "").trim();
    let horaEntradaMin = parseClockToMinutes(cell(row, iEnt));
    let horaSalidaMin = parseClockToMinutes(cell(row, iSal));
    if (
      horaEntradaMin != null &&
      horaSalidaMin != null &&
      horaSalidaMin < horaEntradaMin
    ) {
      horaSalidaMin += 1440;
    }
    const key = `${dni || `raw:${String(raw).trim()}`}|${fecha || "?"}`;
    if (!people.has(key)) {
      people.set(key, {
        dni,
        dniRaw: String(raw).trim(),
        trabajador: nombre,
        supervisor: "",
        fundo: "",
        fecha,
        horaEntradaTexto,
        horaSalidaTexto,
        horaEntradaMin,
        horaSalidaMin,
        base: "CAS",
        dniInvalido: !dni
      });
    }
    if (fecha) fechas.add(fecha);
  }

  return {
    base: "molinete",
    fileName: file.name,
    sheetName,
    people: [...people.values()],
    fechas: [...fechas],
    count: people.size
  };
}

/** Almuerzo · fecha en subtítulo · DNI. */
export async function parseAlmuerzoFile(file) {
  const buffer = await readFileBuffer(file);
  const { rows, sheetName } = sheetToMatrix(buffer);

  let fechaReporte = null;
  for (let r = 0; r < Math.min(6, rows.length); r += 1) {
    const blob = (rows[r] || []).map((c) => String(c ?? "")).join(" ");
    const f = normalizeFecha(blob);
    if (f) {
      fechaReporte = f;
      break;
    }
  }

  const h = findHeaderRow(rows, ["dni"]);
  if (h < 0) throw new Error("Almuerzo: no se encontró cabecera DNI.");

  const header = rows[h];
  const iDni = colIndex(header, "dni");
  const iNom = colIndex(header, "trabajador");
  const iSup = colIndex(header, "supervisor");

  const people = new Map();

  for (let r = h + 1; r < rows.length; r += 1) {
    const row = rows[r];
    if (!row || !row.length) continue;
    const raw = cell(row, iDni);
    // Omite pie "Total / 403 reservas"
    if (isNoiseDoc(raw)) continue;
    const dni = normalizeDni(raw);
    if (!dni && !isBadDniAttempt(raw)) continue;
    const nombre = String(cell(row, iNom) || "").trim();
    if (/reserva/i.test(nombre)) continue;
    const supervisor = String(cell(row, iSup) || "").trim();
    const key = `${dni || `raw:${String(raw).trim()}`}|${fechaReporte || "?"}`;
    if (!people.has(key)) {
      people.set(key, {
        dni,
        dniRaw: String(raw).trim(),
        trabajador: nombre,
        supervisor,
        fecha: fechaReporte,
        base: "Almuerzo",
        dniInvalido: !dni
      });
    }
  }

  return {
    base: "almuerzo",
    fileName: file.name,
    sheetName,
    people: [...people.values()],
    fechas: fechaReporte ? [fechaReporte] : [],
    count: people.size,
    fechaReporte
  };
}

/** Jarras · CI + Fecha (K). Hasta 3 archivos se unen. */
export async function parseJarrasFiles(files) {
  const list = Array.isArray(files) ? files : files ? [files] : [];
  const people = new Map();
  const fechas = new Set();
  const fileNames = [];

  for (const file of list) {
    fileNames.push(file.name);
    const buffer = await readFileBuffer(file);
    const { rows } = sheetToMatrix(buffer);
    const h = findHeaderRow(rows, ["ci", "fecha"]);
    if (h < 0) {
      // fallback: buscar CI solo
      const h2 = findHeaderRow(rows, ["ci"]);
      if (h2 < 0) throw new Error(`Jarras (${file.name}): no se encontró columna CI.`);
    }
    const headerRow = h >= 0 ? h : findHeaderRow(rows, ["ci"]);
    const header = rows[headerRow];
    const iCi = colIndex(header, "ci");
    const iDni = colIndex(header, "dni");
    const iApe = colIndex(header, "apellido");
    const iNom = colIndex(header, "nombre");
    const iFecha = colIndex(header, "fecha");

    for (let r = headerRow + 1; r < rows.length; r += 1) {
      const row = rows[r];
      if (!row || !row.length) continue;
      const raw = cell(row, iCi) || cell(row, iDni);
      if (isNoiseDoc(raw)) continue;
      const dni = normalizeDni(raw);
      const fecha = normalizeFecha(cell(row, iFecha));
      if (!dni && !isBadDniAttempt(raw)) continue;
      const ape = String(cell(row, iApe) || "").trim();
      const nom = String(cell(row, iNom) || "").trim();
      const trabajador = [ape, nom].filter(Boolean).join(" ").trim();
      const key = `${dni || `raw:${String(raw).trim()}`}|${fecha || "?"}`;
      if (!people.has(key)) {
        people.set(key, {
          dni,
          dniRaw: String(raw).trim(),
          trabajador,
          supervisor: "",
          fecha,
          base: "Jarras",
          dniInvalido: !dni
        });
      }
      if (fecha) fechas.add(fecha);
    }
  }

  return {
    base: "jarras",
    fileName: fileNames.join(" · "),
    sheetName: "merged",
    people: [...people.values()],
    fechas: [...fechas],
    count: people.size
  };
}
