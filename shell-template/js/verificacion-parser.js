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

function sheetToMatrix(buffer, { raw = false } = {}) {
  const XLSX = xlsx();
  const wb = XLSX.read(buffer, { type: "array", cellDates: true });
  const name = wb.SheetNames[0];
  const sheet = wb.Sheets[name];
  const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "", raw });
  return { sheetName: name, rows, workbook: wb };
}

/** Jarras Produccion_Licapa: busca hoja con CI/Fecha; raw:true para Date y CI numérico. */
function sheetToMatrixJarras(buffer) {
  const XLSX = xlsx();
  const wb = XLSX.read(buffer, { type: "array", cellDates: true });
  let sheetName = wb.SheetNames[0];
  let bestRows = null;
  for (const n of wb.SheetNames) {
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[n], {
      header: 1,
      defval: "",
      raw: true
    });
    const h =
      findHeaderRow(rows, ["ci", "fecha"]) >= 0 ||
      findHeaderRow(rows, ["ci"]) >= 0 ||
      findHeaderRow(rows, ["dni", "fecha"]) >= 0;
    if (h) {
      sheetName = n;
      bestRows = rows;
      break;
    }
    if (!bestRows) bestRows = rows;
  }
  return {
    sheetName,
    rows: bestRows || [],
    workbook: wb
  };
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

/** "07/12/2026 07:30" | "18:38" | "7:30:00 a. m." | Date → minutos desde 00:00. */
export function parseClockToMinutes(value, { allowNextDay = false } = {}) {
  if (value == null || value === "") return null;
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return value.getHours() * 60 + value.getMinutes();
  }
  if (typeof value === "number" && Number.isFinite(value)) {
    // Serial Excel fracción de día (0–1) o minutos raros
    if (value >= 0 && value < 1.5) {
      return Math.round(value * 1440) % 1440;
    }
    if (value >= 0 && value < 1440) return Math.round(value);
  }
  const s = String(value).trim();
  const ampm = s.match(/(\d{1,2}):(\d{2})(?::\d{2})?\s*(a\.?\s*m\.?|p\.?\s*m\.?|am|pm)\b/i);
  if (ampm) {
    let h = Number(ampm[1]);
    const mins = Number(ampm[2]);
    const isPm = /^p/i.test(ampm[3]);
    if (isPm && h < 12) h += 12;
    if (!isPm && h === 12) h = 0;
    return h * 60 + mins;
  }
  let m = s.match(/(?:^|\s)(\d{1,2}):(\d{2})(?::\d{2})?\s*$/);
  if (!m) m = s.match(/^(\d{1,2}):(\d{2})(?::\d{2})?/);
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

/** Áreas cortas: Asistencia GRUPO + Código Grupo / Ceco (Reporte de Horas). */
export const AREAS_ASISTENCIA = [
  "COSECHA",
  "PRODUCCION",
  "RIEGO",
  "SANIDAD",
  "CALIDAD",
  "MANTENIMIENTO",
  "PACKING",
  "MECANICO"
];

/**
 * GRUPO / Código Grupo / Ceco → Área corta:
 * COSECHA 02 / COSEHA → COSECHA · PRODUCCION QBERRIES I → PRODUCCION
 * ASEG. CALIDAD → CALIDAD · MNTO- AGRICOLA → MANTENIMIENTO
 */
export function normalizeAreaGrupo(raw) {
  const s = String(raw || "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toUpperCase()
    .replace(/[_./-]+/g, " ")
    .replace(/\s+/g, " ")
    .trim();
  if (!s) return "";
  // Cosecha (incluye typo COSEHA y COSECHA3)
  if (/(^|\s)COSEHA?\b/.test(s) || s.startsWith("COSECHA") || s.startsWith("COSEHA")) {
    return "COSECHA";
  }
  if (s.includes("PRODUCCION")) return "PRODUCCION";
  if (/(^|\s)RIEGO\b/.test(s) || s.startsWith("RIEGO")) return "RIEGO";
  if (/(^|\s)SANIDAD\b/.test(s) || s.startsWith("SANIDAD")) return "SANIDAD";
  // Código Grupo (Reporte de Horas): ASEG. CALIDAD · MNTO- AGRICOLA · …
  if (/\bASEG\b/.test(s) || s.includes("CALIDAD")) return "CALIDAD";
  if (/\bMNTO\b/.test(s) || s.includes("MANTEN")) return "MANTENIMIENTO";
  if (s.includes("PACKING") || s.includes("ACOPIO") || s.includes("PACK")) return "PACKING";
  if (s.includes("MECANIC")) return "MECANICO";
  return "";
}

function turnHoursFromClocks(t) {
  if (t == null || t.ini == null || t.fin == null) return null;
  let fin = t.fin;
  if (fin < t.ini) fin += 1440;
  const h = Math.round(((fin - t.ini) / 60) * 1000) / 1000;
  return h > 0 ? h : null;
}

/**
 * Horas del día = suma de turnos (ej. 07:30→12:00 = 4.5 + 13:00→18:06 = 5.1 → 9.6).
 * Si el Excel repite el total del día en cada fila, no duplicar.
 */
function finalizeAgriPeople(people) {
  const AM_STARTS = [6 * 60 + 30, 7 * 60 + 30];
  const AM_END = 12 * 60;
  const PM_START = 13 * 60;
  const PM_END = 18 * 60 + 6;
  const DAY_STEPS = [HORA_TOTAL_BASE, 10.1, 10.6, 11.1, 11.6, 12];
  const near = (a, b, tol = 8) => a != null && b != null && Math.abs(a - b) <= tol;
  const isAmStart = (m) => AM_STARTS.some((s) => near(m, s, 5));

  people.forEach((p) => {
    p.turns = (p.turns || [])
      .slice()
      .sort((a, b) => (a.ini ?? 9999) - (b.ini ?? 9999));

    p.turns.forEach((t) => {
      const fromClock = turnHoursFromClocks(t);
      if (fromClock != null && (t.horas == null || t.horas <= 0)) {
        t.horas = fromClock;
      }
      // Si TOTAL del Excel ≈ duración del tramo, OK; si TOTAL parece día completo
      // en un solo tramo corto, preferir reloj del tramo.
      if (
        fromClock != null &&
        t.horas != null &&
        t.horas > fromClock + 0.4 &&
        DAY_STEPS.some((x) => Math.abs(t.horas - x) <= 0.05)
      ) {
        t.horas = fromClock;
      }
    });

    const vals = p.turns.map((t) => t.horas).filter((n) => n != null && n > 0);

    if (
      vals.length >= 2 &&
      vals.every((h) => Math.abs(h - vals[0]) <= 0.02) &&
      DAY_STEPS.some((x) => Math.abs(vals[0] - x) <= 0.05)
    ) {
      // Mismo total de día repetido en cada turno → una sola vez
      p.totalHoras = vals[0];
    } else if (vals.length) {
      // Completo: sumar mañana + tarde (4.5 + 5.1 = 9.6)
      p.totalHoras = Math.round(vals.reduce((s, n) => s + n, 0) * 1000) / 1000;
    } else {
      p.totalHoras = 0;
    }

    const am = p.turns.find(
      (t) => isAmStart(t.ini) && t.fin != null && near(t.fin % 1440, AM_END)
    );
    const pm = p.turns.find(
      (t) =>
        near(t.ini, PM_START) &&
        t.fin != null &&
        (t.fin % 1440) >= PM_END - 5
    );
    if (am && pm) {
      const amH = am.horas > 0 ? am.horas : (AM_END - am.ini) / 60;
      const pmH = pm.horas > 0 ? pm.horas : (PM_END - PM_START) / 60;
      p.totalHoras = Math.round((amH + pmH) * 1000) / 1000;
    }

    if (Math.abs((p.totalHoras || 0) - HORA_TOTAL_BASE) <= 0.05) {
      p.totalHoras = HORA_TOTAL_BASE;
    }

    // Relojes del día: primer inicio · última salida (aunque haya 2 turnos)
    const withIni = p.turns.filter((t) => t.ini != null);
    const withFin = p.turns.filter((t) => t.fin != null);
    if (withIni.length) {
      const first = withIni.reduce((a, b) => (a.ini <= b.ini ? a : b));
      p.horaInicioMin = first.ini;
      p.horaInicioTexto = first.iniTxt || formatMinutesClock(first.ini);
    }
    if (withFin.length) {
      const last = withFin.reduce((a, b) => (a.fin >= b.fin ? a : b));
      p.horaFinMin = last.fin;
      p.horaFinTexto = last.finTxt || formatMinutesClock(last.fin);
    }

    p.horaTotal = formatHoraTotal(p.totalHoras);
    p.horaTotalNum = p.totalHoras;
    delete p.seenIni;
  });
}

/** Recalcula turnos / HORA TOTAL de una persona (tras completar con Reporte de Horas). */
export function recomputeAgriHours(person) {
  if (!person) return person;
  finalizeAgriPeople([person]);
  return person;
}

/**
 * Detalle de Asistencia (App): CÓDIGO EMPLEADO · H. INICIO · H. FIN · GRUPO.
 * Cruce vs CAS: entrada/salida ±20 min.
 */
function parseDetalleAsistenciaRows(rows, sheetName, fileName) {
  const h =
    findHeaderRow(rows, ["código empleado"]) >= 0
      ? findHeaderRow(rows, ["código empleado"])
      : findHeaderRow(rows, ["codigo empleado"]) >= 0
        ? findHeaderRow(rows, ["codigo empleado"])
        : findHeaderRow(rows, ["trabajador"]);
  if (h < 0) throw new Error("Detalle Asistencia: no se encontró cabecera.");

  const header = rows[h];
  const iCod = colIndex(header, "código empleado", "codigo empleado", "codigo");
  const iNom = colIndex(header, "trabajador");
  const iSup = colIndex(header, "supervisor", "visor");
  const iFundo = colIndex(header, "fundo");
  const iModulo = colIndex(header, "módulo", "modulo");
  const iActividad = colIndex(header, "actividad");
  const iGrupo = colIndex(header, "grupo");
  const iFecha = colIndex(header, "fecha");
  const iIni = colIndex(header, "h. inicio", "h.inicio", "hora inicio");
  const iFin = colIndex(header, "h. fin", "h.fin", "hora fin");
  const iTotal = colIndex(header, "total");

  if (iCod < 0 || iIni < 0) {
    throw new Error("Detalle Asistencia: faltan columnas CÓDIGO EMPLEADO / H. INICIO.");
  }

  const people = new Map();
  const fechas = new Set();
  const fundos = new Set();
  const actividades = new Set();
  const areas = new Set();

  for (let r = h + 1; r < rows.length; r += 1) {
    const row = rows[r];
    if (!row || !row.length) continue;
    const rawDoc = cell(row, iCod);
    if (isNoiseDoc(rawDoc)) continue;
    const dni = normalizeDni(rawDoc);
    const fecha = normalizeFecha(cell(row, iFecha));
    if (!dni && !isBadDniAttempt(rawDoc)) continue;

    const nombre = String(cell(row, iNom) || "").trim();
    const supervisor = String(cell(row, iSup) || "").trim();
    const fundo = String(cell(row, iFundo) || "").trim();
    const modulo = String(cell(row, iModulo) || "").trim();
    const actividad = String(cell(row, iActividad) || "").trim();
    const grupoRaw = String(cell(row, iGrupo) || "").trim();
    const area = normalizeAreaGrupo(grupoRaw);
    const horaInicioTexto = String(cell(row, iIni) || "").trim();
    const horaFinTexto = String(cell(row, iFin) || "").trim();
    let horaInicioMin = parseClockToMinutes(cell(row, iIni));
    let horaFinMin = parseClockToMinutes(cell(row, iFin));
    if (
      horaInicioMin != null &&
      horaFinMin != null &&
      horaFinMin < horaInicioMin
    ) {
      horaFinMin += 1440;
    }
    let horasPago = parseHorasPagoCell(cell(row, iTotal));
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
        modulo,
        actividad,
        grupo: grupoRaw,
        area,
        fecha,
        horaInicioTexto,
        horaFinTexto,
        horaInicioMin,
        horaFinMin,
        turns: [],
        seenIni: new Set(),
        totalHoras: 0,
        base: "Asistencia",
        source: "app",
        dniInvalido: !dni
      });
    }
    const prev = people.get(key);
    if (supervisor && !prev.supervisor) prev.supervisor = supervisor;
    if (fundo && !prev.fundo) prev.fundo = fundo;
    if (modulo && !prev.modulo) prev.modulo = modulo;
    if (actividad && !prev.actividad) prev.actividad = actividad;
    if (grupoRaw && !prev.grupo) {
      prev.grupo = grupoRaw;
      prev.area = area || prev.area;
    }
    if (nombre && (!prev.trabajador || /^\d+$/.test(prev.trabajador))) {
      prev.trabajador = nombre;
    }

    const iniKey = horaInicioMin != null ? String(horaInicioMin) : `row-${r}`;
    if (!prev.seenIni.has(iniKey)) {
      prev.seenIni.add(iniKey);
      prev.turns.push({
        ini: horaInicioMin,
        fin: horaFinMin,
        horas: horasPago,
        iniTxt: formatMinutesClock(horaInicioMin),
        finTxt: formatMinutesClock(horaFinMin),
        actividad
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
    if (area) areas.add(area);
  }

  finalizeAgriPeople(people);

  return {
    base: "agri",
    source: "detalle-asistencia",
    fileName,
    sheetName,
    people: [...people.values()],
    fechas: [...fechas],
    fundos: [...fundos].sort((a, b) => a.localeCompare(b, "es")),
    actividades: [...actividades].sort((a, b) => a.localeCompare(b, "es")),
    areas: [...areas].sort((a, b) => a.localeCompare(b, "es")),
    count: people.size
  };
}

/** App Detalle Asistencia (preferido) o Agri Tracer legacy. */
export async function parseAgriFile(file) {
  const buffer = await readFileBuffer(file);
  const XLSX = xlsx();
  const wb = XLSX.read(buffer, { type: "array", cellDates: true });

  let sheetName =
    wb.SheetNames.find((n) => /asistencia|detalle/i.test(n)) ||
    wb.SheetNames.find((n) => /^sheet1$/i.test(n)) ||
    wb.SheetNames.find((n) => {
      const rows = XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, defval: "" });
      return (
        findHeaderRow(rows, ["código empleado"]) >= 0 ||
        findHeaderRow(rows, ["codigo empleado"]) >= 0 ||
        findHeaderRow(rows, ["documento"]) >= 0
      );
    }) ||
    wb.SheetNames[0];

  const rows = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], {
    header: 1,
    defval: "",
    raw: false
  });

  // Formato App: Detalle de Asistencia
  const isDetalleApp =
    (findHeaderRow(rows, ["código empleado"]) >= 0 ||
      findHeaderRow(rows, ["codigo empleado"]) >= 0) &&
    (findHeaderRow(rows, ["h. inicio"]) >= 0 ||
      findHeaderRow(rows, ["h.inicio"]) >= 0 ||
      findHeaderRow(rows, ["grupo"]) >= 0);
  if (isDetalleApp) {
    return parseDetalleAsistenciaRows(rows, sheetName, file.name);
  }

  const h = findHeaderRow(rows, ["documento"]);
  if (h < 0) {
    throw new Error(
      "No se reconoció el Excel. Usa Detalle de Asistencia (CÓDIGO EMPLEADO · H. INICIO) o Agri Tracer (Documento)."
    );
  }

  const header = rows[h];
  const iDoc = colIndex(header, "documento");
  const iCod = colIndex(header, "código trabajador", "codigo trabajador");
  const iNom = colIndex(header, "trabajador");
  const iSup = colIndex(header, "supervisor");
  const iFundo = colIndex(header, "fundo");
  const iActividad = colIndex(header, "actividad");
  const iGrupo = colIndex(header, "código grupo", "codigo grupo", "grupo");
  const iCeco = colIndex(header, "ceco");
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
  const areas = new Set();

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
    const grupoRaw = String(cell(row, iGrupo) || "").trim();
    const cecoRaw = String(cell(row, iCeco) || "").trim();
    // Código Grupo (ASEG. CALIDAD / MNTO- AGRICOLA) o Ceco (PRODUCCION …)
    const area = normalizeAreaGrupo(grupoRaw) || normalizeAreaGrupo(cecoRaw);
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
        grupo: grupoRaw,
        ceco: cecoRaw,
        fecha,
        horaInicioTexto,
        horaFinTexto,
        horaInicioMin,
        horaFinMin,
        turns: [],
        seenIni: new Set(),
        totalHoras: 0,
        base: "Reporte Horas",
        source: "agri-tracer",
        area,
        dniInvalido: !dni
      });
    }
    const prev = people.get(key);
    if (supervisor && !prev.supervisor) prev.supervisor = supervisor;
    if (fundo && !prev.fundo) prev.fundo = fundo;
    if (actividad && !prev.actividad) prev.actividad = actividad;
    if (grupoRaw && !prev.grupo) prev.grupo = grupoRaw;
    if (cecoRaw && !prev.ceco) prev.ceco = cecoRaw;
    if (area && !prev.area) prev.area = area;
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
    if (area) areas.add(area);
  }

  finalizeAgriPeople(people);

  return {
    base: "agri",
    source: "agri-tracer",
    fileName: file.name,
    sheetName,
    people: [...people.values()],
    fechas: [...fechas],
    fundos: [...fundos].sort((a, b) => a.localeCompare(b, "es")),
    actividades: [...actividades].sort((a, b) => a.localeCompare(b, "es")),
    areas: [...areas].sort((a, b) => a.localeCompare(b, "es")),
    count: people.size
  };
}

/** Molinete / CAS · LISTADO DE ASISTENCIAS · CODIGO + FECHA|F.INGRESO. */
export async function parseMolineteFile(file) {
  const buffer = await readFileBuffer(file);
  const { rows, sheetName } = sheetToMatrix(buffer);

  // Cabecera: CODIGO + (FECHA | F.INGRESO | F.SALIDA)
  let h = findHeaderRow(rows, ["codigo", "fecha"]);
  if (h < 0) h = findHeaderRow(rows, ["codigo", "f.ingreso"]);
  if (h < 0) h = findHeaderRow(rows, ["código", "f.ingreso"]);
  if (h < 0) h = findHeaderRow(rows, ["codigo", "f.salida"]);
  if (h < 0) h = findHeaderRow(rows, ["codigo"]);
  if (h < 0) throw new Error("CAS: no se encontró cabecera CODIGO.");

  const header = rows[h];
  const iCod = colIndex(header, "codigo", "código");
  const iNom = colIndex(header, "trabajador");
  // Fecha dedicada (col K legacy) o embebida en F.INGRESO / F.SALIDA
  const iFecha = colIndex(header, "fecha");
  const iFIng = colIndex(header, "f.ingreso", "fingreso", "fecha ingreso", "ingreso");
  const iFSal = colIndex(header, "f.salida", "fsalida", "fecha salida");
  const iEnt = colIndex(header, "h.entrada", "h.entrada", "entrada");
  const iSal = colIndex(header, "h.salida", "h.salida", "salida");

  if (iCod < 0) throw new Error("CAS: no se encontró columna CODIGO.");

  const people = new Map();
  const fechas = new Set();

  for (let r = h + 1; r < rows.length; r += 1) {
    const row = rows[r];
    if (!row || !row.length) continue;
    const raw = cell(row, iCod);
    if (isNoiseDoc(raw)) continue;
    const dni = normalizeDni(raw);

    const rawFecha =
      (iFecha >= 0 ? cell(row, iFecha) : "") ||
      (iFIng >= 0 ? cell(row, iFIng) : "") ||
      (iFSal >= 0 ? cell(row, iFSal) : "");
    const fecha = normalizeFecha(rawFecha);
    if (!dni && !isBadDniAttempt(raw)) continue;

    const nombre = String(cell(row, iNom) || "").trim();

    // Preferir H.ENTRADA/H.SALIDA; si no, usar F.INGRESO / F.SALIDA (fecha+hora)
    const entSrc = iEnt >= 0 ? cell(row, iEnt) : iFIng >= 0 ? cell(row, iFIng) : "";
    const salSrc = iSal >= 0 ? cell(row, iSal) : iFSal >= 0 ? cell(row, iFSal) : "";
    const horaEntradaTexto = String(entSrc || "").trim();
    const horaSalidaTexto = String(salSrc || "").trim();
    let horaEntradaMin = parseClockToMinutes(entSrc);
    let horaSalidaMin = parseClockToMinutes(salSrc);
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

/** Excel col letter → 0-based index (H=7, K=10). */
function colLetterIdx(letter) {
  let n = 0;
  const s = String(letter || "").toUpperCase().replace(/[^A-Z]/g, "");
  for (let i = 0; i < s.length; i += 1) n = n * 26 + (s.charCodeAt(i) - 64);
  return n - 1;
}

/**
 * Jarras Produccion_Licapa (y similares):
 * - Col H = CI (DNI 8 dígitos) · Col K = Fecha · G=DNI texto · I/J nombre
 * Hasta 3 archivos se unen (p. ej. Licapa + Licapa II).
 */
export async function parseJarrasFiles(files) {
  const list = Array.isArray(files) ? files : files ? [files] : [];
  const people = new Map();
  const fechas = new Set();
  const fileNames = [];
  const perFile = [];
  const COL_H = colLetterIdx("H"); // CI
  const COL_G = colLetterIdx("G"); // DNI texto
  const COL_K = colLetterIdx("K"); // Fecha

  for (const file of list) {
    fileNames.push(file.name);
    const buffer = await readFileBuffer(file);
    const { rows, sheetName } = sheetToMatrixJarras(buffer);
    let headerRow = findHeaderRow(rows, ["ci", "fecha"]);
    if (headerRow < 0) headerRow = findHeaderRow(rows, ["ci"]);
    if (headerRow < 0) headerRow = findHeaderRow(rows, ["dni", "fecha"]);
    if (headerRow < 0) headerRow = findHeaderRow(rows, ["dni"]);
    if (headerRow < 0) headerRow = findHeaderRow(rows, ["etiqueta"]);
    if (headerRow < 0) headerRow = 0;

    const header = rows[headerRow] || [];
    const iCi = colIndex(header, "ci");
    const iDniHdr = colIndex(header, "dni");
    const iApe = colIndex(header, "apellido");
    const iNom = colIndex(header, "nombre", "trabajador");
    const iFechaHdr = colIndex(header, "fecha");
    // Col H = CI (prioridad). Si H vacío, G / header DNI.
    const iDniPrimary = iCi === COL_H || iCi < 0 ? COL_H : iCi;
    const iFecha = iFechaHdr >= 0 ? iFechaHdr : COL_K;
    let added = 0;

    for (let r = headerRow + 1; r < rows.length; r += 1) {
      const row = rows[r];
      if (!row || !row.length) continue;
      const rawH = cell(row, iDniPrimary);
      const rawG = cell(row, iDniHdr >= 0 ? iDniHdr : COL_G);
      const raw =
        normalizeDni(rawH) != null
          ? rawH
          : normalizeDni(rawG) != null
            ? rawG
            : rawH || rawG;
      if (isNoiseDoc(raw) && isNoiseDoc(rawG)) continue;
      const dni = normalizeDni(raw) || normalizeDni(rawG);
      let fecha = normalizeFecha(cell(row, iFecha));
      if (!fecha) fecha = normalizeFecha(cell(row, COL_K));
      if (!dni && !isBadDniAttempt(raw) && !isBadDniAttempt(rawG)) continue;
      const ape = String(cell(row, iApe) || "").trim();
      const nom = String(cell(row, iNom) || "").trim();
      const trabajador = [ape, nom]
        .filter((t) => t && !/^\(?\d/.test(t) && t.toUpperCase() !== "S/N")
        .join(" ")
        .trim();
      const key = `${dni || `raw:${String(raw).trim()}`}|${fecha || "?"}`;
      if (!people.has(key)) {
        people.set(key, {
          dni,
          dniRaw: String(raw ?? "").trim(),
          trabajador,
          supervisor: "",
          fecha,
          base: "Jarras",
          dniInvalido: !dni,
          sourceCol: "H",
          fileName: file.name,
          sheetName
        });
        added += 1;
      } else if (trabajador) {
        const prev = people.get(key);
        if (!prev.trabajador) prev.trabajador = trabajador;
      }
      if (fecha) fechas.add(fecha);
    }
    perFile.push({ name: file.name, sheetName, personas: added, rows: rows.length });
  }

  return {
    base: "jarras",
    fileName: fileNames.join(" · "),
    sheetName: "merged",
    people: [...people.values()],
    fechas: [...fechas],
    count: people.size,
    files: list.length,
    perFile
  };
}
