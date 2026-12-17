/** Tabla: una fila por persona/día con Suma de Horas Pago + reloj turnos. */

import {
  matchExactHourStep,
  classifyDayHours,
  HOURS_LABEL,
  HOUR_BASE,
  isNombreTrabajadorVacio
} from "./excel-parser.js?v=20261217focus1";
import {
  ACTIVIDADES_HORARIO_NUEVO,
  isActividadHorarioNuevo,
  matchActividadHorarioNuevoLabel,
  normActividadHorario,
  actividadHorarioKey
} from "./horarios-cosecha.js?v=20261217focus1";

const ACT_SIN_ACTIVIDAD = "(Sin actividad)";

function escapeHtml(value) {
  return String(value ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

/** Hasta 3 decimales (5.5 → 5.5, 7.333333 → 7.333). */
function formatHour(value) {
  if (value == null || value === "") return "";
  const n = Number(value);
  if (!Number.isFinite(n)) return String(value);
  return String(Math.round(n * 1e3) / 1e3);
}

function fillSelect(select, values, blankLabel, opts = {}) {
  if (!select) return;
  const current = select.value;
  const list = [...values];
  let nextVal = list.includes(current) ? current : "";
  if (!nextVal && current && opts.keepByNorm) {
    const hit = list.find((v) => normVariedad(v) === normVariedad(current));
    if (hit) nextVal = hit;
  }
  /* No borrar fundo/supervisor activo aunque el foco (errores) no lo liste aún */
  if (!nextVal && current && opts.keepValue) {
    if (!list.includes(current)) list.unshift(current);
    nextVal = current;
  }
  const nextSig = `${blankLabel}\u0001${list.join("\u0001")}\u0001${nextVal}`;
  const curSig = `${select.options[0]?.textContent || ""}\u0001${[...select.options]
    .slice(1)
    .map((o) => o.value)
    .join("\u0001")}\u0001${select.value}`;
  if (curSig === nextSig) return;
  fillingTareoFilters += 1;
  try {
    select.innerHTML = `<option value="">${blankLabel}</option>${list
      .map((v) => `<option value="${escapeHtml(v)}">${escapeHtml(v)}</option>`)
      .join("")}`;
    select.value = nextVal;
    if (select.id === "fltVariedad") {
      select.title = nextVal ? `Variedad ${nextVal}` : "Variedad";
    }
  } finally {
    fillingTareoFilters -= 1;
  }
}

function rowVariedad(row) {
  return String(row?.sessionVariedad || row?.variedad || "").trim();
}

function normVariedad(value) {
  return String(value || "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toUpperCase()
    .replace(/\s+/g, " ")
    .trim();
}

/** Etiqueta estable para el select (Excel trae SEKOYA POP / MAGICA). */
function canonicalVariedadLabel(value) {
  const n = normVariedad(value);
  if (n === "SEKOYA POP") return "Sekoya Pop";
  if (n === "MAGICA") return "Mágica";
  return String(value || "").trim();
}

function uniqueVariedadLabels(values) {
  const byNorm = new Map();
  (values || []).forEach((v) => {
    const raw = String(v || "").trim();
    if (!raw) return;
    const key = normVariedad(raw);
    if (!key || byNorm.has(key)) return;
    byNorm.set(key, canonicalVariedadLabel(raw));
  });
  return [...byNorm.values()].sort((a, b) => a.localeCompare(b, "es"));
}

/** Fundo → variedades del catálogo gerencial / lotes-licapa. */
function variedadesCatalogoFundo(fundo) {
  const key = normVariedad(fundo);
  if (!key) return [];
  if (key === "LICAPA III" || key === "LICAPA II") return ["Sekoya Pop", "Mágica"];
  if (key === "LICAPA" || key === "LICAPA I") return ["Sekoya Pop"];
  return [];
}

let loteVariedadResolver = null;

export function setLoteVariedadResolver(fn) {
  loteVariedadResolver = typeof fn === "function" ? fn : null;
}

function variedadDesdeLote(row) {
  if (!loteVariedadResolver) return "";
  return String(loteVariedadResolver(row) || "").trim();
}

/**
 * Enlaza variedad con Excel Q, lote del catálogo y fundo.
 * Sin variedad en Q no se descarta: supervisor/calidad siguen el fundo/lote.
 */
export function matchVariedadFilter(row, variedad) {
  const want = String(variedad || "").trim();
  if (!want) return true;
  const wantN = normVariedad(want);
  if (!wantN) return true;

  const explicit = rowVariedad(row);
  if (explicit) return normVariedad(explicit) === wantN;

  const fromLote = variedadDesdeLote(row);
  if (fromLote) return normVariedad(fromLote) === wantN;

  const fundoVars = variedadesCatalogoFundo(row?.fundo);
  if (!fundoVars.length) return false;
  return fundoVars.some((v) => normVariedad(v) === wantN);
}

let fillingTareoFilters = 0;

export function isFillingTareoFilters() {
  return fillingTareoFilters > 0;
}

/** Estado del multi-select de actividades (tareo). */
const actividadFilterState = {
  available: [],
  selected: [],
  initialized: false
};

function uniqueActividades(rows) {
  const set = new Set();
  let hasBlank = false;
  (rows || []).forEach((r) => {
    const a = String(r.actividad || "").trim();
    if (!a) hasBlank = true;
    else set.add(a);
  });
  const list = [...set].sort((a, b) => a.localeCompare(b, "es"));
  if (hasBlank) list.push(ACT_SIN_ACTIVIDAD);
  return list;
}

/** Une actividades del Excel + las 9 predeterminadas (etiqueta canónica si no hay match). */
function buildActividadOptions(excelActs) {
  const byNorm = new Map();
  excelActs.forEach((a) => {
    const n = normActividadHorario(a);
    if (n && !byNorm.has(n)) byNorm.set(n, a);
  });

  const options = [];
  const seen = new Set();

  ACTIVIDADES_HORARIO_NUEVO.forEach((label) => {
    const match =
      excelActs.find((a) => matchActividadHorarioNuevoLabel(a) === label) ||
      excelActs.find((a) => isActividadHorarioNuevo(a) && normActividadHorario(a).includes(normActividadHorario(label))) ||
      null;
    const value = match || label;
    const key = normActividadHorario(value);
    if (seen.has(key)) return;
    seen.add(key);
    options.push(value);
  });

  excelActs.forEach((a) => {
    const key = normActividadHorario(a);
    if (seen.has(key)) return;
    seen.add(key);
    options.push(a);
  });

  return options;
}

function rowSumaHoras(row) {
  return Number(row?.sumaHorasPago ?? row?.totalDia ?? row?.horas ?? row?.hoursByDay?.["Suma de Horas Pago"]);
}

/** Predeterminadas: las 9 de cosecha + actividades con corte (suma < 9.6). */
export function defaultSelectedActividades(available, rows = []) {
  const list = available || [];
  const picked = [];
  ACTIVIDADES_HORARIO_NUEVO.forEach((label) => {
    const found =
      list.find((a) => matchActividadHorarioNuevoLabel(a) === label) ||
      list.find((a) => actividadHorarioKey(a) === actividadHorarioKey(label));
    if (found && !picked.includes(found)) picked.push(found);
  });
  /* Incluir “(Sin actividad)” para DNI vacío / filas sin actividad */
  if (list.includes(ACT_SIN_ACTIVIDAD) && !picked.includes(ACT_SIN_ACTIVIDAD)) {
    picked.push(ACT_SIN_ACTIVIDAD);
  }
  (rows || []).forEach((r) => {
    const sum = rowSumaHoras(r);
    const esCorte = Number.isFinite(sum) && sum > 0 && sum < 9.6 - 0.02;
    const esExtra = Number.isFinite(sum) && sum > 9.6 + 0.02 && sum <= 12.02;
    if (!esCorte && !esExtra) return;
    const raw = String(r.actividad || "").trim();
    if (!raw) {
      if (list.includes(ACT_SIN_ACTIVIDAD) && !picked.includes(ACT_SIN_ACTIVIDAD)) {
        picked.push(ACT_SIN_ACTIVIDAD);
      }
      return;
    }
    const found = list.find((a) => actividadHorarioKey(a) === actividadHorarioKey(raw));
    if (found && !picked.includes(found)) picked.push(found);
  });
  return picked;
}

export function getActividadFilterState() {
  return {
    available: [...actividadFilterState.available],
    selected: [...actividadFilterState.selected]
  };
}

export function setSelectedActividades(selected) {
  const byKey = new Map();
  actividadFilterState.available.forEach((a) => {
    byKey.set(actividadHorarioKey(a), a);
    byKey.set(String(a), a);
  });
  const out = [];
  const seen = new Set();
  (selected || []).forEach((raw) => {
    const s = String(raw || "").trim();
    if (!s) return;
    if (s === ACT_SIN_ACTIVIDAD) {
      if (
        actividadFilterState.available.includes(ACT_SIN_ACTIVIDAD) &&
        !seen.has(ACT_SIN_ACTIVIDAD)
      ) {
        seen.add(ACT_SIN_ACTIVIDAD);
        out.push(ACT_SIN_ACTIVIDAD);
      }
      return;
    }
    const hit = byKey.get(s) || byKey.get(actividadHorarioKey(s));
    if (!hit || seen.has(hit)) return;
    seen.add(hit);
    out.push(hit);
  });
  actividadFilterState.selected = out;
  actividadFilterState.initialized = true;
  syncActividadFilterButton();
  return out;
}

export function resetActividadFilterState() {
  actividadFilterState.available = [];
  actividadFilterState.selected = [];
  actividadFilterState.initialized = false;
  syncActividadFilterButton();
}

export function resetActividadFilterToDefaults() {
  actividadFilterState.selected = defaultSelectedActividades(actividadFilterState.available);
  syncActividadFilterButton();
}

export function syncActividadFilterButton() {
  const btn = document.getElementById("btnFltActividad");
  const text = document.getElementById("btnFltActividadText");
  if (!btn || !text) return;
  const n = actividadFilterState.selected.length;
  const total = actividadFilterState.available.length;
  btn.classList.toggle("has-value", n > 0);
  if (!n) {
    text.textContent = btn.dataset.placeholder || "Actividad…";
  } else if (n === total && total > 0) {
    text.textContent = `Todas (${n})`;
  } else if (n <= 2) {
    text.textContent = actividadFilterState.selected.join(", ");
  } else {
    text.textContent = `${n} actividades`;
  }
}

export function initActividadFilterFromRows(rows, { forceDefaults = true } = {}) {
  const excelActs = uniqueActividades(rows);
  actividadFilterState.available = buildActividadOptions(excelActs);
  if (forceDefaults || !actividadFilterState.initialized) {
    actividadFilterState.selected = defaultSelectedActividades(
      actividadFilterState.available,
      rows
    );
    actividadFilterState.initialized = true;
  } else {
    /* Conservar selección válida; completar defaults si quedó vacío */
    const availNorm = new Set(actividadFilterState.available.map((a) => actividadHorarioKey(a)));
    actividadFilterState.selected = actividadFilterState.selected.filter(
      (a) =>
        a === ACT_SIN_ACTIVIDAD
          ? actividadFilterState.available.includes(ACT_SIN_ACTIVIDAD)
          : availNorm.has(actividadHorarioKey(a))
    );
    if (!actividadFilterState.selected.length) {
      actividadFilterState.selected = defaultSelectedActividades(
        actividadFilterState.available,
        rows
      );
    }
  }
  syncActividadFilterButton();
}

function tipAttr(text) {
  if (!text) return "";
  return ` data-tip="${escapeHtml(text)}"`;
}

function stackTimesHtml(times, flag, tip) {
  const list = Array.isArray(times) ? times.filter(Boolean) : [];
  if (!list.length) return `<td class="cell-clock"></td>`;
  const danger = flag === "rojo";
  const warn = flag === "aviso";
  const tipClass = danger || warn ? " has-tip has-tip--cell" : "";
  const cls = danger
    ? `cell-clock is-cell-danger${tipClass}`
    : warn
      ? `cell-clock is-cell-warn${tipClass}`
      : "cell-clock";
  return `<td class="${cls}"${danger || warn ? tipAttr(tip) : ""}>${list
    .map((t) => `<span>${escapeHtml(t)}</span>`)
    .join("")}</td>`;
}

/** Clave de día: nunca mezclar dos fechas distintas. */
function dayViewKey(row) {
  const doc = String(row.documento || "").trim();
  const id =
    doc ||
    (String(row.codigoTrabajador || "").replace(/\D/g, "")
      ? `c:${String(row.codigoTrabajador || "").replace(/\D/g, "")}`
      : "") ||
    (String(row.trabajador || "").trim()
      ? `n:${String(row.trabajador || "")
          .normalize("NFD")
          .replace(/[\u0300-\u036f]/g, "")
          .toUpperCase()
          .replace(/\s+/g, " ")
          .trim()}`
      : "") ||
    `row-${row.excelRow || row.rowIndex || "?"}`;
  if (row.fecha) return `${id}|${row.fecha}|${row.macroPartida || ""}`;
  if (row.fechaSerial != null) {
    return `${id}|serial-${row.fechaSerial}|${row.macroPartida || ""}`;
  }
  const clock = row.horaInicioTexto || row.horaInicioKey || `row-${row.excelRow || row.rowIndex}`;
  return `${id}|sin-fecha|${clock}|${row.macroPartida || ""}`;
}

/** Agrupa turnos del mismo DNI + fecha + macro en una sola fila de vista. */
export function collapseToDayRows(rows) {
  const map = new Map();
  rows.forEach((row) => {
    const key = dayViewKey(row);
    if (!map.has(key)) {
      map.set(key, {
        ...row,
        _turnHours: [],
        _turnStarts: [],
        _turnEnds: [],
        _iniFlag: "ok",
        _finFlag: "ok"
      });
    }
    const agg = map.get(key);
    if (row.horasTurno != null && Number.isFinite(Number(row.horasTurno))) {
      agg._turnHours.push({
        hours: Number(row.horasTurno),
        ini: row.horaInicioMin ?? 9999,
        iniTxt: row.horaInicioTexto || "",
        finTxt: row.horaFinTexto || "",
        iniKey: row.horaInicioKey || row.horaInicioTexto || `row-${row.excelRow || row.rowIndex}`,
        iniFlag: row.dayFlags?.horaInicio || "ok",
        finFlag: row.dayFlags?.horaFin || "ok"
      });
    }
    if (row.status === "rojo" || (row.flags || []).includes("rojo") || (row.flags || []).includes("cruce")) {
      agg.status = "rojo";
    } else if (row.status === "aviso" && agg.status !== "rojo") agg.status = "aviso";
    else if (
      row.status === "posible-salida" &&
      agg.status !== "rojo" &&
      agg.status !== "aviso"
    ) {
      agg.status = "posible-salida";
    }
    if (row.dayFlags) {
      agg.dayFlags = { ...agg.dayFlags, ...row.dayFlags };
    }
    if (row.tipHoras) agg.tipHoras = row.tipHoras;
    if (row.tipCruce) agg.tipCruce = row.tipCruce;
    if (row.dayFlags?.horaInicio === "rojo" && row.tipHoraInicio) {
      agg.tipHoraInicio = row.tipHoraInicio;
    }
    if (row.tipCruce && !agg.tipHoraInicio) agg.tipHoraInicio = row.tipCruce;
    if (row.dayFlags?.horaFin === "rojo" && row.tipHoraFin) {
      agg.tipHoraFin = row.tipHoraFin;
    }
    if (row.flags?.length) {
      agg.flags = [...new Set([...(agg.flags || []), ...row.flags])];
    }
    if (row.tipDuplicado) agg.tipDuplicado = row.tipDuplicado;
    if (row.actividad) {
      if (!agg.actividad) agg.actividad = row.actividad;
      else if (agg.actividad !== row.actividad && !String(agg.actividad).includes(row.actividad)) {
        agg.actividad = `${agg.actividad} / ${row.actividad}`;
      }
    }
    if (row.ceco) {
      if (!agg.ceco) agg.ceco = row.ceco;
      else if (agg.ceco !== row.ceco && !String(agg.ceco).includes(row.ceco)) {
        agg.ceco = `${agg.ceco} / ${row.ceco}`;
      }
    }
    if (row.dayFlags?.ceco === "rojo") {
      agg.dayFlags = { ...(agg.dayFlags || {}), ceco: "rojo" };
      if (row.tipCeco) agg.tipCeco = row.tipCeco;
    }
    if (row.dayFlags?.actividad === "rojo") {
      agg.dayFlags = { ...(agg.dayFlags || {}), actividad: "rojo" };
      if (row.tipActividad) agg.tipActividad = row.tipActividad;
      if (row.actividad) agg.actividad = row.actividad;
    }
    if (row.dayFlags?.documento === "rojo" || row.documentoVacio) {
      agg.dayFlags = { ...(agg.dayFlags || {}), documento: "rojo" };
      if (row.tipDocumento) agg.tipDocumento = row.tipDocumento;
      if (row.codigoTrabajador) agg.codigoTrabajador = row.codigoTrabajador;
      agg.documentoVacio = true;
    }
    if (row.dayFlags?.trabajador === "rojo") {
      agg.dayFlags = { ...(agg.dayFlags || {}), trabajador: "rojo" };
      if (row.tipTrabajador) agg.tipTrabajador = row.tipTrabajador;
      if (!String(agg.trabajador || "").trim()) agg.trabajador = "";
    }
    if (row.dayFlags?.equipo === "rojo") {
      agg.dayFlags = { ...(agg.dayFlags || {}), equipo: "rojo" };
      if (row.tipEquipo) agg.tipEquipo = row.tipEquipo;
    } else if (row.tipEquipo) {
      agg.tipEquipo = row.tipEquipo;
    }
    if (row.codigoTrabajador && !agg.codigoTrabajador) {
      agg.codigoTrabajador = row.codigoTrabajador;
    }
  });

  return [...map.values()].map((agg) => {
    // Todos los turnos (incluye inicio repetido si hay registro doble)
    const allTurns = (agg._turnHours || []).slice().sort((a, b) => a.ini - b.ini);
    // Para sumar: un turno por hora de inicio (mismo día)
    const seen = new Set();
    const turns = allTurns.filter((t) => {
      const k = String(t.iniKey || t.iniTxt || t.hours);
      if (seen.has(k)) return false;
      seen.add(k);
      return true;
    });

    const turnos = turns.map((t) => t.hours);
    // Suma de turnos del mismo día (5.5 + 4.6 = 10.1)
    let sum = Math.round(turnos.reduce((s, n) => s + n, 0) * 1e10) / 1e10;
    let detalle = turnos.map((n) => formatHour(n)).join(" + ");

    // Si el Excel trae el TOTAL del día (9.6/10.1/10.6) repetido en cada turno, no sumar dos veces
    if (
      turnos.length >= 2 &&
      turnos.every((h) => matchExactHourStep(h) != null) &&
      turnos.every((h) => Math.abs(h - turnos[0]) <= 0.02)
    ) {
      sum = turnos[0];
      detalle = formatHour(sum);
    }

    // Suma del día (cualquier actividad): < 9.6 → posible salida
    let sumaFlag = agg.dayFlags?.[HOURS_LABEL] || "ok";
    {
      const classified = classifyDayHours(sum);
      sumaFlag = classified.flag === "na" ? "na" : classified.flag;
      if (classified.tip) agg.tipHoras = classified.tip;
      if (!Array.isArray(agg.flags)) agg.flags = [];
      if (!agg.dayFlags) agg.dayFlags = {};
      agg.dayFlags[HOURS_LABEL] = sumaFlag;
      if (sumaFlag === "rojo") {
        agg.status = "rojo";
        if (!agg.flags.includes("rojo")) agg.flags.push("rojo");
      } else if (
        (sumaFlag === "aviso" || sumaFlag === "aviso-hora") &&
        agg.status !== "rojo"
      ) {
        agg.status = "aviso";
        if (!agg.flags.includes("aviso")) agg.flags.push("aviso");
      } else if (
        sumaFlag === "posible-salida" &&
        agg.status !== "rojo" &&
        agg.status !== "aviso"
      ) {
        agg.status = "posible-salida";
        if (!agg.flags.includes("posible-salida")) agg.flags.push("posible-salida");
      }
    }
    const inicios = allTurns.map((t) => t.iniTxt).filter(Boolean);
    const fines = allTurns.map((t) => t.finTxt).filter(Boolean);
    const iniFlag =
      turns.some((t) => t.iniFlag === "rojo") || agg.dayFlags?.horaInicio === "rojo"
        ? "rojo"
        : turns.some((t) => t.iniFlag === "aviso") || agg.dayFlags?.horaInicio === "aviso"
          ? "aviso"
          : "ok";
    const finFlag =
      turns.some((t) => t.finFlag === "rojo") || agg.dayFlags?.horaFin === "rojo"
        ? "rojo"
        : turns.some((t) => t.finFlag === "aviso") || agg.dayFlags?.horaFin === "aviso"
          ? "aviso"
          : "ok";
    const tipIni =
      agg.tipHoraInicio ||
      (iniFlag === "rojo"
        ? "Error: falta hora de inicio."
        : iniFlag === "aviso"
          ? "Aviso: revisar horario de inicio / descanso."
          : "");
    const tipFin =
      agg.tipHoraFin ||
      (finFlag === "rojo"
        ? "Error: falta hora de fin o fin ≤ inicio."
        : finFlag === "aviso"
          ? "Aviso: revisar horario de fin / descanso."
          : "");

    // Datos rotos / cruce sí anulan el pase. Horario irregular con suma < 9.6
    // se queda en “posible-salida” (si no, no salen en Posibles salidas).
    const isPase =
      sumaFlag === "posible-salida" ||
      agg.status === "posible-salida" ||
      (agg.flags || []).includes("posible-salida");
    const isExtra =
      sumaFlag === "aviso" ||
      sumaFlag === "aviso-hora" ||
      agg.status === "aviso" ||
      (agg.flags || []).includes("aviso") ||
      (Number.isFinite(sum) && sum > 9.6 + 0.02 && sum <= 12.02);
    const hardBlock =
      agg.dayFlags?.ceco === "rojo" ||
      agg.dayFlags?.documento === "rojo" ||
      agg.dayFlags?.trabajador === "rojo" ||
      Boolean(agg.tipCruce) ||
      (agg.flags || []).includes("cruce") ||
      (agg.flags || []).includes("ceco") ||
      (agg.flags || []).includes("sin-documento") ||
      (agg.flags || []).includes("sin-trabajador") ||
      (agg.flags || []).includes("actividad-invalida") ||
      (agg.flags || []).includes("equipo-incompleto");
    const hardDataError =
      hardBlock ||
      (!isPase &&
        !isExtra &&
        (iniFlag === "rojo" ||
          finFlag === "rojo" ||
          (agg.flags || []).includes("rojo")));
    if (hardDataError) {
      agg.status = "rojo";
      if (!Array.isArray(agg.flags)) agg.flags = [];
      if (!agg.flags.includes("rojo")) agg.flags.push("rojo");
    } else if (isPase) {
      agg.status = "posible-salida";
      if (!Array.isArray(agg.flags)) agg.flags = [];
      if (!agg.flags.includes("posible-salida")) agg.flags.push("posible-salida");
    } else if (isExtra) {
      agg.status = "aviso";
      if (!Array.isArray(agg.flags)) agg.flags = [];
      if (!agg.flags.includes("aviso")) agg.flags.push("aviso");
    }

    delete agg._turnHours;
    delete agg._turnStarts;
    delete agg._turnEnds;
    delete agg._iniFlag;
    delete agg._finFlag;

    return {
      ...agg,
      status: agg.status,
      sumaHorasPago: sum,
      totalDia: sum,
      horas: sum,
      turnosDetalle: detalle,
      turnosCount: turnos.length || 1,
      horasInicioDetalle: inicios,
      horasFinDetalle: fines,
      tipHoraInicio: tipIni,
      tipHoraFin: tipFin,
      dayFlags: {
        ...(agg.dayFlags || {}),
        [HOURS_LABEL]: sumaFlag,
        horaInicio: iniFlag,
        horaFin: finFlag
      }
    };
  });
}

export function populateFilters(state, options = {}) {
  fillingTareoFilters += 1;
  try {
    const errorOnly = Boolean(options.errorOnly);
    const warnOnly = Boolean(options.warnOnly);
    const paseOnly = Boolean(options.paseOnly);
    const dupOnly = Boolean(options.dupOnly);
    const allRows = state?.validated?.rows || [];
    const rows = errorOnly
      ? allRows.filter(
          (r) =>
            r.status === "rojo" ||
            Boolean(r.documentoVacio) ||
            (r.flags || []).includes("rojo") ||
            (r.flags || []).includes("sin-documento") ||
            (r.flags || []).includes("duplicado")
        )
        : warnOnly
          ? allRows.filter((r) => isAdvertenciaDay(r))
          : paseOnly
          ? allRows.filter((r) => isPosibleSalidaDay(r))
          : dupOnly
            ? allRows.filter((r) => (r.flags || []).includes("duplicado"))
            : allRows;

    const fechaSel = document.getElementById("fltFecha")?.value || "";
    const variedadSel = document.getElementById("fltVariedad")?.value || "";
    const fundoSel = document.getElementById("fltFundo")?.value || "";

    const byFecha = fechaSel
      ? rows.filter((r) => String(r.fecha || "").trim() === fechaSel)
      : rows;
    const byVariedad = variedadSel
      ? byFecha.filter((r) => matchVariedadFilter(r, variedadSel))
      : byFecha;
    const byFundo = fundoSel ? byFecha.filter((r) => r.fundo === fundoSel) : byFecha;
    const linked =
      variedadSel || fundoSel
        ? byFecha.filter((r) => {
            if (variedadSel && !matchVariedadFilter(r, variedadSel)) return false;
            if (fundoSel && r.fundo !== fundoSel) return false;
            return true;
          })
        : byFecha;

    fillSelect(
      document.getElementById("fltSupervisor"),
      [...new Set(linked.map((r) => r.supervisor).filter(Boolean))].sort((a, b) =>
        a.localeCompare(b, "es")
      ),
      "Supervisor",
      { keepValue: true }
    );
    fillSelect(
      document.getElementById("fltFundo"),
      [...new Set(byVariedad.map((r) => r.fundo).filter(Boolean))].sort((a, b) =>
        a.localeCompare(b, "es")
      ),
      "Fundo",
      { keepValue: true }
    );
    const variedadesOpts = uniqueVariedadLabels([
      ...byFundo.map((r) => rowVariedad(r)),
      ...byFundo.map((r) => variedadDesdeLote(r)),
      ...[...new Set(byFundo.map((r) => r.fundo))].flatMap((fundo) =>
        variedadesCatalogoFundo(fundo)
      )
    ]);
    fillSelect(document.getElementById("fltVariedad"), variedadesOpts, "Variedad", {
      keepByNorm: true
    });

    initActividadFilterFromRows(allRows, {
      forceDefaults: !actividadFilterState.initialized
    });

    const estado = document.getElementById("fltEstado");
    if (estado && errorOnly) {
      if (estado.value !== "rojo" || estado.options.length !== 1) {
        estado.innerHTML = `<option value="rojo">Errores (DNI · dup · cruce · &gt;12)</option>`;
        estado.value = "rojo";
      }
      estado.disabled = true;
    } else if (estado && warnOnly) {
      if (estado.value !== "aviso" || estado.options.length !== 1) {
        estado.innerHTML = `<option value="aviso">Horas extras &gt; 9.6</option>`;
        estado.value = "aviso";
      }
      estado.disabled = true;
    } else if (estado && paseOnly) {
      if (estado.value !== "posible-salida" || estado.options.length !== 1) {
        estado.innerHTML = `<option value="posible-salida">Posible pase &lt; 9.6</option>`;
        estado.value = "posible-salida";
      }
      estado.disabled = true;
    } else if (estado) {
      const prev = estado.value;
      const wantHtml = `
      <option value="">Estado horas</option>
      <option value="ok">OK = 9.6</option>
      <option value="posible-salida">Posible pase &lt; 9.6</option>
      <option value="aviso">Horas extras &gt; 9.6</option>
      <option value="rojo">Errores (DNI · dup · cruce · &gt;12)</option>
    `;
      if (estado.disabled || estado.options.length !== 5) {
        estado.disabled = false;
        estado.innerHTML = wantHtml;
      }
      if (["", "ok", "posible-salida", "aviso", "rojo"].includes(prev)) estado.value = prev;
      else estado.value = "";
      estado.disabled = false;
    }
    syncTareoFilterHasValue();
  } finally {
    fillingTareoFilters -= 1;
  }
}

function syncTareoFilterHasValue() {
  ["fltSupervisor", "fltFundo", "fltVariedad", "fltEstado"].forEach((id) => {
    const el = document.getElementById(id);
    el?.closest(".field")?.classList.toggle("has-value", Boolean(el?.value));
  });
}

export function readFilters() {
  return {
    supervisor: document.getElementById("fltSupervisor")?.value || "",
    fundo: document.getElementById("fltFundo")?.value || "",
    fecha: document.getElementById("fltFecha")?.value || "",
    variedad: document.getElementById("fltVariedad")?.value || "",
    macro: "",
    actividad: "",
    actividades: [...actividadFilterState.selected],
    dia: "",
    estado: document.getElementById("fltEstado")?.value || "",
    tipo: document.getElementById("fltTipoLote")?.value || "",
    search: (document.getElementById("fltSearch")?.value || "").trim().toLowerCase()
  };
}

export function countTotalErrors(rows) {
  // Total persona-día en error (cruce, CECO, horario, >12, DNI vacío, duplicado…)
  return collapseToDayRows(rows || []).filter(
    (r) =>
      r.status === "rojo" ||
      Boolean(r.tipCruce) ||
      Boolean(r.tipDocumento) ||
      Boolean(r.documentoVacio) ||
      (r.flags || []).includes("rojo") ||
      (r.flags || []).includes("cruce") ||
      (r.flags || []).includes("sin-documento") ||
      (r.flags || []).includes("duplicado")
  ).length;
}

/** Día con extra: suma > 9.6 (10.1 / 10.6 / 11.1 / 11.6 / 12 u otro extra ≤ 12). */
export function isAdvertenciaDay(row) {
  if (!row) return false;
  if (row.status === "aviso") return true;
  if ((row.flags || []).includes("aviso")) return true;
  const hourKey = "Suma de Horas Pago";
  const flag = row.dayFlags?.[hourKey];
  if (flag === "aviso" || flag === "aviso-hora") return true;
  const sum = rowSumaHoras(row);
  if (Number.isFinite(sum) && sum > 9.6 + 0.02 && sum <= 12.02) return true;
  return false;
}

export function countTotalWarnings(rows) {
  return collapseToDayRows(rows || []).filter(isAdvertenciaDay).length;
}

/** Día con corte / posible pase: status, flag o suma < 9.6 h. */
export function isPosibleSalidaDay(row) {
  if (!row) return false;
  if (row.status === "posible-salida") return true;
  if ((row.flags || []).includes("posible-salida")) return true;
  const hourKey = "Suma de Horas Pago";
  if (row.dayFlags?.[hourKey] === "posible-salida") return true;
  const sum = Number(
    row.sumaHorasPago ?? row.totalDia ?? row.horas ?? row.hoursByDay?.[hourKey]
  );
  if (Number.isFinite(sum) && sum > 0 && sum < 9.6 - 0.02) return true;
  return false;
}

export function countTotalPosibleSalidas(rows) {
  return collapseToDayRows(rows || []).filter(isPosibleSalidaDay).length;
}

export function countTotalDuplicados(rows) {
  // Personas con al menos un turno duplicado (no contar 2 filas del mismo DNI como 2).
  return new Set(
    (rows || [])
      .filter((r) => (r.flags || []).includes("duplicado"))
      .map((r) => String(r.documento || "").trim())
      .filter(Boolean)
  ).size;
}

/** Error fatal: DNI/código con nombre de trabajador vacío o “NO VERIFICADO”. */
export function isFatalSinNombre(row) {
  if (!row) return false;
  if ((row.flags || []).includes("sin-trabajador")) return true;
  if (row.dayFlags?.trabajador === "rojo") return true;
  if (row.tipTrabajador) return true;
  return false;
}

export function countTotalFatales(rows) {
  return new Set(
    (rows || [])
      .filter(isFatalSinNombre)
      .map((r) => String(r.documento || r.codigoTrabajador || "").trim() || `row:${r.excelRow || r.rowIndex || ""}`)
      .filter(Boolean)
  ).size;
}

/** Vista sin agrupar: una fila por registro Excel (para revisar duplicados). */
export function expandDuplicateRows(rows) {
  return (rows || [])
    .filter((r) => (r.flags || []).includes("duplicado"))
    .slice()
    .sort((a, b) => {
      const da = String(a.documento || "").localeCompare(String(b.documento || ""), "es");
      if (da) return da;
      const fa = String(a.fecha || "").localeCompare(String(b.fecha || ""), "es");
      if (fa) return fa;
      const ia = (a.horaInicioMin ?? 0) - (b.horaInicioMin ?? 0);
      if (ia) return ia;
      return (a.excelRow || a.rowIndex || 0) - (b.excelRow || b.rowIndex || 0);
    })
    .map((row) => {
      const horas = Number(row.horasTurno);
      const hoursOk = Number.isFinite(horas) ? horas : null;
      return {
        ...row,
        horasInicioDetalle: row.horaInicioTexto ? [row.horaInicioTexto] : [],
        horasFinDetalle: row.horaFinTexto ? [row.horaFinTexto] : [],
        turnosDetalle: hoursOk != null ? formatHour(hoursOk) : "",
        sumaHorasPago: hoursOk,
        totalDia: hoursOk,
        horas: hoursOk,
        tipDuplicado:
          row.tipDuplicado ||
          `Registro duplicado${row.excelRow ? ` (fila Excel ${row.excelRow})` : ""}: mismo DNI + fecha + hora de inicio.`
      };
    });
}

export function clearAllFilterControls() {
  ["fltSupervisor", "fltFundo", "fltFecha", "fltVariedad", "fltTipoLote"].forEach((id) => {
    const el = document.getElementById(id);
    if (el) el.value = "";
  });
  const estado = document.getElementById("fltEstado");
  if (estado && !estado.disabled) estado.value = "";
  const search = document.getElementById("fltSearch");
  if (search) search.value = "";
  resetActividadFilterToDefaults();
}

export function filterRows(rows, filters) {
  const hasActFilter = Array.isArray(filters.actividades);
  const actSelected = hasActFilter
    ? filters.actividades.map((a) => String(a || "").trim()).filter(Boolean)
    : null;
  const actSet = actSelected
    ? new Set(
        actSelected.map((a) =>
          a === ACT_SIN_ACTIVIDAD ? ACT_SIN_ACTIVIDAD : actividadHorarioKey(a)
        )
      )
    : null;
  const allowBlank = Boolean(actSet?.has(ACT_SIN_ACTIVIDAD));

  return rows.filter((row) => {
    if (filters.supervisor && row.supervisor !== filters.supervisor) return false;
    if (filters.fundo && row.fundo !== filters.fundo) return false;
    if (filters.fecha && String(row.fecha || "").trim() !== filters.fecha) return false;
    if (filters.variedad && !matchVariedadFilter(row, filters.variedad)) return false;
    if (filters.macro && row.macroPartida !== filters.macro) return false;
    if (actSet) {
      if (!actSet.size) return false;
      const raw = String(row.actividad || "").trim();
      if (!raw) {
        if (!allowBlank) return false;
      } else {
        const act = actividadHorarioKey(raw);
        if (!act || !actSet.has(act)) return false;
      }
    }
    if (filters.actividad && String(row.actividad || "").trim() !== filters.actividad) return false;
    if (filters.estado) {
      if (filters.estado === "posible-salida") {
        if (!isPosibleSalidaDay(row)) return false;
      } else if (filters.estado === "aviso") {
        if (!isAdvertenciaDay(row)) return false;
      } else if (filters.estado === "rojo") {
        const isErr =
          row.status === "rojo" ||
          Boolean(row.documentoVacio) ||
          Boolean(row.tipDocumento) ||
          (row.flags || []).includes("rojo") ||
          (row.flags || []).includes("sin-documento") ||
          (row.flags || []).includes("duplicado") ||
          (row.flags || []).includes("cruce");
        if (!isErr) return false;
      } else if (row.status !== filters.estado) {
        return false;
      }
    }
    if (filters.soloDuplicados && !(row.flags || []).includes("duplicado")) return false;
    if (filters.soloFatales && !isFatalSinNombre(row)) return false;
    if (filters.tipo) {
      const bucket = (row.tipoBucket || row.sessionTipo || "").toLowerCase();
      if (bucket !== filters.tipo) return false;
    }
    if (filters.search) {
      const blob = `${row.documento} ${row.trabajador}`.toLowerCase();
      if (!blob.includes(filters.search)) return false;
    }
    return true;
  });
}

/** Estado de paginación de la tabla (vista). */
const pagerState = {
  page: 1,
  pageSize: 20,
  total: 0
};

export function getPagerState() {
  return { ...pagerState };
}

export function setPagerPageSize(size) {
  const n = Number(size);
  pagerState.pageSize = Number.isFinite(n) && n > 0 ? n : 20;
  pagerState.page = 1;
}

export function setPagerPage(page) {
  const totalPages = Math.max(1, Math.ceil(pagerState.total / pagerState.pageSize) || 1);
  const p = Number(page);
  pagerState.page = Math.min(Math.max(1, Number.isFinite(p) ? p : 1), totalPages);
}

export function resetPager() {
  pagerState.page = 1;
}

function renderPagerControls() {
  const rangeEl = document.getElementById("pagerRange");
  const first = document.getElementById("pagerFirst");
  const prev = document.getElementById("pagerPrev");
  const next = document.getElementById("pagerNext");
  const last = document.getElementById("pagerLast");
  const sizeSel = document.getElementById("pagerPageSize");

  const total = pagerState.total;
  const size = pagerState.pageSize;
  const totalPages = Math.max(1, Math.ceil(total / size) || 1);
  if (pagerState.page > totalPages) pagerState.page = totalPages;

  const page = pagerState.page;
  const from = total === 0 ? 0 : (page - 1) * size + 1;
  const to = Math.min(page * size, total);

  if (rangeEl) rangeEl.textContent = `${from} – ${to} of ${total}`;
  if (sizeSel && String(sizeSel.value) !== String(size)) sizeSel.value = String(size);

  const atStart = page <= 1 || total === 0;
  const atEnd = page >= totalPages || total === 0;
  [first, prev].forEach((btn) => {
    if (!btn) return;
    btn.disabled = atStart;
  });
  [next, last].forEach((btn) => {
    if (!btn) return;
    btn.disabled = atEnd;
  });
}

export function bindTablePager(onChange) {
  const notify = () => {
    if (typeof onChange === "function") onChange();
  };

  document.getElementById("pagerPageSize")?.addEventListener("change", (e) => {
    setPagerPageSize(e.target.value);
    notify();
  });
  document.getElementById("pagerFirst")?.addEventListener("click", () => {
    setPagerPage(1);
    notify();
  });
  document.getElementById("pagerPrev")?.addEventListener("click", () => {
    setPagerPage(pagerState.page - 1);
    notify();
  });
  document.getElementById("pagerNext")?.addEventListener("click", () => {
    setPagerPage(pagerState.page + 1);
    notify();
  });
  document.getElementById("pagerLast")?.addEventListener("click", () => {
    const totalPages = Math.max(1, Math.ceil(pagerState.total / pagerState.pageSize) || 1);
    setPagerPage(totalPages);
    notify();
  });
}

export function renderTable(state, filteredRows, options = {}) {
  const head = document.getElementById("tblValidacionHead");
  const body = document.getElementById("tblValidacionBody");
  if (!head || !body) return;

  const hourKey = state?.parsed?.dayLabels?.[0] || "Suma de Horas Pago";
  const expandDups = Boolean(options.expandDuplicates);
  const dayRows = expandDups
    ? expandDuplicateRows(filteredRows)
    : collapseToDayRows(filteredRows);

  pagerState.total = dayRows.length;
  const totalPages = Math.max(1, Math.ceil(pagerState.total / pagerState.pageSize) || 1);
  if (pagerState.page > totalPages) pagerState.page = totalPages;

  const start = (pagerState.page - 1) * pagerState.pageSize;
  const pageRows = dayRows.slice(start, start + pagerState.pageSize);

  head.innerHTML = `
    <tr>
      <th>Documento</th>
      <th>Trabajador</th>
      <th>Supervisor</th>
      <th>Fundo</th>
      <th>Macro Partida</th>
      <th>Actividad</th>
      <th>CECO</th>
      <th>Fecha</th>
      <th>H. Inicio</th>
      <th>H. Fin</th>
      <th>H. Pago</th>
      <th>Suma h.</th>
    </tr>
  `;

  body.innerHTML = pageRows
    .map((row, i) => {
      const band = (start + i) % 2 === 1 ? "is-band" : "";
      const isDup = (row.flags || []).includes("duplicado");
      const rowClass =
        row.status === "rojo"
          ? `is-row-danger ${band}`
          : row.status === "aviso"
            ? `is-row-warn ${band}`
            : row.status === "posible-salida"
              ? `is-row-pase ${band}`
              : isDup
                ? `is-row-dup ${band}`
                : band;

      const total = row.sumaHorasPago ?? row.hoursByDay?.[hourKey] ?? row.totalDia ?? row.horas;
      const flag = row.dayFlags?.[hourKey];
      const cellClass =
        flag === "rojo"
          ? "is-cell-danger"
          : flag === "aviso" || flag === "aviso-hora"
            ? "is-cell-warn"
            : flag === "posible-salida"
              ? "is-cell-pase"
              : "";

      const detalle = row.turnosDetalle
        ? escapeHtml(row.turnosDetalle)
        : escapeHtml(formatHour(row.horasTurno));

      const tipSuma =
        row.tipHoras ||
        (flag === "rojo"
          ? "Error: suma ≠ exacto (solo 9.6 / 10.1 / 10.6 / 11.6 / 12) o supera 12 h."
          : flag === "aviso" || flag === "aviso-hora"
            ? "Aviso: solo valores exactos 10.1 / 10.6 / 12."
            : flag === "posible-salida"
              ? "Posible pase de salida: suma menor a 9.6 h. Verificar si hay pase registrado."
              : "");

      const tipDup =
        row.tipDuplicado ||
        (isDup
          ? "Turno duplicado: mismo DNI + fecha + hora de inicio registrado más de una vez."
          : "");
      const docEmpty =
        Boolean(row.documentoVacio) ||
        row.dayFlags?.documento === "rojo" ||
        (Boolean(String(row.codigoTrabajador || "").trim()) &&
          !String(row.documentoCell || "").trim() &&
          row.dayFlags?.documento === "rojo");
      const tipDocumento =
        row.tipDocumento ||
        (docEmpty
          ? `Error: Documento vacío.${
              row.codigoTrabajador ? ` Código Trabajador ${row.codigoTrabajador}.` : ""
            }`
          : "");
      const docDanger = docEmpty || row.dayFlags?.documento === "rojo";
      const docClass = [
        isDup ? "is-cell-dup" : "",
        docDanger ? "is-cell-danger" : "",
        isDup || docDanger ? "has-tip has-tip--cell" : ""
      ]
        .filter(Boolean)
        .join(" ");
      const docTip = tipDocumento || tipDup;
      const docText = docDanger
        ? `(vacío)${row.codigoTrabajador ? ` · ${escapeHtml(row.codigoTrabajador)}` : ""}`
        : escapeHtml(row.documento);

      const cecoEmpty = !String(row.ceco || "").trim() || row.dayFlags?.ceco === "rojo";
      const tipCeco =
        row.tipCeco ||
        (cecoEmpty ? "Error: CECO vacío. Debe indicar el centro de costo." : "");
      const cecoClass = cecoEmpty
        ? "is-cell-danger has-tip has-tip--cell"
        : "";
      const cecoText = cecoEmpty ? "(vacío)" : escapeHtml(row.ceco);

      const hasDocumento = Boolean(
        String(row.documento || "").trim() || String(row.codigoTrabajador || "").trim()
      );
      const trabEmpty =
        hasDocumento &&
        (isNombreTrabajadorVacio(row.trabajador) || row.dayFlags?.trabajador === "rojo");
      const tipTrabajador =
        row.tipTrabajador ||
        (trabEmpty
          ? `Error: DNI/Código ${row.documento || row.codigoTrabajador || ""} sin nombre. Completa la columna Trabajador.`
          : "");
      const trabClass = trabEmpty ? "is-cell-danger has-tip has-tip--cell" : "";
      const trabText = trabEmpty ? "(sin nombre)" : escapeHtml(row.trabajador);

      const actInvalid = row.dayFlags?.actividad === "rojo" || (row.flags || []).includes("actividad-invalida");
      const tipActividad =
        row.tipActividad ||
        (actInvalid
          ? "Error: actividad no permitida en COSTO DE COSECHA (solo las 9 autorizadas)."
          : "");
      const actClass = actInvalid ? "is-cell-danger has-tip has-tip--cell" : "";
      const actText = escapeHtml(row.actividad || "") || (actInvalid ? "(vacía)" : "");

      const sumaClass = `cell-suma${cellClass ? ` ${cellClass} has-tip has-tip--cell` : ""}`;

      return `
        <tr class="${rowClass}" data-row-index="${row.rowIndex}">
          <td class="${docClass}"${docTip ? tipAttr(docTip) : ""}>${docText}</td>
          <td class="${trabClass}"${trabEmpty ? tipAttr(tipTrabajador) : ""}>${trabText}</td>
          <td class="${
            row.dayFlags?.equipo === "rojo" || (row.flags || []).includes("equipo-incompleto")
              ? "is-cell-danger has-tip has-tip--cell"
              : ""
          }"${
            row.tipEquipo || (row.flags || []).includes("equipo-incompleto")
              ? tipAttr(
                  row.tipEquipo ||
                    "Equipo incompleto: con SUPERVISOR DE COSECHA debe haber COSECHA y SCANER."
                )
              : ""
          }>${escapeHtml(row.supervisor)}</td>
          <td>${escapeHtml(row.fundo)}</td>
          <td>${escapeHtml(row.macroPartida)}</td>
          <td class="${actClass}"${actInvalid ? tipAttr(tipActividad) : ""}>${actText}</td>
          <td class="${cecoClass}"${cecoEmpty ? tipAttr(tipCeco) : ""}>${cecoText}</td>
          <td class="cell-fecha">${escapeHtml(row.fecha || "")}</td>
          ${stackTimesHtml(row.horasInicioDetalle, row.dayFlags?.horaInicio, row.tipHoraInicio)}
          ${stackTimesHtml(row.horasFinDetalle, row.dayFlags?.horaFin, row.tipHoraFin)}
          <td class="cell-turnos">${detalle}</td>
          <td class="${sumaClass}"${cellClass ? tipAttr(tipSuma) : ""}>${escapeHtml(formatHour(total))}</td>
        </tr>
      `;
    })
    .join("");

  renderPagerControls();
}
