/** Distribución: pivot del tareo (personas únicas). Vista equipo / otras actividades. */

import {
  actividadHorarioKey,
  getHorariosCosecha,
  isActividadHorarioNuevo,
  horarioResumenHint
} from "./horarios-cosecha.js?v=20261218todos0630";
import {
  classifyDayHours,
  matchExactHourStep,
  HOUR_BASE,
  limpiarAreaGrupo
} from "./excel-parser.js?v=20261208area1";
import { normNombreKpi } from "./validacion-kpi.js?v=20261206sup1";

const EQUIPO_KEYS = ["COSECHA", "SCANER", "SUPERVISOR DE COSECHA"];
const EQUIPO_SET = new Set(EQUIPO_KEYS.map((k) => actividadHorarioKey(k)));
const EQUIPO_VALUE = "__equipo__";
const OTRAS_VALUE = "__otras__";
const MSG_DIRECTO = "RECOMENDABLE HACER CORTE DE ALMUERZO";

const EXTRA_STEPS = new Set([10.1, 10.6, 11.1, 11.6, 12]);

const ui = {
  area: null,
  actividad: null,
  fundo: null,
  supervisor: null,
  body: null,
  head: null,
  empty: null,
  meta: null,
  exportBtn: null,
  kpiSup: null,
  kpiPers: null,
  kpiFilas: null,
  kpiHorario: null,
  avisoBody: null,
  avisoCount: null,
  avisoOk: null,
  avisoSection: null
};

const local = {
  area: "",
  actividadMode: "COSECHA",
  fundo: null,
  supervisor: "",
  fundoTouched: false,
  lastOffenders: [],
  lastOkHorario: [],
  lastHorarioOffenders: []
};

function rowArea(row) {
  if (!row) return "SIN AREA";
  if (row.area) return String(row.area).trim() || "SIN AREA";
  return limpiarAreaGrupo(row.codigoGrupo || "");
}

function $(id) {
  return document.getElementById(id);
}

function escapeHtml(value) {
  return String(value ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function getTareoApi() {
  return window.QBerriesTareo || null;
}

function getTareoRows() {
  return getTareoApi()?.getRows?.() || [];
}

function isOtrasMode() {
  return local.actividadMode === OTRAS_VALUE;
}

/** Otras o una actividad puntual fuera de equipo → pivot 9.6 h + PNG por estado. */
function usesOtrasPivot() {
  // Con Área: todas las actividades del área (no hace falta Actividad)
  if (local.area) return true;
  if (isOtrasMode()) return true;
  const mode = local.actividadMode || "";
  if (!mode || mode === EQUIPO_VALUE) return false;
  const key = actividadHorarioKey(mode);
  return Boolean(key) && !EQUIPO_SET.has(key);
}

function filterActividadLabel() {
  // Solo Actividad (nunca mezclar con Área)
  const mode = local.actividadMode || "—";
  if (mode === EQUIPO_VALUE) return "Equipo";
  if (mode === OTRAS_VALUE) return "Otras (sin COSECHA · SCANER · SUP.)";
  return mode;
}

/** Línea de filtros para UI / PNG: Área y Actividad van separadas (no mezclar). */
function filterLineLabel({ forShot = false } = {}) {
  const parts = [];
  if (local.area) {
    // Con Área: no mostrar Actividad (el área ya agrupa todo)
    parts.push(`Área: ${local.area}`);
  } else if (!forShot || local.actividadMode) {
    parts.push(`Actividad: ${filterActividadLabel()}`);
  }
  parts.push(`Fundo: ${local.fundo || "Todos"}`);
  parts.push(`Supervisor: ${local.supervisor || "Todos"}`);
  return parts.join(" · ");
}

/** Recalcula PNG solo con filas de Actividad + Fundo + Supervisor actuales. */
function rebuildShotListsFromCurrentFilters() {
  const rows = getTareoRows();
  if (usesOtrasPivot()) {
    const pivot = buildPivotOtras(rows);
    const estado = buildEstadoPeopleFromPivot(pivot);
    local.lastOkHorario = estado.ok;
    local.lastOffenders = estado.bad;
  } else {
    local.lastOffenders = buildHorarioOffenders(rows);
    local.lastOkHorario = buildHorarioOkPeople(rows);
  }
  local.lastHorarioOffenders = buildPosiblesErrores(rows);
  syncShotButtons();
}

function syncFromTareoFilters({ force = false } = {}) {
  const filters = getTareoApi()?.getFilters?.() || {};
  if (filters.fundo && (force || !local.fundoTouched)) {
    local.fundo = String(filters.fundo);
  }
  if (filters.supervisor && (force || !local.supervisor)) {
    local.supervisor = String(filters.supervisor);
  }
}

function renderSourceBar(rows) {
  const bar = $("distSourceBar");
  const text = $("distSourceText");
  if (!bar || !text) return;
  const fileName = getTareoApi()?.getFileName?.() || "";
  if (!rows.length) {
    bar.hidden = false;
    bar.classList.add("is-empty");
    text.innerHTML = `Sin data · primero sube el Excel en <a href="#/tareo">Tareo</a>`;
    return;
  }
  bar.hidden = false;
  bar.classList.remove("is-empty");
  text.textContent = fileName
    ? `Tareo · ${fileName} · ${rows.length} filas`
    : `Tareo · ${rows.length} filas`;
}

function personKey(row) {
  const doc = String(row.documento || "").replace(/\D/g, "");
  if (doc) return `d:${doc}`;
  const name = normNombreKpi(row.trabajador);
  return name ? `n:${name}` : "";
}

function actLabel(row) {
  const raw = String(row.actividad || "").trim();
  const key = actividadHorarioKey(raw);
  if (key === "SCANER") return "SCANER";
  if (key === "COSECHA") return "COSECHA";
  if (key === "SUPERVISOR DE COSECHA") return "SUPERVISOR DE COSECHA";
  return raw || "(sin actividad)";
}

function actSortRank(label) {
  const k = actividadHorarioKey(label);
  if (k === "COSECHA") return 0;
  if (k === "SCANER") return 1;
  if (k === "SUPERVISOR DE COSECHA") return 2;
  return 50 + String(k).charCodeAt(0);
}

function matchFundo(rowFundo, filter) {
  if (filter == null || filter === "") return true;
  const a = String(rowFundo || "").trim();
  const b = String(filter || "").trim();
  if (!b) return true;
  if (a === b) return true;
  const na = normNombreKpi(a);
  const nb = normNombreKpi(b);
  if (na === nb) return true;
  const aliases = new Set(["LICAPA", "LICAPA I"]);
  if (aliases.has(na) && aliases.has(nb)) return true;
  return false;
}

function selectedActividadKeys() {
  const mode = local.actividadMode || "COSECHA";
  if (mode === EQUIPO_VALUE) return new Set(EQUIPO_KEYS.map((k) => actividadHorarioKey(k)));
  if (mode === OTRAS_VALUE) return null;
  if (!mode) return null;
  return new Set([actividadHorarioKey(mode)]);
}

function fillSelect(el, values, { placeholder, selected, prefer, allowPrefer = false } = {}) {
  if (!el) return;
  const cur = selected;
  const opts = [...values];
  if (prefer) {
    opts.sort((a, b) => {
      const pa = prefer(a);
      const pb = prefer(b);
      if (pa !== pb) return pa - pb;
      return String(a).localeCompare(String(b), "es");
    });
  } else {
    opts.sort((a, b) => String(a).localeCompare(String(b), "es"));
  }
  el.innerHTML = [
    placeholder != null ? `<option value="">${escapeHtml(placeholder)}</option>` : "",
    ...opts.map((v) => `<option value="${escapeHtml(v)}">${escapeHtml(v)}</option>`)
  ].join("");
  const hasCur = cur != null && cur !== "" && [...el.options].some((o) => o.value === cur);
  if (hasCur) el.value = cur;
  else if (cur === "") el.value = "";
  else if (allowPrefer && prefer && opts.length) {
    const best = opts.slice().sort((a, b) => prefer(a) - prefer(b))[0];
    if (best) el.value = best;
  } else el.value = "";
}

function matchSupervisor(rowSup, filter) {
  if (filter == null || filter === "") return true;
  const a = String(rowSup || "").trim();
  const b = String(filter || "").trim();
  if (!b) return true;
  if (a === b) return true;
  return normNombreKpi(a) === normNombreKpi(b);
}

function syncFilterOptions(rows) {
  const acts = new Set();
  const actsOtras = new Set();
  const areas = new Set();
  const fundos = new Set();
  const supervisores = new Set();
  rows.forEach((r) => {
    const a = actLabel(r);
    const key = actividadHorarioKey(a);
    if (a) {
      if (r.esCostoCosecha) acts.add(a);
      if (!EQUIPO_SET.has(key)) actsOtras.add(a);
    }
    const area = rowArea(r);
    if (area) areas.add(area);
    if (r.fundo) fundos.add(String(r.fundo).trim());
    const sup = String(r.supervisor || "").trim();
    if (sup) supervisores.add(sup);
  });

  if (ui.area) {
    fillSelect(ui.area, [...areas].sort((a, b) => a.localeCompare(b, "es")), {
      placeholder: "Todas",
      selected: local.area || ""
    });
    local.area = ui.area.value || "";
  }

  if (ui.actividad) {
    const cur = local.actividadMode;
    const actList = [...acts].sort((a, b) => actSortRank(a) - actSortRank(b) || a.localeCompare(b, "es"));
    const otrasList = [...actsOtras].sort((a, b) => a.localeCompare(b, "es"));
    ui.actividad.innerHTML = [
      `<option value="${EQUIPO_VALUE}">Equipo (COSECHA · SCANER · SUP.)</option>`,
      `<option value="${OTRAS_VALUE}">Otras (todas menos COSECHA · SCANER · SUP.)</option>`,
      ...actList.map((v) => `<option value="${escapeHtml(v)}">${escapeHtml(v)}</option>`),
      ...otrasList
        .filter((v) => !acts.has(v))
        .map((v) => `<option value="${escapeHtml(v)}">${escapeHtml(v)}</option>`)
    ].join("");
    if (
      cur === EQUIPO_VALUE ||
      cur === OTRAS_VALUE ||
      [...ui.actividad.options].some((o) => o.value === cur)
    ) {
      ui.actividad.value = cur;
    } else {
      ui.actividad.value = actList.includes("COSECHA") ? "COSECHA" : EQUIPO_VALUE;
    }
    local.actividadMode = ui.actividad.value;
  }

  if (ui.fundo) {
    fillSelect(ui.fundo, [...fundos], {
      placeholder: "Todos",
      selected: local.fundo,
      allowPrefer: !local.fundoTouched && local.fundo == null,
      prefer: (v) => {
        const n = normNombreKpi(v);
        if (n === "LICAPA" || n === "LICAPA I") return 0;
        if (n.startsWith("LICAPA")) return 1;
        return 10;
      }
    });
    local.fundo = ui.fundo.value;
  }

  if (ui.supervisor) {
    fillSelect(ui.supervisor, [...supervisores], {
      placeholder: "Todos",
      selected: local.supervisor || ""
    });
    local.supervisor = ui.supervisor.value || "";
  }
}

function passesDistFilters(row) {
  if (!row) return false;
  if (local.area && rowArea(row) !== local.area) return false;
  if (!matchFundo(row.fundo, local.fundo)) return false;
  if (!matchSupervisor(row.supervisor, local.supervisor)) return false;

  // Con Área elegida: todos los errores/registros de esa área (Actividad no aplica)
  if (local.area) return true;

  const actKey = actividadHorarioKey(actLabel(row));
  if (!actKey) return false;

  // Otras = TODAS las personas (cualquier macro), excepto COSECHA · SCANER · SUPERVISOR DE COSECHA
  if (isOtrasMode()) return !EQUIPO_SET.has(actKey);

  const actKeys = selectedActividadKeys();
  if (actKeys && !actKeys.has(actKey)) return false;

  // Actividad puntual fuera del equipo cosecha: no exigir macro COSTO DE COSECHA
  if (!EQUIPO_SET.has(actKey) && local.actividadMode !== EQUIPO_VALUE) {
    return true;
  }

  // Equipo / COSECHA / SCANER / SUP.: solo COSTO DE COSECHA
  return Boolean(row.esCostoCosecha);
}

/** Turno noche: inicio ≥ 17:00 o bloque que cruza medianoche (18:00→…→04:36). */
function esTurnoNocheRows(rows) {
  const list = (rows || []).filter((r) => r && r.horaInicioMin != null);
  if (!list.length) return false;
  if (list.some((r) => r.turnoNoche)) return true;
  const firstIni = Math.min(...list.map((r) => Number(r.horaInicioMin)));
  if (Number.isFinite(firstIni) && firstIni >= 17 * 60) return true;
  return list.some(
    (r) =>
      r.horaFinMin != null &&
      Number.isFinite(Number(r.horaFinMin)) &&
      Number(r.horaFinMin) < Number(r.horaInicioMin)
  );
}

function rowFailsHorario(row) {
  if (!row) return false;
  // Turno noche es jornada normal: no marcar por 07:30
  if (row.turnoNoche || esTurnoNocheRows([row])) return false;
  if ((row.flags || []).includes("horario")) return true;
  if (row.dayFlags?.horaInicio === "rojo" || row.dayFlags?.horaFin === "rojo") return true;
  if (row.dayFlags?.horaInicio === "aviso" || row.dayFlags?.horaFin === "aviso") return true;
  return false;
}

function horarioMotivo(row) {
  return (
    row.tipHoraInicio ||
    row.tipHoraFin ||
    row.tipHoras ||
    `No respeta ${horarioResumenHint(row?.fundo, row?.actividad)}`
  );
}

function horarioPuso(row) {
  const h = Number(row.horasTurno);
  const horas =
    Number.isFinite(h) && h > 0 ? ` (${Math.round(h * 100) / 100} h)` : "";
  return `${row.horaInicioTexto || "—"}→${row.horaFinTexto || "—"}${horas}`;
}

/** Si no llega a 9.6: probablemente falta cerrar el otro turno / noche. */
function esTurnoIncompleto(hours, sampleRows) {
  if (hours == null || !Number.isFinite(hours)) return true;
  if (hours + 0.05 < HOUR_BASE) return true;
  const rows = sampleRows || [];
  if (rows.length === 1) {
    const ini = rows[0]?.horaInicioMin;
    // Solo tarde/noche sin jornada completa
    if (ini != null && ini >= 16 * 60) return true;
  }
  return false;
}

/**
 * Observación PNG corta.
 * Largo:  "Debe iniciar 07:30. Puso: 07:00 → 12:00 (5 h). · Suma 10.1 h (media hora extra · 10.1)."
 * Corto:  "Debe iniciar 07:30. - (media hora extra · 10.1)."
 */
function acortarObservacionPng(raw) {
  let s = String(raw ?? "").replace(/\s+/g, " ").trim();
  if (!s) return "—";
  if (/^OK\b/i.test(s)) return s;
  if (/turno\s*noche/i.test(s)) return "Turno noche";

  // No mostrar referencia técnica a columna Excel
  s = s.replace(/\s*\(columna\s*U\)\.?/gi, "");
  s = s.replace(/SE DETECT[ÓO] UN CRUCE DE HORAS:\s*/gi, "Cruce: ");
  s = s.replace(/SE DETECT[ÓO] DOBLE TAREO[^:]*:\s*/gi, "Doble tareo ≥9.6: ");
  s = s.replace(/SE DETECT[ÓO] EXCESO DE HORAS EL MISMO DÍA[^:]*:\s*/gi, "Exceso mismo día: ");

  // Quitar todo el bloque "Puso: …" (horario que ya está en otra columna)
  s = s.replace(/\s*Puso:\s*[^·]*/gi, "");

  // "Suma 10.1 h (media hora extra · 10.1)." → "(media hora extra · 10.1)"
  s = s.replace(/Suma\s+[\d.,]+\s*h\s*\(([^)]+)\)\.?/gi, "($1)");

  // Si queda tip de extra suelto sin paréntesis, envolver
  s = s.replace(
    /(?:^|[·\-])\s*((?:media hora extra|1\.5 h extra|1 h extra|extra 11\.6|tope 12)[^·]*)/gi,
    (_, tip) => ` - (${String(tip).trim().replace(/\.$/, "")})`
  );

  // Separador limpio entre regla y extra
  s = s
    .replace(/\s*·\s*/g, " - ")
    .replace(/\s*-\s*-\s*/g, " - ")
    .replace(/\.\s*-/g, ". -")
    .replace(/\s{2,}/g, " ")
    .replace(/\s+\./g, ".")
    .replace(/^[\s\-·]+|[\s\-·]+$/g, "")
    .trim();

  // Asegurar punto final corto
  if (s && !/[.)]$/.test(s)) s += ".";
  return s || "—";
}

/** Texto corto para Observación (imagen / tabla). */
function buildObservacionCorta(item, { ok = false } = {}) {
  if (esTurnoNocheRows(item.sampleRows || [])) return "Turno noche";
  if (ok) return "OK · a tiempo";
  const tips = [...(item.motivos || [])].join(" · ");
  const hours = personDayHours(item.sampleRows || []);
  const exact = matchExactHourStep(hours);

  // Turno corto / solo un bloque: no se sabe si cerró tareo
  if (esTurnoIncompleto(hours, item.sampleRows)) {
    return "Aún no cierra tareo";
  }

  const parts = [];
  if (/Debe iniciar|iniciar\s+\d{2}:\d{2}/i.test(tips)) {
    const m = tips.match(/Debe iniciar\s+(\d{2}:\d{2})/i);
    parts.push(m ? `Inicio ≠ ${m[1]}` : "Inicio incorrecto");
  } else if (/Fin inválido|termina|2\.º corte|1\.er corte|Horario mal/i.test(tips)) {
    parts.push("Fin / corte incorrecto");
  }

  if (exact != null && EXTRA_STEPS.has(exact)) {
    const extra = Math.round((exact - HOUR_BASE) * 10) / 10;
    parts.push(`(${extra} h extra)`);
  } else if (hours > HOUR_BASE + 0.05) {
    const extra = Math.round((hours - HOUR_BASE) * 10) / 10;
    parts.push(`(${extra} h extra)`);
  } else if (/media hora extra|1\.5 h extra|1 h extra|extra 11\.6|tope 12/i.test(tips)) {
    if (/media hora|10\.1/i.test(tips)) parts.push("(0.5 h extra)");
    else if (/1\.5 h extra|11\.1/i.test(tips)) parts.push("(1.5 h extra)");
    else if (/1 h extra|10\.6/i.test(tips)) parts.push("(1 h extra)");
    else if (/11\.6/i.test(tips)) parts.push("(2 h extra)");
    else if (/tope 12|12 h/i.test(tips)) parts.push("(12 h)");
  }

  if (!parts.length) parts.push("Horario incorrecto");
  return [...new Set(parts)].join(" · ");
}

function isDirectoTurn(row) {
  const hz = getHorariosCosecha({
    fundo: row?.fundo,
    actividad: row?.actividad,
    macroPartida: row?.macroPartida
  });
  if (row.horaInicioMin == null || row.horaFinMin == null) return false;
  return row.horaInicioMin === hz.firstStartMin && row.horaFinMin === hz.directEndMin;
}

function personDayHours(personRows) {
  let bestTotal = null;
  personRows.forEach((r) => {
    const t = r.totalDia != null ? Number(r.totalDia) : r.sumaHorasPago != null ? Number(r.sumaHorasPago) : null;
    if (t != null && Number.isFinite(t)) {
      bestTotal = bestTotal == null ? t : Math.max(bestTotal, t);
    }
  });
  if (bestTotal != null) return bestTotal;

  const seen = new Set();
  let sum = 0;
  personRows.forEach((r) => {
    const k = String(r.horaInicioKey || r.horaInicioTexto || r.excelRow || "");
    if (seen.has(k)) return;
    seen.add(k);
    const h = Number(r.horasTurno);
    if (Number.isFinite(h)) sum += h;
  });
  return sum;
}

function formatHoursShort(hours) {
  if (hours == null || !Number.isFinite(hours) || hours <= 0) return "—";
  return `${Math.round(hours * 100) / 100} h`;
}

function personDayClocks(personRows) {
  const pairs = [];
  const seen = new Set();
  personRows
    .slice()
    .sort((a, b) => (a.horaInicioMin ?? 9999) - (b.horaInicioMin ?? 9999))
    .forEach((r) => {
      const k = String(r.horaInicioKey || r.horaInicioTexto || "");
      if (seen.has(k)) return;
      seen.add(k);
      pairs.push(`${r.horaInicioTexto || "—"}→${r.horaFinTexto || "—"}`);
    });
  return pairs.join(" · ") || "—";
}

function buildHorarioPersonMap(rows, { onlyFail = false, onlyOk = false } = {}) {
  const map = new Map();
  rows.forEach((row) => {
    if (!passesDistFilters(row)) return;
    // Solo actividades con horario (COSECHA, ESTIBA KIA, SCANER, etc.)
    if (!isActividadHorarioNuevo(row.actividad) && !isActividadHorarioNuevo(actLabel(row))) return;
    const noche = row.turnoNoche || esTurnoNocheRows([row]);
    const fails = noche ? false : rowFailsHorario(row);
    if (onlyFail && !fails) return;
    if (onlyOk && fails) return;
    if (onlyOk && noche) {
      // Cumplieron: turno noche cuenta como normal
    }
    const pk = personKey(row);
    if (!pk) return;
    if (!map.has(pk)) {
      map.set(pk, {
        documento: String(row.documento || "").trim(),
        trabajador: String(row.trabajador || "").trim() || "(sin nombre)",
        supervisor: String(row.supervisor || "").trim() || "(sin supervisor)",
        actividad: actLabel(row),
        area: rowArea(row),
        fundo: String(row.fundo || "").trim() || "—",
        puso: [],
        motivos: new Set(),
        sampleRows: []
      });
    }
    const item = map.get(pk);
    item.puso.push(horarioPuso(row));
    item.sampleRows.push(row);
    if (fails) item.motivos.add(horarioMotivo(row));
  });
  return [...map.values()]
    .map((p) => {
      const observacion = buildObservacionCorta(p, { ok: onlyOk });
      return {
        documento: p.documento,
        trabajador: p.trabajador,
        supervisor: p.supervisor,
        actividad: p.actividad,
        area: p.area,
        fundo: p.fundo,
        puso: [...new Set(p.puso)].join(" · "),
        observacion,
        motivo: observacion
      };
    })
    .sort(sortPeopleByActividad);
}

function buildHorarioOffenders(rows) {
  return buildHorarioPersonMap(rows, { onlyFail: true });
}

function buildHorarioOkPeople(rows) {
  return buildHorarioPersonMap(rows, { onlyOk: true });
}

function rowEsPosibleError(row) {
  if (!row) return false;
  // Turno noche no es error de horario diurno
  if (row.turnoNoche || esTurnoNocheRows([row])) {
    if (row.tipCruce || (row.flags || []).includes("cruce")) return true;
    if (row.tipCeco || row.tipDocumento || row.tipTrabajador) return true;
    return false;
  }
  if (row.status === "rojo") return true;
  const flags = row.flags || [];
  if (flags.includes("rojo") || flags.includes("cruce") || flags.includes("horario")) return true;
  if (row.tipCruce) return true;
  if (rowFailsHorario(row)) return true;
  if (row.dayFlags?.horaInicio === "rojo" || row.dayFlags?.horaFin === "rojo") return true;
  return false;
}

function motivoPosibleError(row) {
  if (row.tipCruce) return row.tipCruce;
  if (row.tipHoraInicio) return row.tipHoraInicio;
  if (row.tipHoraFin) return row.tipHoraFin;
  if (row.tipHoras) return row.tipHoras;
  if (row.tipDuplicado) return row.tipDuplicado;
  if (row.tipDocumento) return row.tipDocumento;
  if (row.tipTrabajador) return row.tipTrabajador;
  if (row.tipCeco) return row.tipCeco;
  if (rowFailsHorario(row)) return horarioMotivo(row);
  return "Posible error de tareo / horario";
}

/** Posibles errores filtrados por Área · Actividad · Fundo · Supervisor. */
function buildPosiblesErrores(rows) {
  const map = new Map();
  rows.forEach((row) => {
    if (!passesDistFilters(row)) return;
    if (!rowEsPosibleError(row)) return;
    const pk = personKey(row);
    if (!pk) return;
    if (!map.has(pk)) {
      map.set(pk, {
        documento: String(row.documento || "").trim(),
        trabajador: String(row.trabajador || "").trim() || "(sin nombre)",
        supervisor: String(row.supervisor || "").trim() || "(sin supervisor)",
        actividad: actLabel(row),
        area: rowArea(row),
        fundo: String(row.fundo || "").trim() || "—",
        puso: [],
        motivos: new Set(),
        sampleRows: []
      });
    }
    const item = map.get(pk);
    item.puso.push(horarioPuso(row));
    item.sampleRows.push(row);
    item.motivos.add(motivoPosibleError(row));
    if (row.actividad) item.actividad = actLabel(row);
    item.area = rowArea(row);
  });
  return [...map.values()]
    .map((p) => {
      const observacion = [...p.motivos].filter(Boolean).join(" · ") || "Posible error";
      return {
        documento: p.documento,
        trabajador: p.trabajador,
        supervisor: p.supervisor,
        actividad: p.actividad,
        area: p.area,
        fundo: p.fundo,
        puso: [...new Set(p.puso)].join(" · "),
        observacion,
        motivo: observacion
      };
    })
    .sort(
      (a, b) =>
        String(a.area || "").localeCompare(String(b.area || ""), "es") ||
        sortPeopleByActividad(a, b)
    );
}

function syncAvisoHeader() {
  const sub = $("distAvisoSub");
  if (!sub) return;
  // Área y Actividad no se mezclan: con Área solo se muestra Área
  const line = filterLineLabel()
    .split(" · ")
    .map((part) => {
      const i = part.indexOf(": ");
      if (i < 0) return escapeHtml(part);
      const k = part.slice(0, i);
      const v = part.slice(i + 2);
      return `${escapeHtml(k)}: <strong>${escapeHtml(v)}</strong>`;
    })
    .join(" · ");
  sub.innerHTML = `Cruce de horas, horario o tareo incompleto. Filtros · ${line}.`;
}

/** En imagen: misma actividad junta (DESHIERBO…), luego la siguiente — sin entreverar. */
function sortPeopleByActividad(a, b) {
  return (
    String(a.actividad || "").localeCompare(String(b.actividad || ""), "es") ||
    String(a.fundo || "").localeCompare(String(b.fundo || ""), "es") ||
    String(a.supervisor || "").localeCompare(String(b.supervisor || ""), "es") ||
    String(a.trabajador || "").localeCompare(String(b.trabajador || ""), "es")
  );
}

/** Personas desde la tablita 9.6 h (vista Otras) para PNG Cumplieron / No a tiempo. */
function buildEstadoPeopleFromPivot(pivotRows) {
  const ok = [];
  const bad = [];
  (pivotRows || []).forEach((r) => {
    (r.horasDetalle || []).forEach((h) => {
      let observacion = "OK · 9.6 h";
      if (h.estado === "EXTRA") {
        observacion =
          h.extraTxt && h.extraTxt !== "—" ? h.extraTxt : "EXTRA";
      } else if (h.estado === "No cumplió") {
        observacion =
          h.incompleto || esTurnoIncompleto(h.hours, null)
            ? "Aún no cierra tareo"
            : `No cumplió · ${h.hoursTxt}`;
      }
      const row = {
        trabajador: h.nombre,
        documento: "—",
        supervisor: r.supervisor,
        actividad: r.actividad,
        fundo: r.fundo,
        puso: `${h.clocks} · ${h.hoursTxt}`,
        observacion,
        motivo: observacion,
        estado: h.estado
      };
      if (h.estado === "No cumplió") bad.push(row);
      else ok.push(row); // Cumplió + EXTRA (amarillo en tabla; en PNG van a Cumplieron)
    });
  });
  ok.sort(sortPeopleByActividad);
  bad.sort(sortPeopleByActividad);
  return { ok, bad };
}

function buildPivotEquipo(rows) {
  const groups = new Map();
  rows.forEach((row) => {
    if (!passesDistFilters(row)) return;
    const actividad = actLabel(row);
    const actKey = actividadHorarioKey(actividad);
    const supervisor = String(row.supervisor || "").trim() || "(sin supervisor)";
    const fundo = String(row.fundo || "").trim() || "(sin fundo)";
    const pk = personKey(row);
    if (!pk) return;
    const key = `${normNombreKpi(supervisor)}||${actKey}||${normNombreKpi(fundo)}`;
    if (!groups.has(key)) {
      groups.set(key, {
        supervisor,
        actividad,
        fundo,
        people: new Set(),
        badHorario: new Set()
      });
    }
    const g = groups.get(key);
    g.people.add(pk);
    if (rowFailsHorario(row)) g.badHorario.add(pk);
  });
  return [...groups.values()]
    .map((g) => ({
      mode: "equipo",
      supervisor: g.supervisor,
      actividad: g.actividad,
      fundo: g.fundo,
      count: g.people.size,
      checkTareo: g.badHorario.size
    }))
    .sort(
      (a, b) =>
        a.supervisor.localeCompare(b.supervisor, "es") ||
        actSortRank(a.actividad) - actSortRank(b.actividad) ||
        a.fundo.localeCompare(b.fundo, "es")
    );
}

/** Otras actividades: personas, 9.6, extras y nota de directo (recomendación). */
function buildPivotOtras(rows) {
  const groups = new Map();

  rows.forEach((row) => {
    if (!passesDistFilters(row)) return;
    const actividad = actLabel(row);
    const actKey = actividadHorarioKey(actividad);
    if (!actKey || EQUIPO_SET.has(actKey)) return;

    const supervisor = String(row.supervisor || "").trim() || "(sin supervisor)";
    const fundo = String(row.fundo || "").trim() || "(sin fundo)";
    const pk = personKey(row);
    if (!pk) return;
    const fecha = String(row.fecha || "");
    const gKey = `${normNombreKpi(supervisor)}||${actKey}||${normNombreKpi(fundo)}`;
    if (!groups.has(gKey)) {
      groups.set(gKey, {
        supervisor,
        actividad,
        fundo,
        byPersonDay: new Map()
      });
    }
    const g = groups.get(gKey);
    const pdKey = `${pk}|${fecha}`;
    if (!g.byPersonDay.has(pdKey)) {
      g.byPersonDay.set(pdKey, {
        pk,
        nombre: String(row.trabajador || "").trim() || "(sin nombre)",
        rows: []
      });
    }
    const pd = g.byPersonDay.get(pdKey);
    if (!pd.nombre || pd.nombre === "(sin nombre)") {
      const n = String(row.trabajador || "").trim();
      if (n) pd.nombre = n;
    }
    pd.rows.push(row);
  });

  return [...groups.values()]
    .map((g) => {
      const byPerson = new Map();
      g.byPersonDay.forEach((pd) => {
        const hours = personDayHours(pd.rows);
        const exact = matchExactHourStep(hours);
        const classified = classifyDayHours(hours);
        const st = byPerson.get(pd.pk) || {
          nombre: pd.nombre,
          ok96: false,
          extra: null,
          directo: false,
          hours: 0,
          clocks: "—"
        };
        if (pd.nombre) st.nombre = pd.nombre;
        // Conserva el día con más horas si hay varias fechas
        if (hours >= (st.hours || 0)) {
          st.hours = hours;
          st.clocks = personDayClocks(pd.rows);
        }
        // 9.6 = cumplió; ≥9.6 (incl. 10 h u otras extras) = EXTRA amarillo
        if (exact === HOUR_BASE || classified.flag === "ok") st.ok96 = true;
        if (exact != null && EXTRA_STEPS.has(exact)) {
          st.extra = exact;
          st.ok96 = true;
        }
        if (classified.flag === "aviso" || classified.flag === "aviso-hora") {
          st.ok96 = true;
          if (exact != null && EXTRA_STEPS.has(exact)) st.extra = exact;
        }
        // p.ej. 10 h noche: cumple con extra aunque no sea paso exacto 10.1
        if (hours >= HOUR_BASE - 0.02) {
          st.ok96 = true;
          if (hours > HOUR_BASE + 0.05) {
            st.extra = exact != null && EXTRA_STEPS.has(exact) ? exact : hours;
          }
        }
        if (pd.rows.some((r) => isDirectoTurn(r))) st.directo = true;
        byPerson.set(pd.pk, st);
      });

      const total = byPerson.size;
      let ok96 = 0;
      const extrasNombres = [];
      const directoNombres = [];
      const horasDetalle = [];
      byPerson.forEach((st) => {
        if (st.ok96) ok96 += 1;
        if (st.extra != null) {
          extrasNombres.push(
            st.extra ? `${st.nombre} (${st.extra} h)` : st.nombre
          );
        }
        if (st.directo) directoNombres.push(st.nombre);
        let estado = "No cumplió";
        if (st.extra != null) estado = "EXTRA";
        else if (st.ok96) estado = "Cumplió";
        const extraDelta =
          st.extra != null
            ? Math.round((Number(st.extra) - HOUR_BASE) * 10) / 10
            : null;
        const incompleto = !st.ok96 && esTurnoIncompleto(st.hours, null);
        horasDetalle.push({
          nombre: st.nombre,
          hours: st.hours,
          hoursTxt: formatHoursShort(st.hours),
          clocks: st.clocks,
          ok96: st.ok96,
          extra: st.extra,
          estado,
          incompleto,
          extraTxt:
            extraDelta != null && extraDelta > 0
              ? `(${extraDelta} h extra)`
              : "—"
        });
      });

      let cumplioLabel = "No cumplió";
      if (total > 0 && ok96 === total) cumplioLabel = "Cumplió";
      else if (ok96 > 0 && ok96 < total) cumplioLabel = "Parcial";

      const extrasTexto = extrasNombres.length
        ? extrasNombres.join(" · ")
        : "—";

      const nota = directoNombres.length
        ? `${MSG_DIRECTO}${
            directoNombres.length ? ` · ${directoNombres.join(" · ")}` : ""
          }`
        : "";

      return {
        mode: "otras",
        supervisor: g.supervisor,
        actividad: g.actividad,
        fundo: g.fundo,
        count: total,
        cumplioLabel,
        cumplioOk: ok96 === total && total > 0,
        horasDetalle,
        extrasTexto,
        tieneExtras: extrasNombres.length > 0,
        nota
      };
    })
    .filter((r) => r.count > 0)
    .sort(
      (a, b) =>
        a.supervisor.localeCompare(b.supervisor, "es") ||
        a.actividad.localeCompare(b.actividad, "es") ||
        a.fundo.localeCompare(b.fundo, "es")
    );
}

function setTableHead(otras) {
  if (!ui.head) return;
  if (otras) {
    ui.head.innerHTML = `<tr>
      <th>Supervisor</th>
      <th>Actividad</th>
      <th class="dist-table__fundo-h">Fundo</th>
      <th class="dist-table__num">Personas</th>
      <th class="dist-table__cumplio-h">9.6 h</th>
    </tr>`;
  } else {
    ui.head.innerHTML = `<tr>
      <th>Supervisor</th>
      <th>Actividad</th>
      <th class="dist-table__fundo-h">Fundo</th>
      <th class="dist-table__num">Trabajadores</th>
      <th class="dist-table__num">Check tareo</th>
    </tr>`;
  }
  document.getElementById("distMainTable")?.classList.toggle("dist-table--otras", otras);
}

function syncShotButtons() {
  const shotOk = $("btnDistShotOk");
  const shotBad = $("btnDistShotBad");
  const shotBtn = $("btnDistAvisoShot");
  if (shotOk) shotOk.disabled = !(local.lastOkHorario || []).length;
  if (shotBad) shotBad.disabled = !(local.lastOffenders || []).length;
  if (shotBtn) shotBtn.disabled = !(local.lastHorarioOffenders || []).length;
}

function renderAvisoHorario(offenders) {
  local.lastHorarioOffenders = offenders.slice();
  syncAvisoHeader();
  const n = offenders.length;
  if (ui.avisoCount) ui.avisoCount.textContent = String(n);
  if (ui.kpiHorario) ui.kpiHorario.textContent = String(n);
  $("distKpiHorarioCard")?.classList.toggle("is-alert", n > 0);
  syncShotButtons();

  if (ui.avisoOk) ui.avisoOk.hidden = n > 0 || !getTareoRows().length;
  if (!ui.avisoBody) return;
  if (!n) {
    ui.avisoBody.innerHTML = "";
    if (ui.avisoOk && getTareoRows().length) ui.avisoOk.hidden = false;
    return;
  }
  if (ui.avisoOk) ui.avisoOk.hidden = true;
  ui.avisoBody.innerHTML = offenders
    .map(
      (p) => `<tr>
        <td>${escapeHtml(p.trabajador)}</td>
        <td>${escapeHtml(p.documento || "—")}</td>
        <td>${escapeHtml(p.area || "—")}</td>
        <td>${escapeHtml(p.supervisor)}</td>
        <td>${escapeHtml(p.actividad)}</td>
        <td class="dist-aviso__puso">${escapeHtml(p.puso)}</td>
        <td class="dist-aviso__motivo">${escapeHtml(
          acortarObservacionPng(p.observacion || p.motivo)
        )}</td>
      </tr>`
    )
    .join("");
}

function measureTextWidth(ctx, text, font) {
  ctx.font = font;
  return ctx.measureText(String(text ?? "")).width;
}

/** Captura HD PNG de horario / 9.6 h (cumplieron / no a tiempo). */
function exportHorarioShotHd({ mode = "bad", people: peopleArg = null, layoutOtras = null } = {}) {
  // Siempre recalcular con los filtros actuales (Actividad · Fundo · Supervisor)
  if (peopleArg == null) rebuildShotListsFromCurrentFilters();

  const isOk = mode === "ok";
  let people =
    peopleArg ||
    (isOk ? local.lastOkHorario || [] : local.lastOffenders || []);
  people = people.slice().sort(sortPeopleByActividad);
  if (!people.length) {
    window.alert(
      isOk
        ? `No hay “Cumplieron” con los filtros actuales.\n${filterLineLabel()}`
        : `No hay observaciones con los filtros actuales.\n${filterLineLabel()}`
    );
    return;
  }

  const otras = layoutOtras == null ? usesOtrasPivot() : Boolean(layoutOtras);
  const theme = isOk
    ? {
        title: otras ? "Cumplieron · 9.6 h / EXTRA" : "Cumplieron a tiempo",
        band: "#eef8f1",
        accent: "#145a34",
        head: "#145a34",
        stripe: "#f3faf6",
        border: "#cfe5d7",
        file: otras ? "Cumplieron_96" : "Cumplieron_Horario"
      }
    : {
        // Observación = hallazgos (nunca “no cumplieron a tiempo”)
        title: "OBSERVACION",
        band: "#fdecea",
        accent: "#c0392b",
        head: "#922b21",
        stripe: "#fff7f6",
        border: "#f0d5d2",
        file: local.area ? `Observacion_${local.area}` : otras ? "Observacion_96" : "Observacion"
      };

  const scale = 2;
  const pad = 28;
  const cols = otras
    ? [
        { key: "supervisor", label: "Supervisor", min: 160, max: 200 },
        { key: "actividad", label: "Actividad", min: 120, max: 160 },
        { key: "fundo", label: "Fundo", min: 80, max: 100 },
        { key: "trabajador", label: "Persona", min: 200, max: 260 },
        { key: "puso", label: "Horario · Horas", min: 340, max: 540 },
        { key: "observacion", label: "Observación", min: 220, max: 320, fixed: true }
      ]
    : [
        { key: "trabajador", label: "Trabajador", min: 190, max: 240 },
        { key: "documento", label: "DNI", min: 90, max: 105 },
        { key: "supervisor", label: "Supervisor", min: 150, max: 190 },
        { key: "actividad", label: "Actividad", min: 110, max: 150 },
        { key: "puso", label: "Puso", min: 380, max: 580 },
        { key: "observacion", label: isOk ? "Estado" : "Observación", min: 220, max: 320, fixed: true }
      ];

  const canvasProbe = document.createElement("canvas");
  const ctxProbe = canvasProbe.getContext("2d");
  const fontHead = `800 13px Inter, Segoe UI, Arial, sans-serif`;
  const fontCell = `600 13px Inter, Segoe UI, Arial, sans-serif`;
  const fontTitle = `800 22px Inter, Segoe UI, Arial, sans-serif`;
  const fontSub = `600 13px Inter, Segoe UI, Arial, sans-serif`;

  const cellValue = (p, c) => {
    const raw = String(p[c.key] || p.motivo || "—");
    // Iniciales solo en Observación del PNG (modo hallazgos), no en Estado OK ni otras cols
    if (c.key === "observacion" && !isOk) return acortarObservacionPng(raw);
    return raw;
  };

  const widths = cols.map((c) => {
    if (c.fixed) {
      let w = Math.max(c.min, measureTextWidth(ctxProbe, c.label, fontHead) + 16);
      people.forEach((p) => {
        const val = cellValue(p, c);
        w = Math.max(w, measureTextWidth(ctxProbe, val, fontCell) + 14);
      });
      return Math.min(c.max || 160, Math.max(c.min, w));
    }
    const cap = c.max || (c.key === "puso" ? 560 : 280);
    let w = Math.max(c.min, measureTextWidth(ctxProbe, c.label, fontHead) + 24);
    people.forEach((p) => {
      const val = cellValue(p, c);
      // Puso: no cortar el horario completo
      w = Math.max(w, Math.min(cap, measureTextWidth(ctxProbe, val, fontCell) + 28));
    });
    if (c.key === "puso") w = Math.max(w, c.min);
    return w;
  });

  const tableW = widths.reduce((a, b) => a + b, 0);
  const rowH = 34;
  const groupH = 28;
  const headH = 36;
  const titleBlock = 78;
  const footerH = 36;
  let groupCount = 0;
  let prevAct = null;
  people.forEach((p) => {
    const act = String(p.actividad || "");
    if (act !== prevAct) {
      groupCount += 1;
      prevAct = act;
    }
  });
  const tableH = headH + people.length * rowH + groupCount * groupH;
  const cssW = tableW + pad * 2;
  const cssH = titleBlock + tableH + footerH + pad;

  const canvas = document.createElement("canvas");
  canvas.width = Math.round(cssW * scale);
  canvas.height = Math.round(cssH * scale);
  const ctx = canvas.getContext("2d");
  ctx.scale(scale, scale);

  ctx.fillStyle = "#ffffff";
  ctx.fillRect(0, 0, cssW, cssH);

  ctx.fillStyle = theme.band;
  ctx.fillRect(0, 0, cssW, titleBlock);
  ctx.fillStyle = theme.accent;
  ctx.fillRect(0, 0, 6, titleBlock);

  ctx.fillStyle = theme.accent;
  ctx.font = fontTitle;
  ctx.fillText(theme.title, pad, 34);
  ctx.font = fontSub;
  ctx.fillStyle = "#3d4f44";
  const filtro = `Filtros · ${filterLineLabel({ forShot: true })} · ${people.length} personas`;
  ctx.fillText(filtro, pad, 56);

  const badge = String(people.length);
  ctx.font = `800 16px Inter, Segoe UI, Arial, sans-serif`;
  const bw = Math.max(36, ctx.measureText(badge).width + 18);
  const bx = cssW - pad - bw;
  const by = 22;
  ctx.fillStyle = theme.accent;
  ctx.beginPath();
  ctx.roundRect(bx, by, bw, 28, 14);
  ctx.fill();
  ctx.fillStyle = "#fff";
  ctx.textAlign = "center";
  ctx.fillText(badge, bx + bw / 2, by + 19);
  ctx.textAlign = "left";

  let y = titleBlock;
  ctx.fillStyle = theme.head;
  ctx.fillRect(pad, y, tableW, headH);
  ctx.fillStyle = "#ffffff";
  ctx.font = fontHead;
  let x = pad;
  cols.forEach((c, i) => {
    const padX = c.key === "observacion" ? 4 : 10;
    ctx.fillText(c.label.toUpperCase(), x + padX, y + 23);
    x += widths[i];
  });
  y += headH;

  let lastAct = null;
  let rowInGroup = 0;
  people.forEach((p) => {
    const act = String(p.actividad || "(sin actividad)");
    if (act !== lastAct) {
      lastAct = act;
      rowInGroup = 0;
      ctx.fillStyle = isOk ? "#d8eee1" : "#f8d7d4";
      ctx.fillRect(pad, y, tableW, groupH);
      ctx.fillStyle = theme.accent;
      ctx.font = `800 12px Inter, Segoe UI, Arial, sans-serif`;
      ctx.fillText(act.toUpperCase(), pad + 10, y + 19);
      y += groupH;
    }

    ctx.fillStyle = rowInGroup % 2 === 0 ? "#ffffff" : theme.stripe;
    ctx.fillRect(pad, y, tableW, rowH);
    ctx.strokeStyle = theme.border;
    ctx.strokeRect(pad, y, tableW, rowH);

    x = pad;
    cols.forEach((c, i) => {
      const padX = c.key === "observacion" ? 4 : 10;
      const maxW = widths[i] - (padX + 6);
      let text = cellValue(p, c);
      ctx.font = c.key === "puso" ? `800 13px Inter, Segoe UI, Arial, sans-serif` : fontCell;
      while (text.length > 3 && ctx.measureText(text).width > maxW) {
        text = `${text.slice(0, -2)}…`;
      }
      ctx.fillStyle = c.key === "puso" ? theme.accent : "#234433";
      ctx.textAlign = "left";
      ctx.fillText(text, x + padX, y + 22);
      x += widths[i];
    });
    y += rowH;
    rowInGroup += 1;
  });

  ctx.strokeStyle = theme.accent;
  ctx.lineWidth = 1.5;
  ctx.strokeRect(pad, titleBlock, tableW, tableH);

  ctx.fillStyle = "#6b7a70";
  ctx.font = `600 11px Inter, Segoe UI, Arial, sans-serif`;
  ctx.fillText(
    `QBerries · Check horario · ${new Date().toLocaleString("es-PE")}`,
    pad,
    cssH - 14
  );

  const a = document.createElement("a");
  a.download = `QBerries_${theme.file}_${new Date().toISOString().slice(0, 10)}.png`;
  a.href = canvas.toDataURL("image/png");
  a.click();
}

function exportAvisoShotHd() {
  local.lastHorarioOffenders = buildPosiblesErrores(getTareoRows());
  exportHorarioShotHd({
    mode: "bad",
    people: local.lastHorarioOffenders || [],
    layoutOtras: false
  });
}

function renderTable(pivotRows) {
  if (!ui.body) return;
  const otras = usesOtrasPivot();
  setTableHead(otras);

  if (!pivotRows.length) {
    ui.body.innerHTML = "";
    if (ui.empty) ui.empty.hidden = false;
    return;
  }
  if (ui.empty) ui.empty.hidden = true;

  const spanCount = new Map();
  pivotRows.forEach((r) => {
    const k = normNombreKpi(r.supervisor);
    spanCount.set(k, (spanCount.get(k) || 0) + 1);
  });
  const seen = new Set();

  ui.body.innerHTML = pivotRows
    .map((r) => {
      const k = normNombreKpi(r.supervisor);
      let supCell = "";
      if (!seen.has(k)) {
        seen.add(k);
        supCell = `<td class="dist-table__sup" rowspan="${spanCount.get(k) || 1}">${escapeHtml(r.supervisor)}</td>`;
      }

      if (otras) {
        const cumplioClass = r.cumplioOk
          ? "dist-table__status dist-table__status--ok"
          : r.cumplioLabel === "Parcial"
            ? "dist-table__status dist-table__status--warn"
            : "dist-table__status dist-table__status--no";
        const horasRows = (r.horasDetalle || [])
          .map((h) => {
            const stClass =
              h.estado === "EXTRA"
                ? "dist-table__status dist-table__status--extra"
                : h.estado === "Cumplió"
                  ? "dist-table__status dist-table__status--ok"
                  : "dist-table__status dist-table__status--no";
            const extraCell =
              h.extraTxt && h.extraTxt !== "—"
                ? `<strong title="${escapeHtml(h.extraTxt)}">${escapeHtml(h.extraTxt)}</strong>`
                : `<span class="dist-table__muted">—</span>`;
            return `<tr>
              <td class="dist-mini__persona" title="${escapeHtml(h.nombre)}">${escapeHtml(h.nombre)}</td>
              <td class="dist-mini__horario" title="${escapeHtml(h.clocks)}">${escapeHtml(h.clocks)}</td>
              <td class="dist-mini__horas"><strong>${escapeHtml(h.hoursTxt)}</strong></td>
              <td class="dist-mini__estado"><span class="${stClass}">${escapeHtml(h.estado)}</span></td>
              <td class="dist-mini__extras">${extraCell}</td>
            </tr>`;
          })
          .join("");
        const horasMini = horasRows
          ? `<div class="dist-mini-box">
              <table class="dist-mini">
                <colgroup>
                  <col class="dist-mini-col dist-mini-col--persona" />
                  <col class="dist-mini-col dist-mini-col--horario" />
                  <col class="dist-mini-col dist-mini-col--horas" />
                  <col class="dist-mini-col dist-mini-col--estado" />
                  <col class="dist-mini-col dist-mini-col--extras" />
                </colgroup>
                <thead><tr>
                  <th class="dist-mini__persona">Persona</th>
                  <th class="dist-mini__horario">Horario</th>
                  <th class="dist-mini__horas">Horas</th>
                  <th class="dist-mini__estado">Estado</th>
                  <th class="dist-mini__extras">Extras</th>
                </tr></thead>
                <tbody>${horasRows}</tbody>
              </table>
            </div>`
          : `<span class="${cumplioClass}">${escapeHtml(r.cumplioLabel)}</span>`;
        return `<tr>
          ${supCell}
          <td class="dist-table__act">${escapeHtml(r.actividad)}</td>
          <td class="dist-table__fundo">${escapeHtml(r.fundo)}</td>
          <td class="dist-table__num"><strong>${r.count}</strong></td>
          <td class="dist-table__cumplio">${horasMini}</td>
        </tr>`;
      }

      const bad = Number(r.checkTareo) || 0;
      const badCell =
        bad > 0
          ? `<td class="dist-table__num dist-table__bad"><strong>${bad}</strong></td>`
          : `<td class="dist-table__num">0</td>`;
      return `<tr>
        ${supCell}
        <td class="dist-table__act">${escapeHtml(r.actividad)}</td>
        <td class="dist-table__fundo">${escapeHtml(r.fundo)}</td>
        <td class="dist-table__num"><strong>${r.count}</strong></td>
        ${badCell}
      </tr>`;
    })
    .join("");
}

function renderKpis(pivotRows, offenders) {
  const supers = new Set(pivotRows.map((r) => normNombreKpi(r.supervisor)));
  const peopleApprox = pivotRows.reduce((acc, r) => acc + r.count, 0);
  if (ui.kpiSup) ui.kpiSup.textContent = String(supers.size);
  if (ui.kpiPers) ui.kpiPers.textContent = String(peopleApprox);
  if (ui.kpiFilas) ui.kpiFilas.textContent = String(pivotRows.length);
  if (ui.kpiHorario) ui.kpiHorario.textContent = String(offenders.length);
}

function syncVistaButtons() {
  const mode = local.actividadMode;
  $("btnDistEquipo")?.classList.toggle("btn--secondary", mode === EQUIPO_VALUE);
  $("btnDistEquipo")?.classList.toggle("btn--ghost", mode !== EQUIPO_VALUE);
  $("btnDistCosecha")?.classList.toggle("btn--secondary", mode === "COSECHA");
  $("btnDistCosecha")?.classList.toggle("btn--ghost", mode !== "COSECHA");
  $("btnDistOtras")?.classList.toggle("btn--secondary", mode === OTRAS_VALUE);
  $("btnDistOtras")?.classList.toggle("btn--ghost", mode !== OTRAS_VALUE);
}

function refresh({ fromRoute = false } = {}) {
  if (fromRoute) syncFromTareoFilters({ force: true });
  const rows = getTareoRows();
  syncFilterOptions(rows);
  if (ui.area && local.area != null) ui.area.value = local.area;
  if (ui.actividad) {
    ui.actividad.disabled = Boolean(local.area);
    ui.actividad.title = local.area
      ? "Con Área seleccionada se muestran todas las actividades"
      : "";
  }
  if (ui.fundo && local.fundo != null) ui.fundo.value = local.fundo;
  if (ui.supervisor && local.supervisor != null) ui.supervisor.value = local.supervisor;
  syncVistaButtons();

  const pivot = usesOtrasPivot() ? buildPivotOtras(rows) : buildPivotEquipo(rows);
  const offenders = buildPosiblesErrores(rows);

  // PNG Cumplieron / No a tiempo = solo lo filtrado (Área · Actividad · Fundo · Supervisor)
  rebuildShotListsFromCurrentFilters();

  renderTable(pivot);
  renderAvisoHorario(offenders);
  renderKpis(pivot, offenders);
  renderSourceBar(rows);

  if (ui.exportBtn) ui.exportBtn.disabled = !pivot.length;

  if (ui.meta) {
    if (!rows.length) {
      ui.meta.textContent =
        "Distribución lee el mismo Excel de Tareo. Ve a Campo → Tareo, súbelo y vuelve aquí.";
    } else {
      const shotN = (local.lastOffenders || []).length;
      const shotOkN = (local.lastOkHorario || []).length;
      ui.meta.textContent = `Filtros activos · ${pivot.length} grupos · ${filterLineLabel()} · PNG Cumplieron: ${shotOkN} · Observación: ${shotN} · posibles errores: ${offenders.length}.`;
    }
  }

  const emptyText = ui.empty?.querySelector(".pases-empty__text");
  if (emptyText) {
    emptyText.textContent = rows.length
      ? "No hay filas con los filtros actuales."
      : "No hay data de Tareo cargada. Sube el Excel en #/tareo.";
  }
}

function exportExcel(pivotRows) {
  if (!window.XLSX) {
    window.alert("No está cargado el motor Excel.");
    return;
  }
  const otras = usesOtrasPivot();
  const aoa = otras
    ? [
        ["Supervisor", "Actividad", "Fundo", "Personas", "9.6 h", "Extras"],
        ...pivotRows.map((r) => [
          r.supervisor,
          r.actividad,
          r.fundo,
          r.count,
          r.cumplioLabel,
          r.extrasTexto || ""
        ])
      ]
    : [
        ["Supervisor", "Actividad", "Fundo", "Trabajadores", "Check tareo"],
        ...pivotRows.map((r) => [r.supervisor, r.actividad, r.fundo, r.count, r.checkTareo])
      ];
  const ws = window.XLSX.utils.aoa_to_sheet(aoa);
  const wb = window.XLSX.utils.book_new();
  window.XLSX.utils.book_append_sheet(wb, ws, otras ? "Otras" : "Distribucion");
  window.XLSX.writeFile(wb, `QBerries_Distribucion_${new Date().toISOString().slice(0, 10)}.xlsx`);
}

function setMode(mode) {
  local.actividadMode = mode;
  if (ui.actividad) ui.actividad.value = mode;
  refresh();
}

function bindUi() {
  ui.area = $("fltDistArea");
  ui.actividad = $("fltDistActividad");
  ui.fundo = $("fltDistFundo");
  ui.supervisor = $("fltDistSupervisor");
  ui.body = $("distTableBody");
  ui.head = $("distTableHead");
  ui.empty = $("distEmpty");
  ui.meta = $("distMeta");
  ui.exportBtn = $("btnDistExport");
  ui.kpiSup = $("distKpiSupervisores");
  ui.kpiPers = $("distKpiPersonas");
  ui.kpiFilas = $("distKpiFilas");
  ui.kpiHorario = $("distKpiHorario");
  ui.avisoBody = $("distAvisoBody");
  ui.avisoCount = $("distAvisoCount");
  ui.avisoOk = $("distAvisoOk");

  ui.area?.addEventListener("change", () => {
    local.area = ui.area.value || "";
    // Con Área: Actividad no es necesaria (se ven todos los errores del área)
    if (ui.actividad) {
      ui.actividad.disabled = Boolean(local.area);
      ui.actividad.title = local.area
        ? "Con Área seleccionada se muestran todas las actividades"
        : "";
    }
    refresh();
  });
  ui.actividad?.addEventListener("change", () => {
    local.actividadMode = ui.actividad.value || "COSECHA";
    refresh();
  });
  ui.fundo?.addEventListener("change", () => {
    local.fundoTouched = true;
    local.fundo = ui.fundo.value || "";
    refresh();
  });
  ui.supervisor?.addEventListener("change", () => {
    local.supervisor = ui.supervisor.value || "";
    refresh();
  });

  $("btnDistRefresh")?.addEventListener("click", () => refresh());
  $("btnDistEquipo")?.addEventListener("click", () => setMode(EQUIPO_VALUE));
  $("btnDistCosecha")?.addEventListener("click", () => setMode("COSECHA"));
  $("btnDistOtras")?.addEventListener("click", () => setMode(OTRAS_VALUE));
  $("btnDistAvisoShot")?.addEventListener("click", () => exportAvisoShotHd());
  $("btnDistShotOk")?.addEventListener("click", () => exportHorarioShotHd({ mode: "ok" }));
  $("btnDistShotBad")?.addEventListener("click", () => exportHorarioShotHd({ mode: "bad" }));
  ui.exportBtn?.addEventListener("click", () => {
    const rows = getTareoRows();
    const pivot = usesOtrasPivot() ? buildPivotOtras(rows) : buildPivotEquipo(rows);
    if (!pivot.length) return;
    exportExcel(pivot);
  });

  window.addEventListener("qb:tareo-updated", () => refresh());
  window.addEventListener("qb:route-changed", (evt) => {
    if (evt.detail?.route === "distribucion") refresh({ fromRoute: true });
  });
}

bindUi();
refresh();
