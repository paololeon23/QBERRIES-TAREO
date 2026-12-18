/** Horario único para todas las macros / actividades. */

import { HOUR_STEPS } from "./excel-parser.js?v=20261208area1";

/**
 * Todos (COSECHA · SANIDAD · PLANTACION · etc.):
 * 06:30→12:00 / 13:00→17:06 = 9.6 h
 * Extras: +0.5 / +1 / +1.5 → 17:36 / 18:06 / 18:36
 */
const HORARIOS_ACTUAL = {
  firstStartMin: 6 * 60 + 30,
  firstStartLabel: "06:30",
  firstEndMin: 12 * 60,
  firstEndLabel: "12:00",
  secondStartMin: 13 * 60,
  secondStartLabel: "13:00",
  secondEndMin: 17 * 60 + 6,
  secondEndLabel: "17:06",
  /** Fin directo sin almuerzo (06:30 + 9.6 h). */
  directEndMin: 16 * 60 + 6,
  directEndLabel: "16:06",
  fullDayHours: 9.6,
  restGapMin: 60,
  secondEndExtraMins: [17 * 60 + 6, 17 * 60 + 36, 18 * 60 + 6, 18 * 60 + 36],
  secondEndExtraLabels: ["17:06", "17:36", "18:06", "18:36"]
};

/** Alias histórico. */
const HORARIOS_COSECHA = HORARIOS_ACTUAL;
const HORARIOS_SANIDAD_PLANTACION = HORARIOS_ACTUAL;

/** Actividades con horario. Preseleccionadas al cargar. */
export const ACTIVIDADES_HORARIO_NUEVO = [
  "CALIDAD",
  "COSECHA",
  "ESTIBA KIA",
  "EVALUADOR DE PESOS Y CALIBRES",
  "LAVADO DE JARRAS",
  "PROYECCIÓN",
  "SCANER",
  "SUPERVISOR DE ACOPIO",
  "SUPERVISOR DE COSECHA"
];

export function normActividadHorario(act) {
  return String(act || "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toUpperCase()
    .replace(/\s+/g, " ")
    .trim();
}

function aliasActividadHorario(norm) {
  if (norm === "SCANNER" || norm === "ESCANER") return "SCANER";
  if (norm === "PROYECCION") return "PROYECCIÓN";
  return norm;
}

/** Clave comparable (alias SCANER / PROYECCIÓN). */
export function actividadHorarioKey(actividad) {
  return aliasActividadHorario(normActividadHorario(actividad));
}

const NUEVO_SET = new Set(
  ACTIVIDADES_HORARIO_NUEVO.map((a) => aliasActividadHorario(normActividadHorario(a)))
);

export function normMacroHorario(macro) {
  return String(macro || "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toUpperCase()
    .replace(/[_\-/.,]+/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

export function isMacroSanidadPlantacion(macroOrActividad) {
  const m = normMacroHorario(macroOrActividad);
  if (!m) return false;
  if (m.includes("SANIDAD")) return true;
  if (m.includes("PLANTACION")) return true;
  return false;
}

/** Todos usan 06:30 / 17:06. */
export function usesHorario0630() {
  return true;
}

/** True si la actividad usa el horario de cosecha. */
export function isActividadHorarioNuevo(actividad) {
  const key = aliasActividadHorario(normActividadHorario(actividad));
  if (!key) return false;
  if (NUEVO_SET.has(key)) return true;
  if (key === "CALIDAD" || (key.includes("CALIDAD") && !key.includes("SUPERVISOR"))) {
    return NUEVO_SET.has("CALIDAD");
  }
  return false;
}

/** Etiqueta canónica del set nuevo si hace match; si no, "". */
export function matchActividadHorarioNuevoLabel(actividad) {
  const key = aliasActividadHorario(normActividadHorario(actividad));
  if (!key) return "";
  for (const label of ACTIVIDADES_HORARIO_NUEVO) {
    const lk = aliasActividadHorario(normActividadHorario(label));
    if (lk === key) return label;
    if (lk === "CALIDAD" && (key === "CALIDAD" || key.includes("CALIDAD"))) return label;
  }
  return "";
}

function buildDirectEndMins(firstStartMin) {
  return new Set(HOUR_STEPS.map((h) => firstStartMin + Math.round(Number(h) * 60)));
}

export function normFundoHorario(fundo) {
  const f = String(fundo || "")
    .replace(/\s+/g, " ")
    .trim()
    .toUpperCase();
  if (f === "LICAPA II") return "LICAPA II";
  if (f === "LICAPA III") return "LICAPA III";
  return "LICAPA";
}

export function fundoUsaHorarioNuevo(_fundo) {
  return true;
}

export function usesHorarioLicapaNuevo(_fundoOrActividad) {
  return true;
}

function wrapHorario(base) {
  return {
    ...base,
    directEndMins: buildDirectEndMins(base.firstStartMin),
    secondEndMins: new Set(base.secondEndExtraMins)
  };
}

/**
 * Horario único para todos:
 * 06:30→12:00 / 13:00→17:06 (9.6 h)
 */
export function getHorariosCosecha(fundoOrOpts, actividadArg) {
  void fundoOrOpts;
  void actividadArg;
  void HORARIOS_COSECHA;
  void HORARIOS_SANIDAD_PLANTACION;
  return wrapHorario(HORARIOS_ACTUAL);
}

/** Validar reloj en COSTO DE COSECHA y macros SANIDAD / PLANTACION. */
export function shouldValidateClockHorario(row) {
  if (!row) return false;
  if (row.esCostoCosecha) return true;
  if (isMacroSanidadPlantacion(row.macroPartida)) return true;
  if (isMacroSanidadPlantacion(row.actividad)) return true;
  return false;
}

export function horarioMananaLabel(fundo, actividad, macro) {
  const hz = getHorariosCosecha({ fundo, actividad, macroPartida: macro });
  return `${hz.firstStartLabel}→${hz.firstEndLabel}`;
}

export function horarioTardeLabel(fundo, actividad, macro) {
  const hz = getHorariosCosecha({ fundo, actividad, macroPartida: macro });
  return `${hz.secondStartLabel}→${hz.secondEndLabel}`;
}

export function horarioResumenHint(fundo, actividad, macro) {
  void fundo;
  void actividad;
  void macro;
  return "06:30→12:00 / 13:00→17:06 (9.6 h · extras 17:36 / 18:06 / 18:36)";
}

export function horarioHintForActividad(_actividad, _macro) {
  return "06:30→12:00 / 13:00→17:06";
}
