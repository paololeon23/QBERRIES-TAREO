/** Horarios COSTO DE COSECHA por actividad. */

import { HOUR_STEPS } from "./excel-parser.js?v=20261208area1";

/**
 * Jornada actual (todos los fundos):
 * 07:30→12:00 / 13:00→18:06
 * Extras de salida: +0.5h / +1h / +1.5h → 18:36 / 19:06 / 19:36
 */
const HORARIOS_ACTUAL = {
  firstStartMin: 7 * 60 + 30,
  firstStartLabel: "07:30",
  firstEndMin: 12 * 60,
  firstEndLabel: "12:00",
  secondStartMin: 13 * 60,
  secondStartLabel: "13:00",
  secondEndMin: 18 * 60 + 6,
  secondEndLabel: "18:06",
  /** Fin directo sin almuerzo (07:30 + 9.6 h). */
  directEndMin: 17 * 60 + 6,
  directEndLabel: "17:06",
  fullDayHours: 9.6,
  restGapMin: 60,
  /** Salidas de 2.º corte aceptadas (base + extras). */
  secondEndExtraMins: [18 * 60 + 6, 18 * 60 + 36, 19 * 60 + 6, 19 * 60 + 36],
  secondEndExtraLabels: ["18:06", "18:36", "19:06", "19:36"]
};

/** Actividades con horario de cosecha. Preseleccionadas al cargar. */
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

/** Todos los fundos usan el mismo horario 07:30 / 18:06. */
export function fundoUsaHorarioNuevo(_fundo) {
  return true;
}

/** Compat: siempre horario actual. */
export function usesHorarioLicapaNuevo(_fundoOrActividad) {
  return true;
}

/**
 * Horario único (incluye ESTIBA KIA): 07:30→12:00 / 13:00→18:06 (+ extras).
 */
export function getHorariosCosecha(fundoOrOpts, actividadArg) {
  let fundo = fundoOrOpts;
  let actividad = actividadArg;
  if (fundoOrOpts && typeof fundoOrOpts === "object" && !Array.isArray(fundoOrOpts)) {
    fundo = fundoOrOpts.fundo;
    actividad = fundoOrOpts.actividad ?? actividadArg;
  }
  void fundo;
  void actividad;
  const base = HORARIOS_ACTUAL;
  return {
    ...base,
    directEndMins: buildDirectEndMins(base.firstStartMin),
    secondEndMins: new Set(base.secondEndExtraMins)
  };
}

/** Texto corto para hints de UI. */
export function horarioMananaLabel(fundo, actividad) {
  const hz = getHorariosCosecha(fundo, actividad);
  return `${hz.firstStartLabel}→${hz.firstEndLabel}`;
}

export function horarioTardeLabel(fundo, actividad) {
  const hz = getHorariosCosecha(fundo, actividad);
  return `${hz.secondStartLabel}→${hz.secondEndLabel}`;
}

export function horarioResumenHint(fundo, actividad) {
  if (fundo || actividad) {
    return `${horarioMananaLabel(fundo, actividad)} / ${horarioTardeLabel(fundo, actividad)} (+0.5 / +1 / +1.5 h)`;
  }
  return "Entrada 07:30 → almuerzo 12:00–13:00 → salida 18:06 (extras 18:36 / 19:06 / 19:36)";
}
