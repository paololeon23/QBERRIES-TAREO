/** Horarios por Macro Partida / actividad. */

import { HOUR_STEPS } from "./excel-parser.js?v=20261208area1";

/**
 * COSTO DE COSECHA (actividades de cosecha):
 * 07:30→12:00 / 13:00→18:06
 * Extras: +0.5 / +1 / +1.5 → 18:36 / 19:06 / 19:36
 */
const HORARIOS_COSECHA = {
  firstStartMin: 7 * 60 + 30,
  firstStartLabel: "07:30",
  firstEndMin: 12 * 60,
  firstEndLabel: "12:00",
  secondStartMin: 13 * 60,
  secondStartLabel: "13:00",
  secondEndMin: 18 * 60 + 6,
  secondEndLabel: "18:06",
  directEndMin: 17 * 60 + 6,
  directEndLabel: "17:06",
  fullDayHours: 9.6,
  restGapMin: 60,
  secondEndExtraMins: [18 * 60 + 6, 18 * 60 + 36, 19 * 60 + 6, 19 * 60 + 36],
  secondEndExtraLabels: ["18:06", "18:36", "19:06", "19:36"]
};

/**
 * Macro SANIDAD / PLANTACION:
 * 06:30→12:00 / 13:00→17:06 = 9.6 h
 * Extras: +0.5 / +1 / +1.5 → 17:36 / 18:06 / 18:36
 */
const HORARIOS_SANIDAD_PLANTACION = {
  firstStartMin: 6 * 60 + 30,
  firstStartLabel: "06:30",
  firstEndMin: 12 * 60,
  firstEndLabel: "12:00",
  secondStartMin: 13 * 60,
  secondStartLabel: "13:00",
  secondEndMin: 17 * 60 + 6,
  secondEndLabel: "17:06",
  directEndMin: 16 * 60 + 6,
  directEndLabel: "16:06",
  fullDayHours: 9.6,
  restGapMin: 60,
  secondEndExtraMins: [17 * 60 + 6, 17 * 60 + 36, 18 * 60 + 6, 18 * 60 + 36],
  secondEndExtraLabels: ["17:06", "17:36", "18:06", "18:36"]
};

/** Compat: alias histórico. */
const HORARIOS_ACTUAL = HORARIOS_COSECHA;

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

export function normMacroHorario(macro) {
  return String(macro || "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toUpperCase()
    .replace(/[_\-/.,]+/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

/** Macro SANIDAD / PLANTACION → horario 06:30 / 17:06. */
export function isMacroSanidadPlantacion(macro) {
  const m = normMacroHorario(macro);
  if (!m) return false;
  if (m.includes("SANIDAD")) return true;
  if (m.includes("PLANTACION")) return true;
  return false;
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
 * Horario según Macro Partida:
 * - SANIDAD / PLANTACION → 06:30→12:00 / 13:00→17:06
 * - resto (cosecha) → 07:30→12:00 / 13:00→18:06
 */
export function getHorariosCosecha(fundoOrOpts, actividadArg) {
  let fundo = fundoOrOpts;
  let actividad = actividadArg;
  let macro = "";
  if (fundoOrOpts && typeof fundoOrOpts === "object" && !Array.isArray(fundoOrOpts)) {
    fundo = fundoOrOpts.fundo;
    actividad = fundoOrOpts.actividad ?? actividadArg;
    macro = fundoOrOpts.macroPartida || fundoOrOpts.macro || "";
  }
  void fundo;
  void actividad;
  if (isMacroSanidadPlantacion(macro)) {
    return wrapHorario(HORARIOS_SANIDAD_PLANTACION);
  }
  return wrapHorario(HORARIOS_COSECHA);
}

/** ¿Hay que validar horario de reloj en esta fila/grupo? */
export function shouldValidateClockHorario(row) {
  if (!row) return false;
  if (isMacroSanidadPlantacion(row.macroPartida)) return true;
  if (row.esCostoCosecha) return true;
  return false;
}

/** Texto corto para hints de UI. */
export function horarioMananaLabel(fundo, actividad, macro) {
  const hz = getHorariosCosecha({ fundo, actividad, macroPartida: macro });
  return `${hz.firstStartLabel}→${hz.firstEndLabel}`;
}

export function horarioTardeLabel(fundo, actividad, macro) {
  const hz = getHorariosCosecha({ fundo, actividad, macroPartida: macro });
  return `${hz.secondStartLabel}→${hz.secondEndLabel}`;
}

export function horarioResumenHint(fundo, actividad, macro) {
  if (isMacroSanidadPlantacion(macro)) {
    return "06:30→12:00 / 13:00→17:06 (SANIDAD · PLANTACIÓN · 9.6 h)";
  }
  if (fundo || actividad) {
    return `${horarioMananaLabel(fundo, actividad, macro)} / ${horarioTardeLabel(fundo, actividad, macro)} (+0.5 / +1 / +1.5 h)`;
  }
  return "Entrada 07:30 → almuerzo 12:00–13:00 → salida 18:06 (extras 18:36 / 19:06 / 19:36)";
}

export function horarioHintForActividad(actividad, macro) {
  if (isMacroSanidadPlantacion(macro)) {
    return "06:30→12:00 / 13:00→17:06";
  }
  const key = actividadHorarioKey(actividad);
  if (key.includes("SANIDAD") || key.includes("PLANTACION")) {
    return "06:30→12:00 / 13:00→17:06";
  }
  return "07:30→12:00 / 13:00→18:06";
}
