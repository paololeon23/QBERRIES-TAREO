/**
 * Cruce de bases: DNI (8 dígitos) + Fecha + horarios Agri↔Molinete.
 *
 * Horario (observación si no cumple):
 * - Entrada: Molinete ≤ Agri, diferencia 0–20 min (Agri nunca antes que Molinete)
 * - Salida: Molinete ≥ Agri, diferencia 0–20 min
 */

import {
  formatMinutesClock,
  formatHoraTotal,
  HORA_TOTAL_BASE
} from "./verificacion-parser.js?v=20261208cruce19";

const TOL_MIN = 20;
const AM_STARTS = new Set([6 * 60 + 30, 7 * 60 + 30]); // 06:30 · 07:30 (van juntos)
const AM_END = 12 * 60; // 12:00
const PM_START = 13 * 60; // 13:00
const PM_END = 18 * 60 + 6; // 18:06

function personKey(p) {
  if (p?.dni && p?.fecha) return `${p.dni}|${p.fecha}`;
  return null;
}

function indexByKey(people) {
  const map = new Map();
  (people || []).forEach((p) => {
    const k = personKey(p);
    if (!k) return;
    if (!map.has(k)) map.set(k, p);
  });
  return map;
}

function indexByDni(people, preferFecha = null) {
  const map = new Map();
  (people || []).forEach((p) => {
    if (!p?.dni) return;
    const prev = map.get(p.dni);
    if (!prev) {
      map.set(p.dni, p);
      return;
    }
    // Preferir el día de verificación (p. ej. 08) sobre el día auxiliar (07)
    if (preferFecha && p.fecha === preferFecha && prev.fecha !== preferFecha) {
      map.set(p.dni, p);
    }
  });
  return map;
}

function parseFechaParts(fecha) {
  const m = String(fecha || "").match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  if (!m) return null;
  return { d: Number(m[1]), m: Number(m[2]), y: Number(m[3]) };
}

function fechaToSortKey(fecha) {
  const p = parseFechaParts(fecha);
  if (!p) return 0;
  return p.y * 10000 + p.m * 100 + p.d;
}

function latestFecha(fechas) {
  let best = null;
  let bestK = -1;
  (fechas || []).forEach((f) => {
    const k = fechaToSortKey(f);
    if (k > bestK) {
      best = f;
      bestK = k;
    }
  });
  return best;
}

/** Día anterior DD/MM/YYYY (tareo de ayer para supervisor/fundo). */
function prevFecha(fecha) {
  const p = parseFechaParts(fecha);
  if (!p) return null;
  const dt = new Date(p.y, p.m - 1, p.d);
  dt.setDate(dt.getDate() - 1);
  const dd = String(dt.getDate()).padStart(2, "0");
  const mm = String(dt.getMonth() + 1).padStart(2, "0");
  return `${dd}/${mm}/${dt.getFullYear()}`;
}

function validSupName(v) {
  return Boolean(v && String(v).trim() && !/^\d+$/.test(String(v).trim()) && String(v).trim() !== "—");
}

/**
 * Fecha a verificar = día del Molinete (p. ej. 08).
 * Agri puede traer 07–08: el 07 solo enriquece supervisor/fundo.
 */
function pickFechaCruce(parsed) {
  const molFechas = parsed.molinete?.fechas || [];
  if (molFechas.length) return latestFecha(molFechas);

  if (parsed.almuerzo?.fechaReporte) return parsed.almuerzo.fechaReporte;

  const jarFechas = parsed.jarras?.fechas || [];
  if (jarFechas.length) return latestFecha(jarFechas);

  const agriFechas = parsed.agri?.fechas || [];
  if (agriFechas.length) return latestFecha(agriFechas);

  return null;
}

function clocksRow(agriP, molP) {
  return {
    agriIni: agriP?.horaInicioMin != null ? formatMinutesClock(agriP.horaInicioMin) : "—",
    agriFin: agriP?.horaFinMin != null ? formatMinutesClock(agriP.horaFinMin) : "—",
    molIni: molP?.horaEntradaMin != null ? formatMinutesClock(molP.horaEntradaMin) : "—",
    molFin: molP?.horaSalidaMin != null ? formatMinutesClock(molP.horaSalidaMin) : "—",
    horaTotal:
      agriP?.horaTotal ||
      (agriP?.horaTotalNum != null ? formatHoraTotal(agriP.horaTotalNum) : "—")
  };
}

/** Turnos Agri esperados: (06:30|07:30)→12:00 + 13:00→18:06 = 9.6 h */
function checkAgriTurnosDia(agriP) {
  const avisos = [];
  if (!agriP) return avisos;
  const turns = (agriP.turns || [])
    .filter((t) => t.ini != null)
    .slice()
    .sort((a, b) => a.ini - b.ini);

  const near = (a, b, tol = 5) => a != null && b != null && Math.abs(a - b) <= tol;

  const am = turns.find(
    (t) => AM_STARTS.has(t.ini) && near(t.fin % 1440, AM_END, 8)
  );
  const pm = turns.find(
    (t) => near(t.ini, PM_START, 8) && (t.fin % 1440) >= PM_END - 5
  );

  if (turns.length) {
    const first = turns[0];
    if (first.ini != null && !AM_STARTS.has(first.ini) && first.ini < 12 * 60) {
      avisos.push(
        `Agri inicio ${formatMinutesClock(first.ini)} no es 06:30 ni 07:30`
      );
    }
    if (!am && turns.some((t) => t.ini < 12 * 60)) {
      avisos.push("Agri mañana debe ser 06:30→12:00 o 07:30→12:00");
    }
    if (turns.some((t) => t.ini >= 12 * 60) && !pm) {
      avisos.push("Agri tarde debe ser 13:00→18:06 (o extra)");
    }
  }

  const total = agriP.horaTotalNum;
  if (total != null && Number.isFinite(total)) {
    if (Math.abs(total - HORA_TOTAL_BASE) <= 0.05) {
      agriP.horaTotal = "9.6";
      agriP.horaTotalNum = HORA_TOTAL_BASE;
    } else if (am && pm && Math.abs(total - HORA_TOTAL_BASE) > 0.15) {
      avisos.push(
        `Hora total ${formatHoraTotal(total)} h (esperado 9.6 con mañana+tarde)`
      );
    }
  }

  return avisos;
}

/**
 * Compara horarios Agri vs Molinete.
 * Vacío en Molinete (o Agri) también es observación: no marcó.
 * @returns {{ ok: boolean, avisos: string[] }}
 */
export function checkHorarioAgriMolinete(agriP, molP) {
  const avisos = [];
  if (!agriP || !molP) return { ok: true, avisos };

  const aIni = agriP.horaInicioMin;
  const aFin = agriP.horaFinMin;
  const mIni = molP.horaEntradaMin;
  const mFin = molP.horaSalidaMin;

  // Marcajes vacíos = observación (no marcó en molinete / falta reloj)
  if (mIni == null) {
    avisos.push("CAS sin H.ENTRADA");
  }
  if (mFin == null) {
    avisos.push("CAS sin H.SALIDA");
  }
  if (aIni == null) {
    avisos.push("Agri sin hora de inicio");
  }
  if (aFin == null) {
    avisos.push("Agri sin hora de fin");
  }

  if (aIni != null && mIni != null) {
    const gap = aIni - mIni;
    if (gap < 0) {
      avisos.push(
        `Entrada: Agri ${formatMinutesClock(aIni)} antes que CAS ${formatMinutesClock(mIni)}`
      );
    } else if (gap > TOL_MIN) {
      avisos.push(
        `Entrada: Agri ${formatMinutesClock(aIni)} vs CAS ${formatMinutesClock(mIni)} (>+${TOL_MIN} min)`
      );
    }
  }

  if (aFin != null && mFin != null) {
    const gap = mFin - aFin;
    if (gap < 0) {
      avisos.push(
        `Salida: CAS ${formatMinutesClock(mFin)} antes que Agri ${formatMinutesClock(aFin)}`
      );
    } else if (gap > TOL_MIN) {
      avisos.push(
        `Salida: CAS ${formatMinutesClock(mFin)} vs Agri ${formatMinutesClock(aFin)} (>+${TOL_MIN} min)`
      );
    }
  }

  return { ok: avisos.length === 0, avisos };
}

/**
 * @param {{ agri, molinete, almuerzo?, jarras? }} parsed
 * @param {{ empleadosDnis?: Set<string>|string[] }} [options]
 *        Empleados (staff): Supervisor = EMPLEADO · Fundo = LICAPA
 */
export function runCruce(parsed, options = {}) {
  const agri = parsed.agri?.people || [];
  const mol = parsed.molinete?.people || [];
  const alm = parsed.almuerzo?.people || [];
  const jar = parsed.jarras?.people || [];
  const empleadosDnis =
    options.empleadosDnis instanceof Set
      ? options.empleadosDnis
      : new Set(
          (options.empleadosDnis || [])
            .map((d) => String(d || "").replace(/\D/g, ""))
            .filter((d) => d.length === 8)
        );

  const fechaCruce = pickFechaCruce(parsed);
  const fechaAyer = fechaCruce ? prevFecha(fechaCruce) : null;
  const agriAll = indexByKey(agri);
  const agriByDni = indexByDni(agri, fechaCruce);
  const molByDni = indexByDni(mol, fechaCruce);
  const almByDni = indexByDni(alm, fechaCruce);
  const jarByDni = indexByDni(jar, fechaCruce);

  // Solo se verifica el día del cruce (ej. 08). El día anterior (07) no entra al cruce.
  const filterDay = (list) =>
    !fechaCruce ? list : list.filter((p) => !p.fecha || p.fecha === fechaCruce);

  const agriDay = filterDay(agri);
  const molDay = filterDay(mol);
  const almDay = filterDay(alm);
  const jarDay = filterDay(jar);

  const agriMap = indexByKey(agriDay);
  const molMap = indexByKey(molDay);
  const almMap = indexByKey(almDay);
  const jarMap = indexByKey(jarDay);

  const isEmpleado = (dni) => dni && empleadosDnis.has(String(dni));

  const agriHoy = (dni) =>
    dni && fechaCruce ? agriAll.get(`${dni}|${fechaCruce}`) : null;
  const agriAyer = (dni) =>
    dni && fechaAyer ? agriAll.get(`${dni}|${fechaAyer}`) : null;

  const enrich = (dni, fallback = {}) => {
    const aHoy = agriHoy(dni);
    const aPrev = agriAyer(dni);
    const a = aHoy || (dni ? agriByDni.get(dni) : null);
    const m = dni ? molByDni.get(dni) : null;
    const l = dni ? almByDni.get(dni) : null;
    const j = dni ? jarByDni.get(dni) : null;
    const nombre =
      (aHoy?.trabajador && !/^\d+$/.test(aHoy.trabajador) ? aHoy.trabajador : null) ||
      (a?.trabajador && !/^\d+$/.test(a.trabajador) ? a.trabajador : null) ||
      (m?.trabajador && !/^\d+$/.test(m.trabajador) ? m.trabajador : null) ||
      l?.trabajador ||
      j?.trabajador ||
      fallback.trabajador ||
      "—";
    const actividad =
      (aHoy?.actividad && String(aHoy.actividad).trim()) ||
      (aPrev?.actividad && String(aPrev.actividad).trim()) ||
      (fallback.actividad && String(fallback.actividad).trim()) ||
      "—";
    // Staff / empleados del listado: no van como obrero de campo
    if (isEmpleado(dni)) {
      return {
        trabajador: nombre,
        supervisor: "EMPLEADO",
        fundo: "LICAPA",
        actividad
      };
    }
    // Supervisor / fundo / actividad: hoy → si falta, tareo de ayer
    const supervisor =
      (validSupName(aHoy?.supervisor) ? aHoy.supervisor : null) ||
      (validSupName(aPrev?.supervisor) ? aPrev.supervisor : null) ||
      (validSupName(fallback.supervisor) ? fallback.supervisor : null) ||
      "—";
    const fundo =
      (aHoy?.fundo && String(aHoy.fundo).trim()) ||
      (aPrev?.fundo && String(aPrev.fundo).trim()) ||
      (fallback.fundo && String(fallback.fundo).trim()) ||
      "—";
    return { trabajador: nombre, supervisor, fundo, actividad };
  };

  const inconsistencias = [];
  const observaciones = [];
  const seen = new Set();

  const push = (list, item) => {
    const id = `${item.dni || ""}|${item.fecha || "?"}|${item.detalle}|${item.tipo}`;
    if (seen.has(id)) return;
    seen.add(id);
    const extra = enrich(item.dni, item);
    // Horarios solo del día verificado (08); ayer no se muestra en Agri/Mol
    const dayFecha = item.fecha && item.fecha !== "—" ? item.fecha : fechaCruce;
    const agriP =
      item.dni && dayFecha ? agriMap.get(`${item.dni}|${dayFecha}`) : null;
    const molP =
      item.dni && dayFecha ? molMap.get(`${item.dni}|${dayFecha}`) : null;
    const clocks = clocksRow(agriP, molP);
    list.push({
      ...item,
      trabajador: extra.trabajador,
      supervisor: extra.supervisor,
      fundo: extra.fundo,
      actividad: extra.actividad,
      horaTotal: clocks.horaTotal || item.horaTotal || "—",
      ...clocks
    });
  };

  [...agriDay, ...molDay, ...almDay, ...jarDay].forEach((p) => {
    if (!p.dniInvalido) return;
    push(inconsistencias, {
      dni: p.dniRaw || "—",
      trabajador: p.trabajador || "—",
      supervisor: p.supervisor || "—",
      fundo: p.fundo || "—",
      fecha: p.fecha || fechaCruce || "—",
      base: p.base,
      detalle: "DNI inválido (debe tener 8 dígitos)",
      tipo: "dni"
    });
  });

  // FUNDAMENTAL: Molinete con inicio/entrada y SIN Agri Tracer
  molMap.forEach((p, key) => {
    if (!p.dni) return;
    if (agriMap.has(key)) return;
    const inAgriAny = [...agriAll.keys()].some((k) => k.startsWith(`${p.dni}|`));
    const molIni =
      p.horaEntradaMin != null
        ? formatMinutesClock(p.horaEntradaMin)
        : p.horaEntradaTexto || "—";
    const molFin =
      p.horaSalidaMin != null
        ? formatMinutesClock(p.horaSalidaMin)
        : p.horaSalidaTexto || "—";
    push(inconsistencias, {
      dni: p.dni,
      trabajador: p.trabajador || "—",
      fecha: p.fecha || fechaCruce || "—",
      base: "CAS",
      detalle: inAgriAny
        ? `CAS ini ${molIni} · fecha no coincide en Agri`
        : `CAS ini ${molIni} · sin tareo Agri`,
      tipo: "molinete-sin-agri"
    });
  });

  agriMap.forEach((p, key) => {
    if (!p.dni) return;
    if (!molMap.has(key)) {
      push(inconsistencias, {
        dni: p.dni,
        trabajador: p.trabajador || "—",
        supervisor: p.supervisor || "—",
        fundo: p.fundo || "—",
        fecha: p.fecha || fechaCruce || "—",
        base: "Agri Tracer",
        detalle: "Agri sin CAS",
        tipo: "agri-sin-molinete"
      });
    }
  });

  jarMap.forEach((p, key) => {
    if (!p.dni) return;
    if (!agriMap.has(key) && !agriAll.has(key)) {
      const inAgriDni = [...agriAll.keys()].some((k) => k.startsWith(`${p.dni}|`));
      push(inconsistencias, {
        dni: p.dni,
        trabajador: p.trabajador || "—",
        fecha: p.fecha || fechaCruce || "—",
        base: "Jarras",
        detalle: inAgriDni
          ? "Tiene jarras y no está tareado en Agri Tracer esa fecha"
          : "Tiene jarras y no está tareado en Agri Tracer",
        tipo: "jarras"
      });
    }
  });

  almMap.forEach((p) => {
    if (!p.dni) return;
    const agriKey = `${p.dni}|${p.fecha || fechaCruce || ""}`;
    const ok =
      agriMap.has(agriKey) ||
      agriAll.has(agriKey) ||
      [...agriMap.keys()].some((k) => k.startsWith(`${p.dni}|`));
    if (!ok) {
      push(inconsistencias, {
        dni: p.dni,
        trabajador: p.trabajador || "—",
        fecha: p.fecha || fechaCruce || "—",
        base: "Almuerzo",
        detalle: "Pidió almuerzo y no está tareado en Agri Tracer",
        tipo: "almuerzo"
      });
    }
  });

  // Observaciones: horario Agri↔Molinete + turnos Agri (06:30/07:30 + 13:00→18:06 = 9.6)
  agriMap.forEach((p, key) => {
    if (!p.dni) return;
    const molP = molMap.get(key);
    if (!molP) return;
    const { avisos: avisosMol } = checkHorarioAgriMolinete(p, molP);
    const avisosAgri = checkAgriTurnosDia(p);
    const avisos = [...avisosMol, ...avisosAgri];
    if (!avisos.length) return;
    push(observaciones, {
      dni: p.dni,
      trabajador: p.trabajador || "—",
      supervisor: p.supervisor || "—",
      fundo: p.fundo || "—",
      fecha: p.fecha || fechaCruce || "—",
      base: "Horario",
      detalle: avisos.join(" · "),
      tipo: "horario",
      horaTotal: p.horaTotal || formatHoraTotal(p.horaTotalNum)
    });
  });

  const badKeys = new Set(
    inconsistencias
      .filter((i) => i.dni && i.dni !== "—")
      .map((i) => `${i.dni}|${i.fecha}`)
  );

  const conformes = [];
  agriMap.forEach((p, key) => {
    if (!p.dni) return;
    const molP = molMap.get(key);
    if (!molP) return;
    if (badKeys.has(key)) return;
    const { ok: okMol } = checkHorarioAgriMolinete(p, molP);
    const avisosAgri = checkAgriTurnosDia(p);
    const ok = okMol && !avisosAgri.length;
    const clocks = clocksRow(p, molP);
    const extra = enrich(p.dni, p);
    conformes.push({
      dni: p.dni,
      trabajador: extra.trabajador,
      supervisor: extra.supervisor,
      fundo: extra.fundo,
      actividad: extra.actividad,
      fecha: p.fecha || fechaCruce || "—",
      base: "Agri · CAS",
      detalle: ok
        ? "Conforme Agri ↔ CAS"
        : "Conforme; revisar horario",
      tipo: ok ? "ok" : "ok-obs",
      ...clocks
    });
  });

  const fundosSet = new Set(agriDay.map((p) => p.fundo).filter(Boolean));
  if ([...empleadosDnis].some((d) => agriByDni.has(d) || molByDni.has(d))) {
    fundosSet.add("LICAPA");
  }
  const fundos = [...fundosSet].sort((a, b) => a.localeCompare(b, "es"));
  const actividadesSet = new Set(
    [...agriDay, ...agri.filter((p) => p.fecha === fechaAyer)]
      .map((p) => p.actividad)
      .filter(Boolean)
  );
  const actividades = [...actividadesSet].sort((a, b) => a.localeCompare(b, "es"));

  const byRow = (a, b) =>
    String(a.fundo || "").localeCompare(String(b.fundo || ""), "es") ||
    String(a.actividad || "").localeCompare(String(b.actividad || ""), "es") ||
    String(a.supervisor || "").localeCompare(String(b.supervisor || ""), "es") ||
    String(a.trabajador || "").localeCompare(String(b.trabajador || ""), "es") ||
    String(a.dni || "").localeCompare(String(b.dni || ""));

  inconsistencias.sort((a, b) => {
    const rank = (t) => (t === "molinete-sin-agri" ? 0 : t === "agri-sin-molinete" ? 1 : 2);
    return rank(a.tipo) - rank(b.tipo) || byRow(a, b);
  });
  observaciones.sort(byRow);
  conformes.sort(byRow);

  const molSinAgri = inconsistencias.filter((i) => i.tipo === "molinete-sin-agri");
  // Otros errores = todo menos “Molinete con marcaje y sin tareo Agri”
  const otrosErrores = inconsistencias.filter((i) => i.tipo !== "molinete-sin-agri");

  return {
    fechaCruce,
    fechaAyer,
    fundos,
    actividades,
    counts: {
      agri: agriDay.filter((p) => p.dni).length || agriMap.size,
      molinete: molDay.filter((p) => p.dni).length || molMap.size,
      almuerzo: almDay.filter((p) => p.dni).length,
      jarras: jarDay.filter((p) => p.dni).length,
      molineteSinAgri: molSinAgri.length,
      otrosErrores: otrosErrores.length
    },
    conformes,
    inconsistencias,
    observaciones,
    molineteSinAgri: molSinAgri,
    otrosErrores,
    totalConformes: conformes.length,
    totalInconsistencias: inconsistencias.length,
    totalOtrosErrores: otrosErrores.length,
    totalObservaciones: observaciones.length,
    totalMolineteSinAgri: molSinAgri.length
  };
}
