/**
 * Cruce: Asistencia App (Detalle) + CAS + Almuerzo + Jarras.
 * DNI (8) + Fecha. Asistencia es la base central (como era Agri).
 *
 * Horario App ↔ CAS (±20 min):
 * - Entrada: CAS ≤ App
 * - Salida: CAS ≥ App (ej. App 18:06 → CAS 18:06–18:26)
 */

import {
  formatMinutesClock,
  formatHoraTotal,
  HORA_TOTAL_BASE,
  normalizeAreaGrupo,
  AREAS_ASISTENCIA
} from "./verificacion-parser.js?v=20261209miss1";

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
      avisos.push(`Ini ${formatMinutesClock(first.ini)}`);
    }
    if (!am && turns.some((t) => t.ini < 12 * 60)) {
      avisos.push("Mañana ≠ 06:30/07:30→12:00");
    }
    if (turns.some((t) => t.ini >= 12 * 60) && !pm) {
      avisos.push("Tarde ≠ 13:00→18:06");
    }
  }

  const total = agriP.horaTotalNum;
  if (total != null && Number.isFinite(total)) {
    if (Math.abs(total - HORA_TOTAL_BASE) <= 0.05) {
      agriP.horaTotal = "9.6";
      agriP.horaTotalNum = HORA_TOTAL_BASE;
    } else if (am && pm && Math.abs(total - HORA_TOTAL_BASE) > 0.15) {
      avisos.push(`Total ${formatHoraTotal(total)} ≠ 9.6`);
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

  // Vacío / ± ±20 min — textos cortos para captura
  if (mIni == null) avisos.push("CAS sin entrada");
  if (mFin == null) avisos.push("CAS sin salida");
  if (aIni == null) avisos.push("Asistencia sin inicio");
  if (aFin == null) avisos.push("Asistencia sin fin");

  if (aIni != null && mIni != null) {
    const gap = aIni - mIni;
    if (gap < 0) {
      avisos.push(`Ini Asis. ${formatMinutesClock(aIni)} < CAS ${formatMinutesClock(mIni)}`);
    } else if (gap > TOL_MIN) {
      avisos.push(`Ini +${gap} min`);
    }
  }

  if (aFin != null && mFin != null) {
    const gap = mFin - aFin;
    if (gap < 0) {
      avisos.push(`Fin CAS ${formatMinutesClock(mFin)} < Asis. ${formatMinutesClock(aFin)}`);
    } else if (gap > TOL_MIN) {
      avisos.push(`Fin +${gap} min`);
    }
  }

  return { ok: avisos.length === 0, avisos };
}

/**
 * @param {{ agri, molinete, almuerzo?, jarras?, horas? }} parsed
 *        horas = Reporte de Horas (ayer+hoy) solo para ubicar supervisor/fundo/actividad
 * @param {{ empleadosDnis?: Set<string>|string[], empleadosByDni?: Map<string, {nombre?: string, cargo?: string, area?: string}> }} [options]
 *        Empleados (staff): Supervisor = EMPLEADO · Fundo = LICAPA
 */
export function runCruce(parsed, options = {}) {
  const agri = parsed.agri?.people || [];
  const mol = parsed.molinete?.people || [];
  const alm = parsed.almuerzo?.people || [];
  const jar = parsed.jarras?.people || [];
  const horas = parsed.horas?.people || [];
  const empleadosDnis =
    options.empleadosDnis instanceof Set
      ? options.empleadosDnis
      : new Set(
          (options.empleadosDnis || [])
            .map((d) => String(d || "").replace(/\D/g, ""))
            .filter((d) => d.length === 8)
        );
  const empleadosByDni =
    options.empleadosByDni instanceof Map
      ? options.empleadosByDni
      : new Map(Object.entries(options.empleadosByDni || {}));
  const catNombre = (dni) => {
    const p = empleadosByDni.get(String(dni || ""));
    return p?.nombre && !/^\d+$/.test(p.nombre) ? p.nombre : "";
  };
  const catArea = (dni) => {
    const p = empleadosByDni.get(String(dni || ""));
    return p?.area ? String(p.area).trim() : "";
  };

  const fechaCruce = pickFechaCruce(parsed);
  const fechaAyer = fechaCruce ? prevFecha(fechaCruce) : null;
  const agriAll = indexByKey(agri);
  const horasAll = indexByKey(horas);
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
  const horasHoy = (dni) =>
    dni && fechaCruce ? horasAll.get(`${dni}|${fechaCruce}`) : null;
  const horasAyer = (dni) =>
    dni && fechaAyer ? horasAll.get(`${dni}|${fechaAyer}`) : null;

  const enrich = (dni, fallback = {}) => {
    const aHoy = agriHoy(dni);
    const aPrev = agriAyer(dni);
    const hHoy = horasHoy(dni);
    const hPrev = horasAyer(dni);
    const a = aHoy || (dni ? agriByDni.get(dni) : null);
    const m = dni ? molByDni.get(dni) : null;
    const l = dni ? almByDni.get(dni) : null;
    const j = dni ? jarByDni.get(dni) : null;
    const nombre =
      catNombre(dni) ||
      (aHoy?.trabajador && !/^\d+$/.test(aHoy.trabajador) ? aHoy.trabajador : null) ||
      (a?.trabajador && !/^\d+$/.test(a.trabajador) ? a.trabajador : null) ||
      (hHoy?.trabajador && !/^\d+$/.test(hHoy.trabajador) ? hHoy.trabajador : null) ||
      (hPrev?.trabajador && !/^\d+$/.test(hPrev.trabajador) ? hPrev.trabajador : null) ||
      (m?.trabajador && !/^\d+$/.test(m.trabajador) ? m.trabajador : null) ||
      l?.trabajador ||
      j?.trabajador ||
      fallback.trabajador ||
      "—";
    const actividad =
      (aHoy?.actividad && String(aHoy.actividad).trim()) ||
      (hHoy?.actividad && String(hHoy.actividad).trim()) ||
      (aPrev?.actividad && String(aPrev.actividad).trim()) ||
      (hPrev?.actividad && String(hPrev.actividad).trim()) ||
      (fallback.actividad && String(fallback.actividad).trim()) ||
      "—";
    const areaRaw =
      normalizeAreaGrupo(aHoy?.grupo || aHoy?.area || "") ||
      normalizeAreaGrupo(aPrev?.grupo || aPrev?.area || "") ||
      normalizeAreaGrupo(hHoy?.grupo || hHoy?.area || "") ||
      normalizeAreaGrupo(hPrev?.grupo || hPrev?.area || "") ||
      normalizeAreaGrupo(fallback.grupo || fallback.area || "") ||
      catArea(dni);
    const area = areaRaw || "—";
    // Staff / empleados del listado: no van como obrero de campo
    if (isEmpleado(dni)) {
      return {
        trabajador: catNombre(dni) || nombre,
        supervisor: "EMPLEADO",
        fundo: "LICAPA",
        actividad,
        area: catArea(dni) || area,
        ayerHint: null
      };
    }
    // Supervisor / fundo: Asistencia hoy → Horas hoy → Asistencia ayer → Horas ayer
    const supervisor =
      (validSupName(aHoy?.supervisor) ? aHoy.supervisor : null) ||
      (validSupName(hHoy?.supervisor) ? hHoy.supervisor : null) ||
      (validSupName(aPrev?.supervisor) ? aPrev.supervisor : null) ||
      (validSupName(hPrev?.supervisor) ? hPrev.supervisor : null) ||
      (validSupName(fallback.supervisor) ? fallback.supervisor : null) ||
      "—";
    const fundoRaw =
      (aHoy?.fundo && String(aHoy.fundo).trim()) ||
      (hHoy?.fundo && String(hHoy.fundo).trim()) ||
      (aPrev?.fundo && String(aPrev.fundo).trim()) ||
      (hPrev?.fundo && String(hPrev.fundo).trim()) ||
      (fallback.fundo && String(fallback.fundo).trim()) ||
      "";
    const fundo =
      fundoRaw && fundoRaw !== "—" && fundoRaw !== "-" ? fundoRaw : "—";
    const ayerSrc = aPrev || hPrev;
    const ayerHint = ayerSrc
      ? [
          ayerSrc.supervisor && validSupName(ayerSrc.supervisor) ? ayerSrc.supervisor : null,
          ayerSrc.fundo || null,
          ayerSrc.actividad || null
        ]
          .filter(Boolean)
          .join(" · ")
      : null;
    return { trabajador: nombre, supervisor, fundo, actividad, area, ayerHint };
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
      area: extra.area,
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
      detalle: "DNI inválido",
      tipo: "dni"
    });
  });

  // CAS con marcaje y SIN tareo (NO incluye empleados del listado 35)
  molMap.forEach((p, key) => {
    if (!p.dni) return;
    if (isEmpleado(p.dni)) return;
    if (agriMap.has(key)) return;
    const inAsistAny = [...agriAll.keys()].some((k) => k.startsWith(`${p.dni}|`));
    const molIni =
      p.horaEntradaMin != null
        ? formatMinutesClock(p.horaEntradaMin)
        : p.horaEntradaTexto || "—";
    const extraPre = enrich(p.dni, p);
    let detalle = inAsistAny ? `CAS ${molIni} · fecha ≠` : `CAS ${molIni} · sin tareo`;
    if (extraPre.ayerHint) detalle += ` · ayer ${extraPre.ayerHint}`;
    push(inconsistencias, {
      dni: p.dni,
      trabajador: p.trabajador || "—",
      fecha: p.fecha || fechaCruce || "—",
      base: "CAS",
      detalle,
      tipo: "molinete-sin-agri"
    });
  });

  // Tareo sin CAS (obreros; empleados van a su pestaña)
  agriMap.forEach((p, key) => {
    if (!p.dni) return;
    if (isEmpleado(p.dni)) return;
    if (!molMap.has(key)) {
      push(inconsistencias, {
        dni: p.dni,
        trabajador: p.trabajador || "—",
        supervisor: p.supervisor || "—",
        fundo: p.fundo || "—",
        fecha: p.fecha || fechaCruce || "—",
        base: "Tareo",
        detalle: "Tareo sin CAS",
        tipo: "agri-sin-molinete"
      });
    }
  });

  // Empleados (35): arriba los que marcaron CAS · abajo los que NO marcaron CAS
  empleadosDnis.forEach((dni) => {
    if (!dni || !fechaCruce) return;
    const key = `${dni}|${fechaCruce}`;
    const molP = molMap.get(key);
    const agriP = agriMap.get(key);
    const h = horasHoy(dni) || horasAyer(dni);
    const nombreEmp =
      catNombre(dni) ||
      molP?.trabajador ||
      agriP?.trabajador ||
      h?.trabajador ||
      "—";
    if (molP) {
      const molIni =
        molP.horaEntradaMin != null
          ? formatMinutesClock(molP.horaEntradaMin)
          : molP.horaEntradaTexto || "—";
      const molFin =
        molP.horaSalidaMin != null
          ? formatMinutesClock(molP.horaSalidaMin)
          : molP.horaSalidaTexto || "—";
      push(inconsistencias, {
        dni,
        trabajador: nombreEmp,
        fecha: fechaCruce,
        base: "Empleado",
        detalle: `Marcó CAS · ${molIni}–${molFin}`,
        tipo: "empleado-marco-cas"
      });
      return;
    }
    push(inconsistencias, {
      dni,
      trabajador: nombreEmp,
      fecha: fechaCruce,
      base: "Empleado",
      detalle: agriP ? "No marcó CAS · sí tareo" : "No marcó CAS",
      tipo: "empleado-sin-cas"
    });
  });

  // Jarras: cruce vs Asistencia (día)
  jarMap.forEach((p, key) => {
    if (!p.dni) return;
    const inAsist =
      agriMap.has(key) ||
      agriAll.has(key) ||
      [...agriMap.keys()].some((k) => k.startsWith(`${p.dni}|`));
    if (!inAsist) {
      push(inconsistencias, {
        dni: p.dni,
        trabajador: p.trabajador || "—",
        fecha: p.fecha || fechaCruce || "—",
        base: "Jarras",
        detalle: "Jarras sin tareo / Asistencia",
        tipo: "jarras"
      });
    }
  });

  // Almuerzo: cruce vs Asistencia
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
        detalle: "Almuerzo sin tareo / Asistencia",
        tipo: "almuerzo"
      });
    }
  });

  // Observaciones App ↔ CAS (±20 min)
  agriMap.forEach((p, key) => {
    if (!p.dni) return;
    const molP = molMap.get(key);
    if (!molP) return;
    const { avisos: avisosMol } = checkHorarioAgriMolinete(p, molP);
    const avisosAgri = checkAgriTurnosDia(p);
    const avisos = [...avisosMol, ...avisosAgri].slice(0, 2);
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
      area: extra.area,
      fecha: p.fecha || fechaCruce || "—",
      base: "Asistencia · CAS",
      detalle: ok ? "OK" : "OK · obs.",
      tipo: ok ? "ok" : "ok-obs",
      ...clocks
    });
  });

  const cleanFundo = (f) => {
    const s = String(f || "").trim();
    if (!s || s === "—" || s === "-" || s === "–") return "";
    return s;
  };
  const fundosSet = new Set();
  agriDay.forEach((p) => {
    const f = cleanFundo(p.fundo);
    if (f) fundosSet.add(f);
  });
  if ([...empleadosDnis].some((d) => agriByDni.has(d) || molByDni.has(d))) {
    fundosSet.add("LICAPA");
  }
  [...horas, ...inconsistencias, ...observaciones].forEach((p) => {
    const f = cleanFundo(p.fundo);
    if (f) fundosSet.add(f);
  });
  const fundos = [...fundosSet].sort((a, b) => a.localeCompare(b, "es"));
  const actividadesSet = new Set(
    [...agriDay, ...agri.filter((p) => p.fecha === fechaAyer), ...horas]
      .map((p) => p.actividad)
      .filter((a) => a && String(a).trim() && String(a).trim() !== "—")
  );
  const actividades = [...actividadesSet].sort((a, b) => a.localeCompare(b, "es"));
  // Área: Asistencia GRUPO + Reporte de Horas (Código Grupo), solo cortas
  const areasSet = new Set();
  [...agri, ...horas].forEach((p) => {
    const a = normalizeAreaGrupo(p.grupo || p.area || "");
    if (a && AREAS_ASISTENCIA.includes(a)) areasSet.add(a);
  });
  const areas = AREAS_ASISTENCIA.filter((a) => areasSet.has(a));
  // Supervisor filtro: solo los que aparecen en errores / observaciones (no todos)
  const supervisoresSet = new Set();
  [...inconsistencias, ...observaciones].forEach((p) => {
    const s = String(p.supervisor || "").trim();
    if (!s || s === "—" || s === "-" || s.toUpperCase() === "EMPLEADO") return;
    supervisoresSet.add(s);
  });
  const supervisores = [...supervisoresSet].sort((a, b) => a.localeCompare(b, "es"));

  const byRow = (a, b) =>
    String(a.area || "").localeCompare(String(b.area || ""), "es") ||
    String(a.fundo || "").localeCompare(String(b.fundo || ""), "es") ||
    String(a.actividad || "").localeCompare(String(b.actividad || ""), "es") ||
    String(a.supervisor || "").localeCompare(String(b.supervisor || ""), "es") ||
    String(a.trabajador || "").localeCompare(String(b.trabajador || ""), "es") ||
    String(a.dni || "").localeCompare(String(b.dni || ""));

  inconsistencias.sort((a, b) => {
    const rank = (t) =>
      t === "molinete-sin-agri"
        ? 0
        : t === "empleado-marco-cas"
          ? 1
          : t === "empleado-sin-cas"
            ? 2
            : t === "agri-sin-molinete"
              ? 3
              : t === "jarras" || t === "almuerzo"
                ? 4
                : 5;
    return rank(a.tipo) - rank(b.tipo) || byRow(a, b);
  });
  observaciones.sort(byRow);
  conformes.sort(byRow);

  const molSinAgri = inconsistencias.filter((i) => i.tipo === "molinete-sin-agri");
  // Empleados: ARRIBA marcaron CAS · ABAJO no marcaron CAS
  const empleadosSinCas = inconsistencias
    .filter((i) => i.tipo === "empleado-marco-cas" || i.tipo === "empleado-sin-cas")
    .sort((a, b) => {
      const ra = a.tipo === "empleado-marco-cas" ? 0 : 1;
      const rb = b.tipo === "empleado-marco-cas" ? 0 : 1;
      return ra - rb || byRow(a, b);
    });
  // Un solo bloque: Jarras + Almuerzo
  const verificacionExtra = inconsistencias.filter(
    (i) => i.tipo === "jarras" || i.tipo === "almuerzo"
  );
  const otrosErrores = inconsistencias.filter(
    (i) => i.tipo === "agri-sin-molinete" || i.tipo === "dni"
  );

  return {
    fechaCruce,
    fechaAyer,
    fundos,
    actividades,
    areas,
    supervisores,
    counts: {
      agri: agriDay.filter((p) => p.dni).length || agriMap.size,
      molinete: molDay.filter((p) => p.dni).length || molMap.size,
      almuerzo: almDay.filter((p) => p.dni).length,
      jarras: jarDay.filter((p) => p.dni).length,
      molineteSinAgri: molSinAgri.length,
      empleadosSinCas: empleadosSinCas.length,
      verificacionExtra: verificacionExtra.length,
      otrosErrores: otrosErrores.length
    },
    conformes,
    inconsistencias,
    observaciones,
    molineteSinAgri: molSinAgri,
    empleadosSinCas,
    verificacionExtra,
    otrosErrores,
    totalConformes: conformes.length,
    totalInconsistencias: inconsistencias.length,
    totalOtrosErrores: otrosErrores.length,
    totalObservaciones: observaciones.length,
    totalMolineteSinAgri: molSinAgri.length,
    totalEmpleadosSinCas: empleadosSinCas.length,
    totalVerificacionExtra: verificacionExtra.length
  };
}
