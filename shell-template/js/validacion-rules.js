/** Motor de reglas: valida suma del día (turnos) solo en COSTO DE COSECHA. */

import { HOUR_BASE, HOURS_LABEL, classifyDayHours, isNombreTrabajadorVacio } from "./excel-parser.js?v=20261217focus1";
import {
  countSupervisoresCosto,
  isSupervisorSoloHorasEquipo,
  isActividadCosechaKpi,
  isActividadScanerKpi,
  isActividadSupervisorCosechaKpi,
  normNombreKpi
} from "./validacion-kpi.js?v=20261206sup1";
import {
  getHorariosCosecha,
  isActividadHorarioNuevo,
  shouldValidateClockHorario
} from "./horarios-cosecha.js?v=20261217focus1";

/**
 * Horarios COSTO DE COSECHA (ver horarios-cosecha.js):
 * - Entrada 07:30→12:00 / 13:00→18:06
 * - Extras de salida: +0.5 / +1 / +1.5 h (18:36 / 19:06 / 19:36)
 */
const REST_GAP_MIN = 60;

function sameTurn(a, b) {
  if (!a || !b) return false;
  if (a.horaInicioMin != null && b.horaInicioMin != null) return a.horaInicioMin === b.horaInicioMin;
  if (a.horaInicioKey && b.horaInicioKey) return a.horaInicioKey === b.horaInicioKey;
  return a.horaInicioTexto === b.horaInicioTexto;
}

/** Texto corto con lo que puso la persona: "06:30 → 13:00". */
function horarioPuesto(row) {
  const ini = row?.horaInicioTexto || "—";
  const fin = row?.horaFinTexto || "—";
  const h = row?.horasTurno;
  const horas =
    h != null && Number.isFinite(Number(h))
      ? ` (${String(Math.round(Number(h) * 1e3) / 1e3)} h)`
      : "";
  return `${ini} → ${fin}${horas}`;
}

/** Turno noche: inicia ≥ 17:00 o algún bloque cruza medianoche (ej. 23:00→04:36). */
function esTurnoNocheRows(rows) {
  const list = (rows || []).filter((r) => r && r.horaInicioMin != null);
  if (!list.length) return false;
  const firstIni = Math.min(...list.map((r) => Number(r.horaInicioMin)));
  if (Number.isFinite(firstIni) && firstIni >= 17 * 60) return true;
  return list.some(
    (r) =>
      r.horaFinMin != null &&
      Number.isFinite(Number(r.horaFinMin)) &&
      Number(r.horaFinMin) < Number(r.horaInicioMin)
  );
}

/** Fecha texto DD/MM/YYYY → serial Excel (día). */
function fechaTextoToSerial(fecha) {
  const m = String(fecha || "")
    .trim()
    .match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})$/);
  if (!m) return null;
  let y = Number(m[3]);
  if (y < 100) y += 2000;
  const utc = Date.UTC(y, Number(m[2]) - 1, Number(m[1]));
  const epoch = Date.UTC(1899, 11, 30);
  const serial = Math.floor((utc - epoch) / 86400000);
  return Number.isFinite(serial) ? serial : null;
}

function resolveDaySerial(row) {
  if (row?.fechaSerial != null && Number.isFinite(Number(row.fechaSerial))) {
    return Math.floor(Number(row.fechaSerial));
  }
  return fechaTextoToSerial(row?.fecha);
}

function normalizeText(value) {
  return String(value ?? "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase()
    .trim();
}

function rowTextBlob(row) {
  return [
    row.documento,
    row.trabajador,
    row.supervisor,
    row.fundo,
    row.macroPartida,
    row.variedad,
    row.tipo,
    row.estado,
    row.sessionTipo,
    row.sessionVariedad,
    row.horasTurno,
    row.totalDia,
    ...Object.values(row.hoursByDay || {})
  ]
    .map((v) => String(v ?? ""))
    .join(" | ");
}

function detectTipoBucket(row) {
  const blob = `${row.tipo} ${row.sessionTipo} ${row.macroPartida} ${row.fundo} ${row.variedad} ${row.sessionVariedad}`.toLowerCase();
  if (blob.includes("china")) return "china";
  if (blob.includes("convencional") || blob.includes("conv")) return "convencional";
  return row.sessionTipo || "";
}

function cleanCeco(value) {
  return String(value ?? "")
    .replace(/\u00a0/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function dayGroupKey(row) {
  if (row.fecha) return `${row.documento}|${row.fecha}|${row.macroPartida || ""}`;
  if (row.fechaSerial != null) {
    return `${row.documento}|serial-${row.fechaSerial}|${row.macroPartida || ""}`;
  }
  const clock = row.horaInicioTexto || row.horaInicioKey || `row-${row.excelRow || row.rowIndex}`;
  return `${row.documento}|sin-fecha|${clock}|${row.macroPartida || ""}`;
}

export function validateDataset(parsed) {
  const rows = (parsed.rows || []).map((row) => ({ ...row, flags: [], dayFlags: {} }));

  const findings = {
    overHours: [],
    overBase: [],
    posibleSalida: [],
    nonCosecha: [],
    duplicates: [],
    naFails: [],
    cesados: [],
    minoritaria: [],
    horario: [],
    cruceHoras: [],
    cecoVacio: [],
    documentoVacio: [],
    trabajadorVacio: [],
    actividadNoPermitida: [],
    equipoIncompleto: [],
    supervisorAlerts: []
  };

  // Turno duplicado: mismo DNI + fecha + misma HORA DE INICIO programada (HH:MM).
  // Mañana 07:30 y tarde 13:00 son 2 turnos normales, no duplicado.
  // No usar Hora Inicio Real (el Excel copia el reloj en filas Copia=Si).
  const byShift = new Map();
  rows.forEach((row) => {
    if (!row.documento) return;
    const ini = String(row.horaInicioTexto || "").trim();
    if (!ini) return;
    const shiftKey = `${row.documento}|${row.fecha || ""}|${ini}`;
    if (!byShift.has(shiftKey)) byShift.set(shiftKey, []);
    byShift.get(shiftKey).push(row);
  });
  byShift.forEach((group) => {
    if (group.length <= 1) return;
    group.forEach((row, idx) => {
      if (!row.flags.includes("duplicado")) row.flags.push("duplicado");
      if (!row.flags.includes("rojo")) row.flags.push("rojo");
      row.status = "rojo";
      const excelRef = row.excelRow ? ` fila Excel ${row.excelRow}` : "";
      row.tipDuplicado = `Error · duplicado ${idx + 1} de ${group.length}${excelRef}: mismo DNI + fecha + hora inicio ${
        row.horaInicioTexto || ""
      }. Fin: ${row.horaFinTexto || "—"}. Revisar registro doble.`;
    });
    findings.duplicates.push({
      documento: group[0].documento,
      count: group.length,
      trabajadores: [...new Set(group.map((r) => r.trabajador).filter(Boolean))],
      fecha: group[0].fecha || "",
      horaInicio: group[0].horaInicioTexto || "",
      horasFin: group.map((r) => r.horaFinTexto).filter(Boolean),
      excelRows: group.map((r) => r.excelRow).filter(Boolean),
      macroPartida: group[0].macroPartida || "",
      supervisor: group[0].supervisor,
      fundo: group[0].fundo || "",
      rowIndex: group[0].rowIndex
    });
  });

  // Validación de horas por DÍA (suma de turnos) — TODAS las actividades
  // (COSECHA, SANIDAD, CALIDAD, PRE MEZCLA, etc.): < 9.6 = posible pase / salida.
  const dayGroups = new Map();
  rows.forEach((row) => {
    const key = dayGroupKey(row);
    if (!dayGroups.has(key)) dayGroups.set(key, []);
    dayGroups.get(key).push(row);
  });

  dayGroups.forEach((group) => {
    const total =
      group[0].totalDia != null
        ? Number(group[0].totalDia)
        : Math.round(group.reduce((s, r) => s + (Number(r.horasTurno) || 0), 0) * 1e6) / 1e6;

    const sample = group[0];
    const classified = classifyDayHours(total);

    if (classified.flag === "na") {
      group.forEach((row) => {
        row.dayFlags[HOURS_LABEL] = "na";
        if (!row.flags.includes("na")) row.flags.push("na");
        row.tipHoras = classified.tip;
      });
      findings.naFails.push({
        field: "horas:total_dia",
        documento: sample.documento,
        trabajador: sample.trabajador,
        supervisor: sample.supervisor,
        macroPartida: sample.macroPartida,
        group: sample.supervisor || sample.macroPartida || "Sin grupo",
        rowIndex: sample.rowIndex
      });
      return;
    }

    const rounded = Math.round(Number(total) * 1e6) / 1e6;

    if (classified.flag === "rojo") {
      group.forEach((row) => {
        row.dayFlags[HOURS_LABEL] = "rojo";
        if (!row.flags.includes("rojo")) row.flags.push("rojo");
        row.totalDia = rounded;
        row.sumaHorasPago = rounded;
        row.horas = rounded;
        row.hoursByDay = { [HOURS_LABEL]: rounded };
        row.tipHoras = classified.tip;
      });
      findings.overHours.push({
        documento: sample.documento,
        trabajador: sample.trabajador,
        supervisor: sample.supervisor,
        macroPartida: sample.macroPartida,
        day: HOURS_LABEL,
        hours: rounded,
        reason: rounded > 12 ? "sobre_12" : "no_exacto",
        rowIndex: sample.rowIndex
      });
      return;
    }

    group.forEach((row) => {
      row.totalDia = rounded;
      row.sumaHorasPago = rounded;
      row.horas = rounded;
      if (row.costoCosecha != null) row.costoCosecha = rounded;
      row.hoursByDay = { [HOURS_LABEL]: rounded };
      row.dayFlags[HOURS_LABEL] = classified.flag;
      row.tipHoras = classified.tip;
      if (classified.flag === "ok") return;
      if (classified.flag === "posible-salida") {
        if (!row.flags.includes("posible-salida")) row.flags.push("posible-salida");
        return;
      }
      if (!row.flags.includes("aviso")) row.flags.push("aviso");
    });

    if (classified.flag === "posible-salida") {
      findings.posibleSalida = findings.posibleSalida || [];
      findings.posibleSalida.push({
        documento: sample.documento,
        trabajador: sample.trabajador,
        supervisor: sample.supervisor,
        actividad: sample.actividad || "",
        day: HOURS_LABEL,
        hours: rounded,
        reason: "menor_9_6",
        rowIndex: sample.rowIndex
      });
      return;
    }

    if (classified.flag !== "ok") {
      findings.overBase.push({
        documento: sample.documento,
        trabajador: sample.trabajador,
        supervisor: sample.supervisor,
        day: HOURS_LABEL,
        hours: rounded,
        extra: rounded > HOUR_BASE ? "extra-hasta-12" : "",
        rowIndex: sample.rowIndex
      });
    }
  });

  // Horarios: COSTO DE COSECHA (07:30/18:06) · SANIDAD/PLANTACION (06:30/17:06)
  dayGroups.forEach((group) => {
    const sample0 = group[0];
    if (!shouldValidateClockHorario(sample0)) return;

    const ordered = group
      .slice()
      .sort((a, b) => (a.horaInicioMin ?? 9999) - (b.horaInicioMin ?? 9999));

    const uniqueStarts = [];
    const seenIni = new Set();
    ordered.forEach((row) => {
      const key = row.horaInicioMin ?? row.horaInicioTexto ?? row.horaInicioKey;
      if (key == null || key === "") return;
      const k = String(key);
      if (seenIni.has(k)) return;
      seenIni.add(k);
      uniqueStarts.push(row);
    });

    const first = uniqueStarts[0];
    const second = uniqueStarts[1];
    const cutCount = uniqueStarts.length;
    const sample = first || ordered[0];
    const hz = getHorariosCosecha({
      fundo: sample?.fundo,
      actividad: sample?.actividad,
      macroPartida: sample?.macroPartida
    });
    const hardProblems = [];
    const softProblems = [];

    ordered.forEach((row) => {
      row.dayFlags = row.dayFlags || {};
      row.dayFlags.horaInicio = "ok";
      row.dayFlags.horaFin = "ok";
      row.tipHoraInicio = "";
      row.tipHoraFin = "";
    });

    const markIni = (row, msg) => {
      row.dayFlags.horaInicio = "rojo";
      row.tipHoraInicio = msg;
      hardProblems.push(msg.replace(/^Error:\s*/i, ""));
    };
    const markFin = (row, msg) => {
      row.dayFlags.horaFin = "rojo";
      row.tipHoraFin = msg;
      hardProblems.push(msg.replace(/^Error:\s*/i, ""));
    };
    const markIniAviso = (row, msg) => {
      if (row.dayFlags.horaInicio === "rojo") return;
      row.dayFlags.horaInicio = "aviso";
      row.tipHoraInicio = msg;
      softProblems.push(msg.replace(/^Aviso:\s*/i, ""));
    };
    const markFinAviso = (row, msg) => {
      if (row.dayFlags.horaFin === "rojo") return;
      row.dayFlags.horaFin = "aviso";
      row.tipHoraFin = msg;
      softProblems.push(msg.replace(/^Aviso:\s*/i, ""));
    };

    const turnoNoche = esTurnoNocheRows(uniqueStarts);

    // Datos básicos en todos los turnos
    ordered.forEach((row) => {
      const ini = row.horaInicioMin;
      const fin = row.horaFinMin;
      if (ini == null) {
        markIni(row, "Falta hora de inicio.");
        return;
      }
      if (fin == null) {
        markFin(row, "Falta hora de fin.");
        return;
      }
      // Cruce de medianoche en turno noche (23:00→04:36) es válido
      if (fin <= ini) {
        if (turnoNoche || (ini >= 12 * 60 && fin < ini)) {
          row.turnoNoche = true;
          return;
        }
        markFin(row, `Fin inválido. Puso: ${horarioPuesto(row)}.`);
      }
    });

    // Turno noche: no exigir jornada diurna 07:30→18:06
    if (turnoNoche) {
      ordered.forEach((row) => {
        row.turnoNoche = true;
        if (row.dayFlags?.horaInicio === "ok" && row.dayFlags?.horaFin === "ok") {
          row.tipHoraInicio = row.tipHoraInicio || "";
          row.tipHoraFin = row.tipHoraFin || "";
        }
      });
    } else if (first && first.horaInicioMin != null && first.horaFinMin != null) {
      if (first.horaInicioMin !== hz.firstStartMin) {
        ordered.filter((r) => sameTurn(r, first)).forEach((r) => {
          markIni(r, `Debe iniciar ${hz.firstStartLabel}. Puso: ${horarioPuesto(r)}.`);
        });
      }

      if (cutCount === 1) {
        const fin = first.horaFinMin;
        if (fin === hz.firstEndMin) {
          // solo 1.er corte
        } else if (hz.directEndMins.has(fin)) {
          // directo OK
        } else {
          ordered.filter((r) => sameTurn(r, first)).forEach((r) => {
            markFin(
              r,
              `Horario mal. Puso: ${horarioPuesto(r)}. Correcto: ${hz.firstStartLabel}→${hz.firstEndLabel} o directo ${hz.firstStartLabel}→${hz.directEndLabel}.`
            );
          });
        }
      } else {
        if (first.horaFinMin !== hz.firstEndMin) {
          ordered.filter((r) => sameTurn(r, first)).forEach((r) => {
            markFin(
              r,
              `1.er corte debe ser ${hz.firstStartLabel}→${hz.firstEndLabel}. Puso: ${horarioPuesto(r)}.`
            );
          });
        }

        if (second && second.horaInicioMin != null) {
          if (second.horaInicioMin !== hz.secondStartMin) {
            ordered.filter((r) => sameTurn(r, second)).forEach((r) => {
              markIni(r, `2.º corte inicia ${hz.secondStartLabel}. Puso: ${horarioPuesto(r)}.`);
            });
          }

          if (second.horaFinMin != null) {
            const fin2 = second.horaFinMin;
            const okFin2 =
              (hz.secondEndMins && hz.secondEndMins.has(fin2)) ||
              fin2 === hz.secondEndMin ||
              fin2 > hz.secondEndMin;
            if (!okFin2) {
              const extras =
                Array.isArray(hz.secondEndExtraLabels) && hz.secondEndExtraLabels.length
                  ? hz.secondEndExtraLabels.join(" / ")
                  : hz.secondEndLabel;
              ordered.filter((r) => sameTurn(r, second)).forEach((r) => {
                markFinAviso(
                  r,
                  `2.º corte termina ${extras}. Puso: ${horarioPuesto(r)}.`
                );
              });
            }
          }
        }

        for (let i = 0; i < uniqueStarts.length - 1; i += 1) {
          const a = uniqueStarts[i];
          const b = uniqueStarts[i + 1];
          if (a.horaFinMin == null || b.horaInicioMin == null) continue;
          const gap = b.horaInicioMin - a.horaFinMin;
          if (gap !== hz.restGapMin) {
            const msg = `Descanso debe ser 1 h (${hz.firstEndLabel}→${hz.secondStartLabel}). Puso: ${a.horaFinTexto || "—"} → ${b.horaInicioTexto || "—"} (${gap} min).`;
            ordered.filter((r) => sameTurn(r, a)).forEach((r) => markFinAviso(r, msg));
            ordered.filter((r) => sameTurn(r, b)).forEach((r) => markIniAviso(r, msg));
          }
        }
      }
    }

    // Suma < 9.6 = posible pase: el horario irregular (salida temprana / inicio raro)
    // NO debe pasar a “error” o no aparecen en Posibles salidas.
    const esPosiblePase = group.some(
      (r) =>
        r.flags.includes("posible-salida") ||
        r.dayFlags?.[HOURS_LABEL] === "posible-salida"
    );

    if (hardProblems.length) {
      group.forEach((row) => {
        if (!row.flags.includes("horario")) row.flags.push("horario");
        if (!esPosiblePase && !row.flags.includes("rojo")) row.flags.push("rojo");
      });
      findings.horario.push({
        documento: sample?.documento,
        trabajador: sample?.trabajador,
        supervisor: sample?.supervisor,
        fecha: sample?.fecha,
        detalle: [...new Set(hardProblems)].join("; "),
        inicios: ordered.map((r) => r.horaInicioTexto).join(" / "),
        fines: ordered.map((r) => r.horaFinTexto).join(" / "),
        rowIndex: sample?.rowIndex,
        posiblePase: esPosiblePase
      });
      return;
    }

    if (softProblems.length) {
      group.forEach((row) => {
        if (
          !esPosiblePase &&
          !row.flags.includes("rojo") &&
          !row.flags.includes("aviso")
        ) {
          row.flags.push("aviso");
        }
        if (!row.flags.includes("horario")) row.flags.push("horario");
      });
    }
  });

  // Cruce / doble tareo: mismo DNI, línea de tiempo absoluta (inicio del turno).
  // Cubre planillas distintas, macros distintas y turnos que cruzan medianoche.
  const byPersonCruce = new Map();
  rows.forEach((row) => {
    const dni = String(row.documento || "").trim();
    if (!dni) return;
    if (row.horaInicioMin == null || row.horaFinMin == null) return;
    if (!byPersonCruce.has(dni)) byPersonCruce.set(dni, []);
    byPersonCruce.get(dni).push(row);
  });

  const markCruceRows = (list, msg, bloqueA, bloqueB) => {
    list.forEach((row) => {
      if (!row.flags.includes("rojo")) row.flags.push("rojo");
      if (!row.flags.includes("cruce")) row.flags.push("cruce");
      if (!row.flags.includes("horario")) row.flags.push("horario");
      row.dayFlags = row.dayFlags || {};
      row.dayFlags.horaInicio = "rojo";
      row.tipCruce = msg;
      const tip = String(row.tipHoraInicio || "");
      if (!tip || !/(CRUCE|DOBLE TAREO|EXCESO DE HORAS)/i.test(tip)) {
        row.tipHoraInicio = msg;
      }
      // Forzar status aquí por si más adelante no se reasigna
      row.status = "rojo";
    });
    const sample = list[0];
    findings.cruceHoras.push({
      documento: sample?.documento,
      trabajador: sample?.trabajador,
      supervisor: sample?.supervisor,
      fecha: sample?.fecha || "",
      detalle: msg,
      bloqueA,
      bloqueB,
      rowIndex: sample?.rowIndex
    });
    findings.horario.push({
      documento: sample?.documento,
      trabajador: sample?.trabajador,
      supervisor: sample?.supervisor,
      fecha: sample?.fecha || "",
      detalle: msg,
      inicios: list.map((r) => r.horaInicioTexto || "").filter(Boolean).join(" / "),
      fines: list.map((r) => r.horaFinTexto || "").filter(Boolean).join(" / "),
      rowIndex: sample?.rowIndex
    });
  };

  byPersonCruce.forEach((group) => {
    const intervals = [];
    const seenSeg = new Set();
    group.forEach((row) => {
      let ini = Number(row.horaInicioMin);
      let fin = Number(row.horaFinMin);
      if (!Number.isFinite(ini) || !Number.isFinite(fin)) return;
      if (fin <= ini) fin += 24 * 60;
      const day = resolveDaySerial(row);
      if (day == null) return;
      const dayKey = `s${day}`;
      const pago = Number(row.horasTurno ?? row.horas ?? 0);
      const durH =
        Number.isFinite(pago) && pago > 0
          ? Math.round(pago * 100) / 100
          : Math.round(((fin - ini) / 60) * 100) / 100;
      const segKey = `${dayKey}|${ini}|${fin}|${normalizeText(row.actividad)}|${normalizeText(
        row.macroPartida
      )}`;
      if (seenSeg.has(segKey)) return;
      seenSeg.add(segKey);
      const base = day * 1440;
      intervals.push({
        absIni: base + ini,
        absFin: base + fin,
        dayKey,
        day,
        durH,
        row
      });
    });
    if (intervals.length < 2) return;
    intervals.sort((a, b) => a.absIni - b.absIni || a.absFin - b.absFin);

    // 1) Solapes reales (p. ej. 06:30→16:06 con 13:00→00:00)
    for (let i = 0; i < intervals.length; i += 1) {
      for (let j = i + 1; j < intervals.length; j += 1) {
        const a = intervals[i];
        const b = intervals[j];
        if (b.absIni >= a.absFin) continue;
        const bloqueA = `${a.row.horaInicioTexto || "—"}→${a.row.horaFinTexto || "—"}`;
        const bloqueB = `${b.row.horaInicioTexto || "—"}→${b.row.horaFinTexto || "—"}`;
        const actA = a.row.actividad || a.row.macroPartida || "—";
        const actB = b.row.actividad || b.row.macroPartida || "—";
        const msg = `SE DETECTÓ UN CRUCE DE HORAS: ${bloqueA} (${actA}) se cruza con ${bloqueB} (${actB}).`;
        markCruceRows([a.row, b.row], msg, bloqueA, bloqueB);
      }
    }

    // 2) Doble tareo ≥ 9.6 h el mismo día (2 jornadas o suma > 12)
    const byDay = new Map();
    intervals.forEach((iv) => {
      if (!byDay.has(iv.dayKey)) byDay.set(iv.dayKey, []);
      byDay.get(iv.dayKey).push(iv);
    });
    byDay.forEach((dayIvs) => {
      if (dayIvs.length < 2) return;
      const fulls = dayIvs.filter((iv) => iv.durH + 0.05 >= HOUR_BASE);
      const sumH =
        Math.round(dayIvs.reduce((s, iv) => s + iv.durH, 0) * 100) / 100;
      if (fulls.length < 2 && sumH <= 12.05) return;
      const already = dayIvs.every((iv) => (iv.row.flags || []).includes("cruce"));
      if (already) return;
      const bloques = dayIvs
        .map(
          (iv) =>
            `${iv.row.horaInicioTexto || "—"}→${iv.row.horaFinTexto || "—"} (${iv.durH} h)`
        )
        .join(" · ");
      const msg =
        fulls.length >= 2
          ? `SE DETECTÓ DOBLE TAREO (≥ 9.6 h más de una vez): ${bloques}.`
          : `SE DETECTÓ EXCESO DE HORAS EL MISMO DÍA (${sumH} h): ${bloques}.`;
      markCruceRows(
        dayIvs.map((iv) => iv.row),
        msg,
        dayIvs[0] ? `${dayIvs[0].row.horaInicioTexto}→${dayIvs[0].row.horaFinTexto}` : "",
        dayIvs[1] ? `${dayIvs[1].row.horaInicioTexto}→${dayIvs[1].row.horaFinTexto}` : ""
      );
    });
  });

  rows.forEach((row) => {
    const blob = rowTextBlob(row).toLowerCase();
    if (blob.includes("cesado") || normalizeText(row.estado).includes("cesado")) {
      row.flags.push("cesado");
      findings.cesados.push({
        documento: row.documento,
        trabajador: row.trabajador,
        supervisor: row.supervisor,
        rowIndex: row.rowIndex
      });
    }

    if (blob.includes("menoritaria")) {
      row.flags.push("menoritaria");
      findings.minoritaria.push({
        documento: row.documento,
        trabajador: row.trabajador,
        macroPartida: row.macroPartida,
        rowIndex: row.rowIndex
      });
    }

    // CECO (columna U) no debe estar vacío
    row.dayFlags = row.dayFlags || {};
    if (!cleanCeco(row.ceco)) {
      row.dayFlags.ceco = "rojo";
      row.tipCeco = "Error: CECO vacío. Debe indicar el centro de costo.";
      if (!row.flags.includes("rojo")) row.flags.push("rojo");
      if (!row.flags.includes("ceco")) row.flags.push("ceco");
      findings.cecoVacio.push({
        documento: row.documento,
        trabajador: row.trabajador,
        supervisor: row.supervisor,
        macroPartida: row.macroPartida,
        actividad: row.actividad || "",
        rowIndex: row.rowIndex
      });
    } else {
      row.dayFlags.ceco = "ok";
      row.tipCeco = "";
    }

    // COSTO DE COSECHA: actividad debe ser una de las 9 permitidas
    if (row.esCostoCosecha && !isActividadHorarioNuevo(row.actividad)) {
      const actTxt = String(row.actividad || "").trim() || "(vacía)";
      row.dayFlags.actividad = "rojo";
      row.tipActividad =
        `Error: actividad “${actTxt}” no permitida en COSTO DE COSECHA. ` +
        "Solo: CALIDAD, COSECHA, ESTIBA KIA, EVALUADOR DE PESOS Y CALIBRES, LAVADO DE JARRAS, PROYECCIÓN, SCANER, SUPERVISOR DE ACOPIO, SUPERVISOR DE COSECHA.";
      if (!row.flags.includes("rojo")) row.flags.push("rojo");
      if (!row.flags.includes("actividad-invalida")) row.flags.push("actividad-invalida");
      findings.actividadNoPermitida.push({
        documento: row.documento,
        trabajador: row.trabajador,
        supervisor: row.supervisor,
        fundo: row.fundo || "",
        macroPartida: row.macroPartida,
        actividad: row.actividad || "",
        rowIndex: row.rowIndex
      });
    } else {
      row.dayFlags.actividad = row.dayFlags.actividad || "ok";
      if (!row.tipActividad) row.tipActividad = "";
    }

    // DNI / Documento vacío → siempre error (todas las actividades / fundos)
    // Código Trabajador rellena Documento, pero la celda Documento vacía sigue siendo error.
    const codigoOk = String(row.codigoTrabajador || "").trim();
    const docCellOk = String(row.documentoCell || "").trim();
    const docOk = String(row.documento || "").trim(); // ya con fallback al código
    const trabOk = !isNombreTrabajadorVacio(row.trabajador);
    const docVacio =
      Boolean(row.documentoVacio) ||
      !docCellOk ||
      !docOk;

    if (docVacio) {
      row.documentoVacio = true;
      row.dayFlags.documento = "rojo";
      row.tipDocumento = !docOk && !codigoOk
        ? "Error: DNI / Documento vacío."
        : codigoOk && !docCellOk
          ? `Error: Documento vacío. Código Trabajador ${codigoOk} actúa como Documento.`
          : "Error: DNI / Documento vacío.";
      if (!row.flags.includes("rojo")) row.flags.push("rojo");
      if (!row.flags.includes("sin-documento")) row.flags.push("sin-documento");
      findings.documentoVacio.push({
        documento: docOk || "(vacío)",
        codigoTrabajador: codigoOk,
        trabajador: row.trabajador || "",
        supervisor: row.supervisor,
        macroPartida: row.macroPartida,
        actividad: row.actividad || "",
        fundo: row.fundo || "",
        fecha: row.fecha || "",
        rowIndex: row.rowIndex
      });
    } else {
      row.dayFlags.documento = row.dayFlags.documento || "ok";
      if (!row.tipDocumento) row.tipDocumento = "";
    }

    if (docOk && !trabOk) {
      row.dayFlags.trabajador = "rojo";
      const nombreRaw = String(row.trabajador || "").trim();
      row.tipTrabajador = nombreRaw
        ? `Error: DNI/Código ${docOk} sin nombre válido (“${nombreRaw}”). Debe figurar el nombre del trabajador.`
        : `Error: DNI/Código ${docOk} sin nombre. Completa la columna Trabajador.`;
      if (!row.flags.includes("rojo")) row.flags.push("rojo");
      if (!row.flags.includes("sin-trabajador")) row.flags.push("sin-trabajador");
      findings.trabajadorVacio.push({
        documento: row.documento,
        codigoTrabajador: codigoOk,
        trabajador: nombreRaw || "(vacío)",
        supervisor: row.supervisor,
        macroPartida: row.macroPartida,
        actividad: row.actividad || "",
        fecha: row.fecha || "",
        rowIndex: row.rowIndex
      });
    } else {
      row.dayFlags.trabajador = row.dayFlags.trabajador || "ok";
      if (!row.tipTrabajador) row.tipTrabajador = "";
    }

    row.tipoBucket = detectTipoBucket(row);
    // Posible pase / corte (suma < 9.6) siempre: SANIDAD, CALIDAD, etc.
    const hardBlock =
      row.flags.includes("cruce") ||
      row.flags.includes("ceco") ||
      row.flags.includes("sin-documento") ||
      row.flags.includes("sin-trabajador") ||
      row.flags.includes("duplicado") ||
      row.flags.includes("actividad-invalida") ||
      row.flags.includes("equipo-incompleto");
    const sumH = Number(row.sumaHorasPago ?? row.totalDia ?? row.horas);
    const esPaseCorte =
      row.flags.includes("posible-salida") ||
      row.dayFlags?.[HOURS_LABEL] === "posible-salida" ||
      (Number.isFinite(sumH) && sumH > 0 && sumH < 9.6 - 0.02);
    if (esPaseCorte) {
      if (!row.flags.includes("posible-salida")) row.flags.push("posible-salida");
      row.dayFlags[HOURS_LABEL] = "posible-salida";
    }
    const esExtra =
      row.flags.includes("aviso") ||
      row.dayFlags?.[HOURS_LABEL] === "aviso" ||
      row.dayFlags?.[HOURS_LABEL] === "aviso-hora" ||
      (Number.isFinite(sumH) && sumH > 9.6 + 0.02 && sumH <= 12.02);
    if (esExtra) {
      if (!row.flags.includes("aviso")) row.flags.push("aviso");
      if (row.dayFlags[HOURS_LABEL] !== "aviso-hora") {
        row.dayFlags[HOURS_LABEL] = row.dayFlags[HOURS_LABEL] || "aviso";
      }
    }
    if (hardBlock || row.flags.includes("rojo") || row.flags.includes("duplicado")) {
      row.status = "rojo";
    } else if (esPaseCorte) {
      row.status = "posible-salida";
    } else if (esExtra || row.flags.includes("aviso")) {
      row.status = "aviso";
    } else {
      row.status = "ok";
    }
  });

  // Equipo de supervisor: si tarean SUPERVISOR DE COSECHA, el grupo debe tener
  // COSECHA + SCANER (nombres varían; se busca por combinación de actividades).
  // Excepción LEON VARGAS / POLO VILLANUEVA: solo horas (ya validadas arriba).
  const equiposPorSup = new Map();
  rows.forEach((row) => {
    if (!row.esCostoCosecha) return;
    const supKey = normNombreKpi(row.supervisor);
    if (!supKey) return;
    const key = `${row.fecha || ""}|${supKey}|${normNombreKpi(row.fundo)}`;
    if (!equiposPorSup.has(key)) {
      equiposPorSup.set(key, {
        supervisor: row.supervisor,
        fecha: row.fecha || "",
        fundo: row.fundo || "",
        rows: [],
        hasSupCosecha: false,
        hasCosecha: false,
        hasScaner: false
      });
    }
    const g = equiposPorSup.get(key);
    g.rows.push(row);
    if (isActividadSupervisorCosechaKpi(row.actividad)) g.hasSupCosecha = true;
    if (isActividadCosechaKpi(row.actividad)) g.hasCosecha = true;
    if (isActividadScanerKpi(row.actividad)) g.hasScaner = true;
  });

  equiposPorSup.forEach((g) => {
    if (!g.hasSupCosecha) return;
    if (isSupervisorSoloHorasEquipo(g.supervisor)) return;
    const faltan = [];
    if (!g.hasCosecha) faltan.push("COSECHA");
    if (!g.hasScaner) faltan.push("SCANER");
    if (!faltan.length) return;

    const detalle =
      `Equipo incompleto: con SUPERVISOR DE COSECHA debe haber COSECHA y SCANER. ` +
      `Falta: ${faltan.join(" y ")}.`;
    findings.equipoIncompleto.push({
      supervisor: g.supervisor,
      fecha: g.fecha,
      fundo: g.fundo,
      faltan,
      detalle,
      rowIndex: g.rows[0]?.rowIndex
    });

    // Marca solo filas SUPERVISOR DE COSECHA (1 señal por persona-día del titular).
    g.rows
      .filter((row) => isActividadSupervisorCosechaKpi(row.actividad))
      .forEach((row) => {
        if (!row.flags.includes("rojo")) row.flags.push("rojo");
        if (!row.flags.includes("equipo-incompleto")) row.flags.push("equipo-incompleto");
        row.tipEquipo =
          row.tipEquipo ||
          `${detalle} (León Vargas / Polo Villanueva: solo se validan horas).`;
        row.dayFlags.equipo = "rojo";
        row.status = "rojo";
      });
  });

  const bySupervisor = new Map();
  findings.overHours.forEach((item) => {
    const key = item.supervisor || "(sin supervisor)";
    if (!bySupervisor.has(key)) bySupervisor.set(key, []);
    bySupervisor.get(key).push(item);
  });
  findings.supervisorAlerts = [...bySupervisor.entries()].map(([supervisor, items]) => ({
    supervisor,
    count: items.length,
    items
  }));

  const resumenMap = new Map();
  rows.forEach((row) => {
    const key = `${row.documento}||${row.supervisor}`;
    if (!resumenMap.has(key)) {
      resumenMap.set(key, {
        documento: row.documento,
        trabajador: row.trabajador,
        supervisor: row.supervisor,
        fundo: row.fundo,
        macroPartida: row.macroPartida,
        tipoBucket: row.tipoBucket,
        variedad: row.sessionVariedad || row.variedad,
        totalHoras: 0,
        dias: 0,
        alertasRojo: 0,
        alertasAviso: 0
      });
    }
    const agg = resumenMap.get(key);
    if (row.horasTurno != null) {
      agg.totalHoras += Number(row.horasTurno) || 0;
    }
    // Contar alerta una vez por día-persona
  });

  // Alertas / días únicos por persona-día
  const seenDay = new Set();
  rows.forEach((row) => {
    const key = `${row.documento}||${row.supervisor}`;
    const agg = resumenMap.get(key);
    if (!agg) return;
    const dayKey = `${key}|${row.fecha}|${row.macroPartida}`;
    if (!seenDay.has(dayKey)) {
      seenDay.add(dayKey);
      agg.dias += 1;
      if (row.status === "rojo") agg.alertasRojo += 1;
      if (row.status === "aviso") agg.alertasAviso += 1;
    }
  });

  const naByGroup = new Map();
  findings.naFails.forEach((item) => {
    const key = item.group || "Sin grupo";
    naByGroup.set(key, (naByGroup.get(key) || 0) + 1);
  });

  // KPIs de horas por persona-día (todas las actividades; < 9.6 = posible salida)
  const dayStatus = new Map();
  rows.forEach((row) => {
    const key = dayGroupKey(row);
    if (!dayStatus.has(key)) dayStatus.set(key, row.status);
  });

  return {
    rows,
    findings,
    resumen: [...resumenMap.values()],
    naByGroup: [...naByGroup.entries()].map(([group, count]) => ({ group, count })),
    kpis: {
      total: rows.length,
      costoCosecha: rows.filter((r) => r.esCostoCosecha).length,
      supervisores: countSupervisoresCosto(rows),
      cosechadores: new Set(
        rows.filter((r) => r.esCostoCosecha).map((r) => String(r.documento || "").trim()).filter(Boolean)
      ).size,
      rojo: [...dayStatus.values()].filter((s) => s === "rojo").length,
      aviso: [...dayStatus.values()].filter((s) => s === "aviso").length,
      posibleSalida: [...dayStatus.values()].filter((s) => s === "posible-salida").length,
      duplicados: new Set(findings.duplicates.map((d) => d.documento)).size,
      nonCosecha: 0,
      cesados: findings.cesados.length,
      minoritaria: findings.minoritaria.length
    }
  };
}

export function uniqueValues(rows, field) {
  return [...new Set(rows.map((r) => String(r[field] ?? "").trim()).filter(Boolean))].sort((a, b) =>
    a.localeCompare(b, "es")
  );
}
