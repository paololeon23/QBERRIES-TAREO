/**
 * Area tareos: pivot por área (Código Grupo limpio).
 * Fuente: Excel de tareo vía QBerriesTareo (Validación).
 * Filtros: Fundo · Supervisor · Actividad.
 */

import {
  matchExactHourStep,
  classifyDayHours,
  HOUR_BASE,
  limpiarAreaGrupo
} from "./excel-parser.js?v=20261208area1";

const EXTRA_STEPS = new Set([10.1, 10.6, 11.1, 11.6, 12]);

const state = {
  rows: [],
  fileName: "",
  table: [],
  filters: { fundo: "", supervisor: "", actividad: "" }
};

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

function fmt(n) {
  return Number(n || 0).toLocaleString("es-PE");
}

function tareoApi() {
  return window.QBerriesTareo || null;
}

function personKey(row) {
  const dni = String(row.documento || row.codigoTrabajador || "").trim();
  if (dni) return `d:${dni}`;
  const name = String(row.trabajador || "").trim().toUpperCase();
  return name ? `n:${name}` : `r:${row.rowIndex || row.excelRow || Math.random()}`;
}

function dayKey(row) {
  if (row.fecha) return String(row.fecha).trim();
  if (row.fechaSerial != null) return `s:${row.fechaSerial}`;
  return "";
}

function rowArea(row) {
  if (row.area) return String(row.area).trim();
  return limpiarAreaGrupo(row.codigoGrupo || "");
}

function personDayHours(personRows) {
  for (const r of personRows) {
    const t =
      r.totalDia != null
        ? Number(r.totalDia)
        : r.sumaHorasPago != null
          ? Number(r.sumaHorasPago)
          : null;
    if (t != null && Number.isFinite(t) && t > 0) return t;
  }
  let sum = 0;
  personRows.forEach((r) => {
    const h = Number(r.horasTurno ?? r.horas ?? 0);
    if (Number.isFinite(h) && h > 0) sum += h;
  });
  return Math.round(sum * 1e3) / 1e3;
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

function formatHoursShort(hours) {
  if (hours == null || !Number.isFinite(hours) || hours <= 0) return "—";
  return `${Math.round(hours * 100) / 100} h`;
}

function motivoNoCumplio(hours, clocks, sampleRows) {
  const h = Number(hours);
  const clocksTxt = clocks && clocks !== "—" ? clocks : "";
  if (!Number.isFinite(h) || h <= 0) {
    return clocksTxt
      ? `Sin horas de pago · ${clocksTxt}`
      : "Sin horas de pago registradas";
  }
  if (h + 0.05 < HOUR_BASE) {
    const falta = Math.round((HOUR_BASE - h) * 100) / 100;
    const base = `Solo ${formatHoursShort(h)} (faltan ${falta} h para 9.6)`;
    if (sampleRows?.length === 1) {
      const ini = sampleRows[0]?.horaInicioMin;
      if (ini != null && ini >= 16 * 60) {
        return `${base} · Aún no cierra tareo · ${clocksTxt || "—"}`;
      }
    }
    return clocksTxt ? `${base} · ${clocksTxt}` : base;
  }
  const classified = classifyDayHours(h);
  if (classified?.tip) {
    return clocksTxt ? `${classified.tip} · ${clocksTxt}` : classified.tip;
  }
  return clocksTxt
    ? `No llegó a 9.6 h · ${formatHoursShort(h)} · ${clocksTxt}`
    : `No llegó a 9.6 h · ${formatHoursShort(h)}`;
}

function classifyPersonHours(hours) {
  const exact = matchExactHourStep(hours);
  const classified = classifyDayHours(hours);
  let ok96 = false;
  let extra = null;

  if (exact === HOUR_BASE || classified.flag === "ok") ok96 = true;
  if (exact != null && EXTRA_STEPS.has(exact)) {
    extra = exact;
    ok96 = true;
  }
  if (classified.flag === "aviso" || classified.flag === "aviso-hora") {
    ok96 = true;
    if (exact != null && EXTRA_STEPS.has(exact)) extra = exact;
  }
  if (hours >= HOUR_BASE - 0.02) {
    ok96 = true;
    if (hours > HOUR_BASE + 0.05) {
      extra = exact != null && EXTRA_STEPS.has(exact) ? exact : hours;
    }
  }
  return { ok96, extra, hours };
}

function fillSelect(el, values, allLabel, current) {
  if (!el) return;
  const opts = [`<option value="">${escapeHtml(allLabel)}</option>`];
  values.forEach((v) => {
    opts.push(`<option value="${escapeHtml(v)}">${escapeHtml(v)}</option>`);
  });
  el.innerHTML = opts.join("");
  if (current && values.includes(current)) el.value = current;
  else el.value = "";
}

function syncFilterOptions(rows) {
  const fundos = new Set();
  const supervisores = new Set();
  const actividades = new Set();
  rows.forEach((r) => {
    const f = String(r.fundo || "").trim();
    const s = String(r.supervisor || "").trim();
    const a = String(r.actividad || "").trim();
    if (f) fundos.add(f);
    if (s) supervisores.add(s);
    if (a) actividades.add(a);
  });
  const sortEs = (a, b) => a.localeCompare(b, "es", { sensitivity: "base" });
  fillSelect($("areaFltFundo"), [...fundos].sort(sortEs), "Todos", state.filters.fundo);
  fillSelect(
    $("areaFltSupervisor"),
    [...supervisores].sort(sortEs),
    "Todos",
    state.filters.supervisor
  );
  fillSelect(
    $("areaFltActividad"),
    [...actividades].sort(sortEs),
    "Todas",
    state.filters.actividad
  );
  state.filters.fundo = $("areaFltFundo")?.value || "";
  state.filters.supervisor = $("areaFltSupervisor")?.value || "";
  state.filters.actividad = $("areaFltActividad")?.value || "";
}

function filteredRows() {
  const { fundo, supervisor, actividad } = state.filters;
  return state.rows.filter((r) => {
    if (fundo && String(r.fundo || "").trim() !== fundo) return false;
    if (supervisor && String(r.supervisor || "").trim() !== supervisor) return false;
    if (actividad && String(r.actividad || "").trim() !== actividad) return false;
    return true;
  });
}

function buildAreaTable(rows) {
  const buckets = new Map();

  rows.forEach((row) => {
    const area = rowArea(row);
    const pk = personKey(row);
    const dk = dayKey(row);
    const key = `${area}||${pk}||${dk}`;
    const dni = String(row.documento || row.codigoTrabajador || "").trim();
    const b = buckets.get(key) || {
      area,
      pk,
      dni,
      nombre: String(row.trabajador || "").trim() || pk,
      rows: []
    };
    if (row.trabajador) b.nombre = String(row.trabajador).trim();
    if (dni) b.dni = dni;
    b.rows.push(row);
    buckets.set(key, b);
  });

  const byArea = new Map();

  buckets.forEach((b) => {
    const hours = personDayHours(b.rows);
    const clocks = personDayClocks(b.rows);
    const { ok96, extra } = classifyPersonHours(hours);
    const area = b.area || "SIN AREA";
    const st = byArea.get(area) || {
      area,
      personas: new Set(),
      ok96: 0,
      extras: 0,
      noCumplio: 0,
      detalleExtras: [],
      noCumplioDetalle: []
    };
    if (!st._person) st._person = new Map();
    const prev = st._person.get(b.pk) || {
      nombre: b.nombre,
      dni: b.dni || "",
      ok96: false,
      extra: null,
      hours: 0,
      clocks: "—",
      sampleRows: []
    };
    if (b.nombre) prev.nombre = b.nombre;
    if (b.dni) prev.dni = b.dni;
    if (hours >= (prev.hours || 0)) {
      prev.hours = hours;
      prev.clocks = clocks;
      prev.sampleRows = b.rows;
    }
    if (ok96) prev.ok96 = true;
    if (extra != null) prev.extra = extra;
    st._person.set(b.pk, prev);
    byArea.set(area, st);
  });

  const table = [];
  byArea.forEach((st) => {
    let ok96 = 0;
    let extras = 0;
    let noCumplio = 0;
    const detalle = [];
    const noDetalle = [];
    st._person.forEach((p) => {
      st.personas.add(p.nombre || "—");
      if (p.ok96) ok96 += 1;
      else {
        noCumplio += 1;
        noDetalle.push({
          nombre: p.nombre || "—",
          dni: p.dni || "—",
          horas: formatHoursShort(p.hours),
          horario: p.clocks || "—",
          motivo: motivoNoCumplio(p.hours, p.clocks, p.sampleRows)
        });
      }
      if (p.extra != null) {
        extras += 1;
        const delta = Math.round((Number(p.extra) - HOUR_BASE) * 10) / 10;
        detalle.push(
          delta > 0
            ? `${p.nombre} (+${delta} h · ${p.extra} h)`
            : `${p.nombre} (${p.extra} h)`
        );
      }
    });
    detalle.sort((a, b) => a.localeCompare(b, "es"));
    noDetalle.sort((a, b) => a.nombre.localeCompare(b.nombre, "es"));
    table.push({
      area: st.area,
      personas: st._person.size,
      ok96,
      extras,
      noCumplio,
      detalleExtras: detalle,
      noCumplioDetalle: noDetalle
    });
  });

  table.sort(
    (a, b) => b.personas - a.personas || a.area.localeCompare(b.area, "es")
  );
  return table;
}

function setMeta(text) {
  const el = $("areaMeta");
  if (el) el.textContent = text || "";
}

function setStatus(kind, text) {
  const el = $("areaStatus");
  if (!el) return;
  if (!text) {
    el.hidden = true;
    el.textContent = "";
    el.removeAttribute("data-kind");
    return;
  }
  el.hidden = false;
  el.dataset.kind = kind || "";
  el.textContent = text;
}

function renderKpis(table) {
  const areas = table.length;
  let personas = 0;
  let ok96 = 0;
  let extras = 0;
  table.forEach((r) => {
    personas += r.personas;
    ok96 += r.ok96;
    extras += r.extras;
  });
  const fileEl = $("areaKpiFile");
  if (fileEl) fileEl.textContent = state.fileName || "·";
  const a = $("areaKpiAreas");
  if (a) a.textContent = fmt(areas);
  const p = $("areaKpiPersonas");
  if (p) p.textContent = fmt(personas);
  const o = $("areaKpiOk96");
  if (o) o.textContent = fmt(ok96);
  const e = $("areaKpiExtras");
  if (e) e.textContent = fmt(extras);
}

function closeNoCumplioModal() {
  const modal = $("modalAreaNoCumplio");
  if (modal) modal.hidden = true;
}

function openNoCumplioModal(areaRow) {
  const modal = $("modalAreaNoCumplio");
  const title = $("areaNoCumplioTitle");
  const hint = $("areaNoCumplioHint");
  const body = $("areaNoCumplioBody");
  const count = $("areaNoCumplioCount");
  if (!modal || !body) return;

  const list = areaRow?.noCumplioDetalle || [];
  if (title) title.textContent = `No cumplió · ${areaRow.area}`;
  if (hint) {
    hint.textContent = list.length
      ? `Personas de ${areaRow.area} que no completaron 9.6 h.`
      : "No hay personas en esta área.";
  }
  if (count) count.textContent = `${fmt(list.length)} persona${list.length === 1 ? "" : "s"}`;

  body.innerHTML = list.length
    ? list
        .map(
          (p) => `<tr>
            <td class="area-nc-nombre">${escapeHtml(p.nombre)}</td>
            <td class="area-nc-dni">${escapeHtml(p.dni)}</td>
            <td class="area-nc-horas">${escapeHtml(p.horas)}</td>
            <td class="area-nc-motivo">${escapeHtml(p.motivo)}</td>
          </tr>`
        )
        .join("")
    : `<tr><td colspan="4" class="area-nc-empty">Sin registros</td></tr>`;

  modal.hidden = false;
}

function renderTable(table) {
  const body = $("areaTableBody");
  const empty = $("areaEmpty");
  const exportBtn = $("btnAreaExport");
  if (!body) return;

  if (!table.length) {
    body.innerHTML = "";
    if (empty) empty.hidden = false;
    if (exportBtn) exportBtn.disabled = true;
    return;
  }
  if (empty) empty.hidden = true;
  if (exportBtn) exportBtn.disabled = false;

  body.innerHTML = table
    .map((row, idx) => {
      const detalle =
        row.detalleExtras.length > 0
          ? row.detalleExtras.map((d) => escapeHtml(d)).join("<br>")
          : "—";
      const noCell =
        row.noCumplio > 0
          ? `<button type="button" class="area-no-btn" data-area-idx="${idx}" title="Ver detalle de no cumplió">
              ${fmt(row.noCumplio)}
            </button>`
          : `<span class="area-no-zero">0</span>`;
      return `<tr>
        <td class="area-col-area"><strong>${escapeHtml(row.area)}</strong></td>
        <td class="area-col-num">${fmt(row.personas)}</td>
        <td class="area-col-num area-ok">${fmt(row.ok96)}</td>
        <td class="area-col-num area-extra">${fmt(row.extras)}</td>
        <td class="area-col-num area-no">${noCell}</td>
        <td class="area-col-extras">${detalle}</td>
      </tr>`;
    })
    .join("");
}

function refresh() {
  const api = tareoApi();
  const rows = api?.getRows?.() || [];
  const fileName = api?.getFileName?.() || "";
  state.rows = rows;
  state.fileName = fileName;

  if (!rows.length) {
    state.table = [];
    syncFilterOptions([]);
    renderKpis([]);
    renderTable([]);
    setMeta("Sube el tareo en Validación para ver el resumen por área.");
    setStatus("", "");
    const empty = $("areaEmpty");
    if (empty) empty.hidden = false;
    return;
  }

  syncFilterOptions(rows);
  const filtered = filteredRows();
  state.table = buildAreaTable(filtered);
  renderKpis(state.table);
  renderTable(state.table);

  const parts = [];
  if (state.filters.fundo) parts.push(`Fundo: ${state.filters.fundo}`);
  if (state.filters.supervisor) parts.push(`Supervisor: ${state.filters.supervisor}`);
  if (state.filters.actividad) parts.push(`Actividad: ${state.filters.actividad}`);
  const filterTxt = parts.length ? ` · ${parts.join(" · ")}` : "";
  setMeta(
    `${fileName || "Tareo"} · ${fmt(filtered.length)} filas · ${fmt(state.table.length)} áreas${filterTxt}`
  );
  setStatus("", "");
}

function exportExcel() {
  if (!state.table.length) return;
  const headers = ["Área", "Personas", "Cumplió 9.6", "Con extras", "No cumplió", "Detalle extras"];
  const lines = [headers.join("\t")];
  state.table.forEach((r) => {
    lines.push(
      [
        r.area,
        r.personas,
        r.ok96,
        r.extras,
        r.noCumplio,
        r.detalleExtras.join("; ")
      ].join("\t")
    );
  });
  const blob = new Blob(["\ufeff" + lines.join("\n")], {
    type: "application/vnd.ms-excel;charset=utf-8;"
  });
  const a = document.createElement("a");
  const stamp = new Date().toISOString().slice(0, 10);
  a.href = URL.createObjectURL(blob);
  a.download = `area-tareos-${stamp}.xls`;
  a.click();
  URL.revokeObjectURL(a.href);
}

function bindFilters() {
  ["areaFltFundo", "areaFltSupervisor", "areaFltActividad"].forEach((id) => {
    const el = $(id);
    if (!el || el.dataset.bound === "1") return;
    el.dataset.bound = "1";
    el.addEventListener("change", () => {
      state.filters.fundo = $("areaFltFundo")?.value || "";
      state.filters.supervisor = $("areaFltSupervisor")?.value || "";
      state.filters.actividad = $("areaFltActividad")?.value || "";
      const filtered = filteredRows();
      state.table = buildAreaTable(filtered);
      renderKpis(state.table);
      renderTable(state.table);
      const parts = [];
      if (state.filters.fundo) parts.push(`Fundo: ${state.filters.fundo}`);
      if (state.filters.supervisor) parts.push(`Supervisor: ${state.filters.supervisor}`);
      if (state.filters.actividad) parts.push(`Actividad: ${state.filters.actividad}`);
      const filterTxt = parts.length ? ` · ${parts.join(" · ")}` : "";
      setMeta(
        `${state.fileName || "Tareo"} · ${fmt(filtered.length)} filas · ${fmt(state.table.length)} áreas${filterTxt}`
      );
    });
  });

  const exportBtn = $("btnAreaExport");
  if (exportBtn && exportBtn.dataset.bound !== "1") {
    exportBtn.dataset.bound = "1";
    exportBtn.addEventListener("click", exportExcel);
  }

  const tableBody = $("areaTableBody");
  if (tableBody && tableBody.dataset.bound !== "1") {
    tableBody.dataset.bound = "1";
    tableBody.addEventListener("click", (ev) => {
      const btn = ev.target.closest(".area-no-btn");
      if (!btn) return;
      const idx = Number(btn.dataset.areaIdx);
      const row = state.table[idx];
      if (!row || !row.noCumplio) return;
      openNoCumplioModal(row);
    });
  }

  const modal = $("modalAreaNoCumplio");
  if (modal && modal.dataset.bound !== "1") {
    modal.dataset.bound = "1";
    modal.querySelectorAll("[data-close-modal='area-no-cumplio']").forEach((el) => {
      el.addEventListener("click", closeNoCumplioModal);
    });
    const closeBtn = $("btnCloseAreaNoCumplio");
    if (closeBtn) closeBtn.addEventListener("click", closeNoCumplioModal);
    document.addEventListener("keydown", (ev) => {
      if (ev.key === "Escape" && modal && !modal.hidden) closeNoCumplioModal();
    });
  }
}

function boot() {
  bindFilters();
  refresh();
  window.addEventListener("qb:tareo-updated", () => refresh());
  window.addEventListener("hashchange", () => {
    if (location.hash.includes("produccion")) refresh();
  });
}

if (document.readyState === "loading") {
  document.addEventListener("DOMContentLoaded", boot);
} else {
  boot();
}
