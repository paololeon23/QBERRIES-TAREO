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
  // person-day-area → hours
  const buckets = new Map();

  rows.forEach((row) => {
    const area = rowArea(row);
    const pk = personKey(row);
    const dk = dayKey(row);
    const key = `${area}||${pk}||${dk}`;
    const b = buckets.get(key) || {
      area,
      pk,
      nombre: String(row.trabajador || "").trim() || pk,
      rows: []
    };
    if (row.trabajador) b.nombre = String(row.trabajador).trim();
    b.rows.push(row);
    buckets.set(key, b);
  });

  const byArea = new Map();

  buckets.forEach((b) => {
    const hours = personDayHours(b.rows);
    const { ok96, extra } = classifyPersonHours(hours);
    const area = b.area || "SIN AREA";
    const st = byArea.get(area) || {
      area,
      personas: new Set(),
      ok96: 0,
      extras: 0,
      noCumplio: 0,
      detalleExtras: []
    };
    // Una persona puede tener varios días: cuenta única + flags si ALGÚN día cumple
    if (!st._person) st._person = new Map();
    const prev = st._person.get(b.pk) || {
      nombre: b.nombre,
      ok96: false,
      extra: null,
      hours: 0
    };
    if (b.nombre) prev.nombre = b.nombre;
    if (hours >= (prev.hours || 0)) prev.hours = hours;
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
    st._person.forEach((p) => {
      st.personas.add(p.nombre || "—");
      if (p.ok96) ok96 += 1;
      else noCumplio += 1;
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
    table.push({
      area: st.area,
      personas: st._person.size,
      ok96,
      extras,
      noCumplio,
      detalleExtras: detalle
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
    .map((row) => {
      const detalle =
        row.detalleExtras.length > 0
          ? row.detalleExtras.map((d) => escapeHtml(d)).join("<br>")
          : "—";
      return `<tr>
        <td class="area-col-area"><strong>${escapeHtml(row.area)}</strong></td>
        <td class="area-col-num">${fmt(row.personas)}</td>
        <td class="area-col-num area-ok">${fmt(row.ok96)}</td>
        <td class="area-col-num area-extra">${fmt(row.extras)}</td>
        <td class="area-col-num area-no">${fmt(row.noCumplio)}</td>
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
