/**
 * Verificación · import 4 bases + cruce DNI+Fecha.
 */

import {
  parseAgriFile,
  parseMolineteFile,
  parseAlmuerzoFile,
  parseJarrasFiles
} from "./verificacion-parser.js?v=20261208cruce15";
import { runCruce } from "./verificacion-rules.js?v=20261208cruce15";

const MAX_JARRAS = 3;
const SLOTS = ["agri", "molinete", "almuerzo", "jarras"];
const EMPLEADOS_URL = "./data/empleados-licapa.json";

const state = {
  agri: null,
  molinete: null,
  almuerzo: null,
  jarras: [],
  result: null,
  busy: false,
  tab: "mol-sin-agri",
  fundo: "",
  empleadosDnis: new Set()
};

/** Valores vivos de cada barra (se interpolan en rAF). */
const bars = {
  agri: { current: 0, target: 0, phase: 0 },
  molinete: { current: 0, target: 0, phase: 1.1 },
  almuerzo: { current: 0, target: 0, phase: 2.2 },
  jarras: { current: 0, target: 0, phase: 3.4 },
  total: { current: 0, target: 0, phase: 0 }
};

let rafId = 0;
let lastTs = 0;

function $(id) {
  return document.getElementById(id);
}

function cap(slot) {
  return slot.charAt(0).toUpperCase() + slot.slice(1);
}

function fmtSize(bytes) {
  const n = Number(bytes) || 0;
  if (n < 1024) return `${n} B`;
  if (n < 1024 * 1024) return `${(n / 1024).toFixed(1)} KB`;
  return `${(n / (1024 * 1024)).toFixed(1)} MB`;
}

function escapeHtml(value) {
  return String(value ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function setStatus(msg, kind = "") {
  const el = $("verifStatus");
  if (!el) return;
  if (!msg) {
    el.hidden = true;
    el.textContent = "";
    el.className = "verif-status";
    return;
  }
  el.hidden = false;
  el.textContent = msg;
  el.className = `verif-status${kind ? ` is-${kind}` : ""}`;
}

function slotLoaded(slot) {
  if (slot === "jarras") return state.jarras.length > 0;
  return Boolean(state[slot]);
}

function slotTarget(slot) {
  if (slot === "jarras") {
    const n = state.jarras.length;
    if (!n) return 0;
    return Math.min(100, (n / MAX_JARRAS) * 100);
  }
  return state[slot] ? 100 : 0;
}

function totalTarget() {
  let pct = 0;
  if (state.agri) pct += 40;
  if (state.molinete) pct += 40;
  if (state.almuerzo) pct += 10;
  if (state.jarras.length) pct += Math.min(10, (state.jarras.length / MAX_JARRAS) * 10);
  return pct;
}

function paintBar(slotKey, value) {
  const isTotal = slotKey === "total";
  const el = isTotal ? $("verifProgressFill") : $(`verifBar${cap(slotKey)}`);
  const pctLabel = isTotal ? $("verifProgressPct") : $(`verifPct${cap(slotKey)}`);
  if (!el) return;

  const rounded = Math.round(value * 100) / 100;
  el.dataset.barPct = String(rounded);
  el.style.width = `${rounded}%`;
  el.classList.toggle("is-live", rounded > 0.05 && rounded < 99.5);
  el.classList.toggle("is-full", rounded >= 99.5);

  if (pctLabel) {
    pctLabel.textContent = `${rounded.toFixed(rounded > 0 && rounded < 100 ? 2 : 0)}%`;
  }
}

/**
 * Idle corporativo: onda suave 6–22% mientras no hay archivo.
 * Con archivo: sube hacia el target real.
 */
function computeLiveTarget(slot, tSec) {
  const hard = slotTarget(slot);
  if (hard > 0) return hard;
  const b = bars[slot];
  const wave = (Math.sin(tSec * 0.85 + b.phase) + 1) / 2; // 0..1
  return 6 + wave * 16.5; // ~6% .. 22.5%
}

function tick(ts) {
  if (!lastTs) lastTs = ts;
  const dt = Math.min(0.05, (ts - lastTs) / 1000);
  lastTs = ts;
  const tSec = ts / 1000;

  SLOTS.forEach((slot) => {
    bars[slot].target = computeLiveTarget(slot, tSec);
    const speed = slotLoaded(slot) ? 3.2 : 1.6;
    bars[slot].current += (bars[slot].target - bars[slot].current) * Math.min(1, speed * dt);
    paintBar(slot, bars[slot].current);
  });

  bars.total.target = totalTarget();
  // Si aún no hay nada cargado, total sigue el promedio visual idle (más bajo)
  if (bars.total.target <= 0) {
    const avg =
      SLOTS.reduce((s, k) => s + bars[k].current, 0) / SLOTS.length;
    bars.total.target = avg * 0.35;
  }
  bars.total.current += (bars.total.target - bars.total.current) * Math.min(1, 2.4 * dt);
  paintBar("total", bars.total.current);

  rafId = requestAnimationFrame(tick);
}

function startBars() {
  if (rafId) return;
  lastTs = 0;
  rafId = requestAnimationFrame(tick);
}

function stopBars() {
  if (!rafId) return;
  cancelAnimationFrame(rafId);
  rafId = 0;
}

function syncJarrasAddBtn() {
  const addBtn = $("verifAddJarras");
  if (!addBtn) return;
  const n = state.jarras.length;
  const canAdd = n > 0 && n < MAX_JARRAS;
  addBtn.classList.toggle("is-hidden", !canAdd);
  addBtn.disabled = !canAdd;
  addBtn.textContent =
    n >= MAX_JARRAS ? "Máximo 3 archivos" : `+ Agregar otro (${n}/${MAX_JARRAS})`;
}

function removeJarraAt(index) {
  state.jarras = state.jarras.filter((_, i) => i !== index);
  const addInput = $("verifInputJarrasAdd");
  const mainInput = $("verifInputJarras");
  if (addInput) addInput.value = "";
  if (mainInput) mainInput.value = "";
  setStatus("");
  hideResult();
  syncUi();
}

function appendJarras(fileOrFiles) {
  const incoming = Array.isArray(fileOrFiles) ? fileOrFiles : [fileOrFiles];
  const next = [...state.jarras];
  for (const f of incoming) {
    if (!f) continue;
    if (next.length >= MAX_JARRAS) {
      setStatus(`Jarras: máximo ${MAX_JARRAS} archivos.`, "");
      break;
    }
    const dup = next.some((x) => x.name === f.name && x.size === f.size);
    if (dup) {
      setStatus(`Ya está cargado: ${f.name}`, "");
      continue;
    }
    next.push(f);
  }
  state.jarras = next;
}

function renderFiles(slot, files) {
  const box = $(`verifFiles${cap(slot)}`);
  const clearBtn = $(`verifClear${cap(slot)}`);
  const article = document.querySelector(`.verif-slot[data-slot="${slot}"]`);
  if (!box || !article) return;

  const list = Array.isArray(files) ? files.filter(Boolean) : files ? [files] : [];
  if (!list.length) {
    box.hidden = true;
    box.innerHTML = "";
    article.classList.remove("is-ready");
    clearBtn?.classList.add("is-hidden");
    if (slot === "jarras") syncJarrasAddBtn();
    return;
  }

  box.hidden = false;
  if (slot === "jarras") {
    box.innerHTML = list
      .map(
        (f, i) => `
      <div class="verif-file verif-file--jarra">
        <span class="verif-file__dot" aria-hidden="true"></span>
        <span class="verif-file__idx">${i + 1}/${MAX_JARRAS}</span>
        <span class="verif-file__name" title="${escapeHtml(f.name)}">${escapeHtml(f.name)}</span>
        <span class="verif-file__size">${fmtSize(f.size)}</span>
        <button type="button" class="verif-file__rm" data-jarra-rm="${i}" title="Quitar este archivo">×</button>
      </div>`
      )
      .join("");
    box.querySelectorAll("[data-jarra-rm]").forEach((btn) => {
      btn.addEventListener("click", () => removeJarraAt(Number(btn.dataset.jarraRm)));
    });
    syncJarrasAddBtn();
  } else {
    box.innerHTML = list
      .map(
        (f) => `
      <div class="verif-file">
        <span class="verif-file__dot" aria-hidden="true"></span>
        <span class="verif-file__name" title="${escapeHtml(f.name)}">${escapeHtml(f.name)}</span>
        <span class="verif-file__size">${fmtSize(f.size)}</span>
      </div>`
      )
      .join("");
  }
  article.classList.add("is-ready");
  clearBtn?.classList.remove("is-hidden");
}

function syncUi() {
  renderFiles("agri", state.agri);
  renderFiles("molinete", state.molinete);
  renderFiles("almuerzo", state.almuerzo);
  renderFiles("jarras", state.jarras);

  const ready = Boolean(state.agri && state.molinete);
  const btn = $("btnVerifCorrer");
  if (btn) btn.disabled = !ready;

  const fechaEl = $("verifFechaCruce");
  const hintEl = $("verifFechaHint");
  if (fechaEl && hintEl) {
    if (ready) {
      fechaEl.textContent = "Pendiente";
      hintEl.textContent = "Listo para verificar";
    } else if (state.agri || state.molinete || state.almuerzo || state.jarras.length) {
      fechaEl.textContent = "—";
      hintEl.textContent = "Completa Agri Tracer y Molinete";
    } else {
      fechaEl.textContent = "—";
      hintEl.textContent = "Carga Agri Tracer y Molinete";
    }
  }
}

function clearSlot(slot) {
  if (slot === "jarras") state.jarras = [];
  else state[slot] = null;
  const input = $(`verifInput${cap(slot)}`);
  if (input) input.value = "";
  if (slot === "jarras") {
    const add = $("verifInputJarrasAdd");
    if (add) add.value = "";
  }
  setStatus("");
  hideResult();
  syncUi();
}

function clearAll() {
  state.agri = null;
  state.molinete = null;
  state.almuerzo = null;
  state.jarras = [];
  ["Agri", "Molinete", "Almuerzo", "Jarras"].forEach((id) => {
    const input = $(`verifInput${id}`);
    if (input) input.value = "";
  });
  const add = $("verifInputJarrasAdd");
  if (add) add.value = "";
  setStatus("");
  hideResult();
  syncUi();
}

function hideResult() {
  state.result = null;
  state.tab = "mol-sin-agri";
  state.fundo = "";
  $("verifKpis")?.setAttribute("hidden", "");
  $("verifToolbar")?.setAttribute("hidden", "");
  $("verifTableShell")?.setAttribute("hidden", "");
  const body = $("verifTableBody");
  if (body) body.innerHTML = "";
  const flt = $("verifFltFundo");
  if (flt) {
    flt.innerHTML = `<option value="">Todos los fundos</option>`;
    flt.disabled = true;
  }
  setKpi("verifKpiOk", "0");
  setKpi("verifKpiBad", "0");
  setKpi("verifKpiObs", "0");
  setKpi("verifKpiMolSinAgri", "0");
  setKpi("verifKpiAgriMol", "0");
  const capBtn = $("btnVerifCaptura");
  if (capBtn) capBtn.disabled = true;
  $("verifCaptureMeta")?.setAttribute("hidden", "");
  document.querySelectorAll(".verif-tab").forEach((btn) => {
    btn.classList.toggle("is-active", btn.dataset.verifTab === "mol-sin-agri");
  });
}

function takeExcelFiles(fileList, { multiple = false, max = 1 } = {}) {
  const files = [...(fileList || [])].filter((f) => /\.xlsx?m?$/i.test(f.name) || /sheet|excel/i.test(f.type));
  if (!files.length) {
    setStatus("Solo se aceptan archivos Excel (.xlsx / .xls).", "error");
    return null;
  }
  if (!multiple) return files[0];
  if (files.length > max) {
    setStatus(`Jarras: máximo ${max} archivos. Se tomarán los primeros ${max}.`, "");
    return files.slice(0, max);
  }
  return files;
}

function bindSlot(slot, { multiple = false, max = 1, append = false } = {}) {
  const input = $(`verifInput${cap(slot)}`);
  const drop = $(`verifDrop${cap(slot)}`);
  const clearBtn = $(`verifClear${cap(slot)}`);
  const article = document.querySelector(`.verif-slot[data-slot="${slot}"]`);
  if (!input || !drop || !article) return;

  const applyPicked = (picked) => {
    if (!picked) return;
    if (slot === "jarras" && append) {
      appendJarras(Array.isArray(picked) ? picked : [picked]);
    } else if (slot === "jarras") {
      state.jarras = Array.isArray(picked) ? picked.slice(0, max) : [picked];
    } else {
      state[slot] = picked;
    }
    setStatus("");
    hideResult();
    syncUi();
  };

  input.addEventListener("change", () => {
    const picked = takeExcelFiles(input.files, { multiple, max });
    input.value = "";
    if (!picked) return;
    applyPicked(picked);
  });

  clearBtn?.addEventListener("click", () => clearSlot(slot));

  ["dragenter", "dragover"].forEach((ev) => {
    drop.addEventListener(ev, (e) => {
      e.preventDefault();
      e.stopPropagation();
      article.classList.add("is-dragover");
    });
  });
  ["dragleave", "drop"].forEach((ev) => {
    drop.addEventListener(ev, (e) => {
      e.preventDefault();
      e.stopPropagation();
      article.classList.remove("is-dragover");
    });
  });
  drop.addEventListener("drop", (e) => {
    const room = slot === "jarras" ? Math.max(1, MAX_JARRAS - state.jarras.length) : max;
    const picked = takeExcelFiles(e.dataTransfer?.files, {
      multiple: slot === "jarras",
      max: slot === "jarras" ? room : max
    });
    if (!picked) return;
    if (slot === "jarras" && state.jarras.length) {
      appendJarras(Array.isArray(picked) ? picked : [picked]);
      setStatus("");
      hideResult();
      syncUi();
      return;
    }
    applyPicked(picked);
  });
}

function bindJarrasAdd() {
  const addBtn = $("verifAddJarras");
  const addInput = $("verifInputJarrasAdd");
  if (!addBtn || !addInput) return;

  addBtn.addEventListener("click", () => {
    if (state.jarras.length >= MAX_JARRAS) {
      setStatus(`Jarras: máximo ${MAX_JARRAS} archivos.`, "");
      return;
    }
    addInput.value = "";
    addInput.click();
  });

  addInput.addEventListener("change", () => {
    const picked = takeExcelFiles(addInput.files, { multiple: false, max: 1 });
    addInput.value = "";
    if (!picked) return;
    appendJarras(picked);
    setStatus("");
    hideResult();
    syncUi();
  });
}

function setKpi(id, v) {
  const el = $(id);
  if (el) el.textContent = String(v);
}

function fillFundoFilter(fundos) {
  const flt = $("verifFltFundo");
  if (!flt) return;
  const cur = state.fundo || "";
  const list = fundos || [];
  flt.innerHTML =
    `<option value="">Todos los fundos</option>` +
    list.map((f) => `<option value="${escapeHtml(f)}">${escapeHtml(f)}</option>`).join("");
  flt.value = cur && list.includes(cur) ? cur : "";
  state.fundo = flt.value;
  flt.disabled = list.length === 0;
}

function rowsForTab(result) {
  if (!result) return [];
  // 1) Molinete con marcaje y NO tareado en Agri
  if (state.tab === "mol-sin-agri") return result.molineteSinAgri || [];
  // 2) Otros errores (todo menos Molinete-sin-Agri)
  if (state.tab === "otros" || state.tab === "inc") return result.otrosErrores || [];
  // 3) Observaciones de horario / marcaje vacío
  if (state.tab === "obs") return result.observaciones || [];
  // 4) Conformes
  if (state.tab === "ok") return result.conformes || [];
  return result.otrosErrores || [];
}

function tabLabel() {
  const map = {
    "mol-sin-agri": "Molinete sin Agri",
    otros: "Otros errores",
    inc: "Otros errores",
    obs: "Observaciones",
    ok: "Conformes"
  };
  return map[state.tab] || "Verificación";
}

function timeCell(value, kind = "agri") {
  const v = value && value !== "—" ? String(value) : "";
  const kindCls = kind === "mol" ? " verif-td-time--mol" : " verif-td-time--agri";
  if (!v) {
    return `<td class="verif-td-time${kindCls} is-empty" title="Sin marcaje">—</td>`;
  }
  return `<td class="verif-td-time${kindCls}">${escapeHtml(v)}</td>`;
}

function totalCell(value) {
  const v = value && value !== "—" ? String(value) : "—";
  const is96 = v === "9.6";
  return `<td class="verif-td-total${is96 ? " is-96" : ""}">${escapeHtml(v)}</td>`;
}

function syncCaptureMeta() {
  const meta = $("verifCaptureMeta");
  const title = $("verifCaptureTitle");
  const sub = $("verifCaptureSub");
  const result = state.result;
  if (!meta || !title || !sub || !result) return;
  meta.hidden = false;
  const n = rowsForTab(result).filter((r) =>
    state.fundo ? String(r.fundo || "") === state.fundo : true
  ).length;
  title.textContent = `QBerries · Verificación · ${tabLabel()}`;
  sub.innerHTML = [
    `<span>Fecha cruce: <strong>${escapeHtml(result.fechaCruce || "—")}</strong></span>`,
    `<span>Fundo: <strong>${escapeHtml(state.fundo || "Todos")}</strong></span>`,
    `<span>Filas en vista: <strong>${n}</strong></span>`,
    `<span>Molinete sin Agri: <strong>${result.totalMolineteSinAgri || 0}</strong></span>`,
    `<span>Otros errores: <strong>${result.totalOtrosErrores || 0}</strong></span>`,
    `<span>Observaciones: <strong>${result.totalObservaciones || 0}</strong></span>`,
    `<span>Conformes: <strong>${result.totalConformes}</strong></span>`,
    `<span>Generado: <strong>${escapeHtml(new Date().toLocaleString("es-PE"))}</strong></span>`
  ].join(" · ");
}

function paintTable() {
  const result = state.result;
  const shell = $("verifTableShell");
  const body = $("verifTableBody");
  if (!shell || !body || !result) return;
  shell.hidden = false;

  let rows = rowsForTab(result);
  if (state.fundo) {
    rows = rows.filter((r) => String(r.fundo || "") === state.fundo);
  }

  syncCaptureMeta();

  if (!rows.length) {
    body.innerHTML = `<tr><td colspan="11" class="verif-table__empty">Sin registros en esta vista.</td></tr>`;
    return;
  }

  body.innerHTML = rows
    .map((r) => {
      const cls =
        r.tipo === "ok"
          ? "is-ok"
          : r.tipo === "ok-obs" || r.tipo === "horario"
            ? "is-warn"
            : "is-bad";
      return `
      <tr class="${cls}">
        <td>${escapeHtml(r.dni)}</td>
        <td class="verif-td-name">${escapeHtml(r.trabajador || "—")}</td>
        <td class="verif-td-name">${escapeHtml(r.supervisor || "—")}</td>
        <td>${escapeHtml(r.fundo || "—")}</td>
        <td>${escapeHtml(r.fecha || "—")}</td>
        ${timeCell(r.agriIni, "agri")}
        ${timeCell(r.agriFin, "agri")}
        ${timeCell(r.molIni, "mol")}
        ${timeCell(r.molFin, "mol")}
        ${totalCell(r.horaTotal)}
        <td class="verif-td-detail">${escapeHtml(r.detalle || "—")}</td>
      </tr>`;
    })
    .join("");
}

async function onTomarImagen() {
  if (!state.result) {
    setStatus("Primero ejecuta Verificar para generar la vista.", "error");
    return;
  }
  if (typeof window.html2canvas !== "function") {
    setStatus("No se pudo cargar html2canvas para la captura.", "error");
    return;
  }

  const area = $("verifCaptureArea");
  const btn = $("btnVerifCaptura");
  if (!area) return;

  const wrap = area.querySelector(".verif-table-wrap");
  const prevMax = wrap?.style.maxHeight;

  syncCaptureMeta();
  area.classList.add("is-capturing");
  if (wrap) wrap.style.maxHeight = "none";

  if (btn) {
    btn.disabled = true;
    btn.textContent = "Capturando…";
  }
  setStatus(`Capturando pestaña “${tabLabel()}”…`, "");

  // Esperar paint con tipografía ordenada (sin sticky / ellipsis)
  await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));

  try {
    const canvas = await window.html2canvas(area, {
      backgroundColor: "#ffffff",
      scale: 2,
      useCORS: true,
      logging: false,
      scrollX: 0,
      scrollY: 0,
      windowWidth: area.scrollWidth,
      windowHeight: area.scrollHeight
    });
    const stamp = new Date().toISOString().slice(0, 19).replace(/[:T]/g, "-");
    const slug = tabLabel()
      .toLowerCase()
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "")
      .replace(/[^a-z0-9]+/g, "-")
      .replace(/^-|-$/g, "");
    const fundoSlug = state.fundo
      ? `-${state.fundo
          .toLowerCase()
          .normalize("NFD")
          .replace(/[\u0300-\u036f]/g, "")
          .replace(/[^a-z0-9]+/g, "-")}`
      : "";
    const name = `QBerries-verificacion-${slug}${fundoSlug}-${stamp}.png`;

    const link = document.createElement("a");
    link.download = name;
    link.href = canvas.toDataURL("image/png");
    link.click();

    const n = rowsForTab(state.result).filter((r) =>
      state.fundo ? String(r.fundo || "") === state.fundo : true
    ).length;
    setStatus(
      `Imagen guardada: ${name} · pestaña ${tabLabel()} · ${n} fila(s)` +
        (state.fundo ? ` · fundo ${state.fundo}` : ""),
      "ok"
    );
  } catch (err) {
    console.error(err);
    setStatus(err?.message || "Error al capturar la imagen.", "error");
  } finally {
    area.classList.remove("is-capturing");
    if (wrap) wrap.style.maxHeight = prevMax || "";
    if (btn) {
      btn.disabled = false;
      btn.textContent = "Tomar imagen";
    }
  }
}

function renderCruceResult(result) {
  state.result = result;

  const fechaEl = $("verifFechaCruce");
  const hintEl = $("verifFechaHint");
  if (fechaEl) fechaEl.textContent = result.fechaCruce || "—";
  if (hintEl) {
    hintEl.textContent = result.fechaCruce
      ? result.fechaAyer
        ? `Solo verifica ${result.fechaCruce} · supervisor/fundo del ${result.fechaAyer} si falta`
        : `Solo verifica ${result.fechaCruce} (DNI + Fecha)`
      : "No se pudo determinar la fecha";
  }

  const kpis = $("verifKpis");
  if (kpis) kpis.hidden = false;
  const toolbar = $("verifToolbar");
  if (toolbar) toolbar.hidden = false;
  const capBtn = $("btnVerifCaptura");
  if (capBtn) capBtn.disabled = false;

  setKpi("verifKpiMolSinAgri", result.totalMolineteSinAgri || 0);
  setKpi("verifKpiOk", result.totalConformes);
  setKpi("verifKpiBad", result.totalOtrosErrores || 0);
  setKpi("verifKpiObs", result.totalObservaciones || 0);
  setKpi(
    "verifKpiAgriMol",
    `${result.counts.agri}/${result.counts.molinete}`
  );

  fillFundoFilter(result.fundos || []);
  if (result.totalMolineteSinAgri > 0) state.tab = "mol-sin-agri";
  else if (result.totalOtrosErrores > 0) state.tab = "otros";
  else if (result.totalObservaciones > 0) state.tab = "obs";
  else state.tab = "ok";
  document.querySelectorAll(".verif-tab").forEach((btn) => {
    btn.classList.toggle("is-active", btn.dataset.verifTab === state.tab);
  });
  paintTable();
}

async function ensureEmpleadosCatalog() {
  if (state.empleadosDnis.size) return state.empleadosDnis;
  try {
    const res = await fetch(`${EMPLEADOS_URL}?v=20261208empleados1`, {
      cache: "no-store"
    });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    const json = await res.json();
    const list = Array.isArray(json.dnis)
      ? json.dnis
      : (json.people || []).map((p) => p.dni);
    state.empleadosDnis = new Set(
      list.map((d) => String(d || "").replace(/\D/g, "")).filter((d) => d.length === 8)
    );
  } catch (err) {
    console.warn("Catálogo empleados LICAPA no cargó:", err);
    state.empleadosDnis = new Set();
  }
  return state.empleadosDnis;
}

async function onVerificar() {
  if (state.busy) return;
  if (!state.agri || !state.molinete) {
    setStatus("Faltan bases obligatorias: Agri Tracer y Molinete.", "error");
    return;
  }

  const btn = $("btnVerifCorrer");
  state.busy = true;
  if (btn) {
    btn.disabled = true;
    btn.textContent = "Cruzando…";
  }
  setStatus("Leyendo Excel y cruzando DNI + Fecha…", "");

  try {
    await ensureEmpleadosCatalog();
    const parsed = {
      agri: await parseAgriFile(state.agri),
      molinete: await parseMolineteFile(state.molinete),
      almuerzo: null,
      jarras: null
    };
    if (state.almuerzo) parsed.almuerzo = await parseAlmuerzoFile(state.almuerzo);
    if (state.jarras.length) parsed.jarras = await parseJarrasFiles(state.jarras);

    const result = runCruce(parsed, { empleadosDnis: state.empleadosDnis });
    renderCruceResult(result);

    const kind = result.totalInconsistencias ? "" : "ok";
    setStatus(
      `Cruce ${result.fechaCruce || "sin fecha"} · ` +
        `${result.totalMolineteSinAgri || 0} Molinete sin Agri · ` +
        `${result.totalOtrosErrores || 0} otros errores · ` +
        `${result.totalObservaciones || 0} observaciones · ` +
        `${result.totalConformes} conformes` +
        (parsed.almuerzo ? ` · Almuerzo ${result.counts.almuerzo}` : "") +
        (parsed.jarras ? ` · Jarras ${result.counts.jarras}` : ""),
      kind
    );
  } catch (err) {
    console.error(err);
    setStatus(err?.message || "Error al cruzar las bases.", "error");
  } finally {
    state.busy = false;
    if (btn) {
      btn.textContent = "Verificar";
      btn.disabled = !(state.agri && state.molinete);
    }
  }
}

function onRoute() {
  const view = document.getElementById("viewVerificacion");
  if (view && !view.hidden) startBars();
  else stopBars();
}

function init() {
  if (window.__QB_VERIF_INIT__) return;
  window.__QB_VERIF_INIT__ = true;

  bindSlot("agri");
  bindSlot("molinete");
  bindSlot("almuerzo");
  bindSlot("jarras", { multiple: false, max: 1, append: true });
  bindJarrasAdd();
  ensureEmpleadosCatalog();

  $("btnVerifLimpiar")?.addEventListener("click", clearAll);
  $("btnVerifCorrer")?.addEventListener("click", onVerificar);
  $("btnVerifCaptura")?.addEventListener("click", onTomarImagen);

  $("verifFltFundo")?.addEventListener("change", (e) => {
    state.fundo = e.target.value || "";
    paintTable();
  });
  document.querySelectorAll(".verif-tab").forEach((btn) => {
    btn.addEventListener("click", () => {
      state.tab = btn.dataset.verifTab || "inc";
      document.querySelectorAll(".verif-tab").forEach((b) => {
        b.classList.toggle("is-active", b === btn);
      });
      paintTable();
    });
  });

  window.addEventListener("qb:route-changed", onRoute);
  window.addEventListener("hashchange", onRoute);
  document.addEventListener("visibilitychange", () => {
    if (document.hidden) stopBars();
    else onRoute();
  });

  syncUi();
  onRoute();
}

if (document.readyState === "loading") {
  document.addEventListener("DOMContentLoaded", init);
} else {
  init();
}
