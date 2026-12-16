/**
 * Verificación · import 4 bases + cruce DNI+Fecha.
 */

import {
  parseAgriFile,
  parseMolineteFile,
  parseAlmuerzoFile,
  parseJarrasFiles
} from "./verificacion-parser.js?v=20261216jar1";
import { runCruce } from "./verificacion-rules.js?v=20261216jar1";

const MAX_JARRAS = 3;
const SLOTS = ["agri", "molinete", "almuerzo", "jarras"];
const EMPLEADOS_URL = "./data/empleados-licapa.json";

const state = {
  agri: null,
  molinete: null,
  almuerzo: null,
  jarras: [],
  horas: null,
  lastParsed: null,
  result: null,
  busy: false,
  tab: "mol-sin-agri",
  fundo: "",
  actividad: "",
  area: "",
  supervisor: "",
  slotFechas: { agri: null, molinete: null, almuerzo: null, jarras: null },
  empleadosDnis: new Set(),
  empleadosByDni: new Map()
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
  const base = "verif-status verif-actions__status";
  if (!msg) {
    el.hidden = true;
    el.textContent = "";
    el.className = base;
    return;
  }
  el.hidden = false;
  el.textContent = msg;
  el.className = `${base}${kind ? ` is-${kind}` : ""}`;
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
  if (!el) return;

  const rounded = Math.round(value * 100) / 100;
  el.dataset.barPct = String(rounded);
  el.style.width = `${rounded}%`;
  el.classList.toggle("is-live", rounded > 0.05 && rounded < 99.5);
  el.classList.toggle("is-full", rounded >= 99.5);
  // Sin números %: solo se mueve la barra
}

/**
 * Idle: onda lenta 8–24% sin archivo.
 * Con archivo: sube despacio al 100%.
 */
function computeLiveTarget(slot, tSec) {
  const hard = slotTarget(slot);
  if (hard > 0) return hard;
  const b = bars[slot];
  const wave = (Math.sin(tSec * 0.28 + b.phase) + 1) / 2; // 0..1 · más lento
  return 8 + wave * 16; // ~8% .. 24%
}

function tick(ts) {
  if (!lastTs) lastTs = ts;
  const dt = Math.min(0.05, (ts - lastTs) / 1000);
  lastTs = ts;
  const tSec = ts / 1000;

  SLOTS.forEach((slot) => {
    bars[slot].target = computeLiveTarget(slot, tSec);
    // Lerp suave: sube/baja lento (sin números saltando)
    const speed = slotLoaded(slot) ? 0.85 : 0.38;
    bars[slot].current += (bars[slot].target - bars[slot].current) * Math.min(1, speed * dt);
    paintBar(slot, bars[slot].current);
  });

  bars.total.target = totalTarget();
  if (bars.total.target <= 0) {
    const avg =
      SLOTS.reduce((s, k) => s + bars[k].current, 0) / SLOTS.length;
    bars.total.target = avg * 0.35;
  }
  bars.total.current += (bars.total.target - bars.total.current) * Math.min(1, 0.55 * dt);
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
  refreshSlotFecha("jarras");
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

function sortFechasAsc(fechas) {
  return [...new Set((fechas || []).filter(Boolean))].sort((a, b) => {
    const pa = String(a).split("/");
    const pb = String(b).split("/");
    const da = new Date(Number(pa[2]), Number(pa[1]) - 1, Number(pa[0]));
    const db = new Date(Number(pb[2]), Number(pb[1]) - 1, Number(pb[0]));
    return da - db;
  });
}

function formatFechaRango(fechas) {
  const list = sortFechasAsc(fechas);
  if (!list.length) return "";
  if (list.length === 1) return `Fecha: ${list[0]}`;
  return `Desde ${list[0]} · Hasta ${list[list.length - 1]}`;
}

function paintSlotFecha(slot, fechas) {
  const el = $(`verifFecha${cap(slot)}`);
  if (!el) return;
  const txt = formatFechaRango(fechas);
  if (!txt) {
    el.hidden = true;
    el.textContent = "";
    state.slotFechas[slot] = null;
    return;
  }
  state.slotFechas[slot] = sortFechasAsc(fechas);
  el.hidden = false;
  el.textContent = txt;
}

async function refreshSlotFecha(slot) {
  const el = $(`verifFecha${cap(slot)}`);
  try {
    if (slot === "agri" && state.agri) {
      if (el) {
        el.hidden = false;
        el.textContent = "Leyendo fechas…";
      }
      const parsed = await parseAgriFile(state.agri);
      paintSlotFecha("agri", parsed.fechas || []);
      return;
    }
    if (slot === "molinete" && state.molinete) {
      if (el) {
        el.hidden = false;
        el.textContent = "Leyendo fechas…";
      }
      const parsed = await parseMolineteFile(state.molinete);
      paintSlotFecha("molinete", parsed.fechas || []);
      return;
    }
    if (slot === "almuerzo" && state.almuerzo) {
      if (el) {
        el.hidden = false;
        el.textContent = "Leyendo fechas…";
      }
      const parsed = await parseAlmuerzoFile(state.almuerzo);
      paintSlotFecha("almuerzo", parsed.fechas || (parsed.fechaReporte ? [parsed.fechaReporte] : []));
      return;
    }
    if (slot === "jarras" && state.jarras.length) {
      if (el) {
        el.hidden = false;
        el.textContent = "Leyendo Jarras…";
      }
      const parsed = await parseJarrasFiles(state.jarras);
      const nFiles = parsed.files || state.jarras.length;
      const nPeople = parsed.count || parsed.people?.length || 0;
      paintSlotFecha("jarras", parsed.fechas || []);
      if (el && !el.hidden) {
        const base = el.textContent;
        el.textContent = `${base} · ${nFiles} archivo(s) · ${nPeople} DNI`;
      }
      setStatus(
        nPeople > 0
          ? `Jarras OK: ${nFiles} archivo(s) · ${nPeople} personas (DNI col. H). Pulsa Verificar.`
          : `Jarras: ${nFiles} archivo(s) pero 0 DNI en col. H/CI. Revisa el Excel Produccion_Licapa.`,
        nPeople > 0 ? "ok" : "error"
      );
      return;
    }
    paintSlotFecha(slot, []);
  } catch (err) {
    if (el) {
      el.hidden = false;
      el.textContent = "Fecha: no leída";
    }
    console.warn(`Fecha slot ${slot}:`, err);
  }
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
    paintSlotFecha(slot, []);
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

/**
 * Almuerzo nunca es obligatorio.
 * Verificar: Asistencia + CAS, o Asistencia + Jarras (CAS se puede omitir).
 */
function canVerify() {
  return Boolean(state.agri && (state.molinete || state.jarras.length));
}

function emptyMolinete() {
  return { people: [], fechas: [], count: 0 };
}

function syncOptionalSlotWarnings() {
  const show = state.tab === "verificacion" || state.tab === "jarras" || state.tab === "almuerzo";
  const almuerzo = document.querySelector('.verif-slot[data-slot="almuerzo"]');
  const jarras = document.querySelector('.verif-slot[data-slot="jarras"]');
  if (almuerzo) almuerzo.classList.remove("is-missing");
  if (jarras) {
    jarras.classList.toggle("is-missing", show && state.jarras.length === 0);
    if (state.jarras.length) jarras.classList.remove("is-missing");
  }
}

function syncUi() {
  renderFiles("agri", state.agri);
  renderFiles("molinete", state.molinete);
  renderFiles("almuerzo", state.almuerzo);
  renderFiles("jarras", state.jarras);

  // Verificar: Asistencia + CAS, o Asistencia + Jarras. Almuerzo nunca bloquea.
  const ready = canVerify();
  const btn = $("btnVerifCorrer");
  if (btn) {
    btn.disabled = !ready;
    btn.title = ready
      ? state.molinete
        ? "Cruza Asistencia + CAS" +
          (state.jarras.length ? " + Jarras" : "") +
          (state.almuerzo ? " + Almuerzo" : " (Almuerzo omitido OK)")
        : "Cruza Asistencia + Jarras · muestra si todo OK o falta gente"
      : "Sube Asistencia + CAS, o Asistencia + Jarras, para verificar";
  }
  syncOptionalSlotWarnings();
}

function clearSlot(slot) {
  if (slot === "jarras") state.jarras = [];
  else state[slot] = null;
  state.slotFechas[slot] = null;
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

function syncHorasUi() {
  const nameEl = $("verifHorasFileName");
  const clearBtn = $("btnVerifHorasClear");
  if (nameEl) {
    nameEl.textContent = state.horas?.name || "Sin archivo";
    nameEl.classList.toggle("is-on", Boolean(state.horas));
  }
  clearBtn?.classList.toggle("is-hidden", !state.horas);
}

function clearHoras() {
  state.horas = null;
  const input = $("verifInputHoras");
  if (input) input.value = "";
  syncHorasUi();
  if (state.lastParsed) {
    state.lastParsed = { ...state.lastParsed, horas: null };
    const result = runCruce(state.lastParsed, {
      empleadosDnis: state.empleadosDnis,
      empleadosByDni: state.empleadosByDni,
      casLoaded: Boolean(state.molinete)
    });
    renderCruceResult(result);
    setStatus(
      `Cruce ${result.fechaCruce || "sin fecha"} · sin Reporte de Horas · ` +
        `${result.totalMolineteSinAgri || 0} CAS SIN TAREO · ` +
        `${result.totalOtrosErrores || 0} TAREO SIN CAS · ` +
        `${result.totalEmpleadosSinCas || 0} Empleados sin CAS · ` +
        `${result.totalObservaciones || 0} obs.`,
      result.totalInconsistencias ? "" : "ok"
    );
  }
}

function clearAll() {
  state.agri = null;
  state.molinete = null;
  state.almuerzo = null;
  state.jarras = [];
  state.horas = null;
  state.lastParsed = null;
  state.slotFechas = { agri: null, molinete: null, almuerzo: null, jarras: null };
  ["Agri", "Molinete", "Almuerzo", "Jarras"].forEach((id) => {
    const input = $(`verifInput${id}`);
    if (input) input.value = "";
  });
  const add = $("verifInputJarrasAdd");
  if (add) add.value = "";
  const horasInput = $("verifInputHoras");
  if (horasInput) horasInput.value = "";
  syncHorasUi();
  setStatus("");
  hideResult();
  syncUi();
}

function hideResult() {
  state.result = null;
  state.tab = "mol-sin-agri";
  state.fundo = "";
  state.actividad = "";
  state.area = "";
  state.supervisor = "";
  $("verifToolbar")?.setAttribute("hidden", "");
  $("verifTableShell")?.setAttribute("hidden", "");
  const body = $("verifTableBody");
  if (body) body.innerHTML = "";
  const flt = $("verifFltFundo");
  if (flt) {
    flt.innerHTML = `<option value="">Todos los fundos</option>`;
    flt.disabled = true;
  }
  const fltAct = $("verifFltActividad");
  if (fltAct) {
    fltAct.innerHTML = `<option value="">Todas las actividades</option>`;
    fltAct.disabled = true;
  }
  const fltArea = $("verifFltArea");
  if (fltArea) {
    fltArea.innerHTML = `<option value="">Todas las áreas</option>`;
    fltArea.disabled = true;
  }
  const fltSup = $("verifFltSupervisor");
  if (fltSup) {
    fltSup.innerHTML = `<option value="">Todos los supervisores</option>`;
    fltSup.disabled = true;
  }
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
    refreshSlotFecha(slot);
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
      refreshSlotFecha("jarras");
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
    refreshSlotFecha("jarras");
  });
}

let verifFillingFilters = false;

function fillSelectStable(flt, list, blankLabel, cur) {
  if (!flt) return "";
  const vals = list || [];
  const next = cur && vals.includes(cur) ? cur : "";
  const nextSig = `${blankLabel}\u0001${vals.join("\u0001")}\u0001${next}`;
  const curSig = `${flt.options[0]?.textContent || ""}\u0001${[...flt.options]
    .slice(1)
    .map((o) => o.value)
    .join("\u0001")}\u0001${flt.value}`;
  if (curSig === nextSig) {
    flt.disabled = vals.length === 0;
    return next;
  }
  verifFillingFilters = true;
  try {
    flt.innerHTML =
      `<option value="">${blankLabel}</option>` +
      vals.map((v) => `<option value="${escapeHtml(v)}">${escapeHtml(v)}</option>`).join("");
    flt.value = next;
    flt.disabled = vals.length === 0;
  } finally {
    verifFillingFilters = false;
  }
  return next;
}

function fillFundoFilter(fundos) {
  const list = (fundos || []).filter((f) => {
    const s = String(f || "").trim();
    return s && s !== "—" && s !== "-" && s !== "–";
  });
  state.fundo = fillSelectStable($("verifFltFundo"), list, "Todos los fundos", state.fundo || "");
}

function fillActividadFilter(actividades) {
  state.actividad = fillSelectStable(
    $("verifFltActividad"),
    actividades || [],
    "Todas las actividades",
    state.actividad || ""
  );
}

function fillAreaFilter(areas) {
  state.area = fillSelectStable(
    $("verifFltArea"),
    areas || [],
    "Todas las áreas",
    state.area || ""
  );
}

function fillSupervisorFilter(supervisores) {
  state.supervisor = fillSelectStable(
    $("verifFltSupervisor"),
    supervisores || [],
    "Todos los supervisores",
    state.supervisor || ""
  );
}

function collectFilterValues(rows, key, reject) {
  const set = new Set();
  (rows || []).forEach((r) => {
    const s = String(r[key] || "").trim();
    if (!s || reject?.(s)) return;
    set.add(s);
  });
  return [...set].sort((a, b) => a.localeCompare(b, "es"));
}

/** Área / Fundo / Actividad / Supervisor según la pestaña FILTRADOS activa. */
function syncFiltersFromTab() {
  const fltWrap = document.querySelector('label[for="verifFltSupervisor"]');
  if (fltWrap) fltWrap.hidden = false;
  const result = state.result;
  if (!result) {
    fillAreaFilter([]);
    fillFundoFilter([]);
    fillActividadFilter([]);
    fillSupervisorFilter([]);
    return;
  }
  const rows = rowsForTab(result);
  const rejectDash = (s) => s === "—" || s === "-" || s === "–";
  const rejectSup = (s) => rejectDash(s) || s.toUpperCase() === "EMPLEADO";
  fillAreaFilter(collectFilterValues(rows, "area", rejectDash));
  fillFundoFilter(collectFilterValues(rows, "fundo", rejectDash));
  fillActividadFilter(collectFilterValues(rows, "actividad", rejectDash));
  fillSupervisorFilter(collectFilterValues(rows, "supervisor", rejectSup));
}

function rowMatchesFilters(r) {
  if (state.area && String(r.area || "") !== state.area) return false;
  if (state.fundo && String(r.fundo || "") !== state.fundo) return false;
  if (state.actividad && String(r.actividad || "") !== state.actividad) return false;
  if (state.supervisor && String(r.supervisor || "") !== state.supervisor) return false;
  return true;
}

function rowsForTab(result) {
  if (!result) return [];
  if (state.tab === "mol-sin-agri") return result.molineteSinAgri || [];
  if (state.tab === "otros" || state.tab === "inc") return result.otrosErrores || [];
  if (state.tab === "emp-sin-cas") return result.empleadosSinCas || [];
  if (state.tab === "verificacion" || state.tab === "jarras" || state.tab === "almuerzo") {
    return result.verificacionExtra || [];
  }
  if (state.tab === "obs") return result.observaciones || [];
  return result.otrosErrores || [];
}

function tabLabel() {
  const map = {
    "mol-sin-agri": "CAS SIN TAREO",
    "emp-sin-cas": "Empleados",
    otros: "TAREO SIN CAS",
    inc: "TAREO SIN CAS",
    verificacion: "Verificación",
    jarras: "Verificación",
    almuerzo: "Verificación",
    obs: "Observaciones"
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
  const n = rowsForTab(result).filter(rowMatchesFilters).length;
  title.textContent = `QBerries · Verificación · ${tabLabel()}`;
  sub.innerHTML = [
    `<span>Fecha cruce: <strong>${escapeHtml(result.fechaCruce || "—")}</strong></span>`,
    `<span>Fundo: <strong>${escapeHtml(state.fundo || "Todos")}</strong></span>`,
    `<span>Supervisor: <strong>${escapeHtml(state.supervisor || "Todos")}</strong></span>`,
    `<span>Actividad: <strong>${escapeHtml(state.actividad || "Todas")}</strong></span>`,
    `<span>Filas en vista: <strong>${n}</strong></span>`,
    `<span>Área: <strong>${escapeHtml(state.area || "Todas")}</strong></span>`,
    `<span>CAS SIN TAREO: <strong>${result.totalMolineteSinAgri || 0}</strong></span>`,
    `<span>TAREO SIN CAS: <strong>${result.totalOtrosErrores || 0}</strong></span>`,
    `<span>Empleados: <strong>${result.totalEmpleadosSinCas || 0}</strong></span>`,
    result.jarrasTotal > 0
      ? `<span>Jarras vs AgriTracer: <strong>${result.jarrasOk || 0}/${result.jarrasTotal}${
          result.jarrasSinTareo ? ` · ${result.jarrasSinTareo} sin tareo` : " · OK"
        }</strong></span>`
      : `<span>Verificación (Jarras+Almuerzo): <strong>${result.totalVerificacionExtra || 0}</strong></span>`,
    `<span>Observaciones: <strong>${result.totalObservaciones || 0}</strong></span>`,
    state.horas
      ? `<span>Reporte Horas: <strong>${escapeHtml(state.horas.name)}</strong></span>`
      : `<span>Reporte Horas: <strong>no cargado</strong></span>`,
    `<span>Generado: <strong>${escapeHtml(new Date().toLocaleString("es-PE"))}</strong></span>`
  ].join(" · ");
}

function syncTableHead() {
  const thead = document.querySelector("#verifTable thead tr");
  if (!thead) return;
  const empMode = state.tab === "emp-sin-cas";
  thead.innerHTML = empMode
    ? `
      <th>DNI</th>
      <th>Trabajador</th>
      <th>Supervisor</th>
      <th>Fundo</th>
      <th>Área</th>
      <th>Fecha</th>
      <th class="verif-th-mol">Cas ini</th>
      <th class="verif-th-mol">Cas fin</th>
      <th>Hora total</th>
      <th>Detalle</th>`
    : `
      <th>DNI</th>
      <th>Trabajador</th>
      <th>Supervisor</th>
      <th>Fundo</th>
      <th>Área</th>
      <th>Actividad</th>
      <th>Fecha</th>
      <th class="verif-th-agri">Asis. ini</th>
      <th class="verif-th-agri">Asis. fin</th>
      <th class="verif-th-mol">Cas ini</th>
      <th class="verif-th-mol">Cas fin</th>
      <th>Hora total</th>
      <th>Detalle</th>`;
  document.getElementById("verifTable")?.classList.toggle("verif-table--empleados", empMode);
}

let paintBusy = false;

function paintTable() {
  if (paintBusy || verifFillingFilters) return;
  const result = state.result;
  const shell = $("verifTableShell");
  const body = $("verifTableBody");
  if (!shell || !body || !result) return;
  paintBusy = true;
  shell.hidden = false;

  try {
  syncFiltersFromTab();
  let rows = rowsForTab(result).filter(rowMatchesFilters);
  const empMode = state.tab === "emp-sin-cas";
  syncTableHead();
  syncCaptureMeta();

  if (!rows.length) {
    const cols = empMode ? 10 : 13;
    let emptyMsg = "Sin registros en esta vista.";
    if (state.tab === "verificacion" || state.tab === "jarras" || state.tab === "almuerzo") {
      const jt = result.jarrasTotal || 0;
      const jo = result.jarrasOk || 0;
      const at = result.almuerzoTotal || 0;
      const ao = result.almuerzoOk || 0;
      if (jt === 0 && at === 0) {
        emptyMsg = state.jarras.length
          ? `Se subieron ${state.jarras.length} archivo(s) Jarras pero no se leyeron DNIs (col. H = CI). Revisa Produccion_Licapa y vuelve a Verificar.`
          : "Sin Excel de Jarras (ni Almuerzo). Sube Jarras (DNI col. H) para cruzar vs Asistencia.";
      } else if (result.verificacionOk) {
        const parts = [];
        if (jt > 0) {
          parts.push(
            `Todo correcto · ${jo}/${jt} personas de Jarras están en Asistencia`
          );
        }
        if (at > 0) {
          parts.push(`Almuerzo: Todo correcto · ${ao}/${at}`);
        }
        emptyMsg = parts.join(" · ") || "Todo correcto.";
      } else {
        emptyMsg = "Hay filtros que ocultan las personas que faltan. Quita Área / Fundo / Actividad / Supervisor.";
      }
    }
    const okCls =
      (state.tab === "verificacion" || state.tab === "jarras" || state.tab === "almuerzo") &&
      result.verificacionOk &&
      ((result.jarrasTotal || 0) > 0 || (result.almuerzoTotal || 0) > 0)
        ? " verif-table__empty--ok"
        : "";
    body.innerHTML = `<tr><td colspan="${cols}" class="verif-table__empty${okCls}">${escapeHtml(emptyMsg)}</td></tr>`;
    return;
  }

  body.innerHTML = rows
    .map((r) => {
      const cls =
        r.tipo === "ok"
          ? "is-ok"
          : r.tipo === "ok-obs" || r.tipo === "horario" || r.tipo === "empleado-marco-cas"
            ? "is-warn"
            : "is-bad";
      const fundoShow = r.fundo && r.fundo !== "—" ? r.fundo : "—";
      const areaShow = r.area && r.area !== "—" ? r.area : "—";
      if (empMode) {
        return `
      <tr class="${cls}">
        <td>${escapeHtml(r.dni)}</td>
        <td class="verif-td-name">${escapeHtml(r.trabajador || "—")}</td>
        <td class="verif-td-name">${escapeHtml(r.supervisor || "—")}</td>
        <td class="verif-td-fundo">${escapeHtml(fundoShow)}</td>
        <td>${escapeHtml(areaShow)}</td>
        <td>${escapeHtml(r.fecha || "—")}</td>
        ${timeCell(r.molIni, "mol")}
        ${timeCell(r.molFin, "mol")}
        ${totalCell(r.horaTotal)}
        <td class="verif-td-detail">${escapeHtml(r.detalle || "—")}</td>
      </tr>`;
      }
      return `
      <tr class="${cls}">
        <td>${escapeHtml(r.dni)}</td>
        <td class="verif-td-name">${escapeHtml(r.trabajador || "—")}</td>
        <td class="verif-td-name">${escapeHtml(r.supervisor || "—")}</td>
        <td class="verif-td-fundo">${escapeHtml(fundoShow)}</td>
        <td>${escapeHtml(areaShow)}</td>
        <td class="verif-td-name">${escapeHtml(r.actividad || "—")}</td>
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
  } finally {
    paintBusy = false;
  }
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

    const n = rowsForTab(state.result).filter(rowMatchesFilters).length;
    setStatus(
      `Imagen guardada: ${name} · pestaña ${tabLabel()} · ${n} fila(s)` +
        (state.fundo ? ` · fundo ${state.fundo}` : "") +
        (state.actividad ? ` · act. ${state.actividad}` : ""),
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

  const toolbar = $("verifToolbar");
  if (toolbar) toolbar.hidden = false;
  const capBtn = $("btnVerifCaptura");
  if (capBtn) capBtn.disabled = false;

  state.area = "";
  state.fundo = "";
  state.actividad = "";
  state.supervisor = "";
  // Jarras cargado: abrir Verificación con OK o gente que falta
  if (state.jarras.length || (result.jarrasTotal || 0) > 0) {
    state.tab = "verificacion";
  } else if (result.totalMolineteSinAgri > 0) state.tab = "mol-sin-agri";
  else if (result.totalOtrosErrores > 0) state.tab = "otros";
  else if (result.totalEmpleadosSinCas > 0) state.tab = "emp-sin-cas";
  else if (result.totalObservaciones > 0) state.tab = "obs";
  else state.tab = result.casLoaded === false ? "verificacion" : "mol-sin-agri";
  document.querySelectorAll(".verif-tab").forEach((btn) => {
    btn.classList.toggle("is-active", btn.dataset.verifTab === state.tab);
  });
  paintTable();
}

function openHorasModal(result, horasParsed) {
  const modal = $("modalVerifHoras");
  const list = $("verifHorasModalList");
  const text = $("verifHorasModalText");
  if (!modal) return;
  const nHoras = horasParsed?.count || horasParsed?.people?.length || 0;
  const fechas = (horasParsed?.fechas || []).slice().sort();
  if (text) {
    text.textContent =
      "Se actualizó la información de referencia (ayer · hoy) para ubicar personas en CAS SIN TAREO.";
  }
  if (list) {
    list.innerHTML = [
      `<li><strong>Archivo:</strong> ${escapeHtml(state.horas?.name || "—")}</li>`,
      `<li><strong>Personas Horas:</strong> ${nHoras}</li>`,
      `<li><strong>Fechas en archivo:</strong> ${escapeHtml(fechas.join(" · ") || "—")}</li>`,
      `<li><strong>Fecha cruce:</strong> ${escapeHtml(result?.fechaCruce || "—")}</li>`,
      `<li><strong>CAS SIN TAREO:</strong> ${result?.totalMolineteSinAgri || 0}</li>`,
      `<li><strong>TAREO SIN CAS:</strong> ${result?.totalOtrosErrores || 0}</li>`,
      `<li><strong>Empleados sin CAS:</strong> ${result?.totalEmpleadosSinCas || 0}</li>`,
      `<li><strong>Observaciones:</strong> ${result?.totalObservaciones || 0}</li>`
    ].join("");
  }
  modal.hidden = false;
}

function closeHorasModal() {
  const modal = $("modalVerifHoras");
  if (modal) modal.hidden = true;
}

function reportHorasOk() {
  closeHorasModal();
  const result = state.result;
  setStatus(
    `OK · referencia Horas reportada · Cruce ${result?.fechaCruce || "—"} · ` +
      `${result?.totalMolineteSinAgri || 0} CAS SIN TAREO · ` +
      `${result?.totalOtrosErrores || 0} TAREO SIN CAS · ` +
      `${result?.totalEmpleadosSinCas || 0} Empleados sin CAS · ` +
      `${result?.totalObservaciones || 0} observaciones`,
    "ok"
  );
}

async function ensureEmpleadosCatalog() {
  if (state.empleadosDnis.size && state.empleadosByDni.size) return state.empleadosDnis;
  try {
    const res = await fetch(`${EMPLEADOS_URL}?v=20261209empleados3`, {
      cache: "no-store"
    });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    const json = await res.json();
    const people = Array.isArray(json.people) ? json.people : [];
    const byDni = new Map();
    people.forEach((p) => {
      const d = String(p.dni || "").replace(/\D/g, "");
      if (d.length === 8) {
        byDni.set(d, {
          nombre: String(p.nombre || "").trim(),
          cargo: String(p.cargo || "").trim(),
          area: String(p.area || "").trim()
        });
      }
    });
    const list = Array.isArray(json.dnis)
      ? json.dnis
      : people.map((p) => p.dni);
    state.empleadosDnis = new Set(
      list.map((d) => String(d || "").replace(/\D/g, "")).filter((d) => d.length === 8)
    );
    state.empleadosByDni = byDni;
  } catch (err) {
    console.warn("Catálogo empleados LICAPA no cargó:", err);
    state.empleadosDnis = new Set();
    state.empleadosByDni = new Map();
  }
  return state.empleadosDnis;
}

async function onVerificar() {
  if (state.busy) return;
  if (!canVerify()) {
    setStatus("Sube Asistencia y CAS, o Asistencia y Jarras.", "error");
    return;
  }

  const btn = $("btnVerifCorrer");
  const casLoaded = Boolean(state.molinete);
  state.busy = true;
  if (btn) {
    btn.disabled = true;
    btn.textContent = "Cruzando…";
  }
  const extras = [
    casLoaded ? "CAS" : null,
    state.jarras.length ? "Jarras" : null,
    state.almuerzo ? "Almuerzo" : null
  ].filter(Boolean);
  setStatus(
    extras.length
      ? `Uniendo Asistencia + ${extras.join(" + ")} por DNI + Fecha…`
      : "Uniendo Asistencia por DNI + Fecha…",
    ""
  );

  try {
    await ensureEmpleadosCatalog();
    const parsed = {
      agri: await parseAgriFile(state.agri),
      molinete: casLoaded ? await parseMolineteFile(state.molinete) : emptyMolinete(),
      almuerzo: null,
      jarras: null,
      horas: null
    };
    if (state.almuerzo) parsed.almuerzo = await parseAlmuerzoFile(state.almuerzo);
    if (state.jarras.length) parsed.jarras = await parseJarrasFiles(state.jarras);
    if (state.horas) parsed.horas = await parseAgriFile(state.horas);

    state.lastParsed = parsed;
    const result = runCruce(parsed, {
      empleadosDnis: state.empleadosDnis,
      empleadosByDni: state.empleadosByDni,
      casLoaded
    });
    renderCruceResult(result);

    const jt = result.jarrasTotal || 0;
    const jo = result.jarrasOk || 0;
    const miss = result.jarrasSinTareo || 0;
    const jarrasLine =
      jt > 0
        ? miss
          ? `Jarras: faltan ${miss} de ${jt}`
          : `Jarras: todo correcto · ${jo}/${jt}`
        : `${result.totalVerificacionExtra || 0} Verificación`;
    const kind =
      jt > 0
        ? miss || !result.verificacionOk
          ? "error"
          : "ok"
        : result.totalInconsistencias
          ? ""
          : "ok";
    setStatus(
      `Cruce ${result.fechaCruce || "sin fecha"} · ` +
        (casLoaded
          ? `${result.totalMolineteSinAgri || 0} CAS SIN TAREO · ` +
            `${result.totalOtrosErrores || 0} TAREO SIN CAS · ` +
            `${result.totalEmpleadosSinCas || 0} Empleados · `
          : "CAS omitido · ") +
        `${jarrasLine} · ` +
        `${result.totalObservaciones || 0} obs.` +
        (parsed.horas ? ` · Horas ${parsed.horas.count || parsed.horas.people?.length || 0}` : ""),
      kind
    );
  } catch (err) {
    console.error(err);
    setStatus(err?.message || "Error al cruzar las bases.", "error");
  } finally {
    state.busy = false;
    if (btn) {
      btn.textContent = "Verificar";
      btn.disabled = !canVerify();
    }
  }
}

async function onImportHoras(file) {
  if (!file) return;
  if (!/\.xlsx?$|\.xlsm$/i.test(file.name)) {
    setStatus("Solo se aceptan archivos Excel (.xlsx / .xls).", "error");
    return;
  }
  state.horas = file;
  syncHorasUi();

  if (!state.lastParsed && !canVerify()) {
    setStatus(
      `Reporte de Horas listo: ${file.name}. Primero Verifica Asistencia + CAS, o Asistencia + Jarras.`,
      ""
    );
    return;
  }

  try {
    setStatus(`Analizando Reporte de Horas (${file.name})…`, "");
    const horasParsed = await parseAgriFile(file);
    if (!state.lastParsed) {
      await onVerificar();
      if (state.result && state.lastParsed?.horas) {
        openHorasModal(state.result, state.lastParsed.horas);
      }
      return;
    }
    state.lastParsed = { ...state.lastParsed, horas: horasParsed };
    const result = runCruce(state.lastParsed, {
      empleadosDnis: state.empleadosDnis,
      empleadosByDni: state.empleadosByDni,
      casLoaded: Boolean(state.molinete)
    });
    renderCruceResult(result);
    const nFill = result.completedFromHoras || 0;
    setStatus(
      `Horas unidas (${horasParsed.count || horasParsed.people?.length || 0}) · ` +
        `Cruce ${result.fechaCruce || "—"} · ` +
        (nFill ? `${nFill} Asistencia completada(s) · ` : "") +
        `${result.totalMolineteSinAgri || 0} CAS SIN TAREO · ` +
        `${result.totalOtrosErrores || 0} TAREO SIN CAS`,
      result.totalInconsistencias ? "" : "ok"
    );
    openHorasModal(result, horasParsed);
  } catch (err) {
    console.error(err);
    state.horas = null;
    syncHorasUi();
    setStatus(err?.message || "No se pudo leer Reporte de Horas.", "error");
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
  $("btnVerifHoras")?.addEventListener("click", () => $("verifInputHoras")?.click());
  $("btnVerifHorasClear")?.addEventListener("click", clearHoras);
  $("verifInputHoras")?.addEventListener("change", (e) => {
    const f = e.target.files?.[0];
    if (f) onImportHoras(f);
  });
  syncHorasUi();

  const onVerifFilter = (key, e) => {
    if (verifFillingFilters || paintBusy) return;
    state[key] = e.target.value || "";
    paintTable();
  };
  $("verifFltArea")?.addEventListener("change", (e) => onVerifFilter("area", e));
  $("verifFltFundo")?.addEventListener("change", (e) => onVerifFilter("fundo", e));
  $("verifFltActividad")?.addEventListener("change", (e) => onVerifFilter("actividad", e));
  $("verifFltSupervisor")?.addEventListener("change", (e) => onVerifFilter("supervisor", e));
  $("btnCloseVerifHoras")?.addEventListener("click", closeHorasModal);
  $("btnVerifHorasModalClose")?.addEventListener("click", closeHorasModal);
  $("btnVerifHorasModalOk")?.addEventListener("click", reportHorasOk);
  document
    .querySelector('#modalVerifHoras [data-close-modal="verif-horas"]')
    ?.addEventListener("click", closeHorasModal);
  document.querySelectorAll(".verif-tab").forEach((btn) => {
    btn.addEventListener("click", () => {
      state.tab = btn.dataset.verifTab || "inc";
      document.querySelectorAll(".verif-tab").forEach((b) => {
        b.classList.toggle("is-active", b === btn);
      });
      syncOptionalSlotWarnings();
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
