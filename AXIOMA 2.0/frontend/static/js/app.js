// AXIOMA 2.0 — Portal Modernizado (Native <dialog>, Popover API, light-dark(), Event Delegation)

const state = {
  corteActivoId: null,
  agentesActuales: [],
  modelosActuales: [],
  matchAgentes: [],
  paginaActual: 1,
  filasPorPagina: 50,
  fichaActiva: null,
  buscarTimer: null,
};

const fmtCOP = (n) => {
  const num = Number(n || 0);
  return `${num < 0 ? "-$ " : "$ "}${Math.round(Math.abs(num)).toLocaleString("es-CO")}`;
};

const fmtNum = (n) => {
  if (n === null || n === undefined || n === "") return "—";
  const num = Number(n);
  if (Number.isNaN(num)) return String(n);
  return Number.isInteger(num) ? num.toLocaleString("es-CO") : num.toFixed(2);
};

const escapeHtml = (s) =>
  String(s ?? "")
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;");

// =============================================================================
// MODERN WEB FEATURES: Color-scheme toggle, Toast Popover, Dialog fallback
// =============================================================================
function initThemeToggle() {
  const meta = document.querySelector('meta[name="color-scheme"]');
  const btn = document.getElementById("btnThemeToggle");

  const getSystemPref = () => (matchMedia("(prefers-color-scheme: dark)").matches ? "dark" : "light");

  const applyFromStorage = () => {
    let saved = null;
    try { saved = localStorage.getItem("color-scheme"); } catch {}
    meta.content = saved === "light" || saved === "dark" ? saved : "light dark";
  };

  btn.addEventListener("click", () => {
    let stored = null;
    try { stored = localStorage.getItem("color-scheme"); } catch {}
    const currentRendered = stored === "light" || stored === "dark" ? stored : getSystemPref();
    const target = currentRendered === "dark" ? "light" : "dark";

    if (target === getSystemPref()) {
      try { localStorage.removeItem("color-scheme"); } catch {}
      meta.content = "light dark";
    } else {
      try { localStorage.setItem("color-scheme", target); } catch {}
      meta.content = target;
    }
  });

  window.addEventListener("storage", (e) => {
    if (e.key === "color-scheme") applyFromStorage();
  });
}

function initDialogLightDismissFallback() {
  if ("closedBy" in HTMLDialogElement.prototype) return;
  const isOutside = (e, dialog) => {
    const r = dialog.getBoundingClientRect();
    return e.clientX < r.left || e.clientX > r.right || e.clientY < r.top || e.clientY > r.bottom;
  };
  for (const dialog of document.querySelectorAll('dialog[closedby="any"]')) {
    let pressedOutside = false;
    dialog.addEventListener("pointerdown", (e) => { pressedOutside = isOutside(e, dialog); });
    dialog.addEventListener("pointerup", (e) => {
      if (pressedOutside && isOutside(e, dialog)) dialog.close();
    });
  }
}

let toastTimer = null;
function showToast(msg) {
  // No mostrar toasts sobre modales abiertos (guía de accesibilidad)
  if (document.querySelector("dialog[open]")) return;

  const toast = document.getElementById("toast");
  const textEl = document.getElementById("toastText");
  textEl.textContent = msg;

  if (typeof document.ariaNotify === "function") {
    document.ariaNotify(msg);
  } else {
    document.getElementById("liveAnnouncer").textContent = msg;
  }

  if (typeof toast.showPopover === "function") {
    try { toast.showPopover(); } catch {}
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => {
      if (!toast.contains(document.activeElement)) {
        try { toast.hidePopover(); } catch {}
      }
    }, 3500);
  }
}

// =============================================================================
// TABS ACCESSIBLE CONTROLLER
// =============================================================================
function selectTab(panelId) {
  const tabs = document.querySelectorAll('[role="tab"]');
  const panels = document.querySelectorAll('[role="tabpanel"]');

  tabs.forEach((t) => {
    const active = t.dataset.panel === panelId;
    t.setAttribute("aria-selected", String(active));
  });

  panels.forEach((p) => {
    p.hidden = p.id !== panelId;
  });

  if (panelId === "panel-resumen" && state.corteActivoId) cargarResumenGerencial();
  if (panelId === "panel-validaciones" && state.corteActivoId) cargarBandejaValidaciones();
  if (panelId === "panel-axioma") {
    cargarCatalogoModelos();
    cargarResumenImportsYPB();
  }
  if (panelId === "panel-conciliacion") {
    cargarSelectoresMatch();
  }
}

// =============================================================================
// INICIALIZACIÓN & EVENT LISTENERS
// =============================================================================
document.addEventListener("DOMContentLoaded", async () => {
  initThemeToggle();
  initDialogLightDismissFallback();

  try {
    const savedRev = localStorage.getItem("axioma_revisor");
    if (savedRev) document.getElementById("valRevisor").value = savedRev;
  } catch {}

  // Tabs
  document.querySelector('[role="tablist"]').addEventListener("click", (e) => {
    const tab = e.target.closest('[role="tab"]');
    if (tab) selectTab(tab.dataset.panel);
  });

  // Navbar controls
  document.getElementById("selectCorte").addEventListener("change", cambiarCorteActivo);
  document.getElementById("btnAbrirSubirCSV").addEventListener("click", () => {
    document.getElementById("inputNombreCorte").value = "";
    document.getElementById("inputArchivoCSV").value = "";
    document.getElementById("statusSubirCSV").textContent = "";
    document.getElementById("modalSubirCSV").showModal();
  });
  document.getElementById("btnConfirmarCSV").addEventListener("click", confirmarSubidaCSV);

  // Filtros en cascada y directos
  document.querySelectorAll("[data-cascade]").forEach((sel) => {
    sel.addEventListener("change", () => onFiltroCascada(sel.dataset.cascade));
  });
  document.querySelectorAll("[data-filter]").forEach((sel) => {
    sel.addEventListener("change", () => consultarAgentes());
  });
  document.getElementById("fBuscar").addEventListener("input", () => {
    clearTimeout(state.buscarTimer);
    state.buscarTimer = setTimeout(() => consultarAgentes(), 220);
  });
  document.getElementById("btnLimpiarFiltros").addEventListener("click", limpiarFiltros);
  document.getElementById("btnDescargarExcel").addEventListener("click", descargarExcelFiltrado);

  // Panel Modelos Aplicados (Event Delegation)
  document.getElementById("btnToggleModelos").addEventListener("click", () => {
    const grid = document.getElementById("gridModelosAplicados");
    const btn = document.getElementById("btnToggleModelos");
    const willShow = grid.hidden;
    grid.hidden = !willShow;
    btn.setAttribute("aria-expanded", String(willShow));
    btn.textContent = willShow ? "Ocultar detalle" : "Mostrar detalle";
  });
  document.getElementById("gridModelosAplicados").addEventListener("click", (e) => {
    const btnVer = e.target.closest("[data-modelo-ver]");
    if (btnVer) {
      abrirModalDetalleModelo(Number(btnVer.dataset.modeloVer));
      return;
    }
    const btnFil = e.target.closest("[data-modelo-filtrar]");
    if (btnFil) {
      filtrarPorModelo(Number(btnFil.dataset.modeloFiltrar));
    }
  });

  // Tabla Agentes (Event Delegation)
  document.getElementById("tbodyHistorial").addEventListener("click", (e) => {
    const row = e.target.closest("tr[data-ccms]");
    if (!row) return;
    abrirFicha360(row.dataset.ccms, row.dataset.lob, row.dataset.sublob);
  });

  // Paginación
  document.getElementById("btnPrevPage").addEventListener("click", () => {
    state.paginaActual = Math.max(1, state.paginaActual - 1);
    renderTablaPagina();
  });
  document.getElementById("btnNextPage").addEventListener("click", () => {
    state.paginaActual += 1;
    renderTablaPagina();
  });

  // Validación dentro de Ficha 360
  document.querySelectorAll("[data-val-estado]").forEach((btn) => {
    btn.addEventListener("click", () => enviarValidacion(btn.dataset.valEstado));
  });

  // Resumen Gerencial
  document.getElementById("selAgruparPor").addEventListener("change", cargarResumenGerencial);
  document.getElementById("tbodyResumen").addEventListener("click", (e) => {
    const row = e.target.closest("tr[data-grupo]");
    if (!row) return;
    filtrarDesdeResumen(row.dataset.campo, row.dataset.grupo);
  });

  // Bandeja Validaciones
  document.getElementById("btnRefrescarValidaciones").addEventListener("click", cargarBandejaValidaciones);
  document.getElementById("tbodyValidaciones").addEventListener("click", (e) => {
    const row = e.target.closest("tr[data-ccms]");
    if (!row) return;
    abrirFicha360(row.dataset.ccms, row.dataset.lob, row.dataset.sublob);
  });

  // Panel 4: Módulos 2 & 3 (4 Imports, Plantillas Excel PB, Modelos .txt)
  document.getElementById("btnElegir4Imports").addEventListener("click", () => document.getElementById("input4Imports").click());
  document.getElementById("btnElegirCarpetaImports").addEventListener("click", () => document.getElementById("inputCarpeta4Imports").click());
  document.getElementById("input4Imports").addEventListener("change", (e) => actualizarColaImports(e.target.files));
  document.getElementById("inputCarpeta4Imports").addEventListener("change", (e) => actualizarColaImports(e.target.files));
  document.getElementById("btnSubir4Imports").addEventListener("click", subir4Imports);
  document.getElementById("btnEliminarLoteImports").addEventListener("click", eliminarLoteImportsActivo);

  document.getElementById("btnElegirExcelsPB").addEventListener("click", () => document.getElementById("inputExcelPB").click());
  document.getElementById("btnElegirCarpetaPB").addEventListener("click", () => document.getElementById("inputCarpetaPB").click());
  document.getElementById("inputExcelPB").addEventListener("change", (e) => actualizarColaPB(e.target.files));
  document.getElementById("inputCarpetaPB").addEventListener("change", (e) => actualizarColaPB(e.target.files));
  document.getElementById("btnSubirExcelPB").addEventListener("click", subirExcelPB);
  document.getElementById("btnEliminarCargaPB").addEventListener("click", eliminarCargaPBActiva);

  document.getElementById("btnSubirModelos").addEventListener("click", subirPlantillasModelos);
  document.getElementById("tbodyCatalogoModelos").addEventListener("click", (e) => {
    const btnDel = e.target.closest("[data-del-modelo]");
    if (btnDel) eliminarModeloCatalogo(Number(btnDel.dataset.delModelo));
  });

  // Panel 5: Conciliación 3 Vías
  document.getElementById("btnEjecutarMatch").addEventListener("click", ejecutarMatch3Vias);
  document.getElementById("btnDescargarMatchExcel").addEventListener("click", descargarExcelMatch);
  document.getElementById("selMatchEstado").addEventListener("change", ejecutarMatch3Vias);
  document.getElementById("chkOcultarBonoCero").addEventListener("change", ejecutarMatch3Vias);
  document.getElementById("inputMatchBuscar").addEventListener("input", () => {
    clearTimeout(state.buscarTimer);
    state.buscarTimer = setTimeout(() => ejecutarMatch3Vias(), 220);
  });
  document.getElementById("tbodyMatch").addEventListener("click", (e) => {
    const row = e.target.closest("tr[data-match-idx]");
    if (row) abrirModalDetalleMatch(Number(row.dataset.matchIdx));
  });

  await cargarListaCortes();
});

// =============================================================================
// CORTES & FILTROS
// =============================================================================
async function cargarListaCortes(seleccionarId = null) {
  try {
    const res = await fetch("/api/historial/cortes");
    const data = await res.json();
    const sel = document.getElementById("selectCorte");
    const cortes = data.cortes || [];

    if (cortes.length === 0) {
      sel.innerHTML = `<option value="">Sin cortes cargados — Sube un CSV</option>`;
      state.corteActivoId = null;
      return;
    }

    sel.innerHTML = cortes
      .map((c) => `<option value="${c.id}">${escapeHtml(c.nombre)} (${c.total_agentes} ag. · ${fmtCOP(c.monto_total)})</option>`)
      .join("");

    state.corteActivoId = seleccionarId || cortes[0].id;
    sel.value = String(state.corteActivoId);

    await cargarFiltrosCascada();
    await consultarAgentes();
    actualizarBadgeObjeciones();
  } catch (err) {
    console.error(err);
    showToast("Error al conectar con el servidor local.");
  }
}

async function cambiarCorteActivo() {
  const val = document.getElementById("selectCorte").value;
  if (!val) return;
  state.corteActivoId = Number(val);
  limpiarSelectsSinRecargar();
  await cargarFiltrosCascada();
  await consultarAgentes();
  actualizarBadgeObjeciones();
}

function poblarSelect(id, lista, etiquetaTodos) {
  const el = document.getElementById(id);
  const prev = el.value;
  el.innerHTML =
    `<option value="TODOS">${etiquetaTodos}</option>` +
    (lista || []).map((v) => `<option value="${escapeHtml(v)}">${escapeHtml(v)}</option>`).join("");
  el.value = lista && lista.includes(prev) ? prev : "TODOS";
}

async function cargarFiltrosCascada() {
  if (!state.corteActivoId) return;
  const params = new URLSearchParams({
    director: document.getElementById("fDirector").value,
    accm: document.getElementById("fAccm").value,
    supervisor: document.getElementById("fSupervisor").value,
    lob: document.getElementById("fLob").value,
  });
  const res = await fetch(`/api/historial/${state.corteActivoId}/filtros?${params.toString()}`);
  const f = await res.json();

  poblarSelect("fDirector", f.directores, "Todos");
  poblarSelect("fAccm", f.accms, "Todos");
  poblarSelect("fSupervisor", f.supervisores, "Todos");
  poblarSelect("fLob", f.lobs, "Todas");
  poblarSelect("fSublob", f.sublobs, "Todas");
  poblarSelect("fTenure", f.tenures, "Todas");
}

async function onFiltroCascada(nivel) {
  const jerarquia = ["director", "accm", "supervisor", "lob", "sublob"];
  const ids = { director: "fDirector", accm: "fAccm", supervisor: "fSupervisor", lob: "fLob", sublob: "fSublob" };
  const idx = jerarquia.indexOf(nivel);
  for (let i = idx + 1; i < jerarquia.length; i++) {
    document.getElementById(ids[jerarquia[i]]).value = "TODOS";
  }
  await cargarFiltrosCascada();
  await consultarAgentes();
}

function limpiarSelectsSinRecargar() {
  ["fDirector", "fAccm", "fSupervisor", "fLob", "fSublob", "fTenure", "fLlave", "fRevision"].forEach((id) => {
    document.getElementById(id).value = "TODOS";
  });
  document.getElementById("fBuscar").value = "";
}

async function limpiarFiltros() {
  limpiarSelectsSinRecargar();
  await cargarFiltrosCascada();
  await consultarAgentes();
}

function construirParamsFiltros() {
  return new URLSearchParams({
    director: document.getElementById("fDirector").value,
    accm: document.getElementById("fAccm").value,
    supervisor: document.getElementById("fSupervisor").value,
    lob: document.getElementById("fLob").value,
    sublob: document.getElementById("fSublob").value,
    tenure: document.getElementById("fTenure").value,
    llave_estado: document.getElementById("fLlave").value,
    estado_revision: document.getElementById("fRevision").value,
    buscar: document.getElementById("fBuscar").value.trim(),
  });
}

// =============================================================================
// TABLA CONSOLIDADA & TARJETAS
// =============================================================================
async function consultarAgentes() {
  if (!state.corteActivoId) return;
  const params = construirParamsFiltros();
  const res = await fetch(`/api/historial/${state.corteActivoId}/agentes?${params.toString()}`);
  const data = await res.json();

  state.agentesActuales = data.agentes || [];
  state.paginaActual = 1;

  const t = data.totales || {};
  document.getElementById("statAgentes").textContent = (t.total_agentes || 0).toLocaleString("es-CO");
  document.getElementById("statAgentesSub").textContent = `${t.agentes_con_bono || 0} con bono · ${t.agentes_sin_bono || 0} en $0`;
  document.getElementById("statMonto").textContent = fmtCOP(t.monto_total);
  document.getElementById("statPromedio").textContent = `Promedio: ${fmtCOP(t.promedio_bono)}`;
  document.getElementById("statUmbrales").textContent = fmtCOP(t.total_umbrales);
  document.getElementById("statLlavesSub").textContent = `Llaves OK: ${t.llaves_aprobadas || 0} · Bloq: ${t.llaves_bloqueadas || 0}`;

  const modEl = document.getElementById("statModificadores");
  modEl.textContent = fmtCOP(t.total_modificadores);
  modEl.className = `stat-value ${(t.total_modificadores || 0) < 0 ? "danger" : "success"}`;

  document.getElementById("statVentas").textContent = fmtCOP(t.total_pago_unitario);
  document.getElementById("statProrrateo").textContent = `Prorrateo: ${fmtCOP(t.total_prorrateo)}`;

  const revisados = (t.revisados_conforme || 0) + (t.revisados_objecion || 0);
  document.getElementById("statRevision").textContent = `${revisados} / ${t.total_agentes || 0}`;
  document.getElementById("statRevisionSub").textContent = `${t.revisados_conforme || 0} conformes · ${t.revisados_objecion || 0} objeciones`;

  document.getElementById("lblCountTabla").textContent = `${state.agentesActuales.length} colaboradores`;
  renderTablaPagina();
  cargarModelosAplicados();
}

const badgeLlave = (est) => {
  if (est === "APROBADA") return `<span class="badge badge-success">✓ OK</span>`;
  if (est === "PARCIAL") return `<span class="badge badge-warning">◐ 50%</span>`;
  if (est === "SIN_LLAVE") return `<span class="badge badge-neutral">N/A</span>`;
  return `<span class="badge badge-danger">✕ Bloq</span>`;
};

const badgeRevision = (est) => {
  if (est === "CONFORME") return `<span class="badge badge-success">✅ Conforme</span>`;
  if (est === "OBJECION") return `<span class="badge badge-danger">🚩 Objeción</span>`;
  return `<span class="badge badge-neutral">⏳ Pendiente</span>`;
};

function renderTablaPagina() {
  const tbody = document.getElementById("tbodyHistorial");
  const total = state.agentesActuales.length;

  if (total === 0) {
    tbody.innerHTML = `<tr><td colspan="14" style="text-align:center; padding:2rem; color:var(--text-muted);">No hay colaboradores con los filtros seleccionados.</td></tr>`;
    document.getElementById("lblPaginacion").textContent = "Mostrando 0 de 0";
    return;
  }

  const totalPaginas = Math.ceil(total / state.filasPorPagina);
  state.paginaActual = Math.min(state.paginaActual, totalPaginas);
  const inicio = (state.paginaActual - 1) * state.filasPorPagina;
  const fin = Math.min(inicio + state.filasPorPagina, total);
  const slice = state.agentesActuales.slice(inicio, fin);

  tbody.innerHTML = slice
    .map((a) => {
      const modCls = a.modificadores_valor < 0 ? "neg" : a.modificadores_valor > 0 ? "pos" : "";
      const proCls = a.prorrateo_valor < 0 ? "neg" : "";
      const totCls = a.bono_total > 0 ? "pos" : "";
      return `
        <tr data-ccms="${escapeHtml(a.employee_ccms_id)}" data-lob="${escapeHtml(a.lob)}" data-sublob="${escapeHtml(a.sublob)}">
          <th scope="row" class="mono">${escapeHtml(a.employee_ccms_id)}</th>
          <td><strong>${escapeHtml(a.employee_name)}</strong></td>
          <td style="font-size:0.78rem;">${escapeHtml(a.supervisor_name)}</td>
          <td>
            <div style="font-weight:700; font-size:0.78rem;">${escapeHtml(a.lob)}</div>
            <div style="font-size:0.72rem; color:var(--text-muted);">${escapeHtml(a.sublob)}</div>
          </td>
          <td><span class="badge badge-neutral">${escapeHtml(a.tenure)}</span></td>
          <td>${badgeLlave(a.llave_estado)}</td>
          <td class="num-right">${fmtCOP(a.umbrales_valor)}</td>
          <td class="num-right ${modCls}">${fmtCOP(a.modificadores_valor)}</td>
          <td class="num-right">${fmtCOP(a.pago_unitario_valor)}</td>
          <td class="num-right ${proCls}">${fmtCOP(a.prorrateo_valor)}</td>
          <td class="num-right ${totCls}" style="font-size:0.86rem;">${fmtCOP(a.bono_total)}</td>
          <td><span class="badge badge-primary">${escapeHtml(a.next_step)}</span></td>
          <td>${badgeRevision(a.revision_estado)}</td>
          <td><button type="button" class="btn btn-secondary btn-sm">🔍 Ver</button></td>
        </tr>`;
    })
    .join("");

  document.getElementById("lblPaginacion").textContent = `Mostrando ${inicio + 1}–${fin} de ${total} colaboradores (Página ${state.paginaActual} de ${totalPaginas})`;
  document.getElementById("btnPrevPage").disabled = state.paginaActual <= 1;
  document.getElementById("btnNextPage").disabled = state.paginaActual >= totalPaginas;
}

function descargarExcelFiltrado() {
  if (!state.corteActivoId) return;
  const params = construirParamsFiltros();
  window.location.href = `/api/historial/${state.corteActivoId}/exportar-excel?${params.toString()}`;
  showToast("Descargando Excel organizado...");
}

// =============================================================================
// PANEL DINÁMICO: MODELOS APLICADOS POR SUPERVISOR / LOB
// =============================================================================
async function cargarModelosAplicados() {
  if (!state.corteActivoId) return;
  const director = document.getElementById("fDirector").value;
  const accm = document.getElementById("fAccm").value;
  const supervisor = document.getElementById("fSupervisor").value;
  const lob = document.getElementById("fLob").value;
  const sublob = document.getElementById("fSublob").value;
  const tenure = document.getElementById("fTenure").value;

  const panel = document.getElementById("panelModelosAplicados");
  const hayFiltro = [director, accm, supervisor, lob, sublob, tenure].some((v) => v && v !== "TODOS");

  if (!hayFiltro) {
    panel.hidden = true;
    return;
  }

  const params = new URLSearchParams({ director, accm, supervisor, lob, sublob, tenure });
  const res = await fetch(`/api/historial/${state.corteActivoId}/modelos-aplicados?${params.toString()}`);
  if (!res.ok) return;
  const data = await res.json();
  state.modelosActuales = data.modelos || [];

  if (state.modelosActuales.length === 0) {
    panel.hidden = true;
    return;
  }

  const ctx = [];
  if (supervisor !== "TODOS") ctx.push(`Supervisor: ${supervisor}`);
  if (accm !== "TODOS") ctx.push(`ACCM: ${accm}`);
  if (director !== "TODOS") ctx.push(`Director: ${director}`);
  if (lob !== "TODOS") ctx.push(`LOB: ${lob}`);
  if (sublob !== "TODOS") ctx.push(`SubLOB: ${sublob}`);
  if (tenure !== "TODOS") ctx.push(`Antigüedad: ${tenure}`);

  document.getElementById("lblCountModelos").textContent = `${state.modelosActuales.length} modelo${state.modelosActuales.length === 1 ? "" : "s"}`;
  document.getElementById("lblContextoModelos").textContent = `Selección actual: ${ctx.join(" · ")}`;
  panel.hidden = false;

  const grid = document.getElementById("gridModelosAplicados");
  grid.hidden = false;
  document.getElementById("btnToggleModelos").textContent = "Ocultar detalle";
  document.getElementById("btnToggleModelos").setAttribute("aria-expanded", "true");

  grid.innerHTML = state.modelosActuales
    .map((m, idx) => {
      const ofi = m.modelo_oficial;
      const titulo = ofi ? ofi.title : `${m.lob} — ${m.sublob} (${m.tenure})`;
      const badgeOrigen = ofi
        ? `<span class="badge badge-success">${ofi.origen_axioma ? "📘 Modelo AXIOMA Cargado" : "📘 Modelo Oficial PB"}</span>`
        : `<span class="badge badge-primary">📊 Estructura BonusEngine</span>`;
      const baseHtml = ofi && ofi.bono_base ? `<span class="badge badge-warning mono">Base: ${fmtCOP(ofi.bono_base)}</span>` : "";

      const llavesTxt = (m.llaves_detectadas || []).map((x) => x.kpi).join(", ") || "Sin llave";
      const umbralesTxt = (m.umbrales_detectados || []).map((x) => `${x.kpi}${x.max_valor > 0 ? ` (hasta ${fmtCOP(x.max_valor)})` : ""}`).join(", ") || "—";
      const modsTxt = (m.modificadores_detectados || []).map((x) => x.kpi).join(", ") || "—";
      const pagosCount = (m.pagos_unitarios_detectados || []).length;

      return `
        <article class="modelo-card">
          <div class="modelo-card-head">
            <div>
              <div style="font-weight:800; font-size:0.9rem;">${escapeHtml(titulo)}</div>
              <div style="font-size:0.74rem; color:var(--text-muted); margin-block-start:2px;">
                ${escapeHtml(m.lob)} / ${escapeHtml(m.sublob)} · <strong>${escapeHtml(m.tenure)}</strong>
              </div>
            </div>
            <div style="text-align:end;">
              <div class="mono pos" style="font-size:0.86rem;">${fmtCOP(m.monto_total)}</div>
              <div style="font-size:0.72rem; color:var(--text-muted);">${m.agentes_count} colab.</div>
            </div>
          </div>

          <div class="modelo-pill-row">
            ${badgeOrigen}
            ${baseHtml}
            ${m.tiene_prorrateo ? `<span class="badge badge-neutral">📅 Prorrateo días</span>` : ""}
            ${pagosCount > 0 ? `<span class="badge badge-neutral">💰 ${pagosCount} Pagos Unitarios</span>` : ""}
          </div>

          <div class="modelo-rule-line"><strong>🔑 Llaves:</strong> ${escapeHtml(llavesTxt)}</div>
          <div class="modelo-rule-line"><strong>🎯 Umbrales:</strong> ${escapeHtml(umbralesTxt)}</div>
          <div class="modelo-rule-line"><strong>⚖️ Modificadores:</strong> ${escapeHtml(modsTxt)}</div>

          <div style="display:flex; gap:0.5rem; margin-block-start:auto; padding-block-start:0.45rem; border-block-start:1px solid var(--border);">
            <button type="button" class="btn btn-primary btn-sm" data-modelo-ver="${idx}">📋 Ver Reglas</button>
            <button type="button" class="btn btn-secondary btn-sm" data-modelo-filtrar="${idx}">🔎 Filtrar</button>
          </div>
        </article>`;
    })
    .join("");
}

async function filtrarPorModelo(idx) {
  const m = state.modelosActuales[idx];
  if (!m) return;
  document.getElementById("fLob").value = m.lob;
  await cargarFiltrosCascada();
  document.getElementById("fSublob").value = m.sublob;
  document.getElementById("fTenure").value = m.tenure;
  await consultarAgentes();
}

function abrirModalDetalleModelo(idx) {
  const m = state.modelosActuales[idx];
  if (!m) return;
  const ofi = m.modelo_oficial;

  document.getElementById("modModeloTitulo").textContent = ofi ? ofi.title : `${m.lob} — ${m.sublob} (${m.tenure})`;
  document.getElementById("modModeloSubtitulo").textContent =
    `LOB: ${m.lob} · SubLOB: ${m.sublob} · Antigüedad: ${m.tenure} · ${m.agentes_count} colaboradores (${fmtCOP(m.monto_total)})` +
    (ofi && ofi.source_file ? ` · Archivo: ${ofi.source_file}` : "");

  let html = "";
  if (ofi) {
    const llavesOfi = ofi.llaves_acceso && ofi.llaves_acceso.length ? ofi.llaves_acceso : ofi.gateway && ofi.gateway.kpi ? [ofi.gateway] : [];
    const umbralesList = ofi.umbrales_multiples && ofi.umbrales_multiples.length ? ofi.umbrales_multiples : ofi.umbrales && ofi.umbrales.kpi ? [ofi.umbrales] : [];
    const mods = ofi.modificadores || [];
    const pagos = ofi.pagos_unitarios || [];

    html += `
      <div class="kpi-section" style="border-color:var(--success);">
        <div class="kpi-section-header" style="background:var(--success-soft); color:var(--success);">
          <span>📘 Parámetros Oficiales (${escapeHtml(ofi.tipo_modelo || "Modelo")})</span>
          <span class="mono">Bono Base: ${ofi.bono_base ? fmtCOP(ofi.bono_base) : "Variable"}</span>
        </div>
        <div style="padding:0.9rem; display:flex; flex-direction:column; gap:0.85rem;">
          ${llavesOfi.length ? `<div><strong>🔑 Llaves de Acceso Oficiales:</strong> ${llavesOfi.map((l) => `<code>${escapeHtml(l.kpi)}</code> (${escapeHtml(l.operador || ">=")} <strong>${fmtNum(l.meta)}</strong>)`).join(" · ")}</div>` : ""}
          ${umbralesList.map((u) => `
            <div>
              <strong style="display:block; margin-block-end:0.35rem;">🎯 Umbral: ${escapeHtml(u.kpi)}${u.peso ? ` (Peso ${(u.peso * 100).toFixed(0)}%)` : ""}</strong>
              <table>
                <thead><tr><th>Escalón / Rango</th><th class="num-right">Mín</th><th class="num-right">Máx</th><th class="num-right">% Logro</th></tr></thead>
                <tbody>${(u.escalones || []).map((e) => `<tr><td>${escapeHtml(e.nombre)}</td><td class="num-right">${fmtNum(e.min)}</td><td class="num-right">${fmtNum(e.max)}</td><td class="num-right pos">${(Number(e.impacto) * 100).toFixed(0)}%</td></tr>`).join("")}</tbody>
              </table>
            </div>`).join("")}
          ${mods.length ? `
            <div>
              <strong style="display:block; margin-block-end:0.35rem;">⚖️ Modificadores Oficiales:</strong>
              <table>
                <thead><tr><th>KPI</th><th class="num-right">Mín</th><th class="num-right">Máx</th><th class="num-right">Impacto</th></tr></thead>
                <tbody>${mods.map((x) => `<tr><td>${escapeHtml(x.kpi)}</td><td class="num-right">${fmtNum(x.min)}</td><td class="num-right">${fmtNum(x.max)}</td><td class="num-right ${Number(x.impacto) < 0 ? "neg" : "pos"}">${(Number(x.impacto) * 100).toFixed(0)}%</td></tr>`).join("")}</tbody>
              </table>
            </div>` : ""}
          ${pagos.length ? `
            <div>
              <strong style="display:block; margin-block-end:0.35rem;">💰 Pagos Unitarios Oficiales:</strong>
              <table>
                <thead><tr><th>Concepto</th><th class="num-right">Valor Unitario</th></tr></thead>
                <tbody>${pagos.map((p) => `<tr><td>${escapeHtml(p.concepto)}</td><td class="num-right pos">${fmtCOP(p.valor)}</td></tr>`).join("")}</tbody>
              </table>
            </div>` : ""}
        </div>
      </div>`;
  }

  html += `
    <div class="kpi-section">
      <div class="kpi-section-header">
        <span>📊 Estructura Real Liquidada en el Corte BonusEngine</span>
        <span class="mono">${m.tiene_prorrateo ? "Con Prorrateo" : "Sin Prorrateo"}</span>
      </div>
      <table>
        <thead><tr><th>Categoría</th><th>KPI / Concepto</th><th class="num-right">Detalle Observado</th></tr></thead>
        <tbody>
          ${(m.llaves_detectadas || []).map((x) => `<tr><td><span class="badge badge-primary">Llave</span></td><td><strong>${escapeHtml(x.kpi)}</strong></td><td class="num-right">Shares: ${x.shares.map((s) => `${(s * 100).toFixed(0)}%`).join(", ") || "—"}</td></tr>`).join("")}
          ${(m.umbrales_detectados || []).map((x) => `<tr><td><span class="badge badge-success">Umbral</span></td><td><strong>${escapeHtml(x.kpi)}</strong></td><td class="num-right">Máx pagado: ${fmtCOP(x.max_valor)}</td></tr>`).join("")}
          ${(m.modificadores_detectados || []).map((x) => `<tr><td><span class="badge badge-warning">${escapeHtml(x.tipo)}</span></td><td><strong>${escapeHtml(x.kpi)}</strong></td><td class="num-right">Impactos: ${x.shares.map((s) => `${(s * 100).toFixed(0)}%`).join(", ") || "0%"}</td></tr>`).join("")}
          ${(m.pagos_unitarios_detectados || []).map((x) => `<tr><td><span class="badge badge-success">Pago Unitario</span></td><td><strong>${escapeHtml(x.kpi)}</strong></td><td class="num-right">${x.tarifa_unitaria ? `~${fmtCOP(x.tarifa_unitaria)} c/u · ` : ""}Total: ${fmtCOP(x.total_valor)}</td></tr>`).join("")}
        </tbody>
      </table>
    </div>`;

  document.getElementById("modModeloBody").innerHTML = html;
  document.getElementById("modalDetalleModelo").showModal();
}

// =============================================================================
// FICHA 360° & VALIDACIÓN
// =============================================================================
async function abrirFicha360(ccmsId, lob, sublob) {
  if (!state.corteActivoId) return;
  const params = new URLSearchParams({ lob, sublob });
  const res = await fetch(`/api/historial/${state.corteActivoId}/agente/${encodeURIComponent(ccmsId)}?${params.toString()}`);
  if (!res.ok) { showToast("No se pudo cargar la ficha."); return; }
  const f = await res.json();
  state.fichaActiva = f;

  document.getElementById("fichaTitulo").textContent = `${f.employee_name} — CCMS ${f.employee_ccms_id}`;
  document.getElementById("fichaSubtitulo").textContent = `${f.client} · ${f.lob} / ${f.sublob} · Antigüedad: ${f.tenure}`;
  document.getElementById("fichaJerarquia").textContent = `TL: ${f.supervisor_name}`;
  document.getElementById("fichaDirector").textContent = `ACCM: ${f.accm_name} · Dir: ${f.director}`;
  document.getElementById("fichaSite").textContent = f.site || "—";
  document.getElementById("fichaCeco").textContent = f.ceco || "—";
  document.getElementById("fichaNextStep").textContent = `${f.next_step} (${f.estatus_boton_go})`;
  document.getElementById("fichaLastStep").textContent = `Último: ${f.last_step} · Límite: ${f.last_day_to_approve}`;
  document.getElementById("fichaBonoTotal").textContent = fmtCOP(f.bono_total);
  document.getElementById("fichaPeriodo").textContent = `${f.period_name} (${f.date_begin} a ${f.date_end})`;
  document.getElementById("fichaValMsg").textContent = "";

  const orden = ["Llaves de acceso", "Umbrales", "Modificadores", "Modificadores Compuestos", "Pago Unitario", "Prorrateo abs"];
  const todos = Object.keys(f.kpis_por_tipo || {});
  const tiposOrdenados = [...orden.filter((t) => todos.includes(t)), ...todos.filter((t) => !orden.includes(t))];

  document.getElementById("fichaKpisContainer").innerHTML = tiposOrdenados
    .map((tipo) => {
      const items = f.kpis_por_tipo[tipo] || [];
      const sub = f.subtotales_tipo[tipo] || 0;
      const subCls = sub < 0 ? "neg" : sub > 0 ? "pos" : "";
      const rowsHtml = items
        .map((k) => {
          const vCls = k.valor < 0 ? "neg" : k.valor > 0 ? "pos" : "";
          let shareText = k.share === null || k.share === undefined ? "—" : `${(Number(k.share) * 100).toFixed(1)}%`;
          if (tipo === "Llaves de acceso") {
            shareText = Number(k.share) >= 1 ? "✅ 100% (Pasa)" : Number(k.share) > 0 ? `🟡 ${(Number(k.share) * 100).toFixed(0)}%` : "⛔ 0% (Bloquea)";
          }
          return `<tr><td><strong>${escapeHtml(k.kpi_name)}</strong></td><td class="num-right">${fmtNum(k.kpi_score)}</td><td class="num-right">${shareText}</td><td class="num-right ${vCls}">${fmtCOP(k.valor)}</td></tr>`;
        })
        .join("");

      return `
        <div class="kpi-section">
          <div class="kpi-section-header">
            <span>📌 ${escapeHtml(tipo)} (${items.length})</span>
            <span class="mono ${subCls}">Subtotal: ${fmtCOP(sub)}</span>
          </div>
          <table>
            <thead><tr><th>KPI / Concepto</th><th class="num-right">Score Real</th><th class="num-right">Share / Estado</th><th class="num-right">Valor</th></tr></thead>
            <tbody>${rowsHtml}</tbody>
          </table>
        </div>`;
    })
    .join("");

  const val = f.validacion || { estado: "PENDIENTE", comentario: "", revisor: "" };
  document.getElementById("fichaEstadoValBadge").innerHTML = badgeRevision(val.estado);
  document.getElementById("valComentario").value = val.comentario || "";
  if (val.revisor) document.getElementById("valRevisor").value = val.revisor;

  document.getElementById("modalFicha360").showModal();
}

async function enviarValidacion(estado) {
  if (!state.fichaActiva || !state.corteActivoId) return;
  const revisor = document.getElementById("valRevisor").value.trim() || "Operación";
  const comentario = document.getElementById("valComentario").value.trim();
  const msgEl = document.getElementById("fichaValMsg");

  if (estado === "OBJECION" && !comentario) {
    msgEl.style.color = "var(--danger)";
    msgEl.textContent = "Escribe el motivo de la objeción antes de guardar.";
    return;
  }

  try { localStorage.setItem("axioma_revisor", revisor); } catch {}

  const res = await fetch(`/api/historial/${state.corteActivoId}/validacion`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      employee_ccms_id: state.fichaActiva.employee_ccms_id,
      lob: state.fichaActiva.lob,
      sublob: state.fichaActiva.sublob,
      estado,
      comentario,
      revisor,
    }),
  });

  if (!res.ok) {
    msgEl.style.color = "var(--danger)";
    msgEl.textContent = "Error al guardar validación.";
    return;
  }

  document.getElementById("fichaEstadoValBadge").innerHTML = badgeRevision(estado);
  msgEl.style.color = "var(--success)";
  msgEl.textContent = "✓ Guardado correctamente.";
  await consultarAgentes();
  actualizarBadgeObjeciones();
}

// =============================================================================
// RESUMEN GERENCIAL & BANDEJA VALIDACIONES
// =============================================================================
async function cargarResumenGerencial() {
  if (!state.corteActivoId) return;
  const agrupar = document.getElementById("selAgruparPor").value;
  const res = await fetch(`/api/historial/${state.corteActivoId}/resumen?agrupar_por=${agrupar}`);
  const data = await res.json();
  const grupos = data.grupos || [];
  const totalGlobal = grupos.reduce((acc, g) => acc + (g.bono_total || 0), 0) || 1;

  document.getElementById("tbodyResumen").innerHTML = grupos
    .map((g) => {
      const pct = Math.max(0, Math.min(100, (g.bono_total / totalGlobal) * 100));
      const modCls = g.modificadores < 0 ? "neg" : g.modificadores > 0 ? "pos" : "";
      return `
        <tr data-campo="${agrupar}" data-grupo="${escapeHtml(g.grupo)}">
          <th scope="row"><strong>${escapeHtml(g.grupo)}</strong></th>
          <td class="num-right">${g.agentes}</td>
          <td class="num-right">${g.pct_con_bono}%</td>
          <td class="num-right">${fmtCOP(g.umbrales)}</td>
          <td class="num-right ${modCls}">${fmtCOP(g.modificadores)}</td>
          <td class="num-right">${fmtCOP(g.ventas)}</td>
          <td class="num-right ${g.prorrateo < 0 ? "neg" : ""}">${fmtCOP(g.prorrateo)}</td>
          <td class="num-right pos">${fmtCOP(g.bono_total)}</td>
          <td class="num-right">${fmtCOP(g.promedio)}</td>
          <td>
            <div style="font-size:0.72rem; margin-block-end:2px;" class="mono">${pct.toFixed(1)}%</div>
            <div class="bar-track"><div class="bar-fill" style="inline-size:${pct}%"></div></div>
          </td>
          <td>
            <span class="badge badge-success">${g.conformes} ✓</span>
            ${g.objeciones > 0 ? `<span class="badge badge-danger">${g.objeciones} 🚩</span>` : ""}
          </td>
        </tr>`;
    })
    .join("");
}

async function filtrarDesdeResumen(campo, valor) {
  limpiarSelectsSinRecargar();
  await cargarFiltrosCascada();
  const map = { lob: "fLob", sublob: "fSublob", supervisor: "fSupervisor", accm: "fAccm", director: "fDirector" };
  if (map[campo]) document.getElementById(map[campo]).value = valor;
  else document.getElementById("fBuscar").value = valor;
  selectTab("panel-historial");
  await consultarAgentes();
}

async function actualizarBadgeObjeciones() {
  if (!state.corteActivoId) return;
  const res = await fetch(`/api/historial/${state.corteActivoId}/validaciones`);
  const data = await res.json();
  const obj = (data.validaciones || []).filter((v) => v.estado === "OBJECION").length;
  const badge = document.getElementById("badgeObjeciones");
  badge.textContent = obj;
  badge.hidden = obj === 0;
}

async function cargarBandejaValidaciones() {
  if (!state.corteActivoId) return;
  const res = await fetch(`/api/historial/${state.corteActivoId}/validaciones`);
  const data = await res.json();
  const items = data.validaciones || [];
  const tbody = document.getElementById("tbodyValidaciones");

  if (items.length === 0) {
    tbody.innerHTML = `<tr><td colspan="10" style="text-align:center; padding:2rem; color:var(--text-muted);">Aún no hay validaciones registradas.</td></tr>`;
    return;
  }

  tbody.innerHTML = items
    .map(
      (v) => `
      <tr data-ccms="${escapeHtml(v.employee_ccms_id)}" data-lob="${escapeHtml(v.lob)}" data-sublob="${escapeHtml(v.sublob)}">
        <th scope="row" class="mono" style="font-size:0.75rem;">${escapeHtml(v.actualizado_en)}</th>
        <td>${badgeRevision(v.estado)}</td>
        <td class="mono" style="font-weight:700;">${escapeHtml(v.employee_ccms_id)}</td>
        <td><strong>${escapeHtml(v.employee_name || v.employee_ccms_id)}</strong></td>
        <td style="font-size:0.78rem;">${escapeHtml(v.lob)} / ${escapeHtml(v.sublob)}</td>
        <td style="font-size:0.78rem;">${escapeHtml(v.supervisor_name || "—")}</td>
        <td class="num-right pos">${fmtCOP(v.bono_total)}</td>
        <td>${escapeHtml(v.revisor)}</td>
        <td>${escapeHtml(v.comentario || "—")}</td>
        <td><button type="button" class="btn btn-secondary btn-sm">🔍 Revisar</button></td>
      </tr>`
    )
    .join("");
}

// =============================================================================
// SUBIR CSV BonusEngine
// =============================================================================
async function confirmarSubidaCSV() {
  const fileInput = document.getElementById("inputArchivoCSV");
  const nombreCorte = document.getElementById("inputNombreCorte").value.trim();
  const statusEl = document.getElementById("statusSubirCSV");
  if (!fileInput.files || !fileInput.files[0]) {
    statusEl.textContent = "Selecciona primero un archivo CSV de BonusEngine.";
    return;
  }

  const btn = document.getElementById("btnConfirmarCSV");
  btn.disabled = true;
  btn.textContent = "Procesando...";
  statusEl.textContent = "";

  try {
    const fd = new FormData();
    fd.append("file", fileInput.files[0]);
    if (nombreCorte) fd.append("nombre_corte", nombreCorte);

    const res = await fetch("/api/historial/cargar-csv", { method: "POST", body: fd });
    const data = await res.json();
    if (!res.ok) throw new Error(data.detail || "Error al cargar CSV");

    document.getElementById("modalSubirCSV").close();
    showToast(`✓ Corte cargado: ${data.total_agentes} colaboradores (${fmtCOP(data.monto_total)})`);
    await cargarListaCortes(data.corte_id);
  } catch (err) {
    statusEl.textContent = err.message;
  } finally {
    btn.disabled = false;
    btn.textContent = "Guardar y Organizar";
  }
}

// =============================================================================
// PANEL 4: AXIOMA — MODELOS (.TXT) & KPIS
// =============================================================================
async function subirPlantillasModelos() {
  const input = document.getElementById("inputModelosTxt");
  const lbl = document.getElementById("lblEstadoModelosUpload");
  if (!input.files || input.files.length === 0) {
    lbl.className = "badge badge-warning";
    lbl.textContent = "Selecciona 1 o más archivos .txt";
    return;
  }

  const fd = new FormData();
  for (const f of input.files) fd.append("files", f);

  lbl.className = "badge badge-primary";
  lbl.textContent = "Cargando modelos...";

  try {
    const res = await fetch("/api/modelos/cargar-plantillas", { method: "POST", body: fd });
    const data = await res.json();
    if (!res.ok) throw new Error(data.detail || "Error al cargar plantillas");

    lbl.className = "badge badge-success";
    lbl.textContent = `✓ ${data.total_modelos_guardados} modelo(s) guardado(s)`;
    input.value = "";
    showToast(`✓ ${data.total_modelos_guardados} modelo(s) AXIOMA cargados al catálogo`);
    await cargarCatalogoModelos();
    await cargarModelosAplicados();
  } catch (err) {
    lbl.className = "badge badge-danger";
    lbl.textContent = err.message;
  }
}

async function cargarCatalogoModelos() {
  const res = await fetch("/api/modelos/catalogo");
  const data = await res.json();
  const modelos = data.modelos || [];
  document.getElementById("lblCountCatalogo").textContent = modelos.length;

  const tbody = document.getElementById("tbodyCatalogoModelos");
  if (modelos.length === 0) {
    tbody.innerHTML = `<tr><td colspan="9" style="text-align:center; padding:1.5rem; color:var(--text-muted);">Aún no has subido plantillas .txt de modelos.</td></tr>`;
    return;
  }

  tbody.innerHTML = modelos
    .map(
      (m) => `
      <tr>
        <th scope="row">${escapeHtml(m.client)}</th>
        <td><strong>${escapeHtml(m.lob)}</strong></td>
        <td>${escapeHtml(m.sublob)}</td>
        <td><span class="badge badge-neutral">${escapeHtml(m.role)}</span></td>
        <td><span class="badge badge-primary">${escapeHtml(m.tenure)}</span></td>
        <td class="num-right pos">${m.bono_base ? fmtCOP(m.bono_base) : "—"}</td>
        <td style="font-size:0.76rem;">🔑 ${m.n_llaves} · 🎯 ${m.n_umbrales} · ⚖️ ${m.n_modificadores} · 💰 ${m.n_pagos}</td>
        <td style="font-size:0.74rem; color:var(--text-muted);">${escapeHtml(m.periodo)}<br>${escapeHtml(m.archivo_origen)}</td>
        <td><button type="button" class="btn btn-secondary btn-sm" data-del-modelo="${m.id}">🗑️</button></td>
      </tr>`
    )
    .join("");
}

async function eliminarModeloCatalogo(id) {
  const res = await fetch(`/api/modelos/${id}`, { method: "DELETE" });
  if (res.ok) {
    showToast("Modelo eliminado del catálogo.");
    await cargarCatalogoModelos();
  }
}

async function subirPlantilla4(input) {
  const file = input.files[0];
  if (!file) return;
  const lbl = document.getElementById("lblEstadoPlantilla4");
  lbl.textContent = `Procesando ${file.name}...`;
  const fd = new FormData();
  fd.append("file", file);
  try {
    const res = await fetch("/api/fuente/cargar-archivo", { method: "POST", body: fd });
    const data = await res.json();
    if (!res.ok) throw new Error(data.detail || "Error en carga");
    lbl.className = "badge badge-success";
    lbl.textContent = `✓ ${file.name} (${data.resumen.total_agentes} ag.)`;
    document.getElementById("boxResultadoModelos").innerHTML = `
      <div class="kpi-section" style="padding:0.85rem;">
        <strong>✓ KPIs procesados:</strong> ${data.resumen.total_agentes} agentes · ${data.resumen.agentes_con_bono} con bono · Total: <strong>${fmtCOP(data.resumen.monto_total)}</strong>
      </div>`;
  } catch (err) {
    lbl.className = "badge badge-danger";
    lbl.textContent = err.message;
  }
}

async function procesarQueryPegada() {
  const texto = document.getElementById("txtQueryPegado").value.trim();
  if (!texto) { showToast("Pega primero las filas de tu Query SQL."); return; }
  const res = await fetch("/api/fuente/parsear-texto", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ texto, nombre_referencia: "Query_SQL_En_Vivo" }),
  });
  const data = await res.json();
  if (!res.ok) { showToast(data.detail || "Error al procesar Query."); return; }
  document.getElementById("lblEstadoPlantilla4").className = "badge badge-success";
  document.getElementById("lblEstadoPlantilla4").textContent = `✓ Query (${data.resumen.total_agentes} ag.)`;
  document.getElementById("boxResultadoModelos").innerHTML = `
    <div class="kpi-section" style="padding:0.85rem;">
      <strong>✓ Query procesada:</strong> ${data.resumen.total_agentes} agentes · ${data.resumen.agentes_con_bono} con bono · Total: <strong>${fmtCOP(data.resumen.monto_total)}</strong>
    </div>`;
}

async function generarPaquetesBonusEngine() {
  const res = await fetch("/api/despacho/generar-paquetes", { method: "POST" });
  const data = await res.json();
  if (!res.ok) { showToast(data.detail || "Primero carga un archivo de KPIs o Query."); return; }
  document.getElementById("boxResultadoModelos").innerHTML = `
    <div class="kpi-section" style="padding:0.85rem; background:var(--success-soft);">
      <strong>📦 Paquetes 01–04 generados:</strong>
      01-Estructura (${data.estadisticas.total_modelos_01}) · 02-Programas (${data.estadisticas.total_modificadores_02}) · 03-Jerarquía (${data.estadisticas.total_jerarquia_03}) · 04-KPIs (${data.estadisticas.total_kpis_04})
      <div style="margin-block-start:0.55rem;">
        <a class="btn btn-success btn-sm" href="/api/despacho/descargar-zip">⬇️ Descargar ZIP Oficial</a>
      </div>
    </div>`;
}

async function ejecutarAuditoriaIA() {
  const res = await fetch("/api/ia/diagnosticar", { method: "POST" });
  const data = await res.json();
  if (!res.ok) { showToast(data.detail || "Carga KPIs primero para auditar."); return; }
  const hallazgos = (data.hallazgos || []).map((h) => `<li><strong>${escapeHtml(h.titulo)}:</strong> ${escapeHtml(h.descripcion)}</li>`).join("");
  document.getElementById("boxResultadoModelos").innerHTML = `
    <div class="kpi-section" style="padding:0.85rem;">
      <strong>🤖 Dictamen IA:</strong>
      <p style="margin:0.35rem 0; font-size:0.84rem;">${escapeHtml(data.dictamen_ia)}</p>
      <ul style="padding-inline-start:1.2rem; font-size:0.82rem;">${hallazgos || "<li>Sin anomalías críticas.</li>"}</ul>
    </div>`;
}

async function sincronizarRoster() {
  const res = await fetch("/api/roster/sincronizar", { method: "POST" });
  const data = await res.json();
  showToast(data.mensaje || "Sincronización completada.");
}

// =============================================================================
// MÓDULOS 2 & 3: 4 IMPORTS + PLANTILLAS EXCEL PB + CONCILIACIÓN 3 VÍAS
// =============================================================================
let colaArchivosImports = [];
let colaArchivosPB = [];

function actualizarColaImports(fileList) {
  const exts = [".txt", ".tsv", ".csv", ".xlsx", ".xlsm"];
  colaArchivosImports = Array.from(fileList || []).filter((f) => {
    const n = f.name.toLowerCase();
    return !n.startsWith("~$") && exts.some((ext) => n.endsWith(ext));
  });
  const lbl = document.getElementById("lblColaImports");
  lbl.className = colaArchivosImports.length > 0 ? "badge badge-primary" : "badge badge-neutral";
  lbl.textContent = `${colaArchivosImports.length} archivo${colaArchivosImports.length === 1 ? "" : "s"} listo${colaArchivosImports.length === 1 ? "" : "s"}`;
}

function actualizarColaPB(fileList) {
  const exts = [".xlsx", ".xlsm", ".xlsb"];
  colaArchivosPB = Array.from(fileList || []).filter((f) => {
    const n = f.name.toLowerCase();
    return !n.startsWith("~$") && exts.some((ext) => n.endsWith(ext));
  });
  const lbl = document.getElementById("lblColaPB");
  lbl.className = colaArchivosPB.length > 0 ? "badge badge-success" : "badge badge-neutral";
  lbl.textContent = `${colaArchivosPB.length} excel${colaArchivosPB.length === 1 ? "" : "s"} listo${colaArchivosPB.length === 1 ? "" : "s"}`;
}

async function subir4Imports() {
  const nombre = document.getElementById("inputNombreLoteImports").value.trim();
  const loteExistente = document.getElementById("selDestinoLoteImports").value;
  const lbl = document.getElementById("lblEstado4Imports");
  if (colaArchivosImports.length === 0) {
    lbl.className = "badge badge-warning";
    lbl.textContent = "Elige archivos o carpeta primero";
    return;
  }

  const fd = new FormData();
  for (const f of colaArchivosImports) fd.append("files", f, f.name);
  if (nombre && !loteExistente) fd.append("nombre_lote", nombre);
  if (loteExistente) fd.append("lote_id_existente", loteExistente);

  lbl.className = "badge badge-primary";
  lbl.textContent = `Auditando ${colaArchivosImports.length} archivos...`;

  try {
    const res = await fetch("/api/imports/cargar-lote", { method: "POST", body: fd });
    const data = await res.json();
    if (!res.ok) throw new Error(data.detail || "Error al auditar imports");

    lbl.className = data.estado_salud === "OK" ? "badge badge-success" : data.estado_salud === "ALERTA" ? "badge badge-warning" : "badge badge-danger";
    lbl.textContent = `Salud: ${data.estado_salud}`;
    colaArchivosImports = [];
    document.getElementById("input4Imports").value = "";
    document.getElementById("inputCarpeta4Imports").value = "";
    document.getElementById("lblColaImports").textContent = "0 archivos listos";
    document.getElementById("lblColaImports").className = "badge badge-neutral";

    renderAuditoriaImports(data);
    await cargarResumenImportsYPB(data.lote_id, null);
    showToast(`✓ Lote #${data.lote_id} actualizado (${data.totales["04"]} filas KPIs)`);
  } catch (err) {
    lbl.className = "badge badge-danger";
    lbl.textContent = err.message;
  }
}

function renderAuditoriaImports(lote) {
  const box = document.getElementById("boxAuditoriaImports");
  const alertas = lote.alertas || [];
  const t = lote.totales || { "01": lote.total_01, "02": lote.total_02, "03": lote.total_03, "04": lote.total_04, agentes_04: lote.total_agentes_04 };
  const arch = lote.clasificados || lote.archivos || {};
  const totalArch = ["01", "02", "03", "04"].reduce((acc, k) => acc + (arch[k] ? arch[k].length : 0), 0);

  const alertasHtml = alertas.length === 0
    ? `<div style="padding:0.75rem; background:var(--success-soft); color:var(--success); border-radius:8px; font-size:0.82rem; font-weight:700;">✅ Todos los Imports pasaron la auditoría sin errores de jerarquía, duplicados ni escala.</div>`
    : alertas.map((a) => `
        <div style="padding:0.7rem 0.85rem; margin-block-end:0.5rem; border-radius:8px; background:${a.nivel === "CRITICO" ? "var(--danger-soft)" : "var(--warning-soft)"}; border-inline-start:4px solid ${a.nivel === "CRITICO" ? "var(--danger)" : "var(--warning)"};">
          <div style="font-weight:700; font-size:0.82rem; color:${a.nivel === "CRITICO" ? "var(--danger)" : "var(--warning)"};">${escapeHtml(a.titulo)}</div>
          <div style="font-size:0.77rem; margin-block-start:2px;">${escapeHtml(a.detalle)}</div>
          ${(a.afectados || []).length ? `<div class="mono" style="font-size:0.72rem; color:var(--text-muted); margin-block-start:4px;">Ejemplos: ${escapeHtml(a.afectados.slice(0, 6).join(", "))}</div>` : ""}
        </div>`).join("");

  box.innerHTML = `
    <div style="font-size:0.78rem; color:var(--text-muted); margin-block-end:0.45rem;">
      <strong>Lote activo:</strong> ${escapeHtml(lote.nombre)} (${totalArch} archivos acumulados)
    </div>
    <div style="display:flex; gap:0.45rem; flex-wrap:wrap; margin-block-end:0.65rem;">
      <span class="badge ${t["01"] > 0 ? "badge-success" : "badge-neutral"}">01-Est: ${t["01"] || 0}</span>
      <span class="badge ${t["02"] > 0 ? "badge-success" : "badge-neutral"}">02-Prog: ${t["02"] || 0}</span>
      <span class="badge ${t["03"] > 0 ? "badge-success" : "badge-neutral"}">03-Jer: ${t["03"] || 0}</span>
      <span class="badge ${t["04"] > 0 ? "badge-success" : "badge-neutral"}">04-KPIs: ${t["04"] || 0} (${t.agentes_04 || 0} ag.)</span>
    </div>
    ${alertasHtml}`;
}

async function subirExcelPB() {
  const nombre = document.getElementById("inputNombreCargaPB").value.trim();
  const pbExistente = document.getElementById("selDestinoCargaPB").value;
  const lbl = document.getElementById("lblEstadoExcelPB");
  if (colaArchivosPB.length === 0) {
    lbl.className = "badge badge-warning";
    lbl.textContent = "Elige Excels o carpeta primero";
    return;
  }

  const fd = new FormData();
  for (const f of colaArchivosPB) fd.append("files", f, f.name);
  if (nombre && !pbExistente) fd.append("nombre_carga", nombre);
  if (pbExistente) fd.append("carga_pb_id_existente", pbExistente);

  lbl.className = "badge badge-primary";
  lbl.textContent = `Leyendo ${colaArchivosPB.length} Excel(s)...`;

  try {
    const res = await fetch("/api/pb/cargar-excel", { method: "POST", body: fd });
    const data = await res.json();
    if (!res.ok) throw new Error(data.detail || "Error al leer Excel PB");

    lbl.className = "badge badge-success";
    lbl.textContent = `✓ ${data.total_agentes} agentes`;
    colaArchivosPB = [];
    document.getElementById("inputExcelPB").value = "";
    document.getElementById("inputCarpetaPB").value = "";
    document.getElementById("lblColaPB").textContent = "0 excels listos";
    document.getElementById("lblColaPB").className = "badge badge-neutral";

    renderResumenPB(data);
    await cargarResumenImportsYPB(null, data.carga_pb_id);
    showToast(`✓ Consolidado PB actualizado: ${data.total_agentes} agentes (${fmtCOP(data.monto_total_pb)})`);
  } catch (err) {
    lbl.className = "badge badge-danger";
    lbl.textContent = err.message;
  }
}

function renderResumenPB(pb) {
  const box = document.getElementById("boxResumenPB");
  const hojas = pb.hojas_procesadas || pb.hojas || [];
  const errs = pb.errores || [];
  box.innerHTML = `
    <div style="padding:0.75rem; background:var(--success-soft); border-radius:8px; margin-block-end:0.6rem; font-size:0.82rem;">
      <strong>📑 ${escapeHtml(pb.nombre)}</strong> · <strong>${pb.total_agentes}</strong> agentes · Total Excel PB: <strong class="mono">${fmtCOP(pb.monto_total_pb)}</strong>
    </div>
    ${errs.length ? `<div style="padding:0.55rem; background:var(--warning-soft); border-radius:8px; font-size:0.75rem; margin-block-end:0.5rem;">⚠️ Omitidos (${errs.length}): ${errs.map((e) => escapeHtml(e.archivo)).join(", ")}</div>` : ""}
    <div style="display:flex; gap:0.4rem; flex-wrap:wrap; max-block-size:140px; overflow-y:auto;">
      ${hojas.map((h) => `<span class="badge badge-neutral">${escapeHtml(h.hoja)} (${h.agentes} · ${fmtCOP(h.monto_pb)})</span>`).join("")}
    </div>`;
}

async function cargarResumenImportsYPB(selLoteId = null, selPbId = null) {
  const [resImp, resPB] = await Promise.all([fetch("/api/imports/lotes"), fetch("/api/pb/cargas")]);
  const dImp = await resImp.json();
  const dPB = await resPB.json();

  const selImp = document.getElementById("selDestinoLoteImports");
  const prevImp = selLoteId ? String(selLoteId) : selImp.value;
  selImp.innerHTML =
    `<option value="">🆕 Crear nuevo Lote Consolidado</option>` +
    (dImp.lotes || []).map((l) => `<option value="${l.id}">➕ Agregar a: ${escapeHtml(l.nombre)} (${l.total_04} KPIs)</option>`).join("");
  if (prevImp && (dImp.lotes || []).some((l) => String(l.id) === prevImp)) selImp.value = prevImp;
  else if (dImp.lotes && dImp.lotes.length > 0) selImp.value = String(dImp.lotes[0].id);

  const selPB = document.getElementById("selDestinoCargaPB");
  const prevPB = selPbId ? String(selPbId) : selPB.value;
  selPB.innerHTML =
    `<option value="">🆕 Crear nuevo Consolidado PB</option>` +
    (dPB.cargas || []).map((p) => `<option value="${p.id}">➕ Agregar a: ${escapeHtml(p.nombre)} (${p.total_agentes} ag.)</option>`).join("");
  if (prevPB && (dPB.cargas || []).some((p) => String(p.id) === prevPB)) selPB.value = prevPB;
  else if (dPB.cargas && dPB.cargas.length > 0) selPB.value = String(dPB.cargas[0].id);

  if (dImp.lotes && dImp.lotes.length > 0) {
    const activeLote = dImp.lotes.find((l) => String(l.id) === selImp.value) || dImp.lotes[0];
    document.getElementById("lblEstado4Imports").className = activeLote.estado_salud === "OK" ? "badge badge-success" : "badge badge-warning";
    document.getElementById("lblEstado4Imports").textContent = `Salud: ${activeLote.estado_salud}`;
    renderAuditoriaImports(activeLote);
  }
  if (dPB.cargas && dPB.cargas.length > 0) {
    const activePB = dPB.cargas.find((p) => String(p.id) === selPB.value) || dPB.cargas[0];
    document.getElementById("lblEstadoExcelPB").className = "badge badge-success";
    document.getElementById("lblEstadoExcelPB").textContent = `${activePB.total_agentes} agentes`;
    renderResumenPB(activePB);
  }
}

async function cargarSelectoresMatch() {
  const [rCortes, rImp, rPB] = await Promise.all([
    fetch("/api/historial/cortes"),
    fetch("/api/imports/lotes"),
    fetch("/api/pb/cargas"),
  ]);
  const cortes = (await rCortes.json()).cortes || [];
  const lotes = (await rImp.json()).lotes || [];
  const cargas = (await rPB.json()).cargas || [];

  const sCorte = document.getElementById("selMatchCorte");
  sCorte.innerHTML = cortes.map((c) => `<option value="${c.id}">${escapeHtml(c.nombre)} (${c.total_agentes} ag.)</option>`).join("") || `<option value="">Sin consolidado</option>`;
  if (state.corteActivoId) sCorte.value = String(state.corteActivoId);

  const sImp = document.getElementById("selMatchImports");
  sImp.innerHTML = `<option value="">(Opcional) Sin lote de Imports</option>` + lotes.map((l) => `<option value="${l.id}">${escapeHtml(l.nombre)} [${l.estado_salud}]</option>`).join("");
  if (lotes.length > 0) sImp.value = String(lotes[0].id);

  const sPB = document.getElementById("selMatchPB");
  sPB.innerHTML = `<option value="">(Opcional) Sin plantilla PB</option>` + cargas.map((p) => `<option value="${p.id}">${escapeHtml(p.nombre)} (${p.total_agentes} ag. · ${fmtCOP(p.monto_total_pb)})</option>`).join("");
  if (cargas.length > 0) sPB.value = String(cargas[0].id);

  if (cortes.length > 0 && (cargas.length > 0 || lotes.length > 0)) {
    await ejecutarMatch3Vias();
  }
}

async function eliminarLoteImportsActivo() {
  const id = document.getElementById("selDestinoLoteImports").value;
  if (!id) { showToast("Selecciona un lote existente para eliminar."); return; }
  const res = await fetch(`/api/imports/lotes/${id}`, { method: "DELETE" });
  if (res.ok) {
    document.getElementById("boxAuditoriaImports").innerHTML = "";
    document.getElementById("lblEstado4Imports").textContent = "Lote eliminado";
    await cargarResumenImportsYPB();
    showToast("🗑️ Lote de Imports eliminado.");
  }
}

async function eliminarCargaPBActiva() {
  const id = document.getElementById("selDestinoCargaPB").value;
  if (!id) { showToast("Selecciona un consolidado PB existente para eliminar."); return; }
  const res = await fetch(`/api/pb/cargas/${id}`, { method: "DELETE" });
  if (res.ok) {
    document.getElementById("boxResumenPB").innerHTML = "";
    document.getElementById("lblEstadoExcelPB").textContent = "Carga PB eliminada";
    await cargarResumenImportsYPB();
    showToast("🗑️ Consolidado PB eliminado.");
  }
}

async function ejecutarMatch3Vias() {
  const corteId = document.getElementById("selMatchCorte").value;
  const impId = document.getElementById("selMatchImports").value;
  const pbId = document.getElementById("selMatchPB").value;
  const estado = document.getElementById("selMatchEstado").value;
  const ocultarCero = document.getElementById("chkOcultarBonoCero").checked;
  const buscar = document.getElementById("inputMatchBuscar").value.trim();

  const params = new URLSearchParams({
    solo_alcance_pb: "true",
    ocultar_bono_cero: ocultarCero ? "true" : "false",
    estado_filtro: estado,
    buscar,
  });
  if (corteId) params.set("corte_id", corteId);
  if (impId) params.set("import_lote_id", impId);
  if (pbId) params.set("carga_pb_id", pbId);

  const res = await fetch(`/api/conciliacion/match?${params.toString()}`);
  const data = await res.json();
  const r = data.resumen || {};
  state.matchAgentes = data.agentes || [];

  const pctOk = r.total_conciliados ? ((r.match_perfecto / r.total_conciliados) * 100).toFixed(1) : "0.0";
  document.getElementById("mStatTotal").textContent = r.total_conciliados || 0;
  document.getElementById("mStatMatchPct").textContent = `${pctOk}% match perfecto${r.ocultados_bono_cero ? ` (${r.ocultados_bono_cero} en $0 ocultos)` : ""}`;
  document.getElementById("mStatOk").textContent = r.match_perfecto || 0;
  document.getElementById("mStatDiff").textContent = r.diferencia_bono || 0;
  document.getElementById("mStatSoloPB").textContent = r.solo_en_pb || 0;
  document.getElementById("mStatSoloTP").textContent = `Solo en NC: ${r.solo_en_tp || 0}`;
  document.getElementById("mStatMontoPB").textContent = fmtCOP(r.monto_pb_total);
  document.getElementById("mStatMontoTP").textContent = `BonusEngine: ${fmtCOP(r.monto_tp_total)}`;
  const dEl = document.getElementById("mStatDiffNeta");
  dEl.textContent = fmtCOP(r.diferencia_neta);
  dEl.className = `stat-value ${Math.abs(r.diferencia_neta || 0) <= 100 ? "success" : "danger"}`;

  const badgeMatch = (est) => {
    if (est === "MATCH_PERFECTO") return `<span class="badge badge-success">✅ Match OK</span>`;
    if (est === "DIFERENCIA_BONO") return `<span class="badge badge-warning">⚠️ Diff Bono</span>`;
    if (est === "SOLO_EN_PB") return `<span class="badge badge-danger">🔴 Falta en NC</span>`;
    if (est === "SOLO_EN_TP") return `<span class="badge badge-primary">🟠 Solo en NC</span>`;
    return `<span class="badge badge-warning">🟡 Alerta Imp</span>`;
  };

  const tbody = document.getElementById("tbodyMatch");
  if (state.matchAgentes.length === 0) {
    tbody.innerHTML = `<tr><td colspan="11" style="text-align:center; padding:2rem; color:var(--text-muted);">No hay registros para los criterios seleccionados.</td></tr>`;
    return;
  }

  tbody.innerHTML = state.matchAgentes
    .slice(0, 250)
    .map((a, idx) => {
      const diffCls = Math.abs(a.diferencia_bono) <= 100 ? "pos" : "neg";
      const pill = (ok, lbl) => `<span class="badge ${ok ? "badge-success" : "badge-neutral"}" style="padding:0.12rem 0.4rem;">${lbl}</span>`;
      return `
        <tr data-match-idx="${idx}">
          <th scope="row" class="mono">${escapeHtml(a.ccms_id)}</th>
          <td>${badgeMatch(a.estado_match)}</td>
          <td><strong>${escapeHtml(a.nombre)}</strong></td>
          <td style="font-size:0.78rem;">${escapeHtml(a.supervisor)}</td>
          <td style="font-size:0.76rem;"><strong>${escapeHtml(a.lob)}</strong><br><span style="color:var(--text-muted);">${escapeHtml(a.sublob)}</span></td>
          <td>${pill(a.en_pb, "PB")} ${pill(a.en_03, "03")} ${pill(a.en_04, "04")} ${pill(a.en_tp, "NC")}</td>
          <td class="num-right">${fmtCOP(a.bono_pb)}</td>
          <td class="num-right">${fmtCOP(a.bono_tp)}</td>
          <td class="num-right ${diffCls}">${fmtCOP(a.diferencia_bono)}</td>
          <td class="num-right">${a.kpis_con_diff > 0 ? `<span class="badge badge-danger">${a.kpis_con_diff}</span>` : `<span class="badge badge-success">0</span>`}</td>
          <td><button type="button" class="btn btn-secondary btn-sm">🔍 3 Vías</button></td>
        </tr>`;
    })
    .join("");
}

function abrirModalDetalleMatch(idx) {
  const a = state.matchAgentes[idx];
  if (!a) return;
  document.getElementById("modMatchTitulo").textContent = `${a.nombre} — CCMS ${a.ccms_id}`;
  document.getElementById("modMatchSubtitulo").textContent = `${a.lob} / ${a.sublob} · Hoja PB: ${a.hoja_pb} · TL: ${a.supervisor} · Estado: ${a.estado_match}`;

  const kpisHtml = (a.kpis_comparados || [])
    .map((k) => `
      <tr style="${k.diferencia ? "background:var(--danger-soft);" : ""}">
        <td><strong>${escapeHtml(k.kpi)}</strong></td>
        <td class="num-right">${fmtNum(k.valor_pb)}</td>
        <td class="num-right">${fmtNum(k.valor_import_04)}</td>
        <td class="num-right">${fmtNum(k.valor_BonusEngine)}</td>
        <td>${k.diferencia ? `<span class="badge badge-danger">⚠️ Difiere</span>` : `<span class="badge badge-success">✓ OK</span>`}</td>
      </tr>`)
    .join("");

  document.getElementById("modMatchBody").innerHTML = `
    <div style="display:grid; grid-template-columns: repeat(3, 1fr); gap:0.75rem; margin-block-end:1rem;">
      <div class="stat-box" style="padding:0.75rem;"><span class="stat-label">Bono Excel PB</span><strong class="mono" style="font-size:1.15rem;">${fmtCOP(a.bono_pb)}</strong></div>
      <div class="stat-box" style="padding:0.75rem;"><span class="stat-label">Bono BonusEngine</span><strong class="mono" style="font-size:1.15rem;">${fmtCOP(a.bono_tp)}</strong></div>
      <div class="stat-box" style="padding:0.75rem;"><span class="stat-label">Diferencia (NC - PB)</span><strong class="mono ${Math.abs(a.diferencia_bono)<=100?'pos':'neg'}" style="font-size:1.15rem;">${fmtCOP(a.diferencia_bono)}</strong></div>
    </div>
    <div class="table-wrapper" style="max-block-size:420px;">
      <table>
        <thead><tr><th>KPI</th><th class="num-right">Excel PB</th><th class="num-right">Import 04</th><th class="num-right">BonusEngine CSV</th><th>Estado</th></tr></thead>
        <tbody>${kpisHtml || `<tr><td colspan="5" style="text-align:center; padding:1rem;">Sin KPIs comparables.</td></tr>`}</tbody>
      </table>
    </div>`;
  document.getElementById("modalDetalleMatch").showModal();
}

function descargarExcelMatch() {
  const corteId = document.getElementById("selMatchCorte").value;
  const impId = document.getElementById("selMatchImports").value;
  const pbId = document.getElementById("selMatchPB").value;
  const ocultarCero = document.getElementById("chkOcultarBonoCero").checked;
  const params = new URLSearchParams({
    solo_alcance_pb: "true",
    ocultar_bono_cero: ocultarCero ? "true" : "false",
  });
  if (corteId) params.set("corte_id", corteId);
  if (impId) params.set("import_lote_id", impId);
  if (pbId) params.set("carga_pb_id", pbId);
  window.location.href = `/api/conciliacion/exportar-excel?${params.toString()}`;
  showToast("Generando Excel de Conciliación 3 Vías...");
}
