"use strict";
const $ = s => document.querySelector(s);
const caseForm = $("#caso"), sample = $("#ejemplo");
let state, sourceStyle, draftStyle, timer, pending, suggestedType = null;

function notice(message) {
  $("#notice").textContent = message;
  clearTimeout(timer);
  timer = setTimeout(() => ($("#notice").textContent = ""), 7000);
}

async function api(path, data, binary = false) {
  const raw = data instanceof File;
  const res = await fetch("/api/" + path, data === undefined ? {} : {
    method: "POST",
    headers: { "Content-Type": raw ? "application/octet-stream" : "application/json" },
    body: raw ? data : JSON.stringify(data),
  });
  if (!res.ok) throw Error((await res.json().catch(() => ({}))).error || "No se pudo completar la operación.");
  return binary ? res.blob() : res.json();
}

const entries = form => Object.fromEntries(new FormData(form));

function formatDestinatario(template, sedeKey) {
  const s = state.sedes[sedeKey] || state.sedes.puno;
  return template.replace(/\{(\w+)\}/g, (_, k) => s[k] || "");
}

function populateTypeSelect(selectEl) {
  selectEl.replaceChildren();
  const groups = {};
  for (const [id, meta] of Object.entries(state.catalogo)) {
    (groups[meta.grupo] ||= []).push([id, meta.titulo]);
  }
  for (const [groupName, items] of Object.entries(groups)) {
    const og = document.createElement("optgroup");
    og.label = groupName;
    for (const [id, titulo] of items) og.append(new Option(titulo, id));
    selectEl.append(og);
  }
}

function updateTypeUI(updateDest = true) {
  const tipo = caseForm.tipo.value;
  const meta = state.catalogo[tipo];
  if (!meta) return;
  $("#objLabel").textContent = meta.objeto;
  $("#objInput").placeholder = meta.objeto_placeholder || "";
  if (updateDest) {
    caseForm.destinatario.value = formatDestinatario(meta.destinatario, caseForm.sede.value);
  }
  const chips = $("#sugerencias");
  chips.replaceChildren();
  for (const sug of meta.sugerencias || []) {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "chip";
    btn.textContent = sug;
    btn.onclick = () => {
      caseForm.motivo.value = sug;
      resetDraft();
    };
    chips.append(btn);
  }
}

function resetDraft() {
  $("#proposal").hidden = true;
  $("#mismatch").hidden = true;
  suggestedType = null;
  pending = null;
  $("#suggestion").value = "";
  $("#editor").value = "";
  $("#editor").hidden = true;
  $("#blank").hidden = false;
  $("#download").disabled = true;
  $("#copyBtn").disabled = true;
  $("#estado").textContent = "Sin generar";
}

function renderTemplates() {
  const q = ($("#tplSearch").value || "").toLowerCase().trim();
  const area = $("#tplArea").value;
  const list = (state.plantillas || []).filter(t => {
    if (area && t.area !== area) return false;
    if (q && !(`${t.titulo} ${t.area}`.toLowerCase().includes(q))) return false;
    return true;
  });
  $("#tplCount").textContent = list.length + " plantillas";
  const box = $("#tplList");
  box.replaceChildren();
  if (!list.length) {
    const empty = document.createElement("p");
    empty.textContent = "No se encontraron plantillas con ese filtro.";
    box.append(empty);
    return;
  }
  for (const t of list) {
    const card = document.createElement("div");
    card.className = "tpl-item";
    const badge = document.createElement("span");
    badge.className = "tpl-badge";
    badge.textContent = t.area;
    const name = document.createElement("div");
    name.className = "tpl-name";
    name.textContent = t.titulo;
    const actions = document.createElement("div");
    actions.className = "tpl-actions";

    const viewBtn = document.createElement("button");
    viewBtn.type = "button";
    viewBtn.className = "secondary small-btn";
    viewBtn.textContent = "Vista previa";
    viewBtn.onclick = async () => {
      try {
        const res = await fetch("/api/plantillas/ver?id=" + encodeURIComponent(t.id));
        const d = await res.json();
        if (!res.ok) throw Error(d.error || "No se pudo leer la plantilla.");
        $("#tplPreviewTitle").textContent = t.titulo + " (" + t.area + ")";
        $("#tplPreviewBody").textContent = d.parrafos.join("\n\n");
        $("#tplPreviewBox").hidden = false;
        $("#tplPreviewBox").scrollIntoView({ behavior: "smooth", block: "nearest" });
      } catch (err) { notice(err.message); }
    };

    const dlBtn = document.createElement("a");
    dlBtn.className = "primary small-btn";
    dlBtn.style.textDecoration = "none";
    dlBtn.textContent = "Descargar .docx";
    dlBtn.href = "/api/plantillas/descargar?id=" + encodeURIComponent(t.id);
    dlBtn.download = t.archivo;

    actions.append(viewBtn, dlBtn);
    card.append(badge, name, actions);
    box.append(card);
  }
}

async function init() {
  state = await api("estado");
  if (!caseForm.tipo.options.length) {
    populateTypeSelect(caseForm.tipo);
    populateTypeSelect(sample.tipo);
  }
  updateTypeUI(!caseForm.destinatario.value);
  renderTemplates();

  const inv = state.inventario, r = state.resultados;
  $("#inventory").textContent =
    `${inv.archivos} archivos DOCX útiles (${inv.plantillas || 0} plantillas Puno/Perú · ${inv.casos_locales || 0} casos locales) · ${inv.unicos} textos únicos`;
  $("#counts").replaceChildren();
  for (const [k, n] of Object.entries(inv.categorias).sort((a, b) => b[1] - a[1])) {
    const row = document.createElement("div"), num = document.createElement("b");
    num.textContent = n;
    row.append(state.tipos[k] || k.charAt(0).toUpperCase() + k.slice(1), num);
    $("#counts").append(row);
  }
  $("#saved").textContent = state.revisados + " ejemplos revisados incorporados por el usuario";

  $("#split").textContent =
    `${r.entrenamiento} entrenamiento · ${r.validacion} validación · ${r.prueba} prueba · ${r.categorias || Object.keys(state.tipos).length} categorías · ${r.vocabulario || "—"} tokens en vocabulario`;
  drawCurve();
  const metrics = [
    ["Plantilla (frecuente)", r.plantilla + " / " + r.prueba, "—", "—", "—", "—"],
    ...Object.entries(r.modelos).map(([k, v]) => [
      k === "lstm" ? "LSTM (multitarea)" : "Transformer (multitarea)",
      `${v.aciertos} / ${r.prueba} (${Math.round((100 * v.aciertos) / Math.max(1, r.prueba))}%)`,
      v.precision_tokens !== undefined ? v.precision_tokens + "%" : "—",
      v.aciertos_categoria !== undefined ? `${v.aciertos_categoria} / ${r.prueba} (${v.precision_categoria}%)` : "—",
      v.epoca,
      v.perdidas[v.epoca - 1][1],
    ]),
  ];
  $("#metrics").replaceChildren();
  for (const values of metrics) {
    const row = $("#metrics").insertRow();
    values.forEach(v => (row.insertCell().textContent = String(v)));
  }
}

for (const b of document.querySelectorAll("nav button")) {
  b.onclick = () => {
    for (const s of document.querySelectorAll("main>section")) s.hidden = s.id !== b.dataset.page;
    document.querySelector("[aria-current]")?.removeAttribute("aria-current");
    b.setAttribute("aria-current", "page");
  };
}

caseForm.tipo.onchange = () => { updateTypeUI(true); resetDraft(); };
caseForm.sede.onchange = () => { updateTypeUI(true); resetDraft(); };
caseForm.oninput = e => {
  if (e.target.name !== "tipo" && e.target.name !== "sede") resetDraft();
};

$("#demo").onclick = () => {
  const tipo = caseForm.tipo.value;
  const meta = state.catalogo[tipo];
  if (!meta || !meta.demo) return;
  const d = meta.demo;
  caseForm.nombre.value = d.nombre;
  caseForm.dni.value = d.dni;
  caseForm.domicilio.value = d.domicilio;
  caseForm.destinatario.value = formatDestinatario(meta.destinatario, caseForm.sede.value);
  caseForm.objeto.value = d.objeto;
  caseForm.motivo.value = d.motivo;
  caseForm.hechos.value = d.hechos;
  caseForm.anexos.value = d.anexos || "";
  resetDraft();
  notice(`Ejemplo de «${meta.titulo}» cargado.`);
};

$("#switchType").onclick = () => {
  if (!suggestedType) return;
  caseForm.tipo.value = suggestedType;
  updateTypeUI(true);
  resetDraft();
  notice(`Tipo cambiado a «${state.tipos[suggestedType]}». Vuelve a pulsar Generar borrador.`);
};

caseForm.onsubmit = async e => {
  e.preventDefault();
  const data = entries(caseForm);
  e.submitter.disabled = true;
  try {
    const d = await api("generar", data);
    if (JSON.stringify(data) !== JSON.stringify(entries(caseForm))) return;
    resetDraft();
    draftStyle = d.formato;
    $("#blank").hidden = true;
    if (d.advertencia && d.tipo_sugerido) {
      suggestedType = d.tipo_sugerido;
      $("#mismatchText").textContent = "Aviso de coherencia: " + d.advertencia;
      $("#switchType").textContent = "Cambiar a " + state.tipos[d.tipo_sugerido];
      $("#mismatch").hidden = false;
    }
    if (d.tokens_generados) {
      pending = d;
      $("#suggestion").value = d.petitorio;
      $("#origin").textContent =
        caseForm.motor.selectedOptions[0].text + " · " + d.tokens_generados + " tokens generados a partir del tipo y finalidad.";
      $("#proposal").hidden = false;
      $("#estado").textContent = "Revisar petitorio";
      $("#suggestion").focus();
    } else {
      showDraft(d.texto, "Plantilla");
    }
  } catch (err) {
    notice(err.message);
  } finally {
    e.submitter.disabled = false;
  }
};

function showDraft(text, engine) {
  $("#editor").value = text;
  $("#editor").hidden = false;
  $("#download").disabled = false;
  $("#copyBtn").disabled = false;
  $("#estado").textContent = engine + " · Listo para editar";
  $("#editor").focus();
}

$("#use").onclick = () => {
  const revised = $("#suggestion").value.trim();
  if (!pending || !revised) { notice("Escribe o revisa el petitorio."); return; }
  const full = pending.antes + revised + pending.despues;
  $("#proposal").hidden = true;
  pending = null;
  showDraft(full, caseForm.motor.selectedOptions[0].text);
};

$("#copyBtn").onclick = async () => {
  try {
    await navigator.clipboard.writeText($("#editor").value);
    notice("Texto copiado al portapapeles.");
  } catch {
    $("#editor").select();
    document.execCommand("copy");
    notice("Texto copiado.");
  }
};

$("#download").onclick = async () => {
  try {
    const blob = await api("word", { texto: $("#editor").value, formato: draftStyle }, true);
    const slug = (caseForm.tipo.value || "escrito").replace(/[^a-z0-9_]/gi, "_");
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = `Folio_${slug}.docx`;
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 2000);
  } catch (err) { notice(err.message); }
};

$("#tplSearch").oninput = renderTemplates;
$("#tplArea").onchange = renderTemplates;
$("#tplPreviewClose").onclick = () => ($("#tplPreviewBox").hidden = true);

// === LOTE EXCEL / CSV ===
let batchDocs = [], editingBatchIdx = null;

function renderBatchTable() {
  const tbody = $("#loteRows");
  tbody.replaceChildren();
  const okCount = batchDocs.filter(d => d.estado === "ok").length;
  const errCount = batchDocs.length - okCount;
  const warnCount = batchDocs.filter(d => d.estado === "ok" && d.advertencia).length;
  $("#loteSummary").textContent =
    `${batchDocs.length} filas procesadas · ${okCount} generados correctamente · ${errCount} con error` +
    (warnCount ? ` · ${warnCount} alertas de coherencia` : "");
  $("#loteExportZip").disabled = okCount === 0;

  batchDocs.forEach((doc, idx) => {
    const tr = tbody.insertRow();
    tr.insertCell().textContent = "#" + doc.fila;

    const clientCell = tr.insertCell();
    const strong = document.createElement("strong");
    strong.textContent = doc.nombre || "(Sin nombre)";
    const dniLine = document.createElement("div");
    dniLine.style.fontSize = "0.82rem";
    dniLine.style.color = "#5a6b63";
    dniLine.textContent = "DNI: " + (doc.dni || "—");
    clientCell.append(strong, dniLine);

    const typeCell = tr.insertCell();
    typeCell.append(document.createTextNode(doc.tipo_titulo));
    if (doc.tipo_detectado_ia) {
      const ia = document.createElement("span");
      ia.className = "badge-ia";
      ia.textContent = `IA ${doc.confianza_ia}%`;
      typeCell.append(ia);
    }
    if (doc.advertencia) {
      const warn = document.createElement("div");
      warn.className = "badge-warn";
      warn.textContent = doc.advertencia;
      typeCell.append(warn);
    }

    tr.insertCell().textContent = doc.sede || "—";

    const stCell = tr.insertCell();
    const badge = document.createElement("span");
    badge.className = doc.estado === "ok" ? "badge-ok" : "badge-err";
    badge.textContent = doc.estado === "ok" ? "Listo" : "Error";
    stCell.append(badge);
    if (doc.error) {
      const em = document.createElement("div");
      em.className = "row-err-msg";
      em.textContent = doc.error;
      stCell.append(em);
    }

    const actCell = tr.insertCell();
    if (doc.estado === "ok") {
      const wrap = document.createElement("div");
      wrap.className = "tpl-actions";

      const editBtn = document.createElement("button");
      editBtn.type = "button";
      editBtn.className = "secondary small-btn";
      editBtn.textContent = "Ver / Editar";
      editBtn.onclick = () => {
        editingBatchIdx = idx;
        $("#loteEditorTitle").textContent = `Fila #${doc.fila} · ${doc.archivo}`;
        $("#loteEditorText").value = doc.texto;
        if (doc.advertencia) {
          $("#loteEditorWarn").textContent = doc.advertencia;
          $("#loteEditorWarn").hidden = false;
        } else {
          $("#loteEditorWarn").hidden = true;
        }
        $("#loteEditorBox").hidden = false;
        $("#loteEditorBox").scrollIntoView({ behavior: "smooth", block: "nearest" });
      };

      const dlBtn = document.createElement("button");
      dlBtn.type = "button";
      dlBtn.className = "primary small-btn";
      dlBtn.textContent = "Word";
      dlBtn.onclick = async () => {
        try {
          const blob = await api("word", { texto: doc.texto, formato: doc.formato }, true);
          const a = document.createElement("a");
          a.href = URL.createObjectURL(blob);
          a.download = doc.archivo || `Folio_${idx + 1}.docx`;
          a.click();
          setTimeout(() => URL.revokeObjectURL(a.href), 2000);
        } catch (err) { notice(err.message); }
      };

      wrap.append(editBtn, dlBtn);
      actCell.append(wrap);
    } else {
      actCell.textContent = "—";
    }
  });
}

$("#loteForm").onsubmit = async e => {
  e.preventDefault();
  const f = $("#loteFile").files[0];
  if (!f) return;
  const btn = $("#loteSubmit");
  btn.disabled = true;
  btn.textContent = "Procesando filas…";
  $("#loteEditorBox").hidden = true;
  try {
    const qs = new URLSearchParams({
      archivo: f.name,
      motor: $("#loteMotor").value,
      sede: $("#loteSede").value,
    });
    const d = await api("lote/importar?" + qs.toString(), f);
    batchDocs = d.documentos || [];
    $("#loteResultsCard").hidden = false;
    renderBatchTable();
    notice(`Lote procesado: ${d.ok} documento(s) listos para exportar.`);
  } catch (err) {
    notice(err.message);
  } finally {
    btn.disabled = false;
    btn.textContent = "Procesar y generar documentos";
  }
};

$("#loteEditorSave").onclick = () => {
  if (editingBatchIdx === null || !batchDocs[editingBatchIdx]) return;
  batchDocs[editingBatchIdx].texto = $("#loteEditorText").value;
  notice(`Cambios guardados en ${batchDocs[editingBatchIdx].archivo}.`);
};

$("#loteEditorClose").onclick = () => {
  $("#loteEditorBox").hidden = true;
  editingBatchIdx = null;
};

$("#loteExportZip").onclick = async () => {
  const btn = $("#loteExportZip");
  btn.disabled = true;
  try {
    const blob = await api("lote/exportar", { documentos: batchDocs }, true);
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = "Folio_Documentos_Lote.zip";
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 2000);
    notice("Paquete ZIP con los Word y el resumen Excel descargado.");
  } catch (err) {
    notice(err.message);
  } finally {
    btn.disabled = batchDocs.filter(d => d.estado === "ok").length === 0;
  }
};

let paragraphs = [];
$("#parrafos").onchange = () => (sample.texto.value = paragraphs[$("#parrafos").value]);
$("#file").onchange = async e => {
  const f = e.target.files[0];
  $("#review").hidden = true;
  sample.revisado.checked = false;
  if (!f) return;
  try {
    const d = await api("extraer", f);
    if ($("#file").files[0] !== f) return;
    paragraphs = d.parrafos;
    sourceStyle = d.formato;
    $("#parrafos").replaceChildren();
    paragraphs.forEach((p, i) => $("#parrafos").add(new Option(p.slice(0, 90), i)));
    $("#parrafos").onchange();
    $("#review").hidden = false;
  } catch (err) { notice(err.message); }
};

sample.onsubmit = async e => {
  e.preventDefault();
  e.submitter.disabled = true;
  try {
    const result = await api("ejemplos", { ...entries(sample), revisado: sample.revisado.checked, formato: sourceStyle });
    sample.reset();
    $("#review").hidden = true;
    paragraphs = [];
    $("#parrafos").replaceChildren();
    $("#saved").textContent = ++state.revisados + " ejemplos revisados incorporados por el usuario";
    notice("Ejemplo guardado en " + ({ train: "entrenamiento", val: "validación", test: "prueba" })[result.division] + ".");
  } catch (err) {
    notice(err.message);
  } finally {
    e.submitter.disabled = false;
  }
};

init().catch(e => notice(e.message));

async function trainingStatus(start = false) {
  const button = $("#train"), label = $("#training");
  button.disabled = true;
  try {
    let result = await api("entrenar", start ? {} : undefined);
    while (result.estado === "entrenando") {
      label.textContent = "Entrenando modelos en este equipo…";
      await new Promise(done => setTimeout(done, 1500));
      result = await api("entrenar");
    }
    label.textContent = result.estado === "completado" ? "Modelos actualizados." : result.estado === "error" ? "Error durante el entrenamiento." : "";
    if (result.estado === "completado") await init();
  } catch (err) {
    notice(err.message);
  } finally {
    button.disabled = false;
  }
}
$("#train").onclick = () => trainingStatus(true);
trainingStatus();

function drawCurve() {
  const history = state.resultados.modelos[$("#curvaMotor").value].perdidas, svg = $("#curva");
  svg.replaceChildren();
  function element(tag, attrs, text) {
    const node = document.createElementNS("http://www.w3.org/2000/svg", tag);
    for (const [key, value] of Object.entries(attrs)) node.setAttribute(key, value);
    if (text) node.textContent = text;
    svg.append(node);
  }
  const max = Math.max(1, Math.ceil(Math.max(...history.flat())));
  for (const value of [0, max / 2, max]) {
    const y = 155 - (135 * value) / max;
    element("line", { x1: 38, x2: 596, y1: y, y2: y, stroke: "#dae1dc" });
    element("text", { x: 6, y: y + 5 }, String(value));
  }
  for (const [i, color] of ["#164d44", "#96501d"].entries()) {
    const points = history
      .map((row, n) => [38 + (n * 558) / Math.max(1, history.length - 1), 155 - (row[i] * 135) / max].join(","))
      .join(" ");
    element("polyline", { points, stroke: color, fill: "none", "stroke-width": 2.5 });
  }
  element("text", { x: 38, y: 185 }, "Época 1");
  element("text", { x: 596, y: 185, "text-anchor": "end" }, "Época " + history.length);
}
$("#curvaMotor").onchange = drawCurve;

/* ====== LOTE EXCEL / CSV ====== */
let loteDocs = [], editingLoteIdx = null;
const loteFileInput = $("#loteFile");
const dropzone = $("#dropzone");

function updateSelectedFileLabel() {
  const f = loteFileInput.files[0];
  $("#loteFileName").textContent = f ? `Archivo listo: ${f.name} (${Math.max(1, Math.round(f.size / 1024))} KB)` : "Ningún archivo seleccionado todavía.";
}
loteFileInput.onchange = updateSelectedFileLabel;

dropzone.addEventListener("dragover", e => { e.preventDefault(); dropzone.classList.add("dragover"); });
dropzone.addEventListener("dragleave", () => dropzone.classList.remove("dragover"));
dropzone.addEventListener("drop", e => {
  e.preventDefault();
  dropzone.classList.remove("dragover");
  if (e.dataTransfer.files.length) {
    loteFileInput.files = e.dataTransfer.files;
    updateSelectedFileLabel();
  }
});

async function downloadSingleLoteDoc(idx) {
  const item = loteDocs[idx];
  if (!item || item.estado !== "ok") return;
  try {
    const blob = await api("word", { texto: item.texto, formato: item.formato }, true);
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = item.archivo || "Documento.docx";
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 2000);
  } catch (err) { notice(err.message); }
}

function openLoteEditor(idx) {
  const item = loteDocs[idx];
  if (!item || item.estado !== "ok") return;
  editingLoteIdx = idx;
  $("#loteEditorTitle").textContent = `Fila ${item.fila} · ${item.tipo_titulo} — ${item.nombre}`;
  $("#loteEditorText").value = item.texto;
  $("#loteEditorBox").hidden = false;
  $("#loteEditorBox").scrollIntoView({ behavior: "smooth", block: "nearest" });
}

function renderLoteTable() {
  const tbody = $("#loteTable");
  tbody.replaceChildren();
  const okDocs = loteDocs.filter(d => d.estado === "ok");
  $("#loteExportZip").disabled = okDocs.length === 0;

  loteDocs.forEach((item, idx) => {
    const tr = tbody.insertRow();
    tr.insertCell().textContent = "#" + item.fila;

    const cClient = tr.insertCell();
    const bName = document.createElement("b");
    bName.textContent = item.nombre || "(Sin nombre)";
    const smallDni = document.createElement("div");
    smallDni.style.fontSize = "0.82rem";
    smallDni.style.color = "#5a6c64";
    smallDni.textContent = "DNI: " + (item.dni || "—");
    cClient.append(bName, smallDni);

    const cType = tr.insertCell();
    cType.textContent = item.tipo_titulo;
    if (item.tipo_detectado_ia) {
      const ia = document.createElement("span");
      ia.className = "badge badge-ia";
      ia.textContent = `IA ${item.confianza_ia ?? ""}%`;
      cType.append(ia);
    }

    tr.insertCell().textContent = item.sede || "—";

    const cStatus = tr.insertCell();
    if (item.estado === "ok") {
      const okBadge = document.createElement("span");
      okBadge.className = "badge badge-ok";
      okBadge.textContent = "Generado";
      cStatus.append(okBadge);
      if (item.advertencia) {
        const w = document.createElement("div");
        w.style.marginTop = "4px";
        const wb = document.createElement("span");
        wb.className = "badge badge-warn";
        wb.textContent = "Revisar coherencia";
        wb.title = item.advertencia;
        w.append(wb);
        cStatus.append(w);
      }
    } else {
      const errBadge = document.createElement("span");
      errBadge.className = "badge badge-err";
      errBadge.textContent = "Error";
      const errMsg = document.createElement("div");
      errMsg.style.fontSize = "0.8rem";
      errMsg.style.color = "#9c1f1f";
      errMsg.style.marginTop = "4px";
      errMsg.textContent = item.error;
      cStatus.append(errBadge, errMsg);
    }

    const cAct = tr.insertCell();
    if (item.estado === "ok") {
      const wrap = document.createElement("div");
      wrap.className = "row-actions";
      const btnEdit = document.createElement("button");
      btnEdit.type = "button";
      btnEdit.className = "secondary small-btn";
      btnEdit.textContent = "Ver / Editar";
      btnEdit.onclick = () => openLoteEditor(idx);

      const btnDl = document.createElement("button");
      btnDl.type = "button";
      btnDl.className = "primary small-btn";
      btnDl.textContent = ".docx";
      btnDl.onclick = () => downloadSingleLoteDoc(idx);

      wrap.append(btnEdit, btnDl);
      cAct.append(wrap);
    } else {
      cAct.textContent = "—";
    }
  });
}

$("#loteForm").onsubmit = async e => {
  e.preventDefault();
  const f = loteFileInput.files[0];
  if (!f) { notice("Selecciona un archivo Excel (.xlsx) o CSV (.csv)."); return; }
  const btn = $("#loteRun"), statusEl = $("#loteStatus");
  btn.disabled = true;
  statusEl.textContent = "Procesando filas con la red neuronal…";
  $("#loteEditorBox").hidden = true;
  editingLoteIdx = null;
  try {
    const qs = new URLSearchParams({
      archivo: f.name,
      motor: $("#loteMotor").value,
      sede: $("#loteSede").value,
    });
    const d = await api("lote/importar?" + qs.toString(), f);
    loteDocs = d.documentos || [];
    $("#loteSummary").textContent =
      `${d.total} filas procesadas · ${d.ok} documentos generados · ${d.errores} con error · ${d.alertas} alertas de coherencia`;
    renderLoteTable();
    $("#loteResultsCard").hidden = false;
    $("#loteResultsCard").scrollIntoView({ behavior: "smooth", block: "nearest" });
    statusEl.textContent = `Listo: ${d.ok} de ${d.total} documentos generados.`;
    notice(`Lote procesado: ${d.ok} documentos listos para exportar.`);
  } catch (err) {
    statusEl.textContent = "";
    notice(err.message);
  } finally {
    btn.disabled = false;
  }
};

$("#loteSaveEdit").onclick = () => {
  if (editingLoteIdx === null) return;
  const txt = $("#loteEditorText").value.trim();
  if (!txt) { notice("El documento no puede quedar vacío."); return; }
  loteDocs[editingLoteIdx].texto = txt;
  notice("Cambios guardados en el lote. Se incluirán al exportar el ZIP o el .docx.");
};

$("#loteDownloadSingle").onclick = () => {
  if (editingLoteIdx === null) return;
  loteDocs[editingLoteIdx].texto = $("#loteEditorText").value.trim() || loteDocs[editingLoteIdx].texto;
  downloadSingleLoteDoc(editingLoteIdx);
};

$("#loteCloseEdit").onclick = () => {
  $("#loteEditorBox").hidden = true;
  editingLoteIdx = null;
};

$("#loteExportZip").onclick = async () => {
  const valid = loteDocs.filter(d => d.estado === "ok");
  if (!valid.length) return;
  const btn = $("#loteExportZip");
  btn.disabled = true;
  try {
    const blob = await api("lote/exportar", { documentos: valid }, true);
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = "Folio_Documentos_Lote.zip";
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 2000);
    notice(`Paquete ZIP descargado con ${valid.length} documentos Word y el resumen Excel.`);
  } catch (err) {
    notice(err.message);
  } finally {
    btn.disabled = false;
  }
};
