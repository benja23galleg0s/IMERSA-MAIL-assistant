import { loadTemplatesConfig, getCategories, filterTemplates } from "./templates.js";
import { getFavorites, isFavorite, toggleFavorite } from "./storage.js";
import { detectUnknownTemplateVariables, replaceVariables, extractVariableFromFilename } from "./variables.js";
import { validateVariables } from "./validation.js";
import { AttachmentManager } from "./attachments.js";
import { initOffice, checkComposeMode, getAutoVariables, insertDraftIntoOutlook } from "./outlook.js";
import { renderPreview } from "./preview.js";

const state = {
  officeReady: false,
  inOutlook: false,
  isCompose: false,
  autoVars: {},
  templates: [],
  selectedTemplate: null,
  values: {},
  selectedAttachments: [],
  enabledRules: {},
  onlyFavorites: false,
  attachmentManager: new AttachmentManager()
};

const els = {
  composeBadge: document.getElementById("compose-badge"),
  statusTitle: document.getElementById("status-title"),
  statusMessage: document.getElementById("status-message"),
  btnOpenModal: document.getElementById("btn-open-modal"),
  btnRetryContext: document.getElementById("btn-retry-context"),
  modal: document.getElementById("assistant-modal"),
  btnCloseModal: document.getElementById("btn-close-modal"),
  btnCancelModal: document.getElementById("btn-cancel-modal"),
  btnInsertDraft: document.getElementById("btn-insert-draft"),
  searchInput: document.getElementById("template-search"),
  categorySelect: document.getElementById("template-category"),
  btnToggleFav: document.getElementById("btn-toggle-favorites"),
  templateList: document.getElementById("template-list"),
  workspaceEmpty: document.getElementById("workspace-empty"),
  workspaceContent: document.getElementById("workspace-content"),
  tplName: document.getElementById("selected-template-name"),
  tplDesc: document.getElementById("selected-template-desc"),
  btnStar: document.getElementById("btn-star-template"),
  globalErrors: document.getElementById("global-errors"),
  globalWarnings: document.getElementById("global-warnings"),
  chkMerge: document.getElementById("chk-merge-recipients"),
  fieldTo: document.getElementById("field-to"),
  fieldCc: document.getElementById("field-cc"),
  fieldBcc: document.getElementById("field-bcc"),
  dynamicForm: document.getElementById("dynamic-form"),
  btnSelectFolder: document.getElementById("btn-select-folder"),
  fileInput: document.getElementById("file-input-fallback"),
  folderStatus: document.getElementById("folder-status"),
  attachmentRules: document.getElementById("attachment-rules-container"),
  attachmentResults: document.getElementById("attachment-results"),
  previewContainer: document.getElementById("preview-container"),
  footerFeedback: document.getElementById("footer-feedback")
};

function parseEmails(raw) {
  return raw
    .split(/[;,]/)
    .map((s) => s.trim())
    .filter(Boolean);
}

function updateContextUI(ctx) {
  state.inOutlook = ctx.inOutlook;
  state.isCompose = ctx.isCompose;

  if (ctx.isCompose) {
    els.composeBadge.textContent = "Modo redacción";
    els.composeBadge.className = "badge badge-ok";
    els.statusTitle.textContent = "Mensaje listo";
    els.statusMessage.textContent = "Se detectó un correo abierto en modo redacción. Puedes abrir IMERSA Mail Assistant.";
    els.btnOpenModal.disabled = false;
    els.btnRetryContext.classList.add("hidden");
  } else {
    els.composeBadge.textContent = ctx.inOutlook ? "Solo lectura" : "Fuera de Outlook";
    els.composeBadge.className = "badge badge-error";
    els.statusTitle.textContent = "Abre un correo en modo redacción";
    els.statusMessage.textContent =
      ctx.reason ||
      "Primero abre un correo nuevo, una respuesta o un reenvío. El complemento no modifica mensajes en lectura.";
    els.btnOpenModal.disabled = true;
    els.btnRetryContext.classList.remove("hidden");
  }
}

function renderCategories() {
  const categories = getCategories(state.templates);
  els.categorySelect.innerHTML = `<option value="ALL">Todas las categorías</option>`;
  for (const cat of categories) {
    const opt = document.createElement("option");
    opt.value = cat;
    opt.textContent = cat;
    els.categorySelect.appendChild(opt);
  }
}

function renderTemplateList() {
  const filtered = filterTemplates(state.templates, {
    query: els.searchInput.value,
    category: els.categorySelect.value,
    onlyFavorites: state.onlyFavorites
  });

  if (filtered.length === 0) {
    els.templateList.innerHTML = `<p class="help-text">No hay plantillas que coincidan con el filtro.</p>`;
    return;
  }

  els.templateList.innerHTML = "";
  for (const tpl of filtered) {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = `template-item ${state.selectedTemplate?.id === tpl.id ? "active" : ""}`;
    btn.innerHTML = `
      <div class="template-item-title">
        <span>${tpl.name}</span>
        <span>${isFavorite(tpl.id) ? "★" : ""}</span>
      </div>
      <div class="template-item-meta">${tpl.category || "General"} · ${tpl.id}</div>
    `;
    btn.addEventListener("click", () => selectTemplate(tpl));
    els.templateList.appendChild(btn);
  }
}

function selectTemplate(tpl) {
  state.selectedTemplate = tpl;
  state.values = {};
  state.selectedAttachments = [];
  state.enabledRules = {};

  for (const v of tpl.variables || []) {
    if (v.source === "outlook_auto" && state.autoVars[v.name]) {
      state.values[v.name] = state.autoVars[v.name];
    } else if (v.defaultValue !== undefined) {
      state.values[v.name] = v.defaultValue;
    } else {
      state.values[v.name] = v.type === "checkbox" ? false : "";
    }
  }

  for (const rule of tpl.attachmentRules || []) {
    state.enabledRules[rule.id] = rule.enabledByDefault !== false;
  }

  els.tplName.textContent = tpl.name;
  els.tplDesc.textContent = tpl.description || "";
  els.btnStar.textContent = isFavorite(tpl.id) ? "★" : "☆";
  els.fieldTo.value = (tpl.recipients?.to || []).join("; ");
  els.fieldCc.value = (tpl.recipients?.cc || []).join("; ");
  els.fieldBcc.value = (tpl.recipients?.bcc || []).join("; ");

  els.workspaceEmpty.classList.add("hidden");
  els.workspaceContent.classList.remove("hidden");

  renderTemplateList();
  renderDynamicForm();
  renderAttachmentRules();
  refreshValidationAndPreview();
}

function renderDynamicForm() {
  const tpl = state.selectedTemplate;
  els.dynamicForm.innerHTML = "";

  for (const v of tpl.variables || []) {
    const group = document.createElement("div");
    group.className = "form-group";

    const label = document.createElement("label");
    label.setAttribute("for", `var-${v.name}`);
    label.textContent = `${v.label || v.name}${v.required ? " *" : ""}`;
    group.appendChild(label);

    let input;
    if (v.type === "select") {
      input = document.createElement("select");
      input.className = "select";
      for (const optVal of v.options || []) {
        const opt = document.createElement("option");
        opt.value = optVal;
        opt.textContent = optVal;
        input.appendChild(opt);
      }
      input.value = state.values[v.name] || "";
    } else if (v.type === "textarea") {
      input = document.createElement("textarea");
      input.className = "textarea";
      input.rows = 2;
      input.value = state.values[v.name] || "";
    } else if (v.type === "checkbox") {
      input = document.createElement("input");
      input.type = "checkbox";
      input.checked = Boolean(state.values[v.name]);
    } else if (v.type === "file") {
      input = document.createElement("input");
      input.type = "file";
      input.className = "input";
      input.addEventListener("change", () => {
        const file = input.files?.[0];
        if (file) {
          state.attachmentManager.addFilesFromInput([file]);
          state.values[v.name] = v.extractRegex
            ? extractVariableFromFilename(file.name, v.extractRegex)
            : file.name;
          if (!state.selectedAttachments.includes(file)) {
            state.selectedAttachments.push(file);
          }
          refreshValidationAndPreview();
        }
      });
    } else {
      input = document.createElement("input");
      input.type = v.type === "number" ? "number" : v.type === "date" ? "date" : v.type === "email" ? "email" : "text";
      input.className = "input";
      input.value = state.values[v.name] || "";
    }

    input.id = `var-${v.name}`;
    input.disabled = v.editable === false;

    if (v.type !== "file") {
      input.addEventListener(v.type === "checkbox" ? "change" : "input", () => {
        state.values[v.name] = v.type === "checkbox" ? input.checked : input.value;
        renderAttachmentResults();
        refreshValidationAndPreview();
      });
    }

    group.appendChild(input);

    if (v.helpText) {
      const help = document.createElement("span");
      help.className = "help-text";
      help.textContent = v.helpText;
      group.appendChild(help);
    }

    const errSpan = document.createElement("span");
    errSpan.className = "field-error";
    errSpan.id = `err-${v.name}`;
    group.appendChild(errSpan);

    els.dynamicForm.appendChild(group);
  }
}

function renderAttachmentRules() {
  const rules = state.selectedTemplate?.attachmentRules || [];
  els.attachmentRules.innerHTML = "";

  for (const rule of rules) {
    const label = document.createElement("label");
    label.className = "checkbox-label";
    const chk = document.createElement("input");
    chk.type = "checkbox";
    chk.checked = Boolean(state.enabledRules[rule.id]);
    chk.addEventListener("change", () => {
      state.enabledRules[rule.id] = chk.checked;
      renderAttachmentResults();
      refreshValidationAndPreview();
    });
    label.appendChild(chk);
    label.appendChild(document.createTextNode(`${rule.label} (Patrón: ${rule.pattern})`));
    els.attachmentRules.appendChild(label);
  }

  renderAttachmentResults();
}

function renderAttachmentResults() {
  const rules = state.selectedTemplate?.attachmentRules || [];
  els.attachmentResults.innerHTML = "";

  if (state.attachmentManager.files.length === 0) {
    els.attachmentResults.innerHTML = `<span class="help-text">Aún no se han cargado archivos locales para buscar coincidencias.</span>`;
    return;
  }

  for (const rule of rules) {
    if (!state.enabledRules[rule.id]) continue;
    const { matches, duplicates, missingToken } = state.attachmentManager.searchByRule(rule, state.values);

    if (missingToken) {
      els.attachmentResults.innerHTML += `<div class="help-text">Completa el identificador (${(rule.searchBy || []).join(", ")}) para buscar "${rule.label}".</div>`;
      continue;
    }

    if (matches.length === 0) {
      els.attachmentResults.innerHTML += `<div class="alert alert-warning">Sin resultados para "${rule.label}".</div>`;
      continue;
    }

    if (duplicates) {
      els.attachmentResults.innerHTML += `<div class="alert alert-warning">Se encontraron ${matches.length} archivos coincidentes para "${rule.label}". Selecciona el correcto:</div>`;
    }

    for (const file of matches) {
      const row = document.createElement("div");
      row.className = `attachment-item ${duplicates ? "duplicate" : ""}`;
      const isSelected = state.selectedAttachments.some((f) => f.name === file.name && f.size === file.size);

      const chkLabel = document.createElement("label");
      chkLabel.className = "checkbox-label";
      chkLabel.style.margin = "0";
      const chk = document.createElement("input");
      chk.type = "checkbox";
      chk.checked = isSelected;
      chk.addEventListener("change", () => {
        if (chk.checked) {
          state.selectedAttachments.push(file);
        } else {
          state.selectedAttachments = state.selectedAttachments.filter(
            (f) => !(f.name === file.name && f.size === file.size)
          );
        }
        refreshValidationAndPreview();
      });
      chkLabel.appendChild(chk);
      chkLabel.appendChild(document.createTextNode(file.name));

      const sizeSpan = document.createElement("span");
      sizeSpan.className = "help-text";
      sizeSpan.textContent = `${Math.round(file.size / 1024)} KB`;

      row.appendChild(chkLabel);
      row.appendChild(sizeSpan);
      els.attachmentResults.appendChild(row);
    }
  }
}

function refreshValidationAndPreview() {
  const tpl = state.selectedTemplate;
  if (!tpl) return;

  const declaredSet = new Set((tpl.variables || []).map((v) => v.name.toUpperCase()));
  const unknown = detectUnknownTemplateVariables(tpl);
  const { isValid, fieldErrors } = validateVariables(tpl, state.values);

  for (const v of tpl.variables || []) {
    const inputEl = document.getElementById(`var-${v.name}`);
    const errEl = document.getElementById(`err-${v.name}`);
    const msg = fieldErrors[v.name] || "";
    if (errEl) errEl.textContent = msg;
    if (inputEl) inputEl.classList.toggle("invalid", Boolean(msg));
  }

  if (unknown.length > 0) {
    els.globalErrors.textContent = `Variables desconocidas detectadas en la plantilla: ${unknown.join(", ")}. Corrígelas en templates.json.`;
    els.globalErrors.classList.remove("hidden");
  } else {
    els.globalErrors.classList.add("hidden");
  }

  const to = parseEmails(els.fieldTo.value);
  const cc = parseEmails(els.fieldCc.value);
  const bcc = parseEmails(els.fieldBcc.value);

  const previewData = renderPreview(els.previewContainer, {
    to,
    cc,
    bcc,
    subject: tpl.subject || "",
    bodyHtml: tpl.bodyHtml || "",
    attachments: state.selectedAttachments,
    declaredSet,
    valuesMap: state.values
  });

  const canInsert = isValid && unknown.length === 0 && state.isCompose;
  els.btnInsertDraft.disabled = !canInsert;
  els.footerFeedback.textContent = !isValid
    ? "Completa los campos obligatorios marcados en rojo."
    : unknown.length > 0
      ? "Corrige las variables desconocidas antes de insertar."
      : "Listo para insertar en borrador.";

  return previewData;
}

async function handleInsertDraft() {
  const tpl = state.selectedTemplate;
  if (!tpl) return;

  const declaredSet = new Set((tpl.variables || []).map((v) => v.name.toUpperCase()));
  const to = parseEmails(replaceVariables(els.fieldTo.value, state.values, declaredSet).result);
  const cc = parseEmails(replaceVariables(els.fieldCc.value, state.values, declaredSet).result);
  const bcc = parseEmails(replaceVariables(els.fieldBcc.value, state.values, declaredSet).result);
  const preview = refreshValidationAndPreview();

  els.btnInsertDraft.disabled = true;
  els.footerFeedback.textContent = "Insertando en el borrador de Outlook...";

  try {
    const { attachmentErrors } = await insertDraftIntoOutlook({
      to,
      cc,
      bcc,
      subject: preview.resolvedSubject,
      bodyHtml: preview.resolvedBodyHtml,
      attachments: state.selectedAttachments,
      mergeRecipientsFlag: els.chkMerge.checked,
      attachmentManager: state.attachmentManager
    });

    if (attachmentErrors.length > 0) {
      els.globalWarnings.textContent = attachmentErrors.join(" | ");
      els.globalWarnings.classList.remove("hidden");
      els.footerFeedback.textContent = "Texto insertado. Revisa las advertencias de adjuntos.";
      els.btnInsertDraft.disabled = false;
    } else {
      els.footerFeedback.textContent = "Borrador preparado correctamente. Revisa antes de enviar.";
      setTimeout(() => els.modal.classList.add("hidden"), 800);
    }
  } catch (err) {
    els.globalErrors.textContent = `Error al insertar en Outlook: ${err?.message || err}`;
    els.globalErrors.classList.remove("hidden");
    els.footerFeedback.textContent = "No se completó la inserción.";
    els.btnInsertDraft.disabled = false;
  }
}

function bindEvents() {
  els.btnOpenModal.addEventListener("click", () => els.modal.classList.remove("hidden"));
  els.btnCloseModal.addEventListener("click", () => els.modal.classList.add("hidden"));
  els.btnCancelModal.addEventListener("click", () => els.modal.classList.add("hidden"));
  els.btnRetryContext.addEventListener("click", () => updateContextUI({ inOutlook: state.inOutlook, ...checkComposeMode() }));

  els.searchInput.addEventListener("input", renderTemplateList);
  els.categorySelect.addEventListener("change", renderTemplateList);
  els.btnToggleFav.addEventListener("click", () => {
    state.onlyFavorites = !state.onlyFavorites;
    els.btnToggleFav.classList.toggle("active", state.onlyFavorites);
    renderTemplateList();
  });

  els.btnStar.addEventListener("click", () => {
    if (!state.selectedTemplate) return;
    toggleFavorite(state.selectedTemplate.id);
    els.btnStar.textContent = isFavorite(state.selectedTemplate.id) ? "★" : "☆";
    renderTemplateList();
  });

  [els.fieldTo, els.fieldCc, els.fieldBcc].forEach((el) =>
    el.addEventListener("input", refreshValidationAndPreview)
  );

  els.btnSelectFolder.addEventListener("click", async () => {
    try {
      await state.attachmentManager.selectDirectory();
      els.folderStatus.textContent = state.attachmentManager.sourceLabel;
      renderAttachmentResults();
    } catch (err) {
      els.folderStatus.textContent = err.message;
    }
  });

  els.fileInput.addEventListener("change", () => {
    state.attachmentManager.addFilesFromInput(els.fileInput.files);
    els.folderStatus.textContent = state.attachmentManager.sourceLabel;
    renderAttachmentResults();
  });

  els.btnInsertDraft.addEventListener("click", handleInsertDraft);
}

async function bootstrap() {
  bindEvents();
  const officeStatus = await initOffice();
  updateContextUI(officeStatus);

  if (officeStatus.inOutlook) {
    state.autoVars = await getAutoVariables();
  }

  try {
    state.templates = await loadTemplatesConfig();
    renderCategories();
    renderTemplateList();
  } catch (err) {
    els.templateList.innerHTML = `<div class="alert alert-error">${err.message}</div>`;
  }
}

bootstrap();
