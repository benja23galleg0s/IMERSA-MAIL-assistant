import { replaceVariables } from "./variables.js";

function escapeHtml(str) {
  return String(str)
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;");
}

function highlightPlaceholders(htmlText) {
  return htmlText.replace(/%([A-Z0-9_]+)%/g, (m) => `<span class="var-missing">${m}</span>`);
}

export function renderPreview(container, { to, cc, bcc, subject, bodyHtml, attachments, declaredSet, valuesMap }) {
  const subj = replaceVariables(subject, valuesMap, declaredSet);
  const body = replaceVariables(bodyHtml, valuesMap, declaredSet);

  const attNames = attachments.length
    ? attachments.map((f) => escapeHtml(f.name)).join(", ")
    : "Sin archivos adjuntos seleccionados";

  container.innerHTML = `
    <div class="preview-row"><strong>Para:</strong> ${escapeHtml(to.join("; ")) || "<em>(vacío)</em>"}</div>
    <div class="preview-row"><strong>CC:</strong> ${escapeHtml(cc.join("; ")) || "<em>(vacío)</em>"}</div>
    ${bcc.length ? `<div class="preview-row"><strong>CCO:</strong> ${escapeHtml(bcc.join("; "))}</div>` : ""}
    <div class="preview-row"><strong>Asunto:</strong> ${highlightPlaceholders(escapeHtml(subj.result))}</div>
    <div class="preview-row"><strong>Adjuntos:</strong> ${attNames}</div>
    <div class="preview-body">${highlightPlaceholders(body.result)}</div>
  `;

  return {
    resolvedSubject: subj.result,
    resolvedBodyHtml: body.result,
    unknownVariables: Array.from(new Set([...subj.unknownVariables, ...body.unknownVariables])),
    missingVariables: Array.from(new Set([...subj.missingVariables, ...body.missingVariables]))
  };
}
