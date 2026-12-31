const VAR_REGEX = /%([A-Z0-9_]+)%/g;

export function findVariablesInText(text = "") {
  const found = new Set();
  if (typeof text !== "string") return [];
  let match;
  while ((match = VAR_REGEX.exec(text)) !== null) {
    found.add(match[1]);
  }
  return Array.from(found);
}

/**
 * Sustituye %VARIABLE% usando el mapa de valores.
 * Nunca elimina variables desconocidas: las reporta en `unknownVariables`.
 */
export function replaceVariables(templateText, valuesMap, declaredNamesSet) {
  const unknownVariables = new Set();
  const missingVariables = new Set();

  if (typeof templateText !== "string") {
    return { result: "", unknownVariables: [], missingVariables: [] };
  }

  const result = templateText.replace(VAR_REGEX, (fullMatch, varName) => {
    if (declaredNamesSet && !declaredNamesSet.has(varName)) {
      unknownVariables.add(varName);
      return fullMatch; // Conservar visible como error
    }
    const val = valuesMap[varName];
    if (val === undefined || val === null || val === "") {
      missingVariables.add(varName);
      return fullMatch;
    }
    return String(val);
  });

  return {
    result,
    unknownVariables: Array.from(unknownVariables),
    missingVariables: Array.from(missingVariables)
  };
}

/**
 * Detecta variables desconocidas en toda la plantilla (asunto, cuerpo, destinatarios y patrones).
 */
export function detectUnknownTemplateVariables(template) {
  const declared = new Set((template.variables || []).map((v) => v.name.toUpperCase()));
  const textsToCheck = [
    template.subject || "",
    template.bodyHtml || "",
    ...(template.recipients?.to || []),
    ...(template.recipients?.cc || []),
    ...(template.recipients?.bcc || []),
    ...(template.attachmentRules || []).map((r) => r.pattern || "")
  ];

  const unknown = new Set();
  for (const txt of textsToCheck) {
    for (const name of findVariablesInText(txt)) {
      if (!declared.has(name)) {
        unknown.add(name);
      }
    }
  }
  return Array.from(unknown);
}

/**
 * Permite extraer una variable desde el nombre de un archivo adjunto usando una regex opcional.
 */
export function extractVariableFromFilename(filename, regexPattern) {
  if (!filename || !regexPattern) return "";
  try {
    const re = new RegExp(regexPattern, "i");
    const match = filename.match(re);
    return match ? (match[1] ?? match[0] ?? "") : "";
  } catch {
    return "";
  }
}
