export function validateVariables(template, valuesMap) {
  const fieldErrors = {};
  const emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

  for (const variable of template.variables || []) {
    const rawValue = valuesMap[variable.name];
    const strValue = rawValue === undefined || rawValue === null ? "" : String(rawValue).trim();

    if (variable.required) {
      if (variable.type === "checkbox") {
        if (!rawValue) {
          fieldErrors[variable.name] = "Esta casilla es obligatoria.";
          continue;
        }
      } else if (!strValue) {
        fieldErrors[variable.name] = "Campo obligatorio.";
        continue;
      }
    }

    if (!strValue) continue;

    if (variable.type === "number" && Number.isNaN(Number(strValue))) {
      fieldErrors[variable.name] = "Debe ser un valor numérico.";
    } else if (variable.type === "email" && !emailRegex.test(strValue)) {
      fieldErrors[variable.name] = "Formato de correo inválido.";
    }

    if (variable.validation?.pattern) {
      try {
        const re = new RegExp(variable.validation.pattern);
        if (!re.test(strValue)) {
          fieldErrors[variable.name] = variable.validation.message || "Formato inválido.";
        }
      } catch {
        // Ignorar regex mal formada en config
      }
    }
  }

  return {
    isValid: Object.keys(fieldErrors).length === 0,
    fieldErrors
  };
}
