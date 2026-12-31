/**
 * Proveedor de archivos local con tres niveles:
 * A. File System Access API (showDirectoryPicker) cuando el navegador lo soporta.
 * B. Selector <input type="file" multiple> como alternativa universal.
 * C. Stub preparado para futura integración con Microsoft Graph (OneDrive/SharePoint).
 */

export class AttachmentManager {
  constructor() {
    this.files = []; // Lista de objetos File disponibles en sesión
    this.sourceLabel = "Ninguna carpeta seleccionada";
  }

  supportsDirectoryPicker() {
    return typeof window.showDirectoryPicker === "function";
  }

  async selectDirectory() {
    if (!this.supportsDirectoryPicker()) {
      throw new Error(
        "Este navegador/panel de Outlook no permite seleccionar carpetas directamente. Usa el botón 'Elegir archivos'."
      );
    }
    const dirHandle = await window.showDirectoryPicker({ mode: "read" });
    const collected = [];
    for await (const entry of dirHandle.values()) {
      if (entry.kind === "file") {
        collected.push(await entry.getFile());
      }
    }
    this.files = collected;
    this.sourceLabel = `Carpeta: ${dirHandle.name} (${collected.length} archivos)`;
    return this.files;
  }

  addFilesFromInput(fileList) {
    const incoming = Array.from(fileList || []);
    const existingKeys = new Set(this.files.map((f) => `${f.name}_${f.size}`));
    for (const file of incoming) {
      const key = `${file.name}_${file.size}`;
      if (!existingKeys.has(key)) {
        this.files.push(file);
        existingKeys.add(key);
      }
    }
    this.sourceLabel = `Archivos seleccionados manualmente (${this.files.length} total)`;
    return this.files;
  }

  /**
   * Busca coincidencias para una regla de plantilla usando identificadores (ej: NUMERONC).
   */
  searchByRule(rule, valuesMap) {
    const extension = (rule.extension || "").toLowerCase();
    const searchKeys = rule.searchBy || [];
    const tokens = searchKeys
      .map((k) => String(valuesMap[k] || "").trim().toLowerCase())
      .filter(Boolean);

    if (tokens.length === 0) {
      return { matches: [], duplicates: false, missingToken: true };
    }

    const matches = this.files.filter((file) => {
      const nameLower = file.name.toLowerCase();
      if (extension && !nameLower.endsWith(extension)) return false;
      return tokens.every((tok) => nameLower.includes(tok));
    });

    return {
      matches,
      duplicates: matches.length > 1,
      missingToken: false
    };
  }

  /**
   * Convierte un archivo local a Base64 (sin prefijo data:...) para Office.js.
   */
  fileToBase64(file) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => {
        const result = String(reader.result || "");
        const base64 = result.includes(",") ? result.split(",")[1] : result;
        resolve(base64);
      };
      reader.onerror = () => reject(new Error(`No se pudo leer el archivo ${file.name}`));
      reader.readAsDataURL(file);
    });
  }

  // Espacio reservado para futura integración con OneDrive/SharePoint (Microsoft Graph).
  async searchOneDriveStub() {
    throw new Error("Integración con OneDrive/SharePoint pendiente de configuración por TI.");
  }
}
