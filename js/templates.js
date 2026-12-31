import { isFavorite } from "./storage.js";

export async function loadTemplatesConfig(url = "config/templates.json") {
  const response = await fetch(url, { cache: "no-store" });
  if (!response.ok) {
    throw new Error(`No se pudo cargar ${url} (HTTP ${response.status}).`);
  }
  const data = await response.json();
  if (!Array.isArray(data.templates)) {
    throw new Error("El archivo templates.json no contiene un arreglo 'templates' válido.");
  }
  return data.templates;
}

export function getCategories(templates) {
  const set = new Set();
  for (const t of templates) {
    if (t.category) set.add(t.category);
  }
  return Array.from(set).sort((a, b) => a.localeCompare(b, "es"));
}

export function filterTemplates(templates, { query = "", category = "ALL", onlyFavorites = false }) {
  const q = query.trim().toLowerCase();
  return templates.filter((t) => {
    if (onlyFavorites && !isFavorite(t.id)) return false;
    if (category !== "ALL" && t.category !== category) return false;
    if (!q) return true;
    return (
      (t.name || "").toLowerCase().includes(q) ||
      (t.description || "").toLowerCase().includes(q) ||
      (t.id || "").toLowerCase().includes(q)
    );
  });
}
