// Solo guarda preferencias de interfaz no sensibles (IDs de plantillas favoritas).
const FAVORITES_KEY = "imersa_mail_favorites_v1";

export function getFavorites() {
  try {
    const raw = localStorage.getItem(FAVORITES_KEY);
    const parsed = raw ? JSON.parse(raw) : [];
    return Array.isArray(parsed) ? parsed : [];
  } catch {
    return [];
  }
}

export function toggleFavorite(templateId) {
  const favorites = getFavorites();
  const idx = favorites.indexOf(templateId);
  if (idx >= 0) {
    favorites.splice(idx, 1);
  } else {
    favorites.push(templateId);
  }
  try {
    localStorage.setItem(FAVORITES_KEY, JSON.stringify(favorites));
  } catch {
    // Si localStorage está bloqueado por política corporativa, continuar sin error.
  }
  return favorites;
}

export function isFavorite(templateId) {
  return getFavorites().includes(templateId);
}
