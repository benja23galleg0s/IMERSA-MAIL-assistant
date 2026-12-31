# IMERSA Mail Assistant

Complemento personalizado para el **Nuevo Outlook (Microsoft 365)** alojado en **GitHub Pages**, construido con HTML5, CSS3, JavaScript ES Modules y Office.js (sin Node.js en producción, sin backend ni claves API).

## Características principales
- Abre un modal sobre mensajes en modo redacción (correos nuevos, respuestas y reenvíos) sin borrar firma ni historial (`prependAsync`).
- Nunca envía correos automáticamente; deja el borrador listo para revisión y envío manual.
- Motor de plantillas configurable en `config/templates.json` con soporte para variables `%VAR%`, validaciones y detección de variables desconocidas.
- Búsqueda local de adjuntos (por ejemplo, patrones con `NUMERONC`) mediante File System Access API o selector de archivos del navegador, sin subir documentos a GitHub Pages.
- Persistencia local únicamente de preferencias no sensibles (favoritos en `localStorage`).

## Publicación en GitHub Pages
1. Sube todos los archivos a la rama `main` del repositorio.
2. Activa **Settings → Pages** desde `main` / `/ (root)`.
3. Reemplaza `TU-USUARIO` en `manifest.xml` por tu URL HTTPS de GitHub Pages.
4. Instala `manifest.xml` como complemento personalizado en el Nuevo Outlook.

## Seguridad y privacidad
- No almacena contraseñas ni tokens.
- No envía información de correos a servicios externos.
- No incluyas datos de clientes ni plantillas confidenciales en un repositorio público.
