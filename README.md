# Calendario de Certificaciones · Empresas Polar (Frontend Vercel)

Frontend estático de carga instantánea alojado en **Vercel**, conectado mediante API JSON (`doGet` / `doPost`) al backend en **Google Apps Script** y a la hoja `CERTIFICACIONES ACTUALIZADAS 2026 .xlsx` en **Google Drive** (`POLAR CALENDARIO`).

## Archivos
- `index.html`: Interfaz principal con carga de fuentes no bloqueante.
- `styles.css`: Sistema de diseño claro en azul Empresas Polar.
- `app.js`: Cliente API con caché instantánea (`localStorage` Stale-While-Revalidate), carga/descarga de `.xlsx` y gestión de alertas automáticas diarias (8:00 a. m.).
- `vercel.json`: Cabeceras de caché en CDN Edge de Vercel.
