# Calendario de Certificaciones · Empresas Polar (Vercel + Supabase)

Frontend y API serverless alojados en **Vercel**, conectados en tiempo real a **Supabase** (`Planta Turmero` · PostgreSQL + Storage `certificaciones-excel`) para lectura instantánea y descarga/subida del archivo Excel `.xlsx`, manteniendo **Google Apps Script** para las alertas automáticas diarias por correo (8:00 a. m.).

## Estructura
- `index.html`: Interfaz principal con carga instantánea y favicon corporativo.
- `styles.css`: Sistema de diseño claro en azul Empresas Polar.
- `app.js`: Cliente web con caché local, procesamiento `.xlsx` en navegador y sincronización con `/api/sync`.
- `api/sync.js`: Función serverless de Vercel conectada a Supabase REST + Storage y puente de alertas hacia Apps Script.
- `vercel.json`: Cabeceras de caché en CDN Edge de Vercel.

## Variables de entorno en Vercel
Configurar en **Settings → Environment Variables**:
- `SUPABASE_URL`
- `SUPABASE_SECRET_KEY`
