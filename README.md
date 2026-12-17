# Taller Principal de Renovación MTM · Empresas Polar (Vercel + Supabase)

Panel técnico operativo de **Planta Turmero - Remavenca** alojado en **Vercel**, conectado en tiempo real a **Supabase** (`Planta Turmero` · PostgreSQL + Storage `certificaciones-excel`) y con despacho de alertas automáticas por correo electrónico.

## Módulos incluidos
1. **Taller Principal de Renovación MTM (Resumen general):** Diseño estructurado en 2 filas: en la primera fila a ancho completo el resumen de **Gestión Renovación MEP** con indicadores por periodo y cumplimiento de meta (`< 393`), y en la segunda fila las tarjetas compactas de **Renovación de Certificaciones** e **Inspección de Seguridad Taller Principal**.
2. **Calendario de Certificaciones:** Control mensual, anual e inventario de Polipastos y Sillas Eleva Hombre, carga/descarga de `.xlsx` en Supabase y resumen automático diario por correo (8:00 a. m.).
3. **Inspección de Seguridad Taller Principal:** Control mensual de **Camillas, Extintores y MSDS** (ejecutado el último viernes de cada mes), autollenado y descarga inmediata de la planilla Excel oficial con formato y logo preservados, botón de reinicio y alertas por correo enviadas **únicamente el día de la inspección**.
4. **Gestión Renovación MEP (Periodos MEP 25-26 y MEP 26-27):** Vista **Resumen** a pantalla completa con indicadores por gestión, total e indicador `%` de cumplimiento respecto a la meta `< 393` renovaciones, y sub-pestaña unificada **Renovaciones por Motor** con búsqueda dedicada por **Número de Material** y **Número de Serie**, **Gráfica Cantidad de Renovaciones** (con pantalla completa sólo de la gráfica, eje Y fijo y zoom), **Historial Renovaciones**, **Evolución Mensual del Motor** y **Gráfica por Renovación**.
5. **Recordatorios Actividades Diarias:** Tarjetas recordatorias diferenciadas por color para actividades diarias clave (revisión de Avisos ZR para Orden PM04, liquidación de Órdenes PM04 cargadas/liberadas/con entrada y revisión diaria del correo corporativo Empresas Polar).

## Estructura de archivos para subir a GitHub / Vercel
- `index.html`: Interfaz principal con barra lateral colapsable y las 5 pestañas del sistema.
- `styles.css`: Sistema de diseño claro corporativo Empresas Polar.
- `inspeccion-template.js`: Plantilla oficial `.xlsx` embebida para autollenado en navegador (hojas `SUPERFICIES` y `MAQUINAS`).
- `mep-data.js`: Historial estructurado de motores y órdenes extraído exclusivamente de los periodos `GESTION RENOVACION MEP 25-26` y `GESTION RENOVACION MEP 26-27`.
- `app.js`: Lógica cliente, caché local instantánea, lector/generador `.xlsx` y sincronización con `/api/sync`.
- `api/sync.js`: Función serverless de Vercel conectada a Supabase REST + Storage, Cron diario (8:00 a. m. Venezuela) para Certificaciones y recordatorio exclusivo del último viernes para Inspección.
- `favicon.png`: Icono corporativo de pestaña.
- `plantilla_inspeccion.xlsx`: Respaldo binario de la plantilla base de inspección.
- `vercel.json`: Configuración de Cron (`0 12 * * *` UTC = 8:00 a. m. VET) y cabeceras de caché.

## Variables de entorno en Vercel
Configuradas en **Settings → Environment Variables**:
- `SUPABASE_URL`
- `SUPABASE_SECRET_KEY`
