# Taller Principal de Renovación MTM · Empresas Polar (Vercel + Supabase)

Panel técnico operativo de **Planta Turmero - Remavenca** alojado en **Vercel**, conectado en tiempo real a **Supabase** (`Planta Turmero` · PostgreSQL + Storage `certificaciones-excel`) y con despacho de alertas automáticas por correo electrónico.

## Módulos incluidos
1. **Taller Principal de Renovación MTM (Resumen general):** Diseño estructurado en 3 niveles: primera fila a ancho completo con el resumen de **Gestión Renovación MEP** (identidad Azul Polar y meta `< 393`), segunda fila a ancho completo con el resumen de **Gestión Renovación MTM** (identidad Violeta Corporativo y meta `< 200`), y tercera fila con las tarjetas compactas de **Renovación de Certificaciones** e **Inspección de Seguridad Taller Principal**.
2. **Gestión Renovación MEP (Periodos MEP 25-26 y MEP 26-27):** Vista **Resumen** a ancho completo con indicadores por gestión, cumplimiento `%` (`< 393`), actualización directa desde archivo Excel `.xlsx` encriptado (contraseña automática `RENOVACION`), y sub-pestaña **Renovaciones por Motor** con buscadores por **N° Material** y **N° Serie**, **Gráfica Cantidad de Renovaciones** (con pantalla completa, eje Y fijo y zoom), **Historial Renovaciones**, **Evolución Mensual del Motor** y **Gráfica por Renovación**.
3. **Gestión Renovación MTM (Periodos MTM 25-26 y MTM 26-27):** Misma arquitectura analítica dedicada a equipos MTM (`GESTION MTM 25-26` y `GESTION MTM 26-27`), con identidad cromática violeta diferenciada, cumplimiento de meta (`< 200`), actualización directa desde archivo Excel `.xlsx` encriptado (`RENOVACION`), buscadores por **N° Material / Equipo** y **N° Serie**, gráficas interactivas e historiales agrupados por periodo.
4. **Calendario de Certificaciones:** Control mensual, anual e inventario de Polipastos y Sillas Eleva Hombre, carga/descarga de `.xlsx` en Supabase y resumen automático diario por correo (8:00 a. m.).
5. **Inspección de Seguridad Taller Principal:** Control mensual de **Camillas, Extintores y MSDS** (ejecutado el último viernes de cada mes), autollenado y descarga inmediata de la planilla Excel oficial con formato y logo preservados, botón de reinicio y alertas por correo enviadas **únicamente el día de la inspección**.
6. **Recordatorios Actividades Diarias:** Tarjetas recordatorias diferenciadas por color para actividades diarias clave (revisión de Avisos ZR para Orden PM04, liquidación de Órdenes PM04 cargadas/liberadas/con entrada y revisión diaria del correo corporativo Empresas Polar).

## Estructura de archivos para subir a GitHub / Vercel
- `index.html`: Interfaz principal con barra lateral colapsable y las 6 pestañas del sistema.
- `styles.css`: Sistema de diseño claro corporativo Empresas Polar con temas diferenciados MEP / MTM.
- `inspeccion-template.js`: Plantilla oficial `.xlsx` embebida para autollenado en navegador (hojas `SUPERFICIES` y `MAQUINAS`).
- `mep-data.js`: Historial estructurado de motores extraído exclusivamente de `GESTION RENOVACION MEP 25-26` y `GESTION RENOVACION MEP 26-27`.
- `mtm-data.js`: Historial estructurado de equipos extraído exclusivamente de `GESTION MTM 25-26` y `GESTION MTM 26-27`.
- `app.js`: Lógica cliente, desencriptador Agile Encryption v4.4 (`RENOVACION`) + lector/generador `.xlsx`, caché local instantánea y sincronización con `/api/sync`.
- `api/sync.js`: Función serverless de Vercel conectada a Supabase REST + Storage, Cron diario (8:00 a. m. Venezuela) para Certificaciones y recordatorio exclusivo del último viernes para Inspección.
- `favicon.png`: Icono corporativo de pestaña.
- `plantilla_inspeccion.xlsx`: Respaldo binario de la plantilla base de inspección.
- `vercel.json`: Configuración de Cron (`0 12 * * *` UTC = 8:00 a. m. VET) y cabeceras de caché.

## Variables de entorno en Vercel
Configuradas en **Settings → Environment Variables**:
- `SUPABASE_URL`
- `SUPABASE_SECRET_KEY`
