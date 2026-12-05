const APPS_SCRIPT_API_URL =
  'https://script.google.com/macros/s/AKfycbzsLLSamgu2Zk2u261z0OkFfYAADaFnUQz6vtfhpmM4vzq3Y-GFj6YMRpPBx-PemvjbrQ/exec';

const SUPABASE_URL = (
  process.env.SUPABASE_URL ||
  process.env.NEXT_PUBLIC_SUPABASE_URL ||
  'https://fviwmdustovkdcmrfnuk.supabase.co'
).replace(/\/+$/, '');
const SUPABASE_SECRET_KEY =
  process.env.SUPABASE_SECRET_KEY ||
  process.env.SUPABASE_SERVICE_ROLE_KEY ||
  '';
const STORAGE_BUCKET = 'certificaciones-excel';
const STORAGE_OBJECT = 'actual.xlsx';

function sbHeaders(extra) {
  if (!SUPABASE_SECRET_KEY) {
    throw new Error('Falta configurar SUPABASE_SECRET_KEY en las variables de entorno de Vercel.');
  }
  return Object.assign(
    {
      apikey: SUPABASE_SECRET_KEY,
      Authorization: 'Bearer ' + SUPABASE_SECRET_KEY,
      'User-Agent': 'PolarCalendario-VercelServer/1.0'
    },
    extra || {}
  );
}

function getCaracasTodayIso() {
  return new Intl.DateTimeFormat('en-CA', {
    timeZone: 'America/Caracas',
    year: 'numeric',
    month: '2-digit',
    day: '2-digit'
  }).format(new Date());
}

function formatCaracasDateTime(isoTs) {
  if (!isoTs) return 'Sincronizado';
  try {
    const d = new Date(isoTs);
    return new Intl.DateTimeFormat('es-VE', {
      timeZone: 'America/Caracas',
      day: '2-digit',
      month: '2-digit',
      year: 'numeric',
      hour: '2-digit',
      minute: '2-digit',
      hour12: false
    }).format(d);
  } catch (e) {
    return 'Sincronizado';
  }
}

function mapDbRowToItem(row) {
  return {
    id: row.id,
    rowNumber: row.row_number,
    equipmentNumber: row.equipment_number || 'S/N',
    name: row.name,
    category: row.category,
    categoryLabel: row.category_label,
    brand: row.brand || '—',
    model: row.model || '—',
    serial: row.serial || '—',
    certifiedFlag: row.certified_flag || 'NO',
    certificateCode: row.certificate_code || 'Sin código',
    expirationDate: row.expiration_date || null,
    hasLetter: row.has_letter || '—',
    lastMaintenanceDate: row.last_maintenance_date || null,
    nextMaintenanceDate: row.next_maintenance_date || null,
    hasPreventiveMaint: row.has_preventive_maint || '—',
    hasReport: row.has_report || '—',
    validityPeriod: row.validity_period || '—',
    capacity: row.capacity || '—',
    maintScheduleText: row.maint_schedule_text || '',
    certScheduleText: row.cert_schedule_text || '',
    note: row.note || '',
    isOutOfService: !!row.is_out_of_service
  };
}

function mapItemToDbRow(it) {
  return {
    id: String(it.id),
    row_number: Number(it.rowNumber || 0),
    equipment_number: String(it.equipmentNumber || 'S/N'),
    name: String(it.name || ''),
    category: it.category === 'SILLA' ? 'SILLA' : 'POLIPASTO',
    category_label: it.category === 'SILLA' ? 'Silla Eleva Hombre' : 'Polipasto',
    brand: String(it.brand || '—'),
    model: String(it.model || '—'),
    serial: String(it.serial || '—'),
    certified_flag: String(it.certifiedFlag || 'NO'),
    certificate_code: String(it.certificateCode || 'Sin código'),
    expiration_date: it.expirationDate || null,
    has_letter: String(it.hasLetter || '—'),
    last_maintenance_date: it.lastMaintenanceDate || null,
    next_maintenance_date: it.nextMaintenanceDate || null,
    has_preventive_maint: String(it.hasPreventiveMaint || '—'),
    has_report: String(it.hasReport || '—'),
    validity_period: String(it.validityPeriod || '—'),
    capacity: String(it.capacity || '—'),
    maint_schedule_text: String(it.maintScheduleText || ''),
    cert_schedule_text: String(it.certScheduleText || ''),
    note: String(it.note || ''),
    is_out_of_service: !!it.isOutOfService,
    updated_at: new Date().toISOString()
  };
}

async function handleGetCertificationsData(signal) {
  const [rowsResp, metaResp] = await Promise.all([
    fetch(SUPABASE_URL + '/rest/v1/certificaciones_equipos?select=*&order=row_number.asc', {
      headers: sbHeaders(),
      signal
    }),
    fetch(SUPABASE_URL + '/rest/v1/certificaciones_meta?id=eq.1&select=*', {
      headers: sbHeaders(),
      signal
    })
  ]);

  if (!rowsResp.ok) {
    throw new Error('Error Supabase DB (' + rowsResp.status + '): ' + (await rowsResp.text()));
  }

  const rows = await rowsResp.json();
  const metaRows = metaResp.ok ? await metaResp.json() : [];
  const meta = metaRows[0] || {
    file_name: 'CERTIFICACIONES ACTUALIZADAS 2026 .xlsx',
    storage_path: STORAGE_OBJECT,
    updated_at: new Date().toISOString()
  };

  return {
    ok: true,
    todayIso: getCaracasTodayIso(),
    source: {
      fileName: meta.file_name,
      lastUpdated: formatCaracasDateTime(meta.updated_at),
      backend: 'supabase'
    },
    rates: meta.rates || ['POLIPASTOS 300 $', 'PUENTE 450 $', 'SILLA 300 $', 'VIATICOS 200 $'],
    items: rows.map(mapDbRowToItem)
  };
}

async function handleDownloadExcel(signal) {
  const metaResp = await fetch(SUPABASE_URL + '/rest/v1/certificaciones_meta?id=eq.1&select=file_name,storage_path', {
    headers: sbHeaders(),
    signal
  });
  const metaRows = metaResp.ok ? await metaResp.json() : [];
  const meta = metaRows[0] || {};
  const fileName = meta.file_name || 'CERTIFICACIONES ACTUALIZADAS 2026 .xlsx';
  const objectPath = meta.storage_path || STORAGE_OBJECT;

  const fileResp = await fetch(
    SUPABASE_URL + '/storage/v1/object/' + STORAGE_BUCKET + '/' + encodeURIComponent(objectPath),
    { headers: sbHeaders(), signal }
  );

  if (!fileResp.ok) {
    throw new Error('No se pudo descargar el Excel desde Supabase Storage (' + fileResp.status + ').');
  }

  const arrBuf = await fileResp.arrayBuffer();
  const base64 = Buffer.from(arrBuf).toString('base64');

  return {
    ok: true,
    fileName: fileName,
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    base64: base64
  };
}

async function handleUploadExcel(body, signal) {
  const base64Data = body.base64Data;
  const fileName = body.fileName || 'CERTIFICACIONES ACTUALIZADAS 2026 .xlsx';
  const items = Array.isArray(body.items) ? body.items : [];

  if (!base64Data) throw new Error('No se recibieron datos del archivo Excel.');
  if (!items.length) throw new Error('El archivo no contiene filas válidas de equipos.');

  const fileBuffer = Buffer.from(base64Data, 'base64');
  const xlsxMime = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

  // 1. Guardar archivo .xlsx en Supabase Storage (sobreescribe actual.xlsx)
  const uploadResp = await fetch(
    SUPABASE_URL + '/storage/v1/object/' + STORAGE_BUCKET + '/' + STORAGE_OBJECT,
    {
      method: 'POST',
      headers: sbHeaders({
        'Content-Type': xlsxMime,
        'x-upsert': 'true'
      }),
      body: fileBuffer,
      signal
    }
  );
  if (!uploadResp.ok) {
    throw new Error('Error al guardar Excel en Storage: ' + (await uploadResp.text()));
  }

  // 2. Reemplazar registros en tabla certificaciones_equipos
  const delResp = await fetch(SUPABASE_URL + '/rest/v1/certificaciones_equipos?id=neq.__none__', {
    method: 'DELETE',
    headers: sbHeaders(),
    signal
  });
  if (!delResp.ok) {
    throw new Error('Error al limpiar registros anteriores: ' + (await delResp.text()));
  }

  const dbRows = items.map(mapItemToDbRow);
  const insResp = await fetch(SUPABASE_URL + '/rest/v1/certificaciones_equipos', {
    method: 'POST',
    headers: sbHeaders({
      'Content-Type': 'application/json',
      Prefer: 'resolution=merge-duplicates'
    }),
    body: JSON.stringify(dbRows),
    signal
  });
  if (!insResp.ok) {
    throw new Error('Error al insertar equipos en Supabase: ' + (await insResp.text()));
  }

  // 3. Actualizar metadatos
  const nowIso = new Date().toISOString();
  await fetch(SUPABASE_URL + '/rest/v1/certificaciones_meta?id=eq.1', {
    method: 'PATCH',
    headers: sbHeaders({ 'Content-Type': 'application/json' }),
    body: JSON.stringify({
      file_name: fileName,
      storage_path: STORAGE_OBJECT,
      updated_at: nowIso
    }),
    signal
  });

  const fresh = await handleGetCertificationsData(signal);
  fresh.itemCount = fresh.items.length;
  return fresh;
}

async function forwardToAppsScript(method, actionOrBody, signal) {
  if (method === 'GET') {
    const url = APPS_SCRIPT_API_URL + '?action=' + encodeURIComponent(actionOrBody) + '&_t=' + Date.now();
    const upstream = await fetch(url, { method: 'GET', redirect: 'follow', signal });
    const text = await upstream.text();
    return JSON.parse(text);
  }
  const upstream = await fetch(APPS_SCRIPT_API_URL, {
    method: 'POST',
    headers: { 'Content-Type': 'text/plain;charset=utf-8' },
    body: JSON.stringify(actionOrBody),
    redirect: 'follow',
    signal
  });
  const text = await upstream.text();
  return JSON.parse(text);
}

module.exports = async function handler(req, res) {
  res.setHeader('Cache-Control', 'no-store, max-age=0');

  const controller = new AbortController();
  const timeoutId = setTimeout(() => controller.abort(), 25000);

  try {
    if (req.method === 'GET') {
      const action = (req.query && req.query.action) || 'getCertificationsData';

      if (action === 'getCertificationsData') {
        const data = await handleGetCertificationsData(controller.signal);
        return res.status(200).json(data);
      }
      if (action === 'getExcelFileForDownload') {
        const fileData = await handleDownloadExcel(controller.signal);
        return res.status(200).json(fileData);
      }
      if (action === 'getTriggerStatus') {
        const tData = await forwardToAppsScript('GET', 'getTriggerStatus', controller.signal);
        return res.status(200).json({ ok: true, triggerInfo: tData.triggerInfo || null });
      }
      return res.status(400).json({ ok: false, error: 'Acción GET desconocida: ' + action });
    }

    if (req.method === 'POST') {
      const body = typeof req.body === 'string' ? JSON.parse(req.body || '{}') : (req.body || {});
      const action = body.action || '';

      if (action === 'uploadExcelFile') {
        const result = await handleUploadExcel(body, controller.signal);
        return res.status(200).json(result);
      }
      if (
        action === 'configureDailyEmailAlerts' ||
        action === 'sendAlertDigestNow' ||
        action === 'createCalendarReminder'
      ) {
        const mailRes = await forwardToAppsScript('POST', body, controller.signal);
        return res.status(200).json(mailRes);
      }

      return res.status(400).json({ ok: false, error: 'Acción POST desconocida: ' + action });
    }

    return res.status(405).json({ ok: false, error: 'Método no permitido' });
  } catch (err) {
    const isAbort = err && err.name === 'AbortError';
    return res.status(isAbort ? 504 : 500).json({
      ok: false,
      error: isAbort
        ? 'Tiempo de espera agotado al conectar con el servidor.'
        : (err && err.message) || 'Error interno en la API.'
    });
  } finally {
    clearTimeout(timeoutId);
  }
};
