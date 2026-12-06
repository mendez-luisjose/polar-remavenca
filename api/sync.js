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

const MONTH_NAMES_ES = [
  'Enero',
  'Febrero',
  'Marzo',
  'Abril',
  'Mayo',
  'Junio',
  'Julio',
  'Agosto',
  'Septiembre',
  'Octubre',
  'Noviembre',
  'Diciembre'
];

function getLastFridayIsoUtc(year, monthIdx0) {
  const lastDay = new Date(Date.UTC(year, monthIdx0 + 1, 0));
  const back = (lastDay.getUTCDay() + 2) % 7;
  const friDay = lastDay.getUTCDate() - back;
  return (
    year +
    '-' +
    String(monthIdx0 + 1).padStart(2, '0') +
    '-' +
    String(friDay).padStart(2, '0')
  );
}

function formatIsoToDmy(iso) {
  if (!iso || typeof iso !== 'string') return '—';
  const p = iso.split('-');
  if (p.length !== 3) return iso;
  return p[2] + '/' + p[1] + '/' + p[0];
}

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

function isoToUtcMs(iso) {
  const parts = String(iso || '').split('-');
  return Date.UTC(parseInt(parts[0], 10), parseInt(parts[1], 10) - 1, parseInt(parts[2], 10));
}

function escapeHtml(val) {
  return String(val === null || val === undefined ? '' : val)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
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

function parseAndValidateEmails(raw) {
  if (!raw) return [];
  const candidates = Array.isArray(raw)
    ? raw
    : String(raw).split(/[,;\s]+/);

  const unique = [];
  const emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
  for (let i = 0; i < candidates.length; i++) {
    const em = String(candidates[i] || '').trim().toLowerCase();
    if (!em) continue;
    if (!emailRegex.test(em)) {
      throw new Error('Correo electrónico con formato inválido: ' + em);
    }
    if (!unique.includes(em)) {
      unique.push(em);
    }
  }
  return unique;
}

function buildTriggerInfo(meta) {
  const list = Array.isArray(meta && meta.recipient_emails)
    ? meta.recipient_emails.map((s) => String(s || '').trim().toLowerCase()).filter(Boolean)
    : [];
  return {
    enabled: !!(meta && meta.alert_enabled) && list.length > 0,
    recipientEmail: list.join(', '),
    recipientList: list
  };
}

function buildInspTriggerInfo(meta) {
  const list = Array.isArray(meta && meta.insp_recipient_emails)
    ? meta.insp_recipient_emails.map((s) => String(s || '').trim().toLowerCase()).filter(Boolean)
    : [];
  return {
    enabled: !!(meta && meta.insp_alert_enabled) && list.length > 0,
    recipientEmail: list.join(', '),
    recipientList: list
  };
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

function enrichItemForAlert(raw, todayIso) {
  const item = Object.assign({}, raw);
  if (item.isOutOfService) {
    item.daysRemaining = null;
    item.status = 'out_of_service';
    return item;
  }
  if (!item.expirationDate || String(item.certifiedFlag).toUpperCase() === 'NO') {
    item.daysRemaining = null;
    item.status = 'missing';
    return item;
  }
  const diff = Math.round((isoToUtcMs(item.expirationDate) - isoToUtcMs(todayIso)) / 86400000);
  item.daysRemaining = diff;
  if (diff < 0) item.status = 'expired';
  else if (diff <= 15) item.status = 'critical';
  else if (diff <= 30) item.status = 'warning';
  else item.status = 'valid';
  return item;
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
    alert_enabled: false,
    recipient_emails: [],
    insp_alert_enabled: false,
    insp_recipient_emails: [],
    insp_data: null,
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
    triggerInfo: buildTriggerInfo(meta),
    inspTriggerInfo: buildInspTriggerInfo(meta),
    inspData: meta.insp_data || null,
    items: rows.map(mapDbRowToItem)
  };
}

async function handleGetTriggerStatus(signal) {
  const metaResp = await fetch(
    SUPABASE_URL +
      '/rest/v1/certificaciones_meta?id=eq.1&select=alert_enabled,recipient_emails,insp_alert_enabled,insp_recipient_emails,insp_data',
    { headers: sbHeaders(), signal }
  );
  const metaRows = metaResp.ok ? await metaResp.json() : [];
  const meta = metaRows[0] || {};
  return {
    ok: true,
    triggerInfo: buildTriggerInfo(meta),
    inspTriggerInfo: buildInspTriggerInfo(meta),
    inspData: meta.insp_data || null
  };
}

async function handleSaveEmailSettings(body, signal) {
  const validList = parseAndValidateEmails(body.recipientEmails);

  let nextEnabled;
  if (typeof body.enabled === 'boolean') {
    if (body.enabled && validList.length === 0) {
      throw new Error('Agrega al menos un correo destinatario antes de activar el envío diario.');
    }
    nextEnabled = body.enabled && validList.length > 0;
  } else {
    const current = await handleGetTriggerStatus(signal);
    nextEnabled = current.triggerInfo.enabled && validList.length > 0;
  }

  const patchResp = await fetch(SUPABASE_URL + '/rest/v1/certificaciones_meta?id=eq.1', {
    method: 'PATCH',
    headers: sbHeaders({
      'Content-Type': 'application/json',
      Prefer: 'return=representation'
    }),
    body: JSON.stringify({
      alert_enabled: nextEnabled,
      recipient_emails: validList
    }),
    signal
  });

  if (!patchResp.ok) {
    throw new Error('No se pudieron guardar los destinatarios en Supabase: ' + (await patchResp.text()));
  }

  const updatedRows = await patchResp.json();
  return {
    ok: true,
    triggerInfo: buildTriggerInfo(updatedRows[0] || { alert_enabled: nextEnabled, recipient_emails: validList })
  };
}

async function handleSaveInspeccionEmailSettings(body, signal) {
  const validList = parseAndValidateEmails(body.recipientEmails);

  let nextEnabled;
  if (typeof body.enabled === 'boolean') {
    if (body.enabled && validList.length === 0) {
      throw new Error('Agrega al menos un correo destinatario antes de activar el recordatorio de inspección.');
    }
    nextEnabled = body.enabled && validList.length > 0;
  } else {
    const current = await handleGetTriggerStatus(signal);
    nextEnabled = current.inspTriggerInfo.enabled && validList.length > 0;
  }

  const patchResp = await fetch(SUPABASE_URL + '/rest/v1/certificaciones_meta?id=eq.1', {
    method: 'PATCH',
    headers: sbHeaders({
      'Content-Type': 'application/json',
      Prefer: 'return=representation'
    }),
    body: JSON.stringify({
      insp_alert_enabled: nextEnabled,
      insp_recipient_emails: validList
    }),
    signal
  });

  if (!patchResp.ok) {
    throw new Error('No se pudieron guardar los destinatarios de inspección en Supabase: ' + (await patchResp.text()));
  }

  const updatedRows = await patchResp.json();
  return {
    ok: true,
    inspTriggerInfo: buildInspTriggerInfo(
      updatedRows[0] || { insp_alert_enabled: nextEnabled, insp_recipient_emails: validList }
    )
  };
}

async function handleSaveInspeccionData(body, signal) {
  const inspData = body && body.inspData && typeof body.inspData === 'object' ? body.inspData : null;
  const patchResp = await fetch(SUPABASE_URL + '/rest/v1/certificaciones_meta?id=eq.1', {
    method: 'PATCH',
    headers: sbHeaders({ 'Content-Type': 'application/json' }),
    body: JSON.stringify({
      insp_data: inspData
    }),
    signal
  });

  if (!patchResp.ok) {
    throw new Error('No se pudo sincronizar la inspección en Supabase: ' + (await patchResp.text()));
  }

  return { ok: true };
}

async function handleSendInspeccionReminderNow(body, signal) {
  const status = await handleGetTriggerStatus(signal);
  const recipients =
    body && body.customEmails !== undefined
      ? parseAndValidateEmails(body.customEmails)
      : status.inspTriggerInfo.recipientList;

  if (!recipients.length) {
    throw new Error('Agrega al menos un correo electrónico destinatario para enviar el recordatorio de inspección.');
  }

  const todayIso = getCaracasTodayIso();
  const tParts = todayIso.split('-');
  const year = parseInt(tParts[0], 10);
  const monthIdx0 = parseInt(tParts[1], 10) - 1;
  const monthName = MONTH_NAMES_ES[monthIdx0] || 'Mes actual';
  const scheduledFridayIso = getLastFridayIsoUtc(year, monthIdx0);

  const snap = (body && body.inspSnapshot) || status.inspData || {};
  const inspector = snap.inspector || 'WALTER ARAUJO (TALLER PRINCIPAL)';
  const areaUnit = snap.unidad || snap.areaUnit || 'MANTENIMIENTO';
  const camillasCount = Array.isArray(snap.camillas) ? snap.camillas.length : 1;
  const extintoresCount = Array.isArray(snap.extintores) ? snap.extintores.length : 3;
  const msdsCount = Array.isArray(snap.msds) ? snap.msds.length : 1;
  const lastRecordedDate = snap.fecha ? formatIsoToDmy(snap.fecha) : '26/11/2026';
  const isMonthDone = String(snap.fecha || '').slice(0, 7) >= todayIso.slice(0, 7);

  const htmlBody =
    '<div style="font-family:Poppins,Segoe UI,Arial,sans-serif;background:#EAF2FF;padding:28px;">' +
    '<div style="max-width:680px;margin:0 auto;background:#FFFFFF;border-radius:12px;padding:28px;border:1px solid #D5E3FA;">' +
    '<h2 style="margin:0 0 8px;color:#0051BA;font-weight:500;">Inspección de Seguridad Taller Principal · Empresas Polar</h2>' +
    '<p style="margin:0 0 6px;color:#475569;font-size:14px;">Recordatorio programado para la <strong>Revisión Mensual de Camillas, Extintores y MSDS</strong> (Planta Turmero - Remavenca).</p>' +
    '<p style="margin:0 0 18px;color:#64748B;font-size:12px;">Mes correspondiente: <strong>' +
    escapeHtml(monthName + ' ' + year) +
    '</strong> · Fecha de inspección (último viernes): <strong>' +
    escapeHtml(formatIsoToDmy(scheduledFridayIso)) +
    '</strong></p>' +
    '<div style="background:' +
    (isMonthDone ? '#DCFCE7' : '#FEF2F2') +
    ';border:1px solid ' +
    (isMonthDone ? '#86EFAC' : '#FECACA') +
    ';color:' +
    (isMonthDone ? '#14532D' : '#991B1B') +
    ';padding:14px 16px;border-radius:10px;font-size:13.5px;margin-bottom:18px;">' +
    (isMonthDone
      ? '<strong>Estado actual:</strong> Realizada Inspección de ' +
        escapeHtml(monthName) +
        ' (' +
        escapeHtml(lastRecordedDate) +
        ').'
      : '<strong>Atención — Día de Inspección:</strong> Corresponde ejecutar la revisión de seguridad de <strong>' +
        escapeHtml(monthName) +
        '</strong> en el Taller Principal y generar la planilla Excel actualizada.') +
    '</div>' +
    '<table style="width:100%;border-collapse:collapse;font-size:13px;margin-bottom:14px;">' +
    '<thead><tr style="background:#F3F8FF;text-align:left;color:#0F1D35;">' +
    '<th style="padding:10px 12px;border-bottom:1px solid #E2ECF9;">Alcance de revisión</th>' +
    '<th style="padding:10px 12px;border-bottom:1px solid #E2ECF9;">Detalle registrado</th>' +
    '</tr></thead><tbody>' +
    '<tr><td style="padding:9px 12px;border-bottom:1px solid #E2ECF9;color:#475569;">Inspector responsable</td><td style="padding:9px 12px;border-bottom:1px solid #E2ECF9;font-weight:500;color:#0F1D35;">' +
    escapeHtml(inspector) +
    ' (' +
    escapeHtml(areaUnit) +
    ')</td></tr>' +
    '<tr><td style="padding:9px 12px;border-bottom:1px solid #E2ECF9;color:#475569;">Camillas de emergencia</td><td style="padding:9px 12px;border-bottom:1px solid #E2ECF9;font-weight:500;color:#0F1D35;">' +
    camillasCount +
    ' unidad(es) en revisión</td></tr>' +
    '<tr><td style="padding:9px 12px;border-bottom:1px solid #E2ECF9;color:#475569;">Extintores portátiles</td><td style="padding:9px 12px;border-bottom:1px solid #E2ECF9;font-weight:500;color:#0F1D35;">' +
    extintoresCount +
    ' equipo(s) monitoreados</td></tr>' +
    '<tr><td style="padding:9px 12px;border-bottom:1px solid #E2ECF9;color:#475569;">Hojas de seguridad (MSDS)</td><td style="padding:9px 12px;border-bottom:1px solid #E2ECF9;font-weight:500;color:#0F1D35;">' +
    msdsCount +
    ' área(s) verificadas</td></tr>' +
    '<tr><td style="padding:9px 12px;color:#475569;">Última inspección registrada</td><td style="padding:9px 12px;font-weight:500;color:#0F1D35;">' +
    escapeHtml(lastRecordedDate) +
    '</td></tr>' +
    '</tbody></table>' +
    '<p style="margin:0;color:#64748B;font-size:12px;">Este recordatorio automático se envía únicamente el día de la inspección mensual (último viernes de cada mes).</p>' +
    '</div></div>';

  const subjectLine =
    'Recordatorio: Inspección de Seguridad de ' + monthName + ' · Taller Principal Empresas Polar';

  const mailRes = await forwardToAppsScript(
    'POST',
    {
      action: 'sendPreparedEmail',
      to: recipients.join(', '),
      subject: subjectLine,
      htmlBody: htmlBody
    },
    signal
  );

  if (!mailRes || mailRes.ok === false) {
    throw new Error((mailRes && mailRes.error) || 'No se pudo despachar el correo de inspección.');
  }

  return {
    ok: true,
    sentTo: recipients.join(', '),
    recipientCount: recipients.length,
    scheduledDate: scheduledFridayIso,
    monthName: monthName
  };
}

async function handleSendAlertDigestNow(body, signal) {
  const data = await handleGetCertificationsData(signal);
  const recipients =
    body && body.customEmails !== undefined
      ? parseAndValidateEmails(body.customEmails)
      : data.triggerInfo.recipientList;

  if (!recipients.length) {
    throw new Error('Agrega al menos un correo electrónico destinatario para enviar el resumen.');
  }

  const enriched = data.items.map((it) => enrichItemForAlert(it, data.todayIso));
  const activeTotal = enriched.filter((it) => it.status !== 'out_of_service').length;
  const urgentItems = enriched.filter(
    (it) =>
      it.status === 'expired' ||
      it.status === 'missing' ||
      it.status === 'critical' ||
      it.status === 'warning'
  );

  const rowsHtml = urgentItems
    .sort((a, b) => {
      const da = a.daysRemaining !== null && a.daysRemaining !== undefined ? a.daysRemaining : -9999;
      const db = b.daysRemaining !== null && b.daysRemaining !== undefined ? b.daysRemaining : -9999;
      return da - db;
    })
    .map((it) => {
      const badgeColor =
        it.status === 'expired' || it.status === 'missing'
          ? '#991B1B'
          : it.status === 'critical'
          ? '#C81E1E'
          : '#B45309';

      const daysText =
        it.status === 'missing'
          ? 'Sin certificado'
          : it.daysRemaining < 0
          ? 'Vencido hace ' + Math.abs(it.daysRemaining) + ' d'
          : it.daysRemaining === 0
          ? 'Vence hoy'
          : 'Vence en ' + it.daysRemaining + ' d';

      return (
        '<tr>' +
        '<td style="padding:10px 12px;border-bottom:1px solid #E2ECF9;font-weight:500;color:#0F1D35;">' +
        escapeHtml(it.name) +
        '<div style="font-size:12px;color:#5B6B82;">Equipo: ' +
        escapeHtml(it.equipmentNumber) +
        ' · ' +
        escapeHtml(it.categoryLabel) +
        '</div></td>' +
        '<td style="padding:10px 12px;border-bottom:1px solid #E2ECF9;color:#334155;">' +
        escapeHtml(it.certificateCode) +
        '</td>' +
        '<td style="padding:10px 12px;border-bottom:1px solid #E2ECF9;color:#0F1D35;">' +
        escapeHtml(it.expirationDate || '—') +
        '</td>' +
        '<td style="padding:10px 12px;border-bottom:1px solid #E2ECF9;"><span style="display:inline-block;padding:4px 10px;border-radius:99px;background:#F1F6FF;color:' +
        badgeColor +
        ';font-size:12px;font-weight:600;">' +
        escapeHtml(daysText) +
        '</span></td>' +
        '</tr>'
      );
    })
    .join('');

  const htmlBody =
    '<div style="font-family:Poppins,Segoe UI,Arial,sans-serif;background:#EAF2FF;padding:28px;">' +
    '<div style="max-width:680px;margin:0 auto;background:#FFFFFF;border-radius:12px;padding:28px;border:1px solid #D5E3FA;">' +
    '<h2 style="margin:0 0 8px;color:#0051BA;font-weight:500;">Control de Certificaciones · Empresas Polar</h2>' +
    '<p style="margin:0 0 6px;color:#475569;font-size:14px;">Resumen automático de Polipastos y Sillas Eleva Hombre vencidos o próximos a renovar.</p>' +
    '<p style="margin:0 0 20px;color:#64748B;font-size:12px;">Archivo vigente en Supabase: <strong>' +
    escapeHtml(data.source.fileName) +
    '</strong> (' +
    escapeHtml(data.source.lastUpdated) +
    ')</p>' +
    (urgentItems.length
      ? '<table style="width:100%;border-collapse:collapse;font-size:13px;">' +
        '<thead><tr style="background:#F3F8FF;text-align:left;color:#0F1D35;">' +
        '<th style="padding:10px 12px;">Equipo</th><th style="padding:10px 12px;">Código</th><th style="padding:10px 12px;">Vencimiento</th><th style="padding:10px 12px;">Estado</th>' +
        '</tr></thead><tbody>' +
        rowsHtml +
        '</tbody></table>'
      : '<div style="color:#14532D;background:#DAF0DB;border:1px solid #A3DFA6;padding:14px 16px;border-radius:10px;font-size:13.5px;">' +
        '<strong>Todo al día:</strong> No hay certificados vencidos ni próximos a vencer en los siguientes 30 días. Los ' +
        activeTotal +
        ' equipos activos mantienen su certificación vigente.' +
        '</div>') +
    '</div></div>';

  const subjectLine = urgentItems.length
    ? 'Alertas de Certificación (' + urgentItems.length + ' equipo(s) en atención) · Empresas Polar'
    : 'Reporte Diario de Certificaciones (Todo al día) · Empresas Polar';

  const mailRes = await forwardToAppsScript(
    'POST',
    {
      action: 'sendPreparedEmail',
      to: recipients.join(', '),
      subject: subjectLine,
      htmlBody: htmlBody
    },
    signal
  );

  if (!mailRes || mailRes.ok === false) {
    throw new Error((mailRes && mailRes.error) || 'No se pudo despachar el correo.');
  }

  return {
    ok: true,
    sentTo: recipients.join(', '),
    recipientCount: recipients.length,
    urgentCount: urgentItems.length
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

  // 3. Actualizar metadatos conservando destinatarios y configuración de alertas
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
      const ua = String((req.headers && req.headers['user-agent']) || '');
      const isVercelCron = ua.includes('vercel-cron') || Boolean(req.headers && req.headers['x-vercel-cron']);
      const action = (req.query && req.query.action) || (isVercelCron ? 'cronDailyDigest' : 'getCertificationsData');

      if (action === 'cronDailyDigest') {
        const status = await handleGetTriggerStatus(controller.signal);
        const todayIso = getCaracasTodayIso();
        const tParts = todayIso.split('-');
        const year = parseInt(tParts[0], 10);
        const month0 = parseInt(tParts[1], 10) - 1;
        const lastFridayIso = getLastFridayIsoUtc(year, month0);

        let certResult = { skipped: true, reason: 'Envío automático diario desactivado o sin destinatarios.' };
        if (status.triggerInfo.enabled && status.triggerInfo.recipientList.length) {
          try {
            certResult = await handleSendAlertDigestNow(
              { customEmails: status.triggerInfo.recipientList },
              controller.signal
            );
          } catch (certErr) {
            certResult = { ok: false, error: (certErr && certErr.message) || 'Error en correo de certificaciones' };
          }
        }

        // Inspección de Seguridad: SOLO se envía el día de la inspección (último viernes del mes)
        let inspResult = { skipped: true, reason: 'Hoy no es el último viernes del mes (' + lastFridayIso + ').' };
        if (todayIso === lastFridayIso) {
          const alreadyCompletedThisMonth =
            status.inspData &&
            status.inspData.fecha &&
            String(status.inspData.fecha).slice(0, 7) >= todayIso.slice(0, 7);

          if (!status.inspTriggerInfo.enabled || !status.inspTriggerInfo.recipientList.length) {
            inspResult = {
              skipped: true,
              reason: 'Recordatorio de inspección desactivado o sin destinatarios.'
            };
          } else if (alreadyCompletedThisMonth) {
            inspResult = {
              skipped: true,
              reason: 'La inspección de este mes ya figura como realizada (' + status.inspData.fecha + ').'
            };
          } else {
            try {
              inspResult = await handleSendInspeccionReminderNow(
                { customEmails: status.inspTriggerInfo.recipientList },
                controller.signal
              );
            } catch (inspErr) {
              inspResult = { ok: false, error: (inspErr && inspErr.message) || 'Error en correo de inspección' };
            }
          }
        }

        return res.status(200).json({
          ok: true,
          todayIso: todayIso,
          lastFridayIso: lastFridayIso,
          certificationsEmail: certResult,
          inspectionEmail: inspResult
        });
      }

      if (action === 'getCertificationsData') {
        const data = await handleGetCertificationsData(controller.signal);
        return res.status(200).json(data);
      }
      if (action === 'getExcelFileForDownload') {
        const fileData = await handleDownloadExcel(controller.signal);
        return res.status(200).json(fileData);
      }
      if (action === 'getTriggerStatus') {
        const tData = await handleGetTriggerStatus(controller.signal);
        return res.status(200).json(tData);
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
      if (action === 'configureDailyEmailAlerts' || action === 'saveRecipientEmails') {
        const saved = await handleSaveEmailSettings(body, controller.signal);
        return res.status(200).json(saved);
      }
      if (action === 'configureInspeccionEmailAlerts' || action === 'saveInspeccionRecipientEmails') {
        const savedInsp = await handleSaveInspeccionEmailSettings(body, controller.signal);
        return res.status(200).json(savedInsp);
      }
      if (action === 'saveInspeccionData') {
        const savedData = await handleSaveInspeccionData(body, controller.signal);
        return res.status(200).json(savedData);
      }
      if (action === 'sendAlertDigestNow') {
        const mailRes = await handleSendAlertDigestNow(body, controller.signal);
        return res.status(200).json(mailRes);
      }
      if (action === 'sendInspeccionReminderNow') {
        const inspMailRes = await handleSendInspeccionReminderNow(body, controller.signal);
        return res.status(200).json(inspMailRes);
      }
      if (action === 'createCalendarReminder') {
        const calRes = await forwardToAppsScript('POST', body, controller.signal);
        return res.status(200).json(calRes);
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
