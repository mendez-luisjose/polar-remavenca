(function () {
    'use strict';

    const MONTHS_ES = [
      'enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio',
      'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'
    ];

    // Semilla fiel extraída de CERTIFICACIONES ACTUALIZADAS 2026 .xlsx para renderizado instantáneo y vista previa local.
    // En Google Apps Script se actualiza en vivo desde Drive al iniciar y al pulsar "Actualizar desde Excel".
    const SEED_DATA = {
      rates: ['POLIPASTOS 300 $', 'PUENTE 450 $', 'SILLA 300 $', 'VIATICOS 200 $'],
      source: {
        fileName: 'CERTIFICACIONES ACTUALIZADAS 2026 .xlsx',
        backend: 'supabase',
        lastUpdated: 'En vivo · Supabase'
      },
      items: [
        { id: 'EQ-R6-2100016742', rowNumber: 6, equipmentNumber: '2100016742', name: 'POLIPASTO REFINACIÓN. BLANQUEO PISO 3', category: 'POLIPASTO', categoryLabel: 'Polipasto', brand: 'DEMAG', model: 'PK 2N', serial: '2098041', certifiedFlag: 'SI', certificateCode: '17IC-16223-20', expirationDate: '2027-03-17', hasLetter: 'NO', lastMaintenanceDate: '2025-05-14', nextMaintenanceDate: '2026-05-14', hasPreventiveMaint: 'SI', hasReport: 'SI', validityPeriod: '1 año', capacity: '500 kg', maintScheduleText: '11/26 - 11/27', certScheduleText: '03/27 - 03/28', note: '', isOutOfService: false },
        { id: 'EQ-R7-2100011535', rowNumber: 7, equipmentNumber: '2100011535', name: 'POLIPASTO REFINACIÓN. WINTERIZ PISO 2', category: 'POLIPASTO', categoryLabel: 'Polipasto', brand: 'ABUS', model: 'GM 6 2000.6-2', serial: '220-096251', certifiedFlag: 'SI', certificateCode: '17IC-17442-23', expirationDate: '2027-03-17', hasLetter: 'SI', lastMaintenanceDate: '2025-05-15', nextMaintenanceDate: '2026-05-15', hasPreventiveMaint: 'SI', hasReport: 'SI', validityPeriod: '1 año', capacity: '2000 kg', maintScheduleText: '11/26 - 11/27', certScheduleText: '03/27 - 03/28', note: '', isOutOfService: false },
        { id: 'EQ-R8-2100016457', rowNumber: 8, equipmentNumber: '2100016457', name: 'POLIPA REFINA. TIERRRACELI P.B.', category: 'POLIPASTO', categoryLabel: 'Polipasto', brand: 'SAMSUNG', model: 'SM0-S2000', serial: '804505', certifiedFlag: 'SI', certificateCode: '17IC-16222-20', expirationDate: '2026-12-10', hasLetter: 'SI', lastMaintenanceDate: '2025-05-14', nextMaintenanceDate: '2026-05-14', hasPreventiveMaint: 'SI', hasReport: 'SI', validityPeriod: '1 año', capacity: '2000 kg', maintScheduleText: '11/26 - 11/27', certScheduleText: '2027-06-01', note: '', isOutOfService: false },
        { id: 'EQ-R9-2100013834', rowNumber: 9, equipmentNumber: '2100013834', name: 'POLIPASTO EMPAQUE III NUCLEO 8', category: 'POLIPASTO', categoryLabel: 'Polipasto', brand: 'ABUS', model: 'GM 4 500. 10-1', serial: '220-073159', certifiedFlag: 'SI', certificateCode: '17IC-17443-23', expirationDate: '2027-03-18', hasLetter: 'NO', lastMaintenanceDate: '2025-01-15', nextMaintenanceDate: '2025-07-15', hasPreventiveMaint: 'SI', hasReport: 'SI', validityPeriod: '4 meses', capacity: '500 kg', maintScheduleText: '11/26 - 03/27 - 07/27 - 11/27 - 03/28 -', certScheduleText: '03/27 - 09/27 - 03/28', note: 'PEREZ LINARES, RAFAEL ALBERTO: cambio con polipasto nucleo 2', isOutOfService: false },
        { id: 'EQ-R10-2100015375', rowNumber: 10, equipmentNumber: '2100015375', name: 'POLIPA EMPAQ NUCLEO 4', category: 'POLIPASTO', categoryLabel: 'Polipasto', brand: 'LEISTUNG', model: '0.05-01', serial: 'BMS21061001', certifiedFlag: 'SI', certificateCode: '17IC-17823-25', expirationDate: '2027-07-29', hasLetter: 'NO', lastMaintenanceDate: '2025-01-15', nextMaintenanceDate: '2025-07-15', hasPreventiveMaint: 'SI', hasReport: 'SI', validityPeriod: '4 meses', capacity: '500 kg', maintScheduleText: '11/26 - 03/27 - 07/27 - 11/27 - 03/28 -', certScheduleText: '01/27 - 07/27 - 01/28', note: '', isOutOfService: false },
        { id: 'EQ-R11-2100015376', rowNumber: 11, equipmentNumber: '2100015376', name: 'POLIPASTO EMPAQUE NUCLEO 2', category: 'POLIPASTO', categoryLabel: 'Polipasto', brand: 'ABUS', model: 'GM 4 500. 10-1', serial: '220-073158', certifiedFlag: 'SI', certificateCode: '17IC-17441-23', expirationDate: '2027-03-18', hasLetter: 'NO', lastMaintenanceDate: '2025-01-15', nextMaintenanceDate: '2025-07-15', hasPreventiveMaint: 'SI', hasReport: 'SI', validityPeriod: '4 meses', capacity: '500 kg', maintScheduleText: '11/26 - 03/27 - 07/27 - 11/27 - 03/28 -', certScheduleText: '03/27 - 09/27 - 03/28', note: 'PEREZ LINARES, RAFAEL ALBERTO: cambio con polipasto nucleo 8', isOutOfService: false },
        { id: 'EQ-R12-2100011534', rowNumber: 12, equipmentNumber: '2100011534', name: 'POLIPA SILOS S1 (SILOS VIEJOS)', category: 'POLIPASTO', categoryLabel: 'Polipasto', brand: 'YALE', model: 'PC1C38L46', serial: 'W56327', certifiedFlag: 'SI', certificateCode: '17IC-16212-20', expirationDate: '2027-04-15', hasLetter: 'SI', lastMaintenanceDate: '2025-03-17', nextMaintenanceDate: '2026-03-17', hasPreventiveMaint: 'SI', hasReport: 'SI', validityPeriod: '1 año', capacity: '1000 kg', maintScheduleText: '09/26 - 09-27', certScheduleText: '2027-04-01', note: '', isOutOfService: false },
        { id: 'EQ-R13-2100012552', rowNumber: 13, equipmentNumber: '2100012552', name: 'POLIPA SILOS S2 WINCHE (SILOS NUEVOS)', category: 'POLIPASTO', categoryLabel: 'Polipasto', brand: 'BBC', model: 'MALACATE', serial: '1723 EN EL MOTOR', certifiedFlag: 'SI', certificateCode: '17IC-16021-19', expirationDate: '2027-04-15', hasLetter: 'SI', lastMaintenanceDate: '2025-03-17', nextMaintenanceDate: '2025-09-17', hasPreventiveMaint: 'SI', hasReport: 'SI', validityPeriod: '1 año', capacity: '3000 kg', maintScheduleText: '09/26 - 09-27', certScheduleText: '04/27 - 10/27 - 04/28', note: 'PEREZ LINARES, RAFAEL ALBERTO: NO HAY FOTO DEL POLIPASTO', isOutOfService: false },
        { id: 'EQ-R14-2100012868', rowNumber: 14, equipmentNumber: '2100012868', name: 'POLIPA PREPARACION', category: 'POLIPASTO', categoryLabel: 'Polipasto', brand: 'KONE', model: 'UN 12840', serial: '28247', certifiedFlag: 'SI', certificateCode: '17IC-18255-26', expirationDate: '2026-12-10', hasLetter: 'SI', lastMaintenanceDate: '2025-03-24', nextMaintenanceDate: '2026-03-24', hasPreventiveMaint: 'SI', hasReport: 'SI', validityPeriod: '1 año', capacity: '3000 kg', maintScheduleText: '03/27 - 03/28', certScheduleText: '2027-06-01', note: '', isOutOfService: false },
        { id: 'EQ-R15-2100013807', rowNumber: 15, equipmentNumber: '2100013807', name: 'POLIPASTO MAZINA', category: 'POLIPASTO', categoryLabel: 'Polipasto', brand: 'SAMSUNG', model: 'S 300', serial: '7064', certifiedFlag: 'SI', certificateCode: '17IC-15550-18', expirationDate: '2027-03-17', hasLetter: 'NO', lastMaintenanceDate: '2025-02-11', nextMaintenanceDate: '2026-02-11', hasPreventiveMaint: 'SI', hasReport: 'SI', validityPeriod: '1 año', capacity: '3000 kg', maintScheduleText: '03/27 - 03/28', certScheduleText: '2027-03-01', note: '', isOutOfService: false },
        { id: 'EQ-R16-16', rowNumber: 16, equipmentNumber: 'S/N', name: 'POLIPASTOS DE DIT PISO 8', category: 'POLIPASTO', categoryLabel: 'Polipasto', brand: 'DEMAG', model: 'P30 H322', serial: '618837', certifiedFlag: 'SI', certificateCode: '17IC-16244-20', expirationDate: '2027-03-17', hasLetter: 'NO', lastMaintenanceDate: '2025-02-04', nextMaintenanceDate: '2025-08-04', hasPreventiveMaint: 'SI', hasReport: 'SI', validityPeriod: '1 año', capacity: '3000 kg', maintScheduleText: '03/27 - 03/28', certScheduleText: '03/27 - 09/27 - 03/28', note: '', isOutOfService: false },
        { id: 'EQ-R17-2100016405', rowNumber: 17, equipmentNumber: '2100016405', name: 'IZAMIENTO DE ROLLOS ENVASADO', category: 'POLIPASTO', categoryLabel: 'Polipasto', brand: 'ABUS', model: 'GM 4 500. 10-1', serial: '220-096206', certifiedFlag: 'SI', certificateCode: '17IC-16247-20', expirationDate: '2027-03-17', hasLetter: 'NO', lastMaintenanceDate: '2025-01-15', nextMaintenanceDate: '2025-07-15', hasPreventiveMaint: 'SI', hasReport: 'SI', validityPeriod: '6 meses', capacity: '500 kg', maintScheduleText: '08/26 - 02/27 - 08/27 - 02/28', certScheduleText: '03/27 - 09/27 - 03/28', note: '', isOutOfService: false },
        { id: 'EQ-R18-2100016403', rowNumber: 18, equipmentNumber: '2100016403', name: 'LINEA ENVASADO ACEITE', category: 'POLIPASTO', categoryLabel: 'Polipasto', brand: 'ABUS', model: 'GM 4 500. 10-1', serial: '220-096205', certifiedFlag: 'SI', certificateCode: '17IC-16246-20', expirationDate: '2027-03-17', hasLetter: 'NO', lastMaintenanceDate: '2025-01-15', nextMaintenanceDate: '2025-07-15', hasPreventiveMaint: 'SI', hasReport: 'SI', validityPeriod: '6 meses', capacity: '500 kg', maintScheduleText: '08/26 - 02/27 - 08/27 - 02/28', certScheduleText: '03/27 - 09/27 - 03/28', note: '', isOutOfService: false },
        { id: 'EQ-R19-2100016067', rowNumber: 19, equipmentNumber: '2100016067', name: 'POLIPASTO PLANTA 2 PISO 1', category: 'POLIPASTO', categoryLabel: 'Polipasto', brand: 'KONE CRANES', model: 'UN', serial: '712001', certifiedFlag: 'SI', certificateCode: '17IC-16243-20', expirationDate: '2027-03-18', hasLetter: 'NO', lastMaintenanceDate: '2025-05-19', nextMaintenanceDate: '2026-05-19', hasPreventiveMaint: 'SI', hasReport: 'SI', validityPeriod: '1 año', capacity: '5000 kg', maintScheduleText: '11/26 - 11/27', certScheduleText: '03/27 - 03/28', note: 'PEREZ LINARES, RAFAEL ALBERTO: NO HAY FOTO DEL POLIPASTO', isOutOfService: false },
        { id: 'EQ-R20-2100012553', rowNumber: 20, equipmentNumber: '2100012553', name: 'DESGERMINACION PLANTA 2 PISO 5', category: 'POLIPASTO', categoryLabel: 'Polipasto', brand: 'ABUS', model: 'GM 3000.5000.H 192.21 30000.4.E 160.24', serial: '250-024330', certifiedFlag: 'SI', certificateCode: '17IC-16248-20', expirationDate: '2027-03-18', hasLetter: 'NO', lastMaintenanceDate: '2025-05-19', nextMaintenanceDate: '2026-05-19', hasPreventiveMaint: 'SI', hasReport: 'SI', validityPeriod: '1 año', capacity: '5000 kg', maintScheduleText: '11/26 - 11/27', certScheduleText: '03/27 - 03/28', note: '', isOutOfService: false },
        { id: 'EQ-R21-2100016048', rowNumber: 21, equipmentNumber: '2100016048', name: 'POLIPASTO MOLIENDA COM PLANTA 2 PISO 4', category: 'POLIPASTO', categoryLabel: 'Polipasto', brand: 'ABUS', model: 'GM 2500. 4-2', serial: '220-115261', certifiedFlag: 'SI', certificateCode: '17IC-16253-20', expirationDate: '2027-03-18', hasLetter: 'NO', lastMaintenanceDate: '2025-02-03', nextMaintenanceDate: '2026-02-03', hasPreventiveMaint: 'SI', hasReport: 'SI', validityPeriod: '1 año', capacity: '500 kg', maintScheduleText: '09/26 - 09-27', certScheduleText: '03/27 - 03/28', note: '', isOutOfService: false },
        { id: 'EQ-R22-2100016068', rowNumber: 22, equipmentNumber: '2100016068', name: 'POLIPASTO PLANTA 2 MOLIENDA 5', category: 'POLIPASTO', categoryLabel: 'Polipasto', brand: 'ABUS', model: 'GM 2000- 6-2', serial: '220-081642', certifiedFlag: 'SI', certificateCode: '17IC-16242-20', expirationDate: '2027-03-18', hasLetter: 'NO', lastMaintenanceDate: '2024-11-26', nextMaintenanceDate: '2025-11-26', hasPreventiveMaint: 'SI', hasReport: 'SI', validityPeriod: '4 meses', capacity: '2000 kg', maintScheduleText: '11/26 - 03/27 - 07/27 - 11/27 - 03/28 -', certScheduleText: '03/27 - 03/28', note: '', isOutOfService: false },
        { id: 'EQ-R23-2100013397', rowNumber: 23, equipmentNumber: '2100013397', name: 'POLIPA MNTTO HARIN (P1 P1)', category: 'POLIPASTO', categoryLabel: 'Polipasto', brand: 'LEISTUNG', model: 'BM03-01S', serial: 'LT 2023020314', certifiedFlag: 'SI', certificateCode: '17IC-17643-24', expirationDate: '2027-06-18', hasLetter: 'NO', lastMaintenanceDate: '2025-02-03', nextMaintenanceDate: '2026-02-03', hasPreventiveMaint: 'SI', hasReport: 'SI', validityPeriod: '1 año', capacity: '3000 kg', maintScheduleText: '09/26 - 09-27', certScheduleText: '2027-06-01', note: '', isOutOfService: false },
        { id: 'EQ-R24-2100012556', rowNumber: 24, equipmentNumber: '2100012556', name: 'TALLER MECANIZADO(PPAL)', category: 'POLIPASTO', categoryLabel: 'Polipasto', brand: 'LEISTUNG', model: 'BM05-02S', serial: 'LT 2022021012', certifiedFlag: 'SI', certificateCode: '08IC-17221-23', expirationDate: '2027-06-25', hasLetter: 'SI', lastMaintenanceDate: '2025-02-11', nextMaintenanceDate: '2026-02-11', hasPreventiveMaint: 'SI', hasReport: 'SI', validityPeriod: '1 año', capacity: '3000 kg', maintScheduleText: '09/26 - 09-27', certScheduleText: '2027-06-01', note: '', isOutOfService: false },
        { id: 'EQ-R25-25', rowNumber: 25, equipmentNumber: 'S/N', name: 'POLIPA PLANTA 1 PISO 4', category: 'POLIPASTO', categoryLabel: 'Polipasto', brand: 'DEMAG', model: 'DH', serial: '308-700', certifiedFlag: 'SI', certificateCode: '17IC-17002-22', expirationDate: '2027-06-18', hasLetter: 'SI', lastMaintenanceDate: '2025-05-12', nextMaintenanceDate: '2026-05-12', hasPreventiveMaint: 'SI', hasReport: 'SI', validityPeriod: '1 año', capacity: '2500 kg', maintScheduleText: '09/26 - 09-27', certScheduleText: '2027-06-01', note: '', isOutOfService: false },
        { id: 'EQ-R29-1117003', rowNumber: 29, equipmentNumber: '1117003', name: 'SILLA DE ACCESO A SILO 1680', category: 'SILLA', categoryLabel: 'Silla Eleva Hombre', brand: 'Benzenber&zemke GmbH', model: '6-1550-E', serial: '1680', certifiedFlag: 'SI', certificateCode: '06OE-15561-18', expirationDate: '2027-02-11', hasLetter: 'SI', lastMaintenanceDate: '2025-11-24', nextMaintenanceDate: '2026-05-24', hasPreventiveMaint: 'SI', hasReport: 'SI', validityPeriod: '4 meses', capacity: '150kg', maintScheduleText: '', certScheduleText: '08/26 - 12/26 - 04/27 - 08/27 - 12/27 - 04/28', note: '', isOutOfService: false },
        { id: 'EQ-R30-2100016307', rowNumber: 30, equipmentNumber: '2100016307', name: 'SILLA DE ACCESO A SILO 1517', category: 'SILLA', categoryLabel: 'Silla Eleva Hombre', brand: 'Benzenber&zemke GmbH', model: '6-1550-E', serial: '1517', certifiedFlag: 'SI', certificateCode: '06OE-15563-18', expirationDate: '2026-12-10', hasLetter: 'NO', lastMaintenanceDate: '2026-01-13', nextMaintenanceDate: null, hasPreventiveMaint: 'SI', hasReport: 'SI', validityPeriod: '4 meses', capacity: '150kg', maintScheduleText: '', certScheduleText: '09/26 - 01/27 - 05/27 - 09/27 - 01/28 - 05/28', note: '', isOutOfService: false },
        { id: 'EQ-R31-2100017674', rowNumber: 31, equipmentNumber: '2100017674', name: 'SILLA DE ACCESO A SILO 1635', category: 'SILLA', categoryLabel: 'Silla Eleva Hombre', brand: 'Benzenber&zemke GmbH', model: '6-1550-E', serial: '1635', certifiedFlag: 'SI', certificateCode: '06OE-15559-18', expirationDate: '2027-02-18', hasLetter: 'SI', lastMaintenanceDate: '2025-07-28', nextMaintenanceDate: null, hasPreventiveMaint: 'SI', hasReport: 'SI', validityPeriod: '4 meses', capacity: '150 kg', maintScheduleText: '', certScheduleText: '08/26 - 12/26 - 04/27 - 08/27 - 12/27 - 04/28', note: '', isOutOfService: false },
        { id: 'EQ-R32-2100013598', rowNumber: 32, equipmentNumber: '2100013598', name: 'SILLA DE ACCESO A SILO 219923', category: 'SILLA', categoryLabel: 'Silla Eleva Hombre', brand: 'SOLL GmbH', model: '6-1550-E', serial: '219923', certifiedFlag: 'SI', certificateCode: '06OE-15560-18', expirationDate: '2026-11-06', hasLetter: 'SI', lastMaintenanceDate: '2025-12-17', nextMaintenanceDate: '2026-06-17', hasPreventiveMaint: 'SI', hasReport: 'SI', validityPeriod: '4 meses', capacity: '150 kg', maintScheduleText: '', certScheduleText: '08/26 - 12/26 - 04/27 - 08/27 - 12/27 - 04/28', note: '', isOutOfService: false },
        { id: 'EQ-R33-2100020212', rowNumber: 33, equipmentNumber: '2100020212', name: 'SILLA TRACTEL DIT ACCESO A SILO 48758', category: 'SILLA', categoryLabel: 'Silla Eleva Hombre', brand: 'TRACTEL', model: 'TB D01', serial: '001', certifiedFlag: 'SI', certificateCode: '06OE-17705-24', expirationDate: '2026-12-18', hasLetter: 'SI', lastMaintenanceDate: '2025-06-02', nextMaintenanceDate: '2025-09-02', hasPreventiveMaint: 'SI', hasReport: 'SI', validityPeriod: '4 meses', capacity: '150 kg', maintScheduleText: '', certScheduleText: '10/26 - 02/27 - 06/27 - 10/27 - 02/28', note: '', isOutOfService: false },
        { id: 'EQ-R34-2100012688', rowNumber: 34, equipmentNumber: '2100012688', name: 'ELEVA HOMBRE GENIE', category: 'SILLA', categoryLabel: 'Silla Eleva Hombre', brand: 'GENIE', model: 'AWP 36 S', serial: '3896-3365', certifiedFlag: 'SI', certificateCode: '18IC-17220-23', expirationDate: '2027-06-18', hasLetter: 'SI', lastMaintenanceDate: '2025-06-09', nextMaintenanceDate: '2025-10-09', hasPreventiveMaint: 'SI', hasReport: 'SI', validityPeriod: '4 meses', capacity: '159kg', maintScheduleText: '', certScheduleText: '2027-06-01', note: '', isOutOfService: false },
        { id: 'EQ-R39-1117001', rowNumber: 39, equipmentNumber: '1117001', name: 'SILLA ACCESO A SILO 8520', category: 'SILLA', categoryLabel: 'Silla Eleva Hombre', brand: '—', model: '—', serial: '—', certifiedFlag: 'F/S', certificateCode: 'F/S', expirationDate: null, hasLetter: '—', lastMaintenanceDate: null, nextMaintenanceDate: null, hasPreventiveMaint: 'F/S', hasReport: 'F/S', validityPeriod: 'F/S', capacity: 'F/S', maintScheduleText: '', certScheduleText: '', note: '', isOutOfService: true },
        { id: 'EQ-R40-2100017179', rowNumber: 40, equipmentNumber: '2100017179', name: 'POLIPA MOLIEN 2Y3 COM PLANTA 2 P1', category: 'POLIPASTO', categoryLabel: 'Polipasto', brand: '—', model: '—', serial: '—', certifiedFlag: 'SI', certificateCode: 'F/S', expirationDate: null, hasLetter: 'F/S', lastMaintenanceDate: null, nextMaintenanceDate: null, hasPreventiveMaint: 'F/S', hasReport: 'F/S', validityPeriod: 'F/S', capacity: 'F/S', maintScheduleText: '', certScheduleText: '', note: '', isOutOfService: true }
      ]
    };

    
    const APPS_SCRIPT_API_URL = 'https://script.google.com/macros/s/AKfycbzsLLSamgu2Zk2u261z0OkFfYAADaFnUQz6vtfhpmM4vzq3Y-GFj6YMRpPBx-PemvjbrQ/exec';
    const USE_VERCEL_PROXY =
      typeof window !== 'undefined' &&
      window.location &&
      (window.location.protocol === 'http:' || window.location.protocol === 'https:') &&
      window.location.hostname !== 'localhost' &&
      window.location.hostname !== '127.0.0.1';
    const CACHE_KEY = 'polar_certificaciones_cache_v2';

    async function fetchWithTimeout(url, options, timeoutMs) {
      const controller = typeof AbortController !== 'undefined' ? new AbortController() : null;
      const timer = controller ? setTimeout(function () { controller.abort(); }, timeoutMs) : null;
      try {
        const opts = Object.assign({}, options || {});
        if (controller) opts.signal = controller.signal;
        return await fetch(url, opts);
      } finally {
        if (timer) clearTimeout(timer);
      }
    }

    async function apiGet(action) {
      const base = USE_VERCEL_PROXY ? '/api/sync' : APPS_SCRIPT_API_URL;
      const sep = base.indexOf('?') === -1 ? '?' : '&';
      const url = base + sep + 'action=' + encodeURIComponent(action) + '&_t=' + Date.now();
      const resp = await fetchWithTimeout(url, { method: 'GET', redirect: 'follow' }, 14000);
      if (!resp.ok) throw new Error('HTTP ' + resp.status);
      const data = await resp.json();
      if (!data || data.ok === false) {
        throw new Error((data && data.error) || 'Error al consultar el servidor.');
      }
      return data;
    }

    async function apiPost(payload) {
      const target = USE_VERCEL_PROXY ? '/api/sync' : APPS_SCRIPT_API_URL;
      const headers = USE_VERCEL_PROXY
        ? { 'Content-Type': 'application/json;charset=utf-8' }
        : { 'Content-Type': 'text/plain;charset=utf-8' };
      const resp = await fetchWithTimeout(
        target,
        {
          method: 'POST',
          headers: headers,
          body: JSON.stringify(payload),
          redirect: 'follow'
        },
        28000
      );
      if (!resp.ok) throw new Error('HTTP ' + resp.status);
      const data = await resp.json();
      if (!data || data.ok === false) {
        throw new Error((data && data.error) || 'Error en la operación.');
      }
      return data;
    }

    function saveCacheSnapshot(res) {
      try {
        localStorage.setItem(CACHE_KEY, JSON.stringify({
          savedAt: Date.now(),
          items: res.items,
          source: res.source,
          triggerInfo: res.triggerInfo
        }));
      } catch (e) {}
    }

    function loadCacheSnapshot() {
      try {
        const raw = localStorage.getItem(CACHE_KEY);
        return raw ? JSON.parse(raw) : null;
      } catch (e) {
        return null;
      }
    }


    const state = {
      todayIso: getLocalTodayIso(),
      items: [],
      rates: SEED_DATA.rates,
      source: SEED_DATA.source,
      triggerEnabled: false,
      recipientEmails: [],
      view: 'month',         // 'month' | 'annual' | 'inventory'
      categoryFilter: 'ALL', // 'ALL' | 'POLIPASTO' | 'SILLA'
      statusFilter: 'all',   // 'all' | 'expired' | 'critical' | 'warning' | 'valid'
      searchQuery: '',
      showMaint: false,
      currentYear: 2026,
      currentMonth: 11,      // 0-indexed (11 = Diciembre)
      selectedDateIso: null,
      selectedEquipmentId: null
    };

    function getLocalTodayIso() {
      const now = new Date();
      const yyyy = now.getFullYear();
      const mm = String(now.getMonth() + 1).padStart(2, '0');
      const dd = String(now.getDate()).padStart(2, '0');
      return yyyy + '-' + mm + '-' + dd;
    }

    function isoToUtcMs(iso) {
      const p = iso.split('-');
      return Date.UTC(parseInt(p[0], 10), parseInt(p[1], 10) - 1, parseInt(p[2], 10), 12, 0, 0);
    }

    function formatIsoEs(iso) {
      if (!iso) return '—';
      const p = iso.split('-');
      if (p.length !== 3) return iso;
      return p[2] + '/' + p[1] + '/' + p[0];
    }

    function formatIsoLongEs(iso) {
      if (!iso) return 'Sin fecha';
      const p = iso.split('-');
      const d = parseInt(p[2], 10);
      const m = MONTHS_ES[parseInt(p[1], 10) - 1] || '';
      return d + ' de ' + m + ' de ' + p[0];
    }

    function escapeHtml(val) {
      return String(val === null || val === undefined ? '' : val)
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');
    }

    function computeLocalEnrichment(rawItems, todayIso) {
      const todayMs = isoToUtcMs(todayIso);
      return rawItems.map(function (raw) {
        const item = Object.assign({}, raw);
        if (item.isOutOfService) {
          item.daysRemaining = null;
          item.status = 'out_of_service';
          item.statusLabel = 'Fuera de servicio';
          return item;
        }
        if (!item.expirationDate || String(item.certifiedFlag).toUpperCase() === 'NO') {
          item.daysRemaining = null;
          item.status = 'missing';
          item.statusLabel = 'Sin certificado';
          return item;
        }
        const diff = Math.round((isoToUtcMs(item.expirationDate) - todayMs) / 86400000);
        item.daysRemaining = diff;
        if (diff < 0) {
          item.status = 'expired';
          item.statusLabel = 'Vencido';
        } else if (diff <= 15) {
          item.status = 'critical';
          item.statusLabel = 'Alerta ≤ 15 días';
        } else if (diff <= 30) {
          item.status = 'warning';
          item.statusLabel = 'Próximo 16–30 días';
        } else {
          item.status = 'valid';
          item.statusLabel = 'Vigente';
        }
        return item;
      });
    }

    function daysCountdownText(item) {
      if (item.isOutOfService) return 'Fuera de servicio (F/S)';
      if (item.daysRemaining === null || item.daysRemaining === undefined) return 'Sin fecha registrada';
      if (item.daysRemaining < 0) {
        const abs = Math.abs(item.daysRemaining);
        return 'Vencido hace ' + abs + (abs === 1 ? ' día' : ' días');
      }
      if (item.daysRemaining === 0) return 'Vence hoy';
      if (item.daysRemaining === 1) return 'Vence mañana';
      return 'Vence en ' + item.daysRemaining + ' días';
    }

    function getFilteredItems() {
      const q = state.searchQuery.trim().toLowerCase();
      return state.items.filter(function (it) {
        if (state.categoryFilter !== 'ALL' && it.category !== state.categoryFilter) {
          return false;
        }
        if (state.statusFilter !== 'all') {
          if (state.statusFilter === 'expired') {
            if (it.status !== 'expired' && it.status !== 'missing') return false;
          } else if (it.status !== state.statusFilter) {
            return false;
          }
        }
        if (q) {
          const hay = [
            it.name,
            it.equipmentNumber,
            it.brand,
            it.model,
            it.serial,
            it.certificateCode,
            it.categoryLabel
          ].join(' ').toLowerCase();
          if (hay.indexOf(q) === -1) return false;
        }
        return true;
      });
    }

    function updateMetricsAndCounts() {
      let active = 0, fs = 0, expired = 0, critical = 0, warning = 0, valid = 0;
      let countAll = state.items.length, countPoli = 0, countSilla = 0;

      state.items.forEach(function (it) {
        if (it.category === 'SILLA') countSilla++;
        else countPoli++;

        if (it.status === 'out_of_service') {
          fs++;
        } else {
          active++;
          if (it.status === 'expired' || it.status === 'missing') expired++;
          else if (it.status === 'critical') critical++;
          else if (it.status === 'warning') warning++;
          else valid++;
        }
      });

      document.getElementById('metricActiveCount').textContent = String(active);
      document.getElementById('metricFsNote').textContent = '+ ' + fs + ' fuera de servicio (F/S)';
      document.getElementById('metricExpiredCount').textContent = String(expired);
      document.getElementById('metricCriticalCount').textContent = String(critical);
      document.getElementById('metricWarningCount').textContent = String(warning);
      document.getElementById('metricValidCount').textContent = String(valid);

      document.getElementById('countCatAll').textContent = String(countAll);
      document.getElementById('countCatPolipasto').textContent = String(countPoli);
      document.getElementById('countCatSilla').textContent = String(countSilla);

      document.querySelectorAll('.metric-cell').forEach(function (btn) {
        btn.classList.toggle('is-active', btn.getAttribute('data-status') === state.statusFilter);
      });

      const statusNames = {
        all: 'Mostrando todos los estados',
        expired: 'Filtro activo: Certificados vencidos',
        critical: 'Filtro activo: Alerta roja (≤ 15 días)',
        warning: 'Filtro activo: Próximos (16–30 días)',
        valid: 'Filtro activo: Certificados vigentes'
      };
      document.getElementById('activeFilterIndicator').textContent =
        statusNames[state.statusFilter] || statusNames.all;
    }

    function parseEmailsInput(raw) {
      if (!raw) return [];
      return String(raw)
        .split(/[,;\s]+/)
        .map(function (s) { return s.trim().toLowerCase(); })
        .filter(Boolean);
    }

    function isValidEmail(email) {
      return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email);
    }

    function syncTriggerCacheSnapshot() {
      saveCacheSnapshot({
        items: state.items,
        source: state.source,
        triggerInfo: {
          enabled: state.triggerEnabled,
          recipientList: state.recipientEmails.slice(),
          recipientEmail: state.recipientEmails.join(', ')
        }
      });
    }

    function persistRecipientsToCloud(toastMsg) {
      syncTriggerCacheSnapshot();
      apiPost({
        action: 'saveRecipientEmails',
        recipientEmails: state.recipientEmails.slice()
      })
        .then(function (res) {
          if (res && res.triggerInfo) {
            state.triggerEnabled = !!res.triggerInfo.enabled;
            state.recipientEmails = Array.isArray(res.triggerInfo.recipientList)
              ? res.triggerInfo.recipientList.slice()
              : parseEmailsInput(res.triggerInfo.recipientEmail || '');
            syncTriggerCacheSnapshot();
            renderRecipientsUi();
          }
          if (toastMsg) showToast(toastMsg);
        })
        .catch(function (err) {
          showToast('Error al guardar destinatarios: ' + (err && err.message ? err.message : err));
        });
    }

    function addEmailsFromInput(autoPersist) {
      const input = document.getElementById('alertEmailInput');
      const candidates = parseEmailsInput(input.value);
      if (!candidates.length) return true;

      let added = false;
      for (let i = 0; i < candidates.length; i++) {
        if (!isValidEmail(candidates[i])) {
          showToast('Formato de correo no válido: ' + candidates[i]);
          return false;
        }
        if (state.recipientEmails.indexOf(candidates[i]) === -1) {
          state.recipientEmails.push(candidates[i]);
          added = true;
        }
      }
      input.value = '';
      renderRecipientsUi();
      if (added && autoPersist !== false) {
        persistRecipientsToCloud('Correo destinatario guardado.');
      } else if (added) {
        syncTriggerCacheSnapshot();
      }
      return true;
    }

    function renderRecipientsUi() {
      const listEl = document.getElementById('recipientChipsList');
      if (!state.recipientEmails.length) {
        listEl.innerHTML =
          '<span class="recipient-empty-hint">Sin destinatarios aún. Agrega uno o varios correos abajo para recibir las alertas a las 8:00 a. m.</span>';
      } else {
        listEl.innerHTML = state.recipientEmails
          .map(function (email) {
            return (
              '<span class="recipient-chip">' +
              '<span>' + escapeHtml(email) + '</span>' +
              '<button type="button" class="recipient-chip-remove" data-remove-email="' +
              escapeHtml(email) +
              '" aria-label="Quitar ' + escapeHtml(email) + '">×</button>' +
              '</span>'
            );
          })
          .join('');
      }

      const badge = document.getElementById('triggerStatusBadge');
      const dot = document.getElementById('triggerStatusDot');
      const label = document.getElementById('triggerStatusLabel');
      const saveBtn = document.getElementById('saveDailyTriggerBtn');
      const disableBtn = document.getElementById('disableDailyTriggerBtn');

      if (state.triggerEnabled) {
        badge.className = 'status-pill pill-valid';
        dot.className = 'status-dot dot-valid';
        label.textContent = 'Envío diario 8:00 a. m.: Activo (' + state.recipientEmails.length + ')';
        saveBtn.textContent = 'Guardar correos';
        disableBtn.hidden = false;
      } else {
        badge.className = 'status-pill pill-out_of_service';
        dot.className = 'status-dot dot-fs';
        label.textContent = 'Envío diario 8:00 a. m.: Inactivo';
        saveBtn.textContent = 'Activar envío diario';
        disableBtn.hidden = true;
      }
    }

    function populateMonthSelect() {
      const select = document.getElementById('monthJumpSelect');
      const monthsSet = {};
      const todayParts = state.todayIso.split('-');
      const baseYear = parseInt(todayParts[0], 10);

      for (let m = -2; m <= 14; m++) {
        const dt = new Date(baseYear, parseInt(todayParts[1], 10) - 1 + m, 1);
        const key = dt.getFullYear() + '-' + String(dt.getMonth() + 1).padStart(2, '0');
        monthsSet[key] = { year: dt.getFullYear(), month: dt.getMonth() };
      }

      state.items.forEach(function (it) {
        if (it.expirationDate) {
          const ym = it.expirationDate.slice(0, 7);
          const p = ym.split('-');
          monthsSet[ym] = { year: parseInt(p[0], 10), month: parseInt(p[1], 10) - 1 };
        }
      });

      const keys = Object.keys(monthsSet).sort();
      const currentKey = state.currentYear + '-' + String(state.currentMonth + 1).padStart(2, '0');

      select.innerHTML = keys
        .map(function (k) {
          const obj = monthsSet[k];
          const count = state.items.filter(function (it) {
            return it.expirationDate && it.expirationDate.slice(0, 7) === k;
          }).length;
          const label =
            MONTHS_ES[obj.month].charAt(0).toUpperCase() +
            MONTHS_ES[obj.month].slice(1) +
            ' ' +
            obj.year +
            (count ? ' (' + count + ')' : '');
          return (
            '<option value="' +
            k +
            '"' +
            (k === currentKey ? ' selected' : '') +
            '>' +
            escapeHtml(label) +
            '</option>'
          );
        })
        .join('');
    }

    function buildEventsByDate(filteredItems) {
      const map = {};
      filteredItems.forEach(function (it) {
        if (it.expirationDate) {
          if (!map[it.expirationDate]) map[it.expirationDate] = [];
          map[it.expirationDate].push({ type: 'CERT', item: it });
        }
        if (state.showMaint && it.nextMaintenanceDate) {
          if (!map[it.nextMaintenanceDate]) map[it.nextMaintenanceDate] = [];
          map[it.nextMaintenanceDate].push({ type: 'MAINT', item: it });
        }
      });
      return map;
    }

    function renderMonthView(filteredItems) {
      const year = state.currentYear;
      const month = state.currentMonth;
      const monthTitle = MONTHS_ES[month] + ' ' + year;
      document.getElementById('monthHeading').textContent = monthTitle;

      const ymPrefix = year + '-' + String(month + 1).padStart(2, '0');
      const monthRenewals = filteredItems.filter(function (it) {
        return it.expirationDate && it.expirationDate.slice(0, 7) === ymPrefix;
      });

      const badge = document.getElementById('monthSummaryBadge');
      badge.textContent =
        monthRenewals.length === 0
          ? 'Sin vencimientos este mes'
          : monthRenewals.length === 1
          ? '1 renovación este mes'
          : monthRenewals.length + ' renovaciones este mes';

      const eventsMap = buildEventsByDate(filteredItems);
      const firstDay = new Date(year, month, 1);
      // Convertir Domingo=0..Sábado=6 a Lunes=0..Domingo=6
      const startWeekday = (firstDay.getDay() + 6) % 7;
      const daysInMonth = new Date(year, month + 1, 0).getDate();
      const prevMonthDays = new Date(year, month, 0).getDate();

      const totalCells = Math.ceil((startWeekday + daysInMonth) / 7) * 7;
      const cellsHtml = [];

      for (let idx = 0; idx < totalCells; idx++) {
        let cellYear = year;
        let cellMonth = month;
        let dayNum = 0;
        let isOutside = false;

        if (idx < startWeekday) {
          isOutside = true;
          dayNum = prevMonthDays - startWeekday + idx + 1;
          const prevDt = new Date(year, month - 1, dayNum);
          cellYear = prevDt.getFullYear();
          cellMonth = prevDt.getMonth();
        } else if (idx >= startWeekday + daysInMonth) {
          isOutside = true;
          dayNum = idx - (startWeekday + daysInMonth) + 1;
          const nextDt = new Date(year, month + 1, dayNum);
          cellYear = nextDt.getFullYear();
          cellMonth = nextDt.getMonth();
        } else {
          dayNum = idx - startWeekday + 1;
        }

        const iso =
          cellYear +
          '-' +
          String(cellMonth + 1).padStart(2, '0') +
          '-' +
          String(dayNum).padStart(2, '0');

        const dayEvents = eventsMap[iso] || [];
        const isToday = iso === state.todayIso;
        const isSelected = iso === state.selectedDateIso;

        const classes = ['day-cell'];
        if (isOutside) classes.push('is-outside');
        if (isToday) classes.push('is-today');
        if (isSelected) classes.push('is-selected');

        const visibleEvents = dayEvents.slice(0, 3);
        const hiddenCount = dayEvents.length - visibleEvents.length;

        const chipsHtml = visibleEvents
          .map(function (ev) {
            const it = ev.item;
            const chipClass =
              ev.type === 'MAINT'
                ? 'chip-maint'
                : 'chip-' + (it.status === 'missing' ? 'expired' : it.status);
            const dotClass =
              ev.type === 'MAINT'
                ? 'dot-maint'
                : 'dot-' + (it.status === 'missing' ? 'expired' : it.status);
            const prefix = ev.type === 'MAINT' ? 'Mntto: ' : '';
            const shortLabel = prefix + shortenEquipmentName(it.name);

            return (
              '<button type="button" class="event-chip ' +
              chipClass +
              '" data-eq-id="' +
              escapeHtml(it.id) +
              '" data-date-iso="' +
              iso +
              '" title="' +
              escapeHtml(it.name + ' · ' + (ev.type === 'MAINT' ? 'Mntto. Prev.' : 'Vence: ' + formatIsoEs(it.expirationDate))) +
              '">' +
              '<span class="status-dot ' +
              dotClass +
              '" aria-hidden="true"></span>' +
              '<span class="event-chip-text">' +
              escapeHtml(shortLabel) +
              '</span>' +
              '</button>'
            );
          })
          .join('');

        cellsHtml.push(
          '<div class="' +
            classes.join(' ') +
            '" data-day-iso="' +
            iso +
            '" role="gridcell" tabindex="0" aria-label="' +
            escapeHtml(formatIsoLongEs(iso) + (dayEvents.length ? ', ' + dayEvents.length + ' eventos' : '')) +
            '">' +
            '<div class="day-top">' +
            '<span class="day-number tabular">' +
            dayNum +
            '</span>' +
            (dayEvents.length > 1
              ? '<span class="day-count-pill tabular">' + dayEvents.length + '</span>'
              : '') +
            '</div>' +
            chipsHtml +
            (hiddenCount > 0
              ? '<span class="more-events-pill tabular">+' + hiddenCount + ' más</span>'
              : '') +
            '</div>'
        );
      }

      document.getElementById('calendarDaysGrid').innerHTML = cellsHtml.join('');
    }

    function shortenEquipmentName(name) {
      return String(name || '')
        .replace(/^POLIPASTOS?\s+/i, 'Polip. ')
        .replace(/^POLIPA\s+/i, 'Polip. ')
        .replace(/^SILLA DE ACCESO A\s+/i, 'Silla ')
        .replace(/^SILLA\s+/i, 'Silla ');
    }

    function renderAnnualView(filteredItems) {
      const todayParts = state.todayIso.split('-');
      // Iniciar 1 mes antes de hoy para incluir vencidos recientes (ej. Nov 2026)
      const startDt = new Date(parseInt(todayParts[0], 10), parseInt(todayParts[1], 10) - 2, 1);
      const cards = [];

      for (let i = 0; i < 12; i++) {
        const dt = new Date(startDt.getFullYear(), startDt.getMonth() + i, 1);
        const y = dt.getFullYear();
        const m = dt.getMonth();
        const ym = y + '-' + String(m + 1).padStart(2, '0');

        const monthItems = filteredItems.filter(function (it) {
          return it.expirationDate && it.expirationDate.slice(0, 7) === ym;
        });

        const hasUrgent = monthItems.some(function (it) {
          return it.status === 'expired' || it.status === 'critical' || it.status === 'warning';
        });

        const previewRows = monthItems.slice(0, 4).map(function (it) {
          const dotClass = 'dot-' + (it.status === 'missing' ? 'expired' : it.status);
          return (
            '<div style="display:flex;align-items:center;justify-content:space-between;gap:6px;">' +
            '<span style="display:inline-flex;align-items:center;gap:6px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">' +
            '<span class="status-dot ' +
            dotClass +
            '"></span>' +
            escapeHtml(shortenEquipmentName(it.name)) +
            '</span>' +
            '<span class="tabular" style="color:var(--ink-muted);flex-shrink:0;">Día ' +
            it.expirationDate.slice(8, 10) +
            '</span>' +
            '</div>'
          );
        });

        if (monthItems.length > 4) {
          previewRows.push(
            '<div style="color:var(--polar-blue);font-weight:500;">+ ' +
              (monthItems.length - 4) +
              ' equipos adicionales</div>'
          );
        }

        cards.push(
          '<button type="button" class="month-mini-card' +
            (hasUrgent ? ' has-urgent' : '') +
            '" data-jump-ym="' +
            ym +
            '">' +
            '<div class="month-mini-top">' +
            '<span class="month-mini-name">' +
            escapeHtml(MONTHS_ES[m] + ' ' + y) +
            '</span>' +
            '<span class="month-mini-total tabular">' +
            monthItems.length +
            '</span>' +
            '</div>' +
            '<div class="month-mini-list">' +
            (previewRows.length
              ? previewRows.join('')
              : '<span style="color:var(--ink-muted);">Sin vencimientos programados</span>') +
            '</div>' +
            '</button>'
        );
      }

      document.getElementById('annualGrid').innerHTML = cards.join('');
    }

    function renderInventoryView(filteredItems) {
      const tbody = document.getElementById('inventoryTableBody');
      if (!filteredItems.length) {
        tbody.innerHTML =
          '<tr><td colspan="7"><div class="empty-state">No hay equipos que coincidan con los filtros seleccionados.</div></td></tr>';
        return;
      }

      const sorted = filteredItems.slice().sort(function (a, b) {
        if (a.isOutOfService !== b.isOutOfService) return a.isOutOfService ? 1 : -1;
        return (a.daysRemaining ?? 99999) - (b.daysRemaining ?? 99999);
      });

      tbody.innerHTML = sorted
        .map(function (it) {
          const dotClass =
            it.status === 'out_of_service' || it.status === 'missing'
              ? 'dot-fs'
              : 'dot-' + it.status;
          const isSel = it.id === state.selectedEquipmentId;

          return (
            '<tr data-row-eq-id="' +
            escapeHtml(it.id) +
            '"' +
            (isSel ? ' class="is-selected"' : '') +
            '>' +
            '<td>' +
            '<div style="font-weight:500;">' +
            escapeHtml(it.name) +
            '</div>' +
            '<div class="tabular" style="font-size:11.5px;color:var(--ink-muted);">SAP: ' +
            escapeHtml(it.equipmentNumber) +
            ' · ' +
            escapeHtml(it.brand) +
            ' ' +
            escapeHtml(it.model) +
            '</div>' +
            '</td>' +
            '<td>' +
            escapeHtml(it.categoryLabel) +
            '</td>' +
            '<td class="tabular">' +
            escapeHtml(it.certificateCode) +
            '</td>' +
            '<td class="tabular">' +
            escapeHtml(formatIsoEs(it.expirationDate)) +
            '</td>' +
            '<td>' +
            '<span class="status-pill pill-' +
            escapeHtml(it.status) +
            '">' +
            '<span class="status-dot ' +
            dotClass +
            '"></span>' +
            escapeHtml(daysCountdownText(it)) +
            '</span>' +
            '</td>' +
            '<td class="tabular">' +
            escapeHtml(it.capacity) +
            '</td>' +
            '<td>' +
            escapeHtml(it.validityPeriod) +
            '</td>' +
            '</tr>'
          );
        })
        .join('');
    }

    function buildGoogleCalendarTemplateUrl(item) {
      if (!item.expirationDate) return '#';
      const ymd = item.expirationDate.replace(/-/g, '');
      const parts = item.expirationDate.split('-');
      const nextDay = new Date(
        Date.UTC(parseInt(parts[0], 10), parseInt(parts[1], 10) - 1, parseInt(parts[2], 10) + 1)
      );
      const ymdEnd = nextDay.toISOString().slice(0, 10).replace(/-/g, '');

      const title = encodeURIComponent(
        'Renovar Certificado · ' +
          item.name +
          (item.equipmentNumber !== 'S/N' ? ' (' + item.equipmentNumber + ')' : '')
      );
      const details = encodeURIComponent(
        'Control de Certificaciones · Empresas Polar\n' +
          'Categoría: ' + item.categoryLabel + '\n' +
          'Equipo SAP: ' + item.equipmentNumber + '\n' +
          'Marca / Modelo: ' + item.brand + ' / ' + item.model + '\n' +
          'Serial: ' + item.serial + '\n' +
          'Código Certificado: ' + item.certificateCode + '\n' +
          'Capacidad: ' + item.capacity
      );
      return (
        'https://calendar.google.com/calendar/render?action=TEMPLATE&text=' +
        title +
        '&dates=' +
        ymd +
        '/' +
        ymdEnd +
        '&details=' +
        details
      );
    }

    function renderInspectorPanel(filteredItems) {
      const panel = document.getElementById('inspectorPanel');

      // Modo 1: Ficha detallada cuando hay un equipo seleccionado
      if (state.selectedEquipmentId) {
        const eq = state.items.find(function (x) {
          return x.id === state.selectedEquipmentId;
        });
        if (eq) {
          const dotClass =
            eq.status === 'out_of_service' || eq.status === 'missing'
              ? 'dot-fs'
              : 'dot-' + eq.status;

          panel.innerHTML =
            '<div class="detail-header">' +
            '<button type="button" id="closeDetailBtn" class="back-link">' +
            '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><line x1="19" y1="12" x2="5" y2="12"></line><polyline points="12 19 5 12 12 5"></polyline></svg>' +
            'Volver a próximas renovaciones' +
            '</button>' +
            '<div style="display:flex;align-items:center;justify-content:space-between;gap:8px;flex-wrap:wrap;">' +
            '<span class="renewal-category-tag">' +
            escapeHtml(eq.categoryLabel) +
            '</span>' +
            '<span class="status-pill pill-' +
            escapeHtml(eq.status) +
            '">' +
            '<span class="status-dot ' +
            dotClass +
            '"></span>' +
            escapeHtml(daysCountdownText(eq)) +
            '</span>' +
            '</div>' +
            '<h3 class="detail-title">' +
            escapeHtml(eq.name) +
            '</h3>' +
            '</div>' +
            (eq.note
              ? '<div class="note-banner"><strong>Nota en Excel:</strong> ' +
                escapeHtml(eq.note) +
                '</div>'
              : '') +
            '<div class="spec-grid tabular">' +
            '<div class="spec-box"><div class="spec-label">Nro. de Equipo SAP</div><div class="spec-value">' +
            escapeHtml(eq.equipmentNumber) +
            '</div></div>' +
            '<div class="spec-box"><div class="spec-label">Código Certificado</div><div class="spec-value">' +
            escapeHtml(eq.certificateCode) +
            '</div></div>' +
            '<div class="spec-box"><div class="spec-label">Vencimiento</div><div class="spec-value">' +
            escapeHtml(formatIsoEs(eq.expirationDate)) +
            '</div></div>' +
            '<div class="spec-box"><div class="spec-label">Capacidad / Vigencia</div><div class="spec-value">' +
            escapeHtml(eq.capacity + ' · ' + eq.validityPeriod) +
            '</div></div>' +
            '<div class="spec-box"><div class="spec-label">Marca y Modelo</div><div class="spec-value">' +
            escapeHtml(eq.brand + ' · ' + eq.model) +
            '</div></div>' +
            '<div class="spec-box"><div class="spec-label">Serial</div><div class="spec-value">' +
            escapeHtml(eq.serial) +
            '</div></div>' +
            '<div class="spec-box"><div class="spec-label">Carta / Informe</div><div class="spec-value">Carta: ' +
            escapeHtml(eq.hasLetter) +
            ' · Informe: ' +
            escapeHtml(eq.hasReport) +
            '</div></div>' +
            '<div class="spec-box"><div class="spec-label">Último / Próx. Mntto.</div><div class="spec-value">' +
            escapeHtml(formatIsoEs(eq.lastMaintenanceDate) + ' → ' + formatIsoEs(eq.nextMaintenanceDate)) +
            '</div></div>' +
            (eq.certScheduleText
              ? '<div class="spec-box full-span"><div class="spec-label">Cronograma de certificación en hoja</div><div class="spec-value">' +
                escapeHtml(eq.certScheduleText) +
                '</div></div>'
              : '') +
            '</div>' +
            (!eq.isOutOfService && eq.expirationDate
              ? '<div class="reminder-card">' +
                '<h3>Recordatorio de renovación</h3>' +
                '<div class="inline-input-row">' +
                '<select id="singleLeadDaysSelect" class="select-field" style="flex:1;" aria-label="Días de anticipación">' +
                '<option value="15" selected>Avisar 15 días antes</option>' +
                '<option value="30">Avisar 30 días antes</option>' +
                '<option value="7">Avisar 7 días antes</option>' +
                '</select>' +
                '<button type="button" id="createSingleReminderBtn" class="btn btn-primary btn-compact" data-eq-id="' +
                escapeHtml(eq.id) +
                '">Agendar alerta</button>' +
                '</div>' +
                '<a class="btn btn-subtle btn-compact" href="' +
                buildGoogleCalendarTemplateUrl(eq) +
                '" target="_blank" rel="noopener noreferrer">Abrir evento directo en Google Calendar</a>' +
                '</div>'
              : '') +
            '<button type="button" class="btn btn-ghost btn-compact" id="detailDownloadExcelBtn">Descargar archivo Excel (.xlsx)</button>';

          const closeBtn = document.getElementById('closeDetailBtn');
          if (closeBtn) {
            closeBtn.addEventListener('click', function () {
              state.selectedEquipmentId = null;
              renderInspectorPanel(getFilteredItems());
            });
          }

          const dlDetailBtn = document.getElementById('detailDownloadExcelBtn');
          if (dlDetailBtn) {
            dlDetailBtn.addEventListener('click', function () {
              handleExcelDownload();
            });
          }

          const remBtn = document.getElementById('createSingleReminderBtn');
          if (remBtn) {
            remBtn.addEventListener('click', function () {
              handleSingleReminder(eq);
            });
          }
          return;
        }
      }

      // Modo 2: Eventos del día seleccionado (si aplica) + Próximas Renovaciones Prioritarias
      let dayBlockHtml = '';
      if (state.selectedDateIso) {
        const dayMatches = filteredItems.filter(function (it) {
          return (
            it.expirationDate === state.selectedDateIso ||
            (state.showMaint && it.nextMaintenanceDate === state.selectedDateIso)
          );
        });

        dayBlockHtml =
          '<div style="padding-bottom:14px;border-bottom:1px solid var(--polar-border-soft);">' +
          '<div class="inspector-section-title">' +
          '<span>' +
          escapeHtml(formatIsoLongEs(state.selectedDateIso)) +
          '</span>' +
          '<button type="button" id="clearDaySelectionBtn" class="back-link" style="font-size:11.5px;">Cerrar día</button>' +
          '</div>' +
          (dayMatches.length
            ? '<div class="renewal-list">' +
              dayMatches.map(renderRenewalCardHtml).join('') +
              '</div>'
            : '<p style="margin:0;font-size:12.5px;color:var(--ink-muted);">No hay vencimientos registrados en esta fecha.</p>') +
          '</div>';
      }

      const priorityItems = filteredItems
        .filter(function (it) {
          return !it.isOutOfService && it.expirationDate;
        })
        .sort(function (a, b) {
          return (a.daysRemaining ?? 99999) - (b.daysRemaining ?? 99999);
        })
        .slice(0, 10);

      panel.innerHTML =
        dayBlockHtml +
        '<div>' +
        '<h3 class="inspector-section-title">' +
        '<span>Próximas renovaciones</span>' +
        '<span class="month-badge tabular">' +
        priorityItems.length +
        ' prioritarias</span>' +
        '</h3>' +
        (priorityItems.length
          ? '<div class="renewal-list">' +
            priorityItems.map(renderRenewalCardHtml).join('') +
            '</div>'
          : '<div class="empty-state">No hay renovaciones pendientes para este filtro.</div>') +
        '</div>';

      const clearDayBtn = document.getElementById('clearDaySelectionBtn');
      if (clearDayBtn) {
        clearDayBtn.addEventListener('click', function () {
          state.selectedDateIso = null;
          renderAll();
        });
      }
    }

    function renderRenewalCardHtml(it) {
      const dotClass = 'dot-' + (it.status === 'missing' ? 'expired' : it.status);
      return (
        '<button type="button" class="renewal-item" data-inspect-id="' +
        escapeHtml(it.id) +
        '">' +
        '<div class="renewal-item-top">' +
        '<span class="renewal-category-tag">' +
        escapeHtml(it.categoryLabel) +
        '</span>' +
        '<span class="status-pill pill-' +
        escapeHtml(it.status) +
        ' tabular" style="padding:2px 9px;font-size:11px;">' +
        '<span class="status-dot ' +
        dotClass +
        '"></span>' +
        escapeHtml(daysCountdownText(it)) +
        '</span>' +
        '</div>' +
        '<div class="renewal-name">' +
        escapeHtml(it.name) +
        '</div>' +
        '<div class="renewal-meta tabular">' +
        '<span>SAP: ' +
        escapeHtml(it.equipmentNumber) +
        ' · ' +
        escapeHtml(it.certificateCode) +
        '</span>' +
        '<span>' +
        escapeHtml(formatIsoEs(it.expirationDate)) +
        '</span>' +
        '</div>' +
        '</button>'
      );
    }

    function renderAll() {
      updateMetricsAndCounts();
      populateMonthSelect();

      const filtered = getFilteredItems();
      const monthContainer = document.getElementById('monthViewContainer');
      const annualContainer = document.getElementById('annualViewContainer');
      const invContainer = document.getElementById('inventoryViewContainer');
      const calHeader = document.getElementById('calendarHeaderBar');

      monthContainer.hidden = state.view !== 'month';
      annualContainer.hidden = state.view !== 'annual';
      invContainer.hidden = state.view !== 'inventory';
      calHeader.hidden = state.view !== 'month';

      if (state.view === 'month') {
        renderMonthView(filtered);
      } else if (state.view === 'annual') {
        renderAnnualView(filtered);
      } else {
        renderInventoryView(filtered);
      }

      renderInspectorPanel(filtered);
    }

    function jumpToDateIso(iso) {
      if (!iso) return;
      const p = iso.split('-');
      state.currentYear = parseInt(p[0], 10);
      state.currentMonth = parseInt(p[1], 10) - 1;
      state.selectedDateIso = iso;
    }

    // ---------- Carga y descarga del archivo Excel ----------
    const MAX_EXCEL_BYTES = 10 * 1024 * 1024;
    let localUploadedBlob = null;
    let localUploadedName = 'CERTIFICACIONES ACTUALIZADAS 2026 .xlsx';

    function readFileAsBase64(file) {
      return new Promise(function (resolve, reject) {
        const reader = new FileReader();
        reader.onload = function () {
          const result = String(reader.result || '');
          const commaIdx = result.indexOf(',');
          resolve(commaIdx >= 0 ? result.slice(commaIdx + 1) : result);
        };
        reader.onerror = function () {
          reject(new Error('No se pudo leer el archivo seleccionado.'));
        };
        reader.readAsDataURL(file);
      });
    }

    async function extractXlsxXmlEntriesBrowser(arrayBuffer) {
      const bytes = new Uint8Array(arrayBuffer);
      const view = new DataView(arrayBuffer);
      let eocdOffset = -1;
      for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 65557); i--) {
        if (view.getUint32(i, true) === 0x06054b50) {
          eocdOffset = i;
          break;
        }
      }
      if (eocdOffset === -1) throw new Error('Archivo .xlsx inválido.');

      const totalEntries = view.getUint16(eocdOffset + 10, true);
      const cdOffset = view.getUint32(eocdOffset + 16, true);
      const decoder = new TextDecoder('utf-8');
      const out = {};
      let ptr = cdOffset;

      for (let e = 0; e < totalEntries; e++) {
        if (view.getUint32(ptr, true) !== 0x02014b50) break;
        const method = view.getUint16(ptr + 10, true);
        const compSize = view.getUint32(ptr + 20, true);
        const nameLen = view.getUint16(ptr + 28, true);
        const extraLen = view.getUint16(ptr + 30, true);
        const commLen = view.getUint16(ptr + 32, true);
        const localHdrOffset = view.getUint32(ptr + 42, true);
        const name = decoder.decode(bytes.subarray(ptr + 46, ptr + 46 + nameLen));
        ptr += 46 + nameLen + extraLen + commLen;

        if (
          name === 'xl/sharedStrings.xml' ||
          name === 'xl/worksheets/sheet1.xml' ||
          name === 'xl/comments1.xml'
        ) {
          const lfNameLen = view.getUint16(localHdrOffset + 26, true);
          const lfExtraLen = view.getUint16(localHdrOffset + 28, true);
          const dataStart = localHdrOffset + 30 + lfNameLen + lfExtraLen;
          const compSlice = bytes.subarray(dataStart, dataStart + compSize);

          if (method === 0) {
            out[name] = decoder.decode(compSlice);
          } else if (method === 8 && typeof DecompressionStream !== 'undefined') {
            const ds = new DecompressionStream('deflate-raw');
            const writer = ds.writable.getWriter();
            writer.write(compSlice);
            writer.close();
            const ab = await new Response(ds.readable).arrayBuffer();
            out[name] = decoder.decode(ab);
          }
        }
      }
      return out;
    }

    function normalizeClientExcelDate(raw) {
      if (raw === null || raw === undefined) return null;
      const str = String(raw).trim();
      if (!str || str.toUpperCase() === 'F/S') return null;
      if (/^\d{5}(\.\d+)?$/.test(str)) {
        const serial = Math.floor(parseFloat(str));
        if (serial > 30000 && serial < 70000) {
          const ms = Math.round((serial - 25569) * 86400 * 1000) + 12 * 3600 * 1000;
          return new Date(ms).toISOString().slice(0, 10);
        }
      }
      const isoM = /^(\d{4})-(\d{2})-(\d{2})/.exec(str);
      if (isoM) return isoM[1] + '-' + isoM[2] + '-' + isoM[3];
      const dmyM = /(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})/.exec(str);
      if (dmyM) {
        return dmyM[3] + '-' + String(dmyM[2]).padStart(2, '0') + '-' + String(dmyM[1]).padStart(2, '0');
      }
      return null;
    }

    async function parseXlsxInBrowser(file) {
      const ab = await file.arrayBuffer();
      const xmlMap = await extractXlsxXmlEntriesBrowser(ab);
      if (!xmlMap['xl/worksheets/sheet1.xml']) {
        throw new Error('No se encontró la hoja principal dentro del archivo Excel.');
      }
      const parser = new DOMParser();
      const sharedStrings = [];
      if (xmlMap['xl/sharedStrings.xml']) {
        const ssDoc = parser.parseFromString(xmlMap['xl/sharedStrings.xml'], 'application/xml');
        const siNodes = ssDoc.getElementsByTagName('si');
        for (let i = 0; i < siNodes.length; i++) {
          const tNodes = siNodes[i].getElementsByTagName('t');
          let txt = '';
          for (let j = 0; j < tNodes.length; j++) txt += tNodes[j].textContent || '';
          sharedStrings.push(txt);
        }
      }

      const commentsByRef = {};
      if (xmlMap['xl/comments1.xml']) {
        const cDoc = parser.parseFromString(xmlMap['xl/comments1.xml'], 'application/xml');
        const cNodes = cDoc.getElementsByTagName('comment');
        for (let i = 0; i < cNodes.length; i++) {
          const ref = cNodes[i].getAttribute('ref');
          if (!ref) continue;
          const tNodes = cNodes[i].getElementsByTagName('t');
          let txt = '';
          for (let j = 0; j < tNodes.length; j++) txt += tNodes[j].textContent || '';
          commentsByRef[ref] = txt.replace(/\s+/g, ' ').trim();
        }
      }

      const sheetDoc = parser.parseFromString(xmlMap['xl/worksheets/sheet1.xml'], 'application/xml');
      const rowNodes = sheetDoc.getElementsByTagName('row');
      let currentCategory = 'POLIPASTO';
      const items = [];

      for (let r = 0; r < rowNodes.length; r++) {
        const rowEl = rowNodes[r];
        const rowNumber = parseInt(rowEl.getAttribute('r') || String(r + 1), 10);
        const cNodes = rowEl.getElementsByTagName('c');
        const c = {};
        const notes = [];

        for (let k = 0; k < cNodes.length; k++) {
          const cellEl = cNodes[k];
          const ref = cellEl.getAttribute('r') || '';
          const col = ref.replace(/\d+/g, '');
          if (commentsByRef[ref]) notes.push(commentsByRef[ref]);
          const t = cellEl.getAttribute('t') || '';
          let val = '';
          if (t === 'inlineStr') {
            const tEl = cellEl.getElementsByTagName('t')[0];
            val = tEl ? tEl.textContent : '';
          } else {
            const vEl = cellEl.getElementsByTagName('v')[0];
            const rawV = vEl ? vEl.textContent : '';
            val = t === 's' && rawV !== '' ? (sharedStrings[parseInt(rawV, 10)] || '') : rawV;
          }
          if (val !== '') c[col] = String(val).trim();
        }

        const colA = (c.A || '').toUpperCase().trim();
        const colB = (c.B || '').trim();
        if (colA === 'POLIPASTOS') { currentCategory = 'POLIPASTO'; continue; }
        if (colA.indexOf('SILLAS ELEVA HOMBRE') === 0) { currentCategory = 'SILLA'; continue; }
        if (colA.indexOf('CERTIFICADOS') === 0 || colA === 'NRO DE EQUIPO' || !colB) continue;
        const upperB = colB.toUpperCase();
        if (upperB.indexOf('VENCIDOS') !== -1 || upperB.indexOf('FALTAN') !== -1 || upperB.indexOf('ALERTA') !== -1) continue;

        const isFS = [c.F, c.G, c.H, c.N].some(function (v) { return (v || '').toUpperCase() === 'F/S'; });
        const category = isFS ? (upperB.indexOf('SILLA') !== -1 || upperB.indexOf('ELEVA') !== -1 ? 'SILLA' : 'POLIPASTO') : currentCategory;

        items.push({
          id: 'EQ-R' + rowNumber + '-' + (c.A || rowNumber),
          rowNumber: rowNumber,
          equipmentNumber: c.A || 'S/N',
          name: colB.replace(/\s{2,}/g, ' '),
          category: category,
          categoryLabel: category === 'SILLA' ? 'Silla Eleva Hombre' : 'Polipasto',
          brand: c.C || '—',
          model: c.D || '—',
          serial: c.E || '—',
          certifiedFlag: c.F || (isFS ? 'F/S' : 'NO'),
          certificateCode: c.G || 'Sin código',
          expirationDate: isFS ? null : normalizeClientExcelDate(c.H),
          hasLetter: c.J || '—',
          lastMaintenanceDate: isFS ? null : normalizeClientExcelDate(c.K),
          nextMaintenanceDate: isFS ? null : normalizeClientExcelDate(c.L),
          hasPreventiveMaint: c.M || '—',
          hasReport: c.N || '—',
          validityPeriod: c.O || '—',
          capacity: c.P || '—',
          maintScheduleText: normalizeClientExcelDate(c.R) || c.R || '',
          certScheduleText: normalizeClientExcelDate(c.S) || c.S || '',
          note: notes.join(' · '),
          isOutOfService: isFS
        });
      }
      return items;
    }

    function handleExcelFileSelected(file) {
      if (!file) return;
      const lowerName = file.name.toLowerCase();
      if (!/\.xlsx$/.test(lowerName)) {
        showToast('Selecciona un archivo de Excel con extensión .xlsx');
        return;
      }
      if (file.size > MAX_EXCEL_BYTES) {
        showToast('El archivo supera el límite de 10 MB.');
        return;
      }

      const uploadBtn = document.getElementById('uploadExcelBtn');
      const syncLabel = document.getElementById('syncStatusText');
      uploadBtn.disabled = true;
      syncLabel.textContent = 'Guardando Excel en Supabase...';

      let parsedCache = [];
      // Actualización visual inmediata en el navegador mientras se guarda en Supabase
      parseXlsxInBrowser(file)
        .then(function (parsedItems) {
          if (!parsedItems.length) {
            throw new Error('El archivo seleccionado no contiene filas de equipos válidas.');
          }
          parsedCache = parsedItems;
          localUploadedBlob = file;
          localUploadedName = file.name;
          state.items = computeLocalEnrichment(parsedItems, state.todayIso);
          state.selectedEquipmentId = null;
          renderAll();
          return readFileAsBase64(file);
        })
        .then(function (base64) {
          return apiPost({
            action: 'uploadExcelFile',
            base64Data: base64,
            fileName: file.name,
            items: parsedCache
          });
        })
        .then(function (res) {
          uploadBtn.disabled = false;
          state.todayIso = res.todayIso || state.todayIso;
          state.items = computeLocalEnrichment(res.items || state.items, state.todayIso);
          state.source = res.source || state.source;
          syncLabel.textContent = 'Actualizado: ' + state.source.lastUpdated;
          saveCacheSnapshot(res);
          renderAll();
          showToast('Archivo Excel actualizado y guardado en la nube (' + state.items.length + ' equipos).');
        })
        .catch(function (err) {
          uploadBtn.disabled = false;
          syncLabel.textContent = 'Error al subir archivo';
          showToast('No se pudo actualizar el Excel: ' + (err && err.message ? err.message : err));
        });
    }

    function triggerBlobDownload(blob, fileName) {
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = url;
      link.download = fileName;
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      setTimeout(function () { URL.revokeObjectURL(url); }, 1500);
    }

    function triggerBase64Download(base64, fileName, mimeType) {
      const binary = atob(base64);
      const bytes = new Uint8Array(binary.length);
      for (let i = 0; i < binary.length; i++) {
        bytes[i] = binary.charCodeAt(i);
      }
      triggerBlobDownload(new Blob([bytes], { type: mimeType }), fileName);
    }

    function handleExcelDownload() {
      const btn = document.getElementById('downloadExcelBtn');
      btn.disabled = true;
      showToast('Descargando archivo Excel...');

      apiGet('getExcelFileForDownload')
        .then(function (res) {
          btn.disabled = false;
          triggerBase64Download(res.base64, res.fileName, res.mimeType);
          showToast('Descargando ' + res.fileName);
        })
        .catch(function (err) {
          btn.disabled = false;
          if (localUploadedBlob) {
            triggerBlobDownload(localUploadedBlob, localUploadedName);
            return;
          }
          showToast('Error al descargar el Excel: ' + (err && err.message ? err.message : err));
        });
    }

    function syncViewTabsUi() {
      document.querySelectorAll('[data-view]').forEach(function (tab) {
        const active = tab.getAttribute('data-view') === state.view;
        tab.classList.toggle('is-active', active);
        tab.setAttribute('aria-selected', active ? 'true' : 'false');
      });
    }

    function showToast(msg) {
      const toast = document.getElementById('toastBanner');
      toast.textContent = msg;
      toast.hidden = false;
      clearTimeout(showToast._timer);
      showToast._timer = setTimeout(function () {
        toast.hidden = true;
      }, 4200);
    }

    function refreshFromBackend(showFeedback) {
      const btn = document.getElementById('syncExcelBtn');
      const syncLabel = document.getElementById('syncStatusText');

      if (showFeedback) btn.disabled = true;
      syncLabel.textContent = 'Sincronizando...';

      apiGet('getCertificationsData')
        .then(function (res) {
          btn.disabled = false;
          state.todayIso = res.todayIso || state.todayIso;
          state.items = computeLocalEnrichment(res.items || [], state.todayIso);
          state.source = res.source || state.source;
          syncLabel.textContent = 'Actualizado: ' + state.source.lastUpdated;

          if (res.triggerInfo) {
            state.triggerEnabled = !!res.triggerInfo.enabled;
            state.recipientEmails = Array.isArray(res.triggerInfo.recipientList)
              ? res.triggerInfo.recipientList.slice()
              : parseEmailsInput(res.triggerInfo.recipientEmail || '');
            renderRecipientsUi();
          }

          saveCacheSnapshot(res);
          renderAll();
          if (showFeedback) {
            showToast('Datos sincronizados al instante.');
          }
        })
        .catch(function (err) {
          btn.disabled = false;
          syncLabel.textContent = 'Caché instantánea activa';
          if (showFeedback) {
            showToast('No se pudo sincronizar: ' + (err && err.message ? err.message : err));
          }
        });
    }

    function handleSingleReminder(eq) {
      const leadSelect = document.getElementById('singleLeadDaysSelect');
      const leadDays = leadSelect ? parseInt(leadSelect.value, 10) : 15;
      const btn = document.getElementById('createSingleReminderBtn');
      if (btn) btn.disabled = true;

      apiPost({
        action: 'createCalendarReminder',
        payload: {
          id: eq.id,
          name: eq.name,
          categoryLabel: eq.categoryLabel,
          equipmentNumber: eq.equipmentNumber,
          brand: eq.brand,
          model: eq.model,
          serial: eq.serial,
          capacity: eq.capacity,
          certificateCode: eq.certificateCode,
          expirationDate: eq.expirationDate,
          reminderDaysBefore: leadDays
        }
      })
        .then(function (res) {
          if (btn) btn.disabled = false;
          showToast('Recordatorio creado en "' + res.calendarName + '" (' + leadDays + 'd antes).');
        })
        .catch(function () {
          if (btn) btn.disabled = false;
          window.open(buildGoogleCalendarTemplateUrl(eq), '_blank', 'noopener,noreferrer');
        });
    }

    function bindEvents() {
      // Botón desplegable de alertas
      const alertsBtn = document.getElementById('toggleAlertsBtn');
      const drawer = document.getElementById('alertsDrawer');
      alertsBtn.addEventListener('click', function () {
        const willOpen = drawer.hidden;
        drawer.hidden = !willOpen;
        alertsBtn.setAttribute('aria-expanded', willOpen ? 'true' : 'false');
      });

      // Sincronizar con Excel
      document.getElementById('syncExcelBtn').addEventListener('click', function () {
        refreshFromBackend(true);
      });

      // Gestión de múltiples correos destinatarios
      document.getElementById('addRecipientBtn').addEventListener('click', function () {
        addEmailsFromInput();
      });

      document.getElementById('alertEmailInput').addEventListener('keydown', function (e) {
        if (e.key === 'Enter' || e.key === ',') {
          e.preventDefault();
          addEmailsFromInput();
        }
      });

      document.getElementById('recipientChipsList').addEventListener('click', function (e) {
        const rmBtn = e.target.closest('[data-remove-email]');
        if (!rmBtn) return;
        const target = rmBtn.getAttribute('data-remove-email');
        state.recipientEmails = state.recipientEmails.filter(function (em) {
          return em !== target;
        });
        if (!state.recipientEmails.length) {
          state.triggerEnabled = false;
        }
        renderRecipientsUi();
        persistRecipientsToCloud('Correo destinatario eliminado.');
      });

      // Activar / Guardar correos del envío diario (8:00 a. m.)
      document.getElementById('saveDailyTriggerBtn').addEventListener('click', function () {
        if (!addEmailsFromInput(false)) return;
        if (!state.recipientEmails.length) {
          showToast('Agrega al menos un correo destinatario primero.');
          document.getElementById('alertEmailInput').focus();
          return;
        }
        const emailsCsv = state.recipientEmails.join(', ');
        const btn = this;
        btn.disabled = true;
        apiPost({
          action: 'configureDailyEmailAlerts',
          enabled: true,
          recipientEmails: emailsCsv
        })
          .then(function (res) {
            btn.disabled = false;
            const info = res.triggerInfo || {};
            state.triggerEnabled = !!info.enabled;
            state.recipientEmails = Array.isArray(info.recipientList)
              ? info.recipientList.slice()
              : parseEmailsInput(info.recipientEmail || '');
            syncTriggerCacheSnapshot();
            renderRecipientsUi();
            showToast('Envío automático diario (8:00 a. m.) activado para ' + state.recipientEmails.length + ' correo(s).');
          })
          .catch(function (err) {
            btn.disabled = false;
            showToast('Error al configurar alerta: ' + (err.message || err));
          });
      });

      // Desactivar envío diario
      document.getElementById('disableDailyTriggerBtn').addEventListener('click', function () {
        const emailsCsv = state.recipientEmails.join(', ');
        const btn = this;
        btn.disabled = true;
        apiPost({
          action: 'configureDailyEmailAlerts',
          enabled: false,
          recipientEmails: emailsCsv
        })
          .then(function (res) {
            btn.disabled = false;
            const info = res.triggerInfo || {};
            state.triggerEnabled = !!info.enabled;
            syncTriggerCacheSnapshot();
            renderRecipientsUi();
            showToast('Envío automático diario desactivado.');
          })
          .catch(function (err) {
            btn.disabled = false;
            showToast('Error al desactivar alerta: ' + (err.message || err));
          });
      });

      // Enviar prueba / boletín ahora
      document.getElementById('sendNowEmailBtn').addEventListener('click', function () {
        if (!addEmailsFromInput()) return;
        if (!state.recipientEmails.length) {
          showToast('Agrega al menos un correo destinatario para enviar el resumen.');
          document.getElementById('alertEmailInput').focus();
          return;
        }
        const emailsCsv = state.recipientEmails.join(', ');
        const btn = this;
        btn.disabled = true;
        apiPost({
          action: 'sendAlertDigestNow',
          customEmails: emailsCsv
        })
          .then(function (res) {
            btn.disabled = false;
            showToast('Resumen enviado a ' + res.recipientCount + ' correo(s) (' + res.urgentCount + ' alertas).');
          })
          .catch(function (err) {
            btn.disabled = false;
            showToast('Error al enviar correo: ' + (err.message || err));
          });
      });

      // Banda de métricas por estado
      document.querySelectorAll('.metric-cell').forEach(function (cell) {
        cell.addEventListener('click', function () {
          const st = cell.getAttribute('data-status');
          state.statusFilter = state.statusFilter === st && st !== 'all' ? 'all' : st;
          state.selectedEquipmentId = null;

          // Si filtra por vencidos o críticos, saltar automáticamente al primer equipo de ese estado
          if (state.statusFilter !== 'all') {
            const firstMatch = getFilteredItems()
              .filter(function (x) { return !!x.expirationDate; })
              .sort(function (a, b) { return (a.daysRemaining ?? 9999) - (b.daysRemaining ?? 9999); })[0];
            if (firstMatch && state.view === 'month') {
              jumpToDateIso(firstMatch.expirationDate);
            }
          }
          renderAll();
        });
      });

      // Selector de Vistas
      document.querySelectorAll('[data-view]').forEach(function (tab) {
        tab.addEventListener('click', function () {
          state.view = tab.getAttribute('data-view');
          syncViewTabsUi();
          renderAll();
        });
      });

      // Selector de Categoría
      document.querySelectorAll('[data-category]').forEach(function (tab) {
        tab.addEventListener('click', function () {
          state.categoryFilter = tab.getAttribute('data-category');
          document.querySelectorAll('[data-category]').forEach(function (t) {
            t.classList.toggle('is-active', t === tab);
          });
          state.selectedEquipmentId = null;
          renderAll();
        });
      });

      // Buscador
      const searchInput = document.getElementById('searchInput');
      const clearBtn = document.getElementById('clearSearchBtn');
      searchInput.addEventListener('input', function () {
        state.searchQuery = searchInput.value;
        clearBtn.hidden = !state.searchQuery;
        renderAll();
      });
      clearBtn.addEventListener('click', function () {
        searchInput.value = '';
        state.searchQuery = '';
        clearBtn.hidden = true;
        renderAll();
      });

      // Navegación mensual
      document.getElementById('prevMonthBtn').addEventListener('click', function () {
        const dt = new Date(state.currentYear, state.currentMonth - 1, 1);
        state.currentYear = dt.getFullYear();
        state.currentMonth = dt.getMonth();
        renderAll();
      });

      document.getElementById('nextMonthBtn').addEventListener('click', function () {
        const dt = new Date(state.currentYear, state.currentMonth + 1, 1);
        state.currentYear = dt.getFullYear();
        state.currentMonth = dt.getMonth();
        renderAll();
      });

      document.getElementById('todayBtn').addEventListener('click', function () {
        jumpToDateIso(state.todayIso);
        state.selectedEquipmentId = null;
        renderAll();
      });

      document.getElementById('monthJumpSelect').addEventListener('change', function () {
        const p = this.value.split('-');
        state.currentYear = parseInt(p[0], 10);
        state.currentMonth = parseInt(p[1], 10) - 1;
        renderAll();
      });

      // Cargar / descargar Excel
      const excelInput = document.getElementById('excelFileInput');
      document.getElementById('uploadExcelBtn').addEventListener('click', function () {
        excelInput.value = '';
        excelInput.click();
      });
      excelInput.addEventListener('change', function () {
        handleExcelFileSelected(excelInput.files && excelInput.files[0]);
      });
      document.getElementById('downloadExcelBtn').addEventListener('click', handleExcelDownload);

      // Delegación de clics en cuadrícula mensual, vista anual, tabla e inspector
      document.getElementById('calendarDaysGrid').addEventListener('click', function (e) {
        const chip = e.target.closest('[data-eq-id]');
        if (chip) {
          e.stopPropagation();
          state.selectedEquipmentId = chip.getAttribute('data-eq-id');
          state.selectedDateIso = chip.getAttribute('data-date-iso');
          renderAll();
          return;
        }
        const cell = e.target.closest('[data-day-iso]');
        if (cell) {
          const iso = cell.getAttribute('data-day-iso');
          state.selectedEquipmentId = null;
          jumpToDateIso(iso);
          renderAll();
        }
      });

      document.getElementById('annualGrid').addEventListener('click', function (e) {
        const card = e.target.closest('[data-jump-ym]');
        if (!card) return;
        const p = card.getAttribute('data-jump-ym').split('-');
        state.currentYear = parseInt(p[0], 10);
        state.currentMonth = parseInt(p[1], 10) - 1;
        state.view = 'month';
        syncViewTabsUi();
        renderAll();
      });

      document.getElementById('inventoryTableBody').addEventListener('click', function (e) {
        const row = e.target.closest('[data-row-eq-id]');
        if (!row) return;
        const id = row.getAttribute('data-row-eq-id');
        state.selectedEquipmentId = id;
        const eq = state.items.find(function (x) { return x.id === id; });
        if (eq && eq.expirationDate) {
          state.selectedDateIso = eq.expirationDate;
        }
        renderAll();
      });

      document.getElementById('inspectorPanel').addEventListener('click', function (e) {
        const itemBtn = e.target.closest('[data-inspect-id]');
        if (!itemBtn) return;
        const id = itemBtn.getAttribute('data-inspect-id');
        state.selectedEquipmentId = id;
        const eq = state.items.find(function (x) { return x.id === id; });
        if (eq && eq.expirationDate) {
          jumpToDateIso(eq.expirationDate);
        }
        renderAll();
      });
    }

    function init() {
      const tp = state.todayIso.split('-');
      state.currentYear = parseInt(tp[0], 10);
      state.currentMonth = parseInt(tp[1], 10) - 1;

      const cached = loadCacheSnapshot();
      const initialItems = cached && Array.isArray(cached.items) && cached.items.length
        ? cached.items
        : SEED_DATA.items;

      if (cached && cached.triggerInfo) {
        state.triggerEnabled = !!cached.triggerInfo.enabled;
        state.recipientEmails = Array.isArray(cached.triggerInfo.recipientList)
          ? cached.triggerInfo.recipientList.slice()
          : parseEmailsInput(cached.triggerInfo.recipientEmail || '');
      }

      state.items = computeLocalEnrichment(initialItems, state.todayIso);
      renderRecipientsUi();
      bindEvents();
      renderAll();

      // Sincroniza en segundo plano con Google Drive sin bloquear la pantalla
      refreshFromBackend(false);
    }

    if (document.readyState === 'loading') {
      document.addEventListener('DOMContentLoaded', init);
    } else {
      init();
    }
  })();