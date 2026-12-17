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
    const IS_LOCAL_FILE =
      typeof window !== 'undefined' &&
      window.location &&
      window.location.protocol === 'file:';
    const USE_VERCEL_PROXY =
      typeof window !== 'undefined' &&
      window.location &&
      (window.location.protocol === 'http:' || window.location.protocol === 'https:') &&
      window.location.hostname !== 'localhost' &&
      window.location.hostname !== '127.0.0.1';
    const CACHE_KEY = 'polar_certificaciones_cache_v2';
    const INSPECCION_CACHE_KEY = 'polar_inspeccion_taller_v1';
    const INSPECCION_PREV_KEY = 'polar_inspeccion_taller_prev_v1';
    const INSPECCION_ALERTS_KEY = 'polar_inspeccion_alerts_v1';

    const DEFAULT_INSPECCION_DATA = {
      fecha: '2026-11-26',
      inspector: 'WALTER ARAUJO  (TALLER PRINCIPAL)',
      unidad: 'MANTENIMIENTO',
      camillas: [
        {
          area: 'TALLER PRINCIPAL',
          ubicacion: 'EXTERIOR A OFIC. MNTTO SILOS',
          senalizacion: 'SI',
          limpieza: 'SI',
          estado: 'BUENA',
          acceso: 'BUENO',
          ultimaRevisionYm: '2026-11'
        }
      ],
      obsCamillas: '',
      extintores: [
        {
          ubicacion: 'TALLER REPARACION DE EQUIPOS',
          condicionCarga: 'COMPLETA',
          senalizacion: 'SI',
          acceso: 'BUENO',
          ultimaRevisionYm: '2026-11'
        },
        {
          ubicacion: 'ENTRADA DE TALLER PRINCIPAL   ( POR AREA DE CALDERAS)',
          condicionCarga: 'COMPLETA',
          senalizacion: 'SI',
          acceso: 'BUENO',
          ultimaRevisionYm: '2026-11'
        },
        {
          ubicacion: 'ENTRADA DE TALLER PRINCIPAL   ( POR AREA DE PLANTA 2 HARINA)',
          condicionCarga: 'COMPLETA',
          senalizacion: 'SI',
          acceso: 'BUENO',
          ultimaRevisionYm: '2026-11'
        }
      ],
      obsExtintores: 'El extintor #1 y #2, no posee manometro.',
      msds: [
        {
          areaNombre: 'AREA DE LUBRICANTES',
          acceso: 'BUENO',
          senalizacion: 'BUENA',
          estadoGeneral: 'BUENO'
        }
      ],
      obsMsds: 'SIN OBSERVACIONES'
    };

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
      inspTriggerEnabled: false,
      inspRecipientEmails: [],
      inspeccion: JSON.parse(JSON.stringify(DEFAULT_INSPECCION_DATA)),
      mepData: (typeof window !== 'undefined' && window.MEP_INITIAL_DATA)
        ? JSON.parse(JSON.stringify(window.MEP_INITIAL_DATA))
        : { sheetName: 'GESTION RENOVACION MEP 25-26 y 26-27', maxDaysSla: 45, directory: [], records: [], motorHistories: {} },
      mepSection: 'resumen',           // 'resumen' | 'renovaciones'
      mepPeriod: 'BOTH',               // 'BOTH' | '25-26' | '26-27'
      mepRenovMode: 'puntos',          // 'puntos' | 'numeros'
      mepFreqFilter: 'all',            // 'all' | 'repeats' | 'three_plus' | 'single'
      mepMaterialFilter: 'ALL',
      mepMotorSearch: '',
      mepSerieSearch: '',
      mepInlineQuickSearch: '',
      mepPickerQuery: '',
      mepPage: 1,
      mepPageSize: 30,                 // 30 | 60 | 0 (0 = Todos)
      mepDotsFullscreen: false,
      mepFsZoom: 1,                    // 0.35 .. 3.0
      mepSelectedMotorKey: '12156786::712003',
      activeModule: 'taller', // 'taller' | 'calendario' | 'inspeccion' | 'mep' | 'recordatorios'
      sidebarHidden: false,
      mobileSidebarOpen: false,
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

    function saveInspAlertsLocal() {
      try {
        localStorage.setItem(
          INSPECCION_ALERTS_KEY,
          JSON.stringify({
            enabled: !!state.inspTriggerEnabled,
            recipientList: state.inspRecipientEmails.slice()
          })
        );
      } catch (e) {}
    }

    function loadInspAlertsLocal() {
      try {
        const raw = localStorage.getItem(INSPECCION_ALERTS_KEY);
        if (!raw) return null;
        const parsed = JSON.parse(raw);
        if (parsed && Array.isArray(parsed.recipientList)) {
          return {
            enabled: !!parsed.enabled && parsed.recipientList.length > 0,
            recipientList: parsed.recipientList
              .map(function (s) { return String(s || '').trim().toLowerCase(); })
              .filter(Boolean)
          };
        }
      } catch (e) {}
      return null;
    }

    function persistInspRecipientsToCloud(toastMsg) {
      saveInspAlertsLocal();
      if (!USE_VERCEL_PROXY) {
        if (toastMsg) showToast(toastMsg);
        return;
      }
      apiPost({
        action: 'saveInspeccionRecipientEmails',
        recipientEmails: state.inspRecipientEmails.slice()
      })
        .then(function (res) {
          if (res && res.inspTriggerInfo) {
            state.inspTriggerEnabled = !!res.inspTriggerInfo.enabled;
            state.inspRecipientEmails = Array.isArray(res.inspTriggerInfo.recipientList)
              ? res.inspTriggerInfo.recipientList.slice()
              : parseEmailsInput(res.inspTriggerInfo.recipientEmail || '');
            saveInspAlertsLocal();
            renderInspRecipientsUi();
          }
          if (toastMsg) showToast(toastMsg);
        })
        .catch(function (err) {
          showToast('Error al guardar destinatarios de inspección: ' + (err && err.message ? err.message : err));
        });
    }

    function addInspEmailsFromInput(autoPersist) {
      const input = document.getElementById('inspAlertEmailInput');
      if (!input) return true;
      const candidates = parseEmailsInput(input.value);
      if (!candidates.length) return true;

      let added = false;
      for (let i = 0; i < candidates.length; i++) {
        if (!isValidEmail(candidates[i])) {
          showToast('Formato de correo no válido: ' + candidates[i]);
          return false;
        }
        if (state.inspRecipientEmails.indexOf(candidates[i]) === -1) {
          state.inspRecipientEmails.push(candidates[i]);
          added = true;
        }
      }
      input.value = '';
      renderInspRecipientsUi();
      if (added && autoPersist !== false) {
        persistInspRecipientsToCloud('Correo destinatario de inspección guardado.');
      } else if (added) {
        saveInspAlertsLocal();
      }
      return true;
    }

    function renderInspRecipientsUi() {
      const listEl = document.getElementById('inspRecipientChipsList');
      if (!listEl) return;

      const sched = getInspectionScheduleInfo();
      const nextDateText = formatIsoEs(sched.targetFridayIso);

      if (!state.inspRecipientEmails.length) {
        listEl.innerHTML =
          '<span class="recipient-empty-hint">Sin destinatarios aún. Agrega uno o varios correos abajo para recibir el recordatorio únicamente el día de la inspección (' +
          escapeHtml(nextDateText) +
          ').</span>';
      } else {
        listEl.innerHTML = state.inspRecipientEmails
          .map(function (email) {
            return (
              '<span class="recipient-chip">' +
              '<span>' + escapeHtml(email) + '</span>' +
              '<button type="button" class="recipient-chip-remove" data-remove-insp-email="' +
              escapeHtml(email) +
              '" aria-label="Quitar ' + escapeHtml(email) + '">×</button>' +
              '</span>'
            );
          })
          .join('');
      }

      const badge = document.getElementById('inspTriggerStatusBadge');
      const dot = document.getElementById('inspTriggerStatusDot');
      const label = document.getElementById('inspTriggerStatusLabel');
      const saveBtn = document.getElementById('saveInspTriggerBtn');
      const disableBtn = document.getElementById('disableInspTriggerBtn');
      const hintEl = document.getElementById('inspAlertsScheduleHint');

      if (hintEl) {
        hintEl.textContent =
          'Envía el recordatorio únicamente el día que toca realizar la inspección mensual (último viernes de cada mes a las 8:00 a. m. · Próxima fecha de envío: ' +
          nextDateText +
          '), nunca todos los días.';
      }

      if (state.inspTriggerEnabled && state.inspRecipientEmails.length > 0) {
        if (badge) badge.className = 'status-pill pill-valid';
        if (dot) dot.className = 'status-dot dot-valid';
        if (label) {
          label.textContent =
            'Solo día de inspección (8:00 a. m.): Activo (' + state.inspRecipientEmails.length + ')';
        }
        if (saveBtn) saveBtn.textContent = 'Guardar correos';
        if (disableBtn) disableBtn.hidden = false;
      } else {
        if (badge) badge.className = 'status-pill pill-out_of_service';
        if (dot) dot.className = 'status-dot dot-fs';
        if (label) label.textContent = 'Solo día de inspección (8:00 a. m.): Inactivo';
        if (saveBtn) saveBtn.textContent = 'Activar recordatorio';
        if (disableBtn) disableBtn.hidden = true;
      }
    }

    function buildClientInspReminderPayload(emailsCsv) {
      const tp = state.todayIso.split('-');
      const year = parseInt(tp[0], 10);
      const monthIdx0 = parseInt(tp[1], 10) - 1;
      const rawMonth = MONTHS_ES[Math.max(0, Math.min(11, monthIdx0))] || 'mes actual';
      const monthName = rawMonth.charAt(0).toUpperCase() + rawMonth.slice(1);
      const scheduledFri = getLastFridayIso(year, monthIdx0);
      const ins = state.inspeccion || DEFAULT_INSPECCION_DATA;
      const isDone = String(ins.fecha || '').slice(0, 7) >= state.todayIso.slice(0, 7);

      const htmlBody =
        '<div style="font-family:Poppins,Segoe UI,Arial,sans-serif;background:#EAF2FF;padding:28px;">' +
        '<div style="max-width:680px;margin:0 auto;background:#FFFFFF;border-radius:12px;padding:28px;border:1px solid #D5E3FA;">' +
        '<h2 style="margin:0 0 8px;color:#0051BA;font-weight:500;">Inspección de Seguridad Taller Principal · Empresas Polar</h2>' +
        '<p style="margin:0 0 6px;color:#475569;font-size:14px;">Recordatorio programado para la <strong>Revisión Mensual de Camillas, Extintores y MSDS</strong> (Planta Turmero - Remavenca).</p>' +
        '<p style="margin:0 0 18px;color:#64748B;font-size:12px;">Mes correspondiente: <strong>' +
        escapeHtml(monthName + ' ' + year) +
        '</strong> · Fecha de inspección (último viernes): <strong>' +
        escapeHtml(formatIsoEs(scheduledFri)) +
        '</strong></p>' +
        '<div style="background:' +
        (isDone ? '#DCFCE7' : '#FEF2F2') +
        ';border:1px solid ' +
        (isDone ? '#86EFAC' : '#FECACA') +
        ';color:' +
        (isDone ? '#14532D' : '#991B1B') +
        ';padding:14px 16px;border-radius:10px;font-size:13.5px;margin-bottom:18px;">' +
        (isDone
          ? '<strong>Estado actual:</strong> Realizada Inspección de ' +
            escapeHtml(monthName) +
            ' (' +
            escapeHtml(formatIsoEs(ins.fecha)) +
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
        escapeHtml(ins.inspector || 'WALTER ARAUJO (TALLER PRINCIPAL)') +
        ' (' +
        escapeHtml(ins.unidad || 'MANTENIMIENTO') +
        ')</td></tr>' +
        '<tr><td style="padding:9px 12px;border-bottom:1px solid #E2ECF9;color:#475569;">Camillas de emergencia</td><td style="padding:9px 12px;border-bottom:1px solid #E2ECF9;font-weight:500;color:#0F1D35;">' +
        (Array.isArray(ins.camillas) ? ins.camillas.length : 1) +
        ' unidad(es) en revisión</td></tr>' +
        '<tr><td style="padding:9px 12px;border-bottom:1px solid #E2ECF9;color:#475569;">Extintores portátiles</td><td style="padding:9px 12px;border-bottom:1px solid #E2ECF9;font-weight:500;color:#0F1D35;">' +
        (Array.isArray(ins.extintores) ? ins.extintores.length : 3) +
        ' equipo(s) monitoreados</td></tr>' +
        '<tr><td style="padding:9px 12px;border-bottom:1px solid #E2ECF9;color:#475569;">Hojas de seguridad (MSDS)</td><td style="padding:9px 12px;border-bottom:1px solid #E2ECF9;font-weight:500;color:#0F1D35;">' +
        (Array.isArray(ins.msds) ? ins.msds.length : 1) +
        ' área(s) verificadas</td></tr>' +
        '<tr><td style="padding:9px 12px;color:#475569;">Última inspección registrada</td><td style="padding:9px 12px;font-weight:500;color:#0F1D35;">' +
        escapeHtml(formatIsoEs(ins.fecha)) +
        '</td></tr>' +
        '</tbody></table>' +
        '<p style="margin:0;color:#64748B;font-size:12px;">Este recordatorio automático se envía únicamente el día de la inspección mensual (último viernes de cada mes).</p>' +
        '</div></div>';

      return {
        action: 'sendPreparedEmail',
        to: emailsCsv,
        subject: 'Recordatorio: Inspección de Seguridad de ' + monthName + ' · Taller Principal Empresas Polar',
        htmlBody: htmlBody
      };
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

    function getLastFridayIso(year, monthIdx0) {
      const lastDay = new Date(year, monthIdx0 + 1, 0);
      const dow = lastDay.getDay(); // 0=Dom ... 5=Vie, 6=Sab
      const back = (dow + 2) % 7;
      const friDay = lastDay.getDate() - back;
      const mm = String(monthIdx0 + 1).padStart(2, '0');
      const dd = String(friDay).padStart(2, '0');
      return year + '-' + mm + '-' + dd;
    }

    function getInspectionScheduleInfo() {
      const tp = state.todayIso.split('-');
      const tYear = parseInt(tp[0], 10);
      const tMonth0 = parseInt(tp[1], 10) - 1;
      const todayYm = tp[0] + '-' + tp[1];
      const inspFecha = (state.inspeccion && state.inspeccion.fecha) || '2026-11-26';
      const inspYm = inspFecha.slice(0, 7);
      const rawMonthName = MONTHS_ES[Math.max(0, Math.min(11, tMonth0))] || 'mes actual';
      const monthName = rawMonthName.charAt(0).toUpperCase() + rawMonthName.slice(1);

      const thisMonthLastFri = getLastFridayIso(tYear, tMonth0);
      const nextDateObj = new Date(tYear, tMonth0 + 1, 1);
      const nextMonthLastFri = getLastFridayIso(nextDateObj.getFullYear(), nextDateObj.getMonth());
      const rawNextMonth = MONTHS_ES[nextDateObj.getMonth()] || '';
      const nextMonthName = rawNextMonth ? rawNextMonth.charAt(0).toUpperCase() + rawNextMonth.slice(1) : '';

      if (inspYm >= todayYm) {
        const diffNext = Math.round((isoToUtcMs(nextMonthLastFri) - isoToUtcMs(state.todayIso)) / 86400000);
        return {
          doneThisMonth: true,
          monthName: monthName,
          status: 'valid',
          pillClass: 'pill-valid',
          dotClass: 'dot-valid',
          badgeText: '✓ Realizada ' + monthName,
          bannerHeading: 'Realizada Inspección de ' + monthName,
          bannerSub:
            'Registrada con fecha ' +
            formatIsoEs(inspFecha) +
            ' · Próximo último viernes (' +
            nextMonthName +
            '): ' +
            formatIsoEs(nextMonthLastFri),
          targetFridayIso: nextMonthLastFri,
          daysUntilTarget: diffNext,
          summaryLine: 'Realizada Inspección de ' + monthName + ' (' + formatIsoEs(inspFecha) + ')'
        };
      }

      const diff = Math.round((isoToUtcMs(thisMonthLastFri) - isoToUtcMs(state.todayIso)) / 86400000);
      if (diff < 0) {
        const overdueDays = Math.abs(diff);
        return {
          doneThisMonth: false,
          monthName: monthName,
          status: 'expired',
          pillClass: 'pill-expired',
          dotClass: 'dot-expired',
          badgeText: 'Pendiente ' + monthName + ' (vencida)',
          bannerHeading:
            'Todavía no se ha realizado la Inspección de ' +
            monthName +
            ' — Vencida hace ' +
            overdueDays +
            (overdueDays === 1 ? ' día' : ' días'),
          bannerSub:
            'Debió realizarse el último viernes ' +
            formatIsoEs(thisMonthLastFri) +
            ' · Última registrada: ' +
            formatIsoEs(inspFecha),
          targetFridayIso: thisMonthLastFri,
          daysUntilTarget: diff,
          summaryLine: 'Todavía no se ha realizado la Inspección de ' + monthName + ' (vencida)'
        };
      }
      if (diff === 0) {
        return {
          doneThisMonth: false,
          monthName: monthName,
          status: 'critical',
          pillClass: 'pill-critical',
          dotClass: 'dot-critical',
          badgeText: 'Pendiente · ¡Toca hoy viernes!',
          bannerHeading:
            'Todavía no se ha realizado la Inspección de ' +
            monthName +
            ' — ¡Corresponde hoy viernes!',
          bannerSub:
            'Hoy es el último viernes de ' +
            monthName +
            ' (' +
            formatIsoEs(thisMonthLastFri) +
            ') · Última registrada: ' +
            formatIsoEs(inspFecha),
          targetFridayIso: thisMonthLastFri,
          daysUntilTarget: 0,
          summaryLine: 'Pendiente Inspección de ' + monthName + ' · ¡Corresponde hoy viernes!'
        };
      }
      return {
        doneThisMonth: false,
        monthName: monthName,
        status: 'critical',
        pillClass: 'pill-critical',
        dotClass: 'dot-critical',
        badgeText: 'Faltan ' + diff + (diff === 1 ? ' día' : ' días'),
        bannerHeading:
          'Todavía no se ha realizado la Inspección de ' +
          monthName +
          ' — ' +
          (diff === 1 ? 'Falta 1 día' : 'Faltan ' + diff + ' días'),
        bannerSub:
          'Programada para el último viernes de ' +
          monthName +
          ' (' +
          formatIsoEs(thisMonthLastFri) +
          ') · Última registrada: ' +
          formatIsoEs(inspFecha),
        targetFridayIso: thisMonthLastFri,
        daysUntilTarget: diff,
        summaryLine:
          'Pendiente Inspección de ' +
          monthName +
          ' · ' +
          (diff === 1 ? 'Falta 1 día' : 'Faltan ' + diff + ' días') +
          ' (' +
          formatIsoEs(thisMonthLastFri) +
          ')'
      };
    }

    function countInspectionFindings() {
      const ins = state.inspeccion;
      const notes = [];
      (ins.camillas || []).forEach(function (c, idx) {
        if (c.senalizacion === 'NO' || c.limpieza === 'NO' || c.estado !== 'BUENA' || c.acceso !== 'BUENO') {
          notes.push('Camilla #' + (idx + 1) + ': revisar condición (' + c.estado + ' / acceso ' + c.acceso + ')');
        }
      });
      (ins.extintores || []).forEach(function (ex, idx) {
        if (ex.condicionCarga !== 'COMPLETA' || ex.senalizacion === 'NO' || ex.acceso !== 'BUENO') {
          notes.push('Extintor #' + (idx + 1) + ': carga ' + ex.condicionCarga + ' / señalización ' + ex.senalizacion);
        }
      });
      (ins.msds || []).forEach(function (m, idx) {
        if (m.acceso !== 'BUENO' || (m.senalizacion !== 'BUENA' && m.senalizacion !== 'SI') || m.estadoGeneral !== 'BUENO') {
          notes.push('MSDS #' + (idx + 1) + ' (' + (m.areaNombre || 'Área') + '): revisar estado');
        }
      });
      if (ins.obsCamillas && ins.obsCamillas.trim() && ins.obsCamillas.trim().toUpperCase() !== 'SIN OBSERVACIONES') {
        notes.push('Camillas: ' + ins.obsCamillas.trim());
      }
      if (ins.obsExtintores && ins.obsExtintores.trim() && ins.obsExtintores.trim().toUpperCase() !== 'SIN OBSERVACIONES') {
        notes.push('Extintores: ' + ins.obsExtintores.trim());
      }
      if (ins.obsMsds && ins.obsMsds.trim() && ins.obsMsds.trim().toUpperCase() !== 'SIN OBSERVACIONES') {
        notes.push('MSDS: ' + ins.obsMsds.trim());
      }
      return notes;
    }

    function saveInspeccionLocal() {
      try {
        localStorage.setItem(INSPECCION_CACHE_KEY, JSON.stringify(state.inspeccion));
      } catch (e) {}
      if (USE_VERCEL_PROXY) {
        clearTimeout(saveInspeccionLocal._syncTimer);
        saveInspeccionLocal._syncTimer = setTimeout(function () {
          apiPost({
            action: 'saveInspeccionData',
            inspData: state.inspeccion
          }).catch(function () {});
        }, 650);
      }
    }

    function loadInspeccionLocal() {
      try {
        const raw = localStorage.getItem(INSPECCION_CACHE_KEY);
        if (!raw) return null;
        const parsed = JSON.parse(raw);
        if (parsed && Array.isArray(parsed.camillas) && Array.isArray(parsed.extintores) && Array.isArray(parsed.msds)) {
          return parsed;
        }
      } catch (e) {}
      return null;
    }

    function renderTallerOverview() {
      const grid = document.getElementById('tallerModulesGrid');
      if (!grid) return;

      let active = 0;
      let expired = 0;
      let critical = 0;
      let warning = 0;
      let valid = 0;

      state.items.forEach(function (it) {
        if (it.status === 'out_of_service') return;
        active++;
        if (it.status === 'expired' || it.status === 'missing') expired++;
        else if (it.status === 'critical') critical++;
        else if (it.status === 'warning') warning++;
        else valid++;
      });

      const urgentList = state.items
        .filter(function (it) {
          return (
            it.status === 'expired' ||
            it.status === 'missing' ||
            it.status === 'critical' ||
            it.status === 'warning'
          );
        })
        .sort(function (a, b) {
          const da = a.daysRemaining !== null && a.daysRemaining !== undefined ? a.daysRemaining : -9999;
          const db = b.daysRemaining !== null && b.daysRemaining !== undefined ? b.daysRemaining : -9999;
          return da - db;
        });

      let badgeHtml = '';
      if (expired > 0 || critical > 0) {
        badgeHtml =
          '<span class="status-pill pill-critical">' +
          '<span class="status-dot dot-critical"></span>' +
          urgentList.length + (urgentList.length === 1 ? ' alerta activa' : ' alertas activas') +
          '</span>';
      } else if (warning > 0) {
        badgeHtml =
          '<span class="status-pill pill-warning">' +
          '<span class="status-dot dot-warning"></span>' +
          warning + (warning === 1 ? ' próximo a vencer' : ' próximos a vencer') +
          '</span>';
      } else {
        badgeHtml =
          '<span class="status-pill pill-valid">' +
          '<span class="status-dot dot-valid"></span>' +
          'Todo vigente' +
          '</span>';
      }

      const soonTotal = critical + warning;
      let bodyHtml = '';
      if (urgentList.length > 0) {
        const preview = urgentList.slice(0, 2);
        const extraCount = urgentList.length - preview.length;
        bodyHtml = preview
          .map(function (it, idx) {
            const dotClass =
              it.status === 'expired' || it.status === 'missing'
                ? 'dot-expired'
                : it.status === 'critical'
                ? 'dot-critical'
                : 'dot-warning';
            const dueClass =
              it.status === 'expired' || it.status === 'missing'
                ? 'is-expired'
                : it.status === 'critical'
                ? 'is-critical'
                : 'is-warning';
            const extraTag = (idx === preview.length - 1 && extraCount > 0)
              ? (' · +' + extraCount + ' más')
              : '';

            return (
              '<button type="button" class="summary-alert-row" data-taller-eq-id="' +
              escapeHtml(it.id) +
              '">' +
              '<span class="summary-alert-left">' +
              '<span class="status-dot ' + dotClass + '"></span>' +
              '<span class="summary-alert-name">' + escapeHtml(it.name) + '</span>' +
              '</span>' +
              '<span class="summary-alert-due tabular ' + dueClass + '">' +
              escapeHtml(daysCountdownText(it) + extraTag) +
              '</span>' +
              '</button>'
            );
          })
          .join('');
      } else {
        bodyHtml =
          '<div class="summary-ok-banner">' +
          '<span class="status-dot dot-valid"></span>' +
          '<span>Certificaciones al día (sin vencimientos en 30 días).</span>' +
          '</div>';
      }

      const sched = getInspectionScheduleInfo();
      const findings = countInspectionFindings();
      const ins = state.inspeccion;
      const inspectorShort = (ins.inspector || '—').split('(')[0].trim();

      const inspRowsHtml =
        '<button type="button" class="summary-alert-row" data-open-module="inspeccion">' +
        '<span class="summary-alert-left">' +
        '<span class="status-dot ' + sched.dotClass + '"></span>' +
        '<span class="summary-alert-name">' + escapeHtml(sched.summaryLine) + '</span>' +
        '</span>' +
        '<span class="summary-alert-due" style="color:var(--ink-slate);">' + escapeHtml(inspectorShort) + '</span>' +
        '</button>' +
        (findings.length
          ? '<button type="button" class="summary-alert-row" data-open-module="inspeccion">' +
            '<span class="summary-alert-left">' +
            '<span class="status-dot dot-warning"></span>' +
            '<span class="summary-alert-name">' + escapeHtml(findings[0]) + '</span>' +
            '</span>' +
            '<span class="summary-alert-due is-warning">' +
            (findings.length > 1 ? ('Observación (+' + (findings.length - 1) + ')') : 'Observación') +
            '</span>' +
            '</button>'
          : '<div class="summary-ok-banner">' +
            '<span class="status-dot dot-valid"></span>' +
            '<span>Camillas, extintores y MSDS sin novedades pendientes.</span>' +
            '</div>');

      const inspCardHtml =
        '<article class="module-summary-window taller-compact-card tabular">' +
        '<div class="summary-win-header">' +
        '<div class="summary-win-title-wrap">' +
        '<div class="summary-win-icon" aria-hidden="true">' +
        '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">' +
        '<path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"></path>' +
        '<path d="m9 12 2 2 4-4"></path>' +
        '</svg>' +
        '</div>' +
        '<div>' +
        '<h2 class="summary-win-heading" style="font-weight:600;">Inspección de Seguridad Taller Principal</h2>' +
        '<p class="summary-win-sub">Camillas, Extintores y MSDS</p>' +
        '</div>' +
        '</div>' +
        '<div class="taller-header-right">' +
        '<span class="status-pill ' + sched.pillClass + ' tabular">' +
        '<span class="status-dot ' + sched.dotClass + '"></span>' +
        escapeHtml(sched.badgeText) +
        '</span>' +
        '<button type="button" class="mep-dots-action-btn" style="height:34px;padding:0 14px;font-size:12px;" data-open-module="inspeccion">Abrir →</button>' +
        '</div>' +
        '</div>' +
        '<div class="taller-subcard-kpis">' +
        '<div class="taller-subcard-kpi-cell">' +
        '<span class="taller-subcard-num">' + ins.camillas.length + '</span>' +
        '<span class="taller-subcard-lbl">Camillas</span>' +
        '</div>' +
        '<div class="taller-subcard-kpi-cell">' +
        '<span class="taller-subcard-num">' + ins.extintores.length + '</span>' +
        '<span class="taller-subcard-lbl">Extintores</span>' +
        '</div>' +
        '<div class="taller-subcard-kpi-cell">' +
        '<span class="taller-subcard-num">' + ins.msds.length + '</span>' +
        '<span class="taller-subcard-lbl">Áreas MSDS</span>' +
        '</div>' +
        '<div class="taller-subcard-kpi-cell">' +
        '<span class="taller-subcard-pill is-blue">' + escapeHtml(formatIsoEs(ins.fecha).slice(0, 5)) + '</span>' +
        '<span class="taller-subcard-lbl">Última Rev.</span>' +
        '</div>' +
        '</div>' +
        '<div class="taller-subcard-summary-list">' +
        inspRowsHtml +
        '</div>' +
        '</article>';

      const certCardHtml =
        '<article class="module-summary-window taller-compact-card tabular">' +
        '<div class="summary-win-header">' +
        '<div class="summary-win-title-wrap">' +
        '<div class="summary-win-icon" aria-hidden="true">' +
        '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">' +
        '<rect x="3" y="4" width="18" height="18" rx="2" ry="2"></rect>' +
        '<line x1="16" y1="2" x2="16" y2="6"></line>' +
        '<line x1="8" y1="2" x2="8" y2="6"></line>' +
        '<line x1="3" y1="10" x2="21" y2="10"></line>' +
        '<path d="m9 16 2 2 4-4"></path>' +
        '</svg>' +
        '</div>' +
        '<div>' +
        '<h2 class="summary-win-heading" style="font-weight:600;">Renovación de Certificaciones</h2>' +
        '<p class="summary-win-sub">Polipastos y Sillas Eleva Hombre</p>' +
        '</div>' +
        '</div>' +
        '<div class="taller-header-right">' +
        badgeHtml +
        '<button type="button" class="mep-dots-action-btn" style="height:34px;padding:0 14px;font-size:12px;" data-open-module="calendario">Abrir →</button>' +
        '</div>' +
        '</div>' +
        '<div class="taller-subcard-kpis">' +
        '<div class="taller-subcard-kpi-cell">' +
        '<span class="taller-subcard-num">' + active + '</span>' +
        '<span class="taller-subcard-lbl">Activos</span>' +
        '</div>' +
        '<div class="taller-subcard-kpi-cell">' +
        '<span class="taller-subcard-pill ' + (expired > 0 ? 'is-red' : 'is-neutral') + '">' + expired + '</span>' +
        '<span class="taller-subcard-lbl">Vencidos</span>' +
        '</div>' +
        '<div class="taller-subcard-kpi-cell">' +
        '<span class="taller-subcard-pill ' + (soonTotal > 0 ? 'is-amber' : 'is-neutral') + '">' + soonTotal + '</span>' +
        '<span class="taller-subcard-lbl">Próximos ≤ 30d</span>' +
        '</div>' +
        '<div class="taller-subcard-kpi-cell">' +
        '<span class="taller-subcard-pill is-green">' + valid + '</span>' +
        '<span class="taller-subcard-lbl">Vigentes</span>' +
        '</div>' +
        '</div>' +
        '<div class="taller-subcard-summary-list">' +
        bodyHtml +
        '</div>' +
        '</article>';

      // Fila 1 (1 columna a ancho completo): Gestión Renovación MEP · Fila 2 (2 columnas): Certificaciones e Inspección
      grid.innerHTML =
        buildMepOverviewCardHtml() +
        certCardHtml +
        inspCardHtml;
    }

    function classifyVisitTypeClient(v) {
      if (v && v.tipo) return v.tipo;
      const txt = ((v && v.causa ? v.causa : '') + ' ' + (v && v.observacion ? v.observacion : '')).toUpperCase();
      if (/DESGUAC|DESGUAS|IRREPARABLE|NO PUDO SER REPARADO|NO FUE REPARADO|NO REPARADO|SIN REPARACION|DEVOLUCI|MALA CODIFICACION|MAL CODIFICADO/.test(txt)) {
        return 'descarte';
      }
      if (/BOBIN|REBOBIN|EMBOBIN|ESTATOR|DEVANAD|PUNTO CALIENTE|CORTO\s*CIRCUITO|INDUCIDO|NUCLEO/.test(txt)) {
        return 'rebobinado';
      }
      if (/RODAMIENTO|EJE|ENGRANAJE|CAJA REDUCTORA|PATAS|ROTOR|PREVENTIVO|MNTTO|MTTO|MANTENIMIENTO|SELLO|VENTILADOR|TAPA/.test(txt)) {
        return 'mecanico';
      }
      return 'general';
    }

    let mepScopedCache = { dataRef: null, todayIso: '', map: {} };

    function getScopedMepMotors(period) {
      const baseMap = (state.mepData && state.mepData.motorHistories) ? state.mepData.motorHistories : {};
      const cachePeriod = period || 'BOTH';
      if (mepScopedCache.dataRef !== baseMap || mepScopedCache.todayIso !== state.todayIso) {
        mepScopedCache = { dataRef: baseMap, todayIso: state.todayIso, map: {} };
      }
      if (mepScopedCache.map[cachePeriod]) {
        return mepScopedCache.map[cachePeriod];
      }

      const todayMs = isoToUtcMs(state.todayIso);
      const motorsBothCount = Object.keys(baseMap).length;
      let motors2526Count = 0;
      let motors2627Count = 0;
      let motorsSharedBothCount = 0;
      let visits2526Total = 0;
      let visits2627Total = 0;
      let visitsBothTotal = 0;

      const scopedList = [];

      Object.keys(baseMap).forEach(function (k) {
        const raw = baseMap[k];
        const allVisits = Array.isArray(raw.visits) ? raw.visits : [];
        const v2526 = allVisits.filter(function (v) { return v.ciclo === '25-26'; });
        const v2627 = allVisits.filter(function (v) { return v.ciclo === '26-27'; });
        if (v2526.length > 0) motors2526Count++;
        if (v2627.length > 0) motors2627Count++;
        if (v2526.length > 0 && v2627.length > 0) motorsSharedBothCount++;
        visits2526Total += v2526.length;
        visits2627Total += v2627.length;
        visitsBothTotal += allVisits.length;

        let visits = allVisits;
        if (period === '25-26') visits = v2526;
        else if (period === '26-27') visits = v2627;

        if (!visits.length) return;

        // Recalcular intervalos estrictamente dentro de las visitas del periodo elegido
        const enrichedVisits = visits.map(function (v, idx) {
          const copy = Object.assign({}, v);
          copy.tipo = classifyVisitTypeClient(copy);
          if ((copy.diasReparacion === null || copy.diasReparacion === undefined) && copy.fechaDespacho && copy.fechaIngresoReparado) {
            copy.diasReparacion = Math.round((isoToUtcMs(copy.fechaIngresoReparado) - isoToUtcMs(copy.fechaDespacho)) / 86400000);
          }
          copy.elapsedOpenDays = (!copy.fechaIngresoReparado && copy.fechaDespacho)
            ? Math.max(0, Math.round((todayMs - isoToUtcMs(copy.fechaDespacho)) / 86400000))
            : null;

          copy.scopedGapDays = null;
          copy.scopedSameProv = false;
          if (idx >= 1) {
            const prev = visits[idx - 1];
            const prevEnd = prev.fechaIngresoReparado || prev.fechaDespacho || prev.ingresoDanado;
            const currStart = copy.ingresoDanado || copy.fechaDespacho;
            if (prevEnd && currStart) {
              const g = Math.round((isoToUtcMs(currStart) - isoToUtcMs(prevEnd)) / 86400000);
              if (g >= 0) {
                copy.scopedGapDays = g;
                copy.scopedPrevProv = prev.proveedor || '';
                copy.scopedSameProv = !!(copy.proveedor && prev.proveedor && copy.proveedor === prev.proveedor);
              }
            }
          }
          return copy;
        });

        let minGap = null;
        let count25 = 0;
        let count26 = 0;
        let rebCount = 0;
        let mecCount = 0;
        enrichedVisits.forEach(function (ev) {
          if (ev.ciclo === '25-26') count25++;
          else if (ev.ciclo === '26-27') count26++;
          if (ev.tipo === 'rebobinado') rebCount++;
          else if (ev.tipo === 'mecanico') mecCount++;
          if (ev.scopedGapDays !== null && (minGap === null || ev.scopedGapDays < minGap)) {
            minGap = ev.scopedGapDays;
          }
        });

        scopedList.push({
          motorKey: raw.motorKey,
          material: raw.material,
          serie: raw.serie,
          totalVisits: enrichedVisits.length,
          count2526: count25,
          count2627: count26,
          rebobinadosCount: rebCount,
          mecanicoCount: mecCount,
          minGapDays: minGap,
          visits: enrichedVisits
        });
      });

      scopedList.sort(function (a, b) {
        return (
          b.totalVisits - a.totalVisits ||
          (a.minGapDays !== null ? a.minGapDays : 99999) - (b.minGapDays !== null ? b.minGapDays : 99999) ||
          a.motorKey.localeCompare(b.motorKey)
        );
      });

      const byKey = {};
      const matCounts = {};
      scopedList.forEach(function (m) {
        byKey[m.motorKey] = m;
        matCounts[m.material] = (matCounts[m.material] || 0) + 1;
      });
      const matKeys = Object.keys(matCounts).sort(function (a, b) {
        return matCounts[b] - matCounts[a] || a.localeCompare(b);
      });

      const result = {
        motorsBothCount: motorsBothCount,
        motors2526Count: motors2526Count,
        motors2627Count: motors2627Count,
        motorsSharedBothCount: motorsSharedBothCount,
        visits2526Total: visits2526Total,
        visits2627Total: visits2627Total,
        visitsBothTotal: visitsBothTotal,
        list: scopedList,
        byKey: byKey,
        matCounts: matCounts,
        matKeys: matKeys
      };
      mepScopedCache.map[cachePeriod] = result;
      return result;
    }

    function buildMepComplianceCardHtml(dataBoth) {
      const base2526 = dataBoth.visits2526Total || 393;
      const actual2627 = dataBoth.visits2627Total || 0;
      const marginUnderMeta = base2526 - actual2627;
      const usedRatioPct = base2526 > 0 ? ((actual2627 / base2526) * 100) : 0;
      const complianceMarginPct = base2526 > 0 ? Math.max(0, ((base2526 - actual2627) / base2526) * 100) : 0;
      const usedPctFmt = usedRatioPct.toFixed(1).replace(/\.0$/, '') + '%';
      const compliancePctFmt = complianceMarginPct.toFixed(1).replace(/\.0$/, '') + '%';
      const barFillPct = Math.min(100, Math.max(2, Number(usedRatioPct.toFixed(1))));

      let stateCls = 'is-ok';
      let statusBadgeTxt = '✓ En Cumplimiento · Meta < ' + base2526 + ' Renovaciones';
      if (actual2627 >= base2526) {
        stateCls = 'is-over';
        statusBadgeTxt = '⚠ Meta Superada · ≥ ' + base2526 + ' Renovaciones';
      } else if (usedRatioPct >= 85) {
        stateCls = 'is-warn';
        statusBadgeTxt = 'En Cumplimiento · Próximo al límite (< ' + base2526 + ')';
      }

      const marginDisplayVal = marginUnderMeta > 0
        ? ('−' + marginUnderMeta)
        : (marginUnderMeta === 0 ? '0' : ('+' + Math.abs(marginUnderMeta)));
      const marginDisplayLbl = marginUnderMeta > 0
        ? ('Debajo del límite (' + base2526 + ')')
        : 'Sobre el límite';

      const q25 = Math.round(base2526 * 0.25);
      const q50 = Math.round(base2526 * 0.50);
      const q75 = Math.round(base2526 * 0.75);
      const marginPillCls = stateCls === 'is-over'
        ? 'is-margin-over'
        : (stateCls === 'is-warn' ? 'is-margin-warn' : 'is-margin-ok');
      const marginDotCol = stateCls === 'is-over'
        ? '#DC2626'
        : (stateCls === 'is-warn' ? '#D97706' : '#16A34A');
      const usedInsideLbl = usedRatioPct >= 8 ? (usedPctFmt + ' (' + actual2627 + ')') : '';
      const marginInsideLbl = complianceMarginPct >= 18
        ? (compliancePctFmt + ' Margen Disponible (' + Math.max(0, marginUnderMeta) + ' Renovaciones)')
        : (complianceMarginPct >= 8 ? compliancePctFmt : '');

      return (
        '<div class="mep-compliance-card">' +
        '<div class="mep-compliance-top">' +
        '<div class="mep-compliance-title-wrap">' +
        '<h3 class="mep-compliance-title">Cumplimiento Meta de Renovaciones · Gestión MEP 26-27</h3>' +
        '</div>' +
        '<span class="mep-compliance-status-pill ' + stateCls + '">' + escapeHtml(statusBadgeTxt) + '</span>' +
        '</div>' +
        '<div class="mep-compliance-metrics-grid">' +
        '<div class="mep-compliance-cell">' +
        '<div class="mep-compliance-actual-box">' +
        '<span class="mep-compliance-pct-num">' + actual2627 + '</span>' +
        '<span class="mep-compliance-pct-sub">Acumulado MEP 26-27</span>' +
        '</div>' +
        '</div>' +
        '<div class="mep-compliance-cell">' +
        '<span class="mep-compliance-val">&lt; ' + base2526 + '</span>' +
        '<span class="mep-compliance-lbl">Meta Máxima (Ref. 25-26)</span>' +
        '</div>' +
        '<div class="mep-compliance-cell">' +
        '<span class="mep-compliance-val" style="color:' + (marginUnderMeta > 0 ? '#15803D' : '#B91C1C') + ';">' + escapeHtml(marginDisplayVal) + '</span>' +
        '<span class="mep-compliance-lbl">' + escapeHtml(marginDisplayLbl) + '</span>' +
        '</div>' +
        '<div class="mep-compliance-cell">' +
        '<div class="mep-compliance-pct-box ' + stateCls + '">' +
        '<span class="mep-compliance-pct-num">' + escapeHtml(compliancePctFmt) + '</span>' +
        '<span class="mep-compliance-pct-sub">Cumplimiento Meta</span>' +
        '</div>' +
        '</div>' +
        '</div>' +
        '<div class="mep-compliance-bar-section">' +
        '<div class="mep-compliance-gauge" role="progressbar" aria-valuenow="' + actual2627 + '" aria-valuemin="0" aria-valuemax="' + base2526 + '">' +
        '<span class="mep-gauge-tick" style="left:25%;"></span>' +
        '<span class="mep-gauge-tick" style="left:50%;"></span>' +
        '<span class="mep-gauge-tick" style="left:75%;"></span>' +
        '<div class="mep-gauge-seg-used ' + stateCls + '" style="width:' + barFillPct + '%;">' + escapeHtml(usedInsideLbl) + '</div>' +
        (actual2627 < base2526
          ? ('<div class="mep-gauge-seg-margin ' + stateCls + '">' + escapeHtml(marginInsideLbl) + '</div>')
          : '') +
        '</div>' +
        '<div class="mep-compliance-scale">' +
        '<span>0% (0)</span>' +
        '<span>25% (' + q25 + ')</span>' +
        '<span>50% (' + q50 + ')</span>' +
        '<span>75% (' + q75 + ')</span>' +
        '<span class="mep-compliance-scale-limit">100% · Límite &lt; ' + base2526 + '</span>' +
        '</div>' +
        '<div class="mep-compliance-bottom-grid">' +
        '<div class="mep-gauge-summary-card is-used">' +
        '<div class="mep-gauge-summary-left">' +
        '<span class="mep-gauge-dot" style="background:#0051BA;"></span>' +
        '<div class="mep-gauge-summary-texts">' +
        '<span class="mep-gauge-summary-title">Acumulado Gestión MEP 26-27</span>' +
        '<span class="mep-gauge-summary-sub">Avance Gestion Actual MEP 26-27</span>' +
        '</div>' +
        '</div>' +
        '<div class="mep-gauge-summary-badges">' +
        '<span class="mep-gauge-val-pill is-blue-soft">' + actual2627 + (actual2627 === 1 ? ' Renovación' : ' Renovaciones') + '</span>' +
        '<span class="mep-gauge-val-pill is-blue-solid">' + escapeHtml(usedPctFmt) + '</span>' +
        '</div>' +
        '</div>' +
        '<div class="mep-gauge-summary-card ' + marginPillCls + '">' +
        '<div class="mep-gauge-summary-left">' +
        '<span class="mep-gauge-dot" style="background:' + marginDotCol + ';"></span>' +
        '<div class="mep-gauge-summary-texts">' +
        '<span class="mep-gauge-summary-title">Margen a Favor · Meta &lt; ' + base2526 + '</span>' +
        '<span class="mep-gauge-summary-sub">' +
        (marginUnderMeta > 0
          ? (marginUnderMeta + ' Renovaciones por Debajo de la Gestión MEP 25-26 Anterior')
          : 'Límite de la gestión 25-26 alcanzado o superado') +
        '</span>' +
        '</div>' +
        '</div>' +
        '<div class="mep-gauge-summary-badges">' +
        (marginUnderMeta > 0 ? ('<span class="mep-gauge-val-pill is-green-soft">−' + marginUnderMeta + ' bajo meta</span>') : '') +
        '<span class="mep-gauge-val-pill ' + (stateCls === 'is-over' ? 'is-over-solid' : (stateCls === 'is-warn' ? 'is-warn-solid' : 'is-green-solid')) + '">' + escapeHtml(compliancePctFmt) + '</span>' +
        '</div>' +
        '</div>' +
        '</div>' +
        '</div>' +
        '</div>'
      );
    }

    function buildMepOverviewCardHtml() {
      const dataBoth = getScopedMepMotors('BOTH');

      function buildTallerPeriodKpi(title, motorsCnt, renovCnt, targetPeriod, isTotal) {
        return (
          '<button type="button" class="surface-card mep-equipo-kpi-card' + (isTotal ? ' is-total is-active' : '') + '" data-taller-mep-period="' + escapeHtml(targetPeriod) + '">' +
          '<div class="mep-equipo-kpi-header">' +
          '<span class="mep-equipo-kpi-title">' + escapeHtml(title) + '</span>' +
          '</div>' +
          '<div class="mep-equipo-kpi-body">' +
          '<div class="mep-equipo-kpi-col">' +
          '<span class="mep-equipo-kpi-num">' + motorsCnt + '</span>' +
          '<span class="mep-equipo-kpi-lbl">Motores</span>' +
          '</div>' +
          '<div class="mep-equipo-kpi-col is-highlight-col">' +
          '<div class="mep-equipo-renov-highlight">' +
          '<span class="mep-equipo-renov-num">' + renovCnt + '</span>' +
          '<span class="mep-equipo-renov-lbl">Renovaciones</span>' +
          '</div>' +
          '</div>' +
          '</div>' +
          '</button>'
        );
      }

      return (
        '<article class="module-summary-window is-full-row tabular">' +
        '<div class="summary-win-header" style="align-items:center;">' +
        '<div class="summary-win-title-wrap">' +
        '<div class="summary-win-icon" aria-hidden="true">' +
        '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">' +
        '<circle cx="12" cy="12" r="3"></circle>' +
        '<path d="M19.4 15a1.65 1.65 0 0 0 .33 1.82l.06.06a2 2 0 0 1 0 2.83 2 2 0 0 1-2.83 0l-.06-.06a1.65 1.65 0 0 0-1.82-.33 1.65 1.65 0 0 0-1 1.51V21a2 2 0 0 1-2 2 2 2 0 0 1-2-2v-.09A1.65 1.65 0 0 0 9 19.4a1.65 1.65 0 0 0-1.82.33l-.06.06a2 2 0 0 1-2.83 0 2 2 0 0 1 0-2.83l.06-.06a1.65 1.65 0 0 0 .33-1.82 1.65 1.65 0 0 0-1.51-1H3a2 2 0 0 1-2-2 2 2 0 0 1 2-2h.09A1.65 1.65 0 0 0 4.6 9a1.65 1.65 0 0 0-.33-1.82l-.06-.06a2 2 0 0 1 0-2.83 2 2 0 0 1 2.83 0l.06.06a1.65 1.65 0 0 0 1.82.33H9a1.65 1.65 0 0 0 1-1.51V3a2 2 0 0 1 2-2 2 2 0 0 1 2 2v.09a1.65 1.65 0 0 0 1 1.51 1.65 1.65 0 0 0 1.82-.33l.06-.06a2 2 0 0 1 2.83 0 2 2 0 0 1 0 2.83l-.06.06a1.65 1.65 0 0 0-.33 1.82V9a1.65 1.65 0 0 0 1.51 1H21a2 2 0 0 1 2 2 2 2 0 0 1-2 2h-.09a1.65 1.65 0 0 0-1.51 1z"></path>' +
        '</svg>' +
        '</div>' +
        '<div>' +
        '<h2 class="summary-win-heading" style="font-size:16.5px;font-weight:600;">Gestión Renovación MEP</h2>' +
        '<p class="summary-win-sub">Periodos MEP 25-26 y MEP 26-27</p>' +
        '</div>' +
        '</div>' +
        '<button type="button" class="mep-dots-action-btn" style="height:36px;padding:0 16px;" data-open-module="mep">Abrir Gestión MEP →</button>' +
        '</div>' +
        '<div class="taller-mep-full-body">' +
        '<div class="taller-mep-full-kpis">' +
        buildTallerPeriodKpi('Gestión MEP 25-26', dataBoth.motors2526Count, dataBoth.visits2526Total, '25-26', false) +
        buildTallerPeriodKpi('Gestión MEP 26-27', dataBoth.motors2627Count, dataBoth.visits2627Total, '26-27', false) +
        buildTallerPeriodKpi('Total Historial MEP', dataBoth.motorsBothCount, dataBoth.visitsBothTotal, 'BOTH', true) +
        '</div>' +
        buildMepComplianceCardHtml(dataBoth) +
        '</div>' +
        '</article>'
      );
    }

    function buildMepSectionsSummaryHtml(dataBoth) {
      function buildResumenIndicatorHtml(title, motorsCnt, renovCnt, targetPeriod, isTotal) {
        return (
          '<button type="button" class="surface-card mep-equipo-kpi-card' + (isTotal ? ' is-total is-active' : '') + '" data-mep-open-sec="renovaciones" data-mep-open-period="' + escapeHtml(targetPeriod) + '">' +
          '<div class="mep-equipo-kpi-header">' +
          '<span class="mep-equipo-kpi-title">' + escapeHtml(title) + '</span>' +
          '</div>' +
          '<div class="mep-equipo-kpi-body">' +
          '<div class="mep-equipo-kpi-col">' +
          '<span class="mep-equipo-kpi-num">' + motorsCnt + '</span>' +
          '<span class="mep-equipo-kpi-lbl">Motores</span>' +
          '</div>' +
          '<div class="mep-equipo-kpi-col is-highlight-col">' +
          '<div class="mep-equipo-renov-highlight">' +
          '<span class="mep-equipo-renov-num">' + renovCnt + '</span>' +
          '<span class="mep-equipo-renov-lbl">Renovaciones</span>' +
          '</div>' +
          '</div>' +
          '</div>' +
          '</button>'
        );
      }

      return (
        '<div class="surface-card mep-resumen-main-card tabular">' +
        '<div class="mep-resumen-header">' +
        '<div class="mep-resumen-titles">' +
        '<h2 class="mep-resumen-heading">Resumen General · Gestión Renovación MEP</h2>' +
        '<p class="mep-resumen-sub">Periodos MEP 25-26 y MEP 26-27</p>' +
        '</div>' +
        '<div class="mep-resumen-actions">' +
        '<button type="button" class="mep-dots-action-btn is-secondary" style="height:38px;padding:0 16px;" data-open-mep-section="renovaciones" data-open-renov-mode="puntos">Gráfica Cantidad de Renovaciones →</button>' +
        '<button type="button" class="mep-dots-action-btn" style="height:38px;padding:0 16px;" data-open-mep-section="renovaciones" data-open-renov-mode="numeros">Historial Renovaciones →</button>' +
        '</div>' +
        '</div>' +
        '<div class="mep-resumen-body-fill">' +
        '<div class="mep-resumen-kpis-stage">' +
        buildResumenIndicatorHtml('Gestión MEP 25-26', dataBoth.motors2526Count, dataBoth.visits2526Total, '25-26', false) +
        buildResumenIndicatorHtml('Gestión MEP 26-27', dataBoth.motors2627Count, dataBoth.visits2627Total, '26-27', false) +
        buildResumenIndicatorHtml('Total Historial MEP', dataBoth.motorsBothCount, dataBoth.visitsBothTotal, 'BOTH', true) +
        '</div>' +
        buildMepComplianceCardHtml(dataBoth) +
        '</div>' +
        '</div>'
      );
    }

    function renderMepModule() {
      if (state.mepSection === 'mensual' || state.mepSection === 'comparativa') {
        state.mepSection = 'renovaciones';
      }
      const section = state.mepSection || 'resumen';
      const period = state.mepPeriod || 'BOTH';
      const scoped = getScopedMepMotors(period);
      const dataBoth = period === 'BOTH' ? scoped : getScopedMepMotors('BOTH');

      const subtabCountEl = document.getElementById('mepSubtabHistorialCount');
      if (subtabCountEl) subtabCountEl.textContent = String(scoped.motorsBothCount);

      // Sincronizar sub-pestañas superiores
      document.querySelectorAll('[data-mep-section]').forEach(function (btn) {
        if (btn.getAttribute('role') !== 'tab') return;
        const active = btn.getAttribute('data-mep-section') === section;
        btn.classList.toggle('is-active', active);
        btn.setAttribute('aria-selected', active ? 'true' : 'false');
      });

      const secResumenEl = document.getElementById('mepSectionResumen');
      const sharedPeriodCardEl = document.getElementById('mepSharedPeriodCard');
      const indicatorsStripEl = document.getElementById('mepEquiposIndicatorsStrip');
      const secRenovEl = document.getElementById('mepSectionRenovaciones');
      const backBtnEl = document.getElementById('mepBackToResumenBtn');

      const isResumen = section === 'resumen';

      if (secResumenEl) secResumenEl.hidden = !isResumen;
      if (sharedPeriodCardEl) sharedPeriodCardEl.hidden = isResumen;
      if (indicatorsStripEl) indicatorsStripEl.hidden = isResumen;
      if (secRenovEl) secRenovEl.hidden = section !== 'renovaciones';
      if (backBtnEl) backBtnEl.hidden = isResumen;

      // Renderizar cuadrícula de 3 tarjetas rectangulares de resumen solo cuando está visible
      const summaryGridEl = document.getElementById('mepSectionsSummaryGrid');
      if (isResumen && summaryGridEl) {
        if (summaryGridEl._cachedDataRef !== dataBoth) {
          summaryGridEl.innerHTML = buildMepSectionsSummaryHtml(dataBoth);
          summaryGridEl._cachedDataRef = dataBoth;
        }
      }

      const cBoth = document.getElementById('mepPeriodCountBoth');
      const c2526 = document.getElementById('mepPeriodCount2526');
      const c2627 = document.getElementById('mepPeriodCount2627');
      if (cBoth) cBoth.textContent = String(scoped.motorsBothCount);
      if (c2526) c2526.textContent = String(scoped.motors2526Count);
      if (c2627) c2627.textContent = String(scoped.motors2627Count);

      // Actualizar indicadores superiores de Equipos Renovados por Periodo y Total
      const kpiEq2526 = document.getElementById('mepKpiEquipos2526');
      const kpiEq2627 = document.getElementById('mepKpiEquipos2627');
      const kpiEqTotal = document.getElementById('mepKpiEquiposTotal');
      const kpiEnv2526 = document.getElementById('mepKpiEnvios2526');
      const kpiEnv2627 = document.getElementById('mepKpiEnvios2627');
      const kpiEnvTotal = document.getElementById('mepKpiEnviosTotal');
      const kpiCard2526 = document.getElementById('mepKpiCard2526');
      const kpiCard2627 = document.getElementById('mepKpiCard2627');
      const kpiCardTotal = document.getElementById('mepKpiCardTotal');

      if (kpiEq2526) kpiEq2526.textContent = String(scoped.motors2526Count);
      if (kpiEq2627) kpiEq2627.textContent = String(scoped.motors2627Count);
      if (kpiEqTotal) kpiEqTotal.textContent = String(scoped.motorsBothCount);
      if (kpiEnv2526) kpiEnv2526.textContent = String(scoped.visits2526Total);
      if (kpiEnv2627) kpiEnv2627.textContent = String(scoped.visits2627Total);
      if (kpiEnvTotal) kpiEnvTotal.textContent = String(scoped.visitsBothTotal);
      if (kpiCard2526) kpiCard2526.classList.toggle('is-active', period === '25-26');
      if (kpiCard2627) kpiCard2627.classList.toggle('is-active', period === '26-27');
      if (kpiCardTotal) kpiCardTotal.classList.toggle('is-active', period === 'BOTH');

      document.querySelectorAll('[data-mep-period]').forEach(function (btn) {
        const active = btn.getAttribute('data-mep-period') === period;
        btn.classList.toggle('is-active', active);
        btn.setAttribute('aria-selected', active ? 'true' : 'false');
      });

      document.querySelectorAll('[data-mep-freq]').forEach(function (btn) {
        btn.classList.toggle('is-active', btn.getAttribute('data-mep-freq') === state.mepFreqFilter);
      });

      const sectionNamesMap = {
        resumen: 'Vista Resumen',
        renovaciones: 'Renovaciones por Motor'
      };
      const periodLabelMap = {
        BOTH: 'Historial MEP Completo',
        '25-26': 'Gestión Renovación MEP 25-26',
        '26-27': 'Gestión Renovación MEP 26-27'
      };
      const periodDescMap = {
        BOTH: 'Periodos MEP 25-26 y MEP 26-27',
        '25-26': 'Datos filtrados únicamente para el periodo Gestión Renovación MEP 25-26.',
        '26-27': 'Datos filtrados únicamente para el periodo Gestión Renovación MEP 26-27.'
      };

      const activeHeadingEl = document.getElementById('mepActiveSubtabHeading');
      if (activeHeadingEl) {
        activeHeadingEl.textContent = sectionNamesMap[section] || sectionNamesMap.renovaciones;
      }

      const secSubEl = document.getElementById('mepActiveSectionSubtitle');
      if (secSubEl) {
        secSubEl.textContent = sectionNamesMap[section] || 'Vista Resumen';
      }
      const topSubEl = document.getElementById('mepActivePeriodSubtitle');
      if (topSubEl) {
        topSubEl.textContent = isResumen
          ? 'Periodos MEP 25-26 y MEP 26-27'
          : (periodLabelMap[period] || periodLabelMap.BOTH);
      }
      const descEl = document.getElementById('mepPeriodDescription');
      if (descEl) descEl.textContent = periodDescMap[period] || periodDescMap.BOTH;

      if (isResumen) {
        if (state.mepDotsFullscreen) {
          state.mepDotsFullscreen = false;
          const svgBoxResetEl = document.getElementById('mepMotorsDotsSvgBox');
          if (svgBoxResetEl) svgBoxResetEl.classList.remove('is-graph-only-fullscreen');
        }
        return;
      }

      const clearBtn = document.getElementById('mepStep1ClearSearchBtn');
      if (clearBtn) clearBtn.hidden = !(state.mepMotorSearch && state.mepMotorSearch.length > 0);
      const clearSerieBtn = document.getElementById('mepStep1ClearSerieBtn');
      if (clearSerieBtn) clearSerieBtn.hidden = !(state.mepSerieSearch && state.mepSerieSearch.length > 0);

      const matInEl = document.getElementById('mepStep1SearchInput');
      if (matInEl && document.activeElement !== matInEl && matInEl.value !== (state.mepMotorSearch || '')) {
        matInEl.value = state.mepMotorSearch || '';
      }
      const serInEl = document.getElementById('mepStep1SerieInput');
      if (serInEl && document.activeElement !== serInEl && serInEl.value !== (state.mepSerieSearch || '')) {
        serInEl.value = state.mepSerieSearch || '';
      }

      // Poblar selector de Material SAP y datalist de autocompletado de Materiales para el periodo activo
      const matCounts = scoped.matCounts;
      const matKeys = scoped.matKeys;
      if (state.mepMaterialFilter !== 'ALL' && !matCounts[state.mepMaterialFilter]) {
        state.mepMaterialFilter = 'ALL';
      }
      const matSelectEl = document.getElementById('mepMaterialFilterSelect');
      if (matSelectEl) {
        if (matSelectEl._renderedPeriod !== period) {
          matSelectEl.innerHTML =
            '<option value="ALL">Visualizar Todos los Materiales</option>' +
            matKeys
              .map(function (mk) {
                return (
                  '<option value="' + escapeHtml(mk) + '">Material ' + escapeHtml(mk) + ' (' + matCounts[mk] + (matCounts[mk] === 1 ? ' motor' : ' motores') + ')</option>'
                );
              })
              .join('');
          matSelectEl._renderedPeriod = period;
        }
        matSelectEl.value = state.mepMaterialFilter;
      }

      const matDatalistEl = document.getElementById('mepMaterialSearchDatalist');
      if (matDatalistEl && matDatalistEl._renderedPeriod !== period) {
        matDatalistEl.innerHTML = matKeys
          .map(function (mk) {
            return '<option value="' + escapeHtml(mk) + '">Material ' + escapeHtml(mk) + ' (' + matCounts[mk] + (matCounts[mk] === 1 ? ' motor' : ' motores') + ')</option>';
          })
          .join('');
        matDatalistEl._renderedPeriod = period;
      }

      const qMat = normalizeMepMatQuery(state.mepMotorSearch);
      const qSer = normalizeMepSerieQuery(state.mepSerieSearch);

      const serieDatalistEl = document.getElementById('mepSerieSearchDatalist');
      if (serieDatalistEl) {
        const serDlKey = period + '::' + state.mepMaterialFilter + '::' + qMat;
        if (serieDatalistEl._renderedKey !== serDlKey) {
          const seenSeries = {};
          const serieOptions = [];
          scoped.list.forEach(function (m) {
            if (state.mepMaterialFilter !== 'ALL' && m.material !== state.mepMaterialFilter) return;
            if (qMat && String(m.material || '').toLowerCase().indexOf(qMat) === -1) return;
            if (!m.serie || seenSeries[m.serie]) return;
            seenSeries[m.serie] = true;
            serieOptions.push(
              '<option value="' + escapeHtml(m.serie) + '">Serie ' + escapeHtml(m.serie) + ' · Mat. ' + escapeHtml(m.material) + '</option>'
            );
          });
          serieDatalistEl.innerHTML = serieOptions.join('');
          serieDatalistEl._renderedKey = serDlKey;
        }
      }

      // Base filtrada por Número de Material y/o Número de Serie
      const baseFiltered = scoped.list.filter(matchesMepMotorFilters);

      let cntRepeats = 0;
      let cntThreePlus = 0;
      let cntSingle = 0;
      baseFiltered.forEach(function (m) {
        if (m.totalVisits >= 2) cntRepeats++;
        if (m.totalVisits >= 3) cntThreePlus++;
        if (m.totalVisits === 1) cntSingle++;
      });

      const fcAllEl = document.getElementById('mepFreqCountAll');
      const fcRepEl = document.getElementById('mepFreqCountRepeats');
      const fc3El = document.getElementById('mepFreqCountThreePlus');
      const fc1El = document.getElementById('mepFreqCountSingle');
      if (fcAllEl) fcAllEl.textContent = String(baseFiltered.length);
      if (fcRepEl) fcRepEl.textContent = String(cntRepeats);
      if (fc3El) fc3El.textContent = String(cntThreePlus);
      if (fc1El) fc1El.textContent = String(cntSingle);

      // Aplicar filtro numérico de cantidad de renovaciones (si una búsqueda por Material o Serie tiene resultados en "Todos" pero 0 en un filtro activo, pasar a "Todos")
      let filteredMotors = baseFiltered.filter(function (m) {
        if (state.mepFreqFilter === 'repeats') return m.totalVisits >= 2;
        if (state.mepFreqFilter === 'three_plus') return m.totalVisits >= 3;
        if (state.mepFreqFilter === 'single') return m.totalVisits === 1;
        return true;
      });
      if ((qMat || qSer) && baseFiltered.length > 0 && filteredMotors.length === 0 && state.mepFreqFilter !== 'all') {
        state.mepFreqFilter = 'all';
        filteredMotors = baseFiltered.slice();
        document.querySelectorAll('[data-mep-freq]').forEach(function (btn) {
          btn.classList.toggle('is-active', btn.getAttribute('data-mep-freq') === 'all');
        });
      }

      const renovMode = state.mepRenovMode || 'puntos';
      document.querySelectorAll('[data-mep-renov-mode]').forEach(function (btn) {
        btn.classList.toggle('is-active', btn.getAttribute('data-mep-renov-mode') === renovMode);
      });

      const overviewTitleEl = document.getElementById('mepOverviewChartTitle');
      if (overviewTitleEl) {
        if (renovMode === 'puntos') {
          const periodSuffix = period === 'BOTH'
            ? 'Gestión MEP Completo'
            : ('Gestión MEP ' + period);
          overviewTitleEl.textContent = 'Gráfica Cantidad de Renovaciones · ' + periodSuffix;
        } else if (period === 'BOTH') {
          overviewTitleEl.textContent = 'Renovaciones por Motor · Historial Completo Renovaciones MEP';
        } else {
          overviewTitleEl.textContent = 'Renovaciones por Motor · Historial Renovaciones (MEP ' + period + ')';
        }
      }

      // Asegurar motor activo válido dentro del periodo elegido
      const byKey = scoped.byKey;
      if (!state.mepSelectedMotorKey || !byKey[state.mepSelectedMotorKey]) {
        state.mepSelectedMotorKey = filteredMotors[0]
          ? filteredMotors[0].motorKey
          : (scoped.list[0] ? scoped.list[0].motorKey : '');
      }

      // Calcular paginación para evitar desplazamiento vertical largo
      const totalItems = filteredMotors.length;
      const pageSize = state.mepPageSize > 0 ? state.mepPageSize : Math.max(1, totalItems);
      const totalPages = Math.max(1, Math.ceil(totalItems / pageSize));
      if (state.mepPage > totalPages) state.mepPage = totalPages;
      if (state.mepPage < 1) state.mepPage = 1;

      const startIdx = totalItems === 0 ? 0 : (state.mepPage - 1) * pageSize;
      const endIdx = Math.min(totalItems, startIdx + pageSize);
      const pageMotors = filteredMotors.slice(startIdx, endIdx);

      function buildPagerButtonsHtml() {
        if (totalItems === 0) return '<span class="mep-pager-info">0 motores</span>';
        const rangeTxt = '<span class="mep-pager-info">Mostrando <strong>' + (startIdx + 1) + '–' + endIdx + '</strong> de <strong>' + totalItems + '</strong></span>';
        if (totalPages <= 1) return rangeTxt;

        const pages = [];
        for (let p = 1; p <= totalPages; p++) {
          if (p === 1 || p === totalPages || Math.abs(p - state.mepPage) <= 1) {
            pages.push(p);
          } else if (pages[pages.length - 1] !== '...') {
            pages.push('...');
          }
        }

        const btns = pages
          .map(function (p) {
            if (p === '...') return '<span class="mep-pager-info" style="margin:0 2px;">…</span>';
            return (
              '<button type="button" class="mep-pager-btn' + (p === state.mepPage ? ' is-active' : '') + '" data-mep-page="' + p + '">' + p + '</button>'
            );
          })
          .join('');

        return (
          rangeTxt +
          '<button type="button" class="mep-pager-btn" data-mep-page="' + (state.mepPage - 1) + '"' + (state.mepPage <= 1 ? ' disabled' : '') + ' aria-label="Página anterior">‹</button>' +
          btns +
          '<button type="button" class="mep-pager-btn" data-mep-page="' + (state.mepPage + 1) + '"' + (state.mepPage >= totalPages ? ' disabled' : '') + ' aria-label="Página siguiente">›</button>'
        );
      }

      // Sincronizar modo Pantalla Completa (SOLO LA GRÁFICA)
      if (renovMode !== 'puntos' && state.mepDotsFullscreen) {
        state.mepDotsFullscreen = false;
      }
      const isDotsFs = !!(renovMode === 'puntos' && state.mepDotsFullscreen);

      // Mantener sincronizado el equipo seleccionado con los equipos visibles para que la Evolución Mensual abajo siempre muestre el equipo activo
      const visibleMotorsPool = isDotsFs ? filteredMotors : pageMotors;
      if (visibleMotorsPool.length > 0 && !visibleMotorsPool.some(function (m) { return m.motorKey === state.mepSelectedMotorKey; })) {
        state.mepSelectedMotorKey = visibleMotorsPool[0].motorKey;
      }
      const activeMotorForRenov = visibleMotorsPool.length > 0 ? byKey[state.mepSelectedMotorKey] : null;

      const svgBoxFsEl = document.getElementById('mepMotorsDotsSvgBox');
      if (svgBoxFsEl) svgBoxFsEl.classList.toggle('is-graph-only-fullscreen', isDotsFs);

      const fsBtnEl = document.getElementById('mepToggleDotsFullscreenBtn');
      if (fsBtnEl) {
        fsBtnEl.hidden = renovMode !== 'puntos';
      }

      const pagerTopEl = document.getElementById('mepRenovPagerTop');
      const pagerBotEl = document.getElementById('mepRenovPagerBottom');
      const pagerHtml = buildPagerButtonsHtml();
      if (pagerTopEl) {
        pagerTopEl.innerHTML = pagerHtml;
      }
      if (pagerBotEl) {
        const ps = state.mepPageSize;
        pagerBotEl.innerHTML =
          '<div class="mep-pagesize-group">' +
          '<span>Motores por vista:</span>' +
          '<button type="button" class="mep-pager-btn' + (ps === 30 ? ' is-active' : '') + '" data-mep-pagesize="30">30</button>' +
          '<button type="button" class="mep-pager-btn' + (ps === 60 ? ' is-active' : '') + '" data-mep-pagesize="60">60</button>' +
          '<button type="button" class="mep-pager-btn' + (ps === 0 ? ' is-active' : '') + '" data-mep-pagesize="0">Todos</button>' +
          '</div>' +
          '<div class="mep-pager-bar">' + pagerHtml + '</div>';
      }

      // Alternar visibilidad entre Vista Numérica y Gráfica por Puntos
      const barsCanvas = document.getElementById('mepMotorsBarsChart');
      const dotsViewEl = document.getElementById('mepMotorsDotsView');
      if (barsCanvas) barsCanvas.hidden = renovMode !== 'numeros';
      if (dotsViewEl) dotsViewEl.hidden = renovMode !== 'puntos';

      // Renderizar únicamente la vista activa dentro de Renovaciones por Motor
      if (renovMode === 'numeros') {
        if (barsCanvas) {
          if (!pageMotors.length) {
            barsCanvas.innerHTML =
              '<div class="empty-state" style="grid-column:1 / -1;padding:36px 20px;">' +
              '<strong>No hay motores con ese criterio en ' + escapeHtml(periodLabelMap[period]) + '</strong>' +
              '<span>Prueba cambiando a "Todos" o limpiando el filtro de Material / búsqueda.</span>' +
              '</div>';
          } else {
            barsCanvas.innerHTML = pageMotors
              .map(function (m) {
                const isSel = m.motorKey === state.mepSelectedMotorKey;
                const boxCls = m.totalVisits >= 3 ? ' is-3plus' : (m.totalVisits === 2 ? ' is-2' : '');
                const lastV = m.visits[m.visits.length - 1] || {};
                const unitWord = m.totalVisits === 1 ? 'Renovación' : 'Renovaciones';

                let cellsHtml = '';
                if (period === 'BOTH') {
                  const gapTxt = m.minGapDays !== null ? (m.minGapDays + 'd') : '—';
                  const gapCls = m.minGapDays === null
                    ? ' is-muted'
                    : (m.minGapDays <= 90 ? ' is-alert' : '');
                  const c25Cls = m.count2526 === 0 ? ' is-muted' : '';
                  const c26Cls = m.count2627 === 0 ? ' is-muted' : '';
                  cellsHtml =
                    '<div class="mep-num-mini-cell"><span class="mep-num-mini-val' + c25Cls + '">' + m.count2526 + '</span><span class="mep-num-mini-lbl">MEP 25-26</span></div>' +
                    '<div class="mep-num-mini-cell"><span class="mep-num-mini-val' + c26Cls + '">' + m.count2627 + '</span><span class="mep-num-mini-lbl">MEP 26-27</span></div>' +
                    '<div class="mep-num-mini-cell"><span class="mep-num-mini-val' + gapCls + '">' + escapeHtml(gapTxt) + '</span><span class="mep-num-mini-lbl">Mín. planta</span></div>';
                } else {
                  const otherCnt = Math.max(0, m.totalVisits - m.rebobinadosCount);
                  const rebCls = m.rebobinadosCount === 0 ? ' is-muted' : '';
                  const othCls = otherCnt === 0 ? ' is-muted' : '';
                  let thirdVal = '—';
                  let thirdLbl = 'Días taller';
                  let thirdCls = ' is-muted';
                  if (m.minGapDays !== null) {
                    thirdVal = m.minGapDays + 'd';
                    thirdLbl = 'Mín. planta';
                    thirdCls = m.minGapDays <= 90 ? ' is-alert' : '';
                  } else if (lastV.diasReparacion !== null && lastV.diasReparacion !== undefined) {
                    thirdVal = lastV.diasReparacion + 'd';
                    thirdCls = '';
                  } else if (lastV.elapsedOpenDays !== null && lastV.elapsedOpenDays !== undefined) {
                    thirdVal = lastV.elapsedOpenDays + 'd*';
                    thirdCls = '';
                  }
                  cellsHtml =
                    '<div class="mep-num-mini-cell"><span class="mep-num-mini-val' + rebCls + '">' + m.rebobinadosCount + '</span><span class="mep-num-mini-lbl">Rebob.</span></div>' +
                    '<div class="mep-num-mini-cell"><span class="mep-num-mini-val' + othCls + '">' + otherCnt + '</span><span class="mep-num-mini-lbl">Mtto./Gral.</span></div>' +
                    '<div class="mep-num-mini-cell"><span class="mep-num-mini-val' + thirdCls + '">' + escapeHtml(thirdVal) + '</span><span class="mep-num-mini-lbl">' + escapeHtml(thirdLbl) + '</span></div>';
                }

                return (
                  '<article class="mep-num-motor-card tabular' + (isSel ? ' is-selected' : '') + '" data-mep-select-motor="' + escapeHtml(m.motorKey) + '">' +
                  '<div class="mep-num-card-top">' +
                  '<button type="button" class="mep-num-serie-btn tabular" data-mep-scroll-mensual="1" data-mep-select-motor="' + escapeHtml(m.motorKey) + '">Serie ' + escapeHtml(m.serie) + '</button>' +
                  '<span class="mep-num-mat-chip">Mat. ' + escapeHtml(m.material) + '</span>' +
                  '</div>' +
                  '<div class="mep-num-hero-band">' +
                  '<div class="mep-num-total-box' + boxCls + '" title="' + m.totalVisits + ' ' + unitWord + '">' +
                  '<span class="mep-num-big-digit">' + m.totalVisits + '</span>' +
                  '<span class="mep-num-unit-lbl">' + unitWord + '</span>' +
                  '</div>' +
                  '</div>' +
                  '<div class="mep-num-cells-row">' + cellsHtml + '</div>' +
                  '</article>'
                );
              })
              .join('');
          }
        }
      } else {
        // Renderizar MODO 2: Gráfica Interactiva por Puntos (en Pantalla Completa muestra SOLO toda la gráfica)
        const dotsMotorsList = isDotsFs ? filteredMotors : pageMotors;
        renderRenovacionesDotsChart(dotsMotorsList, activeMotorForRenov, period, periodLabelMap[period], isDotsFs);
      }

      // Renderizar siempre debajo la Información y Gráfica de Evolución Mensual del equipo seleccionado
      renderStep1SingleMotorCharts(scoped.list, activeMotorForRenov, period, 'renovaciones', filteredMotors);
    }

    function normalizeMepMatQuery(raw) {
      return String(raw || '')
        .trim()
        .toLowerCase()
        .replace(/^(n[°º]?\s*de\s*material|n[°º]?\s*material|material|mat\.?|n[°º]?\s*mat\.?|#)\s*/i, '')
        .trim();
    }

    function normalizeMepSerieQuery(raw) {
      return String(raw || '')
        .trim()
        .toLowerCase()
        .replace(/^(n[°º]?\s*de\s*serie|n[°º]?\s*serie|serie|ser\.?|s\.|#)\s*/i, '')
        .trim();
    }

    function matchesMepMotorFilters(m) {
      if (state.mepMaterialFilter !== 'ALL' && m.material !== state.mepMaterialFilter) return false;
      const qMat = normalizeMepMatQuery(state.mepMotorSearch);
      const qSer = normalizeMepSerieQuery(state.mepSerieSearch);
      if (qMat && String(m.material || '').toLowerCase().indexOf(qMat) === -1) return false;
      if (qSer && String(m.serie || '').toLowerCase().indexOf(qSer) === -1) return false;
      return true;
    }

    function matchesInlineQuickQuery(m, rawQuery) {
      const cleaned = String(rawQuery || '')
        .trim()
        .toLowerCase()
        .replace(/\b(material|mat\.?|serie|ser\.?|s\.)\b/gi, ' ')
        .replace(/[:·,#/]+/g, ' ')
        .trim();
      if (!cleaned) return true;
      const tokens = cleaned.split(/\s+/).filter(Boolean);
      const matStr = String(m.material || '').toLowerCase();
      const serStr = String(m.serie || '').toLowerCase();
      return tokens.every(function (tk) {
        return matStr.indexOf(tk) !== -1 || serStr.indexOf(tk) !== -1;
      });
    }

    function syncMepPageToSelectedMotor() {
      if (!state.mepSelectedMotorKey || !(state.mepPageSize > 0)) return;
      const scoped = getScopedMepMotors(state.mepPeriod || 'BOTH');
      const filtered = scoped.list.filter(function (m) {
        if (!matchesMepMotorFilters(m)) return false;
        if (state.mepFreqFilter === 'repeats') return m.totalVisits >= 2;
        if (state.mepFreqFilter === 'three_plus') return m.totalVisits >= 3;
        if (state.mepFreqFilter === 'single') return m.totalVisits === 1;
        return true;
      });
      const idx = filtered.findIndex(function (m) { return m.motorKey === state.mepSelectedMotorKey; });
      if (idx >= 0) {
        state.mepPage = Math.floor(idx / state.mepPageSize) + 1;
      }
    }

    function setDotsFullscreen(enable) {
      const svgBoxEl = document.getElementById('mepMotorsDotsSvgBox');
      state.mepDotsFullscreen = !!enable;
      if (enable) {
        state.mepRenovMode = 'puntos';
        state.mepFsZoom = 1;
        renderMepModule();
        if (svgBoxEl && typeof svgBoxEl.requestFullscreen === 'function' && !document.fullscreenElement) {
          try {
            const p = svgBoxEl.requestFullscreen();
            if (p && typeof p.catch === 'function') p.catch(function () {});
          } catch (e) {}
        }
      } else {
        if (document.fullscreenElement && typeof document.exitFullscreen === 'function') {
          try {
            const ep = document.exitFullscreen();
            if (ep && typeof ep.catch === 'function') ep.catch(function () {});
          } catch (e) {}
        }
        syncMepPageToSelectedMotor();
        renderMepModule();
      }
    }

    function applyFullscreenZoom(targetZoom, clientX, clientY) {
      const clamped = Math.max(0.35, Math.min(3.0, Math.round(targetZoom * 100) / 100));
      if (clamped === state.mepFsZoom) return;

      const oldStage = document.getElementById('mepDotsScrollStage');
      let ratioX = 0;
      let ratioY = 0;
      let anchorX = 0;
      let anchorY = 0;
      if (oldStage && typeof oldStage.getBoundingClientRect === 'function') {
        const rect = oldStage.getBoundingClientRect();
        anchorX = clientX !== undefined ? (clientX - rect.left) : (rect.width / 2);
        anchorY = clientY !== undefined ? (clientY - rect.top) : (rect.height / 2);
        ratioX = (oldStage.scrollLeft + anchorX) / Math.max(1, oldStage.scrollWidth);
        ratioY = (oldStage.scrollTop + anchorY) / Math.max(1, oldStage.scrollHeight);
      }

      state.mepFsZoom = clamped;
      renderMepModule();

      const newStage = document.getElementById('mepDotsScrollStage');
      if (newStage && ratioX > 0) {
        newStage.scrollLeft = Math.max(0, Math.round(ratioX * newStage.scrollWidth - anchorX));
        newStage.scrollTop = Math.max(0, Math.round(ratioY * newStage.scrollHeight - anchorY));
      }
    }

    function renderRenovacionesDotsChart(pageMotors, selectedMotor, period, periodLabel, isDotsFs) {
      const bannerEl = document.getElementById('mepDotsSelectedBanner');
      const svgBoxEl = document.getElementById('mepMotorsDotsSvgBox');
      if (!svgBoxEl) return;

      if (!pageMotors.length) {
        if (bannerEl) bannerEl.hidden = true;
        svgBoxEl.innerHTML =
          '<div class="empty-state" style="padding:36px 20px;">' +
          '<strong>No hay motores con ese criterio en ' + escapeHtml(periodLabel) + '</strong>' +
          '<span>Prueba cambiando a "Todos" o limpiando el filtro de Material / búsqueda.</span>' +
          '</div>';
        return;
      }

      let activeMotor = selectedMotor;
      if (!activeMotor || !pageMotors.some(function (x) { return x.motorKey === activeMotor.motorKey; })) {
        activeMotor = pageMotors[0];
      }

      function dotColorForMotor(m) {
        if (m.totalVisits >= 3) return '#DC2626';
        if (m.totalVisits === 2 && m.minGapDays !== null && m.minGapDays <= 90) return '#7C3AED';
        if (m.totalVisits === 2) return '#D97706';
        return '#0D9488';
      }

      function dotBadgeStyleForMotor(m) {
        if (m.totalVisits >= 3) return 'background:#C81E1E;border-color:#991B1B;color:#FFFFFF;box-shadow:0 2px 8px rgba(200,30,30,0.26);';
        if (m.totalVisits === 2 && m.minGapDays !== null && m.minGapDays <= 90) return 'background:#6D28D9;border-color:#5B21B6;color:#FFFFFF;box-shadow:0 2px 8px rgba(109,40,217,0.26);';
        if (m.totalVisits === 2) return 'background:#C2410C;border-color:#9A3412;color:#FFFFFF;box-shadow:0 2px 8px rgba(194,65,12,0.24);';
        return 'background:#0F766E;border-color:#115E59;color:#FFFFFF;box-shadow:0 2px 8px rgba(15,118,110,0.24);';
      }

      if (bannerEl && activeMotor) {
        bannerEl.hidden = false;
        const selCol = dotColorForMotor(activeMotor);
        const countBadgeStyle = dotBadgeStyleForMotor(activeMotor);
        const countText = activeMotor.totalVisits + (activeMotor.totalVisits === 1 ? ' Renovación' : ' Renovaciones');

        // 1. Periodos en que se realizó cada renovación + Promedio de cada cuánto tiempo es renovado
        const visitTimestamps = [];
        const periodosChipsHtml = activeMotor.visits
          .map(function (v, idx) {
            const fechaRef = v.fechaDespacho || v.ingresoDanado || v.fechaIngresoReparado || '';
            if (fechaRef) {
              const ms = isoToUtcMs(fechaRef);
              if (!isNaN(ms)) visitTimestamps.push(ms);
            }
            const fechaHtml = fechaRef ? ('<span class="mep-dots-chip-date">· ' + escapeHtml(formatIsoEs(fechaRef)) + '</span>') : '';
            return (
              '<span class="mep-dots-info-chip">' +
              '<span class="mep-dots-chip-num">' + (idx + 1) + '.ª</span>' +
              '<strong>MEP ' + escapeHtml(v.ciclo) + '</strong>' +
              fechaHtml +
              '</span>'
            );
          })
          .join('');

        let avgRenovRowHtml = '';
        if (visitTimestamps.length >= 2) {
          let totalDiffDays = 0;
          let validGaps = 0;
          for (let i = 1; i < visitTimestamps.length; i++) {
            const d = Math.round((visitTimestamps[i] - visitTimestamps[i - 1]) / 86400000);
            if (d >= 0) {
              totalDiffDays += d;
              validGaps++;
            }
          }
          if (validGaps > 0) {
            const avgDays = Math.round(totalDiffDays / validGaps);
            const fastCls = avgDays <= 90 ? ' is-fast' : '';
            const monthsTagHtml = avgDays >= 45
              ? '<span class="mep-dots-avg-sub">Aprox. ' + escapeHtml((avgDays / 30.44).toFixed(1).replace(/\.0$/, '')) + ' meses entre renovaciones</span>'
              : '<span class="mep-dots-avg-sub">Frecuencia menor a 45 días entre renovaciones</span>';
            avgRenovRowHtml =
              '<span class="mep-dots-avg-chip' + fastCls + '">' +
              '<svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">' +
              '<circle cx="12" cy="12" r="10"></circle>' +
              '<polyline points="12 6 12 12 16 14"></polyline>' +
              '</svg>' +
              'Cada <strong>' + avgDays + (avgDays === 1 ? ' día' : ' días') + '</strong>' +
              '</span>' +
              monthsTagHtml;
          }
        }
        if (!avgRenovRowHtml) {
          avgRenovRowHtml =
            '<span class="mep-dots-avg-chip is-single">' +
            (activeMotor.totalVisits === 1 ? 'Promedio: Unica Renovación' : 'Sin fechas suficientes') +
            '</span>';
        }

        // 2. Todos los proveedores que manipularon dicho equipo
        const provOrder = [];
        const provCounts = {};
        activeMotor.visits.forEach(function (v) {
          const pName = (v.proveedor || '').trim() || 'Sin proveedor registrado';
          if (!provCounts[pName]) {
            provCounts[pName] = 0;
            provOrder.push(pName);
          }
          provCounts[pName]++;
        });
        const proveedoresChipsHtml = provOrder
          .map(function (pName) {
            const cnt = provCounts[pName];
            const isRep = cnt >= 2 && pName !== 'Sin proveedor registrado';
            return (
              '<span class="mep-dots-info-chip' + (isRep ? ' is-repeat-prov' : '') + '">' +
              '<strong>' + escapeHtml(pName) + '</strong>' +
              (cnt >= 2 ? ('<span>· ' + cnt + ' Renovaciones</span>') : '') +
              '</span>'
            );
          })
          .join('');

        // 3. Cantidad mínima de días en planta (altamente resaltado)
        let minDaysHtml = '';
        if (activeMotor.minGapDays !== null) {
          const isFast = activeMotor.minGapDays <= 90;
          const dStyle = isFast
            ? 'background:#B91C1C;border-color:#991B1B;color:#FFFFFF;box-shadow:0 2px 8px rgba(185,28,28,0.26);'
            : 'background:#15803D;border-color:#166534;color:#FFFFFF;box-shadow:0 2px 8px rgba(21,128,61,0.24);';
          minDaysHtml =
            '<span class="mep-dots-pill-val" style="' + dStyle + '">' +
            activeMotor.minGapDays + (activeMotor.minGapDays === 1 ? ' día' : ' días') +
            '</span>';
        } else {
          minDaysHtml =
            '<span class="mep-dots-pill-val" style="background:#E8EEF7;border-color:#CBD8EC;color:#243754;font-size:13.5px;">' +
            (activeMotor.totalVisits === 1 ? 'Única renovación' : 'Sin fechas intermedias') +
            '</span>';
        }

        bannerEl.innerHTML =
          '<div class="mep-dots-sel-header">' +
          '<div class="mep-dots-sel-heading-wrap">' +
          '<span class="mep-dots-sel-dot" style="background:' + selCol + ';"></span>' +
          '<span class="mep-dots-sel-title">Detalles del Equipo</span>' +
          '</div>' +
          '<div class="mep-fw-jump-links" style="gap:8px;">' +
          '<button type="button" class="mep-dots-action-btn" data-mep-scroll-mensual="1" data-mep-select-motor="' + escapeHtml(activeMotor.motorKey) + '">Evolución mensual ↓</button>' +
          '<button type="button" class="mep-dots-action-btn is-secondary" data-mep-scroll-comparativa="1" data-mep-select-motor="' + escapeHtml(activeMotor.motorKey) + '">Gráfica por renovación ↓</button>' +
          '</div>' +
          '</div>' +
          '<div class="mep-dots-sel-kpis">' +
          '<div class="mep-dots-kpi-cell">' +
          '<span class="mep-dots-field-lbl">Número de Serie</span>' +
          '<span class="mep-dots-field-val">' + escapeHtml(activeMotor.serie) + '</span>' +
          '</div>' +
          '<div class="mep-dots-kpi-cell">' +
          '<span class="mep-dots-field-lbl">Número de Material</span>' +
          '<span class="mep-dots-field-val is-material">' + escapeHtml(activeMotor.material) + '</span>' +
          '</div>' +
          '<div class="mep-dots-kpi-cell">' +
          '<span class="mep-dots-field-lbl is-strong">Cantidad de Renovaciones</span>' +
          '<span class="mep-dots-pill-val" style="' + countBadgeStyle + '">' + escapeHtml(countText) + '</span>' +
          '</div>' +
          '<div class="mep-dots-kpi-cell">' +
          '<span class="mep-dots-field-lbl is-strong">Días Mínimos en Planta</span>' +
          minDaysHtml +
          '</div>' +
          '</div>' +
          '<div class="mep-dots-sel-rows">' +
          '<div class="mep-dots-inline-row">' +
          '<span class="mep-dots-row-label">Periodo Renovación</span>' +
          '<div class="mep-dots-chips-list">' + periodosChipsHtml + '</div>' +
          '</div>' +
          '<div class="mep-dots-inline-row">' +
          '<span class="mep-dots-row-label">Promedio Renovación</span>' +
          '<div class="mep-dots-avg-wrap">' + avgRenovRowHtml + '</div>' +
          '</div>' +
          '<div class="mep-dots-inline-row">' +
          '<span class="mep-dots-row-label">Proveedores</span>' +
          '<div class="mep-dots-chips-list">' + proveedoresChipsHtml + '</div>' +
          '</div>' +
          '</div>';
      }

      // Preservar posición de scroll de la gráfica en pantalla completa al hacer clic en un punto
      const prevStageEl = document.getElementById('mepDotsScrollStage');
      const savedScrollLeft = prevStageEl ? prevStageEl.scrollLeft : 0;
      const savedScrollTop = prevStageEl ? prevStageEl.scrollTop : 0;

      const maxY = Math.max(
        4,
        pageMotors.reduce(function (mx, m) {
          return Math.max(mx, m.totalVisits);
        }, 1)
      );

      const zoom = isDotsFs ? (state.mepFsZoom || 1) : 1;
      const vScale = isDotsFs
        ? (zoom > 1 ? Math.min(1.85, 1 + (zoom - 1) * 0.55) : Math.max(0.82, 1 - (1 - zoom) * 0.25))
        : 1;
      const fsYAxisW = 136;
      const leftPad = isDotsFs ? 26 : 116;
      const rightPad = isDotsFs ? 48 : 34;
      const topPad = isDotsFs ? Math.round(44 * vScale) : 36;
      const plotH = isDotsFs ? Math.round(332 * vScale) : 176;
      const baseY = topPad + plotH;
      const svgH = isDotsFs ? (baseY + Math.round(96 * vScale)) : 296;

      const baseSlotW = isDotsFs ? 74 : (pageMotors.length <= 20 ? 56 : 46);
      const stepX = isDotsFs
        ? Math.max(18, Math.round(baseSlotW * zoom))
        : baseSlotW;
      const hostW = (!isDotsFs && svgBoxEl.clientWidth) ? svgBoxEl.clientWidth : 0;
      const minChartW = isDotsFs
        ? ((svgBoxEl.clientWidth && svgBoxEl.clientWidth > 540) ? (svgBoxEl.clientWidth - fsYAxisW - 46) : 1280)
        : Math.max(940, hostW);
      const svgW = Math.max(minChartW, leftPad + rightPad + pageMotors.length * stepX);

      function yForVal(v) {
        return Math.round(baseY - (v / maxY) * plotH);
      }

      // Líneas guía horizontales enteras (0, 1, 2, 3, 4...) con columna de eje Y fija (sticky) en pantalla completa para no pisar ningún punto
      let gridLinesSvg = '';
      let fsStickyYAxisInner = '';
      for (let lv = 0; lv <= maxY; lv++) {
        const gy = yForVal(lv);
        const isZero = lv === 0;
        const lvTxt = lv + (lv === 1 ? ' Renovación' : ' Renovaciones');
        const lineStartX = isDotsFs ? 0 : leftPad;
        gridLinesSvg +=
          '<line x1="' + lineStartX + '" y1="' + gy + '" x2="' + (svgW - rightPad) + '" y2="' + gy + '" stroke="' + (isZero ? '#CBD5E1' : '#E2ECF9') + '" stroke-width="' + (isZero ? '1.3' : '1') + '"' + (isZero ? '' : ' stroke-dasharray="4 3"') + '></line>';
        if (isDotsFs) {
          fsStickyYAxisInner +=
            '<text x="' + (fsYAxisW - 14) + '" y="' + (gy + 4) + '" text-anchor="end" font-size="12.5" font-weight="' + (lv >= 2 ? '600' : '500') + '" fill="' + (lv >= 3 ? '#991B1B' : '#334663') + '">' +
            lvTxt +
            '</text>' +
            '<line x1="' + (fsYAxisW - 8) + '" y1="' + gy + '" x2="' + fsYAxisW + '" y2="' + gy + '" stroke="' + (isZero ? '#CBD5E1' : '#D5E3F7') + '" stroke-width="1.3"></line>';
        } else {
          gridLinesSvg +=
            '<text x="' + (leftPad - 12) + '" y="' + (gy + 4) + '" text-anchor="end" font-size="11" font-weight="' + (lv >= 2 ? '600' : '500') + '" fill="' + (lv >= 3 ? '#991B1B' : '#465875') + '">' +
            lvTxt +
            '</text>';
        }
      }

      const fsStickyYAxisHtml = isDotsFs
        ? '<svg class="mep-fs-sticky-yaxis tabular" style="width:' + fsYAxisW + 'px;height:' + svgH + 'px;" viewBox="0 0 ' + fsYAxisW + ' ' + svgH + '" aria-hidden="true">' +
          fsStickyYAxisInner +
          '</svg>'
        : '';

      const coords = pageMotors.map(function (m, idx) {
        const cx = Number((leftPad + idx * stepX + stepX / 2).toFixed(1));
        const cy = yForVal(m.totalVisits);
        return { m: m, cx: cx, cy: cy, idx: idx };
      });

      const polyPoints = coords
        .map(function (pt) {
          return pt.cx + ',' + pt.cy;
        })
        .join(' ');

      const polylineSvg = coords.length > 1
        ? '<polyline fill="none" stroke="rgba(0, 81, 186, 0.24)" stroke-width="' + (stepX < 24 ? '1.3' : '1.9') + '" points="' + polyPoints + '"></polyline>'
        : '';

      const labelStep = stepX < 34 ? Math.max(2, Math.ceil(36 / stepX)) : 1;

      const dotsNodesSvg = coords
        .map(function (pt) {
          const m = pt.m;
          const cx = pt.cx;
          const cy = pt.cy;
          const isSel = activeMotor && m.motorKey === activeMotor.motorKey;
          const col = dotColorForMotor(m);
          const lastProv = (m.visits[m.visits.length - 1] && m.visits[m.visits.length - 1].proveedor) || 'Sin prov.';
          const tip =
            'Serie ' + m.serie + ' · Material ' + m.material +
            ' — ' + m.totalVisits + (m.totalVisits === 1 ? ' Renovación' : ' Renovaciones') +
            (m.minGapDays !== null ? (' · Mín. planta: ' + m.minGapDays + 'd') : '') +
            ' · Prov.: ' + lastProv;

          const bandW = Math.max(14, Math.floor(stepX) - 4);
          const selBand = isSel
            ? '<rect x="' + (cx - Math.floor(bandW / 2)) + '" y="' + (topPad - 18) + '" width="' + bandW + '" height="' + (plotH + 24) + '" rx="7" fill="rgba(0, 81, 186, 0.08)"></rect>' +
              '<circle cx="' + cx + '" cy="' + cy + '" r="' + (isDotsFs ? '15' : '13') + '" fill="rgba(0, 81, 186, 0.18)"></circle>'
            : '';

          const baseR = isDotsFs ? (zoom >= 1.3 ? 8.5 : (stepX < 24 ? 5 : 7.5)) : 6.5;
          const dotR = isSel ? (baseR + 2) : baseR;
          const strokeW = stepX < 22 && !isSel ? '1.3' : '2';

          const dropLineSvg = (stepX >= 22 || isSel || m.totalVisits >= 2)
            ? '<line x1="' + cx + '" y1="' + cy + '" x2="' + cx + '" y2="' + baseY + '" stroke="' + (isSel ? '#93C5FD' : '#E2ECF9') + '" stroke-width="' + (isSel ? '1.8' : '1.1') + '" stroke-dasharray="2 2"></line>'
            : '';

          const showValLbl = stepX >= 24 || isSel || m.totalVisits >= 3;
          const valFontSz = isDotsFs && zoom >= 1.25 ? '13' : '11.5';
          const valLblSvg = showValLbl
            ? '<text x="' + cx + '" y="' + (cy - (isSel ? 17 : 12)) + '" text-anchor="middle" font-size="' + valFontSz + '" font-weight="700" fill="' + (isSel ? '#0051BA' : '#0F1D35') + '">' + m.totalVisits + '</text>'
            : '';

          const showXAxisLbl = isSel || (pt.idx % labelStep === 0);
          const lblFontSz = isDotsFs && zoom >= 1.25 ? '11.5' : '10.5';
          const subFontSz = isDotsFs && zoom >= 1.25 ? '10.5' : '9.5';
          const xAxisLblSvg = showXAxisLbl
            ? '<g transform="translate(' + cx + ',' + (baseY + 16) + ') rotate(-33)">' +
              '<text x="0" y="0" text-anchor="end" font-size="' + lblFontSz + '" font-weight="' + (isSel ? '700' : '600') + '" fill="' + (isSel ? '#0051BA' : '#0F1D35') + '">S.' + escapeHtml(m.serie) + '</text>' +
              '<text x="0" y="12" text-anchor="end" font-size="' + subFontSz + '" fill="' + (isSel ? '#0051BA' : '#5C6F8C') + '">' + escapeHtml(m.material) + '</text>' +
              '</g>'
            : '';

          return (
            '<g class="mep-svg-dot-node" data-mep-select-motor="' + escapeHtml(m.motorKey) + '">' +
            '<title>' + escapeHtml(tip) + '</title>' +
            selBand +
            dropLineSvg +
            '<circle cx="' + cx + '" cy="' + cy + '" r="11" fill="transparent"></circle>' +
            '<circle class="mep-dot-main" cx="' + cx + '" cy="' + cy + '" r="' + dotR + '" fill="' + col + '" stroke="#FFFFFF" stroke-width="' + strokeW + '"></circle>' +
            valLblSvg +
            xAxisLblSvg +
            '</g>'
          );
        })
        .join('');

      const svgStyleAttr = 'width:' + svgW + 'px;height:' + svgH + 'px;display:block;';

      let fsTopbarHtml = '';
      if (isDotsFs) {
        let selPillHtml = '<span class="mep-graph-fs-sel-pill">Haz clic en cualquier punto para ver su resumen</span>';
        if (activeMotor) {
          const aCol = dotColorForMotor(activeMotor);
          const aProvs = [];
          activeMotor.visits.forEach(function (v) {
            const pn = (v.proveedor || '').trim();
            if (pn && aProvs.indexOf(pn) === -1) aProvs.push(pn);
          });
          const minTxt = activeMotor.minGapDays !== null ? (activeMotor.minGapDays + 'd') : 'Unica Renovación';
          selPillHtml =
            '<div class="mep-graph-fs-sel-pill tabular">' +
            '<span class="mep-dots-sel-dot" style="background:' + aCol + ';"></span>' +
            '<strong>Serie ' + escapeHtml(activeMotor.serie) + '</strong>' +
            '<span class="mep-graph-fs-sep">·</span>' +
            '<span>Mat. <strong>' + escapeHtml(activeMotor.material) + '</strong></span>' +
            '<span class="mep-graph-fs-sep">·</span>' +
            '<strong>' + activeMotor.totalVisits + (activeMotor.totalVisits === 1 ? ' Renovación' : ' Renovaciones') + '</strong>' +
            '<span class="mep-graph-fs-sep">·</span>' +
            '<span>Mín. planta: <strong>' + escapeHtml(minTxt) + '</strong></span>' +
            (aProvs.length ? ('<span class="mep-graph-fs-sep">·</span><span>Prov.: <strong>' + escapeHtml(aProvs.join(', ')) + '</strong></span>') : '') +
            '</div>';
        }

        fsTopbarHtml =
          '<div class="mep-graph-fs-topbar tabular">' +
          selPillHtml +
          '<div class="mep-graph-fs-controls">' +
          '<span class="mep-hint-text" style="margin-right:4px;">Rueda: zoom · Arrastrar: mover</span>' +
          '<div class="mep-fs-zoom-group" role="group" aria-label="Zoom de gráfica">' +
          '<button type="button" class="mep-fs-zoom-btn" data-mep-fs-zoom="out" title="Alejar">−</button>' +
          '<button type="button" class="mep-fs-zoom-btn mep-fs-zoom-pct" data-mep-fs-zoom="reset" title="Restablecer zoom 100%">' + Math.round(zoom * 100) + '%</button>' +
          '<button type="button" class="mep-fs-zoom-btn" data-mep-fs-zoom="in" title="Acercar">+</button>' +
          '</div>' +
          '<button type="button" class="mep-graph-fs-exit-btn" data-mep-toggle-fs="1">✕ Salir de pantalla completa</button>' +
          '</div>' +
          '</div>';
      }

      const inlineFsBtnHtml = !isDotsFs
        ? '<button type="button" class="btn btn-subtle btn-compact" style="margin-left:auto;" data-mep-toggle-fs="1">⤢ Ver en pantalla completa</button>'
        : '';

      svgBoxEl.innerHTML =
        fsTopbarHtml +
        '<div id="mepDotsScrollStage" class="mep-dots-scroll-stage">' +
        fsStickyYAxisHtml +
        '<svg class="mep-svg-chart tabular" style="' + svgStyleAttr + '" viewBox="0 0 ' + svgW + ' ' + svgH + '" role="img" aria-label="Gráfica por puntos de renovaciones por motor">' +
        gridLinesSvg +
        polylineSvg +
        dotsNodesSvg +
        '</svg>' +
        '</div>' +
        '<div class="mep-chart-legend">' +
        '<span class="mep-legend-item"><span class="mep-legend-swatch" style="background:#DC2626;border-radius:999px;"></span>≥ 3 Renovaciones (Rojo)</span>' +
        '<span class="mep-legend-item"><span class="mep-legend-swatch" style="background:#7C3AED;border-radius:999px;"></span>2 Renovaciones · ≤ 90d en planta (Morado)</span>' +
        '<span class="mep-legend-item"><span class="mep-legend-swatch" style="background:#D97706;border-radius:999px;"></span>2 Renovaciones · &gt; 90d en planta (Ámbar)</span>' +
        '<span class="mep-legend-item"><span class="mep-legend-swatch" style="background:#0D9488;border-radius:999px;"></span>1 Renovación (Esmeralda)</span>' +
        inlineFsBtnHtml +
        '</div>';

      if (isDotsFs) {
        const restoredStage = document.getElementById('mepDotsScrollStage');
        if (restoredStage) {
          restoredStage.scrollLeft = savedScrollLeft;
          restoredStage.scrollTop = savedScrollTop;
        }
      }
    }

    function renderStep1SingleMotorCharts(allScopedMotors, motor, period, activeSection, inlineFilteredMotors) {
      const inlineSelectEl = document.getElementById('mepInlineMotorSelect');
      const inlineCompSelectEl = document.getElementById('mepInlineCompMotorSelect');
      const inlineInfoBarEl = document.getElementById('mepInlineMonthlyInfoBar');
      const inlineCompInfoBarEl = document.getElementById('mepInlineCompInfoBar');
      const mensualTitleEl = document.getElementById('mepMensualCardTitle');
      const compTitleEl = document.getElementById('mepComparativaCardTitle');
      const rangeLblEl = document.getElementById('mepSingleTimelineRangeLbl');
      const monthlyWrap = document.getElementById('mepSingleMonthlySvgWrap');
      const visitsWrap = document.getElementById('mepSingleVisitsSvgWrap');

      const inlineQuickEl1 = document.getElementById('mepInlineMotorQuickSearch');
      const inlineQuickEl2 = document.getElementById('mepInlineCompQuickSearch');
      const quickQ = state.mepInlineQuickSearch || '';
      if (inlineQuickEl1 && document.activeElement !== inlineQuickEl1 && inlineQuickEl1.value !== quickQ) {
        inlineQuickEl1.value = quickQ;
      }
      if (inlineQuickEl2 && document.activeElement !== inlineQuickEl2 && inlineQuickEl2.value !== quickQ) {
        inlineQuickEl2.value = quickQ;
      }

      const basePool = (Array.isArray(inlineFilteredMotors) && inlineFilteredMotors.length > 0)
        ? inlineFilteredMotors
        : allScopedMotors;
      const quickMatched = quickQ.trim()
        ? basePool.filter(function (m) { return matchesInlineQuickQuery(m, quickQ); })
        : basePool;
      const inlineList = quickMatched.length > 0 ? quickMatched : basePool;
      const firstK = inlineList[0] ? inlineList[0].motorKey : '';
      const lastK = inlineList[inlineList.length - 1] ? inlineList[inlineList.length - 1].motorKey : '';
      const inlineKey = period + '::' + inlineList.length + '::' + firstK + '::' + lastK + '::' + quickQ.trim();

      function syncMotorDropdown(selEl) {
        if (!selEl) return;
        if (selEl._renderedKey !== inlineKey) {
          selEl.innerHTML = inlineList
            .map(function (m) {
              return (
                '<option value="' + escapeHtml(m.motorKey) + '">' +
                'Serie ' + escapeHtml(m.serie) + ' · Mat. ' + escapeHtml(m.material) + ' (' + m.totalVisits + (m.totalVisits === 1 ? ' Renovación' : ' Renovaciones') + ')' +
                '</option>'
              );
            })
            .join('');
          selEl._renderedKey = inlineKey;
        }
        if (motor) selEl.value = motor.motorKey;
      }

      syncMotorDropdown(inlineSelectEl);
      syncMotorDropdown(inlineCompSelectEl);

      if (!motor) {
        if (mensualTitleEl) mensualTitleEl.textContent = 'Evolución Mensual del Motor';
        if (compTitleEl) compTitleEl.textContent = 'Gráfica por Renovación';
        if (inlineInfoBarEl) {
          inlineInfoBarEl.hidden = true;
          inlineInfoBarEl.innerHTML = '';
        }
        if (inlineCompInfoBarEl) {
          inlineCompInfoBarEl.hidden = true;
          inlineCompInfoBarEl.innerHTML = '';
        }
        if (monthlyWrap) monthlyWrap.innerHTML = '<div class="empty-state">No hay un equipo seleccionado con los filtros actuales para visualizar su evolución mensual.</div>';
        if (visitsWrap) visitsWrap.innerHTML = '<div class="empty-state">No hay un equipo seleccionado con los filtros actuales para visualizar su gráfica por renovación.</div>';
        return;
      }

      if (mensualTitleEl) {
        mensualTitleEl.textContent = 'Evolución Mensual del Motor';
      }
      if (compTitleEl) {
        compTitleEl.textContent = 'Gráfica por Renovación';
      }

      // Gráfica SVG Mensual del Motor según el periodo elegido (integrada debajo de Renovaciones por Motor)
      let timelineMonths = [];
      if (period === '25-26') {
        timelineMonths = [
          '2025-10', '2025-11', '2025-12',
          '2026-01', '2026-02', '2026-03', '2026-04', '2026-05', '2026-06', '2026-07', '2026-08', '2026-09'
        ];
        if (rangeLblEl) rangeLblEl.textContent = 'Gestión MEP 25-26 · Oct 2025 – Sep 2026';
      } else if (period === '26-27') {
        timelineMonths = ['2026-09', '2026-10', '2026-11', '2026-12'];
        if (rangeLblEl) rangeLblEl.textContent = 'Gestión MEP 26-27 · Sep 2026 – Dic 2026';
      } else {
        timelineMonths = [
          '2025-10', '2025-11', '2025-12',
          '2026-01', '2026-02', '2026-03', '2026-04', '2026-05', '2026-06', '2026-07', '2026-08', '2026-09',
          '2026-10', '2026-11', '2026-12'
        ];
        if (rangeLblEl) rangeLblEl.textContent = 'Historial MEP Completo · Oct 2025 – Dic 2026';
      }

      const shortM = ['Ene', 'Feb', 'Mar', 'Abr', 'May', 'Jun', 'Jul', 'Ago', 'Sep', 'Oct', 'Nov', 'Dic'];
      const monthBuckets = {};
      timelineMonths.forEach(function (ym) {
        monthBuckets[ym] = [];
      });

      motor.visits.forEach(function (v) {
        const refDate = v.fechaDespacho || v.ingresoDanado || v.fechaIngresoReparado || '';
        const ym = refDate ? refDate.slice(0, 7) : (v.ciclo === '26-27' ? '2026-12' : '2025-10');
        if (!monthBuckets[ym]) {
          timelineMonths.push(ym);
          timelineMonths.sort();
          monthBuckets[ym] = [];
        }
        monthBuckets[ym].push(v);
      });

      if ((!activeSection || activeSection === 'renovaciones') && inlineInfoBarEl) {
        inlineInfoBarEl.hidden = false;
        let cntReb = 0;
        let cntMec = 0;
        let cntGen = 0;
        const monthlyDetailChips = motor.visits
          .map(function (v, idx) {
            if (v.tipo === 'rebobinado') cntReb++;
            else if (v.tipo === 'mecanico') cntMec++;
            else cntGen++;
            const refDate = v.fechaDespacho || v.ingresoDanado || v.fechaIngresoReparado || '';
            const ym = refDate ? refDate.slice(0, 7) : (v.ciclo === '26-27' ? '2026-12' : '2025-10');
            const p = ym.split('-');
            const mLbl = (shortM[parseInt(p[1], 10) - 1] || p[1]) + ' ' + p[0];
            const datePart = refDate ? (' (' + formatIsoEs(refDate) + ')') : '';
            const provPart = (v.proveedor || '').trim() ? (' · ' + v.proveedor.trim()) : '';
            return (
              '<span class="mep-dots-info-chip">' +
              '<span class="mep-dots-chip-num">' + (idx + 1) + '.ª</span>' +
              '<strong>' + escapeHtml(mLbl) + '</strong>' +
              '<span class="mep-dots-chip-date">' + escapeHtml(datePart + provPart) + '</span>' +
              '</span>'
            );
          })
          .join('');

        const activeMonthsCnt = timelineMonths.filter(function (ym) {
          return monthBuckets[ym] && monthBuckets[ym].length > 0;
        }).length;

        const typeBadges = [];
        if (cntReb > 0) typeBadges.push('<span class="mep-type-mini-badge is-reb">Rebobinado: ' + cntReb + '</span>');
        if (cntMec > 0) typeBadges.push('<span class="mep-type-mini-badge is-mec">Mecánico: ' + cntMec + '</span>');
        if (cntGen > 0) typeBadges.push('<span class="mep-type-mini-badge is-gen">General / Proceso: ' + cntGen + '</span>');
        const typesHtml = typeBadges.length > 0
          ? ('<div class="mep-type-badges-wrap">' + typeBadges.join('') + '</div>')
          : '<span class="mep-dots-avg-sub">Sin intervenciones</span>';

        const countPillStyle = motor.totalVisits >= 3
          ? 'background:#C81E1E;border-color:#991B1B;color:#FFFFFF;'
          : (motor.totalVisits === 2 && motor.minGapDays !== null && motor.minGapDays <= 90
              ? 'background:#6D28D9;border-color:#5B21B6;color:#FFFFFF;'
              : (motor.totalVisits === 2
                  ? 'background:#C2410C;border-color:#9A3412;color:#FFFFFF;'
                  : 'background:#0F766E;border-color:#115E59;color:#FFFFFF;'));

        inlineInfoBarEl.innerHTML =
          '<div class="mep-monthly-kpis-row">' +
          '<div class="mep-monthly-kpi-cell">' +
          '<span class="mep-dots-field-lbl">Equipo Seleccionado</span>' +
          '<div class="mep-monthly-equipo-vals">' +
          '<span class="mep-monthly-serie-txt">Serie ' + escapeHtml(motor.serie) + '</span>' +
          '<span class="mep-monthly-mat-txt">Mat. ' + escapeHtml(motor.material) + '</span>' +
          '</div>' +
          '</div>' +
          '<div class="mep-monthly-kpi-cell">' +
          '<span class="mep-dots-field-lbl is-strong">Total en Periodo</span>' +
          '<span class="mep-dots-pill-val" style="' + countPillStyle + '">' + motor.totalVisits + (motor.totalVisits === 1 ? ' Renovación' : ' Renovaciones') + '</span>' +
          '</div>' +
          '<div class="mep-monthly-kpi-cell">' +
          '<span class="mep-dots-field-lbl is-strong">Tipos de Intervención</span>' +
          typesHtml +
          '</div>' +
          '<div class="mep-monthly-kpi-cell">' +
          '<span class="mep-dots-field-lbl">Meses con Intervención</span>' +
          '<span class="mep-dots-field-val" style="font-size:17px;">' + activeMonthsCnt + (activeMonthsCnt === 1 ? ' mes activo' : ' meses activos') + ' <span style="font-size:12.5px;font-weight:500;color:var(--ink-slate);">de ' + timelineMonths.length + '</span></span>' +
          '</div>' +
          '</div>' +
          '<div class="mep-monthly-months-row">' +
          '<span class="mep-dots-row-label">Historial Mensual</span>' +
          '<div class="mep-dots-chips-list">' + monthlyDetailChips + '</div>' +
          '</div>';
      }

      if (monthlyWrap && (!activeSection || activeSection === 'renovaciones')) {
        const maxPerM = timelineMonths.reduce(function (mx, ym) {
          return Math.max(mx, monthBuckets[ym].length);
        }, 1);

        const svgW = Math.max(880, timelineMonths.length * 64 + 48);
        const svgH = 248;
        const baseY = 192;
        const maxColH = 128;
        const slotW = Math.floor((svgW - 48) / timelineMonths.length);

        const monthColsSvg = timelineMonths
          .map(function (ym, idx) {
            const arr = monthBuckets[ym];
            const cx = 24 + idx * slotW + Math.floor(slotW / 2);
            const p = ym.split('-');
            const mLabel = (shortM[parseInt(p[1], 10) - 1] || p[1]) + ' ' + p[0];

            const sepSvg = (period === 'BOTH' && ym === '2026-10')
              ? '<line x1="' + (24 + idx * slotW) + '" y1="18" x2="' + (24 + idx * slotW) + '" y2="' + baseY + '" stroke="#93C5FD" stroke-width="1.4" stroke-dasharray="5 3"></line>' +
                '<text x="' + (24 + idx * slotW + 7) + '" y="30" font-size="11" font-weight="600" fill="#0051BA">Inicio MEP 26-27</text>'
              : '';

            if (!arr.length) {
              return (
                '<g>' +
                sepSvg +
                '<circle cx="' + cx + '" cy="' + (baseY - 5) + '" r="3" fill="#CBD5E1"></circle>' +
                '<text x="' + cx + '" y="' + (baseY + 22) + '" text-anchor="middle" font-size="11" fill="#5C6F8C">' + escapeHtml(mLabel) + '</text>' +
                '</g>'
              );
            }

            const totalH = Math.max(44, Math.round((arr.length / maxPerM) * maxColH));
            const segH = Math.floor(totalH / arr.length);
            let currY = baseY;
            const rects = arr
              .map(function (v) {
                currY -= segH;
                const fill = v.tipo === 'rebobinado'
                  ? '#0051BA'
                  : v.tipo === 'mecanico'
                    ? '#0D9488'
                    : v.tipo === 'descarte'
                      ? '#DC2626'
                      : '#D97706';
                return '<rect x="' + (cx - 20) + '" y="' + currY + '" width="40" height="' + Math.max(12, segH - 1) + '" rx="5" fill="' + fill + '"></rect>';
              })
              .join('');

            const provShort = (arr[arr.length - 1].proveedor || 'Sin prov.').slice(0, 12);
            const ordShort = arr[arr.length - 1].ordenPm04 ? ('PM04 ' + arr[arr.length - 1].ordenPm04) : '';
            return (
              '<g>' +
              sepSvg +
              rects +
              '<text x="' + cx + '" y="' + (baseY - totalH - 22) + '" text-anchor="middle" font-size="11.5" font-weight="600" fill="#0F1D35">' +
              arr.length + (arr.length === 1 ? ' Renovación' : ' Renovaciones') +
              '</text>' +
              '<text x="' + cx + '" y="' + (baseY - totalH - 8) + '" text-anchor="middle" font-size="10.5" font-weight="500" fill="#0051BA">' +
              escapeHtml(provShort) +
              '</text>' +
              '<text x="' + cx + '" y="' + (baseY + 22) + '" text-anchor="middle" font-size="11" font-weight="600" fill="#0F1D35">' + escapeHtml(mLabel) + '</text>' +
              (ordShort
                ? '<text x="' + cx + '" y="' + (baseY + 36) + '" text-anchor="middle" font-size="9.5" fill="#465875">' + escapeHtml(ordShort) + '</text>'
                : '') +
              '</g>'
            );
          })
          .join('');

        monthlyWrap.innerHTML =
          '<svg class="mep-svg-chart tabular" style="min-width:' + svgW + 'px;" viewBox="0 0 ' + svgW + ' ' + svgH + '" role="img" aria-label="Evolución mensual de renovaciones del motor">' +
          '<line x1="16" y1="' + (baseY - Math.round(maxColH * 0.5)) + '" x2="' + (svgW - 16) + '" y2="' + (baseY - Math.round(maxColH * 0.5)) + '" stroke="#E2ECF9" stroke-width="1" stroke-dasharray="3 3"></line>' +
          '<line x1="16" y1="' + baseY + '" x2="' + (svgW - 16) + '" y2="' + baseY + '" stroke="#CBD5E1" stroke-width="1.3"></line>' +
          monthColsSvg +
          '</svg>' +
          '<div class="mep-chart-legend">' +
          '<span class="mep-legend-item"><span class="mep-legend-swatch" style="background:#0051BA;"></span>Rebobinado / Bobina (Azul)</span>' +
          '<span class="mep-legend-item"><span class="mep-legend-swatch" style="background:#0D9488;"></span>Mtto. Mecánico / Rodamientos (Esmeralda)</span>' +
          '<span class="mep-legend-item"><span class="mep-legend-swatch" style="background:#D97706;"></span>En proceso / Renovación general (Ámbar)</span>' +
          '</div>';
      }

      // APARTADO 3 (DEBAJO DE EVOLUCIÓN MENSUAL): Resumen y Gráfica SVG por cada Renovación (Días en Taller vs. Días en Planta)
      if (inlineCompInfoBarEl) {
        inlineCompInfoBarEl.hidden = false;
        let closedShopSum = 0;
        let closedShopCnt = 0;
        let openCnt = 0;
        let repeatedProv = false;
        motor.visits.forEach(function (v) {
          if (v.diasReparacion !== null && v.diasReparacion !== undefined && v.diasReparacion >= 0) {
            closedShopSum += v.diasReparacion;
            closedShopCnt++;
          } else if (!v.fechaIngresoReparado && v.fechaDespacho) {
            openCnt++;
          }
          if (v.scopedSameProv) repeatedProv = true;
        });

        const avgShopVal = closedShopCnt > 0 ? Math.round(closedShopSum / closedShopCnt) : null;
        let shopAvgHtml = '';
        if (avgShopVal !== null) {
          const overSla = avgShopVal > 45;
          const sStyle = overSla
            ? 'background:#6D28D9;border-color:#5B21B6;color:#FFFFFF;'
            : 'background:#0051BA;border-color:#00439C;color:#FFFFFF;';
          shopAvgHtml = '<span class="mep-dots-pill-val" style="' + sStyle + '">' + avgShopVal + (avgShopVal === 1 ? ' día' : ' días') + '</span>';
        } else {
          shopAvgHtml = '<span class="mep-dots-pill-val" style="background:#FEF3C7;border-color:#FDE68A;color:#B45309;font-size:13.5px;">' + (openCnt > 0 ? 'Aún en taller' : 'Sin registro') + '</span>';
        }

        let minPlantHtml = '';
        if (motor.minGapDays !== null) {
          const isShort = motor.minGapDays <= 90;
          const pStyle = isShort
            ? 'background:#B91C1C;border-color:#991B1B;color:#FFFFFF;'
            : 'background:#15803D;border-color:#166534;color:#FFFFFF;';
          minPlantHtml = '<span class="mep-dots-pill-val" style="' + pStyle + '">' + motor.minGapDays + (motor.minGapDays === 1 ? ' día' : ' días') + '</span>';
        } else {
          minPlantHtml = '<span class="mep-dots-pill-val" style="background:#E8EEF7;border-color:#CBD8EC;color:#243754;font-size:13.5px;">' + (motor.totalVisits === 1 ? 'Unica Renovación' : 'Sin intervalo') + '</span>';
        }

        const provStatusHtml = motor.totalVisits === 1
          ? '<span class="mep-type-mini-badge" style="background:#EEF3FA;border-color:#D5E2F6;color:#3B4E6B;">Único envío</span>'
          : (repeatedProv
              ? '<span class="mep-type-mini-badge" style="background:#FEF2F2;border-color:#FECACA;color:#991B1B;">↻ Repitió proveedor</span>'
              : '<span class="mep-type-mini-badge is-mec">Proveedores distintos</span>');

        inlineCompInfoBarEl.innerHTML =
          '<div class="mep-monthly-kpis-row" style="border-bottom:0;">' +
          '<div class="mep-monthly-kpi-cell">' +
          '<span class="mep-dots-field-lbl">Equipo Seleccionado</span>' +
          '<div class="mep-monthly-equipo-vals">' +
          '<span class="mep-monthly-serie-txt">Serie ' + escapeHtml(motor.serie) + '</span>' +
          '<span class="mep-monthly-mat-txt">Mat. ' + escapeHtml(motor.material) + '</span>' +
          '</div>' +
          '</div>' +
          '<div class="mep-monthly-kpi-cell">' +
          '<span class="mep-dots-field-lbl is-strong">Promedio en Taller</span>' +
          shopAvgHtml +
          '</div>' +
          '<div class="mep-monthly-kpi-cell">' +
          '<span class="mep-dots-field-lbl is-strong">Días Mínimos en Planta</span>' +
          minPlantHtml +
          '</div>' +
          '<div class="mep-monthly-kpi-cell">' +
          '<span class="mep-dots-field-lbl">Seguimiento Proveedor</span>' +
          provStatusHtml +
          '</div>' +
          '</div>';
      }

      if (visitsWrap) {
        const vList = motor.visits;
        const rawMaxDays = vList.reduce(function (mx, v) {
          const shopD = v.diasReparacion !== null && v.diasReparacion !== undefined ? v.diasReparacion : (v.elapsedOpenDays || 0);
          const plantD = v.scopedGapDays !== null && v.scopedGapDays !== undefined ? v.scopedGapDays : 0;
          return Math.max(mx, shopD, plantD, 50);
        }, 60);
        const maxDaysScale = Math.ceil(rawMaxDays / 25) * 25;

        const leftPad2 = 68;
        const rightPad2 = 104;
        const topPad2 = 48;
        const maxBarH2 = 156;
        const baseY2 = topPad2 + maxBarH2;
        const svgH2 = baseY2 + 74;

        const hostW2 = (visitsWrap.clientWidth && visitsWrap.clientWidth > 420)
          ? (visitsWrap.clientWidth - 46)
          : 1120;
        const minGroupW = 264;
        const plotAvailW = Math.max(hostW2 - leftPad2 - rightPad2, vList.length * minGroupW);
        const groupW = Math.floor(plotAvailW / Math.max(1, vList.length));
        const svgW2 = leftPad2 + rightPad2 + Math.max(1, vList.length) * groupW;
        const plotRightX = svgW2 - rightPad2;
        const sla45Y = baseY2 - Math.round((45 / maxDaysScale) * maxBarH2);

        // Guías horizontales limpias en el eje Y izquierdo
        const yTicks = [0, Math.round(maxDaysScale * 0.5), maxDaysScale];
        const yGridSvg = yTicks
          .map(function (tv) {
            const ty = baseY2 - Math.round((tv / maxDaysScale) * maxBarH2);
            const isBase = tv === 0;
            if (!isBase && Math.abs(ty - sla45Y) < 16) {
              return (
                '<line x1="' + leftPad2 + '" y1="' + ty + '" x2="' + plotRightX + '" y2="' + ty + '" stroke="#EDF3FC" stroke-width="1"></line>'
              );
            }
            return (
              '<line x1="' + leftPad2 + '" y1="' + ty + '" x2="' + plotRightX + '" y2="' + ty + '" stroke="' + (isBase ? '#CBD5E1' : '#EDF3FC') + '" stroke-width="' + (isBase ? '1.4' : '1') + '"></line>' +
              '<text x="' + (leftPad2 - 12) + '" y="' + (ty + 4) + '" text-anchor="end" font-size="11" font-weight="500" fill="#64748B">' + tv + 'd</text>'
            );
          })
          .join('');

        // Línea SLA 45 días con etiqueta cápsula fuera del área de barras (cero solapamiento con barras)
        const slaBadgeSvg =
          '<line x1="' + leftPad2 + '" y1="' + sla45Y + '" x2="' + plotRightX + '" y2="' + sla45Y + '" stroke="#60A5FA" stroke-width="1.5" stroke-dasharray="6 4"></line>' +
          '<text x="' + (leftPad2 - 12) + '" y="' + (sla45Y + 4) + '" text-anchor="end" font-size="11" font-weight="700" fill="#0051BA">45d</text>' +
          '<rect x="' + (plotRightX + 10) + '" y="' + (sla45Y - 11) + '" width="84" height="22" rx="11" fill="#EBF2FE" stroke="#BFDBFE" stroke-width="1"></rect>' +
          '<text x="' + (plotRightX + 52) + '" y="' + (sla45Y + 4) + '" text-anchor="middle" font-size="10.5" font-weight="700" fill="#0051BA">SLA: 45 días</text>';

        const groupsSvg = vList
          .map(function (v, idx) {
            const colLeft = leftPad2 + idx * groupW;
            const gx = colLeft + Math.floor(groupW / 2);
            const isOpen = !v.fechaIngresoReparado && !!v.fechaDespacho;
            const shopDays = v.diasReparacion !== null && v.diasReparacion !== undefined
              ? v.diasReparacion
              : (v.elapsedOpenDays !== null ? v.elapsedOpenDays : null);

            const hasGap = idx > 0 && v.scopedGapDays !== null && v.scopedGapDays !== undefined;
            const barW = 46;
            const pairGap = 30; // 76px entre centros de barras -> etiquetas de dos líneas nunca se tocan

            const shopX = hasGap ? (gx - Math.floor(pairGap / 2) - barW) : (gx - Math.floor(barW / 2));
            const shopCx = shopX + Math.floor(barW / 2);
            const shopH = shopDays !== null ? Math.max(12, Math.round((shopDays / maxDaysScale) * maxBarH2)) : 10;
            const shopTopY = baseY2 - shopH;
            const shopFill = isOpen
              ? '#D97706'
              : (shopDays !== null && shopDays > 45 ? '#7C3AED' : '#0051BA');
            const shopValTop = shopDays !== null ? (shopDays + (shopDays === 1 ? ' día' : ' días')) : 'Sin dato';
            const shopValSub = isOpen ? 'En curso' : 'En taller';

            let gapSvg = '';
            if (hasGap) {
              const gDays = v.scopedGapDays;
              const gapX = gx + Math.floor(pairGap / 2);
              const gapCx = gapX + Math.floor(barW / 2);
              const gH = Math.max(12, Math.round((gDays / maxDaysScale) * maxBarH2));
              const gTopY = baseY2 - gH;
              const gFill = gDays <= 90 ? '#DC2626' : '#16A34A';
              const gTextFill = gDays <= 90 ? '#991B1B' : '#14532D';
              gapSvg =
                '<rect x="' + gapX + '" y="' + gTopY + '" width="' + barW + '" height="' + gH + '" rx="7" fill="' + gFill + '"></rect>' +
                '<text x="' + gapCx + '" y="' + (gTopY - 19) + '" text-anchor="middle" font-size="12.5" font-weight="700" fill="' + gTextFill + '">' +
                gDays + (gDays === 1 ? ' día' : ' días') +
                '</text>' +
                '<text x="' + gapCx + '" y="' + (gTopY - 7) + '" text-anchor="middle" font-size="10" font-weight="600" fill="' + gTextFill + '">En planta</text>';
            }

            const sepColLine = idx > 0
              ? '<line x1="' + colLeft + '" y1="' + (topPad2 - 12) + '" x2="' + colLeft + '" y2="' + (baseY2 + 58) + '" stroke="#EEF3FB" stroke-width="1"></line>'
              : '';

            const provName = (v.proveedor || 'Sin proveedor').slice(0, 24);
            const dateRange = (v.fechaDespacho ? formatIsoEs(v.fechaDespacho) : '—') +
              ' → ' +
              (v.fechaIngresoReparado ? formatIsoEs(v.fechaIngresoReparado) : 'En taller');

            return (
              '<g>' +
              sepColLine +
              '<rect x="' + shopX + '" y="' + shopTopY + '" width="' + barW + '" height="' + shopH + '" rx="7" fill="' + shopFill + '"></rect>' +
              '<text x="' + shopCx + '" y="' + (shopTopY - 19) + '" text-anchor="middle" font-size="12.5" font-weight="700" fill="#0F1D35">' +
              escapeHtml(shopValTop) +
              '</text>' +
              '<text x="' + shopCx + '" y="' + (shopTopY - 7) + '" text-anchor="middle" font-size="10" font-weight="600" fill="#475569">' +
              escapeHtml(shopValSub) +
              '</text>' +
              gapSvg +
              '<text x="' + gx + '" y="' + (baseY2 + 22) + '" text-anchor="middle" font-size="12.5" font-weight="700" fill="#0F1D35">' +
              (idx + 1) + '.ª Renovación · MEP ' + escapeHtml(v.ciclo) +
              '</text>' +
              '<text x="' + gx + '" y="' + (baseY2 + 40) + '" text-anchor="middle" font-size="11.5" font-weight="600" fill="#0051BA">' +
              escapeHtml(provName) +
              '</text>' +
              '<text x="' + gx + '" y="' + (baseY2 + 56) + '" text-anchor="middle" font-size="10.5" font-weight="500" fill="#5C6F8C">' +
              escapeHtml(dateRange) +
              '</text>' +
              '</g>'
            );
          })
          .join('');

        const detailCardsHtml = vList
          .map(function (v, idx) {
            const isOpen = !v.fechaIngresoReparado && !!v.fechaDespacho;
            const shopDays = v.diasReparacion !== null && v.diasReparacion !== undefined
              ? v.diasReparacion
              : (v.elapsedOpenDays !== null ? v.elapsedOpenDays : null);

            let shopTagStyle = 'background:#EBF2FE;border-color:#C2D8FB;color:#00439C;';
            let shopTagTxt = 'Taller: sin fecha';
            if (shopDays !== null) {
              if (isOpen) {
                shopTagStyle = 'background:#FEF3C7;border-color:#FDE68A;color:#B45309;';
                shopTagTxt = 'En taller: ' + shopDays + 'd';
              } else if (shopDays > 45) {
                shopTagStyle = 'background:#F3E8FF;border-color:#DDD6FE;color:#6D28D9;';
                shopTagTxt = 'Taller: ' + shopDays + 'd (> 45d)';
              } else {
                shopTagTxt = 'Taller: ' + shopDays + 'd';
              }
            }

            let plantTagHtml = '';
            if (idx > 0 && v.scopedGapDays !== null && v.scopedGapDays !== undefined) {
              const gDays = v.scopedGapDays;
              const pStyle = gDays <= 90
                ? 'background:#FEF2F2;border-color:#FECACA;color:#991B1B;'
                : 'background:#DCFCE7;border-color:#BBF7D0;color:#166534;';
              plantTagHtml = '<span class="mep-comp-metric-tag" style="' + pStyle + '">Planta: ' + gDays + 'd</span>';
            } else if (idx === 0) {
              plantTagHtml = '<span class="mep-comp-metric-tag" style="background:#EEF3FA;border-color:#DAE4F2;color:#475569;">1.er envío del periodo</span>';
            }

            const dateRange = (v.fechaDespacho ? formatIsoEs(v.fechaDespacho) : '—') +
              ' → ' +
              (v.fechaIngresoReparado ? formatIsoEs(v.fechaIngresoReparado) : 'En taller');
            const provFull = (v.proveedor || 'Sin proveedor registrado').trim();
            const causeFull = (v.causa || '').trim();

            return (
              '<div class="mep-comp-visit-card tabular">' +
              '<div class="mep-comp-visit-top">' +
              '<span class="mep-comp-visit-num"><span class="mep-comp-visit-num-pill">' + (idx + 1) + '.ª</span>MEP ' + escapeHtml(v.ciclo) + '</span>' +
              (v.ordenPm04 ? ('<span class="mep-comp-visit-order">PM04 ' + escapeHtml(v.ordenPm04) + '</span>') : '') +
              '</div>' +
              '<div class="mep-comp-visit-prov-row">' +
              '<span class="mep-comp-visit-prov">' + escapeHtml(provFull) + '</span>' +
              (v.scopedSameProv ? '<span class="mep-comp-visit-repeat">↻ Mismo proveedor</span>' : '') +
              '</div>' +
              '<span class="mep-comp-visit-dates">' + escapeHtml(dateRange) + '</span>' +
              '<div class="mep-comp-visit-metrics">' +
              '<span class="mep-comp-metric-tag" style="' + shopTagStyle + '">' + escapeHtml(shopTagTxt) + '</span>' +
              plantTagHtml +
              '</div>' +
              (causeFull ? ('<div class="mep-comp-visit-cause">' + escapeHtml(causeFull) + '</div>') : '') +
              '</div>'
            );
          })
          .join('');

        visitsWrap.innerHTML =
          '<div class="mep-comp-scroll-wrap">' +
          '<svg class="mep-svg-chart tabular" style="width:' + svgW2 + 'px;height:' + svgH2 + 'px;display:block;" viewBox="0 0 ' + svgW2 + ' ' + svgH2 + '" role="img" aria-label="Gráfica por cada renovación del motor">' +
          yGridSvg +
          slaBadgeSvg +
          groupsSvg +
          '</svg>' +
          '</div>' +
          '<div class="mep-chart-legend mep-comp-legend-bar">' +
          '<span class="mep-legend-item"><span class="mep-legend-swatch" style="background:#0051BA;"></span>Taller ≤ 45 días (Azul)</span>' +
          '<span class="mep-legend-item"><span class="mep-legend-swatch" style="background:#7C3AED;"></span>Taller &gt; 45 días (Morado)</span>' +
          '<span class="mep-legend-item"><span class="mep-legend-swatch" style="background:#D97706;"></span>En taller actualmente (Ámbar)</span>' +
          '<span class="mep-legend-item"><span class="mep-legend-swatch" style="background:#16A34A;"></span>Operación en planta &gt; 90 días (Verde)</span>' +
          '<span class="mep-legend-item"><span class="mep-legend-swatch" style="background:#DC2626;"></span>Reincidencia en planta ≤ 90 días (Rojo)</span>' +
          '</div>' +
          '<div class="mep-comp-visits-grid">' +
          detailCardsHtml +
          '</div>';
      }
    }

    function buildSelectHtml(options, currentVal, dataAttrs, badValues, warnValues) {
      const upper = String(currentVal || '').trim().toUpperCase();
      let extraCls = '';
      if (badValues && badValues.indexOf(upper) !== -1) extraCls = ' is-alert-val';
      else if (warnValues && warnValues.indexOf(upper) !== -1) extraCls = ' is-warn-val';

      return (
        '<select class="insp-control insp-select' + extraCls + '" ' + dataAttrs + '>' +
        options
          .map(function (opt) {
            const sel = opt === upper ? ' selected' : '';
            return '<option value="' + escapeHtml(opt) + '"' + sel + '>' + escapeHtml(opt) + '</option>';
          })
          .join('') +
        '</select>'
      );
    }

    function getCurrentRevisionMonthLabel() {
      const tp = state.todayIso.split('-');
      const mIdx = Math.max(0, Math.min(11, parseInt(tp[1], 10) - 1));
      const rawName = MONTHS_ES[mIdx] || 'mes actual';
      return rawName.charAt(0).toUpperCase() + rawName.slice(1);
    }

    function updateInspectionBannerDom(sched) {
      const bannerEl = document.getElementById('inspStatusBanner');
      const iconEl = document.getElementById('inspBannerIcon');
      const headingEl = document.getElementById('inspBannerHeading');
      const descEl = document.getElementById('inspScheduleDesc');
      const badgeEl = document.getElementById('inspScheduleBadge');

      if (bannerEl) {
        bannerEl.classList.toggle('is-done', !!sched.doneThisMonth);
        bannerEl.classList.toggle('is-pending', !sched.doneThisMonth);
      }
      if (iconEl) {
        iconEl.innerHTML = sched.doneThisMonth
          ? '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"><polyline points="20 6 9 17 4 12"></polyline></svg>'
          : '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="10"></circle><line x1="12" y1="8" x2="12" y2="12"></line><line x1="12" y1="16" x2="12.01" y2="16"></line></svg>';
      }
      if (headingEl) {
        headingEl.textContent = sched.bannerHeading;
      }
      if (descEl) {
        descEl.textContent = sched.bannerSub;
      }
      if (badgeEl) {
        badgeEl.className = 'status-pill tabular ' + sched.pillClass;
        badgeEl.innerHTML =
          '<span class="status-dot ' + sched.dotClass + '"></span>' +
          '<span>' + escapeHtml(sched.badgeText) + '</span>';
      }
    }

    function renderInspeccionModule() {
      const ins = state.inspeccion;
      const sched = getInspectionScheduleInfo();
      const currentMonthName = getCurrentRevisionMonthLabel();

      const prepBtn = document.getElementById('prepareNextInspectionBtn');
      const prepLbl = document.getElementById('prepareMonthBtnLabel');
      const prepStep = document.getElementById('prepareStepBadge');
      if (prepLbl) {
        prepLbl.textContent = 'Realizar Inspección de ' + currentMonthName;
      }
      if (prepBtn) {
        prepBtn.classList.toggle('is-month-ready', !!sched.doneThisMonth);
        prepBtn.setAttribute(
          'title',
          'Actualizar fecha y revisiones al mes de ' + currentMonthName
        );
      }
      if (prepStep) {
        prepStep.textContent = sched.doneThisMonth ? '✓' : '1';
      }
      const resetBtn = document.getElementById('resetInspectionBtn');
      if (resetBtn) {
        resetBtn.classList.toggle('is-can-undo', !!sched.doneThisMonth);
      }

      updateInspectionBannerDom(sched);

      const fechaIn = document.getElementById('inspFechaInput');
      const inspIn = document.getElementById('inspInspectorInput');
      const unitIn = document.getElementById('inspAreaUnitInput');
      const obsCamIn = document.getElementById('inspObsCamillas');
      const obsExtIn = document.getElementById('inspObsExtintores');
      const obsMsdsIn = document.getElementById('inspObsMsds');

      if (fechaIn && document.activeElement !== fechaIn) fechaIn.value = ins.fecha || '';
      if (inspIn && document.activeElement !== inspIn) inspIn.value = ins.inspector || '';
      if (unitIn && document.activeElement !== unitIn) unitIn.value = ins.unidad || 'MANTENIMIENTO';
      if (obsCamIn && document.activeElement !== obsCamIn) obsCamIn.value = ins.obsCamillas || '';
      if (obsExtIn && document.activeElement !== obsExtIn) obsExtIn.value = ins.obsExtintores || '';
      if (obsMsdsIn && document.activeElement !== obsMsdsIn) obsMsdsIn.value = ins.obsMsds || '';

      const camBadge = document.getElementById('camillasCountBadge');
      if (camBadge) camBadge.textContent = ins.camillas.length + ' / 4';
      const addCamBtn = document.getElementById('addCamillaRowBtn');
      if (addCamBtn) addCamBtn.disabled = ins.camillas.length >= 4;

      const extBadge = document.getElementById('extintoresCountBadge');
      if (extBadge) extBadge.textContent = ins.extintores.length + ' / 8';
      const addExtBtn = document.getElementById('addExtintorRowBtn');
      if (addExtBtn) addExtBtn.disabled = ins.extintores.length >= 8;

      const msdsBadge = document.getElementById('msdsCountBadge');
      if (msdsBadge) msdsBadge.textContent = ins.msds.length + ' / 6';
      const addMsdsBtn = document.getElementById('addMsdsRowBtn');
      if (addMsdsBtn) addMsdsBtn.disabled = ins.msds.length >= 6;

      const camBody = document.getElementById('inspCamillasBody');
      if (camBody) {
        camBody.innerHTML = ins.camillas
          .map(function (row, idx) {
            return (
              '<tr>' +
              '<td class="insp-row-num tabular">' + (idx + 1) + '</td>' +
              '<td><input type="text" class="insp-control" data-insp-sec="camillas" data-insp-idx="' + idx + '" data-insp-key="area" value="' + escapeHtml(row.area) + '"></td>' +
              '<td><input type="text" class="insp-control" data-insp-sec="camillas" data-insp-idx="' + idx + '" data-insp-key="ubicacion" value="' + escapeHtml(row.ubicacion) + '"></td>' +
              '<td>' + buildSelectHtml(['SI', 'NO'], row.senalizacion, 'data-insp-sec="camillas" data-insp-idx="' + idx + '" data-insp-key="senalizacion"', ['NO'], []) + '</td>' +
              '<td>' + buildSelectHtml(['SI', 'NO'], row.limpieza, 'data-insp-sec="camillas" data-insp-idx="' + idx + '" data-insp-key="limpieza"', ['NO'], []) + '</td>' +
              '<td>' + buildSelectHtml(['BUENA', 'REGULAR', 'MALA'], row.estado, 'data-insp-sec="camillas" data-insp-idx="' + idx + '" data-insp-key="estado"', ['MALA'], ['REGULAR']) + '</td>' +
              '<td>' + buildSelectHtml(['BUENO', 'REGULAR', 'OBSTRUIDO', 'MALO'], row.acceso, 'data-insp-sec="camillas" data-insp-idx="' + idx + '" data-insp-key="acceso"', ['OBSTRUIDO', 'MALO'], ['REGULAR']) + '</td>' +
              '<td><input type="month" class="insp-control tabular" data-insp-sec="camillas" data-insp-idx="' + idx + '" data-insp-key="ultimaRevisionYm" value="' + escapeHtml(row.ultimaRevisionYm) + '"></td>' +
              '<td>' +
              (ins.camillas.length > 1
                ? '<button type="button" class="insp-remove-row-btn" data-insp-remove="camillas" data-insp-idx="' + idx + '" title="Eliminar fila">×</button>'
                : '') +
              '</td>' +
              '</tr>'
            );
          })
          .join('');
      }

      const extBody = document.getElementById('inspExtintoresBody');
      if (extBody) {
        extBody.innerHTML = ins.extintores
          .map(function (row, idx) {
            return (
              '<tr>' +
              '<td class="insp-row-num tabular">' + (idx + 1) + '</td>' +
              '<td><input type="text" class="insp-control" data-insp-sec="extintores" data-insp-idx="' + idx + '" data-insp-key="ubicacion" value="' + escapeHtml(row.ubicacion) + '"></td>' +
              '<td>' + buildSelectHtml(['COMPLETA', 'BAJA', 'DESCARGADO', 'VENCIDA'], row.condicionCarga, 'data-insp-sec="extintores" data-insp-idx="' + idx + '" data-insp-key="condicionCarga"', ['DESCARGADO', 'VENCIDA'], ['BAJA']) + '</td>' +
              '<td>' + buildSelectHtml(['SI', 'NO'], row.senalizacion, 'data-insp-sec="extintores" data-insp-idx="' + idx + '" data-insp-key="senalizacion"', ['NO'], []) + '</td>' +
              '<td>' + buildSelectHtml(['BUENO', 'REGULAR', 'OBSTRUIDO', 'MALO'], row.acceso, 'data-insp-sec="extintores" data-insp-idx="' + idx + '" data-insp-key="acceso"', ['OBSTRUIDO', 'MALO'], ['REGULAR']) + '</td>' +
              '<td><input type="month" class="insp-control tabular" data-insp-sec="extintores" data-insp-idx="' + idx + '" data-insp-key="ultimaRevisionYm" value="' + escapeHtml(row.ultimaRevisionYm) + '"></td>' +
              '<td>' +
              (ins.extintores.length > 1
                ? '<button type="button" class="insp-remove-row-btn" data-insp-remove="extintores" data-insp-idx="' + idx + '" title="Eliminar extintor">×</button>'
                : '') +
              '</td>' +
              '</tr>'
            );
          })
          .join('');
      }

      const msdsBody = document.getElementById('inspMsdsBody');
      if (msdsBody) {
        msdsBody.innerHTML = ins.msds
          .map(function (row, idx) {
            return (
              '<tr>' +
              '<td class="insp-row-num tabular">' + (idx + 1) + '</td>' +
              '<td><input type="text" class="insp-control" data-insp-sec="msds" data-insp-idx="' + idx + '" data-insp-key="areaNombre" value="' + escapeHtml(row.areaNombre) + '"></td>' +
              '<td>' + buildSelectHtml(['BUENO', 'REGULAR', 'MALO'], row.acceso, 'data-insp-sec="msds" data-insp-idx="' + idx + '" data-insp-key="acceso"', ['MALO'], ['REGULAR']) + '</td>' +
              '<td>' + buildSelectHtml(['BUENA', 'REGULAR', 'MALA', 'NO'], row.senalizacion, 'data-insp-sec="msds" data-insp-idx="' + idx + '" data-insp-key="senalizacion"', ['MALA', 'NO'], ['REGULAR']) + '</td>' +
              '<td>' + buildSelectHtml(['BUENO', 'REGULAR', 'MALO'], row.estadoGeneral, 'data-insp-sec="msds" data-insp-idx="' + idx + '" data-insp-key="estadoGeneral"', ['MALO'], ['REGULAR']) + '</td>' +
              '<td>' +
              (ins.msds.length > 1
                ? '<button type="button" class="insp-remove-row-btn" data-insp-remove="msds" data-insp-idx="' + idx + '" title="Eliminar área MSDS">×</button>'
                : '') +
              '</td>' +
              '</tr>'
            );
          })
          .join('');
      }
    }

    function isoDateToExcelSerial(iso) {
      if (!iso) return null;
      const p = String(iso).split('-');
      if (p.length < 2) return null;
      const yyyy = parseInt(p[0], 10);
      const mm = parseInt(p[1], 10);
      const dd = p[2] ? parseInt(p[2], 10) : 1;
      if (isNaN(yyyy) || isNaN(mm) || isNaN(dd)) return null;
      return Math.round((Date.UTC(yyyy, mm - 1, dd) - Date.UTC(1899, 11, 30)) / 86400000);
    }

    const CRC32_TABLE = (function () {
      const t = new Uint32Array(256);
      for (let i = 0; i < 256; i++) {
        let c = i;
        for (let k = 0; k < 8; k++) {
          c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
        }
        t[i] = c >>> 0;
      }
      return t;
    })();

    function computeCrc32(bytes) {
      let crc = 0xFFFFFFFF;
      for (let i = 0; i < bytes.length; i++) {
        crc = CRC32_TABLE[(crc ^ bytes[i]) & 0xFF] ^ (crc >>> 8);
      }
      return (crc ^ 0xFFFFFFFF) >>> 0;
    }

    async function buildFilledInspeccionXlsxBytes() {
      const b64 = typeof window !== 'undefined' ? window.INSPECCION_TEMPLATE_B64 : '';
      if (!b64) {
        throw new Error('No se encontró la plantilla Excel base de inspección.');
      }
      const binStr = atob(b64);
      const srcBytes = new Uint8Array(binStr.length);
      for (let i = 0; i < binStr.length; i++) srcBytes[i] = binStr.charCodeAt(i);
      const srcView = new DataView(srcBytes.buffer);

      let eocd = -1;
      for (let i = srcBytes.length - 22; i >= Math.max(0, srcBytes.length - 65557); i--) {
        if (srcView.getUint32(i, true) === 0x06054b50) {
          eocd = i;
          break;
        }
      }
      if (eocd === -1) throw new Error('Plantilla ZIP inválida.');

      const totalEntries = srcView.getUint16(eocd + 10, true);
      const cdOffset = srcView.getUint32(eocd + 16, true);
      const dec = new TextDecoder('utf-8');
      const enc = new TextEncoder();
      const zipEntries = [];
      let ptr = cdOffset;

      for (let e = 0; e < totalEntries; e++) {
        if (srcView.getUint32(ptr, true) !== 0x02014b50) break;
        const method = srcView.getUint16(ptr + 10, true);
        const dosTime = srcView.getUint16(ptr + 12, true);
        const dosDate = srcView.getUint16(ptr + 14, true);
        const crc = srcView.getUint32(ptr + 16, true);
        const compSize = srcView.getUint32(ptr + 20, true);
        const uncompSize = srcView.getUint32(ptr + 24, true);
        const nameLen = srcView.getUint16(ptr + 28, true);
        const extraLen = srcView.getUint16(ptr + 30, true);
        const commentLen = srcView.getUint16(ptr + 32, true);
        const lfhOffset = srcView.getUint32(ptr + 42, true);

        const nameBytes = srcBytes.subarray(ptr + 46, ptr + 46 + nameLen);
        const name = dec.decode(nameBytes);
        const lfhNameLen = srcView.getUint16(lfhOffset + 26, true);
        const lfhExtraLen = srcView.getUint16(lfhOffset + 28, true);
        const dataStart = lfhOffset + 30 + lfhNameLen + lfhExtraLen;
        const rawData = srcBytes.subarray(dataStart, dataStart + compSize);

        zipEntries.push({
          name: name,
          nameBytes: nameBytes,
          method: method,
          dosTime: dosTime,
          dosDate: dosDate,
          crc: crc,
          compSize: compSize,
          uncompSize: uncompSize,
          data: rawData
        });

        ptr += 46 + nameLen + extraLen + commentLen;
      }

      const sheetEntry = zipEntries.find(function (x) { return x.name === 'xl/worksheets/sheet2.xml'; });
      if (!sheetEntry) throw new Error('No se halló la hoja MAQUINAS en la plantilla.');

      let sheetXmlText = '';
      if (sheetEntry.method === 0) {
        sheetXmlText = dec.decode(sheetEntry.data);
      } else {
        const ds = new DecompressionStream('deflate-raw');
        const writer = ds.writable.getWriter();
        writer.write(sheetEntry.data);
        writer.close();
        const ab = await new Response(ds.readable).arrayBuffer();
        sheetXmlText = dec.decode(ab);
      }

      const xmlNs = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
      const xmlDoc = new DOMParser().parseFromString(sheetXmlText, 'application/xml');
      const cellMap = {};
      const cList = xmlDoc.getElementsByTagName('c');
      for (let i = 0; i < cList.length; i++) {
        const ref = cList[i].getAttribute('r');
        if (ref) cellMap[ref] = cList[i];
      }

      function clearXmlCell(ref) {
        const el = cellMap[ref];
        if (!el) return;
        el.removeAttribute('t');
        while (el.firstChild) el.removeChild(el.firstChild);
      }

      function setXmlNumberCell(ref, numVal) {
        const el = cellMap[ref];
        if (!el) return;
        if (numVal === null || numVal === undefined || isNaN(numVal)) {
          clearXmlCell(ref);
          return;
        }
        el.removeAttribute('t');
        while (el.firstChild) el.removeChild(el.firstChild);
        const vEl = xmlDoc.createElementNS(xmlNs, 'v');
        vEl.textContent = String(numVal);
        el.appendChild(vEl);
      }

      function setXmlTextCell(ref, strVal) {
        const el = cellMap[ref];
        if (!el) return;
        const clean = strVal === null || strVal === undefined ? '' : String(strVal);
        if (!clean.trim()) {
          clearXmlCell(ref);
          return;
        }
        el.setAttribute('t', 'inlineStr');
        while (el.firstChild) el.removeChild(el.firstChild);
        const isEl = xmlDoc.createElementNS(xmlNs, 'is');
        const tEl = xmlDoc.createElementNS(xmlNs, 't');
        tEl.setAttribute('xml:space', 'preserve');
        tEl.textContent = clean;
        isEl.appendChild(tEl);
        el.appendChild(isEl);
      }

      const ins = state.inspeccion;
      setXmlNumberCell('C6', isoDateToExcelSerial(ins.fecha));
      setXmlTextCell('G6', ins.unidad || 'MANTENIMIENTO');
      setXmlTextCell('C8', ins.inspector || '');

      // 1. Camillas (Filas 13..16) + Observaciones C17
      for (let i = 0; i < 4; i++) {
        const r = 13 + i;
        const row = ins.camillas[i];
        if (row && (row.area || row.ubicacion)) {
          setXmlNumberCell('A' + r, i + 1);
          setXmlTextCell('B' + r, row.area);
          setXmlTextCell('C' + r, row.ubicacion);
          setXmlTextCell('E' + r, row.senalizacion);
          setXmlTextCell('F' + r, row.limpieza);
          setXmlTextCell('G' + r, row.estado);
          setXmlTextCell('H' + r, row.acceso);
          setXmlNumberCell('I' + r, row.ultimaRevisionYm ? isoDateToExcelSerial(row.ultimaRevisionYm + '-01') : null);
        } else {
          ['A', 'B', 'C', 'E', 'F', 'G', 'H', 'I'].forEach(function (col) {
            clearXmlCell(col + r);
          });
        }
      }
      setXmlTextCell('C17', ins.obsCamillas || '');

      // 2. Extintores (Filas 54..61) + Observaciones C62
      for (let i = 0; i < 8; i++) {
        const r = 54 + i;
        const row = ins.extintores[i];
        if (row && row.ubicacion) {
          setXmlNumberCell('A' + r, i + 1);
          setXmlTextCell('B' + r, row.ubicacion);
          setXmlTextCell('E' + r, row.condicionCarga);
          setXmlTextCell('G' + r, row.senalizacion);
          setXmlTextCell('H' + r, row.acceso);
          setXmlNumberCell('I' + r, row.ultimaRevisionYm ? isoDateToExcelSerial(row.ultimaRevisionYm + '-01') : null);
        } else {
          ['A', 'B', 'E', 'G', 'H', 'I'].forEach(function (col) {
            clearXmlCell(col + r);
          });
        }
      }
      setXmlTextCell('C62', ins.obsExtintores || '');

      // 3. MSDS (Filas 69..74) + Observaciones C76
      for (let i = 0; i < 6; i++) {
        const r = 69 + i;
        setXmlNumberCell('A' + r, i + 1);
        const row = ins.msds[i];
        if (row && row.areaNombre) {
          setXmlTextCell('B' + r, row.areaNombre);
          setXmlTextCell('E' + r, row.acceso);
          setXmlTextCell('F' + r, row.senalizacion);
          setXmlTextCell('H' + r, row.estadoGeneral);
        } else {
          ['B', 'E', 'F', 'H'].forEach(function (col) {
            clearXmlCell(col + r);
          });
        }
      }
      setXmlTextCell('C76', ins.obsMsds || 'SIN OBSERVACIONES');

      const updatedXml = new XMLSerializer().serializeToString(xmlDoc);
      const updatedBytes = enc.encode(updatedXml);
      sheetEntry.method = 0; // STORE sin recompresión: estándar PKZIP compatible con Excel
      sheetEntry.data = updatedBytes;
      sheetEntry.compSize = updatedBytes.length;
      sheetEntry.uncompSize = updatedBytes.length;
      sheetEntry.crc = computeCrc32(updatedBytes);

      // Reensamblar archivo ZIP (.xlsx)
      let bodyBytesLen = 0;
      let cdBytesLen = 0;
      zipEntries.forEach(function (ent) {
        bodyBytesLen += 30 + ent.nameBytes.length + ent.data.length;
        cdBytesLen += 46 + ent.nameBytes.length;
      });

      const out = new Uint8Array(bodyBytesLen + cdBytesLen + 22);
      const outView = new DataView(out.buffer);
      let offset = 0;
      const localOffsets = [];

      zipEntries.forEach(function (ent) {
        localOffsets.push(offset);
        outView.setUint32(offset, 0x04034b50, true);
        outView.setUint16(offset + 4, 20, true);
        outView.setUint16(offset + 6, 0, true);
        outView.setUint16(offset + 8, ent.method, true);
        outView.setUint16(offset + 10, ent.dosTime, true);
        outView.setUint16(offset + 12, ent.dosDate, true);
        outView.setUint32(offset + 14, ent.crc, true);
        outView.setUint32(offset + 18, ent.compSize, true);
        outView.setUint32(offset + 22, ent.uncompSize, true);
        outView.setUint16(offset + 26, ent.nameBytes.length, true);
        outView.setUint16(offset + 28, 0, true);
        out.set(ent.nameBytes, offset + 30);
        out.set(ent.data, offset + 30 + ent.nameBytes.length);
        offset += 30 + ent.nameBytes.length + ent.data.length;
      });

      const cdStart = offset;
      zipEntries.forEach(function (ent, idx) {
        outView.setUint32(offset, 0x02014b50, true);
        outView.setUint16(offset + 4, 20, true);
        outView.setUint16(offset + 6, 20, true);
        outView.setUint16(offset + 8, 0, true);
        outView.setUint16(offset + 10, ent.method, true);
        outView.setUint16(offset + 12, ent.dosTime, true);
        outView.setUint16(offset + 14, ent.dosDate, true);
        outView.setUint32(offset + 16, ent.crc, true);
        outView.setUint32(offset + 20, ent.compSize, true);
        outView.setUint32(offset + 24, ent.uncompSize, true);
        outView.setUint16(offset + 28, ent.nameBytes.length, true);
        outView.setUint16(offset + 30, 0, true);
        outView.setUint16(offset + 32, 0, true);
        outView.setUint16(offset + 34, 0, true);
        outView.setUint16(offset + 36, 0, true);
        outView.setUint32(offset + 38, 0, true);
        outView.setUint32(offset + 42, localOffsets[idx], true);
        out.set(ent.nameBytes, offset + 46);
        offset += 46 + ent.nameBytes.length;
      });

      const cdSize = offset - cdStart;
      outView.setUint32(offset, 0x06054b50, true);
      outView.setUint16(offset + 4, 0, true);
      outView.setUint16(offset + 6, 0, true);
      outView.setUint16(offset + 8, zipEntries.length, true);
      outView.setUint16(offset + 10, zipEntries.length, true);
      outView.setUint32(offset + 12, cdSize, true);
      outView.setUint32(offset + 16, cdStart, true);
      outView.setUint16(offset + 20, 0, true);

      return out;
    }

    async function handleDownloadInspeccionExcel() {
      const btn = document.getElementById('downloadInspeccionExcelBtn');
      if (btn) btn.disabled = true;
      try {
        saveInspeccionLocal();
        const xlsxBytes = await buildFilledInspeccionXlsxBytes();
        const ym = (state.inspeccion.fecha || state.todayIso).slice(0, 7);
        const fileName = 'INSPECCION_SEGURIDAD_TALLER_PRINCIPAL_' + ym + '.xlsx';
        triggerBlobDownload(
          new Blob([xlsxBytes], {
            type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
          }),
          fileName
        );
        renderAll();
        showToast('Excel generado automáticamente: ' + fileName);
      } catch (err) {
        showToast('Error al generar Excel de inspección: ' + (err && err.message ? err.message : err));
      } finally {
        if (btn) btn.disabled = false;
      }
    }

    async function handleImportInspeccionExcel(file) {
      if (!file) return;
      if (!/\.xlsx$/i.test(file.name)) {
        showToast('Selecciona un archivo en formato .xlsx para importar.');
        return;
      }
      try {
        const ab = await file.arrayBuffer();
        const xmlMap = await extractXlsxXmlEntriesBrowser(ab);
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

        const sheetXml = xmlMap['xl/worksheets/sheet2.xml'] || xmlMap['xl/worksheets/sheet1.xml'];
        if (!sheetXml) throw new Error('No se encontró la hoja MAQUINAS en el archivo.');
        const sDoc = parser.parseFromString(sheetXml, 'application/xml');
        const cells = {};
        const cNodes = sDoc.getElementsByTagName('c');
        for (let i = 0; i < cNodes.length; i++) {
          const ref = cNodes[i].getAttribute('r');
          const t = cNodes[i].getAttribute('t') || '';
          let val = '';
          if (t === 'inlineStr') {
            const tEl = cNodes[i].getElementsByTagName('t')[0];
            val = tEl ? tEl.textContent : '';
          } else {
            const vEl = cNodes[i].getElementsByTagName('v')[0];
            const rawV = vEl ? vEl.textContent : '';
            val = t === 's' && rawV !== '' ? (sharedStrings[parseInt(rawV, 10)] || '') : rawV;
          }
          if (ref && val !== '') cells[ref] = String(val).trim();
        }

        const importedFecha = normalizeClientExcelDate(cells.C6) || state.inspeccion.fecha;
        const importedCam = [];
        for (let r = 13; r <= 16; r++) {
          if (cells['B' + r] || cells['C' + r]) {
            const revIso = normalizeClientExcelDate(cells['I' + r]);
            importedCam.push({
              area: cells['B' + r] || 'TALLER PRINCIPAL',
              ubicacion: cells['C' + r] || '',
              senalizacion: (cells['E' + r] || 'SI').toUpperCase(),
              limpieza: (cells['F' + r] || 'SI').toUpperCase(),
              estado: (cells['G' + r] || 'BUENA').toUpperCase(),
              acceso: (cells['H' + r] || 'BUENO').toUpperCase(),
              ultimaRevisionYm: revIso ? revIso.slice(0, 7) : importedFecha.slice(0, 7)
            });
          }
        }

        const importedExt = [];
        for (let r = 54; r <= 61; r++) {
          if (cells['B' + r]) {
            const revIso = normalizeClientExcelDate(cells['I' + r]);
            importedExt.push({
              ubicacion: cells['B' + r],
              condicionCarga: (cells['E' + r] || 'COMPLETA').toUpperCase(),
              senalizacion: (cells['G' + r] || 'SI').toUpperCase(),
              acceso: (cells['H' + r] || 'BUENO').toUpperCase(),
              ultimaRevisionYm: revIso ? revIso.slice(0, 7) : importedFecha.slice(0, 7)
            });
          }
        }

        const importedMsds = [];
        for (let r = 69; r <= 74; r++) {
          if (cells['B' + r]) {
            importedMsds.push({
              areaNombre: cells['B' + r],
              acceso: (cells['E' + r] || 'BUENO').toUpperCase(),
              senalizacion: (cells['F' + r] || 'BUENA').toUpperCase(),
              estadoGeneral: (cells['H' + r] || 'BUENO').toUpperCase()
            });
          }
        }

        state.inspeccion = {
          fecha: importedFecha,
          inspector: cells.C8 || state.inspeccion.inspector,
          unidad: cells.G6 || 'MANTENIMIENTO',
          camillas: importedCam.length ? importedCam : state.inspeccion.camillas,
          obsCamillas: cells.C17 || '',
          extintores: importedExt.length ? importedExt : state.inspeccion.extintores,
          obsExtintores: cells.C62 || '',
          msds: importedMsds.length ? importedMsds : state.inspeccion.msds,
          obsMsds: cells.C76 || 'SIN OBSERVACIONES'
        };

        saveInspeccionLocal();
        if (importedFecha.slice(0, 7) < state.todayIso.slice(0, 7)) {
          try {
            localStorage.setItem(INSPECCION_PREV_KEY, JSON.stringify(state.inspeccion));
          } catch (e) {}
        }
        renderAll();
        showToast('Datos de la hoja MAQUINAS importados correctamente.');
      } catch (err) {
        showToast('No se pudo importar el archivo: ' + (err && err.message ? err.message : err));
      }
    }

    function prepareCurrentMonthInspection() {
      const tp = state.todayIso.split('-');
      const tYear = parseInt(tp[0], 10);
      const tMonth0 = parseInt(tp[1], 10) - 1;
      const lastFri = getLastFridayIso(tYear, tMonth0);
      const ym = lastFri.slice(0, 7);

      if ((state.inspeccion.fecha || '').slice(0, 7) < ym) {
        try {
          localStorage.setItem(INSPECCION_PREV_KEY, JSON.stringify(state.inspeccion));
        } catch (e) {}
      }

      state.inspeccion.fecha = lastFri;
      state.inspeccion.camillas.forEach(function (c) { c.ultimaRevisionYm = ym; });
      state.inspeccion.extintores.forEach(function (ex) { ex.ultimaRevisionYm = ym; });

      saveInspeccionLocal();
      renderAll();
      showToast('Fechas actualizadas al último viernes del mes (' + formatIsoEs(lastFri) + '). Verifica estados y descarga el Excel.');
    }

    function resetInspectionToPrevious() {
      let restored = null;
      const todayYm = state.todayIso.slice(0, 7);
      try {
        const rawPrev = localStorage.getItem(INSPECCION_PREV_KEY);
        if (rawPrev) {
          const parsedPrev = JSON.parse(rawPrev);
          if (
            parsedPrev &&
            Array.isArray(parsedPrev.camillas) &&
            String(parsedPrev.fecha || '').slice(0, 7) < todayYm
          ) {
            restored = parsedPrev;
          }
        }
      } catch (e) {}

      if (!restored) {
        restored = JSON.parse(JSON.stringify(DEFAULT_INSPECCION_DATA));
      }

      state.inspeccion = restored;
      saveInspeccionLocal();
      renderAll();
      showToast('Inspección reiniciada al registro anterior (' + formatIsoEs(state.inspeccion.fecha) + ').');
    }

    function renderAll() {
      updateMetricsAndCounts();
      renderTallerOverview();
      renderInspeccionModule();
      renderMepModule();
      renderInspRecipientsUi();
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

    function isNarrowViewport() {
      return typeof window !== 'undefined' && window.matchMedia('(max-width: 960px)').matches;
    }

    function syncModuleAndSidebarUi() {
      const layoutEl = document.getElementById('appLayout');
      const backdropEl = document.getElementById('sidebarBackdrop');
      const toggleBtn = document.getElementById('sidebarToggleBtn');
      const chevronEl = document.getElementById('sidebarToggleChevron');
      const headingEl = document.getElementById('pageMainHeading');
      const tallerSub = document.getElementById('tallerSubtitle');
      const calSub = document.getElementById('calendarioSubtitle');
      const inspSub = document.getElementById('inspeccionSubtitle');
      const mepSub = document.getElementById('mepSubtitle');
      const recSub = document.getElementById('recordatoriosSubtitle');
      const calActions = document.getElementById('calendarTopbarActions');
      const inspActions = document.getElementById('inspeccionTopbarActions');
      const mepActions = document.getElementById('mepTopbarActions');
      const modTaller = document.getElementById('moduleTaller');
      const modCal = document.getElementById('moduleCalendario');
      const modInsp = document.getElementById('moduleInspeccion');
      const modMep = document.getElementById('moduleMep');
      const modRec = document.getElementById('moduleRecordatorios');
      const alertsDrawer = document.getElementById('alertsDrawer');
      const alertsBtn = document.getElementById('toggleAlertsBtn');
      const inspAlertsDrawer = document.getElementById('inspAlertsDrawer');
      const inspAlertsBtn = document.getElementById('toggleInspAlertsBtn');

      if (layoutEl) {
        layoutEl.classList.toggle('is-sidebar-hidden', !!state.sidebarHidden);
        layoutEl.classList.toggle('is-mobile-sidebar-open', !!state.mobileSidebarOpen);
      }
      if (backdropEl) {
        backdropEl.hidden = !state.mobileSidebarOpen;
      }
      if (toggleBtn) {
        const isOpen = isNarrowViewport() ? !!state.mobileSidebarOpen : !state.sidebarHidden;
        const labelText = isOpen ? 'Ocultar barra lateral' : 'Mostrar barra lateral';
        toggleBtn.setAttribute('aria-expanded', isOpen ? 'true' : 'false');
        toggleBtn.setAttribute('aria-label', labelText);
        toggleBtn.setAttribute('title', labelText);
        if (chevronEl) {
          chevronEl.setAttribute('points', isOpen ? '15 15 12 12 15 9' : '13 9 16 12 13 15');
        }
      }

      document.querySelectorAll('[data-module]').forEach(function (tab) {
        const active = tab.getAttribute('data-module') === state.activeModule;
        tab.classList.toggle('is-active', active);
        tab.setAttribute('aria-selected', active ? 'true' : 'false');
      });

      const mod = state.activeModule;
      if (modTaller) modTaller.hidden = mod !== 'taller';
      if (modCal) modCal.hidden = mod !== 'calendario';
      if (modInsp) modInsp.hidden = mod !== 'inspeccion';
      if (modMep) modMep.hidden = mod !== 'mep';
      if (modRec) modRec.hidden = mod !== 'recordatorios';

      const titlesMap = {
        taller: 'Taller Principal de Renovación MTM',
        calendario: 'Calendario de Certificaciones',
        inspeccion: 'Inspección de Seguridad Taller Principal',
        mep: 'Gestión Renovación MEP',
        recordatorios: 'Recordatorios Actividades Diarias'
      };
      const titleText = titlesMap[mod] || titlesMap.taller;

      if (headingEl) headingEl.textContent = titleText;
      if (tallerSub) tallerSub.hidden = mod !== 'taller';
      if (calSub) calSub.hidden = mod !== 'calendario';
      if (inspSub) inspSub.hidden = mod !== 'inspeccion';
      if (mepSub) mepSub.hidden = mod !== 'mep';
      if (recSub) recSub.hidden = mod !== 'recordatorios';
      if (calActions) calActions.hidden = mod !== 'calendario';
      if (inspActions) inspActions.hidden = mod !== 'inspeccion';
      if (mepActions) mepActions.hidden = mod !== 'mep';

      if (mod !== 'calendario' && alertsDrawer && !alertsDrawer.hidden) {
        alertsDrawer.hidden = true;
        if (alertsBtn) alertsBtn.setAttribute('aria-expanded', 'false');
      }
      if (mod !== 'inspeccion' && inspAlertsDrawer && !inspAlertsDrawer.hidden) {
        inspAlertsDrawer.hidden = true;
        if (inspAlertsBtn) inspAlertsBtn.setAttribute('aria-expanded', 'false');
      }

      document.title = titleText + ' · Empresas Polar';
    }

    function setActiveModule(modName) {
      if (
        modName !== 'taller' &&
        modName !== 'calendario' &&
        modName !== 'inspeccion' &&
        modName !== 'mep' &&
        modName !== 'recordatorios'
      ) return;
      state.activeModule = modName;
      if (isNarrowViewport()) {
        state.mobileSidebarOpen = false;
      }
      syncModuleAndSidebarUi();
      renderAll();
    }

    function toggleSidebarVisibility() {
      if (isNarrowViewport()) {
        state.mobileSidebarOpen = !state.mobileSidebarOpen;
      } else {
        state.sidebarHidden = !state.sidebarHidden;
      }
      syncModuleAndSidebarUi();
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
          if (res.inspTriggerInfo) {
            state.inspTriggerEnabled = !!res.inspTriggerInfo.enabled;
            state.inspRecipientEmails = Array.isArray(res.inspTriggerInfo.recipientList)
              ? res.inspTriggerInfo.recipientList.slice()
              : parseEmailsInput(res.inspTriggerInfo.recipientEmail || '');
            saveInspAlertsLocal();
            renderInspRecipientsUi();
          }
          if (res.inspData && Array.isArray(res.inspData.camillas)) {
            state.inspeccion = res.inspData;
            try {
              localStorage.setItem(INSPECCION_CACHE_KEY, JSON.stringify(state.inspeccion));
            } catch (e) {}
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
      // Barra lateral izquierda (botón externo de ocultar/mostrar y cambio de módulo)
      const sidebarToggleBtn = document.getElementById('sidebarToggleBtn');
      const sidebarBackdrop = document.getElementById('sidebarBackdrop');
      const tallerGrid = document.getElementById('tallerModulesGrid');

      if (sidebarToggleBtn) {
        sidebarToggleBtn.addEventListener('click', toggleSidebarVisibility);
      }
      if (sidebarBackdrop) {
        sidebarBackdrop.addEventListener('click', function () {
          state.mobileSidebarOpen = false;
          syncModuleAndSidebarUi();
        });
      }
      document.querySelectorAll('[data-module]').forEach(function (tab) {
        tab.addEventListener('click', function () {
          const targetMod = tab.getAttribute('data-module');
          if (targetMod === 'mep') {
            state.mepSection = 'resumen';
          }
          setActiveModule(targetMod);
        });
      });
      if (tallerGrid) {
        tallerGrid.addEventListener('click', function (e) {
          const eqRow = e.target.closest('[data-taller-eq-id]');
          if (eqRow) {
            const id = eqRow.getAttribute('data-taller-eq-id');
            state.selectedEquipmentId = id;
            const eq = state.items.find(function (x) { return x.id === id; });
            if (eq && eq.expirationDate) {
              jumpToDateIso(eq.expirationDate);
            }
            setActiveModule('calendario');
            return;
          }
          const mepPeriodCard = e.target.closest('[data-taller-mep-period]');
          if (mepPeriodCard) {
            state.mepPeriod = mepPeriodCard.getAttribute('data-taller-mep-period') || 'BOTH';
            state.mepSection = 'renovaciones';
            state.mepPage = 1;
            setActiveModule('mep');
            return;
          }
          const mepMotorRow = e.target.closest('[data-taller-mep-motor]');
          if (mepMotorRow) {
            state.mepSection = 'renovaciones';
            state.mepPeriod = 'BOTH';
            state.mepSelectedMotorKey = mepMotorRow.getAttribute('data-taller-mep-motor') || '';
            setActiveModule('mep');
            return;
          }
          const openModBtn = e.target.closest('[data-open-module]');
          if (openModBtn) {
            const targetMod = openModBtn.getAttribute('data-open-module');
            if (targetMod === 'mep') {
              state.mepSection = 'resumen';
            }
            setActiveModule(targetMod);
          }
        });
      }

      // Eventos Pestaña 4: Sub-pestañas de Apartados, Botón Volver al Resumen y Tarjetas Rectangulares
      document.querySelectorAll('[data-mep-section]').forEach(function (btn) {
        btn.addEventListener('click', function () {
          const nextSec = btn.getAttribute('data-mep-section') || 'resumen';
          if (state.mepSection === nextSec) return;
          state.mepSection = nextSec;
          renderMepModule();
        });
      });

      // Selector de Periodo (25-26 | 26-27 | Combinado) y Gráficas de Historial por Motor
      document.querySelectorAll('[data-mep-period]').forEach(function (btn) {
        btn.addEventListener('click', function () {
          const nextPeriod = btn.getAttribute('data-mep-period') || 'BOTH';
          if (state.mepPeriod === nextPeriod) return;
          state.mepPeriod = nextPeriod;
          state.mepPage = 1;
          renderMepModule();
        });
      });

      document.querySelectorAll('[data-mep-renov-mode]').forEach(function (btn) {
        btn.addEventListener('click', function () {
          const nextMode = btn.getAttribute('data-mep-renov-mode') || 'puntos';
          if (state.mepRenovMode === nextMode) return;
          state.mepRenovMode = nextMode;
          renderMepModule();
        });
      });

      document.querySelectorAll('[data-mep-freq]').forEach(function (btn) {
        btn.addEventListener('click', function () {
          const nextFreq = btn.getAttribute('data-mep-freq') || 'all';
          if (state.mepFreqFilter === nextFreq) return;
          state.mepFreqFilter = nextFreq;
          state.mepPage = 1;
          renderMepModule();
        });
      });

      const mepMatSelect = document.getElementById('mepMaterialFilterSelect');
      if (mepMatSelect) {
        mepMatSelect.addEventListener('change', function () {
          state.mepMaterialFilter = mepMatSelect.value || 'ALL';
          state.mepPage = 1;
          renderMepModule();
        });
      }

      const step1SearchIn = document.getElementById('mepStep1SearchInput');
      if (step1SearchIn) {
        step1SearchIn.addEventListener('input', function () {
          state.mepMotorSearch = step1SearchIn.value || '';
          state.mepPage = 1;
          renderMepModule();
        });
      }

      const step1ClearBtn = document.getElementById('mepStep1ClearSearchBtn');
      if (step1ClearBtn) {
        step1ClearBtn.addEventListener('click', function () {
          state.mepMotorSearch = '';
          state.mepPage = 1;
          if (step1SearchIn) {
            step1SearchIn.value = '';
            step1SearchIn.focus();
          }
          renderMepModule();
        });
      }

      const step1SerieIn = document.getElementById('mepStep1SerieInput');
      if (step1SerieIn) {
        step1SerieIn.addEventListener('input', function () {
          state.mepSerieSearch = step1SerieIn.value || '';
          state.mepPage = 1;
          renderMepModule();
        });
      }

      const step1ClearSerieBtn = document.getElementById('mepStep1ClearSerieBtn');
      if (step1ClearSerieBtn) {
        step1ClearSerieBtn.addEventListener('click', function () {
          state.mepSerieSearch = '';
          state.mepPage = 1;
          if (step1SerieIn) {
            step1SerieIn.value = '';
            step1SerieIn.focus();
          }
          renderMepModule();
        });
      }

      function bindInlineQuickSearch(inputId) {
        const qEl = document.getElementById(inputId);
        if (!qEl) return;
        qEl.addEventListener('input', function () {
          state.mepInlineQuickSearch = qEl.value || '';
          if (state.mepInlineQuickSearch.trim()) {
            const scoped = getScopedMepMotors(state.mepPeriod || 'BOTH');
            const pool = scoped.list.filter(matchesMepMotorFilters);
            const searchBase = pool.length ? pool : scoped.list;
            const match = searchBase.find(function (m) {
              return matchesInlineQuickQuery(m, state.mepInlineQuickSearch);
            });
            if (match && match.motorKey !== state.mepSelectedMotorKey) {
              state.mepSelectedMotorKey = match.motorKey;
              syncMepPageToSelectedMotor();
            }
          }
          renderMepModule();
        });
      }
      bindInlineQuickSearch('mepInlineMotorQuickSearch');
      bindInlineQuickSearch('mepInlineCompQuickSearch');

      function bindInlineMotorSelect(selId) {
        const selEl = document.getElementById(selId);
        if (!selEl) return;
        selEl.addEventListener('change', function () {
          const nextKey = selEl.value;
          if (!nextKey) return;
          state.mepSelectedMotorKey = nextKey;
          syncMepPageToSelectedMotor();
          renderMepModule();
        });
      }
      bindInlineMotorSelect('mepInlineMotorSelect');
      bindInlineMotorSelect('mepInlineCompMotorSelect');

      const toggleDotsFsBtn = document.getElementById('mepToggleDotsFullscreenBtn');
      if (toggleDotsFsBtn) {
        toggleDotsFsBtn.addEventListener('click', function () {
          setDotsFullscreen(!state.mepDotsFullscreen);
        });
      }

      document.addEventListener('fullscreenchange', function () {
        if (!document.fullscreenElement && state.mepDotsFullscreen) {
          state.mepDotsFullscreen = false;
          renderMepModule();
        }
      });

      // Zoom con rueda del ratón y arrastre con clic en Pantalla Completa de la Gráfica
      const dotsSvgContainerEl = document.getElementById('mepMotorsDotsSvgBox');
      let fsDragMoved = false;
      if (dotsSvgContainerEl) {
        dotsSvgContainerEl.addEventListener('wheel', function (e) {
          if (!state.mepDotsFullscreen) return;
          const stage = e.target && e.target.closest ? e.target.closest('#mepDotsScrollStage') : null;
          if (!stage) return;
          if (e.shiftKey) return; // permitir Shift + rueda para scroll horizontal nativo
          e.preventDefault();
          const factor = e.deltaY < 0 ? 1.16 : 0.86;
          applyFullscreenZoom((state.mepFsZoom || 1) * factor, e.clientX, e.clientY);
        }, { passive: false });

        let isPanning = false;
        let startX = 0;
        let startY = 0;
        let initSL = 0;
        let initST = 0;
        let activeStage = null;

        dotsSvgContainerEl.addEventListener('mousedown', function (e) {
          if (!state.mepDotsFullscreen || e.button !== 0) return;
          const stage = e.target && e.target.closest ? e.target.closest('#mepDotsScrollStage') : null;
          if (!stage) return;
          isPanning = true;
          fsDragMoved = false;
          activeStage = stage;
          startX = e.clientX;
          startY = e.clientY;
          initSL = stage.scrollLeft;
          initST = stage.scrollTop;
          stage.classList.add('is-dragging');
        });

        document.addEventListener('mousemove', function (e) {
          if (!isPanning || !activeStage) return;
          const dx = e.clientX - startX;
          const dy = e.clientY - startY;
          if (Math.abs(dx) > 4 || Math.abs(dy) > 4) {
            fsDragMoved = true;
          }
          activeStage.scrollLeft = initSL - dx;
          activeStage.scrollTop = initST - dy;
        });

        document.addEventListener('mouseup', function () {
          if (!isPanning) return;
          isPanning = false;
          if (activeStage) activeStage.classList.remove('is-dragging');
          activeStage = null;
          setTimeout(function () { fsDragMoved = false; }, 0);
        });
      }

      const modMepEl = document.getElementById('moduleMep');
      if (modMepEl) {
        modMepEl.addEventListener('click', function (e) {
          if (fsDragMoved) return;
          const zoomBtn = e.target.closest('[data-mep-fs-zoom]');
          if (zoomBtn) {
            const zAct = zoomBtn.getAttribute('data-mep-fs-zoom');
            if (zAct === 'in') applyFullscreenZoom((state.mepFsZoom || 1) + 0.25);
            else if (zAct === 'out') applyFullscreenZoom((state.mepFsZoom || 1) - 0.20);
            else applyFullscreenZoom(1);
            return;
          }
          const toggleFsInline = e.target.closest('[data-mep-toggle-fs]');
          if (toggleFsInline) {
            setDotsFullscreen(!state.mepDotsFullscreen);
            return;
          }
          const kpiPeriodBtn = e.target.closest('[data-mep-kpi-period]');
          if (kpiPeriodBtn) {
            const nextP = kpiPeriodBtn.getAttribute('data-mep-kpi-period') || 'BOTH';
            if (state.mepPeriod !== nextP) {
              state.mepPeriod = nextP;
              state.mepPage = 1;
              renderMepModule();
            }
            return;
          }
          const openPeriodBtn = e.target.closest('[data-mep-open-period]');
          if (openPeriodBtn) {
            state.mepPeriod = openPeriodBtn.getAttribute('data-mep-open-period') || 'BOTH';
            state.mepSection = openPeriodBtn.getAttribute('data-mep-open-sec') || 'renovaciones';
            renderMepModule();
            return;
          }
          const jumpMotorBtn = e.target.closest('[data-mep-jump-motor]');
          if (jumpMotorBtn) {
            if (state.mepDotsFullscreen) {
              setDotsFullscreen(false);
            }
            state.mepSelectedMotorKey = jumpMotorBtn.getAttribute('data-mep-jump-motor') || '';
            state.mepSection = 'renovaciones';
            syncMepPageToSelectedMotor();
            renderMepModule();
            return;
          }
          const scrollMensualBtn = e.target.closest('[data-mep-scroll-mensual]');
          if (scrollMensualBtn) {
            const mKey = scrollMensualBtn.getAttribute('data-mep-select-motor');
            if (mKey) {
              state.mepSelectedMotorKey = mKey;
              renderMepModule();
            }
            const inlineMensualEl = document.getElementById('mepInlineMensualCard');
            if (inlineMensualEl && typeof inlineMensualEl.scrollIntoView === 'function') {
              inlineMensualEl.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
            }
            return;
          }
          const scrollCompBtn = e.target.closest('[data-mep-scroll-comparativa]');
          if (scrollCompBtn) {
            const mKey = scrollCompBtn.getAttribute('data-mep-select-motor');
            if (mKey) {
              state.mepSelectedMotorKey = mKey;
              renderMepModule();
            }
            const inlineCompEl = document.getElementById('mepInlineComparativaCard');
            if (inlineCompEl && typeof inlineCompEl.scrollIntoView === 'function') {
              inlineCompEl.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
            }
            return;
          }
          const scrollTopBtn = e.target.closest('[data-mep-scroll-top]');
          if (scrollTopBtn) {
            const topCardEl = document.getElementById('mepRenovacionesCard');
            if (topCardEl && typeof topCardEl.scrollIntoView === 'function') {
              topCardEl.scrollIntoView({ behavior: 'smooth', block: 'start' });
            }
            return;
          }
          const openSecBtn = e.target.closest('[data-open-mep-section]');
          if (openSecBtn) {
            state.mepSection = openSecBtn.getAttribute('data-open-mep-section') || 'renovaciones';
            const rMode = openSecBtn.getAttribute('data-open-renov-mode');
            if (rMode) state.mepRenovMode = rMode;
            renderMepModule();
            return;
          }
          const cardSecEl = e.target.closest('[data-mep-card-section]');
          if (cardSecEl) {
            state.mepSection = cardSecEl.getAttribute('data-mep-card-section') || 'renovaciones';
            renderMepModule();
            return;
          }
          const pageBtn = e.target.closest('[data-mep-page]');
          if (pageBtn && !pageBtn.disabled) {
            const pNum = parseInt(pageBtn.getAttribute('data-mep-page'), 10);
            if (!isNaN(pNum) && pNum >= 1) {
              state.mepPage = pNum;
              renderMepModule();
            }
            return;
          }
          const psBtn = e.target.closest('[data-mep-pagesize]');
          if (psBtn) {
            const psVal = parseInt(psBtn.getAttribute('data-mep-pagesize'), 10);
            if (!isNaN(psVal)) {
              state.mepPageSize = psVal;
              state.mepPage = 1;
              renderMepModule();
            }
            return;
          }
          const selMotorBtn = e.target.closest('[data-mep-select-motor]');
          if (selMotorBtn) {
            state.mepSelectedMotorKey = selMotorBtn.getAttribute('data-mep-select-motor') || '';
            renderMepModule();
          }
        });
      }
      document.addEventListener('keydown', function (e) {
        if (e.key === 'Escape') {
          if (state.mepDotsFullscreen) {
            setDotsFullscreen(false);
            return;
          }
          if (state.mobileSidebarOpen) {
            state.mobileSidebarOpen = false;
            syncModuleAndSidebarUi();
          }
        }
      });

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

      // Eventos Pestaña 3: Inspección de Seguridad Taller Principal (MAQUINAS)
      const modInspEl = document.getElementById('moduleInspeccion');
      if (modInspEl) {
        modInspEl.addEventListener('input', function (e) {
          const t = e.target;
          if (t.id === 'inspFechaInput') {
            state.inspeccion.fecha = t.value;
            saveInspeccionLocal();
            renderTallerOverview();
            const sched = getInspectionScheduleInfo();
            updateInspectionBannerDom(sched);
            const prepBtn = document.getElementById('prepareNextInspectionBtn');
            const prepStep = document.getElementById('prepareStepBadge');
            if (prepBtn) prepBtn.classList.toggle('is-month-ready', !!sched.doneThisMonth);
            if (prepStep) prepStep.textContent = sched.doneThisMonth ? '✓' : '1';
            const resetBtn = document.getElementById('resetInspectionBtn');
            if (resetBtn) resetBtn.classList.toggle('is-can-undo', !!sched.doneThisMonth);
            return;
          }
          if (t.id === 'inspInspectorInput') {
            state.inspeccion.inspector = t.value;
            saveInspeccionLocal();
            renderTallerOverview();
            return;
          }
          if (t.id === 'inspAreaUnitInput') {
            state.inspeccion.unidad = t.value;
            saveInspeccionLocal();
            return;
          }
          if (t.id === 'inspObsCamillas') {
            state.inspeccion.obsCamillas = t.value;
            saveInspeccionLocal();
            renderTallerOverview();
            return;
          }
          if (t.id === 'inspObsExtintores') {
            state.inspeccion.obsExtintores = t.value;
            saveInspeccionLocal();
            renderTallerOverview();
            return;
          }
          if (t.id === 'inspObsMsds') {
            state.inspeccion.obsMsds = t.value;
            saveInspeccionLocal();
            renderTallerOverview();
            return;
          }

          const sec = t.getAttribute('data-insp-sec');
          const idx = parseInt(t.getAttribute('data-insp-idx') || '-1', 10);
          const key = t.getAttribute('data-insp-key');
          if (sec && idx >= 0 && key && state.inspeccion[sec] && state.inspeccion[sec][idx]) {
            state.inspeccion[sec][idx][key] = t.value;
            saveInspeccionLocal();
            if (t.tagName === 'SELECT') {
              renderInspeccionModule();
            }
            renderTallerOverview();
          }
        });

        modInspEl.addEventListener('click', function (e) {
          const rmBtn = e.target.closest('[data-insp-remove]');
          if (rmBtn) {
            const sec = rmBtn.getAttribute('data-insp-remove');
            const idx = parseInt(rmBtn.getAttribute('data-insp-idx') || '-1', 10);
            if (sec && idx >= 0 && state.inspeccion[sec] && state.inspeccion[sec].length > 1) {
              state.inspeccion[sec].splice(idx, 1);
              saveInspeccionLocal();
              renderAll();
            }
          }
        });
      }

      const setLastFriBtn = document.getElementById('setLastFridayBtn');
      if (setLastFriBtn) {
        setLastFriBtn.addEventListener('click', function () {
          const baseIso = state.inspeccion.fecha || state.todayIso;
          const p = baseIso.split('-');
          const tp = state.todayIso.split('-');
          const yr = parseInt(tp[0], 10);
          const mo0 = parseInt(tp[1], 10) - 1;
          const fri = getLastFridayIso(isNaN(yr) ? parseInt(p[0], 10) : yr, isNaN(mo0) ? 0 : mo0);
          state.inspeccion.fecha = fri;
          saveInspeccionLocal();
          renderAll();
          showToast('Fecha ajustada al último viernes del mes: ' + formatIsoEs(fri));
        });
      }

      const prepBtn = document.getElementById('prepareNextInspectionBtn');
      if (prepBtn) {
        prepBtn.addEventListener('click', prepareCurrentMonthInspection);
      }

      const resetInspBtn = document.getElementById('resetInspectionBtn');
      if (resetInspBtn) {
        resetInspBtn.addEventListener('click', resetInspectionToPrevious);
      }

      const addCamBtn = document.getElementById('addCamillaRowBtn');
      if (addCamBtn) {
        addCamBtn.addEventListener('click', function () {
          if (state.inspeccion.camillas.length >= 4) return;
          state.inspeccion.camillas.push({
            area: 'TALLER PRINCIPAL',
            ubicacion: '',
            senalizacion: 'SI',
            limpieza: 'SI',
            estado: 'BUENA',
            acceso: 'BUENO',
            ultimaRevisionYm: (state.inspeccion.fecha || state.todayIso).slice(0, 7)
          });
          saveInspeccionLocal();
          renderAll();
        });
      }

      const addExtBtn = document.getElementById('addExtintorRowBtn');
      if (addExtBtn) {
        addExtBtn.addEventListener('click', function () {
          if (state.inspeccion.extintores.length >= 8) return;
          state.inspeccion.extintores.push({
            ubicacion: '',
            condicionCarga: 'COMPLETA',
            senalizacion: 'SI',
            acceso: 'BUENO',
            ultimaRevisionYm: (state.inspeccion.fecha || state.todayIso).slice(0, 7)
          });
          saveInspeccionLocal();
          renderAll();
        });
      }

      const addMsdsBtn = document.getElementById('addMsdsRowBtn');
      if (addMsdsBtn) {
        addMsdsBtn.addEventListener('click', function () {
          if (state.inspeccion.msds.length >= 6) return;
          state.inspeccion.msds.push({
            areaNombre: '',
            acceso: 'BUENO',
            senalizacion: 'BUENA',
            estadoGeneral: 'BUENO'
          });
          saveInspeccionLocal();
          renderAll();
        });
      }

      const dlInspBtn = document.getElementById('downloadInspeccionExcelBtn');
      if (dlInspBtn) {
        dlInspBtn.addEventListener('click', handleDownloadInspeccionExcel);
      }

      const upInspBtn = document.getElementById('uploadInspeccionExcelBtn');
      const inspFileIn = document.getElementById('inspeccionFileInput');
      if (upInspBtn && inspFileIn) {
        upInspBtn.addEventListener('click', function () {
          inspFileIn.value = '';
          inspFileIn.click();
        });
        inspFileIn.addEventListener('change', function () {
          handleImportInspeccionExcel(inspFileIn.files && inspFileIn.files[0]);
        });
      }

      // Alertas por correo exclusivas para Inspección (solo el día de la inspección: último viernes del mes)
      const inspAlertsBtn = document.getElementById('toggleInspAlertsBtn');
      const inspDrawer = document.getElementById('inspAlertsDrawer');
      if (inspAlertsBtn && inspDrawer) {
        inspAlertsBtn.addEventListener('click', function () {
          const willOpen = inspDrawer.hidden;
          inspDrawer.hidden = !willOpen;
          inspAlertsBtn.setAttribute('aria-expanded', willOpen ? 'true' : 'false');
          if (willOpen) {
            renderInspRecipientsUi();
          }
        });
      }

      const addInspRecBtn = document.getElementById('addInspRecipientBtn');
      if (addInspRecBtn) {
        addInspRecBtn.addEventListener('click', function () {
          addInspEmailsFromInput();
        });
      }

      const inspEmailIn = document.getElementById('inspAlertEmailInput');
      if (inspEmailIn) {
        inspEmailIn.addEventListener('keydown', function (e) {
          if (e.key === 'Enter' || e.key === ',') {
            e.preventDefault();
            addInspEmailsFromInput();
          }
        });
      }

      const inspChipsList = document.getElementById('inspRecipientChipsList');
      if (inspChipsList) {
        inspChipsList.addEventListener('click', function (e) {
          const rmBtn = e.target.closest('[data-remove-insp-email]');
          if (!rmBtn) return;
          const target = rmBtn.getAttribute('data-remove-insp-email');
          state.inspRecipientEmails = state.inspRecipientEmails.filter(function (em) {
            return em !== target;
          });
          if (!state.inspRecipientEmails.length) {
            state.inspTriggerEnabled = false;
          }
          renderInspRecipientsUi();
          persistInspRecipientsToCloud('Correo destinatario de inspección eliminado.');
        });
      }

      const saveInspTrigBtn = document.getElementById('saveInspTriggerBtn');
      if (saveInspTrigBtn) {
        saveInspTrigBtn.addEventListener('click', function () {
          if (!addInspEmailsFromInput(false)) return;
          if (!state.inspRecipientEmails.length) {
            showToast('Agrega al menos un correo destinatario primero.');
            if (inspEmailIn) inspEmailIn.focus();
            return;
          }
          const sched = getInspectionScheduleInfo();
          if (!USE_VERCEL_PROXY) {
            state.inspTriggerEnabled = true;
            saveInspAlertsLocal();
            renderInspRecipientsUi();
            showToast(
              'Recordatorio activado solo para el día de la inspección (' +
                formatIsoEs(sched.targetFridayIso) +
                ', 8:00 a. m.).'
            );
            return;
          }
          const emailsCsv = state.inspRecipientEmails.join(', ');
          const btn = this;
          btn.disabled = true;
          apiPost({
            action: 'configureInspeccionEmailAlerts',
            enabled: true,
            recipientEmails: emailsCsv
          })
            .then(function (res) {
              btn.disabled = false;
              const info = res.inspTriggerInfo || {};
              state.inspTriggerEnabled = !!info.enabled;
              state.inspRecipientEmails = Array.isArray(info.recipientList)
                ? info.recipientList.slice()
                : parseEmailsInput(info.recipientEmail || '');
              saveInspAlertsLocal();
              renderInspRecipientsUi();
              showToast(
                'Recordatorio activado únicamente para el día de la inspección (' +
                  formatIsoEs(sched.targetFridayIso) +
                  ' · ' +
                  state.inspRecipientEmails.length +
                  ' correo(s)).'
              );
            })
            .catch(function (err) {
              btn.disabled = false;
              showToast('Error al configurar alerta de inspección: ' + (err.message || err));
            });
        });
      }

      const disableInspTrigBtn = document.getElementById('disableInspTriggerBtn');
      if (disableInspTrigBtn) {
        disableInspTrigBtn.addEventListener('click', function () {
          if (!USE_VERCEL_PROXY) {
            state.inspTriggerEnabled = false;
            saveInspAlertsLocal();
            renderInspRecipientsUi();
            showToast('Recordatorio automático de inspección desactivado.');
            return;
          }
          const emailsCsv = state.inspRecipientEmails.join(', ');
          const btn = this;
          btn.disabled = true;
          apiPost({
            action: 'configureInspeccionEmailAlerts',
            enabled: false,
            recipientEmails: emailsCsv
          })
            .then(function (res) {
              btn.disabled = false;
              const info = res.inspTriggerInfo || {};
              state.inspTriggerEnabled = !!info.enabled;
              saveInspAlertsLocal();
              renderInspRecipientsUi();
              showToast('Recordatorio automático de inspección desactivado.');
            })
            .catch(function (err) {
              btn.disabled = false;
              showToast('Error al desactivar recordatorio: ' + (err.message || err));
            });
        });
      }

      const sendNowInspBtn = document.getElementById('sendNowInspEmailBtn');
      if (sendNowInspBtn) {
        sendNowInspBtn.addEventListener('click', function () {
          if (!addInspEmailsFromInput()) return;
          if (!state.inspRecipientEmails.length) {
            showToast('Agrega al menos un correo destinatario para enviar el recordatorio.');
            if (inspEmailIn) inspEmailIn.focus();
            return;
          }
          const emailsCsv = state.inspRecipientEmails.join(', ');
          const btn = this;
          btn.disabled = true;

          const reqPromise = USE_VERCEL_PROXY
            ? apiPost({
                action: 'sendInspeccionReminderNow',
                customEmails: emailsCsv,
                inspSnapshot: state.inspeccion
              })
            : apiPost(buildClientInspReminderPayload(emailsCsv));

          reqPromise
            .then(function () {
              btn.disabled = false;
              showToast('Recordatorio de inspección enviado a ' + state.inspRecipientEmails.length + ' correo(s).');
            })
            .catch(function (err) {
              btn.disabled = false;
              showToast('Error al enviar recordatorio: ' + (err.message || err));
            });
        });
      }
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

      const savedInsp = loadInspeccionLocal();
      if (savedInsp) {
        state.inspeccion = savedInsp;
      }

      const savedInspAlerts = loadInspAlertsLocal();
      if (savedInspAlerts) {
        state.inspTriggerEnabled = savedInspAlerts.enabled;
        state.inspRecipientEmails = savedInspAlerts.recipientList;
      }

      state.items = computeLocalEnrichment(initialItems, state.todayIso);
      syncModuleAndSidebarUi();
      renderRecipientsUi();
      renderInspRecipientsUi();
      bindEvents();
      renderAll();

      if (IS_LOCAL_FILE) {
        const syncLabel = document.getElementById('syncStatusText');
        if (syncLabel) syncLabel.textContent = 'Vista previa local';
      } else {
        refreshFromBackend(false);
      }
    }

    if (document.readyState === 'loading') {
      document.addEventListener('DOMContentLoaded', init);
    } else {
      init();
    }
  })();