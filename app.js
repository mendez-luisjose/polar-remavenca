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
    const MEP_STORAGE_KEY = 'polar_mep_renovacion_data_v1';
    const MTM_STORAGE_KEY = 'polar_mtm_renovacion_data_v1';
    const MEP_DEFAULT_EXCEL_PASSWORD = 'RENOVACION';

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
      mtmData: (typeof window !== 'undefined' && window.MTM_INITIAL_DATA)
        ? JSON.parse(JSON.stringify(window.MTM_INITIAL_DATA))
        : { sheetName: 'GESTION MTM 25-26 y 26-27', maxDaysSla: 45, directory: [], records: [], motorHistories: {} },
      mtmSection: 'resumen',           // 'resumen' | 'renovaciones'
      mtmPeriod: 'BOTH',               // 'BOTH' | '25-26' | '26-27'
      mtmRenovMode: 'puntos',          // 'puntos' | 'numeros'
      mtmFreqFilter: 'all',            // 'all' | 'repeats' | 'three_plus' | 'single'
      mtmMaterialFilter: 'ALL',
      mtmMotorSearch: '',
      mtmSerieSearch: '',
      mtmInlineQuickSearch: '',
      mtmPage: 1,
      mtmPageSize: 30,                 // 30 | 60 | 0 (0 = Todos)
      mtmDotsFullscreen: false,
      mtmFsZoom: 1,                    // 0.35 .. 3.0
      mtmSelectedMotorKey: '12141298::S/S',
      activeModule: 'taller', // 'taller' | 'calendario' | 'inspeccion' | 'mep' | 'recordatorios' | 'mtm'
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

      // Fila 1 (ancho completo): Gestión Renovación MEP · Fila 2 (ancho completo): Gestión Renovación MTM · Fila 3 (2 columnas): Certificaciones e Inspección
      grid.innerHTML =
        buildMepOverviewCardHtml() +
        buildMtmOverviewCardHtml() +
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
            const currP = String(copy.proveedor || '').trim().toUpperCase();
            const prevP = String(prev.proveedor || '').trim().toUpperCase();
            copy.scopedPrevProv = prev.proveedor || '';
            copy.scopedSameProv = !!(currP && prevP && currP === prevP);
            const prevEnd = prev.fechaIngresoReparado || prev.fechaDespacho || prev.ingresoDanado;
            const currStart = copy.ingresoDanado || copy.fechaDespacho;
            if (prevEnd && currStart) {
              const g = Math.round((isoToUtcMs(currStart) - isoToUtcMs(prevEnd)) / 86400000);
              if (g >= 0) {
                copy.scopedGapDays = g;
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
        '<article class="module-summary-window is-full-row is-mep-theme tabular">' +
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

    function buildMtmOverviewCardHtml() {
      const dataBoth = getScopedMtmEquipos('BOTH');

      function buildTallerMtmPeriodKpi(title, equiposCnt, renovCnt, targetPeriod, isTotal) {
        return (
          '<button type="button" class="surface-card mep-equipo-kpi-card' + (isTotal ? ' is-total is-active' : '') + '" data-taller-mtm-period="' + escapeHtml(targetPeriod) + '">' +
          '<div class="mep-equipo-kpi-header">' +
          '<span class="mep-equipo-kpi-title">' + escapeHtml(title) + '</span>' +
          '</div>' +
          '<div class="mep-equipo-kpi-body">' +
          '<div class="mep-equipo-kpi-col">' +
          '<span class="mep-equipo-kpi-num">' + equiposCnt + '</span>' +
          '<span class="mep-equipo-kpi-lbl">Equipos</span>' +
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
        '<article class="module-summary-window is-full-row is-mtm-theme tabular">' +
        '<div class="summary-win-header" style="align-items:center;">' +
        '<div class="summary-win-title-wrap">' +
        '<div class="summary-win-icon" aria-hidden="true">' +
        '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">' +
        '<rect x="2" y="7" width="20" height="14" rx="2" ry="2"></rect>' +
        '<path d="M16 21V5a2 2 0 0 0-2-2h-4a2 2 0 0 0-2 2v16"></path>' +
        '</svg>' +
        '</div>' +
        '<div>' +
        '<h2 class="summary-win-heading" style="font-size:16.5px;font-weight:600;">Gestión Renovación MTM</h2>' +
        '<p class="summary-win-sub">Periodos MTM 25-26 y MTM 26-27</p>' +
        '</div>' +
        '</div>' +
        '<button type="button" class="mep-dots-action-btn" style="height:36px;padding:0 16px;" data-open-module="mtm">Abrir Gestión MTM →</button>' +
        '</div>' +
        '<div class="taller-mep-full-body">' +
        '<div class="taller-mep-full-kpis">' +
        buildTallerMtmPeriodKpi('Gestión MTM 25-26', dataBoth.motors2526Count, dataBoth.visits2526Total, '25-26', false) +
        buildTallerMtmPeriodKpi('Gestión MTM 26-27', dataBoth.motors2627Count, dataBoth.visits2627Total, '26-27', false) +
        buildTallerMtmPeriodKpi('Total Historial MTM', dataBoth.motorsBothCount, dataBoth.visitsBothTotal, 'BOTH', true) +
        '</div>' +
        buildMtmComplianceCardHtml(dataBoth) +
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

      const customSourceBadge = (state.mepData && state.mepData.updatedFromExcel)
        ? ('<span class="mep-source-badge" title="Datos actualizados desde ' + escapeHtml(state.mepData.sourceFile || 'Excel') + '">✓ Excel actualizado' +
           (state.mepData.updatedAtLabel ? (' · ' + escapeHtml(state.mepData.updatedAtLabel)) : '') +
           '</span>')
        : '';

      return (
        '<div class="surface-card mep-resumen-main-card is-mep-theme tabular">' +
        '<div class="mep-resumen-header">' +
        '<div class="mep-resumen-titles">' +
        '<h2 class="mep-resumen-heading">Resumen General · Gestión Renovación MEP</h2>' +
        '<p class="mep-resumen-sub">Periodos MEP 25-26 y MEP 26-27' + customSourceBadge + '</p>' +
        '</div>' +
        '<div class="mep-resumen-actions">' +
        '<button type="button" class="mep-excel-upload-cta" data-trigger-mep-upload="1" title="Cargar archivo Excel de Gestión Renovación MEP (contraseña automática: RENOVACION)">' +
        '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">' +
        '<path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"></path>' +
        '<polyline points="17 8 12 3 7 8"></polyline>' +
        '<line x1="12" y1="3" x2="12" y2="15"></line>' +
        '</svg>' +
        'Actualizar Excel MEP' +
        '</button>' +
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
        topSubEl.textContent = (isResumen || period === 'BOTH')
          ? 'MEP 25-26 y 26-27'
          : ('MEP ' + period);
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

    function buildPeriodosRenovacionGroupsHtml(visits, prefixLabel) {
      const groupsMap = {};
      const groupsOrder = [];
      (visits || []).forEach(function (v, idx) {
        const ciclo = String(v.ciclo || '').trim() || 'S/P';
        if (!groupsMap[ciclo]) {
          groupsMap[ciclo] = [];
          groupsOrder.push(ciclo);
        }
        const fechaRef = v.fechaDespacho || v.ingresoDanado || v.fechaIngresoReparado || '';
        groupsMap[ciclo].push({
          num: idx + 1,
          ciclo: ciclo,
          fechaTxt: fechaRef ? formatIsoEs(fechaRef) : ''
        });
      });

      return (
        '<div class="mep-period-groups-wrap tabular">' +
        groupsOrder
          .map(function (ciclo) {
            const items = groupsMap[ciclo];
            const is2627 = ciclo === '26-27';
            const isMulti = items.length >= 3;
            const toneCls = is2627 ? ' is-p2627' : ' is-p2526';
            const sizeCls = isMulti ? ' is-multi' : ' is-compact';
            const countLbl = items.length + (items.length === 1 ? ' Renovación' : ' Renovaciones');

            const chipsHtml = items
              .map(function (it) {
                const dateHtml = it.fechaTxt
                  ? ('<span class="mep-period-chip-date">' + escapeHtml(it.fechaTxt) + '</span>')
                  : '<span class="mep-period-chip-date is-empty">Sin fecha</span>';
                return (
                  '<span class="mep-period-visit-chip">' +
                  '<span class="mep-period-chip-ord">' + it.num + '.ª</span>' +
                  dateHtml +
                  '</span>'
                );
              })
              .join('');

            return (
              '<div class="mep-period-group-card' + toneCls + sizeCls + '">' +
              '<div class="mep-period-group-head">' +
              '<span class="mep-period-group-name">' + escapeHtml(prefixLabel + ' ' + ciclo) + '</span>' +
              '<span class="mep-period-group-cnt">' + escapeHtml(countLbl) + '</span>' +
              '</div>' +
              '<div class="mep-period-dates-grid">' +
              chipsHtml +
              '</div>' +
              '</div>'
            );
          })
          .join('') +
        '</div>'
      );
    }

    function buildHistorialMensualGroupsHtml(visits, prefixLabel, shortM) {
      const groupsMap = {};
      const groupsOrder = [];
      (visits || []).forEach(function (v, idx) {
        const ciclo = String(v.ciclo || '').trim() || 'S/P';
        if (!groupsMap[ciclo]) {
          groupsMap[ciclo] = [];
          groupsOrder.push(ciclo);
        }
        const refDate = v.fechaDespacho || v.ingresoDanado || v.fechaIngresoReparado || '';
        const ym = refDate ? refDate.slice(0, 7) : (ciclo === '26-27' ? '2026-12' : '2025-10');
        const p = ym.split('-');
        const mLbl = (shortM[parseInt(p[1], 10) - 1] || p[1]) + ' ' + p[0];
        const provTxt = String(v.proveedor || '').trim();
        groupsMap[ciclo].push({
          num: idx + 1,
          ciclo: ciclo,
          mLbl: mLbl,
          dateTxt: refDate ? formatIsoEs(refDate) : '',
          provTxt: provTxt
        });
      });

      return (
        '<div class="mep-period-groups-wrap tabular">' +
        groupsOrder
          .map(function (ciclo) {
            const items = groupsMap[ciclo];
            const is2627 = ciclo === '26-27';
            const isMulti = items.length >= 3;
            const toneCls = is2627 ? ' is-p2627' : ' is-p2526';
            const sizeCls = isMulti ? ' is-multi' : ' is-compact';
            const countLbl = items.length + (items.length === 1 ? ' Renovación' : ' Renovaciones');

            const cardsHtml = items
              .map(function (it) {
                const dateBadgeHtml = it.dateTxt
                  ? ('<span class="mep-hist-month-date">' + escapeHtml(it.dateTxt) + '</span>')
                  : '<span class="mep-hist-month-date is-empty">Sin fecha</span>';
                const hasProv = !!it.provTxt;
                const provLabel = hasProv ? it.provTxt : 'Sin proveedor asignado';
                return (
                  '<div class="mep-hist-month-card">' +
                  '<div class="mep-hist-month-top">' +
                  '<div class="mep-hist-month-left">' +
                  '<span class="mep-period-chip-ord">' + it.num + '.ª</span>' +
                  '<strong class="mep-hist-month-ym">' + escapeHtml(it.mLbl) + '</strong>' +
                  '</div>' +
                  dateBadgeHtml +
                  '</div>' +
                  '<div class="mep-hist-month-prov" title="' + escapeHtml(provLabel) + '">' +
                  '<span class="mep-hist-prov-dot' + (hasProv ? '' : ' is-muted') + '"></span>' +
                  '<span class="mep-hist-prov-name' + (hasProv ? '' : ' is-muted') + '">' + escapeHtml(provLabel) + '</span>' +
                  '</div>' +
                  '</div>'
                );
              })
              .join('');

            return (
              '<div class="mep-period-group-card' + toneCls + sizeCls + '">' +
              '<div class="mep-period-group-head">' +
              '<span class="mep-period-group-name">' + escapeHtml(prefixLabel + ' ' + ciclo) + '</span>' +
              '<span class="mep-period-group-cnt">' + escapeHtml(countLbl) + '</span>' +
              '</div>' +
              '<div class="mep-hist-monthly-grid">' +
              cardsHtml +
              '</div>' +
              '</div>'
            );
          })
          .join('') +
        '</div>'
      );
    }

    function buildMonthlyEvolutionSvgHtml(opts) {
      const timelineMonths = opts.timelineMonths || [];
      const monthBuckets = opts.monthBuckets || {};
      const shortM = opts.shortM || [];
      const period = opts.period || 'BOTH';
      const prefixLabel = opts.prefixLabel || 'MEP';
      const ariaLabel = opts.ariaLabel || 'Evolución mensual de renovaciones';
      const hostWidth = opts.hostWidth || 1120;
      const colorForVisit = opts.colorForVisit;
      const legendHtml = opts.legendHtml || '';

      const maxPerM = timelineMonths.reduce(function (mx, ym) {
        return Math.max(mx, (monthBuckets[ym] && monthBuckets[ym].length) || 0);
      }, 1);
      const yMax = Math.max(2, maxPerM);

      const leftPad = 56;
      const rightPad = 24;
      const topPad = 68;
      const plotH = 148;
      const baseY = topPad + plotH;
      const svgH = baseY + 56;

      const minSlotW = 118;
      const availW = Math.max(hostWidth - leftPad - rightPad, Math.max(1, timelineMonths.length) * minSlotW);
      const slotW = Math.floor(availW / Math.max(1, timelineMonths.length));
      const svgW = leftPad + rightPad + Math.max(1, timelineMonths.length) * slotW;
      const plotRightX = svgW - rightPad;
      const unitH = plotH / yMax;

      let yGridSvg = '';
      for (let lv = 0; lv <= yMax; lv++) {
        const gy = Math.round(baseY - lv * unitH);
        const isZero = lv === 0;
        const showTickLbl = yMax <= 6 || lv === 0 || lv === yMax || lv % 2 === 0;
        yGridSvg +=
          '<line x1="' + leftPad + '" y1="' + gy + '" x2="' + plotRightX + '" y2="' + gy + '" stroke="' + (isZero ? '#CBD5E1' : '#E6EEF9') + '" stroke-width="' + (isZero ? '1.4' : '1') + '"' + (isZero ? '' : ' stroke-dasharray="4 3"') + '></line>';
        if (showTickLbl) {
          yGridSvg +=
            '<text x="' + (leftPad - 12) + '" y="' + (gy + 4) + '" text-anchor="end" font-size="11" font-weight="' + (isZero ? '500' : '600') + '" fill="#64748B">' + lv + '</text>';
        }
      }

      const monthColsSvg = timelineMonths
        .map(function (ym, idx) {
          const arr = monthBuckets[ym] || [];
          const colLeft = leftPad + idx * slotW;
          const cx = colLeft + Math.floor(slotW / 2);
          const p = ym.split('-');
          const mLabel = (shortM[parseInt(p[1], 10) - 1] || p[1]) + ' ' + p[0];

          const isCycleStart = period === 'BOTH' && ym === '2026-10';
          let sepSvg = '';
          if (isCycleStart) {
            const pillW = 126;
            const pillCx = Math.max(leftPad + Math.ceil(pillW / 2), Math.min(plotRightX - Math.ceil(pillW / 2), colLeft));
            sepSvg =
              '<line x1="' + colLeft + '" y1="30" x2="' + colLeft + '" y2="' + (baseY + 42) + '" stroke="#60A5FA" stroke-width="1.5" stroke-dasharray="5 3"></line>' +
              '<rect x="' + (pillCx - Math.floor(pillW / 2)) + '" y="7" width="' + pillW + '" height="22" rx="11" fill="#EBF2FE" stroke="#BFDBFE" stroke-width="1"></rect>' +
              '<text x="' + pillCx + '" y="22" text-anchor="middle" font-size="10.5" font-weight="700" fill="#0051BA">Inicio ' + escapeHtml(prefixLabel) + ' 26-27</text>';
          } else if (idx > 0) {
            sepSvg =
              '<line x1="' + colLeft + '" y1="' + (topPad - 12) + '" x2="' + colLeft + '" y2="' + (baseY + 42) + '" stroke="#F2F6FC" stroke-width="1"></line>';
          }

          if (!arr.length) {
            return (
              '<g>' +
              sepSvg +
              '<circle cx="' + cx + '" cy="' + baseY + '" r="3.5" fill="#CBD5E1" stroke="#FFFFFF" stroke-width="1.4"></circle>' +
              '<text x="' + cx + '" y="' + (baseY + 22) + '" text-anchor="middle" font-size="11" font-weight="500" fill="#7B8CA6">' + escapeHtml(mLabel) + '</text>' +
              '</g>'
            );
          }

          const barW = 44;
          const rects = arr
            .map(function (v, k) {
              const blockBottom = Math.round(baseY - k * unitH);
              const blockTop = Math.round(baseY - (k + 1) * unitH);
              const gapPx = k > 0 ? 3 : 0;
              const rectH = Math.max(10, blockBottom - blockTop - gapPx);
              const fill = colorForVisit(v);
              return '<rect x="' + (cx - Math.floor(barW / 2)) + '" y="' + blockTop + '" width="' + barW + '" height="' + rectH + '" rx="6" fill="' + fill + '"></rect>';
            })
            .join('');

          const barTopY = Math.round(baseY - arr.length * unitH);

          const uniqProvs = [];
          const uniqOrders = [];
          const tipLines = [mLabel + ' — ' + arr.length + (arr.length === 1 ? ' Renovación' : ' Renovaciones')];
          arr.forEach(function (v, k) {
            const pn = String(v.proveedor || '').trim();
            if (pn && uniqProvs.indexOf(pn) === -1) uniqProvs.push(pn);
            const ord = String(v.ordenPm04 || '').trim();
            if (ord && uniqOrders.indexOf(ord) === -1) uniqOrders.push(ord);
            const fRef = v.fechaDespacho || v.ingresoDanado || v.fechaIngresoReparado || '';
            tipLines.push(
              (k + 1) + '. ' + (fRef ? formatIsoEs(fRef) : 'Sin fecha') +
              ' · ' + (pn || 'Sin proveedor') +
              (ord ? (' · PM04 ' + ord) : '')
            );
          });

          let provShort = 'Sin prov.';
          if (uniqProvs.length === 1) {
            provShort = uniqProvs[0].length > 14 ? (uniqProvs[0].slice(0, 13) + '…') : uniqProvs[0];
          } else if (uniqProvs.length > 1) {
            const firstP = uniqProvs[0].length > 10 ? (uniqProvs[0].slice(0, 9) + '…') : uniqProvs[0];
            provShort = firstP + ' +' + (uniqProvs.length - 1);
          }

          let ordShort = '';
          let ordColor = '#465875';
          if (uniqOrders.length === 1) {
            ordShort = 'PM04 ' + uniqOrders[0];
          } else if (uniqOrders.length > 1) {
            ordShort = uniqOrders.length + ' órdenes PM04';
            ordColor = '#0051BA';
          }

          const laneBg =
            '<rect x="' + (colLeft + 7) + '" y="' + (topPad - 32) + '" width="' + (slotW - 14) + '" height="' + (plotH + 36) + '" rx="8" fill="rgba(0, 81, 186, 0.035)"></rect>';

          return (
            '<g>' +
            '<title>' + escapeHtml(tipLines.join('\n')) + '</title>' +
            sepSvg +
            laneBg +
            rects +
            '<text x="' + cx + '" y="' + (barTopY - 21) + '" text-anchor="middle" font-size="11" font-weight="700" fill="#0F1D35">' +
            arr.length + (arr.length === 1 ? ' Renovación' : ' Renovaciones') +
            '</text>' +
            '<text x="' + cx + '" y="' + (barTopY - 8) + '" text-anchor="middle" font-size="10" font-weight="600" fill="#0051BA">' +
            escapeHtml(provShort) +
            '</text>' +
            '<text x="' + cx + '" y="' + (baseY + 22) + '" text-anchor="middle" font-size="11.5" font-weight="700" fill="#0F1D35">' + escapeHtml(mLabel) + '</text>' +
            (ordShort
              ? '<text x="' + cx + '" y="' + (baseY + 38) + '" text-anchor="middle" font-size="9.5" font-weight="600" fill="' + ordColor + '">' + escapeHtml(ordShort) + '</text>'
              : '') +
            '</g>'
          );
        })
        .join('');

      return (
        '<div class="mep-comp-scroll-wrap">' +
        '<svg class="mep-svg-chart tabular" style="width:' + svgW + 'px;height:' + svgH + 'px;display:block;" viewBox="0 0 ' + svgW + ' ' + svgH + '" role="img" aria-label="' + escapeHtml(ariaLabel) + '">' +
        yGridSvg +
        monthColsSvg +
        '</svg>' +
        '</div>' +
        '<div class="mep-chart-legend mep-comp-legend-bar">' +
        legendHtml +
        '</div>'
      );
    }

    function formatComparativaVisitFooterNote(v, prefixLabel, equipoBaseName, materialCode, isOpen) {
      if (prefixLabel === 'MEP') {
        const cTxt = String(v.causa || v.observacion || '').trim();
        if (cTxt) return { text: cTxt, muted: false };
        return { text: isOpen ? 'Estado: En taller actualmente' : 'Estado: Renovación completada', muted: true };
      }

      let eqExtra = String(v.equipo || '').trim();
      const matStr = String(materialCode || '').trim();
      if (matStr && eqExtra.indexOf(matStr) === 0) {
        eqExtra = eqExtra.slice(matStr.length).trim();
      }
      eqExtra = eqExtra.replace(/^(MNTTO|MTTO|MANTENIMIENTO)\s+/i, '').trim();
      const baseClean = String(equipoBaseName || '').trim();
      if (baseClean && eqExtra.toUpperCase().indexOf(baseClean.toUpperCase()) === 0) {
        eqExtra = eqExtra.slice(baseClean.length).replace(/^[\s·:\-,/]+/, '').trim();
      } else if (baseClean && baseClean.toUpperCase().indexOf(eqExtra.toUpperCase()) === 0) {
        eqExtra = '';
      }

      if (eqExtra) {
        const pzaAfter = /^PZA[S]?\s+(\d+(?:[.,]\d+)?)$/i.exec(eqExtra);
        const pzaBefore = /^(\d+(?:[.,]\d+)?)\s*PZA[S]?$/i.exec(eqExtra);
        const cantMatch = /^CANTIDAD\s*:?\s*(.+)$/i.exec(eqExtra);
        if (pzaAfter) {
          const n = pzaAfter[1];
          eqExtra = 'Cantidad: ' + n + (n === '1' ? ' pieza' : ' piezas');
        } else if (pzaBefore) {
          const n2 = pzaBefore[1];
          eqExtra = 'Cantidad: ' + n2 + (n2 === '1' ? ' pieza' : ' piezas');
        } else if (cantMatch) {
          eqExtra = 'Cantidad: ' + cantMatch[1].trim();
        }
      }

      const obsTxt = String(v.observacion || '').trim();
      const parts = [];
      if (eqExtra) parts.push(eqExtra);
      if (obsTxt) parts.push('Obs.: ' + obsTxt);
      if (parts.length > 0) {
        return { text: parts.join(' · '), muted: false };
      }
      return {
        text: isOpen ? 'Estado: Orden en proceso' : 'Estado: Orden cerrada',
        muted: true
      };
    }

    function buildComparativaVisitCardHtml(v, idx, prefixLabel, equipoBaseName, materialCode) {
      const is2627 = String(v.ciclo || '') === '26-27';
      const startRef = prefixLabel === 'MTM' ? (v.fechaDespacho || v.ingresoDanado) : v.fechaDespacho;
      const isOpen = !v.fechaIngresoReparado && !!startRef;
      const shopDays = v.diasReparacion !== null && v.diasReparacion !== undefined
        ? v.diasReparacion
        : (v.elapsedOpenDays !== null ? v.elapsedOpenDays : null);

      let shopTagStyle = 'background:#EBF2FE;border-color:#C2D8FB;color:#00439C;';
      let shopTagTxt = 'Sin fecha';
      let shopLbl = 'Tiempo Taller';
      if (shopDays !== null) {
        const dUnit = shopDays === 1 ? ' día' : ' días';
        if (isOpen) {
          shopTagStyle = 'background:#FEF3C7;border-color:#FDE68A;color:#B45309;';
          shopTagTxt = shopDays + dUnit;
          shopLbl = 'En Proceso';
        } else if (shopDays > 45) {
          shopTagStyle = 'background:#F3E8FF;border-color:#DDD6FE;color:#6D28D9;';
          shopTagTxt = shopDays + dUnit;
        } else {
          shopTagTxt = shopDays + dUnit;
        }
      }

      let plantTagStyle = 'background:#EEF3FA;border-color:#DAE4F2;color:#475569;';
      let plantTagTxt = '1.er envío';
      if (idx > 0) {
        if (v.scopedGapDays !== null && v.scopedGapDays !== undefined) {
          const gDays = v.scopedGapDays;
          const gUnit = gDays === 1 ? ' día' : ' días';
          plantTagStyle = gDays <= 90
            ? 'background:#FEF2F2;border-color:#FECACA;color:#991B1B;'
            : 'background:#DCFCE7;border-color:#BBF7D0;color:#166534;';
          plantTagTxt = gDays + gUnit;
        } else {
          plantTagStyle = 'background:#EFF6FF;border-color:#CFE2FB;color:#1E40AF;';
          plantTagTxt = 'Lote paralelo';
        }
      }

      const startTxt = startRef ? formatIsoEs(startRef) : 'Sin fecha';
      const endTxt = v.fechaIngresoReparado
        ? formatIsoEs(v.fechaIngresoReparado)
        : (prefixLabel === 'MTM' ? 'En proceso' : 'En taller');
      const rawProv = String(v.proveedor || '').trim();
      const hasProv = !!rawProv;
      const provDisplay = hasProv ? rawProv : 'Sin proveedor asignado';
      const orderHtml = v.ordenPm04
        ? ('<span class="mep-comp-visit-order" title="Orden PM04 ' + escapeHtml(v.ordenPm04) + '">PM04 ' + escapeHtml(v.ordenPm04) + '</span>')
        : '<span class="mep-comp-visit-order is-empty">Sin PM04</span>';
      const footerInfo = formatComparativaVisitFooterNote(v, prefixLabel, equipoBaseName, materialCode, isOpen);

      return (
        '<div class="mep-comp-visit-card tabular' + (is2627 ? ' is-p2627' : ' is-p2526') + '">' +
        '<div class="mep-comp-visit-top">' +
        '<span class="mep-comp-visit-num"><span class="mep-comp-visit-num-pill">' + (idx + 1) + '.ª</span>' + escapeHtml(prefixLabel + ' ' + v.ciclo) + '</span>' +
        orderHtml +
        '</div>' +
        '<div class="mep-comp-visit-body">' +
        '<div class="mep-comp-visit-prov-row">' +
        '<span class="mep-comp-visit-prov' + (hasProv ? '' : ' is-muted') + '" title="' + escapeHtml(provDisplay) + '">' + escapeHtml(provDisplay) + '</span>' +
        (v.scopedSameProv ? '<span class="mep-comp-visit-repeat">↻ Repetido</span>' : '') +
        '</div>' +
        '<div class="mep-comp-visit-dates">' +
        '<span>' + escapeHtml(startTxt) + '</span>' +
        '<span class="mep-comp-date-arrow">→</span>' +
        '<span>' + escapeHtml(endTxt) + '</span>' +
        '</div>' +
        '</div>' +
        '<div class="mep-comp-visit-metrics">' +
        '<div class="mep-comp-kpi-half">' +
        '<span class="mep-comp-kpi-sublbl">' + escapeHtml(shopLbl) + '</span>' +
        '<span class="mep-comp-metric-tag" style="' + shopTagStyle + '">' + escapeHtml(shopTagTxt) + '</span>' +
        '</div>' +
        '<div class="mep-comp-kpi-half">' +
        '<span class="mep-comp-kpi-sublbl">Tiempo Planta</span>' +
        '<span class="mep-comp-metric-tag" style="' + plantTagStyle + '">' + escapeHtml(plantTagTxt) + '</span>' +
        '</div>' +
        '</div>' +
        '<div class="mep-comp-visit-cause' + (footerInfo.muted ? ' is-muted' : '') + '" title="' + escapeHtml(footerInfo.text) + '">' +
        escapeHtml(footerInfo.text) +
        '</div>' +
        '</div>'
      );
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
        activeMotor.visits.forEach(function (v) {
          const fechaRef = v.fechaDespacho || v.ingresoDanado || v.fechaIngresoReparado || '';
          if (fechaRef) {
            const ms = isoToUtcMs(fechaRef);
            if (!isNaN(ms)) visitTimestamps.push(ms);
          }
        });
        const periodosGroupsHtml = buildPeriodosRenovacionGroupsHtml(activeMotor.visits, 'MEP');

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
          periodosGroupsHtml +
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
        motor.visits.forEach(function (v) {
          if (v.tipo === 'rebobinado') cntReb++;
          else if (v.tipo === 'mecanico') cntMec++;
          else cntGen++;
        });
        const monthlyGroupsHtml = buildHistorialMensualGroupsHtml(motor.visits, 'MEP', shortM);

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
          monthlyGroupsHtml +
          '</div>';
      }

      if (monthlyWrap && (!activeSection || activeSection === 'renovaciones')) {
        const hostW = (monthlyWrap.clientWidth && monthlyWrap.clientWidth > 420)
          ? (monthlyWrap.clientWidth - 46)
          : 1120;
        monthlyWrap.innerHTML = buildMonthlyEvolutionSvgHtml({
          timelineMonths: timelineMonths,
          monthBuckets: monthBuckets,
          shortM: shortM,
          period: period,
          prefixLabel: 'MEP',
          ariaLabel: 'Evolución mensual de renovaciones del motor',
          hostWidth: hostW,
          colorForVisit: function (v) {
            return v.tipo === 'rebobinado'
              ? '#0051BA'
              : v.tipo === 'mecanico'
                ? '#0D9488'
                : v.tipo === 'descarte'
                  ? '#DC2626'
                  : '#D97706';
          },
          legendHtml:
            '<span class="mep-legend-item"><span class="mep-legend-swatch" style="background:#0051BA;"></span>Rebobinado / Bobina (Azul)</span>' +
            '<span class="mep-legend-item"><span class="mep-legend-swatch" style="background:#0D9488;"></span>Mtto. Mecánico / Rodamientos (Esmeralda)</span>' +
            '<span class="mep-legend-item"><span class="mep-legend-swatch" style="background:#D97706;"></span>En proceso / Renovación general (Ámbar)</span>'
        });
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
            return buildComparativaVisitCardHtml(v, idx, 'MEP', '', motor.material);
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

    /* =========================================================================
       PESTAÑA 6: GESTIÓN RENOVACIÓN MTM (EXCLUSIVAMENTE MTM 25-26 Y MTM 26-27)
       ========================================================================= */
    function classifyMtmVisitTypeClient(v) {
      if (v && v.tipo) return v.tipo;
      const obs = ((v && v.observacion ? v.observacion : '') + ' ' + (v && v.equipo ? v.equipo : '')).toUpperCase();
      if (/DESGUAC|DESGUAS|IRREPARABLE|NO PUDO SER REPARADO|NO FUE REPARADO|NO REPARADO|SIN REPARACION|DEVOLUCI/.test(obs)) {
        return 'descarte';
      }
      const prov = String((v && v.proveedor) || '').trim().toUpperCase();
      if (/^TALLER\s*PRINCIPAL/.test(prov)) {
        return 'taller_interno';
      }
      return 'proveedor_externo';
    }

    let mtmScopedCache = { dataRef: null, todayIso: '', map: {} };

    function getScopedMtmEquipos(period) {
      const baseMap = (state.mtmData && state.mtmData.motorHistories) ? state.mtmData.motorHistories : {};
      const cachePeriod = period || 'BOTH';
      if (mtmScopedCache.dataRef !== baseMap || mtmScopedCache.todayIso !== state.todayIso) {
        mtmScopedCache = { dataRef: baseMap, todayIso: state.todayIso, map: {} };
      }
      if (mtmScopedCache.map[cachePeriod]) {
        return mtmScopedCache.map[cachePeriod];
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

        const enrichedVisits = visits.map(function (v, idx) {
          const copy = Object.assign({}, v);
          copy.tipo = classifyMtmVisitTypeClient(copy);
          if ((copy.diasReparacion === null || copy.diasReparacion === undefined) && copy.fechaDespacho && copy.fechaIngresoReparado) {
            copy.diasReparacion = Math.round((isoToUtcMs(copy.fechaIngresoReparado) - isoToUtcMs(copy.fechaDespacho)) / 86400000);
          }
          const openStartRef = copy.fechaDespacho || copy.ingresoDanado || '';
          copy.elapsedOpenDays = (!copy.fechaIngresoReparado && openStartRef)
            ? Math.max(0, Math.round((todayMs - isoToUtcMs(openStartRef)) / 86400000))
            : null;

          copy.scopedGapDays = null;
          copy.scopedSameProv = false;
          if (idx >= 1) {
            const prev = visits[idx - 1];
            const currP = String(copy.proveedor || '').trim().toUpperCase();
            const prevP = String(prev.proveedor || '').trim().toUpperCase();
            copy.scopedPrevProv = prev.proveedor || '';
            copy.scopedSameProv = !!(currP && prevP && currP === prevP);
            const prevEnd = prev.fechaIngresoReparado || prev.fechaDespacho || prev.ingresoDanado;
            const currStart = copy.ingresoDanado || copy.fechaDespacho;
            if (prevEnd && currStart) {
              const g = Math.round((isoToUtcMs(currStart) - isoToUtcMs(prevEnd)) / 86400000);
              if (g >= 0) {
                copy.scopedGapDays = g;
              }
            }
          }
          return copy;
        });

        let minGap = null;
        let count25 = 0;
        let count26 = 0;
        let extCount = 0;
        let talCount = 0;
        let descCount = 0;
        enrichedVisits.forEach(function (ev) {
          if (ev.ciclo === '25-26') count25++;
          else if (ev.ciclo === '26-27') count26++;
          if (ev.tipo === 'taller_interno') talCount++;
          else if (ev.tipo === 'descarte') descCount++;
          else extCount++;
          if (ev.scopedGapDays !== null && (minGap === null || ev.scopedGapDays < minGap)) {
            minGap = ev.scopedGapDays;
          }
        });

        const serieStr = String(raw.serie || 'S/S');
        const isSerialized = !!(raw.isSerialized !== undefined ? raw.isSerialized : (serieStr && serieStr !== 'S/S'));
        const lastEqDesc = (enrichedVisits[enrichedVisits.length - 1] && enrichedVisits[enrichedVisits.length - 1].equipo) || '';

        scopedList.push({
          motorKey: raw.motorKey,
          material: raw.material,
          serie: serieStr,
          isSerialized: isSerialized,
          equipoName: raw.equipoName || lastEqDesc || '',
          totalVisits: enrichedVisits.length,
          count2526: count25,
          count2627: count26,
          externoCount: extCount,
          tallerCount: talCount,
          descarteCount: descCount,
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
      const matNames = {};
      scopedList.forEach(function (m) {
        byKey[m.motorKey] = m;
        matCounts[m.material] = (matCounts[m.material] || 0) + 1;
        if (!matNames[m.material] && m.equipoName) {
          matNames[m.material] = m.equipoName;
        }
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
        matNames: matNames,
        matKeys: matKeys
      };
      mtmScopedCache.map[cachePeriod] = result;
      return result;
    }

    function buildMtmComplianceCardHtml(dataBoth) {
      const base2526 = dataBoth.visits2526Total || 200;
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
        '<h3 class="mep-compliance-title">Cumplimiento Meta de Renovaciones · Gestión MTM 26-27</h3>' +
        '</div>' +
        '<span class="mep-compliance-status-pill ' + stateCls + '">' + escapeHtml(statusBadgeTxt) + '</span>' +
        '</div>' +
        '<div class="mep-compliance-metrics-grid">' +
        '<div class="mep-compliance-cell">' +
        '<div class="mep-compliance-actual-box">' +
        '<span class="mep-compliance-pct-num">' + actual2627 + '</span>' +
        '<span class="mep-compliance-pct-sub">Acumulado MTM 26-27</span>' +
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
        '<span class="mep-gauge-dot" style="background:#6D28D9;"></span>' +
        '<div class="mep-gauge-summary-texts">' +
        '<span class="mep-gauge-summary-title">Acumulado Gestión MTM 26-27</span>' +
        '<span class="mep-gauge-summary-sub">Avance Gestion Actual MTM 26-27</span>' +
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
          ? (marginUnderMeta + ' Renovaciones por Debajo de la Gestión MTM 25-26 Anterior')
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

    function buildMtmSectionsSummaryHtml(dataBoth) {
      function buildResumenIndicatorHtml(title, equiposCnt, renovCnt, targetPeriod, isTotal) {
        return (
          '<button type="button" class="surface-card mep-equipo-kpi-card' + (isTotal ? ' is-total is-active' : '') + '" data-mtm-open-sec="renovaciones" data-mtm-open-period="' + escapeHtml(targetPeriod) + '">' +
          '<div class="mep-equipo-kpi-header">' +
          '<span class="mep-equipo-kpi-title">' + escapeHtml(title) + '</span>' +
          '</div>' +
          '<div class="mep-equipo-kpi-body">' +
          '<div class="mep-equipo-kpi-col">' +
          '<span class="mep-equipo-kpi-num">' + equiposCnt + '</span>' +
          '<span class="mep-equipo-kpi-lbl">Equipos</span>' +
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

      const customSourceBadge = (state.mtmData && state.mtmData.updatedFromExcel)
        ? ('<span class="mep-source-badge" title="Datos actualizados desde ' + escapeHtml(state.mtmData.sourceFile || 'Excel') + '">✓ Excel actualizado' +
           (state.mtmData.updatedAtLabel ? (' · ' + escapeHtml(state.mtmData.updatedAtLabel)) : '') +
           '</span>')
        : '';

      return (
        '<div class="surface-card mep-resumen-main-card is-mtm-theme tabular">' +
        '<div class="mep-resumen-header">' +
        '<div class="mep-resumen-titles">' +
        '<h2 class="mep-resumen-heading">Resumen General · Gestión Renovación MTM</h2>' +
        '<p class="mep-resumen-sub">Periodos MTM 25-26 y MTM 26-27' + customSourceBadge + '</p>' +
        '</div>' +
        '<div class="mep-resumen-actions">' +
        '<button type="button" class="mep-excel-upload-cta" data-trigger-mtm-upload="1" title="Cargar archivo Excel de Gestión Renovación MTM (contraseña automática: RENOVACION)">' +
        '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">' +
        '<path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"></path>' +
        '<polyline points="17 8 12 3 7 8"></polyline>' +
        '<line x1="12" y1="3" x2="12" y2="15"></line>' +
        '</svg>' +
        'Actualizar Excel MTM' +
        '</button>' +
        '<button type="button" class="mep-dots-action-btn is-secondary" style="height:38px;padding:0 16px;" data-open-mtm-section="renovaciones" data-open-renov-mode="puntos">Gráfica Cantidad de Renovaciones →</button>' +
        '<button type="button" class="mep-dots-action-btn" style="height:38px;padding:0 16px;" data-open-mtm-section="renovaciones" data-open-renov-mode="numeros">Historial Renovaciones →</button>' +
        '</div>' +
        '</div>' +
        '<div class="mep-resumen-body-fill">' +
        '<div class="mep-resumen-kpis-stage">' +
        buildResumenIndicatorHtml('Gestión MTM 25-26', dataBoth.motors2526Count, dataBoth.visits2526Total, '25-26', false) +
        buildResumenIndicatorHtml('Gestión MTM 26-27', dataBoth.motors2627Count, dataBoth.visits2627Total, '26-27', false) +
        buildResumenIndicatorHtml('Total Historial MTM', dataBoth.motorsBothCount, dataBoth.visitsBothTotal, 'BOTH', true) +
        '</div>' +
        buildMtmComplianceCardHtml(dataBoth) +
        '</div>' +
        '</div>'
      );
    }

    function matchesMtmMotorFilters(m) {
      if (state.mtmMaterialFilter !== 'ALL' && m.material !== state.mtmMaterialFilter) return false;
      const qMat = normalizeMepMatQuery(state.mtmMotorSearch);
      const qSer = normalizeMepSerieQuery(state.mtmSerieSearch);
      if (qMat) {
        const matLow = String(m.material || '').toLowerCase();
        const eqLow = String(m.equipoName || '').toLowerCase();
        if (matLow.indexOf(qMat) === -1 && eqLow.indexOf(qMat) === -1) return false;
      }
      if (qSer) {
        const serLow = String(m.serie || '').toLowerCase();
        if (serLow.indexOf(qSer) === -1) return false;
      }
      return true;
    }

    function matchesMtmInlineQuickQuery(m, rawQuery) {
      const cleaned = String(rawQuery || '')
        .trim()
        .toLowerCase()
        .replace(/\b(material|mat\.?|serie|ser\.?|s\.|lote)\b/gi, ' ')
        .replace(/[:·,#/]+/g, ' ')
        .trim();
      if (!cleaned) return true;
      const tokens = cleaned.split(/\s+/).filter(Boolean);
      const matStr = String(m.material || '').toLowerCase();
      const serStr = String(m.serie || '').toLowerCase();
      const eqStr = String(m.equipoName || '').toLowerCase();
      return tokens.every(function (tk) {
        return matStr.indexOf(tk) !== -1 || serStr.indexOf(tk) !== -1 || eqStr.indexOf(tk) !== -1;
      });
    }

    function syncMtmPageToSelectedMotor() {
      if (!state.mtmSelectedMotorKey || !(state.mtmPageSize > 0)) return;
      const scoped = getScopedMtmEquipos(state.mtmPeriod || 'BOTH');
      const filtered = scoped.list.filter(function (m) {
        if (!matchesMtmMotorFilters(m)) return false;
        if (state.mtmFreqFilter === 'repeats') return m.totalVisits >= 2;
        if (state.mtmFreqFilter === 'three_plus') return m.totalVisits >= 3;
        if (state.mtmFreqFilter === 'single') return m.totalVisits === 1;
        return true;
      });
      const idx = filtered.findIndex(function (m) { return m.motorKey === state.mtmSelectedMotorKey; });
      if (idx >= 0) {
        state.mtmPage = Math.floor(idx / state.mtmPageSize) + 1;
      }
    }

    function setMtmDotsFullscreen(enable) {
      const svgBoxEl = document.getElementById('mtmMotorsDotsSvgBox');
      state.mtmDotsFullscreen = !!enable;
      if (enable) {
        state.mtmRenovMode = 'puntos';
        state.mtmFsZoom = 1;
        renderMtmModule();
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
        syncMtmPageToSelectedMotor();
        renderMtmModule();
      }
    }

    function applyMtmFullscreenZoom(targetZoom, clientX, clientY) {
      const clamped = Math.max(0.35, Math.min(3.0, Math.round(targetZoom * 100) / 100));
      if (clamped === state.mtmFsZoom) return;

      const oldStage = document.getElementById('mtmDotsScrollStage');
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

      state.mtmFsZoom = clamped;
      renderMtmModule();

      const newStage = document.getElementById('mtmDotsScrollStage');
      if (newStage && ratioX > 0) {
        newStage.scrollLeft = Math.max(0, Math.round(ratioX * newStage.scrollWidth - anchorX));
        newStage.scrollTop = Math.max(0, Math.round(ratioY * newStage.scrollHeight - anchorY));
      }
    }

    function renderMtmModule() {
      const section = state.mtmSection || 'resumen';
      const period = state.mtmPeriod || 'BOTH';
      const scoped = getScopedMtmEquipos(period);
      const dataBoth = period === 'BOTH' ? scoped : getScopedMtmEquipos('BOTH');

      const subtabCountEl = document.getElementById('mtmSubtabHistorialCount');
      if (subtabCountEl) subtabCountEl.textContent = String(scoped.motorsBothCount);

      document.querySelectorAll('[data-mtm-section]').forEach(function (btn) {
        if (btn.getAttribute('role') !== 'tab') return;
        const active = btn.getAttribute('data-mtm-section') === section;
        btn.classList.toggle('is-active', active);
        btn.setAttribute('aria-selected', active ? 'true' : 'false');
      });

      const secResumenEl = document.getElementById('mtmSectionResumen');
      const sharedPeriodCardEl = document.getElementById('mtmSharedPeriodCard');
      const indicatorsStripEl = document.getElementById('mtmEquiposIndicatorsStrip');
      const secRenovEl = document.getElementById('mtmSectionRenovaciones');
      const backBtnEl = document.getElementById('mtmBackToResumenBtn');

      const isResumen = section === 'resumen';

      if (secResumenEl) secResumenEl.hidden = !isResumen;
      if (sharedPeriodCardEl) sharedPeriodCardEl.hidden = isResumen;
      if (indicatorsStripEl) indicatorsStripEl.hidden = isResumen;
      if (secRenovEl) secRenovEl.hidden = section !== 'renovaciones';
      if (backBtnEl) backBtnEl.hidden = isResumen;

      const summaryGridEl = document.getElementById('mtmSectionsSummaryGrid');
      if (isResumen && summaryGridEl) {
        if (summaryGridEl._cachedDataRef !== dataBoth) {
          summaryGridEl.innerHTML = buildMtmSectionsSummaryHtml(dataBoth);
          summaryGridEl._cachedDataRef = dataBoth;
        }
      }

      const cBoth = document.getElementById('mtmPeriodCountBoth');
      const c2526 = document.getElementById('mtmPeriodCount2526');
      const c2627 = document.getElementById('mtmPeriodCount2627');
      if (cBoth) cBoth.textContent = String(scoped.motorsBothCount);
      if (c2526) c2526.textContent = String(scoped.motors2526Count);
      if (c2627) c2627.textContent = String(scoped.motors2627Count);

      const kpiEq2526 = document.getElementById('mtmKpiEquipos2526');
      const kpiEq2627 = document.getElementById('mtmKpiEquipos2627');
      const kpiEqTotal = document.getElementById('mtmKpiEquiposTotal');
      const kpiEnv2526 = document.getElementById('mtmKpiEnvios2526');
      const kpiEnv2627 = document.getElementById('mtmKpiEnvios2627');
      const kpiEnvTotal = document.getElementById('mtmKpiEnviosTotal');
      const kpiCard2526 = document.getElementById('mtmKpiCard2526');
      const kpiCard2627 = document.getElementById('mtmKpiCard2627');
      const kpiCardTotal = document.getElementById('mtmKpiCardTotal');

      if (kpiEq2526) kpiEq2526.textContent = String(scoped.motors2526Count);
      if (kpiEq2627) kpiEq2627.textContent = String(scoped.motors2627Count);
      if (kpiEqTotal) kpiEqTotal.textContent = String(scoped.motorsBothCount);
      if (kpiEnv2526) kpiEnv2526.textContent = String(scoped.visits2526Total);
      if (kpiEnv2627) kpiEnv2627.textContent = String(scoped.visits2627Total);
      if (kpiEnvTotal) kpiEnvTotal.textContent = String(scoped.visitsBothTotal);
      if (kpiCard2526) kpiCard2526.classList.toggle('is-active', period === '25-26');
      if (kpiCard2627) kpiCard2627.classList.toggle('is-active', period === '26-27');
      if (kpiCardTotal) kpiCardTotal.classList.toggle('is-active', period === 'BOTH');

      document.querySelectorAll('[data-mtm-period]').forEach(function (btn) {
        const active = btn.getAttribute('data-mtm-period') === period;
        btn.classList.toggle('is-active', active);
        btn.setAttribute('aria-selected', active ? 'true' : 'false');
      });

      document.querySelectorAll('[data-mtm-freq]').forEach(function (btn) {
        btn.classList.toggle('is-active', btn.getAttribute('data-mtm-freq') === state.mtmFreqFilter);
      });

      const sectionNamesMap = {
        resumen: 'Vista Resumen',
        renovaciones: 'Renovaciones por Equipo'
      };
      const periodLabelMap = {
        BOTH: 'Historial MTM Completo',
        '25-26': 'Gestión Renovación MTM 25-26',
        '26-27': 'Gestión Renovación MTM 26-27'
      };
      const periodDescMap = {
        BOTH: 'Periodos MTM 25-26 y MTM 26-27',
        '25-26': 'Datos filtrados únicamente para el periodo Gestión Renovación MTM 25-26.',
        '26-27': 'Datos filtrados únicamente para el periodo Gestión Renovación MTM 26-27.'
      };

      const activeHeadingEl = document.getElementById('mtmActiveSubtabHeading');
      if (activeHeadingEl) {
        activeHeadingEl.textContent = sectionNamesMap[section] || sectionNamesMap.renovaciones;
      }

      const secSubEl = document.getElementById('mtmActiveSectionSubtitle');
      if (secSubEl) {
        secSubEl.textContent = sectionNamesMap[section] || 'Vista Resumen';
      }
      const topSubEl = document.getElementById('mtmActivePeriodSubtitle');
      if (topSubEl) {
        topSubEl.textContent = (isResumen || period === 'BOTH')
          ? 'MTM 25-26 y 26-27'
          : ('MTM ' + period);
      }
      const descEl = document.getElementById('mtmPeriodDescription');
      if (descEl) descEl.textContent = periodDescMap[period] || periodDescMap.BOTH;

      if (isResumen) {
        if (state.mtmDotsFullscreen) {
          state.mtmDotsFullscreen = false;
          const svgBoxResetEl = document.getElementById('mtmMotorsDotsSvgBox');
          if (svgBoxResetEl) svgBoxResetEl.classList.remove('is-graph-only-fullscreen');
        }
        return;
      }

      const clearBtn = document.getElementById('mtmStep1ClearSearchBtn');
      if (clearBtn) clearBtn.hidden = !(state.mtmMotorSearch && state.mtmMotorSearch.length > 0);
      const clearSerieBtn = document.getElementById('mtmStep1ClearSerieBtn');
      if (clearSerieBtn) clearSerieBtn.hidden = !(state.mtmSerieSearch && state.mtmSerieSearch.length > 0);

      const matInEl = document.getElementById('mtmStep1SearchInput');
      if (matInEl && document.activeElement !== matInEl && matInEl.value !== (state.mtmMotorSearch || '')) {
        matInEl.value = state.mtmMotorSearch || '';
      }
      const serInEl = document.getElementById('mtmStep1SerieInput');
      if (serInEl && document.activeElement !== serInEl && serInEl.value !== (state.mtmSerieSearch || '')) {
        serInEl.value = state.mtmSerieSearch || '';
      }

      const matCounts = scoped.matCounts;
      const matNames = scoped.matNames;
      const matKeys = scoped.matKeys;
      if (state.mtmMaterialFilter !== 'ALL' && !matCounts[state.mtmMaterialFilter]) {
        state.mtmMaterialFilter = 'ALL';
      }
      const matSelectEl = document.getElementById('mtmMaterialFilterSelect');
      if (matSelectEl) {
        if (matSelectEl._renderedPeriod !== period) {
          matSelectEl.innerHTML =
            '<option value="ALL">Visualizar Todos los Materiales</option>' +
            matKeys
              .map(function (mk) {
                const shortName = matNames[mk] ? (' · ' + matNames[mk].slice(0, 26)) : '';
                return (
                  '<option value="' + escapeHtml(mk) + '">Material ' + escapeHtml(mk) + escapeHtml(shortName) + ' (' + matCounts[mk] + (matCounts[mk] === 1 ? ' equipo' : ' equipos') + ')</option>'
                );
              })
              .join('');
          matSelectEl._renderedPeriod = period;
        }
        matSelectEl.value = state.mtmMaterialFilter;
      }

      const matDatalistEl = document.getElementById('mtmMaterialSearchDatalist');
      if (matDatalistEl && matDatalistEl._renderedPeriod !== period) {
        matDatalistEl.innerHTML = matKeys
          .map(function (mk) {
            const shortName = matNames[mk] ? (' · ' + matNames[mk].slice(0, 28)) : '';
            return '<option value="' + escapeHtml(mk) + '">Material ' + escapeHtml(mk) + escapeHtml(shortName) + ' (' + matCounts[mk] + (matCounts[mk] === 1 ? ' equipo' : ' equipos') + ')</option>';
          })
          .join('');
        matDatalistEl._renderedPeriod = period;
      }

      const qMat = normalizeMepMatQuery(state.mtmMotorSearch);
      const qSer = normalizeMepSerieQuery(state.mtmSerieSearch);

      const serieDatalistEl = document.getElementById('mtmSerieSearchDatalist');
      if (serieDatalistEl) {
        const serDlKey = period + '::' + state.mtmMaterialFilter + '::' + qMat;
        if (serieDatalistEl._renderedKey !== serDlKey) {
          const seenSeries = {};
          const serieOptions = [];
          scoped.list.forEach(function (m) {
            if (state.mtmMaterialFilter !== 'ALL' && m.material !== state.mtmMaterialFilter) return;
            if (qMat) {
              const matLow = String(m.material || '').toLowerCase();
              const eqLow = String(m.equipoName || '').toLowerCase();
              if (matLow.indexOf(qMat) === -1 && eqLow.indexOf(qMat) === -1) return;
            }
            if (!m.serie || seenSeries[m.serie]) return;
            seenSeries[m.serie] = true;
            serieOptions.push(
              '<option value="' + escapeHtml(m.serie) + '">' + (m.isSerialized ? ('Serie ' + escapeHtml(m.serie)) : 'Sin Serie (S/S)') + ' · Mat. ' + escapeHtml(m.material) + '</option>'
            );
          });
          serieDatalistEl.innerHTML = serieOptions.join('');
          serieDatalistEl._renderedKey = serDlKey;
        }
      }

      const baseFiltered = scoped.list.filter(matchesMtmMotorFilters);

      let cntRepeats = 0;
      let cntThreePlus = 0;
      let cntSingle = 0;
      baseFiltered.forEach(function (m) {
        if (m.totalVisits >= 2) cntRepeats++;
        if (m.totalVisits >= 3) cntThreePlus++;
        if (m.totalVisits === 1) cntSingle++;
      });

      const fcAllEl = document.getElementById('mtmFreqCountAll');
      const fcRepEl = document.getElementById('mtmFreqCountRepeats');
      const fc3El = document.getElementById('mtmFreqCountThreePlus');
      const fc1El = document.getElementById('mtmFreqCountSingle');
      if (fcAllEl) fcAllEl.textContent = String(baseFiltered.length);
      if (fcRepEl) fcRepEl.textContent = String(cntRepeats);
      if (fc3El) fc3El.textContent = String(cntThreePlus);
      if (fc1El) fc1El.textContent = String(cntSingle);

      let filteredMotors = baseFiltered.filter(function (m) {
        if (state.mtmFreqFilter === 'repeats') return m.totalVisits >= 2;
        if (state.mtmFreqFilter === 'three_plus') return m.totalVisits >= 3;
        if (state.mtmFreqFilter === 'single') return m.totalVisits === 1;
        return true;
      });
      if ((qMat || qSer) && baseFiltered.length > 0 && filteredMotors.length === 0 && state.mtmFreqFilter !== 'all') {
        state.mtmFreqFilter = 'all';
        filteredMotors = baseFiltered.slice();
        document.querySelectorAll('[data-mtm-freq]').forEach(function (btn) {
          btn.classList.toggle('is-active', btn.getAttribute('data-mtm-freq') === 'all');
        });
      }

      const renovMode = state.mtmRenovMode || 'puntos';
      document.querySelectorAll('[data-mtm-renov-mode]').forEach(function (btn) {
        btn.classList.toggle('is-active', btn.getAttribute('data-mtm-renov-mode') === renovMode);
      });

      const overviewTitleEl = document.getElementById('mtmOverviewChartTitle');
      if (overviewTitleEl) {
        if (renovMode === 'puntos') {
          const periodSuffix = period === 'BOTH'
            ? 'Gestión MTM Completo'
            : ('Gestión MTM ' + period);
          overviewTitleEl.textContent = 'Gráfica Cantidad de Renovaciones · ' + periodSuffix;
        } else if (period === 'BOTH') {
          overviewTitleEl.textContent = 'Renovaciones por Equipo · Historial Completo Renovaciones MTM';
        } else {
          overviewTitleEl.textContent = 'Renovaciones por Equipo · Historial Renovaciones (MTM ' + period + ')';
        }
      }

      const byKey = scoped.byKey;
      if (!state.mtmSelectedMotorKey || !byKey[state.mtmSelectedMotorKey]) {
        state.mtmSelectedMotorKey = filteredMotors[0]
          ? filteredMotors[0].motorKey
          : (scoped.list[0] ? scoped.list[0].motorKey : '');
      }

      const totalItems = filteredMotors.length;
      const pageSize = state.mtmPageSize > 0 ? state.mtmPageSize : Math.max(1, totalItems);
      const totalPages = Math.max(1, Math.ceil(totalItems / pageSize));
      if (state.mtmPage > totalPages) state.mtmPage = totalPages;
      if (state.mtmPage < 1) state.mtmPage = 1;

      const startIdx = totalItems === 0 ? 0 : (state.mtmPage - 1) * pageSize;
      const endIdx = Math.min(totalItems, startIdx + pageSize);
      const pageMotors = filteredMotors.slice(startIdx, endIdx);

      function buildPagerButtonsHtml() {
        if (totalItems === 0) return '<span class="mep-pager-info">0 equipos</span>';
        const rangeTxt = '<span class="mep-pager-info">Mostrando <strong>' + (startIdx + 1) + '–' + endIdx + '</strong> de <strong>' + totalItems + '</strong></span>';
        if (totalPages <= 1) return rangeTxt;

        const pages = [];
        for (let p = 1; p <= totalPages; p++) {
          if (p === 1 || p === totalPages || Math.abs(p - state.mtmPage) <= 1) {
            pages.push(p);
          } else if (pages[pages.length - 1] !== '...') {
            pages.push('...');
          }
        }

        const btns = pages
          .map(function (p) {
            if (p === '...') return '<span class="mep-pager-info" style="margin:0 2px;">…</span>';
            return (
              '<button type="button" class="mep-pager-btn' + (p === state.mtmPage ? ' is-active' : '') + '" data-mtm-page="' + p + '">' + p + '</button>'
            );
          })
          .join('');

        return (
          rangeTxt +
          '<button type="button" class="mep-pager-btn" data-mtm-page="' + (state.mtmPage - 1) + '"' + (state.mtmPage <= 1 ? ' disabled' : '') + ' aria-label="Página anterior">‹</button>' +
          btns +
          '<button type="button" class="mep-pager-btn" data-mtm-page="' + (state.mtmPage + 1) + '"' + (state.mtmPage >= totalPages ? ' disabled' : '') + ' aria-label="Página siguiente">›</button>'
        );
      }

      if (renovMode !== 'puntos' && state.mtmDotsFullscreen) {
        state.mtmDotsFullscreen = false;
      }
      const isDotsFs = !!(renovMode === 'puntos' && state.mtmDotsFullscreen);

      const visibleMotorsPool = isDotsFs ? filteredMotors : pageMotors;
      if (visibleMotorsPool.length > 0 && !visibleMotorsPool.some(function (m) { return m.motorKey === state.mtmSelectedMotorKey; })) {
        state.mtmSelectedMotorKey = visibleMotorsPool[0].motorKey;
      }
      const activeMotorForRenov = visibleMotorsPool.length > 0 ? byKey[state.mtmSelectedMotorKey] : null;

      const svgBoxFsEl = document.getElementById('mtmMotorsDotsSvgBox');
      if (svgBoxFsEl) svgBoxFsEl.classList.toggle('is-graph-only-fullscreen', isDotsFs);

      const fsBtnEl = document.getElementById('mtmToggleDotsFullscreenBtn');
      if (fsBtnEl) {
        fsBtnEl.hidden = renovMode !== 'puntos';
      }

      const pagerTopEl = document.getElementById('mtmRenovPagerTop');
      const pagerBotEl = document.getElementById('mtmRenovPagerBottom');
      const pagerHtml = buildPagerButtonsHtml();
      if (pagerTopEl) {
        pagerTopEl.innerHTML = pagerHtml;
      }
      if (pagerBotEl) {
        const ps = state.mtmPageSize;
        pagerBotEl.innerHTML =
          '<div class="mep-pagesize-group">' +
          '<span>Equipos por vista:</span>' +
          '<button type="button" class="mep-pager-btn' + (ps === 30 ? ' is-active' : '') + '" data-mtm-pagesize="30">30</button>' +
          '<button type="button" class="mep-pager-btn' + (ps === 60 ? ' is-active' : '') + '" data-mtm-pagesize="60">60</button>' +
          '<button type="button" class="mep-pager-btn' + (ps === 0 ? ' is-active' : '') + '" data-mtm-pagesize="0">Todos</button>' +
          '</div>' +
          '<div class="mep-pager-bar">' + pagerHtml + '</div>';
      }

      const barsCanvas = document.getElementById('mtmMotorsBarsChart');
      const dotsViewEl = document.getElementById('mtmMotorsDotsView');
      if (barsCanvas) barsCanvas.hidden = renovMode !== 'numeros';
      if (dotsViewEl) dotsViewEl.hidden = renovMode !== 'puntos';

      if (renovMode === 'numeros') {
        if (barsCanvas) {
          if (!pageMotors.length) {
            barsCanvas.innerHTML =
              '<div class="empty-state" style="grid-column:1 / -1;padding:36px 20px;">' +
              '<strong>No hay equipos MTM con ese criterio en ' + escapeHtml(periodLabelMap[period]) + '</strong>' +
              '<span>Prueba cambiando a "Todos" o limpiando el filtro de Material / Serie.</span>' +
              '</div>';
          } else {
            barsCanvas.innerHTML = pageMotors
              .map(function (m) {
                const isSel = m.motorKey === state.mtmSelectedMotorKey;
                const boxCls = m.totalVisits >= 3 ? ' is-3plus' : (m.totalVisits === 2 ? ' is-2' : '');
                const lastV = m.visits[m.visits.length - 1] || {};
                const unitWord = m.totalVisits === 1 ? 'Renovación' : 'Renovaciones';
                const serieBtnLbl = m.isSerialized ? ('Serie ' + m.serie) : 'Serie S/S';

                let cellsHtml = '';
                if (period === 'BOTH') {
                  const gapTxt = m.minGapDays !== null ? (m.minGapDays + 'd') : '—';
                  const gapCls = m.minGapDays === null
                    ? ' is-muted'
                    : (m.minGapDays <= 90 ? ' is-alert' : '');
                  const c25Cls = m.count2526 === 0 ? ' is-muted' : '';
                  const c26Cls = m.count2627 === 0 ? ' is-muted' : '';
                  cellsHtml =
                    '<div class="mep-num-mini-cell"><span class="mep-num-mini-val' + c25Cls + '">' + m.count2526 + '</span><span class="mep-num-mini-lbl">MTM 25-26</span></div>' +
                    '<div class="mep-num-mini-cell"><span class="mep-num-mini-val' + c26Cls + '">' + m.count2627 + '</span><span class="mep-num-mini-lbl">MTM 26-27</span></div>' +
                    '<div class="mep-num-mini-cell"><span class="mep-num-mini-val' + gapCls + '">' + escapeHtml(gapTxt) + '</span><span class="mep-num-mini-lbl">Mín. planta</span></div>';
                } else {
                  const extCls = m.externoCount === 0 ? ' is-muted' : '';
                  const talCls = m.tallerCount === 0 ? ' is-muted' : '';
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
                    '<div class="mep-num-mini-cell"><span class="mep-num-mini-val' + extCls + '">' + m.externoCount + '</span><span class="mep-num-mini-lbl">Externo</span></div>' +
                    '<div class="mep-num-mini-cell"><span class="mep-num-mini-val' + talCls + '">' + m.tallerCount + '</span><span class="mep-num-mini-lbl">Taller P.</span></div>' +
                    '<div class="mep-num-mini-cell"><span class="mep-num-mini-val' + thirdCls + '">' + escapeHtml(thirdVal) + '</span><span class="mep-num-mini-lbl">' + escapeHtml(thirdLbl) + '</span></div>';
                }

                return (
                  '<article class="mep-num-motor-card tabular' + (isSel ? ' is-selected' : '') + '" data-mtm-select-motor="' + escapeHtml(m.motorKey) + '">' +
                  '<div class="mep-num-card-top">' +
                  '<button type="button" class="mep-num-serie-btn tabular" data-mtm-scroll-mensual="1" data-mtm-select-motor="' + escapeHtml(m.motorKey) + '">' + escapeHtml(serieBtnLbl) + '</button>' +
                  '<span class="mep-num-mat-chip">Mat. ' + escapeHtml(m.material) + '</span>' +
                  '</div>' +
                  (m.equipoName ? ('<span class="mep-equipo-name-sub" title="' + escapeHtml(m.equipoName) + '">' + escapeHtml(m.equipoName) + '</span>') : '') +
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
        const dotsMotorsList = isDotsFs ? filteredMotors : pageMotors;
        renderMtmDotsChart(dotsMotorsList, activeMotorForRenov, period, periodLabelMap[period], isDotsFs);
      }

      renderMtmSingleEquipoCharts(scoped.list, activeMotorForRenov, period, 'renovaciones', filteredMotors);
    }

    function renderMtmDotsChart(pageMotors, selectedMotor, period, periodLabel, isDotsFs) {
      const bannerEl = document.getElementById('mtmDotsSelectedBanner');
      const svgBoxEl = document.getElementById('mtmMotorsDotsSvgBox');
      if (!svgBoxEl) return;

      if (!pageMotors.length) {
        if (bannerEl) bannerEl.hidden = true;
        svgBoxEl.innerHTML =
          '<div class="empty-state" style="padding:36px 20px;">' +
          '<strong>No hay equipos MTM con ese criterio en ' + escapeHtml(periodLabel) + '</strong>' +
          '<span>Prueba cambiando a "Todos" o limpiando el filtro de Material / Serie.</span>' +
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

        const visitTimestamps = [];
        activeMotor.visits.forEach(function (v) {
          const fechaRef = v.fechaDespacho || v.ingresoDanado || v.fechaIngresoReparado || '';
          if (fechaRef) {
            const ms = isoToUtcMs(fechaRef);
            if (!isNaN(ms)) visitTimestamps.push(ms);
          }
        });
        const periodosGroupsHtml = buildPeriodosRenovacionGroupsHtml(activeMotor.visits, 'MTM');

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
          (activeMotor.equipoName
            ? ('<span class="mep-dots-equipo-pill" title="' + escapeHtml(activeMotor.equipoName) + '">' + escapeHtml(activeMotor.equipoName) + '</span>')
            : '') +
          '</div>' +
          '<div class="mep-fw-jump-links" style="gap:8px;">' +
          '<button type="button" class="mep-dots-action-btn" data-mtm-scroll-mensual="1" data-mtm-select-motor="' + escapeHtml(activeMotor.motorKey) + '">Evolución mensual ↓</button>' +
          '<button type="button" class="mep-dots-action-btn is-secondary" data-mtm-scroll-comparativa="1" data-mtm-select-motor="' + escapeHtml(activeMotor.motorKey) + '">Gráfica por renovación ↓</button>' +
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
          periodosGroupsHtml +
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

      const prevStageEl = document.getElementById('mtmDotsScrollStage');
      const savedScrollLeft = prevStageEl ? prevStageEl.scrollLeft : 0;
      const savedScrollTop = prevStageEl ? prevStageEl.scrollTop : 0;

      const maxY = Math.max(
        4,
        pageMotors.reduce(function (mx, m) {
          return Math.max(mx, m.totalVisits);
        }, 1)
      );

      const highY = maxY > 6;
      const zoom = isDotsFs ? (state.mtmFsZoom || 1) : 1;
      const vScale = isDotsFs
        ? (zoom > 1 ? Math.min(1.85, 1 + (zoom - 1) * 0.55) : Math.max(0.82, 1 - (1 - zoom) * 0.25))
        : 1;
      const fsYAxisW = 142;
      const leftPad = isDotsFs ? 26 : 120;
      const rightPad = isDotsFs ? 48 : 34;
      const topPad = isDotsFs ? Math.round(44 * vScale) : 36;
      const plotH = isDotsFs ? Math.round((highY ? 404 : 332) * vScale) : (highY ? 252 : 176);
      const baseY = topPad + plotH;
      const svgH = isDotsFs ? (baseY + Math.round(96 * vScale)) : (baseY + 120);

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

      let gridLinesSvg = '';
      let fsStickyYAxisInner = '';
      for (let lv = 0; lv <= maxY; lv++) {
        const gy = yForVal(lv);
        const isZero = lv === 0;
        const lvTxt = lv + (lv === 1 ? ' Renovación' : ' Renovaciones');
        const lineStartX = isDotsFs ? 0 : leftPad;
        const showInlineLbl = maxY <= 7 || lv === 0 || lv === maxY || (lv % 2 === 0 && (maxY - lv) >= 2);
        gridLinesSvg +=
          '<line x1="' + lineStartX + '" y1="' + gy + '" x2="' + (svgW - rightPad) + '" y2="' + gy + '" stroke="' + (isZero ? '#CBD5E1' : '#E2ECF9') + '" stroke-width="' + (isZero ? '1.3' : '1') + '"' + (isZero ? '' : ' stroke-dasharray="4 3"') + '></line>';
        if (isDotsFs) {
          fsStickyYAxisInner +=
            '<text x="' + (fsYAxisW - 14) + '" y="' + (gy + 4) + '" text-anchor="end" font-size="12" font-weight="' + (lv >= 2 ? '600' : '500') + '" fill="' + (lv >= 3 ? '#991B1B' : '#334663') + '">' +
            lvTxt +
            '</text>' +
            '<line x1="' + (fsYAxisW - 8) + '" y1="' + gy + '" x2="' + fsYAxisW + '" y2="' + gy + '" stroke="' + (isZero ? '#CBD5E1' : '#D5E3F7') + '" stroke-width="1.3"></line>';
        } else if (showInlineLbl) {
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
          const serieTip = m.isSerialized ? ('Serie ' + m.serie) : 'Sin Serie (S/S)';
          const tip =
            (m.equipoName ? (m.equipoName + ' · ') : '') +
            serieTip + ' · Material ' + m.material +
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
          const topXText = m.isSerialized ? ('S.' + m.serie) : 'Lote S/S';
          const xAxisLblSvg = showXAxisLbl
            ? '<g transform="translate(' + cx + ',' + (baseY + 16) + ') rotate(-33)">' +
              '<text x="0" y="0" text-anchor="end" font-size="' + lblFontSz + '" font-weight="' + (isSel ? '700' : '600') + '" fill="' + (isSel ? '#0051BA' : '#0F1D35') + '">' + escapeHtml(topXText) + '</text>' +
              '<text x="0" y="12" text-anchor="end" font-size="' + subFontSz + '" fill="' + (isSel ? '#0051BA' : '#5C6F8C') + '">' + escapeHtml(m.material) + '</text>' +
              '</g>'
            : '';

          return (
            '<g class="mep-svg-dot-node" data-mtm-select-motor="' + escapeHtml(m.motorKey) + '">' +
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
            '<strong>' + (activeMotor.isSerialized ? ('Serie ' + escapeHtml(activeMotor.serie)) : 'Serie S/S') + '</strong>' +
            '<span class="mep-graph-fs-sep">·</span>' +
            '<span>Mat. <strong>' + escapeHtml(activeMotor.material) + '</strong></span>' +
            (activeMotor.equipoName ? ('<span class="mep-graph-fs-sep">·</span><span>' + escapeHtml(activeMotor.equipoName.slice(0, 32)) + '</span>') : '') +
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
          '<div class="mep-fs-zoom-group" role="group" aria-label="Zoom de gráfica MTM">' +
          '<button type="button" class="mep-fs-zoom-btn" data-mtm-fs-zoom="out" title="Alejar">−</button>' +
          '<button type="button" class="mep-fs-zoom-btn mep-fs-zoom-pct" data-mtm-fs-zoom="reset" title="Restablecer zoom 100%">' + Math.round(zoom * 100) + '%</button>' +
          '<button type="button" class="mep-fs-zoom-btn" data-mtm-fs-zoom="in" title="Acercar">+</button>' +
          '</div>' +
          '<button type="button" class="mep-graph-fs-exit-btn" data-mtm-toggle-fs="1">✕ Salir de pantalla completa</button>' +
          '</div>' +
          '</div>';
      }

      const inlineFsBtnHtml = !isDotsFs
        ? '<button type="button" class="btn btn-subtle btn-compact" style="margin-left:auto;" data-mtm-toggle-fs="1">⤢ Ver en pantalla completa</button>'
        : '';

      svgBoxEl.innerHTML =
        fsTopbarHtml +
        '<div id="mtmDotsScrollStage" class="mep-dots-scroll-stage">' +
        fsStickyYAxisHtml +
        '<svg class="mep-svg-chart tabular" style="' + svgStyleAttr + '" viewBox="0 0 ' + svgW + ' ' + svgH + '" role="img" aria-label="Gráfica por puntos de renovaciones por equipo MTM">' +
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
        const restoredStage = document.getElementById('mtmDotsScrollStage');
        if (restoredStage) {
          restoredStage.scrollLeft = savedScrollLeft;
          restoredStage.scrollTop = savedScrollTop;
        }
      }
    }

    function renderMtmSingleEquipoCharts(allScopedMotors, motor, period, activeSection, inlineFilteredMotors) {
      const inlineSelectEl = document.getElementById('mtmInlineMotorSelect');
      const inlineCompSelectEl = document.getElementById('mtmInlineCompMotorSelect');
      const inlineInfoBarEl = document.getElementById('mtmInlineMonthlyInfoBar');
      const inlineCompInfoBarEl = document.getElementById('mtmInlineCompInfoBar');
      const mensualTitleEl = document.getElementById('mtmMensualCardTitle');
      const compTitleEl = document.getElementById('mtmComparativaCardTitle');
      const rangeLblEl = document.getElementById('mtmSingleTimelineRangeLbl');
      const monthlyWrap = document.getElementById('mtmSingleMonthlySvgWrap');
      const visitsWrap = document.getElementById('mtmSingleVisitsSvgWrap');

      const inlineQuickEl1 = document.getElementById('mtmInlineMotorQuickSearch');
      const inlineQuickEl2 = document.getElementById('mtmInlineCompQuickSearch');
      const quickQ = state.mtmInlineQuickSearch || '';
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
        ? basePool.filter(function (m) { return matchesMtmInlineQuickQuery(m, quickQ); })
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
              const serTxt = m.isSerialized ? ('Serie ' + m.serie) : 'Serie S/S';
              const eqShort = m.equipoName ? (' · ' + m.equipoName.slice(0, 22)) : '';
              return (
                '<option value="' + escapeHtml(m.motorKey) + '">' +
                escapeHtml(serTxt) + ' · Mat. ' + escapeHtml(m.material) + escapeHtml(eqShort) + ' (' + m.totalVisits + (m.totalVisits === 1 ? ' Renovación' : ' Renovaciones') + ')' +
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
        if (mensualTitleEl) mensualTitleEl.textContent = 'Evolución Mensual del Equipo';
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

      if (mensualTitleEl) mensualTitleEl.textContent = 'Evolución Mensual del Equipo';
      if (compTitleEl) compTitleEl.textContent = 'Gráfica por Renovación';

      let timelineMonths = [];
      if (period === '25-26') {
        timelineMonths = [
          '2025-10', '2025-11', '2025-12',
          '2026-01', '2026-02', '2026-03', '2026-04', '2026-05', '2026-06', '2026-07', '2026-08', '2026-09'
        ];
        if (rangeLblEl) rangeLblEl.textContent = 'Gestión MTM 25-26 · Oct 2025 – Sep 2026';
      } else if (period === '26-27') {
        timelineMonths = ['2026-09', '2026-10', '2026-11', '2026-12'];
        if (rangeLblEl) rangeLblEl.textContent = 'Gestión MTM 26-27 · Sep 2026 – Dic 2026';
      } else {
        timelineMonths = [
          '2025-10', '2025-11', '2025-12',
          '2026-01', '2026-02', '2026-03', '2026-04', '2026-05', '2026-06', '2026-07', '2026-08', '2026-09',
          '2026-10', '2026-11', '2026-12'
        ];
        if (rangeLblEl) rangeLblEl.textContent = 'Historial MTM Completo · Oct 2025 – Dic 2026';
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

      const serieDisplayTxt = motor.isSerialized ? ('Serie ' + motor.serie) : 'Serie S/S';

      if ((!activeSection || activeSection === 'renovaciones') && inlineInfoBarEl) {
        inlineInfoBarEl.hidden = false;
        let cntExt = 0;
        let cntTal = 0;
        let cntDesc = 0;
        motor.visits.forEach(function (v) {
          if (v.tipo === 'taller_interno') cntTal++;
          else if (v.tipo === 'descarte') cntDesc++;
          else cntExt++;
        });
        const monthlyGroupsHtml = buildHistorialMensualGroupsHtml(motor.visits, 'MTM', shortM);

        const activeMonthsCnt = timelineMonths.filter(function (ym) {
          return monthBuckets[ym] && monthBuckets[ym].length > 0;
        }).length;

        const typeBadges = [];
        if (cntExt > 0) typeBadges.push('<span class="mep-type-mini-badge is-reb">Proveedor Externo: ' + cntExt + '</span>');
        if (cntTal > 0) typeBadges.push('<span class="mep-type-mini-badge is-mec">Taller Principal: ' + cntTal + '</span>');
        if (cntDesc > 0) typeBadges.push('<span class="mep-type-mini-badge" style="background:#FEF2F2;border-color:#FECACA;color:#991B1B;">Descarte / No reparado: ' + cntDesc + '</span>');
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
          '<span class="mep-monthly-serie-txt">' + escapeHtml(serieDisplayTxt) + '</span>' +
          '<span class="mep-monthly-mat-txt">Mat. ' + escapeHtml(motor.material) + '</span>' +
          '</div>' +
          (motor.equipoName ? ('<span class="mep-equipo-name-sub" title="' + escapeHtml(motor.equipoName) + '">' + escapeHtml(motor.equipoName) + '</span>') : '') +
          '</div>' +
          '<div class="mep-monthly-kpi-cell">' +
          '<span class="mep-dots-field-lbl is-strong">Total en Periodo</span>' +
          '<span class="mep-dots-pill-val" style="' + countPillStyle + '">' + motor.totalVisits + (motor.totalVisits === 1 ? ' Renovación' : ' Renovaciones') + '</span>' +
          '</div>' +
          '<div class="mep-monthly-kpi-cell">' +
          '<span class="mep-dots-field-lbl is-strong">Modalidad de Atención</span>' +
          typesHtml +
          '</div>' +
          '<div class="mep-monthly-kpi-cell">' +
          '<span class="mep-dots-field-lbl">Meses con Intervención</span>' +
          '<span class="mep-dots-field-val" style="font-size:17px;">' + activeMonthsCnt + (activeMonthsCnt === 1 ? ' mes activo' : ' meses activos') + ' <span style="font-size:12.5px;font-weight:500;color:var(--ink-slate);">de ' + timelineMonths.length + '</span></span>' +
          '</div>' +
          '</div>' +
          '<div class="mep-monthly-months-row">' +
          '<span class="mep-dots-row-label">Historial Mensual</span>' +
          monthlyGroupsHtml +
          '</div>';
      }

      if (monthlyWrap && (!activeSection || activeSection === 'renovaciones')) {
        const hostW = (monthlyWrap.clientWidth && monthlyWrap.clientWidth > 420)
          ? (monthlyWrap.clientWidth - 46)
          : 1120;
        monthlyWrap.innerHTML = buildMonthlyEvolutionSvgHtml({
          timelineMonths: timelineMonths,
          monthBuckets: monthBuckets,
          shortM: shortM,
          period: period,
          prefixLabel: 'MTM',
          ariaLabel: 'Evolución mensual de renovaciones del equipo MTM',
          hostWidth: hostW,
          colorForVisit: function (v) {
            return v.tipo === 'taller_interno'
              ? '#0D9488'
              : v.tipo === 'descarte'
                ? '#DC2626'
                : '#0051BA';
          },
          legendHtml:
            '<span class="mep-legend-item"><span class="mep-legend-swatch" style="background:#0051BA;"></span>Proveedor Externo (Azul)</span>' +
            '<span class="mep-legend-item"><span class="mep-legend-swatch" style="background:#0D9488;"></span>Taller Principal (Esmeralda)</span>' +
            '<span class="mep-legend-item"><span class="mep-legend-swatch" style="background:#DC2626;"></span>Descarte / No reparado (Rojo)</span>'
        });
      }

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
          } else if (!v.fechaIngresoReparado && (v.fechaDespacho || v.ingresoDanado)) {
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
          shopAvgHtml = '<span class="mep-dots-pill-val" style="background:#FEF3C7;border-color:#FDE68A;color:#B45309;font-size:13.5px;">' + (openCnt > 0 ? 'Aún en proceso' : 'Sin registro') + '</span>';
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
          '<span class="mep-monthly-serie-txt">' + escapeHtml(serieDisplayTxt) + '</span>' +
          '<span class="mep-monthly-mat-txt">Mat. ' + escapeHtml(motor.material) + '</span>' +
          '</div>' +
          (motor.equipoName ? ('<span class="mep-equipo-name-sub" title="' + escapeHtml(motor.equipoName) + '">' + escapeHtml(motor.equipoName) + '</span>') : '') +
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

        const slaBadgeSvg =
          '<line x1="' + leftPad2 + '" y1="' + sla45Y + '" x2="' + plotRightX + '" y2="' + sla45Y + '" stroke="#60A5FA" stroke-width="1.5" stroke-dasharray="6 4"></line>' +
          '<text x="' + (leftPad2 - 12) + '" y="' + (sla45Y + 4) + '" text-anchor="end" font-size="11" font-weight="700" fill="#0051BA">45d</text>' +
          '<rect x="' + (plotRightX + 10) + '" y="' + (sla45Y - 11) + '" width="84" height="22" rx="11" fill="#EBF2FE" stroke="#BFDBFE" stroke-width="1"></rect>' +
          '<text x="' + (plotRightX + 52) + '" y="' + (sla45Y + 4) + '" text-anchor="middle" font-size="10.5" font-weight="700" fill="#0051BA">SLA: 45 días</text>';

        const groupsSvg = vList
          .map(function (v, idx) {
            const colLeft = leftPad2 + idx * groupW;
            const gx = colLeft + Math.floor(groupW / 2);
            const isOpen = !v.fechaIngresoReparado && !!(v.fechaDespacho || v.ingresoDanado);
            const shopDays = v.diasReparacion !== null && v.diasReparacion !== undefined
              ? v.diasReparacion
              : (v.elapsedOpenDays !== null ? v.elapsedOpenDays : null);

            const hasGap = idx > 0 && v.scopedGapDays !== null && v.scopedGapDays !== undefined;
            const barW = 46;
            const pairGap = 30;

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
            const startRef = v.fechaDespacho || v.ingresoDanado;
            const dateRange = (startRef ? formatIsoEs(startRef) : '—') +
              ' → ' +
              (v.fechaIngresoReparado ? formatIsoEs(v.fechaIngresoReparado) : 'En proceso');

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
              (idx + 1) + '.ª Renovación · MTM ' + escapeHtml(v.ciclo) +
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
            return buildComparativaVisitCardHtml(v, idx, 'MTM', motor.equipoName || '', motor.material);
          })
          .join('');

        visitsWrap.innerHTML =
          '<div class="mep-comp-scroll-wrap">' +
          '<svg class="mep-svg-chart tabular" style="width:' + svgW2 + 'px;height:' + svgH2 + 'px;display:block;" viewBox="0 0 ' + svgW2 + ' ' + svgH2 + '" role="img" aria-label="Gráfica por cada renovación del equipo MTM">' +
          yGridSvg +
          slaBadgeSvg +
          groupsSvg +
          '</svg>' +
          '</div>' +
          '<div class="mep-chart-legend mep-comp-legend-bar">' +
          '<span class="mep-legend-item"><span class="mep-legend-swatch" style="background:#0051BA;"></span>Taller ≤ 45 días (Azul)</span>' +
          '<span class="mep-legend-item"><span class="mep-legend-swatch" style="background:#7C3AED;"></span>Taller &gt; 45 días (Morado)</span>' +
          '<span class="mep-legend-item"><span class="mep-legend-swatch" style="background:#D97706;"></span>En proceso actualmente (Ámbar)</span>' +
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

    // =========================================================================
    // DESENCRIPTADOR MS OFFICE AGILE ENCRYPTION (v4.4) + LECTOR EXCEL MEP
    // Soporta archivos .xlsx protegidos con contraseña (ej. RENOVACION) y .xlsx libres
    // =========================================================================

    const SHA512_KH = new Int32Array([
      0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5,
      0xd807aa98, 0x12835b01, 0x243185be, 0x550c7dc3, 0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174,
      0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f, 0x4a7484aa, 0x5cb0a9dc, 0x76f988da,
      0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967,
      0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13, 0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85,
      0xa2bfe8a1, 0xa81a664b, 0xc24b8b70, 0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070,
      0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a, 0x5b9cca4f, 0x682e6ff3,
      0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208, 0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2,
      0xca273ece, 0xd186b8c7, 0xeada7dd6, 0xf57d4f7f, 0x06f067aa, 0x0a637dc5, 0x113f9804, 0x1b710b35,
      0x28db77f5, 0x32caab7b, 0x3c9ebe0a, 0x431d67c4, 0x4cc5d4be, 0x597f299c, 0x5fcb6fab, 0x6c44198c
    ]);
    const SHA512_KL = new Int32Array([
      0xd728ae22, 0x23ef65cd, 0xec4d3b2f, 0x8189dbbc, 0xf348b538, 0xb605d019, 0xaf194f9b, 0xda6d8118,
      0xa3030242, 0x45706fbe, 0x4ee4b28c, 0xd5ffb4e2, 0xf27b896f, 0x3b1696b1, 0x25c71235, 0xcf692694,
      0x9ef14ad2, 0x384f25e3, 0x8b8cd5b5, 0x77ac9c65, 0x592b0275, 0x6ea6e483, 0xbd41fbd4, 0x831153b5,
      0xee66dfab, 0x2db43210, 0x98fb213f, 0xbeef0ee4, 0x3da88fc2, 0x930aa725, 0xe003826f, 0x0a0e6e70,
      0x46d22ffc, 0x5c26c926, 0x5ac42aed, 0x9d95b3df, 0x8baf63de, 0x3c77b2a8, 0x47edaee6, 0x1482353b,
      0x4cf10364, 0xbc423001, 0xd0f89791, 0x0654be30, 0xd6ef5218, 0x5565a910, 0x5771202a, 0x32bbd1b8,
      0xb8d2d0c8, 0x5141ab53, 0xdf8eeb99, 0xe19b48a8, 0xc5c95a63, 0xe3418acb, 0x7763e373, 0xd6b2b8a3,
      0x5defb2fc, 0x43172f60, 0xa1f0ab72, 0x1a6439ec, 0x23631e28, 0xde82bde9, 0xb2c67915, 0xe372532b,
      0xea26619c, 0x21c0c207, 0xcde0eb1e, 0xee6ed178, 0x72176fba, 0xa2c898a6, 0xbef90dae, 0x131c471b,
      0x23047d84, 0x40c72493, 0x15c9bebc, 0x9c100d4c, 0xcb3e42b6, 0xfc657e2a, 0x3ad6faec, 0x4a475817
    ]);
    const SHA512_WH = new Int32Array(80);
    const SHA512_WL = new Int32Array(80);
    const SHA512_ONE_BLK = new Uint8Array(128);
    const SHA512_ONE_DV = new DataView(SHA512_ONE_BLK.buffer);
    const INV_2POW32 = 1 / 4294967296;

    function sha512Bytes(msg) {
      const len = msg.length;
      const paddedLen = (((len + 17 + 127) >>> 7) << 7);
      let buf;
      let dv;
      if (paddedLen === 128) {
        buf = SHA512_ONE_BLK;
        buf.fill(0);
        dv = SHA512_ONE_DV;
      } else {
        buf = new Uint8Array(paddedLen);
        dv = new DataView(buf.buffer);
      }
      buf.set(msg, 0);
      buf[len] = 0x80;
      const bitLenHi = ((len * 8) * INV_2POW32) >>> 0;
      const bitLenLo = (len * 8) >>> 0;
      dv.setUint32(paddedLen - 8, bitLenHi, false);
      dv.setUint32(paddedLen - 4, bitLenLo, false);

      let h0h = 0x6a09e667 | 0, h0l = 0xf3bcc908 | 0;
      let h1h = 0xbb67ae85 | 0, h1l = 0x84caa73b | 0;
      let h2h = 0x3c6ef372 | 0, h2l = 0xfe94f82b | 0;
      let h3h = 0xa54ff53a | 0, h3l = 0x5f1d36f1 | 0;
      let h4h = 0x510e527f | 0, h4l = 0xade682d1 | 0;
      let h5h = 0x9b05688c | 0, h5l = 0x2b3e6c1f | 0;
      let h6h = 0x1f83d9ab | 0, h6l = 0xfb41bd6b | 0;
      let h7h = 0x5be0cd19 | 0, h7l = 0x137e2179 | 0;

      const Wh = SHA512_WH;
      const Wl = SHA512_WL;
      const Kh = SHA512_KH;
      const Kl = SHA512_KL;

      for (let off = 0; off < paddedLen; off += 128) {
        for (let t = 0; t < 16; t++) {
          Wh[t] = dv.getInt32(off + t * 8, false);
          Wl[t] = dv.getInt32(off + t * 8 + 4, false);
        }
        for (let t = 16; t < 80; t++) {
          const w15h = Wh[t - 15], w15l = Wl[t - 15];
          const s0h = ((w15h >>> 1) | (w15l << 31)) ^ ((w15h >>> 8) | (w15l << 24)) ^ (w15h >>> 7);
          const s0l = ((w15l >>> 1) | (w15h << 31)) ^ ((w15l >>> 8) | (w15h << 24)) ^ ((w15l >>> 7) | (w15h << 25));

          const w2h = Wh[t - 2], w2l = Wl[t - 2];
          const s1h = ((w2h >>> 19) | (w2l << 13)) ^ ((w2l >>> 29) | (w2h << 3)) ^ (w2h >>> 6);
          const s1l = ((w2l >>> 19) | (w2h << 13)) ^ ((w2h >>> 29) | (w2l << 3)) ^ ((w2l >>> 6) | (w2h << 26));

          const sumL = (Wl[t - 16] >>> 0) + (s0l >>> 0) + (Wl[t - 7] >>> 0) + (s1l >>> 0);
          Wl[t] = sumL | 0;
          Wh[t] = (Wh[t - 16] + s0h + Wh[t - 7] + s1h + ((sumL * INV_2POW32) | 0)) | 0;
        }

        let ah = h0h, al = h0l;
        let bh = h1h, bl = h1l;
        let ch = h2h, cl = h2l;
        let dh = h3h, dl = h3l;
        let eh = h4h, el = h4l;
        let fh = h5h, fl = h5l;
        let gh = h6h, gl = h6l;
        let hh = h7h, hl = h7l;

        for (let t = 0; t < 80; t++) {
          const S1h = ((eh >>> 14) | (el << 18)) ^ ((eh >>> 18) | (el << 14)) ^ ((el >>> 9) | (eh << 23));
          const S1l = ((el >>> 14) | (eh << 18)) ^ ((el >>> 18) | (eh << 14)) ^ ((eh >>> 9) | (el << 23));
          const chH = (eh & fh) ^ (~eh & gh);
          const chL = (el & fl) ^ (~el & gl);

          const t1SumL = (hl >>> 0) + (S1l >>> 0) + (chL >>> 0) + (Kl[t] >>> 0) + (Wl[t] >>> 0);
          const t1l = t1SumL | 0;
          const t1h = (hh + S1h + chH + Kh[t] + Wh[t] + ((t1SumL * INV_2POW32) | 0)) | 0;

          const S0h = ((ah >>> 28) | (al << 4)) ^ ((al >>> 2) | (ah << 30)) ^ ((al >>> 7) | (ah << 25));
          const S0l = ((al >>> 28) | (ah << 4)) ^ ((ah >>> 2) | (al << 30)) ^ ((ah >>> 7) | (al << 25));
          const majH = (ah & bh) ^ (ah & ch) ^ (bh & ch);
          const majL = (al & bl) ^ (al & cl) ^ (bl & cl);

          const t2SumL = (S0l >>> 0) + (majL >>> 0);
          const t2l = t2SumL | 0;
          const t2h = (S0h + majH + (t2SumL > 0xffffffff ? 1 : 0)) | 0;

          hh = gh; hl = gl;
          gh = fh; gl = fl;
          fh = eh; fl = el;
          const eSumL = (dl >>> 0) + (t1l >>> 0);
          el = eSumL | 0;
          eh = (dh + t1h + (eSumL > 0xffffffff ? 1 : 0)) | 0;
          dh = ch; dl = cl;
          ch = bh; cl = bl;
          bh = ah; bl = al;
          const aSumL = (t1l >>> 0) + (t2l >>> 0);
          al = aSumL | 0;
          ah = (t1h + t2h + (aSumL > 0xffffffff ? 1 : 0)) | 0;
        }

        let sL;
        sL = (h0l >>> 0) + (al >>> 0); h0l = sL | 0; h0h = (h0h + ah + (sL > 0xffffffff ? 1 : 0)) | 0;
        sL = (h1l >>> 0) + (bl >>> 0); h1l = sL | 0; h1h = (h1h + bh + (sL > 0xffffffff ? 1 : 0)) | 0;
        sL = (h2l >>> 0) + (cl >>> 0); h2l = sL | 0; h2h = (h2h + ch + (sL > 0xffffffff ? 1 : 0)) | 0;
        sL = (h3l >>> 0) + (dl >>> 0); h3l = sL | 0; h3h = (h3h + dh + (sL > 0xffffffff ? 1 : 0)) | 0;
        sL = (h4l >>> 0) + (el >>> 0); h4l = sL | 0; h4h = (h4h + eh + (sL > 0xffffffff ? 1 : 0)) | 0;
        sL = (h5l >>> 0) + (fl >>> 0); h5l = sL | 0; h5h = (h5h + fh + (sL > 0xffffffff ? 1 : 0)) | 0;
        sL = (h6l >>> 0) + (gl >>> 0); h6l = sL | 0; h6h = (h6h + gh + (sL > 0xffffffff ? 1 : 0)) | 0;
        sL = (h7l >>> 0) + (hl >>> 0); h7l = sL | 0; h7h = (h7h + hh + (sL > 0xffffffff ? 1 : 0)) | 0;
      }

      const out = new Uint8Array(64);
      const outDv = new DataView(out.buffer);
      outDv.setInt32(0, h0h, false);  outDv.setInt32(4, h0l, false);
      outDv.setInt32(8, h1h, false);  outDv.setInt32(12, h1l, false);
      outDv.setInt32(16, h2h, false); outDv.setInt32(20, h2l, false);
      outDv.setInt32(24, h3h, false); outDv.setInt32(28, h3l, false);
      outDv.setInt32(32, h4h, false); outDv.setInt32(36, h4l, false);
      outDv.setInt32(40, h5h, false); outDv.setInt32(44, h5l, false);
      outDv.setInt32(48, h6h, false); outDv.setInt32(52, h6l, false);
      outDv.setInt32(56, h7h, false); outDv.setInt32(60, h7l, false);
      return out;
    }

    const SHA256_K = new Int32Array([
      0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5,
      0xd807aa98, 0x12835b01, 0x243185be, 0x550c7dc3, 0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174,
      0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f, 0x4a7484aa, 0x5cb0a9dc, 0x76f988da,
      0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967,
      0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13, 0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85,
      0xa2bfe8a1, 0xa81a664b, 0xc24b8b70, 0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070,
      0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a, 0x5b9cca4f, 0x682e6ff3,
      0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208, 0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2
    ]);
    const SHA256_W = new Int32Array(64);

    function sha256Bytes(msg) {
      const len = msg.length;
      const paddedLen = Math.ceil((len + 9) / 64) * 64;
      const buf = new Uint8Array(paddedLen);
      buf.set(msg, 0);
      buf[len] = 0x80;
      const dv = new DataView(buf.buffer);
      dv.setUint32(paddedLen - 8, Math.floor((len * 8) / 0x100000000) >>> 0, false);
      dv.setUint32(paddedLen - 4, (len * 8) >>> 0, false);

      let h0 = 0x6a09e667 | 0, h1 = 0xbb67ae85 | 0, h2 = 0x3c6ef372 | 0, h3 = 0xa54ff53a | 0;
      let h4 = 0x510e527f | 0, h5 = 0x9b05688c | 0, h6 = 0x1f83d9ab | 0, h7 = 0x5be0cd19 | 0;
      const W = SHA256_W;
      for (let off = 0; off < paddedLen; off += 64) {
        for (let t = 0; t < 16; t++) W[t] = dv.getInt32(off + t * 4, false);
        for (let t = 16; t < 64; t++) {
          const w15 = W[t - 15], w2 = W[t - 2];
          const s0 = ((w15 >>> 7) | (w15 << 25)) ^ ((w15 >>> 18) | (w15 << 14)) ^ (w15 >>> 3);
          const s1 = ((w2 >>> 17) | (w2 << 15)) ^ ((w2 >>> 19) | (w2 << 13)) ^ (w2 >>> 10);
          W[t] = (W[t - 16] + s0 + W[t - 7] + s1) | 0;
        }
        let a = h0, b = h1, c = h2, d = h3, e = h4, f = h5, g = h6, h = h7;
        for (let t = 0; t < 64; t++) {
          const S1 = ((e >>> 6) | (e << 26)) ^ ((e >>> 11) | (e << 21)) ^ ((e >>> 25) | (e << 7));
          const ch = (e & f) ^ (~e & g);
          const t1 = (h + S1 + ch + SHA256_K[t] + W[t]) | 0;
          const S0 = ((a >>> 2) | (a << 30)) ^ ((a >>> 13) | (a << 19)) ^ ((a >>> 22) | (a << 10));
          const maj = (a & b) ^ (a & c) ^ (b & c);
          const t2 = (S0 + maj) | 0;
          h = g; g = f; f = e; e = (d + t1) | 0; d = c; c = b; b = a; a = (t1 + t2) | 0;
        }
        h0 = (h0 + a) | 0; h1 = (h1 + b) | 0; h2 = (h2 + c) | 0; h3 = (h3 + d) | 0;
        h4 = (h4 + e) | 0; h5 = (h5 + f) | 0; h6 = (h6 + g) | 0; h7 = (h7 + h) | 0;
      }
      const out = new Uint8Array(32);
      const outDv = new DataView(out.buffer);
      outDv.setInt32(0, h0, false);  outDv.setInt32(4, h1, false);
      outDv.setInt32(8, h2, false);  outDv.setInt32(12, h3, false);
      outDv.setInt32(16, h4, false); outDv.setInt32(20, h5, false);
      outDv.setInt32(24, h6, false); outDv.setInt32(28, h7, false);
      return out;
    }

    function sha1Bytes(msg) {
      const len = msg.length;
      const paddedLen = Math.ceil((len + 9) / 64) * 64;
      const buf = new Uint8Array(paddedLen);
      buf.set(msg, 0);
      buf[len] = 0x80;
      const dv = new DataView(buf.buffer);
      dv.setUint32(paddedLen - 8, Math.floor((len * 8) / 0x100000000) >>> 0, false);
      dv.setUint32(paddedLen - 4, (len * 8) >>> 0, false);

      let h0 = 0x67452301 | 0, h1 = 0xefcdab89 | 0, h2 = 0x98badcfe | 0, h3 = 0x10325476 | 0, h4 = 0xc3d2e1f0 | 0;
      const W = new Int32Array(80);
      for (let off = 0; off < paddedLen; off += 64) {
        for (let t = 0; t < 16; t++) W[t] = dv.getInt32(off + t * 4, false);
        for (let t = 16; t < 80; t++) {
          const x = W[t - 3] ^ W[t - 8] ^ W[t - 14] ^ W[t - 16];
          W[t] = (x << 1) | (x >>> 31);
        }
        let a = h0, b = h1, c = h2, d = h3, e = h4;
        for (let t = 0; t < 80; t++) {
          let f, k;
          if (t < 20) { f = (b & c) | (~b & d); k = 0x5a827999; }
          else if (t < 40) { f = b ^ c ^ d; k = 0x6ed9eba1; }
          else if (t < 60) { f = (b & c) | (b & d) | (c & d); k = 0x8f1bbcdc | 0; }
          else { f = b ^ c ^ d; k = 0xca62c1d6 | 0; }
          const temp = (((a << 5) | (a >>> 27)) + f + e + k + W[t]) | 0;
          e = d; d = c; c = (b << 30) | (b >>> 2); b = a; a = temp;
        }
        h0 = (h0 + a) | 0; h1 = (h1 + b) | 0; h2 = (h2 + c) | 0; h3 = (h3 + d) | 0; h4 = (h4 + e) | 0;
      }
      const out = new Uint8Array(20);
      const outDv = new DataView(out.buffer);
      outDv.setInt32(0, h0, false); outDv.setInt32(4, h1, false); outDv.setInt32(8, h2, false);
      outDv.setInt32(12, h3, false); outDv.setInt32(16, h4, false);
      return out;
    }

    function agileHashBytes(alg, data) {
      const u = String(alg || 'SHA512').toUpperCase().replace(/-/g, '');
      if (u === 'SHA512') return sha512Bytes(data);
      if (u === 'SHA256') return sha256Bytes(data);
      if (u === 'SHA1') return sha1Bytes(data);
      throw new Error('Algoritmo hash no soportado en Excel encriptado: ' + alg);
    }

    // Tablas AES precomputadas (S-Box, InvS-Box y multiplicación en GF(2^8))
    const AES_SBOX = new Uint8Array(256);
    const AES_INV_SBOX = new Uint8Array(256);
    const AES_MUL9 = new Uint8Array(256);
    const AES_MUL11 = new Uint8Array(256);
    const AES_MUL13 = new Uint8Array(256);
    const AES_MUL14 = new Uint8Array(256);
    (function initAesTables() {
      let p = 1;
      let q = 1;
      do {
        p = (p ^ (p << 1) ^ (p & 0x80 ? 0x1b : 0)) & 0xff;
        q ^= q << 1;
        q ^= q << 2;
        q ^= q << 4;
        q ^= q & 0x80 ? 0x09 : 0;
        q &= 0xff;
        const xf = q ^ ((q << 1) | (q >>> 7)) ^ ((q << 2) | (q >>> 6)) ^ ((q << 3) | (q >>> 5)) ^ ((q << 4) | (q >>> 4)) ^ 0x63;
        AES_SBOX[p] = xf & 0xff;
      } while (p !== 1);
      AES_SBOX[0] = 0x63;
      for (let i = 0; i < 256; i++) {
        AES_INV_SBOX[AES_SBOX[i]] = i;
        const x2 = ((i << 1) ^ (i & 0x80 ? 0x1b : 0)) & 0xff;
        const x4 = ((x2 << 1) ^ (x2 & 0x80 ? 0x1b : 0)) & 0xff;
        const x8 = ((x4 << 1) ^ (x4 & 0x80 ? 0x1b : 0)) & 0xff;
        AES_MUL9[i] = x8 ^ i;
        AES_MUL11[i] = x8 ^ x2 ^ i;
        AES_MUL13[i] = x8 ^ x4 ^ i;
        AES_MUL14[i] = x8 ^ x4 ^ x2;
      }
    })();

    function expandAesKeyBytes(keyBytes) {
      const Nk = keyBytes.length >>> 2;
      const Nr = Nk + 6;
      const totalWords = 4 * (Nr + 1);
      const rk = new Uint8Array(totalWords * 4);
      rk.set(keyBytes, 0);
      let rcon = 1;
      for (let i = Nk; i < totalWords; i++) {
        let t0 = rk[(i - 1) * 4];
        let t1 = rk[(i - 1) * 4 + 1];
        let t2 = rk[(i - 1) * 4 + 2];
        let t3 = rk[(i - 1) * 4 + 3];
        if (i % Nk === 0) {
          const u0 = AES_SBOX[t1] ^ rcon;
          const u1 = AES_SBOX[t2];
          const u2 = AES_SBOX[t3];
          const u3 = AES_SBOX[t0];
          rcon = ((rcon << 1) ^ (rcon & 0x80 ? 0x1b : 0)) & 0xff;
          t0 = u0; t1 = u1; t2 = u2; t3 = u3;
        } else if (Nk === 8 && (i % 8 === 4)) {
          t0 = AES_SBOX[t0];
          t1 = AES_SBOX[t1];
          t2 = AES_SBOX[t2];
          t3 = AES_SBOX[t3];
        }
        const prevOff = (i - Nk) * 4;
        const dstOff = i * 4;
        rk[dstOff] = rk[prevOff] ^ t0;
        rk[dstOff + 1] = rk[prevOff + 1] ^ t1;
        rk[dstOff + 2] = rk[prevOff + 2] ^ t2;
        rk[dstOff + 3] = rk[prevOff + 3] ^ t3;
      }
      return { rk: rk, Nr: Nr };
    }

    function aesCbcDecryptWithExpandedKey(cipherBytes, expanded, ivBytes) {
      const rk = expanded.rk;
      const Nr = expanded.Nr;
      const len = cipherBytes.length;
      const out = new Uint8Array(len);
      const s = new Uint8Array(16);
      const b = new Uint8Array(16);
      let prev = ivBytes;
      const lastRkOff = Nr * 16;

      for (let blk = 0; blk < len; blk += 16) {
        for (let j = 0; j < 16; j++) {
          s[j] = cipherBytes[blk + j] ^ rk[lastRkOff + j];
        }

        for (let round = Nr - 1; round >= 1; round--) {
          const rOff = round * 16;
          b[0] = AES_INV_SBOX[s[0]] ^ rk[rOff];
          b[4] = AES_INV_SBOX[s[4]] ^ rk[rOff + 4];
          b[8] = AES_INV_SBOX[s[8]] ^ rk[rOff + 8];
          b[12] = AES_INV_SBOX[s[12]] ^ rk[rOff + 12];

          b[1] = AES_INV_SBOX[s[13]] ^ rk[rOff + 1];
          b[5] = AES_INV_SBOX[s[1]] ^ rk[rOff + 5];
          b[9] = AES_INV_SBOX[s[5]] ^ rk[rOff + 9];
          b[13] = AES_INV_SBOX[s[9]] ^ rk[rOff + 13];

          b[2] = AES_INV_SBOX[s[10]] ^ rk[rOff + 2];
          b[6] = AES_INV_SBOX[s[14]] ^ rk[rOff + 6];
          b[10] = AES_INV_SBOX[s[2]] ^ rk[rOff + 10];
          b[14] = AES_INV_SBOX[s[6]] ^ rk[rOff + 14];

          b[3] = AES_INV_SBOX[s[7]] ^ rk[rOff + 3];
          b[7] = AES_INV_SBOX[s[11]] ^ rk[rOff + 7];
          b[11] = AES_INV_SBOX[s[15]] ^ rk[rOff + 11];
          b[15] = AES_INV_SBOX[s[3]] ^ rk[rOff + 15];

          for (let c = 0; c < 16; c += 4) {
            const a0 = b[c], a1 = b[c + 1], a2 = b[c + 2], a3 = b[c + 3];
            s[c] = AES_MUL14[a0] ^ AES_MUL11[a1] ^ AES_MUL13[a2] ^ AES_MUL9[a3];
            s[c + 1] = AES_MUL9[a0] ^ AES_MUL14[a1] ^ AES_MUL11[a2] ^ AES_MUL13[a3];
            s[c + 2] = AES_MUL13[a0] ^ AES_MUL9[a1] ^ AES_MUL14[a2] ^ AES_MUL11[a3];
            s[c + 3] = AES_MUL11[a0] ^ AES_MUL13[a1] ^ AES_MUL9[a2] ^ AES_MUL14[a3];
          }
        }

        out[blk] = AES_INV_SBOX[s[0]] ^ rk[0] ^ prev[0];
        out[blk + 4] = AES_INV_SBOX[s[4]] ^ rk[4] ^ prev[4];
        out[blk + 8] = AES_INV_SBOX[s[8]] ^ rk[8] ^ prev[8];
        out[blk + 12] = AES_INV_SBOX[s[12]] ^ rk[12] ^ prev[12];

        out[blk + 1] = AES_INV_SBOX[s[13]] ^ rk[1] ^ prev[1];
        out[blk + 5] = AES_INV_SBOX[s[1]] ^ rk[5] ^ prev[5];
        out[blk + 9] = AES_INV_SBOX[s[5]] ^ rk[9] ^ prev[9];
        out[blk + 13] = AES_INV_SBOX[s[9]] ^ rk[13] ^ prev[13];

        out[blk + 2] = AES_INV_SBOX[s[10]] ^ rk[2] ^ prev[2];
        out[blk + 6] = AES_INV_SBOX[s[14]] ^ rk[6] ^ prev[6];
        out[blk + 10] = AES_INV_SBOX[s[2]] ^ rk[10] ^ prev[10];
        out[blk + 14] = AES_INV_SBOX[s[6]] ^ rk[14] ^ prev[14];

        out[blk + 3] = AES_INV_SBOX[s[7]] ^ rk[3] ^ prev[3];
        out[blk + 7] = AES_INV_SBOX[s[11]] ^ rk[7] ^ prev[7];
        out[blk + 11] = AES_INV_SBOX[s[15]] ^ rk[11] ^ prev[11];
        out[blk + 15] = AES_INV_SBOX[s[3]] ^ rk[15] ^ prev[15];

        prev = cipherBytes.subarray(blk, blk + 16);
      }
      return out;
    }

    function aesCbcDecryptNoPad(cipherBytes, keyBytes, ivBytes) {
      return aesCbcDecryptWithExpandedKey(cipherBytes, expandAesKeyBytes(keyBytes), ivBytes);
    }

    function base64ToUint8(b64) {
      const bin = atob(String(b64 || '').trim());
      const out = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
      return out;
    }

    function utf16LeBytes(str) {
      const s = String(str || '');
      const out = new Uint8Array(s.length * 2);
      for (let i = 0; i < s.length; i++) {
        const code = s.charCodeAt(i);
        out[i * 2] = code & 0xff;
        out[i * 2 + 1] = (code >>> 8) & 0xff;
      }
      return out;
    }

    function concatUint8(a, b) {
      const out = new Uint8Array(a.length + b.length);
      out.set(a, 0);
      out.set(b, a.length);
      return out;
    }

    function fitKeyBytes(bytes, len, padByte) {
      if (bytes.length === len) return bytes;
      if (bytes.length > len) return bytes.subarray(0, len);
      const out = new Uint8Array(len);
      out.fill(padByte !== undefined ? padByte : 0x36);
      out.set(bytes, 0);
      return out;
    }

    function parseOle2CompoundStreams(fileBytes) {
      const dv = new DataView(fileBytes.buffer, fileBytes.byteOffset, fileBytes.byteLength);
      const sectorShift = dv.getUint16(0x1e, true);
      const miniSectorShift = dv.getUint16(0x20, true);
      const sectorSize = 1 << sectorShift;
      const miniSectorSize = 1 << miniSectorShift;
      const numFatSectors = dv.getUint32(0x2c, true);
      const firstDirSector = dv.getUint32(0x30, true);
      const miniStreamCutoff = dv.getUint32(0x38, true);
      const firstMiniFatSector = dv.getUint32(0x3c, true);
      const numMiniFatSectors = dv.getUint32(0x40, true);
      const firstDifatSector = dv.getUint32(0x44, true);
      const numDifatSectors = dv.getUint32(0x48, true);

      function sectorOffset(sec) {
        return (sec + 1) * sectorSize;
      }

      const fatSectors = [];
      for (let i = 0; i < 109 && fatSectors.length < numFatSectors; i++) {
        const s = dv.getUint32(0x4c + i * 4, true);
        if (s < 0xfffffffa) fatSectors.push(s);
      }
      let difatSec = firstDifatSector;
      for (let d = 0; d < numDifatSectors && difatSec < 0xfffffffa; d++) {
        const off = sectorOffset(difatSec);
        const entriesPerDifat = (sectorSize >>> 2) - 1;
        for (let i = 0; i < entriesPerDifat && fatSectors.length < numFatSectors; i++) {
          const s = dv.getUint32(off + i * 4, true);
          if (s < 0xfffffffa) fatSectors.push(s);
        }
        difatSec = dv.getUint32(off + sectorSize - 4, true);
      }

      const fat = new Uint32Array(fatSectors.length * (sectorSize >>> 2));
      let fatIdx = 0;
      for (let f = 0; f < fatSectors.length; f++) {
        const off = sectorOffset(fatSectors[f]);
        for (let i = 0; i < (sectorSize >>> 2); i++) {
          fat[fatIdx++] = dv.getUint32(off + i * 4, true);
        }
      }

      function readChain(startSec, maxSize) {
        const secList = [];
        let sec = startSec;
        const seen = new Set();
        while (sec < 0xfffffffa && !seen.has(sec) && sec < fat.length) {
          seen.add(sec);
          secList.push(sec);
          sec = fat[sec];
        }
        const total = secList.length * sectorSize;
        const outLen = maxSize !== undefined ? Math.min(total, maxSize) : total;
        const out = new Uint8Array(outLen);
        let written = 0;
        for (let i = 0; i < secList.length && written < outLen; i++) {
          const off = sectorOffset(secList[i]);
          const take = Math.min(sectorSize, outLen - written);
          out.set(fileBytes.subarray(off, off + take), written);
          written += take;
        }
        return out;
      }

      const dirBytes = readChain(firstDirSector);
      const dirDv = new DataView(dirBytes.buffer, dirBytes.byteOffset, dirBytes.byteLength);
      const entries = [];
      for (let off = 0; off + 128 <= dirBytes.length; off += 128) {
        const nameLen = dirDv.getUint16(off + 64, true);
        const objType = dirDv.getUint8(off + 66);
        if (objType === 0 || nameLen < 2) continue;
        let name = '';
        for (let p = 0; p < nameLen - 2; p += 2) {
          name += String.fromCharCode(dirDv.getUint16(off + p, true));
        }
        const startSec = dirDv.getUint32(off + 116, true);
        const sizeLo = dirDv.getUint32(off + 120, true);
        const sizeHi = sectorShift === 9 ? 0 : dirDv.getUint32(off + 124, true);
        const size = sizeHi * 0x100000000 + sizeLo;
        entries.push({ name: name, objType: objType, startSec: startSec, size: size });
      }

      let rootEntry = null;
      for (let i = 0; i < entries.length; i++) {
        if (entries[i].objType === 5) { rootEntry = entries[i]; break; }
      }
      const miniStream = (rootEntry && rootEntry.startSec < 0xfffffffa)
        ? readChain(rootEntry.startSec)
        : new Uint8Array(0);
      const miniFatBytes = (numMiniFatSectors > 0 && firstMiniFatSector < 0xfffffffa)
        ? readChain(firstMiniFatSector)
        : new Uint8Array(0);
      const miniFatDv = new DataView(miniFatBytes.buffer, miniFatBytes.byteOffset, miniFatBytes.byteLength);
      const miniFat = new Uint32Array(miniFatBytes.length >>> 2);
      for (let i = 0; i < miniFat.length; i++) {
        miniFat[i] = miniFatDv.getUint32(i * 4, true);
      }

      function readMiniChain(startSec, size) {
        const out = new Uint8Array(size);
        let written = 0;
        let sec = startSec;
        const seen = new Set();
        while (sec < 0xfffffffa && !seen.has(sec) && sec < miniFat.length && written < size) {
          seen.add(sec);
          const off = sec * miniSectorSize;
          const take = Math.min(miniSectorSize, size - written);
          out.set(miniStream.subarray(off, off + take), written);
          written += take;
          sec = miniFat[sec];
        }
        return out;
      }

      const streams = {};
      for (let i = 0; i < entries.length; i++) {
        const e = entries[i];
        if (e.objType === 2) {
          streams[e.name] = e.size < miniStreamCutoff
            ? readMiniChain(e.startSec, e.size)
            : readChain(e.startSec, e.size);
        }
      }
      return streams;
    }

    function parseXmlAttributesMap(tagText) {
      const attrs = {};
      const re = /([A-Za-z0-9_:-]+)\s*=\s*"([^"]*)"/g;
      let m;
      while ((m = re.exec(tagText)) !== null) {
        const key = m[1].indexOf(':') !== -1 ? m[1].split(':').pop() : m[1];
        attrs[key] = m[2];
      }
      return attrs;
    }

    function tryDecryptAgileStreams(encInfo, encPkg, password) {
      const dec = new TextDecoder('utf-8');
      const xml = dec.decode(encInfo.subarray(8)).replace(/\0+$/, '');
      const kdMatch = xml.match(/<(?:\w+:)?keyData\b[^>]*>/);
      const ekMatch = xml.match(/<(?:\w+:)?encryptedKey\b[^>]*>/);
      if (!kdMatch || !ekMatch) {
        throw new Error('No se pudo leer la cabecera XML de encriptación del archivo Excel.');
      }
      const kd = parseXmlAttributesMap(kdMatch[0]);
      const ek = parseXmlAttributesMap(ekMatch[0]);

      const ekHashAlg = ek.hashAlgorithm || 'SHA512';
      const kdHashAlg = kd.hashAlgorithm || 'SHA512';
      const spinCount = parseInt(ek.spinCount, 10) || 100000;
      const ekSalt = base64ToUint8(ek.saltValue);
      const ekKeyBytes = (parseInt(ek.keyBits, 10) || 256) >>> 3;
      const ekBlockSize = parseInt(ek.blockSize, 10) || 16;

      const pwBytes = utf16LeBytes(password);
      let h = agileHashBytes(ekHashAlg, concatUint8(ekSalt, pwBytes));
      const iterWork = new Uint8Array(4 + h.length);
      const iterDv = new DataView(iterWork.buffer);
      for (let i = 0; i < spinCount; i++) {
        iterDv.setUint32(0, i, true);
        iterWork.set(h, 4);
        h = agileHashBytes(ekHashAlg, iterWork);
      }

      function deriveAgileKey(blockKeyArr) {
        const blk = new Uint8Array(blockKeyArr);
        const hf = agileHashBytes(ekHashAlg, concatUint8(h, blk));
        return fitKeyBytes(hf, ekKeyBytes, 0x36);
      }

      const ekIv = fitKeyBytes(ekSalt, ekBlockSize, 0x36);
      const kVerIn = deriveAgileKey([0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79]);
      const kVerVal = deriveAgileKey([0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e]);
      const verIn = aesCbcDecryptNoPad(base64ToUint8(ek.encryptedVerifierHashInput), kVerIn, ekIv);
      const verVal = aesCbcDecryptNoPad(base64ToUint8(ek.encryptedVerifierHashValue), kVerVal, ekIv);
      const actualHash = agileHashBytes(ekHashAlg, verIn.subarray(0, ekSalt.length));

      for (let i = 0; i < actualHash.length; i++) {
        if (actualHash[i] !== verVal[i]) {
          return null; // Contraseña incorrecta
        }
      }

      const kKeyVal = deriveAgileKey([0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6]);
      const kdKeyBytes = (parseInt(kd.keyBits, 10) || 256) >>> 3;
      const packageKey = aesCbcDecryptNoPad(base64ToUint8(ek.encryptedKeyValue), kKeyVal, ekIv).subarray(0, kdKeyBytes);
      const expandedPkgKey = expandAesKeyBytes(packageKey);

      const pkgDv = new DataView(encPkg.buffer, encPkg.byteOffset, encPkg.byteLength);
      const totalSize = pkgDv.getUint32(4, true) * 0x100000000 + pkgDv.getUint32(0, true);
      const kdSalt = base64ToUint8(kd.saltValue);
      const kdBlockSize = parseInt(kd.blockSize, 10) || 16;

      const outZip = new Uint8Array(totalSize);
      const segIvInput = new Uint8Array(kdSalt.length + 4);
      segIvInput.set(kdSalt, 0);
      const segIvDv = new DataView(segIvInput.buffer);

      let offset = 8;
      let segIndex = 0;
      let outWritten = 0;
      while (offset < encPkg.length && outWritten < totalSize) {
        let seg = encPkg.subarray(offset, Math.min(encPkg.length, offset + 4096));
        if (seg.length % kdBlockSize !== 0) {
          const padded = new Uint8Array(Math.ceil(seg.length / kdBlockSize) * kdBlockSize);
          padded.set(seg, 0);
          seg = padded;
        }
        segIvDv.setUint32(kdSalt.length, segIndex, true);
        const segIv = fitKeyBytes(agileHashBytes(kdHashAlg, segIvInput), kdBlockSize, 0x36);
        const decSeg = aesCbcDecryptWithExpandedKey(seg, expandedPkgKey, segIv);
        const take = Math.min(decSeg.length, totalSize - outWritten);
        outZip.set(decSeg.subarray(0, take), outWritten);
        outWritten += take;
        offset += 4096;
        segIndex++;
      }

      return outZip;
    }

    function decryptExcelBufferIfNeeded(arrayBuffer, defaultPassword) {
      const fileBytes = arrayBuffer instanceof Uint8Array ? arrayBuffer : new Uint8Array(arrayBuffer);
      if (fileBytes.length < 16) {
        throw new Error('El archivo seleccionado está vacío o incompleto.');
      }

      // Si comienza con firma PKZIP (PK\x03\x04), el archivo .xlsx no tiene contraseña
      if (fileBytes[0] === 0x50 && fileBytes[1] === 0x4b && fileBytes[2] === 0x03 && fileBytes[3] === 0x04) {
        return fileBytes;
      }

      // Verificar firma OLE2 Compound File (D0 CF 11 E0 A1 B1 1A E1) de Excel encriptado
      if (
        fileBytes[0] === 0xd0 && fileBytes[1] === 0xcf && fileBytes[2] === 0x11 && fileBytes[3] === 0xe0 &&
        fileBytes[4] === 0xa1 && fileBytes[5] === 0xb1 && fileBytes[6] === 0x1a && fileBytes[7] === 0xe1
      ) {
        const streams = parseOle2CompoundStreams(fileBytes);
        const encInfo = streams.EncryptionInfo;
        const encPkg = streams.EncryptedPackage;
        if (!encInfo || !encPkg) {
          throw new Error('El archivo tiene formato antiguo (.xls) o no contiene un paquete .xlsx encriptado válido.');
        }
        const infoDv = new DataView(encInfo.buffer, encInfo.byteOffset, encInfo.byteLength);
        const vMajor = infoDv.getUint16(0, true);
        const vMinor = infoDv.getUint16(2, true);
        if (vMajor !== 4 || vMinor !== 4) {
          throw new Error('Versión de encriptación de Office no compatible (' + vMajor + '.' + vMinor + '). Guarda el archivo con Excel moderno (.xlsx).');
        }

        // 1. Intentar automáticamente con la contraseña configurada (RENOVACION)
        const autoPw = defaultPassword || MEP_DEFAULT_EXCEL_PASSWORD;
        let decrypted = tryDecryptAgileStreams(encInfo, encPkg, autoPw);
        if (decrypted) return decrypted;

        // 2. Si tuviera una contraseña diferente a RENOVACION, solicitarla al usuario
        if (typeof window !== 'undefined' && typeof window.prompt === 'function') {
          const customPw = window.prompt(
            'La contraseña predeterminada (' + autoPw + ') no coincidió con este archivo Excel.\nIngresa la contraseña del archivo:'
          );
          if (customPw !== null && customPw !== '') {
            decrypted = tryDecryptAgileStreams(encInfo, encPkg, customPw);
            if (decrypted) return decrypted;
          }
        }
        throw new Error('Contraseña incorrecta para desencriptar el archivo Excel.');
      }

      throw new Error('El archivo seleccionado no es un libro Excel (.xlsx) válido.');
    }

    async function inflateZipEntryToUtf8(method, compData) {
      const dec = new TextDecoder('utf-8');
      if (method === 0) {
        return dec.decode(compData);
      }
      if (method !== 8) {
        throw new Error('Método de compresión ZIP no soportado (' + method + ').');
      }
      if (typeof window !== 'undefined' && typeof window.__inflateRawSync === 'function') {
        return dec.decode(window.__inflateRawSync(compData));
      }
      if (typeof DecompressionStream !== 'undefined') {
        const ds = new DecompressionStream('deflate-raw');
        const writer = ds.writable.getWriter();
        writer.write(compData);
        writer.close();
        const ab = await new Response(ds.readable).arrayBuffer();
        return dec.decode(ab);
      }
      throw new Error('Este navegador no soporta DecompressionStream para descomprimir archivos .xlsx.');
    }

    function indexZipCentralDirectory(zipBytes) {
      const dv = new DataView(zipBytes.buffer, zipBytes.byteOffset, zipBytes.byteLength);
      let eocdOff = -1;
      for (let i = zipBytes.length - 22; i >= Math.max(0, zipBytes.length - 65558); i--) {
        if (dv.getUint32(i, true) === 0x06054b50) {
          eocdOff = i;
          break;
        }
      }
      if (eocdOff === -1) {
        throw new Error('No se pudo leer el directorio ZIP del archivo Excel desencriptado.');
      }
      const cdCount = dv.getUint16(eocdOff + 10, true);
      const cdOffset = dv.getUint32(eocdOff + 16, true);
      const dec = new TextDecoder('utf-8');
      const entries = {};
      let pos = cdOffset;
      for (let i = 0; i < cdCount && pos + 46 <= zipBytes.length; i++) {
        if (dv.getUint32(pos, true) !== 0x02014b50) break;
        const method = dv.getUint16(pos + 10, true);
        const compSize = dv.getUint32(pos + 20, true);
        const nameLen = dv.getUint16(pos + 28, true);
        const extraLen = dv.getUint16(pos + 30, true);
        const commentLen = dv.getUint16(pos + 32, true);
        const localHeaderOff = dv.getUint32(pos + 42, true);
        const name = dec.decode(zipBytes.subarray(pos + 46, pos + 46 + nameLen));
        const lhNameLen = dv.getUint16(localHeaderOff + 26, true);
        const lhExtraLen = dv.getUint16(localHeaderOff + 28, true);
        const dataStart = localHeaderOff + 30 + lhNameLen + lhExtraLen;
        entries[name] = {
          method: method,
          data: zipBytes.subarray(dataStart, dataStart + compSize)
        };
        pos += 46 + nameLen + extraLen + commentLen;
      }
      return entries;
    }

    function decodeMepXmlEntities(s) {
      return String(s || '')
        .replace(/&lt;/g, '<')
        .replace(/&gt;/g, '>')
        .replace(/&quot;/g, '"')
        .replace(/&apos;/g, "'")
        .replace(/&amp;/g, '&')
        .replace(/&#x([0-9A-Fa-f]+);/g, function (_, h) { return String.fromCodePoint(parseInt(h, 16)); })
        .replace(/&#(\d+);/g, function (_, d) { return String.fromCodePoint(parseInt(d, 10)); });
    }

    function cleanMepCellStr(val) {
      if (val === null || val === undefined) return '';
      return String(val).replace(/\s+/g, ' ').trim();
    }

    function normalizeMepProviderClient(raw) {
      const u = cleanMepCellStr(raw).toUpperCase();
      if (!u) return '';
      if (u.indexOf('LA INDUSTRIA') !== -1) return 'LA INDUSTRIAL';
      if (u.indexOf('SIDELCA') !== -1) return 'SIDELCA';
      if (u.indexOf('TEICA') !== -1) return 'TEICA';
      if (u.indexOf('MACHINERY CARE') !== -1) return 'MACHINERY CARE';
      if (u.indexOf('ACOSERVICES') !== -1) return 'ACOSERVICES';
      if (u.indexOf('SOLUCIONES DE EMBOBINADO') !== -1) return 'SOLUCIONES DE EMBOBINADOS';
      if (u.indexOf('ELECTROTECNISOL') !== -1) return 'ELECTROTECNISOL';
      if (u.indexOf('TOSELLO') !== -1) return 'TOSELLO';
      if (u.indexOf('MANTENIMIENTO MG') !== -1 || u.indexOf('MTTO MG') !== -1) return 'MANTENIMIENTO MG 2015';
      if (u.indexOf('GONZALEZ') !== -1) return 'MTTO GONZALEZ';
      return u;
    }

    function parseMepExcelDateVal(val) {
      if (typeof val === 'number' && val > 25000 && val < 70000) {
        return new Date(Math.floor(val - 25569) * 86400 * 1000).toISOString().slice(0, 10);
      }
      if (typeof val === 'string') {
        const s = val.trim();
        if (/^\d{5}(?:\.\d+)?$/.test(s)) {
          const numSerial = Number(s);
          if (numSerial > 25000 && numSerial < 70000) {
            return new Date(Math.floor(numSerial - 25569) * 86400 * 1000).toISOString().slice(0, 10);
          }
        }
        const isoM = /^(\d{4})-(\d{2})-(\d{2})/.exec(s);
        if (isoM) return isoM[1] + '-' + isoM[2] + '-' + isoM[3];
        const dmyM = /^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})$/.exec(s);
        if (dmyM) {
          let yr = dmyM[3];
          if (yr.length === 2) yr = '20' + yr;
          return yr + '-' + dmyM[2].padStart(2, '0') + '-' + dmyM[1].padStart(2, '0');
        }
      }
      return '';
    }

    function normalizeSheetNameLookup(name) {
      return String(name || '')
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '')
        .replace(/\s+/g, ' ')
        .trim()
        .toUpperCase();
    }

    function extractMepSheetRecordsFromXml(sheetXml, sharedStrings, ciclo) {
      const out = [];
      const rowRe = /<row\b([^>]*)>([\s\S]*?)<\/row>/g;
      let rMatch;
      let seq = 1;
      while ((rMatch = rowRe.exec(sheetXml)) !== null) {
        const rnMatch = rMatch[1].match(/\br="(\d+)"/);
        const rn = parseInt(rnMatch ? rnMatch[1] : '0', 10);
        if (rn < 11) continue;

        const cells = {};
        const cellRe = /<c\b([^/>]*)(?:\/>|>([\s\S]*?)<\/c>)/g;
        let cm;
        while ((cm = cellRe.exec(rMatch[2])) !== null) {
          const colM = cm[1].match(/\br="([A-Z]+)\d+"/);
          if (!colM) continue;
          const col = colM[1];
          const tM = cm[1].match(/\bt="([^"]+)"/);
          const t = tM ? tM[1] : '';
          const body = cm[2] || '';
          const vM = body.match(/<v>([\s\S]*?)<\/v>/);
          const isM = body.match(/<is>([\s\S]*?)<\/is>/);
          if (t === 's' && vM) {
            cells[col] = sharedStrings[parseInt(vM[1], 10)] || '';
          } else if (t === 'inlineStr' && isM) {
            const tParts = [];
            const tRe = /<t\b[^>]*>([\s\S]*?)<\/t>/g;
            let tm;
            while ((tm = tRe.exec(isM[1])) !== null) tParts.push(decodeMepXmlEntities(tm[1]));
            cells[col] = tParts.join('');
          } else if (vM) {
            const num = Number(vM[1]);
            cells[col] = isNaN(num) ? decodeMepXmlEntities(vM[1]) : num;
          }
        }

        if (!cells.A && !cells.B && !cells.C && !cells.D) continue;

        const ingresoDanado = parseMepExcelDateVal(cells.A);
        const material = cleanMepCellStr(cells.B);
        const serie = cleanMepCellStr(cells.C);
        const ordenPm04 = cleanMepCellStr(cells.D);
        const statusOrden = cleanMepCellStr(cells.E).toUpperCase() || 'LIBRE';
        const proveedor = normalizeMepProviderClient(cells.F);
        const notaEnvio = cleanMepCellStr(cells.G);
        const fechaDespacho = cells.H && cells.H !== 0 ? parseMepExcelDateVal(cells.H) : '';
        const plazoEntrega = cleanMepCellStr(cells.I);
        const fechaIngresoReparado = cells.K && cells.K !== 0 ? parseMepExcelDateVal(cells.K) : '';
        const factura = cleanMepCellStr(cells.L);
        const observacion = cleanMepCellStr(cells.M);
        const causa = cleanMepCellStr(cells.N);

        if (!material && !serie && !ordenPm04 && !ingresoDanado) continue;

        let diasReparacion = null;
        if (fechaDespacho && fechaIngresoReparado) {
          const msH = Date.parse(fechaDespacho + 'T00:00:00Z');
          const msK = Date.parse(fechaIngresoReparado + 'T00:00:00Z');
          if (!isNaN(msH) && !isNaN(msK)) {
            diasReparacion = Math.round((msK - msH) / 86400000);
          }
        }

        out.push({
          id: 'mep-' + ciclo + '-' + rn,
          excelRow: rn,
          index: seq++,
          ciclo: ciclo,
          motorKey: material + '::' + serie,
          ingresoDanado: ingresoDanado,
          material: material,
          serie: serie,
          ordenPm04: ordenPm04,
          statusOrden: statusOrden,
          proveedor: proveedor,
          notaEnvio: notaEnvio,
          fechaDespacho: fechaDespacho,
          plazoEntrega: plazoEntrega,
          diasReparacion: diasReparacion,
          fechaIngresoReparado: fechaIngresoReparado,
          factura: factura,
          observacion: observacion,
          causa: causa,
          tipo: classifyVisitTypeClient({ causa: causa, observacion: observacion })
        });
      }
      return out;
    }

    async function parseMepDataFromXlsxZipBytes(zipBytes, fileName) {
      const zipIndex = indexZipCentralDirectory(zipBytes);
      if (!zipIndex['xl/workbook.xml'] || !zipIndex['xl/_rels/workbook.xml.rels']) {
        throw new Error('El archivo Excel no contiene una estructura de hojas válida.');
      }

      const wbXml = await inflateZipEntryToUtf8(zipIndex['xl/workbook.xml'].method, zipIndex['xl/workbook.xml'].data);
      const relsXml = await inflateZipEntryToUtf8(zipIndex['xl/_rels/workbook.xml.rels'].method, zipIndex['xl/_rels/workbook.xml.rels'].data);

      const relMap = {};
      const relRe = /<Relationship\b[^>]*>/g;
      let rm;
      while ((rm = relRe.exec(relsXml)) !== null) {
        const idM = rm[0].match(/\bId="([^"]+)"/);
        const targetM = rm[0].match(/\bTarget="([^"]+)"/);
        if (idM && targetM) {
          relMap[idM[1]] = targetM[1].replace(/^\//, '');
        }
      }

      const sheets = [];
      const shRe = /<sheet\b[^>]*>/g;
      let sm;
      while ((sm = shRe.exec(wbXml)) !== null) {
        const nameM = sm[0].match(/\bname="([^"]+)"/);
        const rIdM = sm[0].match(/\b(?:r:id|id)="([^"]+)"/i);
        if (!nameM || !rIdM) continue;
        const name = decodeMepXmlEntities(nameM[1]);
        let target = relMap[rIdM[1]] || '';
        if (!target) continue;
        if (target.indexOf('xl/') !== 0) target = 'xl/' + target.replace(/^\.\//, '');
        sheets.push({ name: name, normName: normalizeSheetNameLookup(name), path: target });
      }

      const sheet2526 = sheets.find(function (s) {
        return s.normName === 'GESTION RENOVACION MEP 25-26' || s.normName === 'GESTION MEP 25-26';
      });
      const sheet2627 = sheets.find(function (s) {
        return s.normName === 'GESTION RENOVACION MEP 26-27' || s.normName === 'GESTION MEP 26-27';
      });

      if (!sheet2526 && !sheet2627) {
        throw new Error('No se encontraron las pestañas GESTION RENOVACION MEP 25-26 ni GESTION RENOVACION MEP 26-27 en el Excel seleccionado.');
      }

      const sharedStrings = [];
      if (zipIndex['xl/sharedStrings.xml']) {
        const ssXml = await inflateZipEntryToUtf8(zipIndex['xl/sharedStrings.xml'].method, zipIndex['xl/sharedStrings.xml'].data);
        const siRe = /<si\b[^>]*>([\s\S]*?)<\/si>/g;
        let sim;
        while ((sim = siRe.exec(ssXml)) !== null) {
          const tParts = [];
          const tRe = /<t\b[^>]*>([\s\S]*?)<\/t>/g;
          let tm;
          while ((tm = tRe.exec(sim[1])) !== null) tParts.push(decodeMepXmlEntities(tm[1]));
          sharedStrings.push(tParts.join(''));
        }
      }

      let records2526 = [];
      if (sheet2526 && zipIndex[sheet2526.path]) {
        const xml25 = await inflateZipEntryToUtf8(zipIndex[sheet2526.path].method, zipIndex[sheet2526.path].data);
        records2526 = extractMepSheetRecordsFromXml(xml25, sharedStrings, '25-26');
      }
      let records2627 = [];
      if (sheet2627 && zipIndex[sheet2627.path]) {
        const xml26 = await inflateZipEntryToUtf8(zipIndex[sheet2627.path].method, zipIndex[sheet2627.path].data);
        records2627 = extractMepSheetRecordsFromXml(xml26, sharedStrings, '26-27');
      }

      const records = records2627.concat(records2526);
      const rawEventsByMotor = {};
      const in2627Set = new Set();
      const in2526Set = new Set();
      const combinedChrono = records2526.concat(records2627);

      for (let i = 0; i < combinedChrono.length; i++) {
        const rec = combinedChrono[i];
        if (!rec.material || !rec.serie || !/^\d+$/.test(rec.material) || !/^\d+$/.test(rec.serie)) continue;
        if (rec.ciclo === '26-27') in2627Set.add(rec.motorKey);
        if (rec.ciclo === '25-26') in2526Set.add(rec.motorKey);
        if (!rawEventsByMotor[rec.motorKey]) rawEventsByMotor[rec.motorKey] = [];
        rawEventsByMotor[rec.motorKey].push({
          ciclo: rec.ciclo,
          ordenPm04: rec.ordenPm04,
          statusOrden: rec.statusOrden,
          proveedor: rec.proveedor,
          ingresoDanado: rec.ingresoDanado,
          fechaDespacho: rec.fechaDespacho,
          fechaIngresoReparado: rec.fechaIngresoReparado,
          diasReparacion: rec.diasReparacion,
          observacion: rec.observacion,
          causa: rec.causa,
          tipo: rec.tipo,
          isCurrent2627: rec.ciclo === '26-27'
        });
      }

      const motorHistories = {};
      const mKeys = Object.keys(rawEventsByMotor);
      for (let k = 0; k < mKeys.length; k++) {
        const mKey = mKeys[k];
        const rawList = rawEventsByMotor[mKey];
        const parts = mKey.split('::');
        const material = parts[0];
        const serie = parts[1];
        const byOrder = new Map();
        let noOrd = 0;

        for (let r = 0; r < rawList.length; r++) {
          const v = rawList[r];
          const ordKey = v.ordenPm04 ? v.ordenPm04 : ('no-ord-' + v.ciclo + '-' + (noOrd++));
          if (byOrder.has(ordKey)) {
            const prev = byOrder.get(ordKey);
            const mergedCausa = v.causa || prev.causa;
            const mergedObs = v.observacion || prev.observacion;
            byOrder.set(ordKey, Object.assign({}, prev, v, {
              ingresoDanado: v.ingresoDanado || prev.ingresoDanado,
              fechaDespacho: v.fechaDespacho || prev.fechaDespacho,
              fechaIngresoReparado: v.fechaIngresoReparado || prev.fechaIngresoReparado,
              diasReparacion: (v.diasReparacion !== null && v.diasReparacion !== undefined) ? v.diasReparacion : prev.diasReparacion,
              causa: mergedCausa,
              observacion: mergedObs,
              tipo: classifyVisitTypeClient({ causa: mergedCausa, observacion: mergedObs }),
              isCurrent2627: !!(v.isCurrent2627 || prev.isCurrent2627)
            }));
          } else {
            byOrder.set(ordKey, v);
          }
        }

        const visits = Array.from(byOrder.values()).sort(function (a, b) {
          const da = a.fechaDespacho || a.ingresoDanado || a.fechaIngresoReparado || '9999-99-99';
          const db = b.fechaDespacho || b.ingresoDanado || b.fechaIngresoReparado || '9999-99-99';
          return da.localeCompare(db);
        });

        let minGapDays = null;
        let lastGapDays = null;
        let sameProviderShortRepeat = false;
        let rebobinadosCount = 0;
        let mecanicoCount = 0;
        let generalCount = 0;
        let descarteCount = 0;

        for (let i = 0; i < visits.length; i++) {
          const tp = visits[i].tipo || 'general';
          if (tp === 'rebobinado') rebobinadosCount++;
          else if (tp === 'mecanico') mecanicoCount++;
          else if (tp === 'descarte') descarteCount++;
          else generalCount++;

          if (i >= 1) {
            const prevEnd = visits[i - 1].fechaIngresoReparado || visits[i - 1].fechaDespacho || visits[i - 1].ingresoDanado;
            let currStart = visits[i].ingresoDanado || visits[i].fechaDespacho;
            if (
              visits[i].ingresoDanado &&
              visits[i].fechaDespacho &&
              (Date.parse(visits[i].fechaDespacho + 'T00:00:00Z') - Date.parse(visits[i].ingresoDanado + 'T00:00:00Z')) > 250 * 86400000
            ) {
              currStart = visits[i].fechaDespacho;
            }
            if (prevEnd && currStart) {
              const gap = Math.round((Date.parse(currStart + 'T00:00:00Z') - Date.parse(prevEnd + 'T00:00:00Z')) / 86400000);
              if (gap >= 0) {
                visits[i].daysSincePrevReturn = gap;
                visits[i].prevProvider = visits[i - 1].proveedor;
                visits[i].sameProviderRepeat = !!(visits[i].proveedor && visits[i - 1].proveedor && visits[i].proveedor === visits[i - 1].proveedor);
                lastGapDays = gap;
                if (minGapDays === null || gap < minGapDays) minGapDays = gap;
                if (visits[i].sameProviderRepeat && gap <= 180) sameProviderShortRepeat = true;
              }
            }
          }
        }

        motorHistories[mKey] = {
          motorKey: mKey,
          material: material,
          serie: serie,
          in2627: in2627Set.has(mKey),
          in2526: in2526Set.has(mKey),
          totalVisits: visits.length,
          effectiveMaintCount: rebobinadosCount + mecanicoCount + generalCount,
          rebobinadosCount: rebobinadosCount,
          mecanicoCount: mecanicoCount,
          generalCount: generalCount,
          descarteCount: descarteCount,
          firstCycle: visits[0] ? visits[0].ciclo : '26-27',
          lastCycle: visits[visits.length - 1] ? visits[visits.length - 1].ciclo : '26-27',
          minGapDays: minGapDays,
          lastGapDays: lastGapDays,
          recentMinGapDays: minGapDays,
          sameProviderShortRepeat: sameProviderShortRepeat,
          visits: visits
        };
      }

      if (Object.keys(motorHistories).length === 0) {
        throw new Error('No se encontraron registros válidos de motores en GESTION RENOVACION MEP 25-26 / 26-27.');
      }

      const now = new Date();
      const dd = String(now.getDate()).padStart(2, '0');
      const mm = String(now.getMonth() + 1).padStart(2, '0');
      const yyyy = now.getFullYear();
      const hh = String(now.getHours()).padStart(2, '0');
      const mi = String(now.getMinutes()).padStart(2, '0');

      return {
        sheetName: 'GESTION RENOVACION MEP 25-26 y 26-27',
        sourceFile: fileName || 'Reporte De Equipos Renovacion MEP.xlsx',
        updatedFromExcel: true,
        updatedAtIso: now.toISOString(),
        updatedAtLabel: dd + '/' + mm + '/' + yyyy + ' ' + hh + ':' + mi,
        maxDaysSla: (state.mepData && state.mepData.maxDaysSla) || 45,
        cyclesCovered: ['25-26', '26-27'],
        directory: (state.mepData && Array.isArray(state.mepData.directory)) ? state.mepData.directory : [],
        records: records,
        motorHistories: motorHistories
      };
    }

    function saveMepDataLocal(mepPayload) {
      try {
        localStorage.setItem(MEP_STORAGE_KEY, JSON.stringify(mepPayload));
      } catch (e) {}
    }

    function loadMepDataLocal() {
      try {
        const raw = localStorage.getItem(MEP_STORAGE_KEY);
        if (!raw) return null;
        const parsed = JSON.parse(raw);
        if (parsed && parsed.motorHistories && typeof parsed.motorHistories === 'object' && Object.keys(parsed.motorHistories).length > 0) {
          return parsed;
        }
        return null;
      } catch (e) {
        return null;
      }
    }

    function setMepUploadButtonsBusy(isBusy) {
      const topBtn = document.getElementById('uploadMepExcelBtn');
      if (topBtn) topBtn.disabled = !!isBusy;
      document.querySelectorAll('[data-trigger-mep-upload]').forEach(function (b) {
        b.disabled = !!isBusy;
      });
    }

    async function importMepExcelBuffer(arrayBuffer, fileName) {
      const zipBytes = decryptExcelBufferIfNeeded(arrayBuffer, MEP_DEFAULT_EXCEL_PASSWORD);
      const nextMepData = await parseMepDataFromXlsxZipBytes(zipBytes, fileName);
      state.mepData = nextMepData;
      mepScopedCache = { dataRef: null, todayIso: '', map: {} };

      const summaryGridEl = document.getElementById('mepSectionsSummaryGrid');
      if (summaryGridEl) summaryGridEl._cachedDataRef = null;
      const matSelectEl = document.getElementById('mepMaterialFilterSelect');
      if (matSelectEl) matSelectEl._renderedPeriod = '';
      const matDlEl = document.getElementById('mepMaterialSearchDatalist');
      if (matDlEl) matDlEl._renderedPeriod = '';
      const serDlEl = document.getElementById('mepSerieSearchDatalist');
      if (serDlEl) serDlEl._renderedKey = '';

      saveMepDataLocal(nextMepData);
      renderAll();
      return getScopedMepMotors('BOTH');
    }

    async function handleImportMepExcelFile(file) {
      if (!file) return;
      if (!/\.xlsx$/i.test(file.name)) {
        showToast('Selecciona un archivo Excel en formato .xlsx para actualizar Gestión Renovación MEP.');
        return;
      }
      setMepUploadButtonsBusy(true);
      showToast('Desencriptando (contraseña RENOVACION) y procesando archivo Excel MEP...');
      await new Promise(function (resolve) { setTimeout(resolve, 25); });
      try {
        const ab = await file.arrayBuffer();
        const stats = await importMepExcelBuffer(ab, file.name);
        showToast(
          'Gestión Renovación MEP actualizada: ' +
          stats.motorsBothCount + ' motores y ' +
          stats.visitsBothTotal + ' renovaciones (25-26: ' +
          stats.visits2526Total + ' · 26-27: ' +
          stats.visits2627Total + ').'
        );
      } catch (err) {
        showToast('No se pudo actualizar Gestión MEP: ' + (err && err.message ? err.message : err));
      } finally {
        setMepUploadButtonsBusy(false);
      }
    }

    // =========================================================================
    // LECTOR EXCEL DE GESTIÓN RENOVACIÓN MTM (GESTION MTM 25-26 y GESTION MTM 26-27)
    // =========================================================================

    function normalizeMtmProviderClient(raw) {
      const u = cleanMepCellStr(raw).toUpperCase();
      if (!u) return '';
      if (u === 'TECMETALES' || u.indexOf('TECSMETALES') !== -1) return 'TECSMETALES';
      if (u.indexOf('TALLER PRINCIPAL') !== -1) return 'TALLER PRINCIPAL';
      if (u.indexOf('ACOSERVICES') !== -1) return 'ACOSERVICES';
      if (u.indexOf('INVERMETAL') !== -1) return 'INVERMETAL';
      if (u.indexOf('SHANOG') !== -1) return 'GRUPO SHANOG';
      if (u.indexOf('CAPYEL') !== -1) return 'CAPYEL';
      if (u.indexOf('CAMPOS SUAREZ') !== -1) return 'CAMPOS SUAREZ';
      if (u.indexOf('HIDROTECNIA') !== -1) return 'HIDROTECNIA';
      if (u.indexOf('SUPPLYEQUIP') !== -1) return 'SUPPLYEQUIP';
      if (u.indexOf('TECMECANIZADA') !== -1) return 'TECMECANIZADA';
      if (u.indexOf('DINCA') !== -1) return 'DINCA';
      if (u === 'IMU') return 'IMU';
      return u;
    }

    function escapeRegExpClient(str) {
      return String(str || '').replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    }

    function cleanMtmCanonicalEquipoName(rawEq, material, serie) {
      let s = cleanMepCellStr(rawEq).replace(/^\*+\s*/, '');
      if (material && material !== 'S/M') {
        const escMat = escapeRegExpClient(material);
        s = s.replace(new RegExp('^' + escMat + '\\s+', 'i'), '');
        s = s.replace(new RegExp('\\b' + escMat + '\\b', 'g'), '');
      }
      if (serie && serie !== 'S/S') {
        const escSer = escapeRegExpClient(serie);
        s = s.replace(new RegExp('\\b' + escSer + '\\b', 'g'), '');
      }
      s = s
        .replace(/^(MNTTO|MTTO)\s+(A\s+)?/i, '')
        .replace(/\s*\(?\d+[.,]?\d*\s*(PZAS?|PIEZAS?|MTS\.?|MTRS\.?|METROS)\)?\.?\s*$/i, '')
        .replace(/\s+(PZAS?|PIEZAS?)\s*\d+\s*$/i, '')
        .replace(/\s+CANTIDAD:\s*[\d.,]+\s*(MTS|MTRS|METROS)?\s*$/i, '')
        .replace(/[.,\s]+$/, '')
        .replace(/\s{2,}/g, ' ')
        .trim();
      return s || cleanMepCellStr(rawEq) || 'EQUIPO MTM';
    }

    function extractMtmSheetRecordsFromXml(sheetXml, sharedStrings, ciclo) {
      const out = [];
      const rowRe = /<row\b([^>]*)>([\s\S]*?)<\/row>/g;
      let rMatch;
      let seq = 1;
      while ((rMatch = rowRe.exec(sheetXml)) !== null) {
        const rnMatch = rMatch[1].match(/\br="(\d+)"/);
        const rn = parseInt(rnMatch ? rnMatch[1] : '0', 10);
        if (rn < 11) continue;

        const cells = {};
        const cellRe = /<c\b([^/>]*)(?:\/>|>([\s\S]*?)<\/c>)/g;
        let cm;
        while ((cm = cellRe.exec(rMatch[2])) !== null) {
          const colM = cm[1].match(/\br="([A-Z]+)\d+"/);
          if (!colM) continue;
          const col = colM[1];
          const tM = cm[1].match(/\bt="([^"]+)"/);
          const t = tM ? tM[1] : '';
          const body = cm[2] || '';
          const vM = body.match(/<v>([\s\S]*?)<\/v>/);
          const isM = body.match(/<is>([\s\S]*?)<\/is>/);
          if (t === 's' && vM) {
            cells[col] = sharedStrings[parseInt(vM[1], 10)] || '';
          } else if (t === 'inlineStr' && isM) {
            const tParts = [];
            const tRe = /<t\b[^>]*>([\s\S]*?)<\/t>/g;
            let tm;
            while ((tm = tRe.exec(isM[1])) !== null) tParts.push(decodeMepXmlEntities(tm[1]));
            cells[col] = tParts.join('');
          } else if (vM) {
            const num = Number(vM[1]);
            cells[col] = isNaN(num) ? decodeMepXmlEntities(vM[1]) : num;
          }
        }

        const equipoRaw = cleanMepCellStr(cells.A);
        const ingresoDanado = parseMepExcelDateVal(cells.B);
        const rawMaterial = cleanMepCellStr(cells.C);
        const rawSerie = cleanMepCellStr(cells.D);
        const ordenPm04 = cleanMepCellStr(cells.E);
        const statusOrden = cleanMepCellStr(cells.F).toUpperCase() || 'LIBRE';
        const proveedor = normalizeMtmProviderClient(cells.G);
        const notaEnvio = cleanMepCellStr(cells.H);
        const fechaDespacho = cells.I && cells.I !== 0 ? parseMepExcelDateVal(cells.I) : '';
        const plazoEntrega = cleanMepCellStr(cells.J);
        const fechaIngresoReparado = cells.L && cells.L !== 0 ? parseMepExcelDateVal(cells.L) : '';
        const factura = cleanMepCellStr(cells.M);
        const observacion = cleanMepCellStr(cells.N);
        const responsable = cleanMepCellStr(cells.O);
        const pedido = cleanMepCellStr(cells.P);

        if (!equipoRaw && !rawMaterial && !rawSerie && !ordenPm04 && !ingresoDanado && !fechaDespacho) continue;

        const material = rawMaterial || 'S/M';
        const serie = rawSerie || 'S/S';
        const motorKey = material === 'S/M'
          ? ('S/M::' + cleanMtmCanonicalEquipoName(equipoRaw, material, serie))
          : (material + '::' + serie);

        let diasReparacion = null;
        const startRef = fechaDespacho || ingresoDanado;
        if (startRef && fechaIngresoReparado) {
          const msStart = Date.parse(startRef + 'T00:00:00Z');
          const msEnd = Date.parse(fechaIngresoReparado + 'T00:00:00Z');
          if (!isNaN(msStart) && !isNaN(msEnd) && msEnd >= msStart) {
            diasReparacion = Math.round((msEnd - msStart) / 86400000);
          }
        }

        out.push({
          id: 'mtm-' + ciclo + '-' + rn,
          excelRow: rn,
          index: seq++,
          ciclo: ciclo,
          motorKey: motorKey,
          equipo: equipoRaw,
          ingresoDanado: ingresoDanado,
          material: material,
          serie: serie,
          ordenPm04: ordenPm04,
          statusOrden: statusOrden,
          proveedor: proveedor,
          notaEnvio: notaEnvio,
          fechaDespacho: fechaDespacho,
          plazoEntrega: plazoEntrega,
          diasReparacion: diasReparacion,
          fechaIngresoReparado: fechaIngresoReparado,
          factura: factura,
          observacion: observacion,
          responsable: responsable,
          pedido: pedido,
          tipo: classifyMtmVisitTypeClient({ equipo: equipoRaw, observacion: observacion, proveedor: proveedor })
        });
      }
      return out;
    }

    async function parseMtmDataFromXlsxZipBytes(zipBytes, fileName) {
      const zipIndex = indexZipCentralDirectory(zipBytes);
      if (!zipIndex['xl/workbook.xml'] || !zipIndex['xl/_rels/workbook.xml.rels']) {
        throw new Error('El archivo Excel no contiene una estructura de hojas válida.');
      }

      const wbXml = await inflateZipEntryToUtf8(zipIndex['xl/workbook.xml'].method, zipIndex['xl/workbook.xml'].data);
      const relsXml = await inflateZipEntryToUtf8(zipIndex['xl/_rels/workbook.xml.rels'].method, zipIndex['xl/_rels/workbook.xml.rels'].data);

      const relMap = {};
      const relRe = /<Relationship\b[^>]*>/g;
      let rm;
      while ((rm = relRe.exec(relsXml)) !== null) {
        const idM = rm[0].match(/\bId="([^"]+)"/);
        const targetM = rm[0].match(/\bTarget="([^"]+)"/);
        if (idM && targetM) {
          relMap[idM[1]] = targetM[1].replace(/^\//, '');
        }
      }

      const sheets = [];
      const shRe = /<sheet\b[^>]*>/g;
      let sm;
      while ((sm = shRe.exec(wbXml)) !== null) {
        const nameM = sm[0].match(/\bname="([^"]+)"/);
        const rIdM = sm[0].match(/\b(?:r:id|id)="([^"]+)"/i);
        if (!nameM || !rIdM) continue;
        const name = decodeMepXmlEntities(nameM[1]);
        let target = relMap[rIdM[1]] || '';
        if (!target) continue;
        if (target.indexOf('xl/') !== 0) target = 'xl/' + target.replace(/^\.\//, '');
        sheets.push({ name: name, normName: normalizeSheetNameLookup(name), path: target });
      }

      const sheet2526 = sheets.find(function (s) {
        return s.normName === 'GESTION MTM 25-26' || s.normName === 'GESTION RENOVACION MTM 25-26';
      });
      const sheet2627 = sheets.find(function (s) {
        return s.normName === 'GESTION MTM 26-27' || s.normName === 'GESTION RENOVACION MTM 26-27';
      });

      if (!sheet2526 && !sheet2627) {
        throw new Error('No se encontraron las pestañas GESTION MTM 25-26 ni GESTION MTM 26-27 en el Excel seleccionado.');
      }

      const sharedStrings = [];
      if (zipIndex['xl/sharedStrings.xml']) {
        const ssXml = await inflateZipEntryToUtf8(zipIndex['xl/sharedStrings.xml'].method, zipIndex['xl/sharedStrings.xml'].data);
        const siRe = /<si\b[^>]*>([\s\S]*?)<\/si>/g;
        let sim;
        while ((sim = siRe.exec(ssXml)) !== null) {
          const tParts = [];
          const tRe = /<t\b[^>]*>([\s\S]*?)<\/t>/g;
          let tm;
          while ((tm = tRe.exec(sim[1])) !== null) tParts.push(decodeMepXmlEntities(tm[1]));
          sharedStrings.push(tParts.join(''));
        }
      }

      let records2526 = [];
      if (sheet2526 && zipIndex[sheet2526.path]) {
        const xml25 = await inflateZipEntryToUtf8(zipIndex[sheet2526.path].method, zipIndex[sheet2526.path].data);
        records2526 = extractMtmSheetRecordsFromXml(xml25, sharedStrings, '25-26');
      }
      let records2627 = [];
      if (sheet2627 && zipIndex[sheet2627.path]) {
        const xml26 = await inflateZipEntryToUtf8(zipIndex[sheet2627.path].method, zipIndex[sheet2627.path].data);
        records2627 = extractMtmSheetRecordsFromXml(xml26, sharedStrings, '26-27');
      }

      const records = records2627.concat(records2526);
      const rawEventsByEquip = {};
      const in2627Set = new Set();
      const in2526Set = new Set();
      const combinedChrono = records2526.concat(records2627);

      for (let i = 0; i < combinedChrono.length; i++) {
        const rec = combinedChrono[i];
        if (rec.ciclo === '26-27') in2627Set.add(rec.motorKey);
        if (rec.ciclo === '25-26') in2526Set.add(rec.motorKey);
        if (!rawEventsByEquip[rec.motorKey]) rawEventsByEquip[rec.motorKey] = [];
        rawEventsByEquip[rec.motorKey].push({
          ciclo: rec.ciclo,
          excelRow: rec.excelRow,
          equipo: rec.equipo,
          ordenPm04: rec.ordenPm04,
          statusOrden: rec.statusOrden,
          proveedor: rec.proveedor,
          ingresoDanado: rec.ingresoDanado,
          fechaDespacho: rec.fechaDespacho,
          fechaIngresoReparado: rec.fechaIngresoReparado,
          diasReparacion: rec.diasReparacion,
          observacion: rec.observacion,
          responsable: rec.responsable,
          pedido: rec.pedido,
          tipo: rec.tipo,
          isCurrent2627: rec.ciclo === '26-27'
        });
      }

      const motorHistories = {};
      const mKeys = Object.keys(rawEventsByEquip);
      for (let k = 0; k < mKeys.length; k++) {
        const mKey = mKeys[k];
        const rawList = rawEventsByEquip[mKey];
        const parts = mKey.split('::');
        const material = parts[0];
        const serie = parts.slice(1).join('::');
        const isSerialized = serie !== 'S/S' && material !== 'S/M';

        const byOrder = new Map();
        let noOrd = 0;
        for (let r = 0; r < rawList.length; r++) {
          const v = rawList[r];
          const ordKey = (isSerialized && v.ordenPm04)
            ? v.ordenPm04
            : ('row-' + v.ciclo + '-' + v.excelRow + '-' + (noOrd++));

          if (byOrder.has(ordKey)) {
            const prev = byOrder.get(ordKey);
            const mergedObs = v.observacion || prev.observacion;
            const mergedProv = v.proveedor || prev.proveedor;
            const mergedEq = v.equipo || prev.equipo;
            byOrder.set(ordKey, Object.assign({}, prev, v, {
              equipo: mergedEq,
              proveedor: mergedProv,
              ingresoDanado: prev.ingresoDanado || v.ingresoDanado,
              fechaDespacho: v.fechaDespacho || prev.fechaDespacho,
              fechaIngresoReparado: v.fechaIngresoReparado || prev.fechaIngresoReparado,
              diasReparacion: (v.diasReparacion !== null && v.diasReparacion !== undefined) ? v.diasReparacion : prev.diasReparacion,
              observacion: mergedObs,
              tipo: classifyMtmVisitTypeClient({ equipo: mergedEq, observacion: mergedObs, proveedor: mergedProv }),
              isCurrent2627: !!(v.isCurrent2627 || prev.isCurrent2627)
            }));
          } else {
            byOrder.set(ordKey, v);
          }
        }

        const visits = Array.from(byOrder.values()).sort(function (a, b) {
          const da = a.fechaDespacho || a.ingresoDanado || a.fechaIngresoReparado || '9999-99-99';
          const db = b.fechaDespacho || b.ingresoDanado || b.fechaIngresoReparado || '9999-99-99';
          return da.localeCompare(db);
        });

        let equipoName = 'EQUIPO MTM';
        for (let vi = 0; vi < visits.length; vi++) {
          const cand = cleanMtmCanonicalEquipoName(visits[vi].equipo, material, serie);
          if (cand && (equipoName === 'EQUIPO MTM' || (!/^\*/.test(visits[vi].equipo) && cand.length >= equipoName.length))) {
            equipoName = cand;
          }
        }

        let minGapDays = null;
        let lastGapDays = null;
        let sameProviderShortRepeat = false;
        let externoCount = 0;
        let tallerCount = 0;
        let descarteCount = 0;

        for (let i = 0; i < visits.length; i++) {
          const tp = visits[i].tipo || 'proveedor_externo';
          if (tp === 'taller_interno') tallerCount++;
          else if (tp === 'descarte') descarteCount++;
          else externoCount++;

          if (i >= 1) {
            const prevEnd = visits[i - 1].fechaIngresoReparado || visits[i - 1].fechaDespacho || visits[i - 1].ingresoDanado;
            let currStart = visits[i].ingresoDanado || visits[i].fechaDespacho;
            if (
              visits[i].ingresoDanado &&
              visits[i].fechaDespacho &&
              (Date.parse(visits[i].fechaDespacho + 'T00:00:00Z') - Date.parse(visits[i].ingresoDanado + 'T00:00:00Z')) > 250 * 86400000
            ) {
              currStart = visits[i].fechaDespacho;
            }
            if (prevEnd && currStart) {
              const gap = Math.round((Date.parse(currStart + 'T00:00:00Z') - Date.parse(prevEnd + 'T00:00:00Z')) / 86400000);
              if (gap >= 0) {
                visits[i].daysSincePrevReturn = gap;
                visits[i].prevProvider = visits[i - 1].proveedor;
                visits[i].sameProviderRepeat = !!(visits[i].proveedor && visits[i - 1].proveedor && visits[i].proveedor === visits[i - 1].proveedor);
                lastGapDays = gap;
                if (minGapDays === null || gap < minGapDays) minGapDays = gap;
                if (visits[i].sameProviderRepeat && gap <= 180) sameProviderShortRepeat = true;
              }
            }
          }
        }

        motorHistories[mKey] = {
          motorKey: mKey,
          equipoName: equipoName,
          material: material,
          serie: material === 'S/M' ? 'S/S' : serie,
          isSerialized: isSerialized,
          in2627: in2627Set.has(mKey),
          in2526: in2526Set.has(mKey),
          totalVisits: visits.length,
          effectiveMaintCount: externoCount + tallerCount,
          externoCount: externoCount,
          tallerCount: tallerCount,
          descarteCount: descarteCount,
          firstCycle: visits[0] ? visits[0].ciclo : '26-27',
          lastCycle: visits[visits.length - 1] ? visits[visits.length - 1].ciclo : '26-27',
          minGapDays: minGapDays,
          lastGapDays: lastGapDays,
          recentMinGapDays: minGapDays,
          sameProviderShortRepeat: sameProviderShortRepeat,
          visits: visits
        };
      }

      if (Object.keys(motorHistories).length === 0) {
        throw new Error('No se encontraron registros válidos de equipos en GESTION MTM 25-26 / 26-27.');
      }

      const now = new Date();
      const dd = String(now.getDate()).padStart(2, '0');
      const mm = String(now.getMonth() + 1).padStart(2, '0');
      const yyyy = now.getFullYear();
      const hh = String(now.getHours()).padStart(2, '0');
      const mi = String(now.getMinutes()).padStart(2, '0');

      return {
        sheetName: 'GESTION MTM 25-26 y 26-27',
        sourceFile: fileName || 'Reporte De Equipos Renovacion MTM.xlsx',
        updatedFromExcel: true,
        updatedAtIso: now.toISOString(),
        updatedAtLabel: dd + '/' + mm + '/' + yyyy + ' ' + hh + ':' + mi,
        maxDaysSla: (state.mtmData && state.mtmData.maxDaysSla) || 45,
        cyclesCovered: ['25-26', '26-27'],
        directory: (state.mtmData && Array.isArray(state.mtmData.directory)) ? state.mtmData.directory : [],
        records: records,
        motorHistories: motorHistories
      };
    }

    function saveMtmDataLocal(mtmPayload) {
      try {
        localStorage.setItem(MTM_STORAGE_KEY, JSON.stringify(mtmPayload));
      } catch (e) {}
    }

    function loadMtmDataLocal() {
      try {
        const raw = localStorage.getItem(MTM_STORAGE_KEY);
        if (!raw) return null;
        const parsed = JSON.parse(raw);
        if (parsed && parsed.motorHistories && typeof parsed.motorHistories === 'object' && Object.keys(parsed.motorHistories).length > 0) {
          return parsed;
        }
        return null;
      } catch (e) {
        return null;
      }
    }

    function setMtmUploadButtonsBusy(isBusy) {
      const topBtn = document.getElementById('uploadMtmExcelBtn');
      if (topBtn) topBtn.disabled = !!isBusy;
      document.querySelectorAll('[data-trigger-mtm-upload]').forEach(function (b) {
        b.disabled = !!isBusy;
      });
    }

    async function importMtmExcelBuffer(arrayBuffer, fileName) {
      const zipBytes = decryptExcelBufferIfNeeded(arrayBuffer, MEP_DEFAULT_EXCEL_PASSWORD);
      const nextMtmData = await parseMtmDataFromXlsxZipBytes(zipBytes, fileName);
      state.mtmData = nextMtmData;
      mtmScopedCache = { dataRef: null, todayIso: '', map: {} };

      const summaryGridEl = document.getElementById('mtmSectionsSummaryGrid');
      if (summaryGridEl) summaryGridEl._cachedDataRef = null;
      const matSelectEl = document.getElementById('mtmMaterialFilterSelect');
      if (matSelectEl) matSelectEl._renderedPeriod = '';
      const matDlEl = document.getElementById('mtmMaterialSearchDatalist');
      if (matDlEl) matDlEl._renderedPeriod = '';
      const serDlEl = document.getElementById('mtmSerieSearchDatalist');
      if (serDlEl) serDlEl._renderedKey = '';

      saveMtmDataLocal(nextMtmData);
      renderAll();
      return getScopedMtmEquipos('BOTH');
    }

    async function handleImportMtmExcelFile(file) {
      if (!file) return;
      if (!/\.xlsx$/i.test(file.name)) {
        showToast('Selecciona un archivo Excel en formato .xlsx para actualizar Gestión Renovación MTM.');
        return;
      }
      setMtmUploadButtonsBusy(true);
      showToast('Desencriptando (contraseña RENOVACION) y procesando archivo Excel MTM...');
      await new Promise(function (resolve) { setTimeout(resolve, 25); });
      try {
        const ab = await file.arrayBuffer();
        const stats = await importMtmExcelBuffer(ab, file.name);
        showToast(
          'Gestión Renovación MTM actualizada: ' +
          stats.motorsBothCount + ' equipos y ' +
          stats.visitsBothTotal + ' renovaciones (25-26: ' +
          stats.visits2526Total + ' · 26-27: ' +
          stats.visits2627Total + ').'
        );
      } catch (err) {
        showToast('No se pudo actualizar Gestión MTM: ' + (err && err.message ? err.message : err));
      } finally {
        setMtmUploadButtonsBusy(false);
      }
    }

    // Exponer funciones verificadoras en runtime para pruebas automatizadas
    if (typeof window !== 'undefined') {
      window.__importMepExcelBufferForTest = importMepExcelBuffer;
      window.__importMtmExcelBufferForTest = importMtmExcelBuffer;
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
      renderMtmModule();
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
      const topbarEl = document.getElementById('appTopbar');
      const backdropEl = document.getElementById('sidebarBackdrop');
      const toggleBtn = document.getElementById('sidebarToggleBtn');
      const chevronEl = document.getElementById('sidebarToggleChevron');
      const headingEl = document.getElementById('pageMainHeading');
      const tallerSub = document.getElementById('tallerSubtitle');
      const calSub = document.getElementById('calendarioSubtitle');
      const inspSub = document.getElementById('inspeccionSubtitle');
      const mepSub = document.getElementById('mepSubtitle');
      const recSub = document.getElementById('recordatoriosSubtitle');
      const mtmSub = document.getElementById('mtmSubtitle');
      const calActions = document.getElementById('calendarTopbarActions');
      const inspActions = document.getElementById('inspeccionTopbarActions');
      const mepActions = document.getElementById('mepTopbarActions');
      const mtmActions = document.getElementById('mtmTopbarActions');
      const modTaller = document.getElementById('moduleTaller');
      const modCal = document.getElementById('moduleCalendario');
      const modInsp = document.getElementById('moduleInspeccion');
      const modMep = document.getElementById('moduleMep');
      const modRec = document.getElementById('moduleRecordatorios');
      const modMtm = document.getElementById('moduleMtm');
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
      if (topbarEl) {
        topbarEl.classList.toggle('is-renov-topbar', mod === 'mep' || mod === 'mtm');
      }
      if (modTaller) modTaller.hidden = mod !== 'taller';
      if (modCal) modCal.hidden = mod !== 'calendario';
      if (modInsp) modInsp.hidden = mod !== 'inspeccion';
      if (modMep) modMep.hidden = mod !== 'mep';
      if (modRec) modRec.hidden = mod !== 'recordatorios';
      if (modMtm) modMtm.hidden = mod !== 'mtm';

      const titlesMap = {
        taller: 'Taller Principal de Renovación MTM',
        calendario: 'Calendario de Certificaciones',
        inspeccion: 'Inspección de Seguridad Taller Principal',
        mep: 'Gestión Renovación MEP',
        recordatorios: 'Recordatorios Actividades Diarias',
        mtm: 'Gestión Renovación MTM'
      };
      const titleText = titlesMap[mod] || titlesMap.taller;

      if (headingEl) headingEl.textContent = titleText;
      if (tallerSub) tallerSub.hidden = mod !== 'taller';
      if (calSub) calSub.hidden = mod !== 'calendario';
      if (inspSub) inspSub.hidden = mod !== 'inspeccion';
      if (mepSub) mepSub.hidden = mod !== 'mep';
      if (recSub) recSub.hidden = mod !== 'recordatorios';
      if (mtmSub) mtmSub.hidden = mod !== 'mtm';
      if (calActions) calActions.hidden = mod !== 'calendario';
      if (inspActions) inspActions.hidden = mod !== 'inspeccion';
      if (mepActions) mepActions.hidden = mod !== 'mep';
      if (mtmActions) mtmActions.hidden = mod !== 'mtm';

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
        modName !== 'recordatorios' &&
        modName !== 'mtm'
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
          } else if (targetMod === 'mtm') {
            state.mtmSection = 'resumen';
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
          const mtmPeriodCard = e.target.closest('[data-taller-mtm-period]');
          if (mtmPeriodCard) {
            state.mtmPeriod = mtmPeriodCard.getAttribute('data-taller-mtm-period') || 'BOTH';
            state.mtmSection = 'renovaciones';
            state.mtmPage = 1;
            setActiveModule('mtm');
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
            } else if (targetMod === 'mtm') {
              state.mtmSection = 'resumen';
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
        if (!document.fullscreenElement && state.mtmDotsFullscreen) {
          state.mtmDotsFullscreen = false;
          renderMtmModule();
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
          const triggerUploadBtn = e.target.closest('[data-trigger-mep-upload]');
          if (triggerUploadBtn) {
            const mepFileIn = document.getElementById('mepExcelFileInput');
            if (mepFileIn) {
              mepFileIn.value = '';
              mepFileIn.click();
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

      // Eventos Carga de Archivo Excel en Gestión Renovación MEP (contraseña: RENOVACION)
      const mepUploadBtn = document.getElementById('uploadMepExcelBtn');
      const mepFileInput = document.getElementById('mepExcelFileInput');
      if (mepUploadBtn && mepFileInput) {
        mepUploadBtn.addEventListener('click', function () {
          mepFileInput.value = '';
          mepFileInput.click();
        });
      }
      if (mepFileInput) {
        mepFileInput.addEventListener('change', function () {
          const file = mepFileInput.files && mepFileInput.files[0];
          if (file) {
            handleImportMepExcelFile(file);
          }
        });
      }

      // Eventos Pestaña 6: Gestión Renovación MTM (MTM 25-26 y MTM 26-27)
      const mtmUploadBtn = document.getElementById('uploadMtmExcelBtn');
      const mtmFileInput = document.getElementById('mtmExcelFileInput');
      if (mtmUploadBtn && mtmFileInput) {
        mtmUploadBtn.addEventListener('click', function () {
          mtmFileInput.value = '';
          mtmFileInput.click();
        });
      }
      if (mtmFileInput) {
        mtmFileInput.addEventListener('change', function () {
          const file = mtmFileInput.files && mtmFileInput.files[0];
          if (file) {
            handleImportMtmExcelFile(file);
          }
        });
      }

      document.querySelectorAll('[data-mtm-section]').forEach(function (btn) {
        btn.addEventListener('click', function () {
          const nextSec = btn.getAttribute('data-mtm-section') || 'resumen';
          if (state.mtmSection === nextSec) return;
          state.mtmSection = nextSec;
          renderMtmModule();
        });
      });

      document.querySelectorAll('[data-mtm-period]').forEach(function (btn) {
        btn.addEventListener('click', function () {
          const nextPeriod = btn.getAttribute('data-mtm-period') || 'BOTH';
          if (state.mtmPeriod === nextPeriod) return;
          state.mtmPeriod = nextPeriod;
          state.mtmPage = 1;
          renderMtmModule();
        });
      });

      document.querySelectorAll('[data-mtm-renov-mode]').forEach(function (btn) {
        btn.addEventListener('click', function () {
          const nextMode = btn.getAttribute('data-mtm-renov-mode') || 'puntos';
          if (state.mtmRenovMode === nextMode) return;
          state.mtmRenovMode = nextMode;
          renderMtmModule();
        });
      });

      document.querySelectorAll('[data-mtm-freq]').forEach(function (btn) {
        btn.addEventListener('click', function () {
          const nextFreq = btn.getAttribute('data-mtm-freq') || 'all';
          if (state.mtmFreqFilter === nextFreq) return;
          state.mtmFreqFilter = nextFreq;
          state.mtmPage = 1;
          renderMtmModule();
        });
      });

      const mtmMatSelect = document.getElementById('mtmMaterialFilterSelect');
      if (mtmMatSelect) {
        mtmMatSelect.addEventListener('change', function () {
          state.mtmMaterialFilter = mtmMatSelect.value || 'ALL';
          state.mtmPage = 1;
          renderMtmModule();
        });
      }

      const mtmStep1SearchIn = document.getElementById('mtmStep1SearchInput');
      if (mtmStep1SearchIn) {
        mtmStep1SearchIn.addEventListener('input', function () {
          state.mtmMotorSearch = mtmStep1SearchIn.value || '';
          state.mtmPage = 1;
          renderMtmModule();
        });
      }

      const mtmStep1ClearBtn = document.getElementById('mtmStep1ClearSearchBtn');
      if (mtmStep1ClearBtn) {
        mtmStep1ClearBtn.addEventListener('click', function () {
          state.mtmMotorSearch = '';
          state.mtmPage = 1;
          if (mtmStep1SearchIn) {
            mtmStep1SearchIn.value = '';
            mtmStep1SearchIn.focus();
          }
          renderMtmModule();
        });
      }

      const mtmStep1SerieIn = document.getElementById('mtmStep1SerieInput');
      if (mtmStep1SerieIn) {
        mtmStep1SerieIn.addEventListener('input', function () {
          state.mtmSerieSearch = mtmStep1SerieIn.value || '';
          state.mtmPage = 1;
          renderMtmModule();
        });
      }

      const mtmStep1ClearSerieBtn = document.getElementById('mtmStep1ClearSerieBtn');
      if (mtmStep1ClearSerieBtn) {
        mtmStep1ClearSerieBtn.addEventListener('click', function () {
          state.mtmSerieSearch = '';
          state.mtmPage = 1;
          if (mtmStep1SerieIn) {
            mtmStep1SerieIn.value = '';
            mtmStep1SerieIn.focus();
          }
          renderMtmModule();
        });
      }

      function bindMtmInlineQuickSearch(inputId) {
        const qEl = document.getElementById(inputId);
        if (!qEl) return;
        qEl.addEventListener('input', function () {
          state.mtmInlineQuickSearch = qEl.value || '';
          if (state.mtmInlineQuickSearch.trim()) {
            const scoped = getScopedMtmEquipos(state.mtmPeriod || 'BOTH');
            const pool = scoped.list.filter(matchesMtmMotorFilters);
            const searchBase = pool.length ? pool : scoped.list;
            const match = searchBase.find(function (m) {
              return matchesMtmInlineQuickQuery(m, state.mtmInlineQuickSearch);
            });
            if (match && match.motorKey !== state.mtmSelectedMotorKey) {
              state.mtmSelectedMotorKey = match.motorKey;
              syncMtmPageToSelectedMotor();
            }
          }
          renderMtmModule();
        });
      }
      bindMtmInlineQuickSearch('mtmInlineMotorQuickSearch');
      bindMtmInlineQuickSearch('mtmInlineCompQuickSearch');

      function bindMtmInlineMotorSelect(selId) {
        const selEl = document.getElementById(selId);
        if (!selEl) return;
        selEl.addEventListener('change', function () {
          const nextKey = selEl.value;
          if (!nextKey) return;
          state.mtmSelectedMotorKey = nextKey;
          syncMtmPageToSelectedMotor();
          renderMtmModule();
        });
      }
      bindMtmInlineMotorSelect('mtmInlineMotorSelect');
      bindMtmInlineMotorSelect('mtmInlineCompMotorSelect');

      const toggleMtmDotsFsBtn = document.getElementById('mtmToggleDotsFullscreenBtn');
      if (toggleMtmDotsFsBtn) {
        toggleMtmDotsFsBtn.addEventListener('click', function () {
          setMtmDotsFullscreen(!state.mtmDotsFullscreen);
        });
      }

      const mtmDotsSvgContainerEl = document.getElementById('mtmMotorsDotsSvgBox');
      let mtmFsDragMoved = false;
      if (mtmDotsSvgContainerEl) {
        mtmDotsSvgContainerEl.addEventListener('wheel', function (e) {
          if (!state.mtmDotsFullscreen) return;
          const stage = e.target && e.target.closest ? e.target.closest('#mtmDotsScrollStage') : null;
          if (!stage) return;
          if (e.shiftKey) return;
          e.preventDefault();
          const factor = e.deltaY < 0 ? 1.16 : 0.86;
          applyMtmFullscreenZoom((state.mtmFsZoom || 1) * factor, e.clientX, e.clientY);
        }, { passive: false });

        let isMtmPanning = false;
        let mtmStartX = 0;
        let mtmStartY = 0;
        let mtmInitSL = 0;
        let mtmInitST = 0;
        let mtmActiveStage = null;

        mtmDotsSvgContainerEl.addEventListener('mousedown', function (e) {
          if (!state.mtmDotsFullscreen || e.button !== 0) return;
          const stage = e.target && e.target.closest ? e.target.closest('#mtmDotsScrollStage') : null;
          if (!stage) return;
          isMtmPanning = true;
          mtmFsDragMoved = false;
          mtmActiveStage = stage;
          mtmStartX = e.clientX;
          mtmStartY = e.clientY;
          mtmInitSL = stage.scrollLeft;
          mtmInitST = stage.scrollTop;
          stage.classList.add('is-dragging');
        });

        document.addEventListener('mousemove', function (e) {
          if (!isMtmPanning || !mtmActiveStage) return;
          const dx = e.clientX - mtmStartX;
          const dy = e.clientY - mtmStartY;
          if (Math.abs(dx) > 4 || Math.abs(dy) > 4) {
            mtmFsDragMoved = true;
          }
          mtmActiveStage.scrollLeft = mtmInitSL - dx;
          mtmActiveStage.scrollTop = mtmInitST - dy;
        });

        document.addEventListener('mouseup', function () {
          if (!isMtmPanning) return;
          isMtmPanning = false;
          if (mtmActiveStage) mtmActiveStage.classList.remove('is-dragging');
          mtmActiveStage = null;
          setTimeout(function () { mtmFsDragMoved = false; }, 0);
        });
      }

      const modMtmEl = document.getElementById('moduleMtm');
      if (modMtmEl) {
        modMtmEl.addEventListener('click', function (e) {
          if (mtmFsDragMoved) return;
          const zoomBtn = e.target.closest('[data-mtm-fs-zoom]');
          if (zoomBtn) {
            const zAct = zoomBtn.getAttribute('data-mtm-fs-zoom');
            if (zAct === 'in') applyMtmFullscreenZoom((state.mtmFsZoom || 1) + 0.25);
            else if (zAct === 'out') applyMtmFullscreenZoom((state.mtmFsZoom || 1) - 0.20);
            else applyMtmFullscreenZoom(1);
            return;
          }
          const toggleFsInline = e.target.closest('[data-mtm-toggle-fs]');
          if (toggleFsInline) {
            setMtmDotsFullscreen(!state.mtmDotsFullscreen);
            return;
          }
          const kpiPeriodBtn = e.target.closest('[data-mtm-kpi-period]');
          if (kpiPeriodBtn) {
            const nextP = kpiPeriodBtn.getAttribute('data-mtm-kpi-period') || 'BOTH';
            if (state.mtmPeriod !== nextP) {
              state.mtmPeriod = nextP;
              state.mtmPage = 1;
              renderMtmModule();
            }
            return;
          }
          const openPeriodBtn = e.target.closest('[data-mtm-open-period]');
          if (openPeriodBtn) {
            state.mtmPeriod = openPeriodBtn.getAttribute('data-mtm-open-period') || 'BOTH';
            state.mtmSection = openPeriodBtn.getAttribute('data-mtm-open-sec') || 'renovaciones';
            renderMtmModule();
            return;
          }
          const scrollMensualBtn = e.target.closest('[data-mtm-scroll-mensual]');
          if (scrollMensualBtn) {
            const mKey = scrollMensualBtn.getAttribute('data-mtm-select-motor');
            if (mKey) {
              state.mtmSelectedMotorKey = mKey;
              renderMtmModule();
            }
            const inlineMensualEl = document.getElementById('mtmInlineMensualCard');
            if (inlineMensualEl && typeof inlineMensualEl.scrollIntoView === 'function') {
              inlineMensualEl.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
            }
            return;
          }
          const scrollCompBtn = e.target.closest('[data-mtm-scroll-comparativa]');
          if (scrollCompBtn) {
            const mKey = scrollCompBtn.getAttribute('data-mtm-select-motor');
            if (mKey) {
              state.mtmSelectedMotorKey = mKey;
              renderMtmModule();
            }
            const inlineCompEl = document.getElementById('mtmInlineComparativaCard');
            if (inlineCompEl && typeof inlineCompEl.scrollIntoView === 'function') {
              inlineCompEl.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
            }
            return;
          }
          const scrollTopBtn = e.target.closest('[data-mtm-scroll-top]');
          if (scrollTopBtn) {
            const topCardEl = document.getElementById('mtmRenovacionesCard');
            if (topCardEl && typeof topCardEl.scrollIntoView === 'function') {
              topCardEl.scrollIntoView({ behavior: 'smooth', block: 'start' });
            }
            return;
          }
          const triggerMtmUploadBtn = e.target.closest('[data-trigger-mtm-upload]');
          if (triggerMtmUploadBtn) {
            const mtmFileIn = document.getElementById('mtmExcelFileInput');
            if (mtmFileIn) {
              mtmFileIn.value = '';
              mtmFileIn.click();
            }
            return;
          }
          const openSecBtn = e.target.closest('[data-open-mtm-section]');
          if (openSecBtn) {
            state.mtmSection = openSecBtn.getAttribute('data-open-mtm-section') || 'renovaciones';
            const rMode = openSecBtn.getAttribute('data-open-renov-mode');
            if (rMode) state.mtmRenovMode = rMode;
            renderMtmModule();
            return;
          }
          const pageBtn = e.target.closest('[data-mtm-page]');
          if (pageBtn && !pageBtn.disabled) {
            const pNum = parseInt(pageBtn.getAttribute('data-mtm-page'), 10);
            if (!isNaN(pNum) && pNum >= 1) {
              state.mtmPage = pNum;
              renderMtmModule();
            }
            return;
          }
          const psBtn = e.target.closest('[data-mtm-pagesize]');
          if (psBtn) {
            const psVal = parseInt(psBtn.getAttribute('data-mtm-pagesize'), 10);
            if (!isNaN(psVal)) {
              state.mtmPageSize = psVal;
              state.mtmPage = 1;
              renderMtmModule();
            }
            return;
          }
          const selMotorBtn = e.target.closest('[data-mtm-select-motor]');
          if (selMotorBtn) {
            state.mtmSelectedMotorKey = selMotorBtn.getAttribute('data-mtm-select-motor') || '';
            renderMtmModule();
          }
        });
      }
      document.addEventListener('keydown', function (e) {
        if (e.key === 'Escape') {
          if (state.mepDotsFullscreen) {
            setDotsFullscreen(false);
            return;
          }
          if (state.mtmDotsFullscreen) {
            setMtmDotsFullscreen(false);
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

      const savedMepData = loadMepDataLocal();
      if (savedMepData) {
        state.mepData = savedMepData;
      }

      const savedMtmData = loadMtmDataLocal();
      if (savedMtmData) {
        state.mtmData = savedMtmData;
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