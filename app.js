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
        : { sheetName: 'GESTION RENOVACION MEP 26-27', maxDaysSla: 45, directory: [], records: [] },
      mepFilter: 'all',        // 'all' | 'por_retornar' | 'overdue_45' | 'retornados' | 'sin_despachar'
      mepOrderStatus: 'all',   // 'all' | 'LIBRE' | 'CERRADA'
      mepProvider: 'all',      // 'all' | provider name | '__UNASSIGNED__'
      mepSearchQuery: '',
      mepDirectoryOpen: true,
      mepViewMode: 'both',          // 'both' | 'charts' | 'table'
      mepRepeatWindowDays: 90,      // 60 | 90 | 180 | 365
      mepSameProviderOnly: false,
      mepSelectedMotorKey: '12195017::712007',
      activeModule: 'taller', // 'taller' | 'calendario' | 'inspeccion' | 'mep'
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
      const sidebarCertBadge = document.getElementById('sidebarCertCount');
      if (sidebarCertBadge) sidebarCertBadge.textContent = String(countAll);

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

      let bodyHtml = '';
      if (urgentList.length > 0) {
        const preview = urgentList.slice(0, 4);
        const rows = preview
          .map(function (it) {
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

            return (
              '<button type="button" class="summary-alert-row" data-taller-eq-id="' +
              escapeHtml(it.id) +
              '">' +
              '<span class="summary-alert-left">' +
              '<span class="status-dot ' + dotClass + '"></span>' +
              '<span class="summary-alert-name">' + escapeHtml(it.name) + '</span>' +
              '</span>' +
              '<span class="summary-alert-due tabular ' + dueClass + '">' +
              escapeHtml(daysCountdownText(it)) +
              '</span>' +
              '</button>'
            );
          })
          .join('');

        const extraCount = urgentList.length - preview.length;
        bodyHtml =
          '<p class="summary-section-caption">Equipos vencidos o próximos a vencerse (≤ 30 días):</p>' +
          rows +
          (extraCount > 0
            ? '<div class="summary-more-note tabular">+ ' + extraCount + ' equipo(s) adicional(es) en atención</div>'
            : '');
      } else {
        bodyHtml =
          '<div class="summary-ok-banner">' +
          '<span class="status-dot dot-valid"></span>' +
          '<span>Sin certificaciones próximas a vencerse en los siguientes 30 días.</span>' +
          '</div>';
      }

      const sched = getInspectionScheduleInfo();
      const findings = countInspectionFindings();
      const ins = state.inspeccion;

      const inspRowsHtml =
        '<div class="summary-alert-row" style="cursor:default;">' +
        '<span class="summary-alert-left">' +
        '<span class="status-dot ' + sched.dotClass + '"></span>' +
        '<span class="summary-alert-name">' + escapeHtml(sched.summaryLine) + '</span>' +
        '</span>' +
        '</div>' +
        (findings.length
          ? findings
              .slice(0, 2)
              .map(function (noteText) {
                return (
                  '<button type="button" class="summary-alert-row" data-open-module="inspeccion">' +
                  '<span class="summary-alert-left">' +
                  '<span class="status-dot dot-warning"></span>' +
                  '<span class="summary-alert-name">' + escapeHtml(noteText) + '</span>' +
                  '</span>' +
                  '<span class="summary-alert-due is-warning">Observación</span>' +
                  '</button>'
                );
              })
              .join('')
          : '<div class="summary-ok-banner">' +
            '<span class="status-dot dot-valid"></span>' +
            '<span>Camillas, extintores y MSDS sin novedades pendientes.</span>' +
            '</div>');

      const inspCardHtml =
        '<article class="module-summary-window">' +
        '<div class="summary-win-header">' +
        '<div class="summary-win-title-wrap">' +
        '<div class="summary-win-icon" aria-hidden="true">' +
        '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">' +
        '<path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"></path>' +
        '<path d="m9 12 2 2 4-4"></path>' +
        '</svg>' +
        '</div>' +
        '<div>' +
        '<h2 class="summary-win-heading">Inspección de Seguridad Taller Principal</h2>' +
        '<p class="summary-win-sub">Revisión Camillas, Extintores y MSDS</p>' +
        '</div>' +
        '</div>' +
        '<span class="status-pill ' + sched.pillClass + ' tabular">' +
        '<span class="status-dot ' + sched.dotClass + '"></span>' +
        escapeHtml(sched.badgeText) +
        '</span>' +
        '</div>' +
        '<div class="summary-win-stats tabular">' +
        '<div class="summary-stat-cell">' +
        '<span class="summary-stat-num">' + ins.camillas.length + '</span>' +
        '<span class="summary-stat-lbl">Camillas</span>' +
        '</div>' +
        '<div class="summary-stat-cell">' +
        '<span class="summary-stat-num">' + ins.extintores.length + '</span>' +
        '<span class="summary-stat-lbl">Extintores</span>' +
        '</div>' +
        '<div class="summary-stat-cell">' +
        '<span class="summary-stat-num">' + ins.msds.length + '</span>' +
        '<span class="summary-stat-lbl">Áreas MSDS</span>' +
        '</div>' +
        '<div class="summary-stat-cell">' +
        '<span class="summary-stat-num">' + escapeHtml(formatIsoEs(ins.fecha).slice(0, 5)) + '</span>' +
        '<span class="summary-stat-lbl">Última rev.</span>' +
        '</div>' +
        '</div>' +
        '<div class="summary-win-body">' +
        '<p class="summary-section-caption">Programación mensual (último viernes) y novedades:</p>' +
        inspRowsHtml +
        '</div>' +
        '<div class="summary-win-footer">' +
        '<span class="summary-win-meta">Inspector: ' + escapeHtml((ins.inspector || '—').split('(')[0].trim()) + '</span>' +
        '<button type="button" class="btn btn-subtle btn-compact" data-open-module="inspeccion">Abrir inspección →</button>' +
        '</div>' +
        '</article>';

      grid.innerHTML =
        '<article class="module-summary-window">' +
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
        '<h2 class="summary-win-heading">Renovación de Certificaciones</h2>' +
        '<p class="summary-win-sub">Polipastos y Sillas Eleva Hombre</p>' +
        '</div>' +
        '</div>' +
        badgeHtml +
        '</div>' +
        '<div class="summary-win-stats tabular">' +
        '<div class="summary-stat-cell">' +
        '<span class="summary-stat-num' + (expired > 0 ? ' is-danger' : '') + '">' + expired + '</span>' +
        '<span class="summary-stat-lbl">Vencidos</span>' +
        '</div>' +
        '<div class="summary-stat-cell">' +
        '<span class="summary-stat-num' + (critical > 0 ? ' is-danger' : '') + '">' + critical + '</span>' +
        '<span class="summary-stat-lbl">Alerta ≤ 15d</span>' +
        '</div>' +
        '<div class="summary-stat-cell">' +
        '<span class="summary-stat-num' + (warning > 0 ? ' is-warn' : '') + '">' + warning + '</span>' +
        '<span class="summary-stat-lbl">16 – 30 días</span>' +
        '</div>' +
        '<div class="summary-stat-cell">' +
        '<span class="summary-stat-num is-ok">' + valid + '</span>' +
        '<span class="summary-stat-lbl">Vigentes</span>' +
        '</div>' +
        '</div>' +
        '<div class="summary-win-body">' +
        bodyHtml +
        '</div>' +
        '<div class="summary-win-footer">' +
        '<span class="summary-win-meta tabular">' + active + ' equipos activos monitoreados</span>' +
        '<button type="button" class="btn btn-subtle btn-compact" data-open-module="calendario">Abrir calendario →</button>' +
        '</div>' +
        '</article>' +
        inspCardHtml +
        buildMepOverviewCardHtml();
    }

    function enrichMepRecords() {
      const rawList = (state.mepData && Array.isArray(state.mepData.records)) ? state.mepData.records : [];
      const maxSla = (state.mepData && state.mepData.maxDaysSla) || 45;
      const todayMs = isoToUtcMs(state.todayIso);

      return rawList.map(function (rec) {
        const isReturned = !!rec.fechaIngresoReparado;
        const isDispatched = !!rec.fechaDespacho;
        let repairDays = rec.diasReparacion;
        if ((repairDays === null || repairDays === undefined) && isReturned && isDispatched) {
          repairDays = Math.round((isoToUtcMs(rec.fechaIngresoReparado) - isoToUtcMs(rec.fechaDespacho)) / 86400000);
        }

        let elapsedDays = null;
        if (isDispatched && !isReturned) {
          elapsedDays = Math.max(0, Math.round((todayMs - isoToUtcMs(rec.fechaDespacho)) / 86400000));
        }

        const noteStr = String(rec.notaEnvio || '');
        const isOverdue45 =
          (!isReturned && elapsedDays !== null && elapsedDays > maxSla) ||
          (!isReturned && noteStr.indexOf('45') !== -1);
        const isWarn30 =
          !isOverdue45 &&
          ((!isReturned && elapsedDays !== null && elapsedDays > 30) ||
            (!isReturned && noteStr.indexOf('30') !== -1));

        let trackingState = 'sin_despachar';
        if (isReturned) trackingState = 'retornados';
        else if (isDispatched) trackingState = 'por_retornar';

        return Object.assign({}, rec, {
          isReturned: isReturned,
          isDispatched: isDispatched,
          repairDays: repairDays,
          elapsedDays: elapsedDays,
          isOverdue45: isOverdue45,
          isWarn30: isWarn30,
          trackingState: trackingState
        });
      });
    }

    function computeMepSummary() {
      const list = enrichMepRecords();
      let libreCount = 0;
      let cerradaCount = 0;
      let porRetornar = 0;
      let overdue45 = 0;
      let warn30 = 0;
      let retornados = 0;
      let sinDespachar = 0;
      let returnedDaysSum = 0;
      let returnedDaysCount = 0;

      const providerMap = {};

      list.forEach(function (r) {
        if (r.statusOrden === 'CERRADA') cerradaCount++;
        else libreCount++;

        if (r.trackingState === 'retornados') {
          retornados++;
          if (typeof r.repairDays === 'number' && !isNaN(r.repairDays)) {
            returnedDaysSum += r.repairDays;
            returnedDaysCount++;
          }
        } else if (r.trackingState === 'por_retornar') {
          porRetornar++;
          if (r.isOverdue45) overdue45++;
          else if (r.isWarn30) warn30++;
        } else {
          sinDespachar++;
        }

        const pKey = r.proveedor ? r.proveedor : '__UNASSIGNED__';
        if (!providerMap[pKey]) {
          providerMap[pKey] = {
            key: pKey,
            label: r.proveedor ? r.proveedor : 'Sin proveedor asignado',
            total: 0,
            libre: 0,
            cerrada: 0,
            porRetornar: 0,
            retornados: 0,
            overdue45: 0
          };
        }
        const pm = providerMap[pKey];
        pm.total++;
        if (r.statusOrden === 'CERRADA') pm.cerrada++;
        else pm.libre++;
        if (r.trackingState === 'por_retornar') pm.porRetornar++;
        if (r.trackingState === 'retornados') pm.retornados++;
        if (r.isOverdue45) pm.overdue45++;
      });

      const providers = Object.keys(providerMap)
        .map(function (k) { return providerMap[k]; })
        .sort(function (a, b) {
          if (a.key === '__UNASSIGNED__') return 1;
          if (b.key === '__UNASSIGNED__') return -1;
          return b.total - a.total;
        });

      const avgReturnDays = returnedDaysCount > 0 ? Math.round(returnedDaysSum / returnedDaysCount) : null;

      return {
        records: list,
        total: list.length,
        libreCount: libreCount,
        cerradaCount: cerradaCount,
        porRetornar: porRetornar,
        overdue45: overdue45,
        warn30: warn30,
        retornados: retornados,
        sinDespachar: sinDespachar,
        avgReturnDays: avgReturnDays,
        providers: providers
      };
    }

    function buildMepOverviewCardHtml() {
      const sum = computeMepSummary();
      let mepBadge = '';
      if (sum.overdue45 > 0) {
        mepBadge =
          '<span class="status-pill pill-critical">' +
          '<span class="status-dot dot-critical"></span>' +
          sum.overdue45 + (sum.overdue45 === 1 ? ' excede 45 días' : ' exceden 45 días') +
          '</span>';
      } else if (sum.porRetornar > 0) {
        mepBadge =
          '<span class="status-pill pill-warning">' +
          '<span class="status-dot dot-warning"></span>' +
          sum.porRetornar + ' por retornar' +
          '</span>';
      } else {
        mepBadge =
          '<span class="status-pill pill-valid">' +
          '<span class="status-dot dot-valid"></span>' +
          'Al día' +
          '</span>';
      }

      const topDelayed = sum.records
        .filter(function (r) { return r.trackingState === 'por_retornar'; })
        .sort(function (a, b) { return (b.elapsedDays || 0) - (a.elapsedDays || 0); })
        .slice(0, 4);

      let bodyHtml = '';
      if (topDelayed.length > 0) {
        bodyHtml =
          '<p class="summary-section-caption">Equipos con mayor tiempo en reparación externa:</p>' +
          topDelayed
            .map(function (r) {
              const dotCls = r.isOverdue45 ? 'dot-expired' : r.isWarn30 ? 'dot-warning' : 'dot-valid';
              const dueCls = r.isOverdue45 ? ' is-expired' : r.isWarn30 ? ' is-warning' : '';
              const label = 'PM04 ' + (r.ordenPm04 || 'S/O') + ' · ' + (r.proveedor || 'Sin proveedor');
              const daysTxt = r.elapsedDays !== null ? r.elapsedDays + ' días' : 'Por retornar';
              return (
                '<button type="button" class="summary-alert-row" data-taller-mep-order="' + escapeHtml(r.ordenPm04) + '">' +
                '<span class="summary-alert-left">' +
                '<span class="status-dot ' + dotCls + '"></span>' +
                '<span class="summary-alert-name tabular">' + escapeHtml(label) + '</span>' +
                '</span>' +
                '<span class="summary-alert-due tabular' + dueCls + '">' + escapeHtml(daysTxt) + '</span>' +
                '</button>'
              );
            })
            .join('');
        if (sum.porRetornar > 4) {
          bodyHtml +=
            '<div class="summary-more-note tabular">+ ' +
            (sum.porRetornar - 4) +
            ' órdenes adicionales despachadas en proveedores</div>';
        }
      } else {
        bodyHtml =
          '<div class="summary-ok-banner">' +
          '<span class="status-dot dot-valid"></span>' +
          '<span>Todos los equipos despachados han retornado a planta.</span>' +
          '</div>';
      }

      return (
        '<article class="module-summary-window">' +
        '<div class="summary-win-header">' +
        '<div class="summary-win-title-wrap">' +
        '<div class="summary-win-icon" aria-hidden="true">' +
        '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">' +
        '<circle cx="12" cy="12" r="3"></circle>' +
        '<path d="M19.4 15a1.65 1.65 0 0 0 .33 1.82l.06.06a2 2 0 0 1 0 2.83 2 2 0 0 1-2.83 0l-.06-.06a1.65 1.65 0 0 0-1.82-.33 1.65 1.65 0 0 0-1 1.51V21a2 2 0 0 1-2 2 2 2 0 0 1-2-2v-.09A1.65 1.65 0 0 0 9 19.4a1.65 1.65 0 0 0-1.82.33l-.06.06a2 2 0 0 1-2.83 0 2 2 0 0 1 0-2.83l.06-.06a1.65 1.65 0 0 0 .33-1.82 1.65 1.65 0 0 0-1.51-1H3a2 2 0 0 1-2-2 2 2 0 0 1 2-2h.09A1.65 1.65 0 0 0 4.6 9a1.65 1.65 0 0 0-.33-1.82l-.06-.06a2 2 0 0 1 0-2.83 2 2 0 0 1 2.83 0l.06.06a1.65 1.65 0 0 0 1.82.33H9a1.65 1.65 0 0 0 1-1.51V3a2 2 0 0 1 2-2 2 2 0 0 1 2 2v.09a1.65 1.65 0 0 0 1 1.51 1.65 1.65 0 0 0 1.82-.33l.06-.06a2 2 0 0 1 2.83 0 2 2 0 0 1 0 2.83l-.06.06a1.65 1.65 0 0 0-.33 1.82V9a1.65 1.65 0 0 0 1.51 1H21a2 2 0 0 1 2 2 2 2 0 0 1-2 2h-.09a1.65 1.65 0 0 0-1.51 1z"></path>' +
        '</svg>' +
        '</div>' +
        '<div>' +
        '<h2 class="summary-win-heading">Gestión Renovación MEP</h2>' +
        '<p class="summary-win-sub">Ciclo 2026–2027 · Órdenes PM04</p>' +
        '</div>' +
        '</div>' +
        mepBadge +
        '</div>' +
        '<div class="summary-win-stats tabular">' +
        '<div class="summary-stat-cell">' +
        '<span class="summary-stat-num' + (sum.porRetornar > 0 ? ' is-warn' : '') + '">' + sum.porRetornar + '</span>' +
        '<span class="summary-stat-lbl">Por retornar</span>' +
        '</div>' +
        '<div class="summary-stat-cell">' +
        '<span class="summary-stat-num' + (sum.overdue45 > 0 ? ' is-danger' : '') + '">' + sum.overdue45 + '</span>' +
        '<span class="summary-stat-lbl">&gt; 45 días</span>' +
        '</div>' +
        '<div class="summary-stat-cell">' +
        '<span class="summary-stat-num is-ok">' + sum.retornados + '</span>' +
        '<span class="summary-stat-lbl">Retornados</span>' +
        '</div>' +
        '<div class="summary-stat-cell">' +
        '<span class="summary-stat-num">' + sum.sinDespachar + '</span>' +
        '<span class="summary-stat-lbl">Sin despachar</span>' +
        '</div>' +
        '</div>' +
        '<div class="summary-win-body">' +
        bodyHtml +
        '</div>' +
        '<div class="summary-win-footer">' +
        '<span class="summary-win-meta tabular">' + sum.total + ' equipos registrados (26–27)</span>' +
        '<button type="button" class="btn btn-subtle btn-compact" data-open-module="mep">Abrir módulo →</button>' +
        '</div>' +
        '</article>'
      );
    }

    function getFilteredMepRecords(enrichedList) {
      const q = (state.mepSearchQuery || '').trim().toLowerCase();
      return enrichedList.filter(function (r) {
        if (state.mepFilter === 'por_retornar' && r.trackingState !== 'por_retornar') return false;
        if (state.mepFilter === 'overdue_45' && !r.isOverdue45) return false;
        if (state.mepFilter === 'retornados' && r.trackingState !== 'retornados') return false;
        if (state.mepFilter === 'sin_despachar' && r.trackingState !== 'sin_despachar') return false;

        if (state.mepOrderStatus !== 'all' && r.statusOrden !== state.mepOrderStatus) return false;

        if (state.mepProvider !== 'all') {
          if (state.mepProvider === '__UNASSIGNED__') {
            if (r.proveedor) return false;
          } else if (r.proveedor !== state.mepProvider) {
            return false;
          }
        }

        if (q) {
          const hay = [
            r.ordenPm04,
            r.material,
            r.serie,
            r.proveedor,
            r.statusOrden,
            r.notaEnvio,
            r.factura,
            r.observacion,
            r.causa,
            formatIsoEs(r.ingresoDanado),
            formatIsoEs(r.fechaDespacho),
            formatIsoEs(r.fechaIngresoReparado)
          ]
            .join(' ')
            .toLowerCase();
          if (hay.indexOf(q) === -1) return false;
        }
        return true;
      });
    }

    function renderMepModule() {
      const sum = computeMepSummary();
      const sidebarBadge = document.getElementById('sidebarMepBadge');
      if (sidebarBadge) sidebarBadge.textContent = String(sum.total);

      const totalEl = document.getElementById('mepMetricTotal');
      const totalSubEl = document.getElementById('mepMetricTotalSub');
      const inRepairEl = document.getElementById('mepMetricInRepair');
      const inRepairSubEl = document.getElementById('mepMetricInRepairSub');
      const overdueEl = document.getElementById('mepMetricOverdue');
      const overdueSubEl = document.getElementById('mepMetricOverdueSub');
      const retEl = document.getElementById('mepMetricReturned');
      const retSubEl = document.getElementById('mepMetricReturnedSub');
      const pendDispEl = document.getElementById('mepMetricPendingDispatch');

      if (totalEl) totalEl.textContent = String(sum.total);
      if (totalSubEl) totalSubEl.textContent = sum.libreCount + ' LIBRE · ' + sum.cerradaCount + ' CERRADA';
      if (inRepairEl) inRepairEl.textContent = String(sum.porRetornar);
      if (inRepairSubEl) {
        inRepairSubEl.textContent = sum.warn30 > 0
          ? sum.warn30 + ' entre 31 y 45 días'
          : 'Despachados a proveedor';
      }
      if (overdueEl) overdueEl.textContent = String(sum.overdue45);
      if (overdueSubEl) {
        overdueSubEl.textContent = sum.overdue45 > 0
          ? 'Superan plazo máx. 45 días'
          : 'Ninguno fuera de plazo';
      }
      if (retEl) retEl.textContent = String(sum.retornados);
      if (retSubEl) {
        retSubEl.textContent = sum.avgReturnDays !== null
          ? 'Promedio: ' + sum.avgReturnDays + ' días'
          : 'Con ingreso en planta';
      }
      if (pendDispEl) pendDispEl.textContent = String(sum.sinDespachar);

      document.querySelectorAll('[data-mep-filter]').forEach(function (btn) {
        const active = btn.getAttribute('data-mep-filter') === state.mepFilter;
        btn.classList.toggle('is-active', active);
      });

      document.querySelectorAll('[data-mep-order-status]').forEach(function (btn) {
        const active = btn.getAttribute('data-mep-order-status') === state.mepOrderStatus;
        btn.classList.toggle('is-active', active);
      });

      const ordAll = document.getElementById('mepOrderCountAll');
      const ordLibre = document.getElementById('mepOrderCountLibre');
      const ordCerrada = document.getElementById('mepOrderCountCerrada');
      if (ordAll) ordAll.textContent = String(sum.total);
      if (ordLibre) ordLibre.textContent = String(sum.libreCount);
      if (ordCerrada) ordCerrada.textContent = String(sum.cerradaCount);

      // Directorio superior A1:H6
      const dirCard = document.getElementById('mepDirectoryCard');
      const dirToggleBtn = document.getElementById('toggleMepDirectoryBtn');
      const dirToggleLbl = document.getElementById('toggleMepDirectoryLabel');
      const dirBody = document.getElementById('mepDirectoryBody');
      const dirBadge = document.getElementById('mepDirectoryCountBadge');
      const dirRows = (state.mepData && Array.isArray(state.mepData.directory)) ? state.mepData.directory : [];

      if (dirCard) dirCard.hidden = !state.mepDirectoryOpen;
      if (dirToggleBtn) dirToggleBtn.setAttribute('aria-expanded', state.mepDirectoryOpen ? 'true' : 'false');
      if (dirToggleLbl) {
        dirToggleLbl.textContent = state.mepDirectoryOpen
          ? 'Ocultar directorio acreedores'
          : 'Ver directorio acreedores (' + dirRows.length + ')';
      }
      if (dirBadge) dirBadge.textContent = dirRows.length + ' acreedores';

      if (dirBody) {
        dirBody.innerHTML = dirRows
          .map(function (d) {
            return (
              '<tr>' +
              '<td class="mep-acreedor-name tabular">' + escapeHtml(d.acreedor || '—') + '</td>' +
              '<td class="tabular">' +
              (d.solicitudPedido
                ? '<span class="mep-code-chip">' + escapeHtml(d.solicitudPedido) + '</span>'
                : '<span class="mep-muted-dash">—</span>') +
              '</td>' +
              '<td class="tabular">' +
              (d.pedidoServ
                ? '<span class="mep-code-chip">' + escapeHtml(d.pedidoServ) + '</span>'
                : '<span class="mep-muted-dash">—</span>') +
              '</td>' +
              '<td>' + (d.correo ? escapeHtml(d.correo) : '<span class="mep-muted-dash">—</span>') + '</td>' +
              '<td>' + (d.contacto ? escapeHtml(d.contacto) : '<span class="mep-muted-dash">—</span>') + '</td>' +
              '</tr>'
            );
          })
          .join('');
      }

      // Tarjetas resumen por Proveedor (I1:K6 en tiempo real)
      const provGrid = document.getElementById('mepProviderCardsGrid');
      if (provGrid) {
        provGrid.innerHTML = sum.providers
          .map(function (p) {
            const isAct = state.mepProvider === p.key;
            return (
              '<button type="button" class="mep-provider-card' + (isAct ? ' is-active' : '') + '" data-mep-provider-card="' + escapeHtml(p.key) + '">' +
              '<div class="mep-provider-top">' +
              '<span class="mep-provider-name" title="' + escapeHtml(p.label) + '">' + escapeHtml(p.label) + '</span>' +
              '<span class="mep-provider-total tabular">' + p.total + '</span>' +
              '</div>' +
              '<div class="mep-provider-meta tabular">' +
              '<span>LIBRE: <strong>' + p.libre + '</strong></span>' +
              (p.cerrada > 0 ? '<span>· CERRADA: <strong>' + p.cerrada + '</strong></span>' : '') +
              (p.porRetornar > 0 ? '<span>· Por retornar: <strong>' + p.porRetornar + '</strong></span>' : '') +
              (p.retornados > 0 ? '<span>· Retornados: <strong>' + p.retornados + '</strong></span>' : '') +
              '</div>' +
              '</button>'
            );
          })
          .join('');
      }

      // Selector desplegable de proveedor
      const provSelect = document.getElementById('mepProviderSelect');
      if (provSelect) {
        const optsHtml =
          '<option value="all">Todos los proveedores (' + sum.total + ')</option>' +
          sum.providers
            .map(function (p) {
              const sel = state.mepProvider === p.key ? ' selected' : '';
              return (
                '<option value="' + escapeHtml(p.key) + '"' + sel + '>' +
                escapeHtml(p.label) + ' (' + p.total + ')' +
                '</option>'
              );
            })
            .join('');
        provSelect.innerHTML = optsHtml;
        provSelect.value = state.mepProvider;
      }

      const hasActiveFilters =
        state.mepFilter !== 'all' ||
        state.mepOrderStatus !== 'all' ||
        state.mepProvider !== 'all' ||
        !!(state.mepSearchQuery && state.mepSearchQuery.trim());
      const resetBtn = document.getElementById('mepResetFiltersBtn');
      if (resetBtn) resetBtn.hidden = !hasActiveFilters;

      const clearSearchBtn = document.getElementById('mepClearSearchBtn');
      if (clearSearchBtn) clearSearchBtn.hidden = !(state.mepSearchQuery && state.mepSearchQuery.length > 0);

      // Visibilidad de secciones (Gráficas + Tabla)
      const analyticsSec = document.getElementById('mepAnalyticsSection');
      const tableSec = document.getElementById('mepTableSection');
      if (analyticsSec) analyticsSec.hidden = state.mepViewMode === 'table';
      if (tableSec) tableSec.hidden = state.mepViewMode === 'charts';

      document.querySelectorAll('[data-mep-view]').forEach(function (btn) {
        const active = btn.getAttribute('data-mep-view') === state.mepViewMode;
        btn.classList.toggle('is-active', active);
        btn.setAttribute('aria-selected', active ? 'true' : 'false');
      });

      const historiesMap = buildDynamicMotorHistories(sum.records);
      renderMepAnalyticsCharts(sum, historiesMap);

      // Tabla principal A10:N118
      const filtered = getFilteredMepRecords(sum.records);
      const showingEl = document.getElementById('mepShowingCount');
      if (showingEl) {
        showingEl.textContent = 'Mostrando ' + filtered.length + ' de ' + sum.total + ' registros';
      }

      const tbody = document.getElementById('mepTableBody');
      if (!tbody) return;

      if (!filtered.length) {
        tbody.innerHTML =
          '<tr><td colspan="16">' +
          '<div class="empty-state">' +
          '<strong>No hay registros MEP que coincidan con el filtro actual</strong>' +
          '<span>Prueba limpiando el filtro de proveedor, status o texto de búsqueda.</span>' +
          '</div>' +
          '</td></tr>';
        return;
      }

      tbody.innerHTML = filtered
        .map(function (r) {
          const ordCls = r.statusOrden === 'CERRADA' ? 'is-cerrada' : 'is-libre';
          const ordDot = r.statusOrden === 'CERRADA' ? 'dot-valid' : '';
          const mKey = (r.material || '') + '::' + (r.serie || '');
          const mh = historiesMap[mKey];

          let histCellHtml = '<span class="mep-muted-dash">—</span>';
          if (mh) {
            const winStats = evaluateMotorInWindow(mh, state.mepRepeatWindowDays);
            const isAlert = winStats.hasShortRepeat;
            const labelParts = [mh.totalVisits + (mh.totalVisits === 1 ? ' envío' : ' envíos')];
            if (isAlert && winStats.bestGap !== null) {
              labelParts.push(winStats.bestGap + 'd');
            }
            histCellHtml =
              '<button type="button" class="mep-history-jump-btn tabular' + (isAlert ? ' is-repeat-alert' : '') + '" data-mep-inspect-motor="' + escapeHtml(mKey) + '" title="Ver gráfica e historial completo de este motor">' +
              (mh.totalVisits > 1 ? '↻ ' : '') +
              escapeHtml(labelParts.join(' · ')) +
              '</button>';
          }

          let daysCellHtml = '';
          if (r.trackingState === 'retornados') {
            const dVal = r.repairDays !== null && r.repairDays !== undefined ? r.repairDays : 0;
            const pillCls = dVal > 45 ? 'pill-warning' : 'pill-valid';
            const dotCls = dVal > 45 ? 'dot-warning' : 'dot-valid';
            daysCellHtml =
              '<span class="status-pill ' + pillCls + ' tabular">' +
              '<span class="status-dot ' + dotCls + '"></span>' +
              dVal + (dVal === 1 ? ' día' : ' días') +
              '</span>';
          } else if (r.trackingState === 'por_retornar') {
            const pillCls = r.isOverdue45 ? 'pill-expired' : r.isWarn30 ? 'pill-warning' : 'pill-out_of_service';
            const dotCls = r.isOverdue45 ? 'dot-expired' : r.isWarn30 ? 'dot-warning' : 'dot-fs';
            const subCls = r.isOverdue45 ? ' is-danger' : r.isWarn30 ? ' is-warn' : '';
            daysCellHtml =
              '<div class="mep-days-stack">' +
              '<span class="status-pill ' + pillCls + '">' +
              '<span class="status-dot ' + dotCls + '"></span>' +
              'POR RETORNAR' +
              '</span>' +
              (r.elapsedDays !== null
                ? '<span class="mep-days-sub tabular' + subCls + '">' + r.elapsedDays + ' d desde despacho</span>'
                : '') +
              '</div>';
          } else {
            daysCellHtml = '<span class="mep-muted-dash">Sin despachar</span>';
          }

          const plazoTxt = r.plazoEntrega
            ? escapeHtml(r.plazoEntrega)
            : (r.isDispatched ? '<span class="mep-muted-dash tabular">Máx. 45 d</span>' : '<span class="mep-muted-dash">—</span>');

          return (
            '<tr class="' + (r.isOverdue45 ? 'is-overdue-row' : '') + '">' +
            '<td class="insp-row-num tabular">' + r.index + '</td>' +
            '<td class="tabular">' + (r.ingresoDanado ? formatIsoEs(r.ingresoDanado) : '<span class="mep-muted-dash">—</span>') + '</td>' +
            '<td class="tabular">' + (r.material ? escapeHtml(r.material) : '<span class="mep-muted-dash">—</span>') + '</td>' +
            '<td class="tabular">' + (r.serie ? escapeHtml(r.serie) : '<span class="mep-muted-dash">—</span>') + '</td>' +
            '<td>' + histCellHtml + '</td>' +
            '<td class="tabular mep-order-num">' + (r.ordenPm04 ? escapeHtml(r.ordenPm04) : '<span class="mep-muted-dash">—</span>') + '</td>' +
            '<td><span class="mep-order-pill ' + ordCls + '">' +
            (ordDot ? '<span class="status-dot ' + ordDot + '"></span>' : '') +
            escapeHtml(r.statusOrden || 'LIBRE') +
            '</span></td>' +
            '<td>' +
            (r.proveedor
              ? '<span class="mep-provider-pill">' + escapeHtml(r.proveedor) + '</span>'
              : '<span class="mep-muted-dash">Sin asignar</span>') +
            '</td>' +
            '<td class="tabular">' +
            (r.notaEnvio
              ? '<span class="mep-note-flag">' + escapeHtml(r.notaEnvio) + '</span>'
              : '<span class="mep-muted-dash">—</span>') +
            '</td>' +
            '<td class="tabular">' + (r.fechaDespacho ? formatIsoEs(r.fechaDespacho) : '<span class="mep-muted-dash">—</span>') + '</td>' +
            '<td>' + plazoTxt + '</td>' +
            '<td>' + daysCellHtml + '</td>' +
            '<td class="tabular">' + (r.fechaIngresoReparado ? formatIsoEs(r.fechaIngresoReparado) : '<span class="mep-muted-dash">—</span>') + '</td>' +
            '<td class="tabular">' + (r.factura ? escapeHtml(r.factura) : '<span class="mep-muted-dash">—</span>') + '</td>' +
            '<td>' + (r.observacion ? escapeHtml(r.observacion) : '<span class="mep-muted-dash">—</span>') + '</td>' +
            '<td>' + (r.causa ? escapeHtml(r.causa) : '<span class="mep-muted-dash">—</span>') + '</td>' +
            '</tr>'
          );
        })
        .join('');
    }

    function buildDynamicMotorHistories(currentRecords) {
      const base = (state.mepData && state.mepData.motorHistories) ? state.mepData.motorHistories : {};
      const out = {};
      Object.keys(base).forEach(function (k) {
        out[k] = base[k];
      });

      // Si se agregan nuevas filas en 26-27 dinámicamente, las integra al historial por Material + Serie
      currentRecords.forEach(function (r) {
        if (!r.material || !r.serie || r.material === 'SERVICIOS') return;
        const mKey = r.material + '::' + r.serie;
        if (!out[mKey]) {
          out[mKey] = {
            motorKey: mKey,
            material: r.material,
            serie: r.serie,
            totalVisits: 1,
            minGapDays: null,
            lastGapDays: null,
            recentMinGapDays: null,
            sameProviderShortRepeat: false,
            visits: [
              {
                ciclo: r.ciclo || '26-27',
                ordenPm04: r.ordenPm04,
                statusOrden: r.statusOrden,
                proveedor: r.proveedor,
                ingresoDanado: r.ingresoDanado,
                fechaDespacho: r.fechaDespacho,
                fechaIngresoReparado: r.fechaIngresoReparado,
                diasReparacion: r.repairDays,
                observacion: r.observacion,
                causa: r.causa,
                isCurrent2627: true
              }
            ]
          };
        }
      });
      return out;
    }

    function evaluateMotorInWindow(mh, windowDays) {
      const visits = Array.isArray(mh && mh.visits) ? mh.visits : [];
      let bestGap = null;
      let bestVisit = null;
      let sameProvInWindow = false;
      let recentCount = 0;

      for (let i = 1; i < visits.length; i++) {
        const v = visits[i];
        const refDate = v.fechaDespacho || v.ingresoDanado || '';
        const gap = v.daysSincePrevReturn;
        if (gap === null || gap === undefined) continue;
        // Evalúa reincidencias recientes (ciclos 24-25, 25-26 y 26-27, desde 2025 en adelante)
        if (refDate >= '2025-01-01' || v.isCurrent2627) {
          if (gap <= windowDays) {
            recentCount++;
            if (v.sameProviderRepeat) sameProvInWindow = true;
            if (bestGap === null || gap < bestGap) {
              bestGap = gap;
              bestVisit = v;
            }
          }
        }
      }

      return {
        hasShortRepeat: bestGap !== null && bestGap <= windowDays,
        bestGap: bestGap,
        bestVisit: bestVisit,
        sameProvInWindow: sameProvInWindow,
        shortEventsCount: recentCount
      };
    }

    function inspectMepMotor(motorKey, shouldScroll) {
      if (!motorKey) return;
      state.mepSelectedMotorKey = motorKey;
      if (state.mepViewMode === 'table') {
        state.mepViewMode = 'both';
      }
      renderMepModule();
      if (shouldScroll) {
        const card = document.getElementById('mepMotorHistoryCard');
        if (card && typeof card.scrollIntoView === 'function') {
          card.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
        }
      }
    }

    function renderMepAnalyticsCharts(sum, historiesMap) {
      const allMotors = Object.keys(historiesMap).map(function (k) { return historiesMap[k]; });
      const winDays = state.mepRepeatWindowDays || 90;

      const motorsWithHistoryCount = allMotors.filter(function (m) { return m.totalVisits > 1; }).length;

      // 1. Lista de motores con reincidencia en corto periodo (<= winDays)
      const shortCandidates = [];
      allMotors.forEach(function (m) {
        if (m.totalVisits <= 1) return;
        const ev = evaluateMotorInWindow(m, winDays);
        if (!ev.hasShortRepeat) return;
        if (state.mepSameProviderOnly && !ev.sameProvInWindow) return;

        // Si el filtro "Solo mismo proveedor" está activo, buscar el menor intervalo al mismo proveedor
        let chosenVisit = ev.bestVisit;
        let chosenGap = ev.bestGap;
        if (state.mepSameProviderOnly) {
          m.visits.forEach(function (v) {
            const refD = v.fechaDespacho || v.ingresoDanado || '';
            if ((refD >= '2025-01-01' || v.isCurrent2627) && v.sameProviderRepeat && v.daysSincePrevReturn !== undefined && v.daysSincePrevReturn <= winDays) {
              if (!chosenVisit || !chosenVisit.sameProviderRepeat || v.daysSincePrevReturn < chosenGap) {
                chosenVisit = v;
                chosenGap = v.daysSincePrevReturn;
              }
            }
          });
        }

        shortCandidates.push({
          motor: m,
          gap: chosenGap,
          visit: chosenVisit,
          sameProv: !!(chosenVisit && chosenVisit.sameProviderRepeat)
        });
      });

      shortCandidates.sort(function (a, b) {
        return a.gap - b.gap || b.motor.totalVisits - a.motor.totalVisits;
      });

      // Asegurar motor seleccionado válido
      if (!state.mepSelectedMotorKey || !historiesMap[state.mepSelectedMotorKey]) {
        state.mepSelectedMotorKey = shortCandidates.length > 0
          ? shortCandidates[0].motor.motorKey
          : (allMotors[0] ? allMotors[0].motorKey : '');
      }

      const quickSummaryEl = document.getElementById('mepRepeatQuickSummary');
      if (quickSummaryEl) {
        quickSummaryEl.textContent =
          motorsWithHistoryCount +
          ' motores con historial previo · ' +
          shortCandidates.length +
          ' reincidentes ≤ ' +
          winDays +
          ' días';
      }

      document.querySelectorAll('[data-mep-window]').forEach(function (btn) {
        const val = parseInt(btn.getAttribute('data-mep-window'), 10);
        btn.classList.toggle('is-active', val === winDays);
      });

      const sameProvChk = document.getElementById('mepSameProviderOnlyChk');
      if (sameProvChk) sameProvChk.checked = !!state.mepSameProviderOnly;

      const badgeEl = document.getElementById('mepShortRepeatCountBadge');
      if (badgeEl) {
        badgeEl.textContent = shortCandidates.length + (shortCandidates.length === 1 ? ' motor' : ' motores');
        badgeEl.className = 'status-pill tabular ' + (shortCandidates.length > 0 ? 'pill-critical' : 'pill-valid');
      }

      const shortChartEl = document.getElementById('mepShortRepeatChart');
      if (shortChartEl) {
        if (!shortCandidates.length) {
          shortChartEl.innerHTML =
            '<div class="empty-state" style="padding:24px 14px;">' +
            '<strong>Sin reincidencias en ≤ ' + winDays + ' días' + (state.mepSameProviderOnly ? ' con el mismo proveedor' : '') + '</strong>' +
            '<span>Amplía el rango de días o desmarca el filtro de mismo proveedor para explorar más intervalos.</span>' +
            '</div>';
        } else {
          shortChartEl.innerHTML = shortCandidates
            .map(function (item) {
              const m = item.motor;
              const v = item.visit || {};
              const pct = Math.max(8, Math.min(100, Math.round((item.gap / winDays) * 100)));
              const fillCls = item.gap <= 45 ? 'is-critical' : item.gap <= 90 ? 'is-warning' : 'is-primary';
              const pillCls = item.gap <= 45 ? 'pill-expired' : item.gap <= 90 ? 'pill-warning' : 'pill-out_of_service';
              const isSel = state.mepSelectedMotorKey === m.motorKey;

              const provBadge = item.sameProv
                ? '<span class="mep-same-prov-tag">↻ MISMO TALLER: ' + escapeHtml(v.proveedor || 'S/P') + '</span>'
                : '<span class="mep-diff-prov-tag">' + escapeHtml((v.prevProvider || 'S/P') + ' → ' + (v.proveedor || 'Sin asignar')) + '</span>';

              return (
                '<button type="button" class="mep-repeat-bar-item' + (isSel ? ' is-selected' : '') + '" data-mep-inspect-motor="' + escapeHtml(m.motorKey) + '">' +
                '<div class="mep-repeat-top">' +
                '<span class="mep-repeat-motor-id tabular">' +
                'Mat. ' + escapeHtml(m.material) + ' · Serie ' + escapeHtml(m.serie) +
                '</span>' +
                '<span class="mep-repeat-badges">' +
                provBadge +
                '<span class="status-pill ' + pillCls + ' tabular">Reincidió en ' + item.gap + ' d</span>' +
                '</span>' +
                '</div>' +
                '<div class="mep-bar-track" aria-hidden="true">' +
                '<div class="mep-bar-fill ' + fillCls + '" style="width:' + pct + '%;"></div>' +
                '</div>' +
                '<div class="mep-repeat-meta tabular">' +
                '<span>Ciclo ' + escapeHtml(v.ciclo || '26-27') + (v.ordenPm04 ? ' · PM04 ' + escapeHtml(v.ordenPm04) : '') + '</span>' +
                '<span><strong>' + m.totalVisits + '</strong> renovaciones acumuladas</span>' +
                '</div>' +
                '</button>'
              );
            })
            .join('');
        }
      }

      // 2. Inspector y Gráfica SVG del Motor Seleccionado
      renderSelectedMotorInspector(allMotors, historiesMap[state.mepSelectedMotorKey], winDays);

      // 3. Top 10 Motores con Más Renovaciones Acumuladas
      const topMotorsEl = document.getElementById('mepTopMotorsChart');
      if (topMotorsEl) {
        const ranked = allMotors
          .slice()
          .sort(function (a, b) {
            return b.totalVisits - a.totalVisits || (a.minGapDays || 99999) - (b.minGapDays || 99999);
          })
          .slice(0, 9);
        const maxVisits = ranked.length > 0 ? Math.max(1, ranked[0].totalVisits) : 1;

        topMotorsEl.innerHTML = ranked
          .map(function (m) {
            const pct = Math.max(10, Math.round((m.totalVisits / maxVisits) * 100));
            const isSel = state.mepSelectedMotorKey === m.motorKey;
            const ev = evaluateMotorInWindow(m, winDays);
            const barCls = ev.hasShortRepeat ? 'is-critical' : m.totalVisits >= 10 ? 'is-warning' : 'is-primary';
            return (
              '<button type="button" class="mep-rank-row' + (isSel ? ' is-selected' : '') + '" data-mep-inspect-motor="' + escapeHtml(m.motorKey) + '">' +
              '<div class="mep-rank-top tabular">' +
              '<span class="mep-rank-label">Mat. ' + escapeHtml(m.material) + ' · Serie ' + escapeHtml(m.serie) + '</span>' +
              '<span class="mep-rank-val">' + m.totalVisits + ' envíos' + (m.minGapDays !== null ? ' (mín. ' + m.minGapDays + 'd)' : '') + '</span>' +
              '</div>' +
              '<div class="mep-bar-track" aria-hidden="true">' +
              '<div class="mep-bar-fill ' + barCls + '" style="width:' + pct + '%;"></div>' +
              '</div>' +
              '</button>'
            );
          })
          .join('');
      }

      // 4. Desempeño y Cumplimiento de Plazo (45 días) por Proveedor en 26-27
      const provStackEl = document.getElementById('mepProviderStackChart');
      if (provStackEl) {
        const activeProvs = sum.providers.filter(function (p) { return p.key !== '__UNASSIGNED__'; });
        const maxProvTotal = activeProvs.reduce(function (mx, p) { return Math.max(mx, p.total); }, 1);

        const rowsHtml = activeProvs
          .map(function (p) {
            const onTimeInShop = Math.max(0, p.porRetornar - p.overdue45);
            const totalScalePct = Math.max(18, Math.round((p.total / maxProvTotal) * 100));
            const retPct = p.total > 0 ? (p.retornados / p.total) * 100 : 0;
            const okShopPct = p.total > 0 ? (onTimeInShop / p.total) * 100 : 0;
            const overPct = p.total > 0 ? (p.overdue45 / p.total) * 100 : 0;

            return (
              '<div class="mep-stack-row tabular">' +
              '<div class="mep-rank-top">' +
              '<span class="mep-rank-label">' + escapeHtml(p.label) + '</span>' +
              '<span class="mep-rank-val">' + p.total + ' eq. (' + p.retornados + ' ret. · ' + p.overdue45 + ' &gt;45d)</span>' +
              '</div>' +
              '<div style="width:' + totalScalePct + '%;">' +
              '<div class="mep-stack-bar" title="Retornados: ' + p.retornados + ' | En plazo: ' + onTimeInShop + ' | >45 días: ' + p.overdue45 + '">' +
              (retPct > 0 ? '<span class="mep-stack-seg" style="width:' + retPct + '%;background:#16A34A;"></span>' : '') +
              (okShopPct > 0 ? '<span class="mep-stack-seg" style="width:' + okShopPct + '%;background:#0051BA;"></span>' : '') +
              (overPct > 0 ? '<span class="mep-stack-seg" style="width:' + overPct + '%;background:#DC2626;"></span>' : '') +
              '</div>' +
              '</div>' +
              '</div>'
            );
          })
          .join('');

        provStackEl.innerHTML =
          rowsHtml +
          '<div class="mep-chart-legend">' +
          '<span class="mep-legend-item"><span class="mep-legend-swatch" style="background:#16A34A;"></span>Retornados</span>' +
          '<span class="mep-legend-item"><span class="mep-legend-swatch" style="background:#0051BA;"></span>En taller ≤ 45d</span>' +
          '<span class="mep-legend-item"><span class="mep-legend-swatch" style="background:#DC2626;"></span>Exceden 45d</span>' +
          '</div>';
      }

      // 5. Flujo Mensual 26-27 (SVG Columnas Agrupadas) y Causas de Daño
      const monthlyCausesEl = document.getElementById('mepMonthlyAndCausesChart');
      if (monthlyCausesEl) {
        const monthMap = {};
        const causeMap = {};

        sum.records.forEach(function (r) {
          if (r.fechaDespacho) {
            const ymD = r.fechaDespacho.slice(0, 7);
            if (!monthMap[ymD]) monthMap[ymD] = { desp: 0, ret: 0 };
            monthMap[ymD].desp++;
          }
          if (r.fechaIngresoReparado) {
            const ymR = r.fechaIngresoReparado.slice(0, 7);
            if (!monthMap[ymR]) monthMap[ymR] = { desp: 0, ret: 0 };
            monthMap[ymR].ret++;
          }
          if (r.causa) {
            const cKey = r.causa.trim().toUpperCase();
            causeMap[cKey] = (causeMap[cKey] || 0) + 1;
          }
        });

        const monthKeys = Object.keys(monthMap).sort();
        const maxMonthVal = monthKeys.reduce(function (mx, k) {
          return Math.max(mx, monthMap[k].desp, monthMap[k].ret);
        }, 1);

        const shortMonths = ['Ene', 'Feb', 'Mar', 'Abr', 'May', 'Jun', 'Jul', 'Ago', 'Sep', 'Oct', 'Nov', 'Dic'];
        const svgW = 340;
        const svgH = 132;
        const baseY = 104;
        const maxBarH = 74;
        const slotW = monthKeys.length > 0 ? Math.floor((svgW - 24) / monthKeys.length) : 76;

        const barsSvg = monthKeys
          .map(function (ym, idx) {
            const dCount = monthMap[ym].desp;
            const rCount = monthMap[ym].ret;
            const dH = dCount > 0 ? Math.max(5, Math.round((dCount / maxMonthVal) * maxBarH)) : 0;
            const rH = rCount > 0 ? Math.max(5, Math.round((rCount / maxMonthVal) * maxBarH)) : 0;
            const cx = 16 + idx * slotW + Math.floor(slotW / 2);
            const p = ym.split('-');
            const mLbl = (shortMonths[parseInt(p[1], 10) - 1] || p[1]) + ' ' + p[0].slice(2);

            return (
              '<g>' +
              (dH > 0
                ? '<rect x="' + (cx - 17) + '" y="' + (baseY - dH) + '" width="15" height="' + dH + '" rx="3" fill="#0051BA"></rect>' +
                  '<text x="' + (cx - 9.5) + '" y="' + (baseY - dH - 4) + '" text-anchor="middle" font-size="10" font-weight="600" fill="#0F1D35">' + dCount + '</text>'
                : '') +
              (rH > 0
                ? '<rect x="' + (cx + 2) + '" y="' + (baseY - rH) + '" width="15" height="' + rH + '" rx="3" fill="#16A34A"></rect>' +
                  '<text x="' + (cx + 9.5) + '" y="' + (baseY - rH - 4) + '" text-anchor="middle" font-size="10" font-weight="600" fill="#14532D">' + rCount + '</text>'
                : '') +
              '<text x="' + cx + '" y="' + (baseY + 16) + '" text-anchor="middle" font-size="10.5" fill="#465875">' + escapeHtml(mLbl) + '</text>' +
              '</g>'
            );
          })
          .join('');

        const monthlySvg =
          '<svg class="mep-svg-chart tabular" viewBox="0 0 ' + svgW + ' ' + svgH + '" role="img" aria-label="Despachos y retornos mensuales">' +
          '<line x1="10" y1="' + baseY + '" x2="' + (svgW - 10) + '" y2="' + baseY + '" stroke="#D5E3F8" stroke-width="1"></line>' +
          barsSvg +
          '</svg>' +
          '<div class="mep-chart-legend">' +
          '<span class="mep-legend-item"><span class="mep-legend-swatch" style="background:#0051BA;"></span>Despachados</span>' +
          '<span class="mep-legend-item"><span class="mep-legend-swatch" style="background:#16A34A;"></span>Retornados</span>' +
          '</div>';

        const causesSorted = Object.keys(causeMap)
          .map(function (k) { return { name: k, count: causeMap[k] }; })
          .sort(function (a, b) { return b.count - a.count; });
        const maxCause = causesSorted.length > 0 ? causesSorted[0].count : 1;

        const causesHtml =
          '<div class="mep-causes-divider">Causas de falla diagnosticadas (26-27)</div>' +
          causesSorted
            .slice(0, 4)
            .map(function (c) {
              const pct = Math.max(10, Math.round((c.count / maxCause) * 100));
              return (
                '<div class="mep-stack-row tabular">' +
                '<div class="mep-rank-top">' +
                '<span class="mep-rank-label" title="' + escapeHtml(c.name) + '">' + escapeHtml(c.name) + '</span>' +
                '<span class="mep-rank-val">' + c.count + '</span>' +
                '</div>' +
                '<div class="mep-bar-track"><div class="mep-bar-fill is-primary" style="width:' + pct + '%;"></div></div>' +
                '</div>'
              );
            })
            .join('');

        monthlyCausesEl.innerHTML = monthlySvg + causesHtml;
      }
    }

    function renderSelectedMotorInspector(allMotors, selectedMotor, winDays) {
      const selEl = document.getElementById('mepMotorSelect');
      const badgeEl = document.getElementById('mepSelectedMotorVisitsBadge');
      const kpiEl = document.getElementById('mepMotorKpiStrip');
      const svgWrap = document.getElementById('mepMotorSvgChartWrap');
      const listEl = document.getElementById('mepMotorTimelineList');

      if (!selectedMotor) return;

      if (selEl) {
        const sortedForPicker = allMotors.slice().sort(function (a, b) {
          const ea = evaluateMotorInWindow(a, winDays);
          const eb = evaluateMotorInWindow(b, winDays);
          if (ea.hasShortRepeat !== eb.hasShortRepeat) return ea.hasShortRepeat ? -1 : 1;
          if (ea.hasShortRepeat && eb.hasShortRepeat && ea.bestGap !== eb.bestGap) return ea.bestGap - eb.bestGap;
          if (b.totalVisits !== a.totalVisits) return b.totalVisits - a.totalVisits;
          return a.motorKey.localeCompare(b.motorKey);
        });

        selEl.innerHTML = sortedForPicker
          .map(function (m) {
            const ev = evaluateMotorInWindow(m, winDays);
            const flag = ev.hasShortRepeat ? ' [Reincidencia ' + ev.bestGap + 'd]' : '';
            const sel = m.motorKey === selectedMotor.motorKey ? ' selected' : '';
            return (
              '<option value="' + escapeHtml(m.motorKey) + '"' + sel + '>' +
              'Mat. ' + escapeHtml(m.material) + ' · Serie ' + escapeHtml(m.serie) + ' (' + m.totalVisits + (m.totalVisits === 1 ? ' envío' : ' envíos') + ')' + flag +
              '</option>'
            );
          })
          .join('');
        selEl.value = selectedMotor.motorKey;
      }

      const visits = Array.isArray(selectedMotor.visits) ? selectedMotor.visits : [];
      if (badgeEl) {
        badgeEl.textContent = visits.length + (visits.length === 1 ? ' envío registrado' : ' envíos históricos');
      }

      // Calcular proveedor más frecuente y repeticiones al mismo proveedor
      const provCounts = {};
      let sameProvRepeatsCount = 0;
      visits.forEach(function (v) {
        if (v.proveedor) provCounts[v.proveedor] = (provCounts[v.proveedor] || 0) + 1;
        if (v.sameProviderRepeat) sameProvRepeatsCount++;
      });
      const topProvEntry = Object.keys(provCounts)
        .map(function (k) { return { name: k, count: provCounts[k] }; })
        .sort(function (a, b) { return b.count - a.count; })[0];

      if (kpiEl) {
        const firstCycle = visits[0] ? visits[0].ciclo : '26-27';
        const minGap = selectedMotor.minGapDays;
        const isDangerGap = minGap !== null && minGap <= winDays;

        kpiEl.innerHTML =
          '<div class="mep-motor-kpi-cell">' +
          '<span class="mep-motor-kpi-val">' + visits.length + (visits.length === 1 ? ' renovación' : ' renovaciones') + '</span>' +
          '<span class="mep-motor-kpi-lbl">Desde ciclo ' + escapeHtml(firstCycle) + ' hasta 26-27</span>' +
          '</div>' +
          '<div class="mep-motor-kpi-cell">' +
          '<span class="mep-motor-kpi-val' + (isDangerGap ? ' is-danger' : '') + '">' +
          (minGap !== null ? minGap + ' días' : 'Único registro') +
          '</span>' +
          '<span class="mep-motor-kpi-lbl">Menor duración en planta tras entrega</span>' +
          '</div>' +
          '<div class="mep-motor-kpi-cell">' +
          '<span class="mep-motor-kpi-val" title="' + escapeHtml(topProvEntry ? topProvEntry.name : 'Sin asignar') + '">' +
          escapeHtml(topProvEntry ? topProvEntry.name + ' (' + topProvEntry.count + ')' : 'Sin asignar') +
          '</span>' +
          '<span class="mep-motor-kpi-lbl">' +
          (sameProvRepeatsCount > 0 ? sameProvRepeatsCount + ' envío(s) seguido(s) al mismo taller' : 'Taller externo principal') +
          '</span>' +
          '</div>';
      }

      // Gráfica SVG de intervalos en planta por cada renovación del motor
      if (svgWrap) {
        const colW = 54;
        const svgW = Math.max(460, visits.length * colW + 44);
        const svgH = 166;
        const baseY = 126;
        const maxBarH = 92;
        const capDays = Math.max(winDays * 2, 240);
        const threshH = Math.round((winDays / capDays) * maxBarH);
        const threshY = baseY - threshH;

        const colsSvg = visits
          .map(function (v, idx) {
            const cx = 28 + idx * colW + Math.floor(colW / 2);
            const gap = v.daysSincePrevReturn;
            let barH = 22;
            let fill = '#93C5FD';
            let topLbl = '1er env.';
            let topFill = '#465875';

            if (idx > 0 && gap !== undefined && gap !== null) {
              const clamped = Math.min(capDays, Math.max(10, gap));
              barH = Math.max(10, Math.round((clamped / capDays) * maxBarH));
              if (gap <= 45 || (gap <= winDays && v.sameProviderRepeat)) {
                fill = '#DC2626';
                topFill = '#991B1B';
              } else if (gap <= winDays) {
                fill = '#D97706';
                topFill = '#92400E';
              } else {
                fill = '#0051BA';
                topFill = '#0F1D35';
              }
              topLbl = gap + 'd';
            } else if (idx > 0) {
              topLbl = 'S/F';
            }

            const shortProv = (v.proveedor || 'S/P').slice(0, 7);
            return (
              '<g>' +
              '<rect x="' + (cx - 14) + '" y="' + (baseY - barH) + '" width="28" height="' + barH + '" rx="5" fill="' + fill + '"></rect>' +
              '<text x="' + cx + '" y="' + (baseY - barH - 6) + '" text-anchor="middle" font-size="10" font-weight="600" fill="' + topFill + '">' +
              escapeHtml(topLbl) +
              '</text>' +
              '<text x="' + cx + '" y="' + (baseY + 14) + '" text-anchor="middle" font-size="10" font-weight="600" fill="#0F1D35">' +
              escapeHtml(v.ciclo || '') +
              '</text>' +
              '<text x="' + cx + '" y="' + (baseY + 27) + '" text-anchor="middle" font-size="9" fill="#5C6F8C">' +
              escapeHtml(shortProv) +
              '</text>' +
              '</g>'
            );
          })
          .join('');

        svgWrap.innerHTML =
          '<svg class="mep-svg-chart tabular" viewBox="0 0 ' + svgW + ' ' + svgH + '" role="img" aria-label="Evolución de intervalos entre reparaciones del motor">' +
          '<line x1="14" y1="' + threshY + '" x2="' + (svgW - 14) + '" y2="' + threshY + '" stroke="#FDA4AF" stroke-width="1.2" stroke-dasharray="4 3"></line>' +
          '<text x="' + (svgW - 16) + '" y="' + (threshY - 4) + '" text-anchor="end" font-size="9.5" font-weight="500" fill="#9F1239">Umbral alerta: ' + winDays + 'd</text>' +
          '<line x1="14" y1="' + baseY + '" x2="' + (svgW - 14) + '" y2="' + baseY + '" stroke="#D5E3F8" stroke-width="1"></line>' +
          colsSvg +
          '</svg>' +
          '<div class="mep-chart-legend">' +
          '<span class="mep-legend-item"><span class="mep-legend-swatch" style="background:#DC2626;"></span>Reincidencia crítica (≤45d o mismo taller)</span>' +
          '<span class="mep-legend-item"><span class="mep-legend-swatch" style="background:#D97706;"></span>Reincidencia ≤ ' + winDays + 'd</span>' +
          '<span class="mep-legend-item"><span class="mep-legend-swatch" style="background:#0051BA;"></span>Duración normal (&gt;' + winDays + 'd)</span>' +
          '</div>';
      }

      // Lista cronológica detallada (de la orden más reciente 26-27 hacia atrás)
      if (listEl) {
        const reversed = visits.slice().reverse();
        listEl.innerHTML = reversed
          .map(function (v) {
            let gapBanner = '';
            if (v.daysSincePrevReturn !== undefined && v.daysSincePrevReturn !== null) {
              const g = v.daysSincePrevReturn;
              const cls = g <= 60 ? ' is-short' : g <= winDays ? ' is-medium' : '';
              const provNote = v.sameProviderRepeat
                ? ' · Repitió en el MISMO PROVEEDOR (' + (v.proveedor || '') + ')'
                : (v.prevProvider && v.proveedor ? ' · ' + v.prevProvider + ' → ' + v.proveedor : '');
              gapBanner =
                '<div class="mep-timeline-gap-alert tabular' + cls + '">' +
                'Duró ' + g + (g === 1 ? ' día' : ' días') + ' en planta desde el retorno anterior' + escapeHtml(provNote) +
                '</div>';
            }

            const dateFlow =
              'Ingreso dañado: ' + (v.ingresoDanado ? formatIsoEs(v.ingresoDanado) : '—') +
              ' · Despacho: ' + (v.fechaDespacho ? formatIsoEs(v.fechaDespacho) : '—') +
              ' · Retorno: ' + (v.fechaIngresoReparado ? formatIsoEs(v.fechaIngresoReparado) : 'Por retornar');

            const repairTag = v.diasReparacion !== null && v.diasReparacion !== undefined
              ? ' (' + v.diasReparacion + 'd en taller)'
              : '';

            const extraNotes = [v.causa, v.observacion].filter(Boolean).join(' · ');

            return (
              '<div class="mep-timeline-visit' + (v.isCurrent2627 ? ' is-current-cycle' : '') + '">' +
              '<div class="mep-timeline-visit-top tabular">' +
              '<span class="mep-timeline-cycle-tag">Ciclo ' + escapeHtml(v.ciclo || '26-27') + (v.ordenPm04 ? ' · PM04 ' + escapeHtml(v.ordenPm04) : '') + '</span>' +
              '<span class="mep-provider-pill">' + escapeHtml(v.proveedor || 'Sin proveedor') + escapeHtml(repairTag) + '</span>' +
              '</div>' +
              '<div class="mep-days-sub tabular" style="font-size:11.5px;">' + escapeHtml(dateFlow) + '</div>' +
              (extraNotes ? '<div class="mep-days-sub" style="color:var(--ink-charcoal);">' + escapeHtml(extraNotes) + '</div>' : '') +
              gapBanner +
              '</div>'
            );
          })
          .join('');
      }
    }

    function exportFilteredMepCsv() {
      const sum = computeMepSummary();
      const filtered = getFilteredMepRecords(sum.records);
      const headers = [
        'N°',
        'INGRESO V_DAÑADO',
        'MATERIAL',
        'N° DE SERIE',
        'ORDEN PM04',
        'STATUS DE ORDEN',
        'PROVEEDORES',
        'NOTA DE ENVIO',
        'FECHA DE DESPACHO',
        'PLAZO DE ENTREGA',
        'DIAS EN REPARACION',
        'FECHA DE INGRESO (V_REPARADO)',
        '# FACTURA',
        'OBSERVACION',
        'CAUSA'
      ];

      function csvCell(v) {
        const s = String(v === null || v === undefined ? '' : v);
        if (/[",\n;]/.test(s)) return '"' + s.replace(/"/g, '""') + '"';
        return s;
      }

      const lines = [headers.map(csvCell).join(';')];
      filtered.forEach(function (r) {
        let diasTxt = 'SIN DESPACHAR';
        if (r.trackingState === 'retornados') {
          diasTxt = String(r.repairDays !== null ? r.repairDays : '');
        } else if (r.trackingState === 'por_retornar') {
          diasTxt = 'POR RETORNAR' + (r.elapsedDays !== null ? ' (' + r.elapsedDays + 'd)' : '');
        }
        lines.push(
          [
            r.index,
            r.ingresoDanado ? formatIsoEs(r.ingresoDanado) : '',
            r.material,
            r.serie,
            r.ordenPm04,
            r.statusOrden,
            r.proveedor,
            r.notaEnvio,
            r.fechaDespacho ? formatIsoEs(r.fechaDespacho) : '',
            r.plazoEntrega || 'Max. 45 días',
            diasTxt,
            r.fechaIngresoReparado ? formatIsoEs(r.fechaIngresoReparado) : '',
            r.factura,
            r.observacion,
            r.causa
          ]
            .map(csvCell)
            .join(';')
        );
      });

      const blob = new Blob(['\uFEFF' + lines.join('\r\n')], { type: 'text/csv;charset=utf-8;' });
      triggerBlobDownload(blob, 'GESTION_RENOVACION_MEP_26_27.csv');
      showToast('Exportados ' + filtered.length + ' registros MEP a CSV.');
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
      const calActions = document.getElementById('calendarTopbarActions');
      const inspActions = document.getElementById('inspeccionTopbarActions');
      const mepActions = document.getElementById('mepTopbarActions');
      const modTaller = document.getElementById('moduleTaller');
      const modCal = document.getElementById('moduleCalendario');
      const modInsp = document.getElementById('moduleInspeccion');
      const modMep = document.getElementById('moduleMep');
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

      const titlesMap = {
        taller: 'Taller Principal de Renovación MTM',
        calendario: 'Calendario de Certificaciones',
        inspeccion: 'Inspección de Seguridad Taller Principal',
        mep: 'Gestión Renovación MEP'
      };
      const titleText = titlesMap[mod] || titlesMap.taller;

      if (headingEl) headingEl.textContent = titleText;
      if (tallerSub) tallerSub.hidden = mod !== 'taller';
      if (calSub) calSub.hidden = mod !== 'calendario';
      if (inspSub) inspSub.hidden = mod !== 'inspeccion';
      if (mepSub) mepSub.hidden = mod !== 'mep';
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
      if (modName !== 'taller' && modName !== 'calendario' && modName !== 'inspeccion' && modName !== 'mep') return;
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
          setActiveModule(tab.getAttribute('data-module'));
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
          const mepOrderRow = e.target.closest('[data-taller-mep-order]');
          if (mepOrderRow) {
            const ord = mepOrderRow.getAttribute('data-taller-mep-order') || '';
            state.mepFilter = 'all';
            state.mepOrderStatus = 'all';
            state.mepProvider = 'all';
            state.mepSearchQuery = ord;
            const searchIn = document.getElementById('mepSearchInput');
            if (searchIn) searchIn.value = ord;
            setActiveModule('mep');
            return;
          }
          const openModBtn = e.target.closest('[data-open-module]');
          if (openModBtn) {
            setActiveModule(openModBtn.getAttribute('data-open-module'));
          }
        });
      }

      // Eventos Pestaña 4: Gestión Renovación MEP 26-27
      document.querySelectorAll('[data-mep-filter]').forEach(function (btn) {
        btn.addEventListener('click', function () {
          state.mepFilter = btn.getAttribute('data-mep-filter') || 'all';
          renderMepModule();
        });
      });

      document.querySelectorAll('[data-mep-order-status]').forEach(function (btn) {
        btn.addEventListener('click', function () {
          state.mepOrderStatus = btn.getAttribute('data-mep-order-status') || 'all';
          renderMepModule();
        });
      });

      const mepProvGrid = document.getElementById('mepProviderCardsGrid');
      if (mepProvGrid) {
        mepProvGrid.addEventListener('click', function (e) {
          const card = e.target.closest('[data-mep-provider-card]');
          if (!card) return;
          const key = card.getAttribute('data-mep-provider-card') || 'all';
          state.mepProvider = state.mepProvider === key ? 'all' : key;
          renderMepModule();
        });
      }

      const mepProvSelect = document.getElementById('mepProviderSelect');
      if (mepProvSelect) {
        mepProvSelect.addEventListener('change', function () {
          state.mepProvider = mepProvSelect.value || 'all';
          renderMepModule();
        });
      }

      const mepSearchInput = document.getElementById('mepSearchInput');
      if (mepSearchInput) {
        mepSearchInput.addEventListener('input', function () {
          state.mepSearchQuery = mepSearchInput.value || '';
          renderMepModule();
        });
      }

      const mepClearSearchBtn = document.getElementById('mepClearSearchBtn');
      if (mepClearSearchBtn) {
        mepClearSearchBtn.addEventListener('click', function () {
          state.mepSearchQuery = '';
          if (mepSearchInput) {
            mepSearchInput.value = '';
            mepSearchInput.focus();
          }
          renderMepModule();
        });
      }

      const mepResetFiltersBtn = document.getElementById('mepResetFiltersBtn');
      if (mepResetFiltersBtn) {
        mepResetFiltersBtn.addEventListener('click', function () {
          state.mepFilter = 'all';
          state.mepOrderStatus = 'all';
          state.mepProvider = 'all';
          state.mepSearchQuery = '';
          if (mepSearchInput) mepSearchInput.value = '';
          renderMepModule();
        });
      }

      const toggleMepDirBtn = document.getElementById('toggleMepDirectoryBtn');
      if (toggleMepDirBtn) {
        toggleMepDirBtn.addEventListener('click', function () {
          state.mepDirectoryOpen = !state.mepDirectoryOpen;
          renderMepModule();
        });
      }

      const exportMepCsvBtn = document.getElementById('exportMepCsvBtn');
      if (exportMepCsvBtn) {
        exportMepCsvBtn.addEventListener('click', exportFilteredMepCsv);
      }

      // Controles del apartado de gráficas e historial por motor (MEP)
      document.querySelectorAll('[data-mep-view]').forEach(function (btn) {
        btn.addEventListener('click', function () {
          state.mepViewMode = btn.getAttribute('data-mep-view') || 'both';
          renderMepModule();
        });
      });

      document.querySelectorAll('[data-mep-window]').forEach(function (btn) {
        btn.addEventListener('click', function () {
          state.mepRepeatWindowDays = parseInt(btn.getAttribute('data-mep-window'), 10) || 90;
          renderMepModule();
        });
      });

      const mepSameProvChk = document.getElementById('mepSameProviderOnlyChk');
      if (mepSameProvChk) {
        mepSameProvChk.addEventListener('change', function () {
          state.mepSameProviderOnly = !!mepSameProvChk.checked;
          renderMepModule();
        });
      }

      const mepMotorSelect = document.getElementById('mepMotorSelect');
      if (mepMotorSelect) {
        mepMotorSelect.addEventListener('change', function () {
          if (mepMotorSelect.value) {
            inspectMepMotor(mepMotorSelect.value, false);
          }
        });
      }

      const modMepEl = document.getElementById('moduleMep');
      if (modMepEl) {
        modMepEl.addEventListener('click', function (e) {
          const motorBtn = e.target.closest('[data-mep-inspect-motor]');
          if (!motorBtn) return;
          const mKey = motorBtn.getAttribute('data-mep-inspect-motor');
          const fromTable = !!motorBtn.closest('#mepTableBody');
          inspectMepMotor(mKey, fromTable);
        });
      }
      document.addEventListener('keydown', function (e) {
        if (e.key === 'Escape' && state.mobileSidebarOpen) {
          state.mobileSidebarOpen = false;
          syncModuleAndSidebarUi();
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