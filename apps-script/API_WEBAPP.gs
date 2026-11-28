/**
 * API_WEBAPP.gs — Control de Proyectos Outside Co.
 * Backend bidireccional (doGet + doPost) para Google Sheets, Gmail y Calendar.
 *
 * Cómo publicar:
 * 1. Abre tu Google Sheet -> Extensiones -> Apps Script.
 * 2. Pega este archivo y guarda.
 * 3. Implementar -> Nueva implementación -> Aplicación web.
 *    - Ejecutar como: Yo
 *    - Quién tiene acceso: Según tu política interna
 * 4. Copia la URL (/exec) y pégala en el modal "</> Apps Script" del portal.
 */

const SHEET_SCHEMAS = {
  proyectos: {
    name: 'Proyectos',
    aliases: ['Proyectos & Solicitudes', 'Proyectos'],
    idHeaders: ['ID Proyecto', 'id'],
    headers: [
      'ID Proyecto', 'Cliente', 'Nombre Iniciativa', 'Línea de Servicio',
      'Etapa Framework Outside', 'Estado Solicitud', 'Prioridad', '% Avance',
      'Presupuesto / Honorarios', 'Monto Facturado', 'Monto Pagado',
      'Próximo Pago Estimado', 'Fecha Próximo Pago', 'Estado Cobranza',
      'Hito Facturación / Glosa', 'Fecha Inicio', 'Fecha Entrega Comprometida',
      'Responsable', 'Próximo Paso', 'Último Resumen Correo (IA)', 'Carpeta Drive Proyecto'
    ]
  },
  clientes: {
    name: 'Clientes',
    aliases: ['Clientes & Contactos', 'Clientes'],
    idHeaders: ['ID Cliente', 'id'],
    headers: [
      'ID Cliente', 'Empresa', 'Industria', 'Tipo Relación', 'Contacto Principal',
      'Cargo', 'Email', 'Teléfono', 'Dirección Casa Matriz / Ubicación',
      'Enlace Google Maps', 'Etiqueta Gmail', 'Sincronización Contactos',
      'Sponsor Ejecutivo', 'Responsable Outside', 'Estado Cuenta', 'Notas'
    ]
  },
  comunicaciones: {
    name: 'Comunicaciones',
    aliases: ['Comunicaciones & Bitácora', 'Bitácora', 'Comunicaciones'],
    idHeaders: ['ID Com', 'id'],
    headers: [
      'ID Com', 'Fecha', 'Cliente', 'Proyecto', 'Canal', 'Participantes',
      'Resumen Ejecutivo', 'Acuerdos / Compromisos', 'Próxima Acción',
      'Responsable Seguimiento', 'Fecha Límite'
    ]
  },
  entregables: {
    name: 'Entregables',
    aliases: ['Entregables & Drive', 'Documentos', 'Entregables'],
    idHeaders: ['ID Doc', 'id'],
    headers: [
      'ID Doc', 'Cliente', 'Proyecto', 'Categoría', 'Nombre Documento',
      'Versión', 'Estado', 'Fecha', 'Enlace / Ubicación Drive',
      'Responsable', 'Notas de Respaldo'
    ]
  },
  calendario: {
    name: 'Calendario',
    aliases: ['Calendario & Hitos', 'Hitos', 'Calendario'],
    idHeaders: ['ID Evento Calendar', 'id'],
    headers: [
      'ID Evento Calendar', 'Fecha', 'Hora / Bloque', 'Cliente', 'Proyecto',
      'Tipo Evento', 'Título / Objetivo', 'Participantes Clave', 'Estado',
      'Link Reunión / Notas', 'Ubicación / Sala', 'Ruta Google Maps', 'Estado Sync Calendar'
    ]
  }
};

function doGet() {
  try {
    return jsonResponse_({ status: 'ok', ...buildFullPayload_() });
  } catch (err) {
    return jsonResponse_({ status: 'error', message: err.message || String(err) });
  }
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(raw);
    const action = String(body.action || '').trim();
    const data = body.data || {};
    let message = 'Operación completada en Google Sheets.';

    switch (action) {
      case 'createProyecto':
        message = handleCreateProyecto_(data);
        break;
      case 'updateProyecto':
        message = handleUpdateProyecto_(data);
        break;
      case 'updateFinanzasProyecto':
        message = handleUpdateFinanzasProyecto_(data);
        break;
      case 'createCliente':
        message = handleCreateCliente_(data);
        break;
      case 'updateCliente':
        message = handleUpdateCliente_(data);
        break;
      case 'createComunicacion':
        message = handleCreateComunicacion_(data);
        break;
      case 'createEntregable':
        message = handleCreateEntregable_(data);
        break;
      case 'updateEntregable':
        message = handleUpdateEntregable_(data);
        break;
      case 'createHito':
        message = handleCreateHito_(data);
        break;
      case 'sendEmailProyecto':
        message = handleSendEmailProyecto_(data);
        break;
      default:
        throw new Error('Acción no soportada: ' + action);
    }

    return jsonResponse_({ status: 'ok', message: message, ...buildFullPayload_() });
  } catch (err) {
    return jsonResponse_({ status: 'error', message: err.message || String(err) });
  }
}

// =========================================================================
// HANDLERS DE NEGOCIO
// =========================================================================
function handleCreateProyecto_(d) {
  const sheet = getOrCreateSheet_('proyectos');
  const nextId = nextPrefixedId_(sheet, SHEET_SCHEMAS.proyectos.idHeaders, 'PRJ');
  const today = todayIso_();
  appendRecord_(sheet, {
    'ID Proyecto': nextId,
    'Cliente': d.cliente || '',
    'Nombre Iniciativa': d.iniciativa || '',
    'Línea de Servicio': d.linea || '01 · Loyalty & Benefits',
    'Etapa Framework Outside': d.etapa || 'Conocer',
    'Estado Solicitud': d.estado || 'Lead / Descubrimiento',
    'Prioridad': d.prioridad || 'Media',
    '% Avance': Number(d.avance || 0),
    'Presupuesto / Honorarios': Number(d.honorarios || 0),
    'Monto Facturado': 0,
    'Monto Pagado': 0,
    'Próximo Pago Estimado': 0,
    'Fecha Próximo Pago': d.fechaEntrega || '',
    'Estado Cobranza': 'Por Facturar',
    'Hito Facturación / Glosa': '',
    'Fecha Inicio': today,
    'Fecha Entrega Comprometida': d.fechaEntrega || '',
    'Responsable': d.responsable || '',
    'Próximo Paso': d.proximoPaso || '',
    'Último Resumen Correo (IA)': 'Creado desde Portal SaaS Outside Co.',
    'Carpeta Drive Proyecto': d.driveUrl || ''
  });
  return 'Proyecto ' + nextId + ' guardado en Google Sheets.';
}

function handleUpdateProyecto_(d) {
  const sheet = getOrCreateSheet_('proyectos');
  updateRecordById_(sheet, SHEET_SCHEMAS.proyectos.idHeaders, d.id, {
    'Estado Solicitud': d.estado,
    '% Avance': Number(d.avance || 0),
    'Próximo Paso': d.proximoPaso
  });
  return 'Proyecto ' + d.id + ' actualizado en Google Sheets.';
}

function handleUpdateFinanzasProyecto_(d) {
  const sheet = getOrCreateSheet_('proyectos');
  updateRecordById_(sheet, SHEET_SCHEMAS.proyectos.idHeaders, d.id, {
    'Presupuesto / Honorarios': Number(d.honorarios || 0),
    'Monto Facturado': Number(d.facturado || 0),
    'Monto Pagado': Number(d.pagado || 0),
    'Próximo Pago Estimado': Number(d.proximoPagoMonto || 0),
    'Fecha Próximo Pago': d.fechaProximoPago || '',
    'Estado Cobranza': d.estadoCobranza || 'Por Facturar',
    'Hito Facturación / Glosa': d.hitoFacturacion || ''
  });
  return 'Finanzas del proyecto ' + d.id + ' actualizadas en Google Sheets.';
}

function handleCreateCliente_(d) {
  const sheet = getOrCreateSheet_('clientes');
  const nextId = nextPrefixedId_(sheet, SHEET_SCHEMAS.clientes.idHeaders, 'CLI');
  appendRecord_(sheet, {
    'ID Cliente': nextId,
    'Empresa': d.empresa || '',
    'Industria': d.industria || '',
    'Tipo Relación': d.tipoRelacion || 'Cliente Activo',
    'Contacto Principal': d.contacto || '',
    'Cargo': d.cargo || '',
    'Email': d.email || '',
    'Teléfono': d.telefono || '',
    'Dirección Casa Matriz / Ubicación': d.direccion || '',
    'Enlace Google Maps': d.direccion ? 'https://www.google.com/maps/search/?api=1&query=' + encodeURIComponent(d.direccion) : '',
    'Etiqueta Gmail': d.empresa ? 'Outside/' + String(d.empresa).replace(/\s+/g, '-') : '',
    'Sincronización Contactos': 'Pendiente',
    'Sponsor Ejecutivo': d.sponsor || '',
    'Responsable Outside': d.responsable || '',
    'Estado Cuenta': d.estadoCuenta || 'Activa',
    'Notas': d.notas || ''
  });
  return 'Cliente ' + nextId + ' creado en Google Sheets.';
}

function handleUpdateCliente_(d) {
  const sheet = getOrCreateSheet_('clientes');
  const updates = {
    'Empresa': d.empresa,
    'Industria': d.industria,
    'Tipo Relación': d.tipoRelacion,
    'Contacto Principal': d.contacto,
    'Cargo': d.cargo,
    'Email': d.email,
    'Teléfono': d.telefono,
    'Dirección Casa Matriz / Ubicación': d.direccion,
    'Sponsor Ejecutivo': d.sponsor,
    'Estado Cuenta': d.estadoCuenta,
    'Notas': d.notas
  };
  if (d.responsable !== undefined) {
    updates['Responsable Outside'] = d.responsable;
  }
  updateRecordById_(sheet, SHEET_SCHEMAS.clientes.idHeaders, d.id, updates);
  return 'Ficha cliente ' + d.id + ' actualizada en Google Sheets.';
}

function handleCreateComunicacion_(d) {
  const sheet = getOrCreateSheet_('comunicaciones');
  const nextId = nextPrefixedId_(sheet, SHEET_SCHEMAS.comunicaciones.idHeaders, 'COM');
  appendRecord_(sheet, {
    'ID Com': nextId,
    'Fecha': d.fecha || todayIso_(),
    'Cliente': d.cliente || '',
    'Proyecto': d.proyecto || '',
    'Canal': d.canal || 'Email',
    'Participantes': d.participantes || '',
    'Resumen Ejecutivo': d.resumen || '',
    'Acuerdos / Compromisos': d.acuerdos || '',
    'Próxima Acción': d.proximaAccion || '',
    'Responsable Seguimiento': d.responsable || Session.getActiveUser().getEmail() || 'Equipo Outside',
    'Fecha Límite': d.fechaLimite || ''
  });
  return 'Comunicación ' + nextId + ' registrada en bitácora.';
}

function handleCreateEntregable_(d) {
  const sheet = getOrCreateSheet_('entregables');
  const nextId = nextPrefixedId_(sheet, SHEET_SCHEMAS.entregables.idHeaders, 'DOC');
  appendRecord_(sheet, {
    'ID Doc': nextId,
    'Cliente': d.cliente || '',
    'Proyecto': d.proyecto || '',
    'Categoría': d.categoria || 'Entregable Final',
    'Nombre Documento': d.titulo || '',
    'Versión': d.version || 'v1.0',
    'Estado': d.estadoDoc || d.estado || 'Borrador',
    'Fecha': d.fecha || todayIso_(),
    'Enlace / Ubicación Drive': d.driveUrl || '',
    'Responsable': d.responsable || Session.getActiveUser().getEmail() || 'Equipo Outside',
    'Notas de Respaldo': d.notas || ''
  });
  return 'Entregable ' + nextId + ' vinculado en Google Sheets.';
}

function handleUpdateEntregable_(d) {
  const sheet = getOrCreateSheet_('entregables');
  updateRecordById_(sheet, SHEET_SCHEMAS.entregables.idHeaders, d.id, {
    'Cliente': d.cliente,
    'Proyecto': d.proyecto,
    'Categoría': d.categoria,
    'Nombre Documento': d.titulo,
    'Versión': d.version,
    'Estado': d.estadoDoc || d.estado,
    'Enlace / Ubicación Drive': d.driveUrl,
    'Notas de Respaldo': d.notas
  });
  return 'Entregable ' + d.id + ' actualizado en Google Sheets.';
}

function handleCreateHito_(d) {
  const sheet = getOrCreateSheet_('calendario');
  const nextId = nextPrefixedId_(sheet, SHEET_SCHEMAS.calendario.idHeaders, 'HIT');
  const ubicacion = d.ubicacion || 'Google Meet';
  const isVirtual = /meet|zoom|teams|virtual/i.test(ubicacion);
  appendRecord_(sheet, {
    'ID Evento Calendar': nextId,
    'Fecha': d.fecha || todayIso_(),
    'Hora / Bloque': d.bloque || '',
    'Cliente': d.cliente || '',
    'Proyecto': d.proyecto || '',
    'Tipo Evento': d.tipoEvento || 'Reunión Comercial',
    'Título / Objetivo': d.titulo || '',
    'Participantes Clave': d.participantes || '',
    'Estado': d.estadoHito || d.estado || 'Programado',
    'Link Reunión / Notas': d.notas || '',
    'Ubicación / Sala': ubicacion,
    'Ruta Google Maps': (!isVirtual && ubicacion) ? 'https://www.google.com/maps/search/?api=1&query=' + encodeURIComponent(ubicacion) : '',
    'Estado Sync Calendar': 'Programado'
  });
  return 'Hito ' + nextId + ' agendado en Google Sheets.';
}

function handleSendEmailProyecto_(d) {
  if (!d.para) throw new Error('Debe indicar un correo destinatario.');
  const options = {};
  if (d.cc) options.cc = d.cc;
  GmailApp.sendEmail(d.para, d.asunto || 'Seguimiento Outside Co.', d.cuerpo || '', options);

  handleCreateComunicacion_({
    fecha: todayIso_(),
    cliente: d.cliente || '',
    proyecto: d.proyecto || '',
    canal: 'Email',
    participantes: d.para + (d.cc ? ', CC: ' + d.cc : ''),
    resumen: '[Enviado] ' + (d.asunto || '') + ' — ' + (d.cuerpo || ''),
    acuerdos: '',
    proximaAccion: d.proximaAccion || ''
  });
  return 'Correo enviado por Gmail y registrado en bitácora.';
}

// =========================================================================
// UTILIDADES DE LECTURA / ESCRITURA EN GOOGLE SHEETS
// =========================================================================
function buildFullPayload_() {
  return {
    proyectos: readSheetObjects_('proyectos'),
    clientes: readSheetObjects_('clientes'),
    comunicaciones: readSheetObjects_('comunicaciones'),
    entregables: readSheetObjects_('entregables'),
    calendario: readSheetObjects_('calendario')
  };
}

function getOrCreateSheet_(key) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const schema = SHEET_SCHEMAS[key];
  for (let i = 0; i < schema.aliases.length; i++) {
    const existing = ss.getSheetByName(schema.aliases[i]);
    if (existing) {
      if (existing.getLastRow() === 0) {
        existing.appendRow(schema.headers);
      }
      return existing;
    }
  }
  const created = ss.insertSheet(schema.name);
  created.appendRow(schema.headers);
  return created;
}

function readSheetObjects_(key) {
  const sheet = getOrCreateSheet_(key);
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0].map(function (h) { return String(h || '').trim(); });
  const rows = [];
  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    const hasContent = row.some(function (cell) { return cell !== '' && cell !== null && cell !== undefined; });
    if (!hasContent) continue;
    const obj = {};
    for (let c = 0; c < headers.length; c++) {
      if (!headers[c]) continue;
      const val = row[c];
      obj[headers[c]] = (val instanceof Date)
        ? Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd')
        : val;
    }
    rows.push(obj);
  }
  return rows;
}

function getHeaders_(sheet) {
  const lastCol = Math.max(1, sheet.getLastColumn());
  return sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) { return String(h || '').trim(); });
}

function appendRecord_(sheet, recordObj) {
  let headers = getHeaders_(sheet);
  const missing = Object.keys(recordObj).filter(function (k) { return headers.indexOf(k) === -1; });
  if (missing.length) {
    sheet.getRange(1, headers.length + 1, 1, missing.length).setValues([missing]);
    headers = headers.concat(missing);
  }
  const row = headers.map(function (h) {
    return Object.prototype.hasOwnProperty.call(recordObj, h) ? recordObj[h] : '';
  });
  sheet.appendRow(row);
}

function updateRecordById_(sheet, idHeaderCandidates, idValue, updatesObj) {
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) throw new Error('No se encontraron registros para actualizar.');
  let headers = values[0].map(function (h) { return String(h || '').trim(); });
  let idCol = -1;
  for (let i = 0; i < idHeaderCandidates.length; i++) {
    idCol = headers.indexOf(idHeaderCandidates[i]);
    if (idCol >= 0) break;
  }
  if (idCol < 0) throw new Error('No se encontró la columna de ID en ' + sheet.getName());

  let targetRowIdx = -1;
  for (let r = 1; r < values.length; r++) {
    if (String(values[r][idCol]).trim() === String(idValue).trim()) {
      targetRowIdx = r + 1;
      break;
    }
  }
  if (targetRowIdx < 0) throw new Error('No se encontró el registro ' + idValue + ' en ' + sheet.getName());

  const missing = Object.keys(updatesObj).filter(function (k) {
    return updatesObj[k] !== undefined && headers.indexOf(k) === -1;
  });
  if (missing.length) {
    sheet.getRange(1, headers.length + 1, 1, missing.length).setValues([missing]);
    headers = headers.concat(missing);
  }

  Object.keys(updatesObj).forEach(function (k) {
    if (updatesObj[k] === undefined) return;
    const colIdx = headers.indexOf(k);
    if (colIdx >= 0) {
      sheet.getRange(targetRowIdx, colIdx + 1).setValue(updatesObj[k]);
    }
  });
}

function nextPrefixedId_(sheet, idHeaderCandidates, prefix) {
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return prefix + '-001';
  const headers = values[0].map(function (h) { return String(h || '').trim(); });
  let idCol = -1;
  for (let i = 0; i < idHeaderCandidates.length; i++) {
    idCol = headers.indexOf(idHeaderCandidates[i]);
    if (idCol >= 0) break;
  }
  if (idCol < 0) return prefix + '-' + String(values.length).padStart(3, '0');

  let maxNum = 0;
  const re = new RegExp('^' + prefix + '-(\\d+)$', 'i');
  for (let r = 1; r < values.length; r++) {
    const match = String(values[r][idCol] || '').trim().match(re);
    if (match) {
      const n = parseInt(match[1], 10);
      if (n > maxNum) maxNum = n;
    }
  }
  return prefix + '-' + String(maxNum + 1).padStart(3, '0');
}

function todayIso_() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
