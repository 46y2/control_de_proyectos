/**
 * API_WEBAPP.gs — Control de Proyectos Outside Co.
 * Backend bidireccional (POST con autenticación por token firmado HMAC-SHA256)
 * para Google Sheets, Gmail y Calendar.
 *
 * ============================================================================
 * CONFIGURACIÓN INICIAL (1 sola vez, costo $0):
 * 1. Abre tu Google Sheet -> Extensiones -> Apps Script.
 * 2. Pega este archivo completo y guarda.
 * 3. Recarga tu Google Sheet: aparecerá el menú "🔐 Outside Co. Auth".
 *    Usa "➕ Crear / Actualizar Usuario" para crear tu primer usuario Admin
 *    (también puedes ejecutar la función `inicializarPrimerAdmin` desde aquí).
 * 4. Implementar -> Administrar implementaciones -> Editar (lápiz) -> Nueva versión.
 *    - Ejecutar como: Yo
 *    - Quién tiene acceso: Cualquier persona (la seguridad ahora la aplica el token HMAC)
 * 5. En el portal web, pega tu URL (/exec) e inicia sesión con tu correo y clave.
 * ============================================================================
 */

const AUTH_CONFIG = {
  SECRET_PROP: 'OUTSIDE_AUTH_SECRET',
  TTL_HOURS_PROP: 'OUTSIDE_TOKEN_TTL_HOURS',
  DEFAULT_TTL_HOURS: 168, // 7 días
  MAX_LOGIN_ATTEMPTS: 5,
  LOCKOUT_SECONDS: 900 // 15 minutos
};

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
  },
  usuarios: {
    name: 'Usuarios',
    aliases: ['Usuarios', 'Accesos'],
    idHeaders: ['Email', 'email'],
    headers: [
      'Email', 'Nombre', 'Rol', 'Salt', 'Hash Clave', 'Activo', 'Último Acceso', 'Foto Perfil'
    ]
  }
};

// =========================================================================
// MENÚ EN GOOGLE SHEETS PARA GESTIÓN DE USUARIOS (SIN TOCAR CÓDIGO)
// =========================================================================
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🔐 Outside Co. Auth')
    .addItem('➕ Crear / Actualizar Usuario', 'uiCrearOActualizarUsuario')
    .addItem('🔑 Resetear Clave de Usuario', 'uiResetearClaveUsuario')
    .addSeparator()
    .addItem('🛡️ Rotar Secreto (Cerrar todas las sesiones)', 'uiRotarSecretoSesiones')
    .addToUi();
}

function uiCrearOActualizarUsuario() {
  const ui = SpreadsheetApp.getUi();
  const emailRes = ui.prompt('Crear / Actualizar Usuario', 'Correo electrónico del usuario:', ui.ButtonSet.OK_CANCEL);
  if (emailRes.getSelectedButton() !== ui.Button.OK) return;
  const email = emailRes.getResponseText().trim().toLowerCase();
  if (!email || email.indexOf('@') === -1) {
    ui.alert('Correo electrónico no válido.');
    return;
  }

  const nombreRes = ui.prompt('Nombre Completo', 'Nombre visible del usuario (ej: Christian Díaz):', ui.ButtonSet.OK_CANCEL);
  if (nombreRes.getSelectedButton() !== ui.Button.OK) return;
  const nombre = nombreRes.getResponseText().trim() || email;

  const rolRes = ui.prompt('Rol del Usuario', 'Escribe "admin" o "consultor" (por defecto: consultor):', ui.ButtonSet.OK_CANCEL);
  if (rolRes.getSelectedButton() !== ui.Button.OK) return;
  const rol = (rolRes.getResponseText().trim().toLowerCase() === 'admin') ? 'admin' : 'consultor';

  const passRes = ui.prompt('Contraseña Inicial', 'Ingresa la contraseña (mínimo 8 caracteres):', ui.ButtonSet.OK_CANCEL);
  if (passRes.getSelectedButton() !== ui.Button.OK) return;
  const clave = passRes.getResponseText();
  if (!clave || clave.length < 8) {
    ui.alert('La contraseña debe tener al menos 8 caracteres.');
    return;
  }

  const msg = crearOActualizarUsuario_(email, nombre, rol, clave, true);
  getAuthSecret_(); // Garantiza que el secreto HMAC esté inicializado
  ui.alert('✅ ' + msg);
}

function uiResetearClaveUsuario() {
  const ui = SpreadsheetApp.getUi();
  const emailRes = ui.prompt('Resetear Clave', 'Correo del usuario a actualizar:', ui.ButtonSet.OK_CANCEL);
  if (emailRes.getSelectedButton() !== ui.Button.OK) return;
  const email = emailRes.getResponseText().trim().toLowerCase();
  if (!email) return;

  const passRes = ui.prompt('Nueva Contraseña', 'Ingresa la nueva contraseña (mínimo 8 caracteres):', ui.ButtonSet.OK_CANCEL);
  if (passRes.getSelectedButton() !== ui.Button.OK) return;
  const clave = passRes.getResponseText();
  if (!clave || clave.length < 8) {
    ui.alert('La contraseña debe tener al menos 8 caracteres.');
    return;
  }

  try {
    const existing = findUserByEmail_(email);
    if (!existing) throw new Error('Usuario no encontrado: ' + email);
    const msg = crearOActualizarUsuario_(email, existing.nombre, existing.rol, clave, existing.activo);
    ui.alert('✅ ' + msg);
  } catch (err) {
    ui.alert('⚠️ ' + err.message);
  }
}

function uiRotarSecretoSesiones() {
  const ui = SpreadsheetApp.getUi();
  const confirm = ui.alert(
    'Rotar Secreto HMAC',
    'Esto invalidará todos los tokens activos y obligará a todos los usuarios a iniciar sesión nuevamente. ¿Continuar?',
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return;
  rotarSecretoSesiones();
  ui.alert('🛡️ Secreto HMAC rotado. Todas las sesiones anteriores fueron cerradas.');
}

/**
 * Alternativa rápida desde el editor de Apps Script:
 * Edita los datos abajo, guarda y presiona ▶ Ejecutar una vez.
 */
function inicializarPrimerAdmin() {
  const email = 'admin@outsidecompany.cl';
  const nombre = 'Christian Díaz';
  const claveTemporal = 'CambiarClave2026!';
  getAuthSecret_();
  const res = crearOActualizarUsuario_(email, nombre, 'admin', claveTemporal, true);
  Logger.log(res);
}

function rotarSecretoSesiones() {
  const newSecret = Utilities.getUuid() + '-' + Utilities.getUuid();
  PropertiesService.getScriptProperties().setProperty(AUTH_CONFIG.SECRET_PROP, newSecret);
  return true;
}

// =========================================================================
// ENDPOINTS HTTP (doGet bloqueado + doPost autenticado)
// =========================================================================
function doGet() {
  return jsonResponse_({
    status: 'error',
    code: 'AUTH_REQUIRED',
    message: 'Este Web App requiere autenticación vía POST con token de sesión.'
  });
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(raw);
    const action = String(body.action || '').trim();
    const data = body.data || {};

    // Acción pública: Login
    if (action === 'login') {
      return jsonResponse_(handleLogin_(data));
    }

    // Todas las demás acciones requieren token HMAC válido y usuario activo
    const authUser = verifyToken_(body.token);

    if (action === 'getData') {
      return jsonResponse_({
        status: 'ok',
        user: authUser,
        ...buildFullPayload_()
      });
    }

    if (action === 'changePassword') {
      const result = handleChangePassword_(authUser, data);
      return jsonResponse_(result);
    }

    if (action === 'updateProfile') {
      const result = handleUpdateProfile_(authUser, data);
      return jsonResponse_(result);
    }

    if (action === 'listDriveFiles') {
      return jsonResponse_(handleListDriveFiles_(data));
    }

    let message = 'Operación completada en Google Sheets.';
    switch (action) {
      case 'createProyecto':
        message = handleCreateProyecto_(data, authUser);
        break;
      case 'updateProyecto':
        message = handleUpdateProyecto_(data);
        break;
      case 'updateFinanzasProyecto':
        message = handleUpdateFinanzasProyecto_(data);
        break;
      case 'createCliente':
        message = handleCreateCliente_(data, authUser);
        break;
      case 'updateCliente':
        message = handleUpdateCliente_(data);
        break;
      case 'createComunicacion':
        message = handleCreateComunicacion_(data, authUser);
        break;
      case 'createEntregable':
        message = handleCreateEntregable_(data, authUser);
        break;
      case 'updateEntregable':
        message = handleUpdateEntregable_(data);
        break;
      case 'createHito':
        message = handleCreateHito_(data);
        break;
      case 'sendEmailProyecto':
        message = handleSendEmailProyecto_(data, authUser);
        break;
      default:
        throw new Error('Acción no soportada: ' + action);
    }

    return jsonResponse_({
      status: 'ok',
      message: message,
      user: authUser,
      ...buildFullPayload_()
    });
  } catch (err) {
    return jsonResponse_({
      status: 'error',
      code: err.code || 'SERVER_ERROR',
      message: err.message || String(err)
    });
  }
}

// =========================================================================
// AUTENTICACIÓN, HASHING SHA-256 Y TOKENS FIRMADOS HMAC-SHA256
// =========================================================================
function authError_(code, message) {
  const err = new Error(message);
  err.code = code;
  return err;
}

function getAuthSecret_() {
  const props = PropertiesService.getScriptProperties();
  let secret = props.getProperty(AUTH_CONFIG.SECRET_PROP);
  if (!secret) {
    secret = Utilities.getUuid() + '-' + Utilities.getUuid();
    props.setProperty(AUTH_CONFIG.SECRET_PROP, secret);
  }
  return secret;
}

function getTokenTtlSeconds_() {
  const raw = PropertiesService.getScriptProperties().getProperty(AUTH_CONFIG.TTL_HOURS_PROP);
  const hours = Number(raw);
  const validHours = (!isNaN(hours) && hours > 0) ? hours : AUTH_CONFIG.DEFAULT_TTL_HOURS;
  return Math.round(validHours * 3600);
}

function sha256Hex_(text) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(text), Utilities.Charset.UTF_8);
  return digest.map(function (b) {
    const v = b < 0 ? b + 256 : b;
    return (v < 16 ? '0' : '') + v.toString(16);
  }).join('');
}

function hashPassword_(salt, password) {
  return sha256Hex_(String(salt) + ':' + String(password));
}

function base64UrlEncode_(strOrBytes) {
  const raw = (typeof strOrBytes === 'string')
    ? Utilities.base64EncodeWebSafe(strOrBytes, Utilities.Charset.UTF_8)
    : Utilities.base64EncodeWebSafe(strOrBytes);
  return raw.replace(/=+$/, '');
}

function base64UrlDecodeString_(b64url) {
  let padded = String(b64url || '');
  while (padded.length % 4 !== 0) padded += '=';
  const bytes = Utilities.base64DecodeWebSafe(padded);
  return Utilities.newBlob(bytes).getDataAsString('UTF-8');
}

function constantTimeEquals_(a, b) {
  const sa = String(a || '');
  const sb = String(b || '');
  if (sa.length !== sb.length) return false;
  let diff = 0;
  for (let i = 0; i < sa.length; i++) {
    diff |= sa.charCodeAt(i) ^ sb.charCodeAt(i);
  }
  return diff === 0;
}

function signSessionToken_(user) {
  const nowSec = Math.floor(Date.now() / 1000);
  const expSec = nowSec + getTokenTtlSeconds_();
  const payload = {
    email: user.email,
    nombre: user.nombre,
    rol: user.rol,
    iat: nowSec,
    exp: expSec
  };
  const payloadB64 = base64UrlEncode_(JSON.stringify(payload));
  const sigBytes = Utilities.computeHmacSha256Signature(payloadB64, getAuthSecret_(), Utilities.Charset.UTF_8);
  const sigB64 = base64UrlEncode_(sigBytes);
  return { token: payloadB64 + '.' + sigB64, exp: expSec };
}

function verifyToken_(token) {
  if (!token || typeof token !== 'string' || token.indexOf('.') === -1) {
    throw authError_('AUTH_REQUIRED', 'Debes iniciar sesión para acceder a los datos.');
  }
  const parts = token.split('.');
  if (parts.length !== 2) {
    throw authError_('AUTH_INVALID', 'Token de sesión inválido.');
  }
  const payloadB64 = parts[0];
  const sigB64 = parts[1];
  const expectedSigBytes = Utilities.computeHmacSha256Signature(payloadB64, getAuthSecret_(), Utilities.Charset.UTF_8);
  const expectedSigB64 = base64UrlEncode_(expectedSigBytes);

  if (!constantTimeEquals_(sigB64, expectedSigB64)) {
    throw authError_('AUTH_INVALID', 'Firma de sesión inválida o secreto rotado.');
  }

  let payload;
  try {
    payload = JSON.parse(base64UrlDecodeString_(payloadB64));
  } catch (e) {
    throw authError_('AUTH_INVALID', 'Token de sesión corrupto.');
  }

  const nowSec = Math.floor(Date.now() / 1000);
  if (!payload.exp || payload.exp < nowSec) {
    throw authError_('AUTH_INVALID', 'Tu sesión ha expirado. Vuelve a iniciar sesión.');
  }

  // Verificación en vivo de estado Activo en hoja Usuarios (revocación inmediata)
  const liveUser = findUserByEmail_(payload.email);
  if (!liveUser || !liveUser.activo) {
    throw authError_('AUTH_INVALID', 'Tu cuenta fue desactivada o no existe.');
  }

  return {
    email: liveUser.email,
    nombre: liveUser.nombre,
    rol: liveUser.rol,
    fotoUrl: liveUser.fotoUrl || '',
    exp: payload.exp
  };
}

function isTruthyFlag_(val) {
  if (val === true || val === 1) return true;
  const s = String(val || '').trim().toLowerCase();
  return s === 'true' || s === 'si' || s === 'sí' || s === '1' || s === 'activo' || s === 'activa';
}

function findUserByEmail_(email) {
  const target = String(email || '').trim().toLowerCase();
  if (!target) return null;
  const sheet = getOrCreateSheet_('usuarios');
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return null;
  const headers = values[0].map(function (h) { return String(h || '').trim(); });
  const idxEmail = headers.indexOf('Email');
  const idxNombre = headers.indexOf('Nombre');
  const idxRol = headers.indexOf('Rol');
  const idxSalt = headers.indexOf('Salt');
  const idxHash = headers.indexOf('Hash Clave');
  const idxActivo = headers.indexOf('Activo');
  const idxFoto = headers.indexOf('Foto Perfil');
  if (idxEmail < 0) return null;

  for (let r = 1; r < values.length; r++) {
    const rowEmail = String(values[r][idxEmail] || '').trim().toLowerCase();
    if (rowEmail === target) {
      return {
        rowNumber: r + 1,
        email: rowEmail,
        nombre: idxNombre >= 0 ? String(values[r][idxNombre] || rowEmail).trim() : rowEmail,
        rol: idxRol >= 0 ? String(values[r][idxRol] || 'consultor').trim() : 'consultor',
        salt: idxSalt >= 0 ? String(values[r][idxSalt] || '').trim() : '',
        hash: idxHash >= 0 ? String(values[r][idxHash] || '').trim() : '',
        activo: idxActivo >= 0 ? isTruthyFlag_(values[r][idxActivo]) : false,
        fotoUrl: idxFoto >= 0 ? String(values[r][idxFoto] || '').trim() : ''
      };
    }
  }
  return null;
}

function crearOActualizarUsuario_(email, nombre, rol, clavePlana, activo) {
  const cleanEmail = String(email || '').trim().toLowerCase();
  if (!cleanEmail) throw new Error('Email requerido.');
  const sheet = getOrCreateSheet_('usuarios');
  const salt = Utilities.getUuid().replace(/-/g, '').slice(0, 16);
  const hash = hashPassword_(salt, clavePlana);
  const existing = findUserByEmail_(cleanEmail);

  if (existing) {
    updateRecordById_(sheet, SHEET_SCHEMAS.usuarios.idHeaders, cleanEmail, {
      'Nombre': nombre,
      'Rol': rol,
      'Salt': salt,
      'Hash Clave': hash,
      'Activo': Boolean(activo)
    });
    return 'Usuario ' + cleanEmail + ' actualizado correctamente.';
  }

  appendRecord_(sheet, {
    'Email': cleanEmail,
    'Nombre': nombre,
    'Rol': rol,
    'Salt': salt,
    'Hash Clave': hash,
    'Activo': Boolean(activo),
    'Último Acceso': '',
    'Foto Perfil': ''
  });
  return 'Usuario ' + cleanEmail + ' creado correctamente.';
}

function handleLogin_(data) {
  const email = String(data.email || '').trim().toLowerCase();
  const password = String(data.password || '');
  if (!email || !password) {
    throw authError_('AUTH_FAILED', 'Ingresa tu correo y contraseña.');
  }

  // Protección anti fuerza bruta (máx. 5 intentos cada 15 minutos por correo)
  const cache = CacheService.getScriptCache();
  const attemptKey = 'login_fail_' + sha256Hex_(email).slice(0, 24);
  const failCount = Number(cache.get(attemptKey) || 0);
  if (failCount >= AUTH_CONFIG.MAX_LOGIN_ATTEMPTS) {
    throw authError_('RATE_LIMITED', 'Demasiados intentos fallidos. Espera 15 minutos e intenta nuevamente.');
  }

  const user = findUserByEmail_(email);
  const computedHash = user ? hashPassword_(user.salt, password) : '';
  const valid = Boolean(user && user.activo && user.hash && constantTimeEquals_(computedHash, user.hash));

  if (!valid) {
    cache.put(attemptKey, String(failCount + 1), AUTH_CONFIG.LOCKOUT_SECONDS);
    throw authError_('AUTH_FAILED', 'Credenciales inválidas o cuenta inactiva.');
  }

  cache.remove(attemptKey);

  // Registrar último acceso
  try {
    const sheet = getOrCreateSheet_('usuarios');
    const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
    updateRecordById_(sheet, SHEET_SCHEMAS.usuarios.idHeaders, user.email, { 'Último Acceso': nowStr });
  } catch (e) {}

  const signed = signSessionToken_(user);
  return {
    status: 'ok',
    message: 'Bienvenido, ' + user.nombre + '.',
    token: signed.token,
    user: {
      email: user.email,
      nombre: user.nombre,
      rol: user.rol,
      fotoUrl: user.fotoUrl || '',
      exp: signed.exp
    },
    ...buildFullPayload_()
  };
}

function handleChangePassword_(authUser, data) {
  const currentPassword = String(data.currentPassword || '');
  const newPassword = String(data.newPassword || '');
  if (!currentPassword || newPassword.length < 8) {
    throw new Error('La nueva contraseña debe tener al menos 8 caracteres.');
  }
  const liveUser = findUserByEmail_(authUser.email);
  if (!liveUser || !liveUser.activo) {
    throw authError_('AUTH_INVALID', 'Cuenta no disponible.');
  }
  const computedHash = hashPassword_(liveUser.salt, currentPassword);
  if (!constantTimeEquals_(computedHash, liveUser.hash)) {
    throw new Error('La contraseña actual es incorrecta.');
  }

  crearOActualizarUsuario_(liveUser.email, liveUser.nombre, liveUser.rol, newPassword, true);
  const signed = signSessionToken_(liveUser);
  return {
    status: 'ok',
    message: 'Contraseña actualizada correctamente.',
    token: signed.token,
    user: {
      email: liveUser.email,
      nombre: liveUser.nombre,
      rol: liveUser.rol,
      fotoUrl: liveUser.fotoUrl || '',
      exp: signed.exp
    }
  };
}

function sanitizeProfilePhotoUrl_(raw) {
  const val = String(raw || '').trim();
  if (!val) return '';
  if (/^data:image\/(jpeg|jpg|png|webp|gif);base64,[A-Za-z0-9+/=]+$/i.test(val)) {
    if (val.length > 45000) {
      throw new Error('La imagen excede el tamaño máximo permitido. Intenta con una foto más liviana.');
    }
    return val;
  }
  if (/^https:\/\//i.test(val) && val.length <= 2048) {
    const driveMatch = val.match(/drive\.google\.com\/file\/d\/([a-zA-Z0-9_-]{10,})/i)
      || val.match(/drive\.google\.com\/(?:open|uc|thumbnail)\?[^#]*\bid=([a-zA-Z0-9_-]{10,})/i);
    if (driveMatch && driveMatch[1]) {
      return 'https://drive.google.com/thumbnail?id=' + driveMatch[1] + '&sz=w256';
    }
    return val;
  }
  throw new Error('La foto de perfil debe ser una imagen subida desde tu PC o un enlace HTTPS válido de Google Drive.');
}

function handleUpdateProfile_(authUser, data) {
  const liveUser = findUserByEmail_(authUser.email);
  if (!liveUser || !liveUser.activo) {
    throw authError_('AUTH_INVALID', 'Cuenta no disponible.');
  }
  const rawNombre = data.nombre !== undefined ? String(data.nombre || '').trim() : liveUser.nombre;
  if (rawNombre.length < 2 || rawNombre.length > 80) {
    throw new Error('El nombre de usuario debe tener entre 2 y 80 caracteres.');
  }

  const updates = { 'Nombre': rawNombre };
  let finalFotoUrl = liveUser.fotoUrl || '';
  if (Object.prototype.hasOwnProperty.call(data, 'fotoUrl')) {
    finalFotoUrl = sanitizeProfilePhotoUrl_(data.fotoUrl);
    updates['Foto Perfil'] = finalFotoUrl;
  }

  const sheet = getOrCreateSheet_('usuarios');
  updateRecordById_(sheet, SHEET_SCHEMAS.usuarios.idHeaders, liveUser.email, updates);

  const updatedUser = {
    email: liveUser.email,
    nombre: rawNombre,
    rol: liveUser.rol,
    fotoUrl: finalFotoUrl
  };
  const signed = signSessionToken_(updatedUser);
  return {
    status: 'ok',
    message: 'Perfil actualizado correctamente.',
    token: signed.token,
    user: {
      email: updatedUser.email,
      nombre: updatedUser.nombre,
      rol: updatedUser.rol,
      fotoUrl: updatedUser.fotoUrl,
      exp: signed.exp
    }
  };
}

// =========================================================================
// HANDLERS DE NEGOCIO
// =========================================================================
function handleCreateProyecto_(d, authUser) {
  const sheet = getOrCreateSheet_('proyectos');
  const nextId = nextPrefixedId_(sheet, SHEET_SCHEMAS.proyectos.idHeaders, 'PRJ');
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
    'Fecha Inicio': todayIso_(),
    'Fecha Entrega Comprometida': d.fechaEntrega || '',
    'Responsable': d.responsable || (authUser ? authUser.nombre : ''),
    'Próximo Paso': d.proximoPaso || '',
    'Último Resumen Correo (IA)': 'Creado por ' + (authUser ? authUser.nombre : 'Portal SaaS Outside Co.'),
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

function handleCreateCliente_(d, authUser) {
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
    'Responsable Outside': d.responsable || (authUser ? authUser.nombre : ''),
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

function handleCreateComunicacion_(d, authUser) {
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
    'Responsable Seguimiento': d.responsable || (authUser ? authUser.nombre : 'Equipo Outside'),
    'Fecha Límite': d.fechaLimite || ''
  });
  return 'Comunicación ' + nextId + ' registrada en bitácora.';
}

function escapeDriveQuery_(text) {
  const bs = String.fromCharCode(92);
  return String(text || '').split(bs).join(bs + bs).split("'").join(bs + "'");
}

function extractDriveFolderId_(url) {
  const s = String(url || '').trim();
  const reFolders = new RegExp('/folders/([a-zA-Z0-9_-]{10,})', 'i');
  const reId = new RegExp('[?&]id=([a-zA-Z0-9_-]{10,})', 'i');
  const m = s.match(reFolders) || s.match(reId);
  return (m && m[1]) ? m[1] : '';
}

function getOrCreateEntregablesFolder_() {
  const folderName = 'Entregables Outside Co.';
  const it = DriveApp.getFoldersByName(folderName);
  if (it.hasNext()) return it.next();
  return DriveApp.createFolder(folderName);
}

function resolveProyectoDriveFolder_(proyectoKey, clienteName) {
  const key = String(proyectoKey || '').trim().toLowerCase();
  const cli = String(clienteName || '').trim().toLowerCase();
  if (!key && !cli) return null;
  try {
    const proyectos = readSheetObjects_('proyectos');
    const match = proyectos.find(function (p) {
      const pid = String(p['ID Proyecto'] || p.id || '').trim().toLowerCase();
      const pini = String(p['Nombre Iniciativa'] || p.iniciativa || '').trim().toLowerCase();
      const pcli = String(p['Cliente'] || p.cliente || '').trim().toLowerCase();
      if (key && (pid === key || pini === key)) return true;
      if (!key && cli && pcli === cli) return true;
      return false;
    });
    if (match) {
      const folderUrl = match['Carpeta Drive Proyecto'] || match.driveUrl || '';
      const folderId = extractDriveFolderId_(folderUrl);
      if (folderId) {
        return DriveApp.getFolderById(folderId);
      }
    }
  } catch (err) {
    // Fallback a carpeta general
  }
  return null;
}

function mapDriveFileDto_(f) {
  let updatedAt = '';
  try {
    const dt = f.getLastUpdated();
    if (dt) updatedAt = Utilities.formatDate(dt, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  } catch (e) {}
  return {
    id: f.getId(),
    name: f.getName(),
    mimeType: f.getMimeType(),
    url: f.getUrl(),
    size: f.getSize(),
    updatedAt: updatedAt
  };
}

function handleListDriveFiles_(data) {
  const d = data || {};
  const query = String(d.query || '').trim();
  const queryLow = query.toLowerCase();
  const limit = Math.min(50, Math.max(10, Number(d.limit) || 30));
  const requestedFolderId = String(d.folderId || '').trim();
  const projectFolderId = (!requestedFolderId && !d.ignoreProjectFolder && !query)
    ? extractDriveFolderId_(d.projectDriveUrl || '')
    : '';
  const targetFolderId = requestedFolderId || projectFolderId;

  let activeFolder = null;
  if (targetFolderId) {
    try {
      activeFolder = DriveApp.getFolderById(targetFolderId);
    } catch (e) {
      activeFolder = null;
    }
  }

  const folders = [];
  const files = [];

  if (activeFolder) {
    const fIter = activeFolder.getFolders();
    while (fIter.hasNext() && folders.length < 25) {
      const fld = fIter.next();
      if (fld.isTrashed()) continue;
      if (queryLow && fld.getName().toLowerCase().indexOf(queryLow) === -1) continue;
      folders.push({ id: fld.getId(), name: fld.getName() });
    }
    const fileIter = activeFolder.getFiles();
    while (fileIter.hasNext() && files.length < limit) {
      const f = fileIter.next();
      if (f.isTrashed()) continue;
      if (queryLow && f.getName().toLowerCase().indexOf(queryLow) === -1) continue;
      files.push(mapDriveFileDto_(f));
    }
  } else if (query) {
    const qEsc = escapeDriveQuery_(query);
    const fIter = DriveApp.searchFolders("trashed = false and title contains '" + qEsc + "'");
    while (fIter.hasNext() && folders.length < 15) {
      const fld = fIter.next();
      folders.push({ id: fld.getId(), name: fld.getName() });
    }
    const fileIter = DriveApp.searchFiles("trashed = false and title contains '" + qEsc + "'");
    while (fileIter.hasNext() && files.length < limit) {
      const f = fileIter.next();
      if (f.getMimeType() === MimeType.FOLDER) continue;
      files.push(mapDriveFileDto_(f));
    }
  } else {
    const rootFolders = DriveApp.getRootFolder().getFolders();
    while (rootFolders.hasNext() && folders.length < 15) {
      const fld = rootFolders.next();
      if (!fld.isTrashed()) folders.push({ id: fld.getId(), name: fld.getName() });
    }
    const fileIter = DriveApp.searchFiles('trashed = false');
    while (fileIter.hasNext() && files.length < limit) {
      const f = fileIter.next();
      if (f.getMimeType() === MimeType.FOLDER) continue;
      files.push(mapDriveFileDto_(f));
    }
  }

  folders.sort(function (a, b) {
    return a.name.localeCompare(b.name, 'es');
  });

  return {
    status: 'ok',
    folderId: activeFolder ? activeFolder.getId() : '',
    folderName: activeFolder ? activeFolder.getName() : 'Mi Drive',
    folders: folders,
    files: files
  };
}

function handleCreateEntregable_(d, authUser) {
  let driveUrl = String(d.driveUrl || '').trim();
  let uploadedToDrive = false;

  if (d.fileBase64 && d.fileName) {
    const cleanName = String(d.fileName || 'entregable').trim();
    const mimeType = String(d.fileMimeType || 'application/octet-stream').trim();
    const bytes = Utilities.base64Decode(String(d.fileBase64));
    const blob = Utilities.newBlob(bytes, mimeType, cleanName);
    let targetFolder = null;
    if (d.driveFolderId) {
      try {
        targetFolder = DriveApp.getFolderById(String(d.driveFolderId).trim());
      } catch (e) {
        targetFolder = null;
      }
    }
    if (!targetFolder) {
      targetFolder = resolveProyectoDriveFolder_(d.proyecto, d.cliente) || getOrCreateEntregablesFolder_();
    }
    const createdFile = targetFolder.createFile(blob);
    try {
      createdFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch (shareErr) {}
    driveUrl = createdFile.getUrl();
    uploadedToDrive = true;
  }

  const sheet = getOrCreateSheet_('entregables');
  const nextId = nextPrefixedId_(sheet, SHEET_SCHEMAS.entregables.idHeaders, 'DOC');
  appendRecord_(sheet, {
    'ID Doc': nextId,
    'Cliente': d.cliente || '',
    'Proyecto': d.proyecto || '',
    'Categoría': d.categoria || 'Entregable Final',
    'Nombre Documento': d.titulo || d.fileName || '',
    'Versión': d.version || 'v1.0',
    'Estado': d.estadoDoc || d.estado || 'Borrador',
    'Fecha': d.fecha || todayIso_(),
    'Enlace / Ubicación Drive': driveUrl,
    'Responsable': d.responsable || (authUser ? authUser.nombre : 'Equipo Outside'),
    'Notas de Respaldo': d.notas || ''
  });
  return uploadedToDrive
    ? 'Entregable ' + nextId + ' subido a Drive y vinculado en Google Sheets.'
    : 'Entregable ' + nextId + ' vinculado en Google Sheets.';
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

function handleSendEmailProyecto_(d, authUser) {
  if (!d.para) throw new Error('Debe indicar un correo destinatario.');
  const options = {};
  if (d.cc) options.cc = d.cc;
  if (authUser && authUser.email) options.replyTo = authUser.email;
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
  }, authUser);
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
  const normalizedTarget = String(idValue || '').trim().toLowerCase();
  for (let r = 1; r < values.length; r++) {
    if (String(values[r][idCol] || '').trim().toLowerCase() === normalizedTarget) {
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
