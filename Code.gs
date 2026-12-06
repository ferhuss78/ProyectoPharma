/**
 * SISTEMA DE GESTIÓN DE INVENTARIO FEFO, TRAZABILIDAD Y CADENA DE FRÍO
 * Farmacia Las Boticarias - Backend Google Apps Script
 * Planilla automática: ControlDepositoFLB
 */

const NOMBRE_PLANILLA_DEFAULT_ = 'ControlDepositoFLB';
const PROP_SHEET_ID_ = 'FLB_SPREADSHEET_ID';
const SESION_SEGUNDOS_ = 6 * 60 * 60; // 6 horas
const MAX_INTENTOS_LOGIN_ = 5;
const BLOQUEO_MINUTOS_ = 15;
const MIN_LECTURAS_SPC_ = 10;

const HOJAS_CONFIG_ = {
  Usuarios: [
    'id_usuario', 'usuario', 'nombre', 'rol', 'hash_password', 'sal',
    'activo', 'intentos_fallidos', 'bloqueado_hasta', 'creado_en'
  ],
  Productos: [
    'id_producto', 'codigo_interno', 'gtin_ean13', 'codigo_sifaco',
    'nombre_comercial', 'monodroga', 'laboratorio', 'forma_farmaceutica',
    'presentacion', 'condicion_almacenaje', 'estante_heladera',
    'stock_minimo', 'stock_optimo', 'activo'
  ],
  Lotes: [
    'id_lote', 'id_producto', 'numero_lote', 'fecha_vencimiento',
    'cantidad_actual', 'fecha_ingreso', 'comprobante_ingreso',
    'estado_lote', 'accion_90_dias', 'motivo_cuarentena', 'activo'
  ],
  Movimientos: [
    'id_movimiento', 'tipo_movimiento', 'id_producto', 'id_lote',
    'cantidad', 'comprobante', 'motivo', 'id_usuario', 'fecha_hora',
    'requiere_revision', 'revisado_por', 'fecha_revision'
  ],
  Temperaturas: [
    'id_lectura', 'fecha_hora', 'turno', 'temp_actual', 'temp_min',
    'temp_max', 'humedad_relativa', 'estado_normativo', 'reglas_spc',
    'observaciones', 'id_usuario', 'cuarentena_activada'
  ],
  Pedidos_Drogueria: [
    'id_pedido', 'id_producto', 'cantidad_sugerida', 'cantidad_pedida',
    'disparador', 'estado_pedido', 'comprobante_remito', 'id_usuario',
    'fecha_hora'
  ],
  Auditoria: [
    'id_log', 'fecha_hora', 'id_usuario', 'rol', 'modulo', 'accion',
    'entidad_id', 'detalle_json', 'pendiente_revision', 'revisado_por',
    'fecha_revision'
  ],
  Importaciones_Sifaco: [
    'id_importacion', 'hash_archivo', 'nombre_archivo', 'filas_procesadas',
    'unidades_descontadas', 'discrepancias', 'id_usuario', 'fecha_hora'
  ]
};

const COLUMNAS_TEXTO_ = {
  Usuarios: ['id_usuario', 'usuario', 'hash_password', 'sal', 'bloqueado_hasta', 'creado_en'],
  Productos: ['id_producto', 'codigo_interno', 'gtin_ean13', 'codigo_sifaco', 'estante_heladera'],
  Lotes: ['id_lote', 'id_producto', 'numero_lote', 'fecha_vencimiento', 'fecha_ingreso', 'comprobante_ingreso'],
  Movimientos: ['id_movimiento', 'id_producto', 'id_lote', 'comprobante', 'id_usuario', 'fecha_hora', 'revisado_por', 'fecha_revision'],
  Temperaturas: ['id_lectura', 'fecha_hora', 'id_usuario'],
  Pedidos_Drogueria: ['id_pedido', 'id_producto', 'comprobante_remito', 'id_usuario', 'fecha_hora'],
  Auditoria: ['id_log', 'fecha_hora', 'id_usuario', 'entidad_id', 'revisado_por', 'fecha_revision'],
  Importaciones_Sifaco: ['id_importacion', 'hash_archivo', 'id_usuario', 'fecha_hora']
};

/**
 * Punto de entrada de la aplicación web
 */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Farmacia Las Boticarias — Stock, FEFO y Cadena de Frío')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Función de configuración inicial: crea la planilla ControlDepositoFLB,
 * todas las hojas con sus encabezados y el usuario administrador inicial.
 */
function configurarInicial() {
  const ss = obtenerOCrearPlanilla_();
  const nombresHojas = Object.keys(HOJAS_CONFIG_);

  nombresHojas.forEach(function(nombreHoja) {
    let sheet = ss.getSheetByName(nombreHoja);
    if (!sheet) {
      sheet = ss.insertSheet(nombreHoja);
    }
    const headers = HOJAS_CONFIG_[nombreHoja];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sheet.setFrozenRows(1);

    const colsTexto = COLUMNAS_TEXTO_[nombreHoja] || [];
    colsTexto.forEach(function(colName) {
      const idx = headers.indexOf(colName);
      if (idx !== -1) {
        sheet.getRange(2, idx + 1, 2000, 1).setNumberFormat('@');
      }
    });
  });

  // Eliminar Hoja 1 vacía si existe y sobra
  const hoja1 = ss.getSheetByName('Hoja 1') || ss.getSheetByName('Sheet1');
  if (hoja1 && ss.getSheets().length > 1) {
    ss.deleteSheet(hoja1);
  }

  // Crear usuario admin inicial si no existe
  const usuarios = leerFilasComoObjetos_(ss, 'Usuarios');
  const existeAdmin = usuarios.some(function(u) {
    return String(u.usuario || '').toLowerCase() === 'admin';
  });

  if (!existeAdmin) {
    const sal = generarSal_();
    const hash = hashPassword_('cambiar123', sal);
    const ahora = ahoraIso_();
    agregarFila_(ss, 'Usuarios', {
      id_usuario: 'USR-0001',
      usuario: 'admin',
      nombre: 'Director Técnico (Admin)',
      rol: 'DIRECTOR_TECNICO',
      hash_password: hash,
      sal: sal,
      activo: 'TRUE',
      intentos_fallidos: 0,
      bloqueado_hasta: '',
      creado_en: ahora
    });
  }

  const url = ss.getUrl();
  Logger.log('====================================================');
  Logger.log('Planilla configurada correctamente: ' + ss.getName());
  Logger.log('URL de la planilla: ' + url);
  Logger.log('Usuario inicial: admin / Contraseña: cambiar123');
  Logger.log('====================================================');
  return url;
}

function verPlanilla_() {
  const ss = obtenerOCrearPlanilla_();
  Logger.log('URL de la planilla: ' + ss.getUrl());
  return ss.getUrl();
}

function obtenerOCrearPlanilla_() {
  const props = PropertiesService.getScriptProperties();
  const idGuardado = props.getProperty(PROP_SHEET_ID_);
  if (idGuardado) {
    try {
      return SpreadsheetApp.openById(idGuardado);
    } catch (e) {
      // Si fue borrada, se vuelve a crear abajo
    }
  }
  const ss = SpreadsheetApp.create(NOMBRE_PLANILLA_DEFAULT_);
  props.setProperty(PROP_SHEET_ID_, ss.getId());
  return ss;
}

// ============================================================================
// UTILIDADES DE SEGURIDAD, SESIÓN Y DATOS
// ============================================================================

function esVerdadero_(val) {
  if (val === true || val === 1) return true;
  const s = String(val || '').trim().toUpperCase();
  return s === 'TRUE' || s === 'VERDADERO' || s === 'SI' || s === 'SÍ' || s === '1';
}

function sanitizarCelda_(val) {
  if (val === null || val === undefined) return '';
  if (typeof val === 'number' || typeof val === 'boolean') return val;
  const str = String(val);
  if (/^[=+\-@]/.test(str)) {
    return "'" + str;
  }
  return str;
}

function ahoraIso_() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'America/Argentina/Buenos_Aires', "yyyy-MM-dd'T'HH:mm:ss");
}

function hoyIso_() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'America/Argentina/Buenos_Aires', 'yyyy-MM-dd');
}

function generarId_(prefijo) {
  const rnd = Math.floor(Math.random() * 9000 + 1000);
  return prefijo + '-' + Date.now().toString(36).toUpperCase() + '-' + rnd;
}

function generarSal_() {
  return Utilities.getUuid().replace(/-/g, '').substring(0, 16);
}

function hashPassword_(password, sal) {
  const raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, sal + ':' + password, Utilities.Charset.UTF_8);
  return raw.map(function(b) {
    const v = (b < 0 ? b + 256 : b).toString(16);
    return v.length === 1 ? '0' + v : v;
  }).join('');
}

function sha256Texto_(texto) {
  const raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, texto, Utilities.Charset.UTF_8);
  return raw.map(function(b) {
    const v = (b < 0 ? b + 256 : b).toString(16);
    return v.length === 1 ? '0' + v : v;
  }).join('');
}

function validarSesion_(token, rolesPermitidos) {
  if (!token) {
    throw new Error('Sesión no iniciada o expirada. Por favor, volvé a ingresar.');
  }
  const cache = CacheService.getScriptCache();
  const raw = cache.get('SESION_' + token);
  if (!raw) {
    throw new Error('Tu sesión venció por inactividad (6 horas). Volvé a iniciar sesión.');
  }
  const sesion = JSON.parse(raw);
  // Renovar ventana de 6 horas en cada actividad
  cache.put('SESION_' + token, raw, SESION_SEGUNDOS_);

  if (rolesPermitidos && rolesPermitidos.length > 0) {
    if (rolesPermitidos.indexOf(sesion.rol) === -1) {
      throw new Error('No tenés permisos suficientes para realizar esta acción.');
    }
  }
  return sesion;
}

function leerFilasComoObjetos_(ss, nombreHoja) {
  const sheet = ss.getSheetByName(nombreHoja);
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2 || lastCol < 1) return [];

  const values = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  const headers = values[0].map(function(h) { return String(h).trim(); });
  const resultado = [];

  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    if (row.every(function(c) { return c === '' || c === null; })) continue;
    const obj = { _rowIndex: r + 1 };
    headers.forEach(function(h, idx) {
      let val = row[idx];
      if (val instanceof Date) {
        val = Utilities.formatDate(val, Session.getScriptTimeZone() || 'America/Argentina/Buenos_Aires', 'yyyy-MM-dd');
      }
      obj[h] = val;
    });
    resultado.push(obj);
  }
  return resultado;
}

function agregarFila_(ss, nombreHoja, obj) {
  const sheet = ss.getSheetByName(nombreHoja);
  const headers = HOJAS_CONFIG_[nombreHoja];
  const colsTexto = COLUMNAS_TEXTO_[nombreHoja] || [];
  const fila = headers.map(function(h) {
    return sanitizarCelda_(obj[h] !== undefined ? obj[h] : '');
  });
  const nextRow = sheet.getLastRow() + 1;
  const range = sheet.getRange(nextRow, 1, 1, headers.length);
  colsTexto.forEach(function(colName) {
    const idx = headers.indexOf(colName);
    if (idx !== -1) {
      sheet.getRange(nextRow, idx + 1).setNumberFormat('@');
    }
  });
  range.setValues([fila]);
}

function actualizarFila_(ss, nombreHoja, rowIndex, obj) {
  const sheet = ss.getSheetByName(nombreHoja);
  const headers = HOJAS_CONFIG_[nombreHoja];
  const colsTexto = COLUMNAS_TEXTO_[nombreHoja] || [];
  const fila = headers.map(function(h) {
    return sanitizarCelda_(obj[h] !== undefined ? obj[h] : '');
  });
  const range = sheet.getRange(rowIndex, 1, 1, headers.length);
  colsTexto.forEach(function(colName) {
    const idx = headers.indexOf(colName);
    if (idx !== -1) {
      sheet.getRange(rowIndex, idx + 1).setNumberFormat('@');
    }
  });
  range.setValues([fila]);
}

function registrarAuditoria_(ss, sesion, modulo, accion, entidadId, detalleObj, pendienteRevision) {
  agregarFila_(ss, 'Auditoria', {
    id_log: generarId_('LOG'),
    fecha_hora: ahoraIso_(),
    id_usuario: sesion.id_usuario,
    rol: sesion.rol,
    modulo: modulo,
    accion: accion,
    entidad_id: entidadId || '',
    detalle_json: JSON.stringify(detalleObj || {}),
    pendiente_revision: pendienteRevision ? 'TRUE' : 'FALSE',
    revisado_por: '',
    fecha_revision: ''
  });
}

// ============================================================================
// AUTENTICACIÓN Y GESTIÓN DE USUARIOS
// ============================================================================

function iniciarSesion(usuarioInput, passwordInput) {
  const usuarioStr = String(usuarioInput || '').trim().toLowerCase();
  const passStr = String(passwordInput || '');
  if (!usuarioStr || !passStr) {
    throw new Error('Ingresá usuario y contraseña.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = obtenerOCrearPlanilla_();
    const usuarios = leerFilasComoObjetos_(ss, 'Usuarios');
    const user = usuarios.find(function(u) {
      return String(u.usuario || '').trim().toLowerCase() === usuarioStr;
    });

    if (!user) {
      throw new Error('Usuario o contraseña incorrectos.');
    }
    if (!esVerdadero_(user.activo)) {
      throw new Error('Tu usuario está desactivado. Contactá al Director Técnico.');
    }

    const ahoraMs = Date.now();
    if (user.bloqueado_hasta) {
      const bloqMs = Date.parse(user.bloqueado_hasta);
      if (!isNaN(bloqMs) && bloqMs > ahoraMs) {
        const mins = Math.ceil((bloqMs - ahoraMs) / 60000);
        throw new Error('Usuario bloqueado por demasiados intentos fallidos. Probá de nuevo en ' + mins + ' minuto(s).');
      }
    }

    const hashCalculado = hashPassword_(passStr, String(user.sal || ''));
    if (hashCalculado !== String(user.hash_password || '')) {
      const nuevosIntentos = (Number(user.intentos_fallidos) || 0) + 1;
      user.intentos_fallidos = nuevosIntentos;
      if (nuevosIntentos >= MAX_INTENTOS_LOGIN_) {
        const hasta = new Date(ahoraMs + BLOQUEO_MINUTOS_ * 60000);
        user.bloqueado_hasta = Utilities.formatDate(hasta, Session.getScriptTimeZone() || 'America/Argentina/Buenos_Aires', "yyyy-MM-dd'T'HH:mm:ss");
        user.intentos_fallidos = 0;
        actualizarFila_(ss, 'Usuarios', user._rowIndex, user);
        throw new Error('Superaste los 5 intentos fallidos. Usuario bloqueado por 15 minutos.');
      }
      actualizarFila_(ss, 'Usuarios', user._rowIndex, user);
      throw new Error('Usuario o contraseña incorrectos. Intento ' + nuevosIntentos + ' de ' + MAX_INTENTOS_LOGIN_ + '.');
    }

    // Login exitoso: resetear contador
    user.intentos_fallidos = 0;
    user.bloqueado_hasta = '';
    actualizarFila_(ss, 'Usuarios', user._rowIndex, user);

    const token = Utilities.getUuid();
    const sesion = {
      token: token,
      id_usuario: String(user.id_usuario),
      usuario: String(user.usuario),
      nombre: String(user.nombre),
      rol: String(user.rol)
    };
    CacheService.getScriptCache().put('SESION_' + token, JSON.stringify(sesion), SESION_SEGUNDOS_);
    return sesion;
  } finally {
    lock.releaseLock();
  }
}

function cerrarSesion(token) {
  if (token) {
    CacheService.getScriptCache().remove('SESION_' + token);
  }
  return true;
}

function cambiarPasswordPropia(token, passActual, passNueva) {
  const sesion = validarSesion_(token, []);
  if (!passNueva || String(passNueva).length < 6) {
    throw new Error('La nueva contraseña debe tener al menos 6 caracteres.');
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = obtenerOCrearPlanilla_();
    const usuarios = leerFilasComoObjetos_(ss, 'Usuarios');
    const user = usuarios.find(function(u) { return String(u.id_usuario) === sesion.id_usuario; });
    if (!user) throw new Error('Usuario no encontrado.');

    const hashActual = hashPassword_(String(passActual || ''), String(user.sal || ''));
    if (hashActual !== String(user.hash_password)) {
      throw new Error('La contraseña actual es incorrecta.');
    }
    const nuevaSal = generarSal_();
    user.sal = nuevaSal;
    user.hash_password = hashPassword_(String(passNueva), nuevaSal);
    actualizarFila_(ss, 'Usuarios', user._rowIndex, user);
    registrarAuditoria_(ss, sesion, 'USUARIOS', 'CAMBIO_PASSWORD_PROPIA', user.id_usuario, {}, false);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

function listarUsuarios(token) {
  validarSesion_(token, ['DIRECTOR_TECNICO']);
  const ss = obtenerOCrearPlanilla_();
  return leerFilasComoObjetos_(ss, 'Usuarios').map(function(u) {
    return {
      id_usuario: String(u.id_usuario),
      usuario: String(u.usuario),
      nombre: String(u.nombre),
      rol: String(u.rol),
      activo: esVerdadero_(u.activo),
      creado_en: String(u.creado_en || '')
    };
  });
}

function guardarUsuarioAdmin(token, datos) {
  const sesion = validarSesion_(token, ['DIRECTOR_TECNICO']);
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = obtenerOCrearPlanilla_();
    const usuarios = leerFilasComoObjetos_(ss, 'Usuarios');
    const rolesValidos = ['DIRECTOR_TECNICO', 'RESPONSABLE_DEPOSITO', 'AUXILIAR_FARMACIA'];

    if (!rolesValidos.includes(datos.rol)) {
      throw new Error('Rol inválido.');
    }

    if (datos.id_usuario) {
      const existente = usuarios.find(function(u) { return String(u.id_usuario) === String(datos.id_usuario); });
      if (!existente) throw new Error('Usuario no encontrado.');
      if (String(existente.id_usuario) === sesion.id_usuario && !datos.activo) {
        throw new Error('No podés desactivar tu propio usuario.');
      }
      existente.nombre = String(datos.nombre || '').trim();
      existente.rol = datos.rol;
      existente.activo = datos.activo ? 'TRUE' : 'FALSE';
      if (datos.reset_password && String(datos.reset_password).length >= 6) {
        const nuevaSal = generarSal_();
        existente.sal = nuevaSal;
        existente.hash_password = hashPassword_(String(datos.reset_password), nuevaSal);
        existente.intentos_fallidos = 0;
        existente.bloqueado_hasta = '';
      }
      actualizarFila_(ss, 'Usuarios', existente._rowIndex, existente);
      registrarAuditoria_(ss, sesion, 'USUARIOS', 'EDITAR_USUARIO', existente.id_usuario, { rol: datos.rol, activo: datos.activo }, false);
    } else {
      const userLogin = String(datos.usuario || '').trim().toLowerCase();
      if (!userLogin || !datos.nombre || !datos.password || String(datos.password).length < 6) {
        throw new Error('Completá usuario, nombre y una contraseña de al menos 6 caracteres.');
      }
      const duplicado = usuarios.some(function(u) { return String(u.usuario || '').toLowerCase() === userLogin; });
      if (duplicado) throw new Error('Ya existe un usuario con ese nombre de ingreso.');

      const nuevoId = generarId_('USR');
      const sal = generarSal_();
      agregarFila_(ss, 'Usuarios', {
        id_usuario: nuevoId,
        usuario: userLogin,
        nombre: String(datos.nombre).trim(),
        rol: datos.rol,
        hash_password: hashPassword_(String(datos.password), sal),
        sal: sal,
        activo: 'TRUE',
        intentos_fallidos: 0,
        bloqueado_hasta: '',
        creado_en: ahoraIso_()
      });
      registrarAuditoria_(ss, sesion, 'USUARIOS', 'CREAR_USUARIO', nuevoId, { usuario: userLogin, rol: datos.rol }, false);
    }
    return listarUsuarios(token);
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// CÁLCULO DINÁMICO DE ESTADOS DE LOTE, UBICACIÓN Y REPOSICIÓN
// ============================================================================

function normalizarFechaVencimiento_(fechaStr) {
  const s = String(fechaStr || '').trim();
  const mMy = s.match(/^(\d{1,2})[\/\-](\d{4})$/);
  if (mMy) {
    const mes = parseInt(mMy[1], 10);
    const anio = parseInt(mMy[2], 10);
    const ultimoDia = new Date(anio, mes, 0);
    return Utilities.formatDate(ultimoDia, Session.getScriptTimeZone() || 'America/Argentina/Buenos_Aires', 'yyyy-MM-dd');
  }
  const mDmy = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
  if (mDmy) {
    return mDmy[3] + '-' + mDmy[2].padStart(2, '0') + '-' + mDmy[1].padStart(2, '0');
  }
  if (/^\d{6}$/.test(s)) {
    const anio = 2000 + parseInt(s.substring(0, 2), 10);
    const mes = parseInt(s.substring(2, 4), 10);
    let dia = parseInt(s.substring(4, 6), 10);
    if (dia === 0) {
      const u = new Date(anio, mes, 0);
      return Utilities.formatDate(u, Session.getScriptTimeZone() || 'America/Argentina/Buenos_Aires', 'yyyy-MM-dd');
    }
    return anio + '-' + String(mes).padStart(2, '0') + '-' + String(dia).padStart(2, '0');
  }
  return s;
}

function calcularDiasRestantes_(fechaVencIso) {
  const norm = normalizarFechaVencimiento_(fechaVencIso);
  const partes = norm.split('-');
  if (partes.length !== 3) return 9999;
  const venc = new Date(Number(partes[0]), Number(partes[1]) - 1, Number(partes[2]), 23, 59, 59);
  const hoy = new Date();
  hoy.setHours(0, 0, 0, 0);
  return Math.floor((venc.getTime() - hoy.getTime()) / (1000 * 60 * 60 * 24));
}

function calcularEstadoEfectivoLote_(lote) {
  const cant = Number(lote.cantidad_actual) || 0;
  if (cant <= 0) return 'AGOTADO';
  if (String(lote.estado_lote) === 'CUARENTENA') return 'CUARENTENA';
  const dias = calcularDiasRestantes_(lote.fecha_vencimiento);
  if (dias < 0) return 'VENCIDO';
  if (dias <= 90) return 'ALERTA_90_DIAS';
  return 'ACTIVO';
}

function calcularUbicacionTexto_(prod) {
  if (String(prod.condicion_almacenaje) === 'CADENA_FRIO') {
    const est = prod.estante_heladera || '1';
    return 'Heladera (2–8 °C) · Estante ' + est + ' · Orden A–Z: ' + prod.nombre_comercial;
  }
  return 'Estantería General · Lab: ' + prod.laboratorio + ' → ' + prod.nombre_comercial + ' → ' + prod.presentacion;
}

function obtenerIndiceOrdenHeladera_(productos) {
  const frios = productos
    .filter(function(p) { return esVerdadero_(p.activo) && String(p.condicion_almacenaje) === 'CADENA_FRIO'; })
    .sort(function(a, b) {
      return String(a.nombre_comercial || '').localeCompare(String(b.nombre_comercial || ''), 'es');
    });
  const mapa = {};
  frios.forEach(function(p, i) { mapa[p.id_producto] = i + 1; });
  return mapa;
}

// ============================================================================
// CARGA INICIAL DEL PANEL (BOOTSTRAP)
// ============================================================================

function obtenerEstadoSistema(token) {
  const sesion = validarSesion_(token, []);
  const ss = obtenerOCrearPlanilla_();

  const productosRaw = leerFilasComoObjetos_(ss, 'Productos').filter(function(p) { return esVerdadero_(p.activo); });
  const lotesRaw = leerFilasComoObjetos_(ss, 'Lotes').filter(function(l) { return esVerdadero_(l.activo); });
  const tempsRaw = leerFilasComoObjetos_(ss, 'Temperaturas');
  const pedidosRaw = leerFilasComoObjetos_(ss, 'Pedidos_Drogueria');
  const auditoriaRaw = leerFilasComoObjetos_(ss, 'Auditoria');

  const mapaOrdenFrio = obtenerIndiceOrdenHeladera_(productosRaw);
  const prodMap = {};
  productosRaw.forEach(function(p) {
    prodMap[p.id_producto] = p;
  });

  const lotes = lotesRaw.map(function(l) {
    const prod = prodMap[l.id_producto] || {};
    const dias = calcularDiasRestantes_(l.fecha_vencimiento);
    const estadoEfectivo = calcularEstadoEfectivoLote_(l);
    return {
      id_lote: String(l.id_lote),
      id_producto: String(l.id_producto),
      numero_lote: String(l.numero_lote),
      fecha_vencimiento: normalizarFechaVencimiento_(l.fecha_vencimiento),
      dias_restantes: dias,
      cantidad_actual: Number(l.cantidad_actual) || 0,
      fecha_ingreso: String(l.fecha_ingreso || ''),
      comprobante_ingreso: String(l.comprobante_ingreso || ''),
      estado_efectivo: estadoEfectivo,
      accion_90_dias: String(l.accion_90_dias || ''),
      motivo_cuarentena: String(l.motivo_cuarentena || ''),
      nombre_comercial: String(prod.nombre_comercial || 'Producto desconocido'),
      laboratorio: String(prod.laboratorio || ''),
      presentacion: String(prod.presentacion || ''),
      condicion_almacenaje: String(prod.condicion_almacenaje || 'AMBIENTE'),
      estante_heladera: String(prod.estante_heladera || ''),
      ubicacion_texto: prod.id_producto ? calcularUbicacionTexto_(prod) : ''
    };
  });

  const productos = productosRaw.map(function(p) {
    const lotesProd = lotes.filter(function(l) { return l.id_producto === p.id_producto; });
    const stockUtil = lotesProd
      .filter(function(l) {
        return l.estado_efectivo === 'ACTIVO' ||
          (l.estado_efectivo === 'ALERTA_90_DIAS' && l.accion_90_dias !== 'RETIRADO_DEVOLUCION');
      })
      .reduce(function(acc, l) { return acc + l.cantidad_actual; }, 0);

    const stockCuarentena = lotesProd
      .filter(function(l) { return l.estado_efectivo === 'CUARENTENA'; })
      .reduce(function(acc, l) { return acc + l.cantidad_actual; }, 0);

    return {
      id_producto: String(p.id_producto),
      codigo_interno: String(p.codigo_interno || ''),
      gtin_ean13: String(p.gtin_ean13 || ''),
      codigo_sifaco: String(p.codigo_sifaco || ''),
      nombre_comercial: String(p.nombre_comercial || ''),
      monodroga: String(p.monodroga || ''),
      laboratorio: String(p.laboratorio || ''),
      forma_farmaceutica: String(p.forma_farmaceutica || ''),
      presentacion: String(p.presentacion || ''),
      condicion_almacenaje: String(p.condicion_almacenaje || 'AMBIENTE'),
      estante_heladera: String(p.estante_heladera || ''),
      orden_alfabetico_heladera: mapaOrdenFrio[p.id_producto] || null,
      stock_minimo: Number(p.stock_minimo) || 0,
      stock_optimo: Number(p.stock_optimo) || 0,
      stock_util: stockUtil,
      stock_cuarentena: stockCuarentena,
      ubicacion_texto: calcularUbicacionTexto_(p)
    };
  });

  productos.sort(function(a, b) {
    if (a.condicion_almacenaje !== b.condicion_almacenaje) {
      return a.condicion_almacenaje === 'AMBIENTE' ? -1 : 1;
    }
    if (a.condicion_almacenaje === 'CADENA_FRIO') {
      const estCmp = String(a.estante_heladera).localeCompare(String(b.estante_heladera));
      if (estCmp !== 0) return estCmp;
      return a.nombre_comercial.localeCompare(b.nombre_comercial, 'es');
    }
    const labCmp = a.laboratorio.localeCompare(b.laboratorio, 'es');
    if (labCmp !== 0) return labCmp;
    const nomCmp = a.nombre_comercial.localeCompare(b.nombre_comercial, 'es');
    if (nomCmp !== 0) return nomCmp;
    return a.presentacion.localeCompare(b.presentacion, 'es');
  });

  const sugerenciasReposicion = productos
    .filter(function(p) { return p.stock_util <= p.stock_minimo; })
    .map(function(p) {
      const cantSugerida = Math.max(1, p.stock_optimo - p.stock_util);
      const tieneRetiro90 = lotes.some(function(l) {
        return l.id_producto === p.id_producto &&
          (l.accion_90_dias === 'RETIRADO_DEVOLUCION' || l.estado_efectivo === 'ALERTA_90_DIAS');
      });
      return {
        id_producto: p.id_producto,
        codigo_interno: p.codigo_interno,
        gtin_ean13: p.gtin_ean13,
        nombre_comercial: p.nombre_comercial,
        laboratorio: p.laboratorio,
        presentacion: p.presentacion,
        stock_util: p.stock_util,
        stock_minimo: p.stock_minimo,
        stock_optimo: p.stock_optimo,
        cantidad_sugerida: cantSugerida,
        motivo: tieneRetiro90 ? 'Quiebre por retiro/alerta 90 días + Stock mínimo' : 'Quiebre de Stock Mínimo'
      };
    });

  const analisisSpc = calcularAnalisisSpc_(tempsRaw);

  const revisionesPendientes = auditoriaRaw
    .filter(function(a) { return esVerdadero_(a.pendiente_revision); })
    .slice(-50)
    .reverse()
    .map(function(a) {
      return {
        id_log: String(a.id_log),
        fecha_hora: String(a.fecha_hora),
        id_usuario: String(a.id_usuario),
        rol: String(a.rol),
        modulo: String(a.modulo),
        accion: String(a.accion),
        entidad_id: String(a.entidad_id),
        detalle_json: String(a.detalle_json)
      };
    });

  return {
    sesion: sesion,
    productos: productos,
    lotes: lotes,
    sugerenciasReposicion: sugerenciasReposicion,
    pedidosDrogueria: pedidosRaw.slice(-50).reverse(),
    temperaturas: tempsRaw.slice(-120),
    analisisSpc: analisisSpc,
    revisionesPendientes: revisionesPendientes,
    auditoriaReciente: auditoriaRaw.slice(-60).reverse()
  };
}

// ============================================================================
// MÓDULO CATÁLOGO DE ESPECIALIDADES MEDICINALES
// ============================================================================

function guardarProducto(token, datos) {
  const sesion = validarSesion_(token, ['DIRECTOR_TECNICO', 'RESPONSABLE_DEPOSITO']);
  const nombre = String(datos.nombre_comercial || '').trim();
  const lab = String(datos.laboratorio || '').trim();
  const pres = String(datos.presentacion || '').trim();
  if (!nombre || !lab || !pres) {
    throw new Error('Nombre comercial, laboratorio y presentación son obligatorios.');
  }

  const condicion = datos.condicion_almacenaje === 'CADENA_FRIO' ? 'CADENA_FRIO' : 'AMBIENTE';
  const estante = condicion === 'CADENA_FRIO' ? String(datos.estante_heladera || '1') : '';
  if (condicion === 'CADENA_FRIO' && ['1', '2', '3'].indexOf(estante) === -1) {
    throw new Error('Para cadena de frío debés indicar estante 1, 2 o 3.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = obtenerOCrearPlanilla_();
    const productos = leerFilasComoObjetos_(ss, 'Productos');
    const pendienteRev = sesion.rol === 'RESPONSABLE_DEPOSITO';

    if (datos.id_producto) {
      const prod = productos.find(function(p) { return String(p.id_producto) === String(datos.id_producto); });
      if (!prod) throw new Error('Especialidad medicinal no encontrada.');
      prod.codigo_interno = String(datos.codigo_interno || '').trim();
      prod.gtin_ean13 = String(datos.gtin_ean13 || '').trim();
      prod.codigo_sifaco = String(datos.codigo_sifaco || '').trim();
      prod.nombre_comercial = nombre;
      prod.monodroga = String(datos.monodroga || '').trim();
      prod.laboratorio = lab;
      prod.forma_farmaceutica = String(datos.forma_farmaceutica || '').trim();
      prod.presentacion = pres;
      prod.condicion_almacenaje = condicion;
      prod.estante_heladera = estante;
      prod.stock_minimo = Math.max(0, Number(datos.stock_minimo) || 0);
      prod.stock_optimo = Math.max(prod.stock_minimo, Number(datos.stock_optimo) || 0);
      actualizarFila_(ss, 'Productos', prod._rowIndex, prod);
      registrarAuditoria_(ss, sesion, 'CATALOGO', 'EDITAR_PRODUCTO', prod.id_producto, { nombre: nombre, stock_minimo: prod.stock_minimo }, pendienteRev);
    } else {
      const nuevoId = generarId_('PRD');
      agregarFila_(ss, 'Productos', {
        id_producto: nuevoId,
        codigo_interno: String(datos.codigo_interno || '').trim(),
        gtin_ean13: String(datos.gtin_ean13 || '').trim(),
        codigo_sifaco: String(datos.codigo_sifaco || '').trim(),
        nombre_comercial: nombre,
        monodroga: String(datos.monodroga || '').trim(),
        laboratorio: lab,
        forma_farmaceutica: String(datos.forma_farmaceutica || '').trim(),
        presentacion: pres,
        condicion_almacenaje: condicion,
        estante_heladera: estante,
        stock_minimo: Math.max(0, Number(datos.stock_minimo) || 0),
        stock_optimo: Math.max(0, Number(datos.stock_optimo) || 0),
        activo: 'TRUE'
      });
      registrarAuditoria_(ss, sesion, 'CATALOGO', 'ALTA_PRODUCTO', nuevoId, { nombre: nombre }, pendienteRev);
    }
    return obtenerEstadoSistema(token);
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// RF-01: INGRESO ÁGIL DE MERCADERÍA (GS1 / DATAMATRIX / EAN-13)
// ============================================================================

function registrarIngresoMercaderia(token, payload) {
  const sesion = validarSesion_(token, ['DIRECTOR_TECNICO', 'RESPONSABLE_DEPOSITO', 'AUXILIAR_FARMACIA']);
  const items = payload.items || [];
  const comprobante = String(payload.comprobante || '').trim();
  if (!comprobante) {
    throw new Error('Ingresá el número de remito o factura de la droguería.');
  }
  if (!items.length) {
    throw new Error('No hay ítems escaneados para confirmar el ingreso.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = obtenerOCrearPlanilla_();
    const productos = leerFilasComoObjetos_(ss, 'Productos').filter(function(p) { return esVerdadero_(p.activo); });
    const lotes = leerFilasComoObjetos_(ss, 'Lotes').filter(function(l) { return esVerdadero_(l.activo); });
    const ahora = ahoraIso_();
    const hoy = hoyIso_();
    const guiaEstibaje = [];

    items.forEach(function(item) {
      const prod = productos.find(function(p) { return String(p.id_producto) === String(item.id_producto); });
      if (!prod) {
        throw new Error('Uno de los productos escaneados no existe en el catálogo.');
      }
      const numLote = String(item.numero_lote || '').trim().toUpperCase();
      const vencNorm = normalizarFechaVencimiento_(item.fecha_vencimiento);
      const cant = Number(item.cantidad) || 0;
      if (!numLote || !vencNorm || cant <= 0) {
        throw new Error('Verificá lote, vencimiento y cantidad en todos los ítems.');
      }

      let loteExistente = lotes.find(function(l) {
        return String(l.id_producto) === String(prod.id_producto) &&
          String(l.numero_lote).toUpperCase() === numLote &&
          normalizarFechaVencimiento_(l.fecha_vencimiento) === vencNorm;
      });

      let idLoteUsado = '';
      if (loteExistente) {
        loteExistente.cantidad_actual = (Number(loteExistente.cantidad_actual) || 0) + cant;
        if (loteExistente.estado_lote === 'AGOTADO') {
          loteExistente.estado_lote = 'ACTIVO';
        }
        actualizarFila_(ss, 'Lotes', loteExistente._rowIndex, loteExistente);
        idLoteUsado = loteExistente.id_lote;
      } else {
        idLoteUsado = generarId_('LOT');
        const nuevoLote = {
          id_lote: idLoteUsado,
          id_producto: prod.id_producto,
          numero_lote: numLote,
          fecha_vencimiento: vencNorm,
          cantidad_actual: cant,
          fecha_ingreso: hoy,
          comprobante_ingreso: comprobante,
          estado_lote: 'ACTIVO',
          accion_90_dias: '',
          motivo_cuarentena: '',
          activo: 'TRUE'
        };
        agregarFila_(ss, 'Lotes', nuevoLote);
        lotes.push(nuevoLote);
      }

      agregarFila_(ss, 'Movimientos', {
        id_movimiento: generarId_('MOV'),
        tipo_movimiento: 'INGRESO_DROGUERIA',
        id_producto: prod.id_producto,
        id_lote: idLoteUsado,
        cantidad: cant,
        comprobante: comprobante,
        motivo: payload.conciliacion_pdf ? 'Ingreso conciliado con PDF droguería' : 'Ingreso por remito papel',
        id_usuario: sesion.id_usuario,
        fecha_hora: ahora,
        requiere_revision: 'FALSE',
        revisado_por: '',
        fecha_revision: ''
      });

      guiaEstibaje.push({
        id_producto: prod.id_producto,
        nombre_comercial: prod.nombre_comercial,
        laboratorio: prod.laboratorio,
        presentacion: prod.presentacion,
        condicion_almacenaje: prod.condicion_almacenaje,
        estante_heladera: prod.estante_heladera,
        numero_lote: numLote,
        fecha_vencimiento: vencNorm,
        cantidad: cant,
        ubicacion_texto: calcularUbicacionTexto_(prod)
      });
    });

    guiaEstibaje.sort(function(a, b) {
      if (a.condicion_almacenaje !== b.condicion_almacenaje) {
        return a.condicion_almacenaje === 'CADENA_FRIO' ? -1 : 1;
      }
      if (a.condicion_almacenaje === 'CADENA_FRIO') {
        const e = String(a.estante_heladera).localeCompare(String(b.estante_heladera));
        if (e !== 0) return e;
        return a.nombre_comercial.localeCompare(b.nombre_comercial, 'es');
      }
      const l = a.laboratorio.localeCompare(b.laboratorio, 'es');
      if (l !== 0) return l;
      return a.nombre_comercial.localeCompare(b.nombre_comercial, 'es');
    });

    registrarAuditoria_(ss, sesion, 'INGRESOS', 'CONFIRMAR_INGRESO', comprobante, { total_items: items.length }, false);
    const estado = obtenerEstadoSistema(token);
    estado.guiaEstibaje = guiaEstibaje;
    return estado;
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// RF-02: EGRESOS FEFO E IMPORTACIÓN DESDE SIFACO
// ============================================================================

function procesarEgresosSifaco(token, payload) {
  const sesion = validarSesion_(token, ['DIRECTOR_TECNICO', 'RESPONSABLE_DEPOSITO', 'AUXILIAR_FARMACIA']);
  const filas = payload.filas || [];
  const nombreArchivo = String(payload.nombre_archivo || 'SIFACO_EXPORT');
  if (!filas.length) {
    throw new Error('No se encontraron filas válidas para importar.');
  }

  const hashContenido = sha256Texto_(JSON.stringify(filas));
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const ss = obtenerOCrearPlanilla_();
    const importacionesPrevias = leerFilasComoObjetos_(ss, 'Importaciones_Sifaco');
    const yaProcesado = importacionesPrevias.some(function(imp) {
      return String(imp.hash_archivo) === hashContenido;
    });
    if (yaProcesado && !payload.forzar_reproceso) {
      throw new Error('Este archivo de egresos SIFACO ya fue importado anteriormente (control anti-duplicados).');
    }

    const productos = leerFilasComoObjetos_(ss, 'Productos').filter(function(p) { return esVerdadero_(p.activo); });
    const lotes = leerFilasComoObjetos_(ss, 'Lotes').filter(function(l) { return esVerdadero_(l.activo); });
    const ahora = ahoraIso_();
    const discrepancias = [];
    let unidadesDescontadas = 0;

    filas.forEach(function(fila, idx) {
      const cod = String(fila.codigo || '').trim();
      const cantPedida = Number(fila.cantidad) || 0;
      const comprobante = String(fila.comprobante || nombreArchivo).trim();
      if (!cod || cantPedida <= 0) return;

      const prod = productos.find(function(p) {
        return String(p.codigo_sifaco) === cod || String(p.gtin_ean13) === cod || String(p.codigo_interno) === cod;
      });

      if (!prod) {
        discrepancias.push({
          fila: idx + 1,
          codigo: cod,
          descripcion: fila.descripcion || '',
          cantidad: cantPedida,
          motivo: 'Código no vinculado en catálogo maestro'
        });
        return;
      }

      const lotesDisponibles = lotes
        .filter(function(l) {
          const est = calcularEstadoEfectivoLote_(l);
          return String(l.id_producto) === String(prod.id_producto) &&
            (est === 'ACTIVO' || est === 'ALERTA_90_DIAS') &&
            Number(l.cantidad_actual) > 0;
        })
        .sort(function(a, b) {
          return normalizarFechaVencimiento_(a.fecha_vencimiento).localeCompare(normalizarFechaVencimiento_(b.fecha_vencimiento));
        });

      let restante = cantPedida;
      lotesDisponibles.forEach(function(lote) {
        if (restante <= 0) return;
        const disp = Number(lote.cantidad_actual) || 0;
        const aDescontar = Math.min(disp, restante);
        lote.cantidad_actual = disp - aDescontar;
        if (lote.cantidad_actual === 0) {
          lote.estado_lote = 'AGOTADO';
        }
        actualizarFila_(ss, 'Lotes', lote._rowIndex, lote);

        agregarFila_(ss, 'Movimientos', {
          id_movimiento: generarId_('MOV'),
          tipo_movimiento: 'EGRESO_SIFACO_FEFO',
          id_producto: prod.id_producto,
          id_lote: lote.id_lote,
          cantidad: -aDescontar,
          comprobante: comprobante,
          motivo: 'Importación SIFACO (' + nombreArchivo + ')',
          id_usuario: sesion.id_usuario,
          fecha_hora: ahora,
          requiere_revision: 'FALSE',
          revisado_por: '',
          fecha_revision: ''
        });

        unidadesDescontadas += aDescontar;
        restante -= aDescontar;
      });

      if (restante > 0) {
        discrepancias.push({
          fila: idx + 1,
          codigo: cod,
          descripcion: prod.nombre_comercial,
          cantidad_faltante: restante,
          motivo: 'Stock útil insuficiente en el sistema para cubrir venta SIFACO'
        });
      }
    });

    agregarFila_(ss, 'Importaciones_Sifaco', {
      id_importacion: generarId_('IMP'),
      hash_archivo: hashContenido,
      nombre_archivo: nombreArchivo,
      filas_procesadas: filas.length,
      unidades_descontadas: unidadesDescontadas,
      discrepancias: discrepancias.length,
      id_usuario: sesion.id_usuario,
      fecha_hora: ahora
    });

    registrarAuditoria_(ss, sesion, 'EGRESOS_SIFACO', 'IMPORTAR_SIFACO', nombreArchivo, {
      filas: filas.length,
      unidades: unidadesDescontadas,
      discrepancias: discrepancias.length
    }, false);

    const estado = obtenerEstadoSistema(token);
    estado.resultadoSifaco = {
      filas_procesadas: filas.length,
      unidades_descontadas: unidadesDescontadas,
      discrepancias: discrepancias
    };
    return estado;
  } finally {
    lock.releaseLock();
  }
}

function registrarEgresoManual(token, payload) {
  const sesion = validarSesion_(token, ['DIRECTOR_TECNICO', 'RESPONSABLE_DEPOSITO', 'AUXILIAR_FARMACIA']);
  const idLote = String(payload.id_lote || '');
  const cant = Number(payload.cantidad) || 0;
  const tipo = String(payload.tipo_baja || '').trim();
  const motivo = String(payload.motivo || '').trim();

  if (!idLote || cant <= 0 || !tipo || !motivo) {
    throw new Error('Completá lote, cantidad, tipo de baja y motivo obligatorio.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = obtenerOCrearPlanilla_();
    const lotes = leerFilasComoObjetos_(ss, 'Lotes');
    const lote = lotes.find(function(l) { return String(l.id_lote) === idLote; });
    if (!lote) throw new Error('Lote no encontrado.');

    const disp = Number(lote.cantidad_actual) || 0;
    if (cant > disp) {
      throw new Error('La cantidad a dar de baja supera el stock disponible del lote (' + disp + ').');
    }

    lote.cantidad_actual = disp - cant;
    if (lote.cantidad_actual === 0) {
      lote.estado_lote = 'AGOTADO';
    }
    actualizarFila_(ss, 'Lotes', lote._rowIndex, lote);

    const pendienteRev = sesion.rol === 'RESPONSABLE_DEPOSITO';
    agregarFila_(ss, 'Movimientos', {
      id_movimiento: generarId_('MOV'),
      tipo_movimiento: 'BAJA_' + tipo.toUpperCase(),
      id_producto: lote.id_producto,
      id_lote: lote.id_lote,
      cantidad: -cant,
      comprobante: String(payload.comprobante || ''),
      motivo: motivo,
      id_usuario: sesion.id_usuario,
      fecha_hora: ahoraIso_(),
      requiere_revision: pendienteRev ? 'TRUE' : 'FALSE',
      revisado_por: '',
      fecha_revision: ''
    });

    registrarAuditoria_(ss, sesion, 'EGRESOS_MANUAL', 'BAJA_MANUAL', lote.id_lote, { tipo: tipo, cantidad: cant, motivo: motivo }, pendienteRev);
    return obtenerEstadoSistema(token);
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// RF-03: GESTIÓN DE LOTES EN ALERTA 90 DÍAS Y CUARENTENA
// ============================================================================

function gestionarLoteAlerta90(token, idLote, accion) {
  const sesion = validarSesion_(token, ['DIRECTOR_TECNICO', 'RESPONSABLE_DEPOSITO', 'AUXILIAR_FARMACIA']);
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = obtenerOCrearPlanilla_();
    const lotes = leerFilasComoObjetos_(ss, 'Lotes');
    const lote = lotes.find(function(l) { return String(l.id_lote) === String(idLote); });
    if (!lote) throw new Error('Lote no encontrado.');

    if (accion === 'RETIRAR_DEVOLUCION') {
      lote.estado_lote = 'CUARENTENA';
      lote.accion_90_dias = 'RETIRADO_DEVOLUCION';
      lote.motivo_cuarentena = 'Retiro preventivo por vencimiento próximo (<= 90 días)';
    } else if (accion === 'EXHIBICION_PRIORITARIA') {
      lote.accion_90_dias = 'EXHIBICION_PRIORITARIA';
    } else {
      throw new Error('Acción inválida.');
    }

    actualizarFila_(ss, 'Lotes', lote._rowIndex, lote);
    registrarAuditoria_(ss, sesion, 'VENCIMIENTOS', accion, lote.id_lote, { numero_lote: lote.numero_lote }, false);
    return obtenerEstadoSistema(token);
  } finally {
    lock.releaseLock();
  }
}

function resolverCuarentenaDT(token, payload) {
  const sesion = validarSesion_(token, ['DIRECTOR_TECNICO']);
  const idsLotes = payload.ids_lotes || [];
  const decision = String(payload.decision || '');
  const dictamen = String(payload.dictamen || '').trim();

  if (!idsLotes.length || !dictamen || ['LIBERAR', 'BAJA_DEFINITIVA'].indexOf(decision) === -1) {
    throw new Error('Seleccioná al menos un lote, la decisión y redactá el dictamen técnico obligatorio.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = obtenerOCrearPlanilla_();
    const lotes = leerFilasComoObjetos_(ss, 'Lotes');
    const ahora = ahoraIso_();

    idsLotes.forEach(function(idLote) {
      const lote = lotes.find(function(l) { return String(l.id_lote) === String(idLote); });
      if (!lote) return;

      if (decision === 'LIBERAR') {
        lote.estado_lote = 'ACTIVO';
        lote.motivo_cuarentena = '';
        actualizarFila_(ss, 'Lotes', lote._rowIndex, lote);
        registrarAuditoria_(ss, sesion, 'CUARENTENA_DT', 'LIBERACION_CUARENTENA', lote.id_lote, { dictamen: dictamen }, false);
      } else {
        const cantBaja = Number(lote.cantidad_actual) || 0;
        lote.cantidad_actual = 0;
        lote.estado_lote = 'AGOTADO';
        lote.motivo_cuarentena = 'Baja definitiva DT: ' + dictamen;
        actualizarFila_(ss, 'Lotes', lote._rowIndex, lote);

        agregarFila_(ss, 'Movimientos', {
          id_movimiento: generarId_('MOV'),
          tipo_movimiento: 'BAJA_DICTAMEN_DT',
          id_producto: lote.id_producto,
          id_lote: lote.id_lote,
          cantidad: -cantBaja,
          comprobante: 'DICTAMEN-DT',
          motivo: dictamen,
          id_usuario: sesion.id_usuario,
          fecha_hora: ahora,
          requiere_revision: 'FALSE',
          revisado_por: sesion.id_usuario,
          fecha_revision: ahora
        });
        registrarAuditoria_(ss, sesion, 'CUARENTENA_DT', 'BAJA_DEFINITIVA_CUARENTENA', lote.id_lote, { dictamen: dictamen, unidades: cantBaja }, false);
      }
    });

    return obtenerEstadoSistema(token);
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// RF-04: CADENA DE FRÍO Y PERFIL TÉRMICO SIX SIGMA (SPC)
// ============================================================================

function registrarTemperatura(token, payload) {
  const sesion = validarSesion_(token, ['DIRECTOR_TECNICO', 'RESPONSABLE_DEPOSITO', 'AUXILIAR_FARMACIA']);
  const tAct = Number(payload.temp_actual);
  const tMin = Number(payload.temp_min);
  const tMax = Number(payload.temp_max);
  const hum = Number(payload.humedad_relativa);
  const turno = String(payload.turno || '').trim();

  if (isNaN(tAct) || isNaN(tMin) || isNaN(tMax) || isNaN(hum) || !turno) {
    throw new Error('Completá temperatura actual, mínima, máxima, humedad relativa y turno.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = obtenerOCrearPlanilla_();
    const tempsPrevias = leerFilasComoObjetos_(ss, 'Temperaturas');
    const esExcursion = tAct < 2.0 || tAct > 8.0 || tMin < 2.0 || tMax > 8.0;
    const estadoNormativo = esExcursion ? 'EXCURSION_TERMICA' : 'CONFORME';

    const seriePrueba = tempsPrevias.concat([{ temp_actual: tAct, fecha_hora: ahoraIso_() }]);
    const spcNuevo = calcularAnalisisSpc_(seriePrueba);
    const reglasActivas = spcNuevo.alertas_activas.join(' | ');

    let cuarentenaActivada = false;
    if (esExcursion) {
      const productos = leerFilasComoObjetos_(ss, 'Productos');
      const idsFrio = {};
      productos.forEach(function(p) {
        if (String(p.condicion_almacenaje) === 'CADENA_FRIO') idsFrio[p.id_producto] = true;
      });

      const lotes = leerFilasComoObjetos_(ss, 'Lotes');
      lotes.forEach(function(l) {
        if (idsFrio[l.id_producto] && esVerdadero_(l.activo) && Number(l.cantidad_actual) > 0 && l.estado_lote !== 'CUARENTENA') {
          l.estado_lote = 'CUARENTENA';
          l.motivo_cuarentena = 'Excursión térmica heladera (' + tAct + '°C / min ' + tMin + '°C / max ' + tMax + '°C)';
          actualizarFila_(ss, 'Lotes', l._rowIndex, l);
          cuarentenaActivada = true;
        }
      });
    }

    const idLectura = generarId_('TMP');
    agregarFila_(ss, 'Temperaturas', {
      id_lectura: idLectura,
      fecha_hora: ahoraIso_(),
      turno: turno,
      temp_actual: tAct,
      temp_min: tMin,
      temp_max: tMax,
      humedad_relativa: hum,
      estado_normativo: estadoNormativo,
      reglas_spc: reglasActivas,
      observaciones: String(payload.observaciones || '').trim(),
      id_usuario: sesion.id_usuario,
      cuarentena_activada: cuarentenaActivada ? 'TRUE' : 'FALSE'
    });

    registrarAuditoria_(ss, sesion, 'CADENA_FRIO', esExcursion ? 'EXCURSION_TERMICA' : 'LECTURA_CONFORME', idLectura, {
      temp_actual: tAct,
      temp_min: tMin,
      temp_max: tMax,
      cuarentena: cuarentenaActivada
    }, false);

    return obtenerEstadoSistema(token);
  } finally {
    lock.releaseLock();
  }
}

function calcularAnalisisSpc_(lecturas) {
  const LIE = 2.0;
  const LSE = 8.0;
  const vals = lecturas
    .map(function(r) { return Number(r.temp_actual); })
    .filter(function(v) { return !isNaN(v); });

  const n = vals.length;
  if (n === 0) {
    return {
      n: 0,
      suficientes_muestras: false,
      media: 5.0,
      sigma: 0,
      lcs: 8.0,
      lci: 2.0,
      cp: null,
      cpk: null,
      alertas_activas: []
    };
  }

  const suma = vals.reduce(function(a, b) { return a + b; }, 0);
  const media = suma / n;

  let sigma = 0;
  if (n >= 2) {
    let sumaMr = 0;
    for (let i = 1; i < n; i++) {
      sumaMr += Math.abs(vals[i] - vals[i - 1]);
    }
    const mrBar = sumaMr / (n - 1);
    sigma = mrBar / 1.128;
  }

  const suficientes = n >= MIN_LECTURAS_SPC_ && sigma > 0;
  const lcs = suficientes ? Number((media + 3 * sigma).toFixed(2)) : LSE;
  const lci = suficientes ? Number((media - 3 * sigma).toFixed(2)) : LIE;
  const cp = suficientes ? Number(((LSE - LIE) / (6 * sigma)).toFixed(2)) : null;
  const cpk = suficientes
    ? Number(Math.min((LSE - media) / (3 * sigma), (media - LIE) / (3 * sigma)).toFixed(2))
    : null;

  const alertas = [];
  if (suficientes) {
    const ultimo = vals[n - 1];
    if (ultimo > lcs || ultimo < lci) {
      alertas.push('Regla 1: Punto fuera de límites de control estadístico (±3σ)');
    }
    if (n >= 3) {
      const ult3 = vals.slice(-3);
      const fuera2s = ult3.filter(function(v) { return Math.abs(v - media) > 2 * sigma; }).length;
      if (fuera2s >= 2) {
        alertas.push('Regla 2: 2 de 3 lecturas superan zona de advertencia (±2σ)');
      }
    }
    if (n >= 7) {
      const ult7 = vals.slice(-7);
      let asc = true;
      let desc = true;
      for (let i = 1; i < ult7.length; i++) {
        if (ult7[i] <= ult7[i - 1]) asc = false;
        if (ult7[i] >= ult7[i - 1]) desc = false;
      }
      if (asc || desc) {
        alertas.push('Regla 3: Tendencia sostenida de 7 lecturas consecutivas (' + (asc ? 'ascendente' : 'descendente') + ')');
      }
    }
  }

  return {
    n: n,
    suficientes_muestras: suficientes,
    minimo_requerido: MIN_LECTURAS_SPC_,
    media: Number(media.toFixed(2)),
    sigma: Number(sigma.toFixed(3)),
    lcs: lcs,
    lci: lci,
    lie: LIE,
    lse: LSE,
    cp: cp,
    cpk: cpk,
    alertas_activas: alertas
  };
}

// ============================================================================
// RF-05: PEDIDOS A DROGUERÍA Y REVISIÓN DE AUDITORÍA DT
// ============================================================================

function registrarPedidoDrogueria(token, itemsPedido) {
  const sesion = validarSesion_(token, ['DIRECTOR_TECNICO', 'RESPONSABLE_DEPOSITO', 'AUXILIAR_FARMACIA']);
  if (!itemsPedido || !itemsPedido.length) {
    throw new Error('Seleccioná al menos un producto para registrar el pedido.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = obtenerOCrearPlanilla_();
    const ahora = ahoraIso_();
    itemsPedido.forEach(function(item) {
      agregarFila_(ss, 'Pedidos_Drogueria', {
        id_pedido: generarId_('PED'),
        id_producto: item.id_producto,
        cantidad_sugerida: Number(item.cantidad_sugerida) || 0,
        cantidad_pedida: Number(item.cantidad_pedida) || 0,
        disparador: String(item.motivo || 'Reposición automática'),
        estado_pedido: 'ENVIADO',
        comprobante_remito: '',
        id_usuario: sesion.id_usuario,
        fecha_hora: ahora
      });
    });

    registrarAuditoria_(ss, sesion, 'REPOSICION', 'MARCAR_PEDIDO_ENVIADO', '', { items: itemsPedido.length }, false);
    return obtenerEstadoSistema(token);
  } finally {
    lock.releaseLock();
  }
}

function aprobarRevisionAuditoria(token, idLog) {
  const sesion = validarSesion_(token, ['DIRECTOR_TECNICO']);
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = obtenerOCrearPlanilla_();
    const logs = leerFilasComoObjetos_(ss, 'Auditoria');
    const log = logs.find(function(l) { return String(l.id_log) === String(idLog); });
    if (!log) throw new Error('Registro de auditoría no encontrado.');

    log.pendiente_revision = 'FALSE';
    log.revisado_por = sesion.id_usuario;
    log.fecha_revision = ahoraIso_();
    actualizarFila_(ss, 'Auditoria', log._rowIndex, log);
    return obtenerEstadoSistema(token);
  } finally {
    lock.releaseLock();
  }
}
