/**
 * AJE × Free · Inventario · Backend (Google Apps Script)
 *
 * Guarda el stock en un Google Sheet que crea solo y las fotos en una carpeta de Drive.
 * Equipo Free (rol "free") puede editar; AJE (rol "cliente") solo ve.
 *
 * Instalación: pegar este archivo en un proyecto de Apps Script, correr setup() una vez,
 * luego Implementar → Nueva implementación → App web (ejecutar como: yo, acceso: cualquiera).
 * verAccesos() muestra los usuarios y contraseñas en el registro.
 */

const TZ = 'America/Lima';
const P = PropertiesService.getScriptProperties();

const ESQUEMA = {
  Items: ['id', 'categoria', 'nombre', 'marca', 'detalle', 'cantidad', 'stock_anterior', 'unidad', 'nota', 'foto',
    'activo', 'actualizado_en', 'actualizado_por'],
  Movimientos: ['id', 'fecha', 'hora', 'usuario', 'item_id', 'item', 'antes', 'despues', 'cambio', 'motivo'],
  Usuarios: ['usuario', 'clave', 'rol', 'nombre', 'activo'],
  Config: ['clave', 'valor'],
  // Kardex almacén Productores
  KItems: ['id', 'categoria', 'tipo', 'marca', 'descripcion', 'stock_inicial', 'stock', 'activo', 'creado_en', 'actualizado_en', 'foto'],
  KMovs: ['id', 'fecha', 'registrado_en', 'usuario', 'tipo', 'item_id', 'item', 'categoria', 'cantidad', 'saldo', 'persona',
    'nota', 'foto', 'estado'],
};

// Stock inicial: "Free Marketing - Stock Activos - AJE ACTUALIZADO Noviembre.xlsx"
// [categoria, nombre, marca, detalle, cantidad, stock_anterior, unidad, nota, foto]
const SEMILLA = [
  ['Bebidas', 'Cielo 600 ml Limón', 'Cielo', '600 ml', 0],
  ['Bebidas', 'Cielo 600 ml Naranja', 'Cielo', '600 ml', 0],
  ['Bebidas', 'Cielo 600 ml Maracuyá', 'Cielo', '600 ml', 0],
  ['Bebidas', 'Cielo 600 ml Manzana', 'Cielo', '600 ml', 0],
  ['Bebidas', 'Agua alcalina 350 ml', 'Cielo', '350 ml', 74],
  ['Bebidas', 'Volt lata original', 'Volt', 'Lata', 24],
  ['Bebidas', 'Volt botella original', 'Volt', 'Botella', 24],
  ['Bebidas', 'Sirana Ginger Ale', 'Sirana', '', 16],
  ['Bebidas', 'Sirana Agua Tónica', 'Sirana', '', 32],
  ['Bebidas', 'Hey Fit lata Cola Negra', 'Hey Fit', 'Lata', 0],
  ['Bebidas', 'Hey Fit lata Piña Colada', 'Hey Fit', 'Lata', 72],
  ['Bebidas', 'Hey Fit lata Hierba Luisa', 'Hey Fit', 'Lata', 0],
  ['Bebidas', 'Hey Fit lata Toronja CC', 'Hey Fit', 'Lata', 60],
  ['Bebidas', 'Hey Fit botella Cola Negra', 'Hey Fit', 'Botella', 0],
  ['Bebidas', 'Hey Fit botella Piña Colada', 'Hey Fit', 'Botella', 120],
  ['Bebidas', 'Hey Fit botella Hierba Luisa', 'Hey Fit', 'Botella', 0],
  ['Bebidas', 'Hey Fit botella Toronja CC', 'Hey Fit', 'Botella', 120],
  ['Bebidas', 'Dilyte azul', 'Dilyte', '', 0],
  ['Bebidas', 'Dilyte rosado', 'Dilyte', '', 0],
  ['Bebidas', 'Big Cola lata', 'Big Cola', 'Lata', 12],
  ['Bebidas', 'Oro lata', 'Oro', 'Lata', 6],
  ['Bebidas', 'Kolita', 'Kolita', '', 24, '', 'unid.', 'Vencidas'],
  ['Licores', 'Tequila José Cuervo', 'José Cuervo', '', 6],
  ['Licores', 'Bacardí', 'Bacardí', '', 1],
  ['Material POP', 'Lanyards Hey Fit amarillo', 'Hey Fit', '', 0],
  ['Material POP', 'Lanyards Hey Fit negros', 'Hey Fit', '', 132],
  ['Material POP', 'Lanyards Hey Fit verde', 'Hey Fit', '', 19],
  ['Material POP', 'Lanyards Volt', 'Volt', '', 222],
  ['Material POP', 'Table tents Hey Fit', 'Hey Fit', '', 108],
  ['Material POP', 'Table tents Cielo', 'Cielo', '', 42],
  ['Material POP', 'Jalavistas Hey Fit Toronja', 'Hey Fit', '', 49],
  ['Material POP', 'Piso de barra', 'AJE', '', 22],
  ['Material POP', 'Versacooler Hey Fit', 'Hey Fit', '', 2],
  ['Material POP', 'Versacooler Dilyte', 'Dilyte', '', 1],
  ['Material POP', 'Caja de toallas Sporade', 'Sporade', '', 0],
  ['Polos y casacas', 'Polo Big Cola rojo', 'Big Cola', 'Talla M', 3],
  ['Polos y casacas', 'Polo Big Cola rojo', 'Big Cola', 'Talla S', 4],
  ['Polos y casacas', 'Polo Hey Fit verde', 'Hey Fit', 'Talla única', 12],
  ['Polos y casacas', 'Casaca Sporade', 'Sporade', 'Talla M', 2],
  ['Uniformes', 'Vestido Hey Fit amarillo', 'Hey Fit', '', 1, 1, 'unid.', '', 'img/uniformes/u03.jpg'],
  ['Uniformes', 'Top Volt azul', 'Volt', '', 0, 1, 'unid.', '', 'img/uniformes/u04.jpg'],
  ['Uniformes', 'Vestido franja roja Dilyte', 'Dilyte', '', 1, 1, 'unid.', '', 'img/uniformes/u05.jpg'],
  ['Uniformes', 'Enterizo Cielo naranja', 'Cielo', '', 1, 1, 'unid.', '', 'img/uniformes/u06.jpg'],
  ['Uniformes', 'Enterizo carrera Volt', 'Volt', '', 0, 1, 'unid.', '', 'img/uniformes/u07.jpg'],
  ['Uniformes', 'Vestido sin franja Dilyte', 'Dilyte', '', 0, 1, 'unid.', '', 'img/uniformes/u08.jpg'],
  ['Uniformes', 'Vestido manga larga Volt', 'Volt', '', 0, 1, 'unid.', '', 'img/uniformes/u09.jpg'],
  ['Uniformes', 'Vestido largo azul carrera Volt', 'Volt', '', 1, 1, 'unid.', '', 'img/uniformes/u10.jpg'],
  ['Uniformes', 'Pantalón campana Volt', 'Volt', '', 0, 1, 'unid.', '', 'img/uniformes/u11.jpg'],
  ['Uniformes', 'Enterizo Cielo limón', 'Cielo', '', 0, 1, 'unid.', '', 'img/uniformes/u12.jpg'],
  ['Uniformes', 'Enterizo Sirana Ginger Ale', 'Sirana', '', 0, 1, 'unid.', '', 'img/uniformes/u13.jpg'],
  ['Uniformes', 'Correa vestido Volt', 'Volt', '', 0, 1, 'unid.', '', 'img/uniformes/u14.jpg'],
  ['Uniformes', 'Enterizo Cielo manzana', 'Cielo', '', 1, 1, 'unid.', '', 'img/uniformes/u15.jpg'],
  ['Uniformes', 'Vestido celeste Hey Fit', 'Hey Fit', '', 0, 1, 'unid.', '', 'img/uniformes/u16.jpg'],
  ['Uniformes', 'Vestido rosado Hey Fit', 'Hey Fit', '', 1, 0],
  ['Uniformes', 'Vestido crema Cielo', 'Cielo', '', 1, 0],
];
const AVISO_INICIAL = 'Hay 5 paquetes de botellas Hey Fit vencidas.';

/* ------------------------------------------------------------------ */
/* Instalación                                                         */
/* ------------------------------------------------------------------ */

function setup() {
  let ss;
  if (P.getProperty('SS_ID')) ss = SpreadsheetApp.openById(P.getProperty('SS_ID'));
  else {
    ss = SpreadsheetApp.create('AJE × Free · Inventario');
    P.setProperty('SS_ID', ss.getId());
  }
  Object.keys(ESQUEMA).forEach(function (n) {
    let h = ss.getSheetByName(n);
    if (!h) h = ss.insertSheet(n);
    if (h.getLastRow() === 0) {
      h.getRange(1, 1, 1, ESQUEMA[n].length).setValues([ESQUEMA[n]]).setFontWeight('bold');
      h.setFrozenRows(1);
    }
  });
  ['Hoja 1', 'Sheet1', 'Hoja1'].forEach(function (n) {
    const h = ss.getSheetByName(n);
    if (h && ss.getSheets().length > 1) ss.deleteSheet(h);
  });
  // Si la carga inicial quedó a medias (y nadie ha movido stock aún), se rehace completa.
  const hi = ss.getSheetByName('Items');
  if (leer_('Items').length < SEMILLA.length && leer_('Movimientos').length === 0 && hi.getLastRow() > 1) {
    hi.deleteRows(2, hi.getLastRow() - 1);
  }
  if (leer_('Items').length === 0) {
    const ahora = ahora_();
    const filas = SEMILLA.map(function (s, i) {
      const o = {
        id: 'it' + ('00' + (i + 1)).slice(-3), categoria: s[0], nombre: s[1], marca: s[2], detalle: s[3] || '',
        cantidad: s[4] || 0, stock_anterior: s[5] === undefined ? '' : s[5], unidad: s[6] || 'unid.', nota: s[7] || '',
        foto: s[8] || '', activo: 'SI', actualizado_en: ahora.fecha + ' ' + ahora.hora, actualizado_por: 'Carga inicial (Excel nov.)',
      };
      return ESQUEMA.Items.map(function (k) { return o[k]; });
    });
    hi.getRange(2, 1, filas.length, ESQUEMA.Items.length).setValues(filas);
  }
  if (leer_('Usuarios').length === 0) {
    agregar_('Usuarios', { usuario: 'free', clave: claveAleatoria_(), rol: 'free', nombre: 'Equipo Free', activo: 'SI' });
    agregar_('Usuarios', { usuario: 'aje', clave: claveAleatoria_(), rol: 'cliente', nombre: 'AJE', activo: 'SI' });
  }
  if (leer_('Config').length === 0) agregar_('Config', { clave: 'aviso', valor: AVISO_INICIAL });
  if (!P.getProperty('FOLDER_ID')) {
    const folder = DriveApp.createFolder('AJE × Free · Fotos inventario');
    try { folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) { }
    P.setProperty('FOLDER_ID', folder.getId());
  }
  if (!P.getProperty('SECRETO')) P.setProperty('SECRETO', Utilities.getUuid());
  verAccesos();
}

function verAccesos() {
  Logger.log('Sheet: ' + ss_().getUrl());
  Logger.log('Fotos: https://drive.google.com/drive/folders/' + P.getProperty('FOLDER_ID'));
  leer_('Usuarios').forEach(function (u) { Logger.log(u.rol + ' → usuario: ' + u.usuario + ' · contraseña: ' + u.clave); });
}

/* ------------------------------------------------------------------ */
/* Web app                                                             */
/* ------------------------------------------------------------------ */

function doGet() { return out_({ ok: true, servicio: 'AJE × Free · Inventario' }); }

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, code: 'val', error: 'Datos inválidos' }); }
  try {
    if (b.tipo === 'login') {
      const u = usuarioPorClave_(b.usuario, b.clave);
      if (!u) return out_({ ok: false, code: 'auth', error: 'Usuario o contraseña incorrectos' });
      return out_({ ok: true, token: token_(u), usuario: publico_(u) });
    }
    const u = usuarioPorToken_(b.token);
    if (!u) return out_({ ok: false, code: 'auth', error: 'Tu sesión expiró. Vuelve a ingresar.' });
    // Kardex Productores: rol "kardex" registra, rol "kardex_cliente" solo ve; Free ve y registra.
    const K = { k_datos: kDatos_, k_mov: kMov_, k_item: kItem_, k_anular: kAnular_, k_foto_item: kFotoItem_ }[b.tipo];
    if (K) {
      if (!/^(kardex|kardex_cliente|free)$/.test(u.rol)) return out_({ ok: false, code: 'auth', error: 'Este usuario no tiene acceso al kardex' });
      if (b.tipo !== 'k_datos' && u.rol === 'kardex_cliente') return out_({ ok: false, code: 'auth', error: 'Este usuario solo puede ver el kardex' });
      return out_(b.tipo === 'k_datos' ? K(b, u) : conLock_(function () { return K(b, u); }));
    }
    if (!/^(free|cliente)$/.test(u.rol)) return out_({ ok: false, code: 'auth', error: 'Este usuario no tiene acceso al inventario' });
    if (b.tipo === 'datos') return out_(datos_(u));
    if (u.rol !== 'free') return out_({ ok: false, code: 'auth', error: 'Solo el equipo Free puede modificar el inventario' });
    const fn = { guardar: guardar_, ajustar: ajustar_, foto: subirFoto_, eliminar: eliminar_, aviso: aviso_ }[b.tipo];
    if (!fn) return out_({ ok: false, code: 'val', error: 'Acción desconocida' });
    return out_(conLock_(function () { return fn(b, u); }));
  } catch (err) {
    return out_({ ok: false, code: err && err.val ? 'val' : 'server', error: String(err && err.message || err) });
  }
}

function datos_(u) {
  const items = leer_('Items').filter(function (i) { return !/^no$/i.test(i.activo); }).map(limpiarItem_);
  const movs = leer_('Movimientos').slice(-300).reverse().map(function (m) {
    m.hora = hhmm_(m.hora); m.fecha = fechaTxt_(m.fecha); return m;
  });
  return { ok: true, usuario: publico_(u), items: items, movimientos: movs, aviso: config_().aviso || '', servidor: ahora_() };
}

function guardar_(b, u) {
  const it = b.item || {};
  const nombre = limpio_(it.nombre);
  if (!nombre) throw val_('Escribe el nombre del artículo');
  if (!limpio_(it.categoria)) throw val_('Elige una categoría');
  const cant = entero_(it.cantidad);
  if (cant === null || cant < 0) throw val_('La cantidad debe ser un número entero, 0 o más');
  const ahora = ahora_();
  const sello = ahora.fecha + ' ' + ahora.hora;
  const campos = {
    categoria: limpio_(it.categoria), nombre: nombre, marca: limpio_(it.marca), detalle: limpio_(it.detalle),
    unidad: limpio_(it.unidad) || 'unid.', nota: limpio_(it.nota), actualizado_en: sello, actualizado_por: u.nombre,
  };
  if (!it.id) {
    const id = 'it' + Date.now().toString(36);
    agregar_('Items', Object.assign(campos, { id: id, cantidad: cant, stock_anterior: '', foto: '', activo: 'SI' }));
    movimiento_(u, id, nombre, 0, cant, it.motivo || 'Artículo nuevo');
    return { ok: true, id: id };
  }
  const fila = fila_('Items', it.id);
  if (!fila) throw val_('El artículo ya no existe');
  const actual = fila.obj;
  const antes = Number(actual.cantidad) || 0;
  campos.cantidad = cant;
  escribir_('Items', fila.n, campos);
  if (antes !== cant) movimiento_(u, it.id, nombre, antes, cant, it.motivo || 'Edición');
  return { ok: true, id: it.id };
}

function ajustar_(b, u) {
  const fila = fila_('Items', b.id);
  if (!fila) throw val_('El artículo ya no existe');
  const antes = Number(fila.obj.cantidad) || 0;
  let nuevo = b.cantidad !== undefined ? entero_(b.cantidad) : antes + (entero_(b.cambio) || 0);
  if (nuevo === null || nuevo < 0) throw val_('El stock no puede quedar negativo');
  const ahora = ahora_();
  escribir_('Items', fila.n, { cantidad: nuevo, actualizado_en: ahora.fecha + ' ' + ahora.hora, actualizado_por: u.nombre });
  if (antes !== nuevo) movimiento_(u, b.id, fila.obj.nombre + (fila.obj.detalle ? ' · ' + fila.obj.detalle : ''), antes, nuevo,
    limpio_(b.motivo) || (nuevo > antes ? 'Ingreso' : 'Salida'));
  return { ok: true, cantidad: nuevo };
}

function subirFoto_(b, u) {
  const fila = fila_('Items', b.id);
  if (!fila) throw val_('El artículo ya no existe');
  const m = String(b.foto || '').match(/^data:(image\/[a-z+]+);base64,(.+)$/);
  if (!m) throw val_('La foto no es válida');
  const blob = Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], (fila.obj.nombre + '_' + Date.now()).replace(/[^\w.-]+/g, '_') + '.jpg');
  const file = DriveApp.getFolderById(P.getProperty('FOLDER_ID')).createFile(blob);
  try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) { }
  const url = 'https://drive.google.com/file/d/' + file.getId() + '/view';
  const ahora = ahora_();
  escribir_('Items', fila.n, { foto: url, actualizado_en: ahora.fecha + ' ' + ahora.hora, actualizado_por: u.nombre });
  return { ok: true, foto: url };
}

function eliminar_(b, u) {
  const fila = fila_('Items', b.id);
  if (!fila) throw val_('El artículo ya no existe');
  const ahora = ahora_();
  escribir_('Items', fila.n, { activo: 'NO', actualizado_en: ahora.fecha + ' ' + ahora.hora, actualizado_por: u.nombre });
  movimiento_(u, b.id, fila.obj.nombre, Number(fila.obj.cantidad) || 0, 0, 'Artículo retirado del inventario');
  return { ok: true };
}

function aviso_(b) {
  const h = hoja_('Config');
  const fila = fila_('Config', 'aviso', 'clave');
  const v = limpio_(b.aviso);
  if (fila) h.getRange(fila.n, 2).setValue(v); else agregar_('Config', { clave: 'aviso', valor: v });
  return { ok: true, aviso: v };
}

function movimiento_(u, id, nombre, antes, despues, motivo) {
  const t = ahora_();
  agregar_('Movimientos', {
    id: 'mv' + Date.now().toString(36) + Math.floor(Math.random() * 1e4), fecha: t.fecha, hora: t.hora, usuario: u.nombre,
    item_id: id, item: nombre, antes: antes, despues: despues, cambio: despues - antes, motivo: motivo,
  });
}

/* ------------------------------------------------------------------ */
/* Accesos                                                             */
/* ------------------------------------------------------------------ */

function usuarioPorClave_(usuario, clave) {
  const nu = norm_(usuario), nc = String(clave || '').trim();
  if (!nu || !nc) return null;
  return leer_('Usuarios').find(function (x) {
    return !/^no$/i.test(x.activo) && norm_(x.usuario) === nu && String(x.clave).trim() === nc;
  }) || null;
}

function token_(u) {
  const firma = Utilities.computeHmacSha256Signature(norm_(u.usuario) + '|' + String(u.clave).trim(), P.getProperty('SECRETO'));
  return Utilities.base64EncodeWebSafe(norm_(u.usuario)) + '.' + Utilities.base64EncodeWebSafe(firma).replace(/=+$/, '');
}

function usuarioPorToken_(t) {
  const partes = String(t || '').split('.');
  if (partes.length !== 2) return null;
  let usuario;
  try { usuario = Utilities.newBlob(Utilities.base64DecodeWebSafe(partes[0])).getDataAsString(); } catch (e) { return null; }
  const u = leer_('Usuarios').find(function (x) { return !/^no$/i.test(x.activo) && norm_(x.usuario) === usuario; });
  return u && token_(u) === t ? u : null;
}

function publico_(u) { return { usuario: u.usuario, nombre: u.nombre, rol: u.rol }; }

function claveAleatoria_() {
  const c = 'abcdefghjkmnpqrstuvwxyz23456789';
  let s = '';
  for (let i = 0; i < 8; i++) s += c.charAt(Math.floor(Math.random() * c.length));
  return s;
}

/* ------------------------------------------------------------------ */
/* Utilidades de Sheet                                                 */
/* ------------------------------------------------------------------ */

function ss_() { return SpreadsheetApp.openById(P.getProperty('SS_ID')); }
function hoja_(n) { return ss_().getSheetByName(n); }

function leer_(n) {
  const h = hoja_(n);
  if (!h || h.getLastRow() < 2) return [];
  const v = h.getRange(1, 1, h.getLastRow(), h.getLastColumn()).getValues();
  const cab = v.shift();
  return v.filter(function (r) { return r[0] !== ''; }).map(function (r) {
    const o = {};
    cab.forEach(function (k, i) { o[k] = r[i]; });
    return o;
  });
}

function fila_(n, valor, col) {
  const h = hoja_(n);
  if (!h || h.getLastRow() < 2) return null;
  const v = h.getRange(1, 1, h.getLastRow(), h.getLastColumn()).getValues();
  const cab = v[0], c = cab.indexOf(col || 'id');
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][c]) === String(valor)) {
      const o = {};
      cab.forEach(function (k, j) { o[k] = v[i][j]; });
      return { n: i + 1, obj: o };
    }
  }
  return null;
}

function escribir_(n, numFila, campos) {
  const h = hoja_(n);
  const cab = h.getRange(1, 1, 1, h.getLastColumn()).getValues()[0];
  Object.keys(campos).forEach(function (k) {
    const c = cab.indexOf(k);
    if (c >= 0) h.getRange(numFila, c + 1).setValue(campos[k]);
  });
}

function agregar_(n, obj) {
  hoja_(n).appendRow(ESQUEMA[n].map(function (k) { return obj[k] === undefined ? '' : obj[k]; }));
}

function config_() {
  const o = {};
  leer_('Config').forEach(function (r) { o[r.clave] = r.valor; });
  return o;
}

function limpiarItem_(i) {
  i.cantidad = Number(i.cantidad) || 0;
  i.stock_anterior = i.stock_anterior === '' ? '' : Number(i.stock_anterior);
  i.actualizado_en = i.actualizado_en instanceof Date ? Utilities.formatDate(i.actualizado_en, TZ, 'yyyy-MM-dd HH:mm') : String(i.actualizado_en || '');
  delete i.activo;
  return i;
}

function conLock_(fn) {
  const l = LockService.getScriptLock();
  l.waitLock(20000);
  try { return fn(); } finally { l.releaseLock(); }
}

function ahora_() {
  const d = new Date();
  return { fecha: Utilities.formatDate(d, TZ, 'yyyy-MM-dd'), hora: Utilities.formatDate(d, TZ, 'HH:mm') };
}
function fechaTxt_(f) { return f instanceof Date ? Utilities.formatDate(f, TZ, 'yyyy-MM-dd') : String(f || ''); }
function hhmm_(h) {
  if (h instanceof Date) return Utilities.formatDate(h, TZ, 'HH:mm');
  const m = String(h || '').match(/(\d{1,2}):(\d{2})/);
  return m ? ('0' + m[1]).slice(-2) + ':' + m[2] : '';
}
function limpio_(s) { return String(s === undefined || s === null ? '' : s).trim().slice(0, 300); }
function norm_(s) { return limpio_(s).toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[\s.]+/g, ''); }
function entero_(v) { const n = Number(v); return v === '' || v === null || !isFinite(n) ? null : Math.round(n); }
function val_(m) { const e = new Error(m); e.val = true; return e; }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ------------------------------------------------------------------ */
/* Kardex · Almacén Productores                                        */
/* ------------------------------------------------------------------ */

// Stock inicial: Excel del KAM de AJE (11 dic 2026). Todo en unidades.
// [categoria, tipo, marca, descripcion, stock]
const KSEMILLA = [
  ["Merch", "Taper", "PULP", "mujer", 29],
  ["Merch", "Taper", "PULP", "varón", 20],
  ["Merch", "Tomatodo", "PULP", "mujer", 37],
  ["Merch", "Tomatodo", "PULP", "varón", 22],
  ["Merch", "Burbujas", "PULP", "", 157],
  ["Merch", "Lápices", "PULP", "", 157],
  ["Merch", "Mousepad", "VOLT", "", 12],
  ["Merch", "Dispensadores", "", "de alcohol", 150],
  ["Merch", "Gancheras", "D'GUSSTO", "", 135],
  ["Merch", "Mandil", "BIG COLA", "navideño", 10],
  ["Merch", "Portavasos", "BIG COLA", "navideño", 20],
  ["Merch", "Mochila", "HEY FIT", "de tela", 10],
  ["Merch", "Bloqueador", "", "", 5],
  ["Merch", "Maletín", "ADIDAS", "verde", 12],
  ["Merch", "Maletín", "ADIDAS", "negro", 5],
  ["Merch", "Mochila", "ADIDAS", "morado", 3],
  ["Merch", "Mochila", "ADIDAS", "verde", 9],
  ["Merch", "Gorra", "ADIDAS", "azul", 3],
  ["Merch", "Gorra", "ADIDAS", "blanca", 13],
  ["Merch", "Portatomatodo", "ADIDAS", "", 18],
  ["Merch", "Tomatodo", "ADIDAS", "", 18],
  ["Merch", "Lonchera", "BUBBA", "", 18],
  ["Merch", "Neceser", "BUBBA", "", 4],
  ["Merch", "Vasos", "DEST", "", 320],
  ["Merch", "Portaprecio", "", "acrílico", 150],
  ["Merch", "Espejos", "", "luz led", 75],
  ["Merch", "Langer", "VOLT", "", 4],
  ["Merch", "Langer", "PAPI RICAS", "", 5],
  ["Merch", "Langer", "HEY FIT", "", 12],
  ["Merch", "Logo plastificado", "CIELO", "botella", 50],
  ["Merch", "Logo plastificado", "HEY FIT", "botella", 50],
  ["Merch", "Logo plastificado", "VOLT", "botella", 17],
  ["Merch", "Llaveros", "BIG COLA", "lata", 5],
  ["Merch", "Bolsa", "HEY FIT", "papel", 60],
  ["Merch", "Tapaojo", "AMAYU", "", 15],
  ["Merch", "Cartuchera", "AMAYU", "", 19],
  ["Merch", "Casaca", "AMAYU", "", 8],
  ["Merch", "Talonario", "", "AJE", 48],
  ["Merch", "Talonario", "", "dia de la madre", 20],
  ["Merch", "Casaca", "D'GUSSTO", "roja", 1],
  ["Merch", "Cuchillo", "D'GUSSTO", "", 30],
  ["Merch", "Mantequillera", "D'GUSSTO", "", 28],
  ["Merch", "Langer", "D'GUSSTO", "", 28],
  ["Merch", "Mandil", "D'GUSSTO", "", 20],
  ["Merch", "Tapasol", "VOLT", "", 1900],
  ["Merch", "Mangas", "VOLT", "", 2700],
  ["Merch", "Bucket hat", "VOLT", "", 270],
  ["Merch", "Beanies", "VOLT", "", 290],
  ["Merch", "Aromatizantes", "VOLT-HEYFIT", "", 19000],
  ["Merch", "Copa", "SIRANA", "", 21],
  ["Merch", "Ánfora", "BIG COLA", "redonda", 3],
  ["Merch", "Tomatodo", "BIG COLA", "grande redondo", 5],
  ["Merch", "Medias", "CIELO", "antioxidante", 500],
  ["Merch", "Medias", "HEY FIT", "turquesa", 250],
  ["Merch", "Medias", "HEY FIT", "rosa", 250],
  ["Merch", "Gorras navideñas", "AJE", "", 150],
  ["Merch", "Módulo", "ORO", "", 3],
  ["Merch", "Módulo", "VOLT", "", 3],
  ["Merch", "Módulo", "DILYTE", "", 7],
  ["Merch", "Módulo", "CIELO", "", 6],
  ["Merch", "Módulo", "DEST", "", 6],
  ["Merch", "Módulo", "D'GUSSTO", "", 5],
  ["Merch", "Módulo", "D'GUSSTO panetón", "", 3],
  ["Vestimenta", "Polos", "VOLT", "cruceristas", 150],
  ["Vestimenta", "Polos", "BIG COLA", "cruceristas", 200],
  ["Vestimenta", "Polos", "SPORADE", "cruceristas", 280],
  ["Vestimenta", "Polos", "KR", "cruceristas", 140],
  ["Vestimenta", "Polos", "HEY FIT", "cruceristas", 40],
  ["Vestimenta", "Polos", "D'GUSSTO", "clásicos", 90],
  ["Vestimenta", "Polos", "DEST", "clásicos", 115],
  ["Vestimenta", "Polos", "SPORADE", "clásicos", 90],
  ["Vestimenta", "Polos", "VOLT", "clásicos", 20],
  ["Vestimenta", "Polos", "BIG COLA", "clásicos", 40],
  ["Vestimenta", "Polos piqué", "VOLT", "talla L mujer", 1],
  ["Vestimenta", "Polos piqué", "VOLT", "talla M mujer", 1],
  ["Vestimenta", "Polos piqué", "VOLT", "talla S varón", 2],
  ["Vestimenta", "Polos piqué", "HEY FIT", "talla M varón", 3],
  ["Vestimenta", "Polos piqué", "D'GUSSTO", "talla L varón", 1],
  ["Vestimenta", "Polos piqué", "D'GUSSTO", "talla S varón", 1],
  ["Vestimenta", "Polos piqué", "DEST", "talla XXL mujer", 1],
  ["Vestimenta", "Polos piqué", "DEST", "talla XXL varón", 5],
  ["Vestimenta", "Polos piqué", "DEST", "talla XL varón", 3],
  ["Vestimenta", "Polos piqué", "DEST", "talla M mujer", 1],
  ["Vestimenta", "Polos piqué", "PAPI RICAS", "talla XXL mujer", 1],
  ["Vestimenta", "Polos piqué", "PAPI RICAS", "talla M mujer", 1],
  ["Vestimenta", "Polos piqué", "PAPI RICAS", "talla S varón", 1],
  ["Vestimenta", "Gorras", "CIELO verde", "clásicas", 17],
  ["Vestimenta", "Gorras", "CIELO rojo", "clásicas", 38],
  ["Vestimenta", "Gorras", "D'GUSSTO", "clásicas", 25],
  ["Vestimenta", "Gorras", "D'GUSSTO panetón", "clásicas", 130],
  ["Vestimenta", "Gorras", "DEST", "clásicas", 12],
  ["Vestimenta", "Gorras", "ORO", "clásicas", 2],
  ["Vestimenta", "Gorras", "DILYTE", "clásicas", 18],
  ["Vestimenta", "Gorras", "PAPI RICAS", "clásicas", 90],
  ["Vestimenta", "Gorras", "PAPI RICAS", "cruceristas", 33],
  ["Vestimenta", "Gorras", "CIFRUT", "cruceristas", 25],
  ["Vestimenta", "Gorras", "VOLT", "cruceristas", 25],
  ["Vestimenta", "Gorras", "BIG COLA", "cruceristas", 90],
  ["Vestimenta", "Conjunto", "BIG COLA", "anfitriona", 1],
  ["Vestimenta", "Conjunto", "VOLT", "anfitriona", 1],
  ["Vestimenta", "Enterizo ajustado", "BIG COLA", "anfitriona", 1],
  ["Vestimenta", "Enterizo suelto", "BIG COLA", "anfitriona", 1],
  ["Vestimenta", "Polo top", "BIG COLA", "anfitriona", 1],
  ["Vestimenta", "Falda short", "BIG COLA", "anfitriona", 1],
  ["Vestimenta", "Camisa", "BIG COLA", "anfitriona", 2],
  ["Vestimenta", "Pantalón", "CIELO rojo", "anfitriona", 2],
  ["Vestimenta", "Pantalón", "CIELO verde", "anfitriona", 1],
  ["Vestimenta", "Pantalón", "ORO", "anfitriona", 2],
  ["Vestimenta", "Enterizo", "ORO", "anfitriona", 1],
  ["Vestimenta", "Bividi", "ORO", "anfitriona", 2],
  ["Vestimenta", "Falda short", "ORO", "anfitriona", 2],
  ["Vestimenta", "Manga cero", "ORO", "anfitriona", 2],
  ["Vestimenta", "Casaca", "VOLT", "anfitriona", 1],
  ["Vestimenta", "Enterizo", "VOLT", "anfitriona", 1],
  ["Vestimenta", "Pantalón", "VOLT", "anfitriona", 0],
  ["Vestimenta", "Vestido", "HEY FIT", "anfitriona", 3],
  ["Vestimenta", "Vestido", "CIELO", "anfitriona", 1],
  ["Vestimenta", "Casaca", "VOLT", "talla S", 70],
  ["Vestimenta", "Casaca", "VOLT", "talla M", 104],
  ["Vestimenta", "Casaca", "VOLT", "talla L", 170],
  ["Producto", "Botella", "HEY FIT", "600ml", 35],
  ["Producto", "Botella", "HEY FIT", "1.5 lt", 18],
  ["Producto", "Botella", "CIELO antiox.", "600 ml", 25],
  ["Producto", "Caja", "PULP", "145 ml", 7],
  ["Producto", "Lata", "HEY FIT", "", 5],
  ["Producto", "Lata", "VOLT", "", 13],
  ["Producto", "Lata", "BIG COLA", "", 5],
  ["Producto", "Lata", "ORO", "", 8],
  ["Producto", "Spaghetti", "D'GUSSTO", "", 65],
  ["Producto", "Trozos durazno", "PULP", "", 24],
  ["Producto", "Mayonesa", "D'GUSSTO", "", 44],
  ["Producto", "Sabromoto", "D'GUSSTO", "", 48],
  ["Producto", "Atún", "D'GUSSTO", "", 2],
  ["Producto", "Aceite", "FUSION", "", 2],
  ["Producto", "Gelatina", "D'GUSSTO", "", 30],
  ["Producto", "Panetón", "D'GUSSTO", "", 26],
  ["Producto", "Panetón", "FUSION", "", 2],
];
const K_CATEGORIAS = ['Merch', 'Vestimenta', 'Producto'];

/** Correr una vez: crea las hojas del kardex, carga el stock inicial y los 2 usuarios. Muestra los accesos en el registro. */
function kSetup() {
  const ss = ss_();
  ['KItems', 'KMovs'].forEach(function (n) {
    let h = ss.getSheetByName(n);
    if (!h) h = ss.insertSheet(n);
    if (h.getLastRow() === 0) {
      h.getRange(1, 1, 1, ESQUEMA[n].length).setValues([ESQUEMA[n]]).setFontWeight('bold');
      h.setFrozenRows(1);
    }
  });
  if (leer_('KItems').length === 0) {
    const t = ahora_(), sello = t.fecha + ' ' + t.hora;
    const filas = KSEMILLA.map(function (s, i) {
      const o = { id: 'k' + ('00' + (i + 1)).slice(-3), categoria: s[0], tipo: s[1], marca: s[2], descripcion: s[3],
        stock_inicial: s[4], stock: s[4], activo: 'SI', creado_en: sello, actualizado_en: sello };
      return ESQUEMA.KItems.map(function (k) { return o[k]; });
    });
    hoja_('KItems').getRange(2, 1, filas.length, ESQUEMA.KItems.length).setValues(filas);
  }
  const us = leer_('Usuarios');
  if (!us.some(function (u) { return u.rol === 'kardex'; }))
    agregar_('Usuarios', { usuario: 'almacen', clave: claveAleatoria_(), rol: 'kardex', nombre: 'Almacén Productores', activo: 'SI' });
  if (!us.some(function (u) { return u.rol === 'kardex_cliente'; }))
    agregar_('Usuarios', { usuario: 'ajeproductores', clave: claveAleatoria_(), rol: 'kardex_cliente', nombre: 'AJE · Productores', activo: 'SI' });
  if (!P.getProperty('K_FOLDER_ID')) {
    const f = DriveApp.getFolderById(P.getProperty('FOLDER_ID')).createFolder('Kardex Productores');
    try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) { }
    P.setProperty('K_FOLDER_ID', f.getId());
  }
  leer_('Usuarios').filter(function (u) { return /^kardex/.test(u.rol); }).forEach(function (u) {
    Logger.log(u.rol + ' → usuario: ' + u.usuario + ' · contraseña: ' + u.clave);
  });
  Logger.log('Ítems kardex: ' + leer_('KItems').length);
}

function kItemPub_(i) {
  return { id: i.id, categoria: i.categoria, tipo: i.tipo, marca: i.marca, descripcion: i.descripcion,
    stock_inicial: Number(i.stock_inicial) || 0, stock: Number(i.stock) || 0, foto: String(i.foto || '') };
}

/** Foto de referencia de un ítem (la ve también el cliente). */
function kFotoItem_(b, u) {
  const h = hoja_('KItems');
  const cab = h.getRange(1, 1, 1, h.getLastColumn()).getValues()[0];
  if (cab.indexOf('foto') < 0) h.getRange(1, cab.length + 1).setValue('foto').setFontWeight('bold');
  const fila = fila_('KItems', b.id);
  if (!fila || /^no$/i.test(fila.obj.activo)) throw val_('El ítem ya no existe');
  let url = '';
  if (!b.quitar) {
    url = kFoto_(b.foto, 'item_' + kNombre_(fila.obj));
    if (!url) throw val_('La foto no es válida');
  }
  const t = ahora_();
  escribir_('KItems', fila.n, { foto: url, actualizado_en: t.fecha + ' ' + t.hora });
  return { ok: true, foto: url };
}

function kDatos_(b, u) {
  const items = leer_('KItems').filter(function (i) { return !/^no$/i.test(i.activo); }).map(kItemPub_);
  const movs = leer_('KMovs').reverse().map(function (m) {
    return { id: m.id, fecha: fechaTxt_(m.fecha), registrado_en: m.registrado_en instanceof Date ? Utilities.formatDate(m.registrado_en, TZ, 'yyyy-MM-dd HH:mm') : String(m.registrado_en || ''),
      usuario: m.usuario, tipo: m.tipo, item_id: m.item_id, item: m.item, categoria: m.categoria, cantidad: Number(m.cantidad) || 0,
      saldo: Number(m.saldo) || 0, persona: m.persona, nota: m.nota, foto: m.foto, estado: m.estado || 'OK' };
  });
  return { ok: true, usuario: publico_(u), items: items, movimientos: movs, categorias: K_CATEGORIAS, servidor: ahora_() };
}

function kNombre_(i) { return [i.tipo, i.marca, i.descripcion].filter(String).join(' · '); }

function kFoto_(data, nombre) {
  const m = String(data || '').match(/^data:(image\/[a-z+]+);base64,(.+)$/);
  if (!m) return '';
  const blob = Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], (nombre + '_' + Date.now()).replace(/[^\w.-]+/g, '_').slice(0, 80) + '.jpg');
  const file = DriveApp.getFolderById(P.getProperty('K_FOLDER_ID') || P.getProperty('FOLDER_ID')).createFile(blob);
  try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) { }
  return 'https://drive.google.com/file/d/' + file.getId() + '/view';
}

function kMov_(b, u) {
  const m = b.mov || {};
  const id = limpio_(m.id) || ('km' + Date.now().toString(36));
  const previo = fila_('KMovs', id);
  if (previo) return { ok: true, duplicado: true, id: id, saldo: Number(previo.obj.saldo) || 0 };
  const tipo = m.tipo === 'Salida' ? 'Salida' : m.tipo === 'Ingreso' ? 'Ingreso' : '';
  if (!tipo) throw val_('Elige Ingreso o Salida');
  const cant = entero_(m.cantidad);
  if (!cant || cant <= 0) throw val_('La cantidad debe ser mayor a 0');
  const persona = limpio_(m.persona);
  if (!persona) throw val_(tipo === 'Salida' ? 'Escribe a quién se le entrega' : 'Escribe de quién se recibe');
  const fecha = /^\d{4}-\d{2}-\d{2}$/.test(m.fecha || '') ? m.fecha : ahora_().fecha;
  const fila = fila_('KItems', m.item_id);
  if (!fila || /^no$/i.test(fila.obj.activo)) throw val_('El ítem ya no existe');
  const antes = Number(fila.obj.stock) || 0;
  const saldo = tipo === 'Ingreso' ? antes + cant : antes - cant;
  if (saldo < 0) throw val_('No hay stock suficiente: quedan ' + antes + ' de ' + kNombre_(fila.obj));
  const foto = kFoto_(m.foto, kNombre_(fila.obj));
  const t = ahora_(), sello = t.fecha + ' ' + t.hora;
  escribir_('KItems', fila.n, { stock: saldo, actualizado_en: sello });
  agregar_('KMovs', { id: id, fecha: "'" + fecha, registrado_en: sello, usuario: u.nombre, tipo: tipo, item_id: fila.obj.id,
    item: kNombre_(fila.obj), categoria: fila.obj.categoria, cantidad: cant, saldo: saldo, persona: persona,
    nota: limpio_(m.nota), foto: foto, estado: 'OK' });
  return { ok: true, id: id, saldo: saldo, foto: foto };
}

function kItem_(b, u) {
  const it = b.item || {};
  const tipo = limpio_(it.tipo);
  if (!tipo) throw val_('Escribe qué es (ej. Polo, Gorra, Botella)');
  if (K_CATEGORIAS.indexOf(it.categoria) < 0) throw val_('Elige una categoría');
  const ya = leer_('KItems').find(function (i) {
    return !/^no$/i.test(i.activo) && i.categoria === it.categoria && norm_(i.tipo) === norm_(tipo) &&
      norm_(i.marca) === norm_(it.marca) && norm_(i.descripcion) === norm_(it.descripcion);
  });
  if (ya) throw val_('Ese ítem ya existe en el kardex');
  const t = ahora_(), sello = t.fecha + ' ' + t.hora;
  const id = 'k' + Date.now().toString(36);
  agregar_('KItems', { id: id, categoria: it.categoria, tipo: tipo, marca: limpio_(it.marca), descripcion: limpio_(it.descripcion),
    stock_inicial: 0, stock: 0, activo: 'SI', creado_en: sello, actualizado_en: sello });
  return { ok: true, item: kItemPub_(fila_('KItems', id).obj) };
}

function kAnular_(b, u) {
  const f = fila_('KMovs', b.id);
  if (!f) throw val_('El movimiento no existe');
  if (f.obj.estado === 'ANULADO') return { ok: true };
  const fi = fila_('KItems', f.obj.item_id);
  if (!fi) throw val_('El ítem ya no existe');
  const antes = Number(fi.obj.stock) || 0, c = Number(f.obj.cantidad) || 0;
  const nuevo = f.obj.tipo === 'Ingreso' ? antes - c : antes + c;
  if (nuevo < 0) throw val_('No se puede anular: el stock quedaría negativo');
  const t = ahora_(), sello = t.fecha + ' ' + t.hora;
  escribir_('KItems', fi.n, { stock: nuevo, actualizado_en: sello });
  escribir_('KMovs', f.n, { estado: 'ANULADO', nota: (f.obj.nota ? f.obj.nota + ' · ' : '') + 'Anulado por ' + u.nombre + ' ' + sello });
  return { ok: true, stock: nuevo };
}

/**
 * Inventario actualizado (Excel 16 dic 2026): nueva base del kardex.
 * Cambia stock inicial y stock por igual (los movimientos ya registrados se mantienen), renombra 2 ítems y agrega 6.
 * Se puede correr una sola vez; si ya se aplicó, no hace nada.
 */
function kActualizar16dic() {
  if (P.getProperty('K_ACT_16DIC')) { Logger.log('Ya se aplicó antes.'); return; }
  const t = ahora_(), sello = t.fecha + ' ' + t.hora;
  const nuevaBase = { k121: 30, k123: 20, k125: 4, k127: 4, k128: 7, k131: 34, k133: 86, k134: 24, k135: 20, k136: 16, k137: 12 };
  const renombres = { k130: { marca: 'PULP', descripcion: '425 gr' }, k132: { descripcion: '70 gr' } };
  Object.keys(nuevaBase).forEach(function (id) {
    const f = fila_('KItems', id);
    if (!f) throw new Error('No existe ' + id);
    const base = nuevaBase[id], antes = Number(f.obj.stock_inicial) || 0, stock = Number(f.obj.stock) || 0;
    const nuevo = stock + (base - antes);
    escribir_('KItems', f.n, { stock_inicial: base, stock: nuevo, actualizado_en: sello });
    Logger.log(id + ' ' + kNombre_(f.obj) + ': ' + stock + ' → ' + nuevo);
  });
  Object.keys(renombres).forEach(function (id) {
    const f = fila_('KItems', id);
    escribir_('KItems', f.n, Object.assign({ actualizado_en: sello }, renombres[id]));
  });
  [['Producto', 'Lata', 'FREE TEA', '', 2], ['Producto', 'Trozos durazno', 'PULP', '820 gr', 4],
   ['Producto', 'Sabromoto', "D'GUSSTO", '250 gr', 8], ['Producto', 'Aceite', "D'GUSSTO", '', 24],
   ['Merch', 'Bolsas', 'CIELO', 'yute', 1000]].forEach(function (s, i) {
    agregar_('KItems', { id: 'k' + (138 + i), categoria: s[0], tipo: s[1], marca: s[2], descripcion: s[3],
      stock_inicial: s[4], stock: s[4], activo: 'SI', creado_en: sello, actualizado_en: sello, foto: '' });
  });
  P.setProperty('K_ACT_16DIC', sello);
  Logger.log('Listo. Ítems: ' + leer_('KItems').length);
}
