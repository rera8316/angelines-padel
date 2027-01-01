/* =====================================================================
   LIGA PÁDEL G24 — servidor (Google Apps Script + Google Sheets + Drive)

   PRIMERA VEZ:
     1. Elige la función «configurar» arriba y pulsa ▶ Ejecutar. Acepta los permisos.
        Crea las pestañas, los jugadores y el código del grupo (lo verás en la pestaña Config).
     2. Implementar › Nueva implementación › Aplicación web
          Ejecutar como: Yo   ·   Quién tiene acceso: Cualquier usuario
        Copia la URL que termina en /exec y pégala en SCRIPT_URL del index.html.

   CADA VEZ QUE CAMBIES ESTE CÓDIGO:
     Implementar › Gestionar implementaciones › ✏️ › Versión: Nueva versión › Implementar
     (así la URL no cambia).

   La hoja se puede tocar a mano: nombres, activo, admin, temporada, sitios…
   Para borrar el PIN de alguien (si se le olvida), vacía su celda en la columna «pin».
   ===================================================================== */

const LIGA_INICIAL = 'LIGA PÁDEL G24';
const JUGADORES_INICIALES = ['Rafa', 'Antonio', 'Camilo', 'Martín', 'Alex'];
const ADMINS_INICIALES = ['Rafa'];
const PLAZO_RECLAMAR = 24 * 3600 * 1000;
const TROZO = 40000; // las celdas admiten 50.000 letras: el JSON largo se parte en varias

/* ============ PREPARAR LA HOJA (se ejecuta una vez a mano) ============ */
const PESTANAS = {
  Config:      ['clave', 'valor'],
  Jugadores:   ['id', 'nombre', 'activo', 'admin', 'pin'],
  Partidos:    ['id', 'fecha', 'pareja 1', 'pareja 2', 'resultado', 'estado', 'datos'],
  Proximos:    ['id', 'cuando', 'tipo', 'estado', 'datos'],
  Porra:       ['proximo', 'quien', 'gana'],
  Torneos:     ['id', 'fecha', 'tipo', 'datos'],
  Vivos:       ['ver', 'idTorneo', 'estado', 'por', 'actualizado', 'datos'],
  Fotos:       ['tipo', 'clave', 'fid', 'fecha', 'por'],
  Sugerencias: ['fecha', 'quien', 'nombre', 'texto'],
  Avisos:      ['jugador', 'token', 'prefs', 'disp', 'fecha']
};

function configurar() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(PESTANAS).forEach(n => {
    let sh = ss.getSheetByName(n);
    if (!sh) sh = ss.insertSheet(n);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, PESTANAS[n].length).setValues([PESTANAS[n]]).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
    sh.getRange('A:Z').setNumberFormat('@'); // texto: que Sheets no convierta fechas ni números
  });
  const h1 = ss.getSheetByName('Hoja 1') || ss.getSheetByName('Sheet1');
  if (h1 && h1.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(h1);

  const cfg = leerConfig_();
  const hoy = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const pon = (k, v) => { if (cfg[k] == null || cfg[k] === '') ponerConfig_(k, v); };
  pon('liga', LIGA_INICIAL);
  pon('temporada', 'Temporada de invierno');
  pon('inicio', hoy);
  pon('fin', '2027-06-30');
  pon('codigo', String(Math.floor(1000 + Math.random() * 9000)));
  pon('sitios', '');
  pon('url', '');
  if (!cfg.carpetaFotos) ponerConfig_('carpetaFotos', DriveApp.createFolder(LIGA_INICIAL + ' · fotos').getId());

  const js = leerJugadores_();
  if (!js.length) {
    const filas = JUGADORES_INICIALES.map((n, i) => ['p' + (i + 1), n, 'SÍ', ADMINS_INICIALES.includes(n) ? 'SÍ' : 'NO', '']);
    hoja_('Jugadores').getRange(2, 1, filas.length, 5).setValues(filas);
  }
  const c = leerConfig_();
  Logger.log('Listo. Código del grupo: ' + c.codigo + '. Ahora: Implementar › Nueva implementación › Aplicación web.');
}

/* ============ ENTRADA ============ */
function doGet(e) {
  const pa = (e && e.parameter) || {};
  if (pa.cal) return calendario_(pa);
  return salida_({ ok: true, liga: leerConfig_().liga || LIGA_INICIAL, info: 'Servidor de la liga funcionando. La app habla con él por POST.' });
}

function doPost(e) {
  let q = {};
  try { q = JSON.parse((e && e.postData && e.postData.contents) || '{}'); }
  catch (err) { return salida_({ ok: false, error: 'Petición rara' }); }
  try { return salida_(atender_(q)); }
  catch (err) {
    const msg = String((err && err.message) || err);
    if (!/^(codigo|pin|yaTiene|sinPin)$/.test(msg)) console.error(q.accion, msg, err && err.stack);
    return salida_({ ok: false, error: msg });
  }
}
function salida_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

const SOLO_LEER = ['leer', 'portada', 'fotos', 'fotoPartido'];
const SIN_CODIGO = ['verTorneo'];

function atender_(q) {
  const acc = String(q.accion || '');
  if (SIN_CODIGO.includes(acc)) return verTorneo_(q);
  const cfg = leerConfig_();
  if (!q.codigo || String(q.codigo).trim() !== String(cfg.codigo).trim()) throw new Error('codigo');

  if (acc === 'leer') return estado_();
  if (acc === 'portada') return portada_(q);
  if (acc === 'fotos') return fotos_(q);
  if (acc === 'fotoPartido') return fotoPartido_(q);
  if (acc === 'pin') return conCandado_(() => pin_(q));

  const f = ACCIONES[acc];
  if (!f) throw new Error('No conozco la acción «' + acc + '»');
  return conCandado_(() => {
    const yo = comprobarPin_(q);
    const r = f(q, yo);
    return r && r.soloEsto ? Object.assign({ ok: true }, r.soloEsto) : estado_();
  });
}

function conCandado_(fn) {
  const l = LockService.getScriptLock();
  if (!l.tryLock(20000)) throw new Error('Hay mucha gente guardando a la vez. Prueba otra vez');
  try { return fn(); } finally { l.releaseLock(); }
}

/* ============ PIN ============ */
const hash_ = s => Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'g24|' + s, Utilities.Charset.UTF_8));

function pin_(q) {
  const js = leerJugadores_(), j = js.find(x => x.id === q.por);
  if (!j) throw new Error('No existe ese jugador');
  const p = String(q.pin || '');
  if (!/^\d{4}$/.test(p)) throw new Error('Son 4 cifras');
  const cache = CacheService.getScriptCache(), k = 'fallos-' + j.id, fallos = +(cache.get(k) || 0);
  if (fallos >= 6) throw new Error('Demasiados intentos. Espera 10 minutos');
  if (q.crear) {
    if (j.pinHash) throw new Error('yaTiene');
    hoja_('Jugadores').getRange(j.fila, 5).setValue(hash_(j.id + '|' + p));
    delete MEMO_.js;
    return estado_();
  }
  if (!j.pinHash) throw new Error('sinPin');
  if (j.pinHash !== hash_(j.id + '|' + p)) { cache.put(k, String(fallos + 1), 600); throw new Error('Ese PIN no es'); }
  cache.remove(k);
  return estado_();
}
/** Para guardar algo hace falta ser alguien de la lista y poner su PIN. */
function comprobarPin_(q) {
  const j = leerJugadores_().find(x => x.id === q.por);
  if (!j) throw new Error('Primero elige quién eres');
  if (!j.pinHash || !q.pin || j.pinHash !== hash_(j.id + '|' + q.pin)) throw new Error('pin');
  return j;
}

/* ============ LEER TODO ============ */
function estado_() {
  const cfg = leerConfig_(), js = leerJugadores_();
  const proxTodos = leerTabla_('Proximos', 4);
  const proximos = [], proxJugados = {};
  proxTodos.forEach(p => {
    if (p.estado === 'jugado') { if (p.partido) proxJugados[p.id] = p.partido; }
    else if (p.estado !== 'borrado') proximos.push(p);
  });
  const vivos = leerVivos_().filter(v => v.estado === 'abierto').map(v => ({
    ver: v.ver, id: v.idTorneo, estado: v.estado, por: v.por, actualizado: v.actualizado,
    nombre: (v.datos && v.datos.T && v.datos.T.nombre) || ''
  }));
  const fcm = configFcm_();
  return {
    ok: true,
    cfg: { liga: cfg.liga || LIGA_INICIAL, temporada: cfg.temporada || 'Temporada', inicio: cfg.inicio, fin: cfg.fin,
      divisiones: SI_(cfg.divisiones || ''), divSuben: Math.max(1, Math.min(5, +cfg.divSuben || 2)), divInicio: cfg.divInicio || '',
      pasadas: listaJSON_(cfg.temporadasPasadas), sitiosFijos: partirLista_(cfg.sitiosFijos), masters: listaJSON_(cfg.masters) },
    jugadores: js.map(j => ({ id: j.id, n: j.n, activo: j.activo, pin: !!j.pinHash, lesion: j.lesion || undefined })),
    admins: js.filter(j => j.admin).map(j => j.id),
    partidos: leerTabla_('Partidos', 6),
    proximos: proximos,
    proxJugados: proxJugados,
    porra: leerPorra_(),
    torneos: leerTabla_('Torneos', 3),
    sitios: sitios_(),
    disp: leerDisp_(),
    cuentas: leerCuentas_().filter(c => !saldado_(c) || Date.now() - ms_(c.fecha) < 30 * 864e5),
    sugerenciasN: Math.max(0, hoja_('Sugerencias').getLastRow() - 1),
    vivos: vivos,
    avisosPiloto: fcm ? [] : undefined, // sin Firebase configurado, la app no enseña los avisos
    fbWeb: fcm ? configWeb_() : undefined
  };
}

/* ============ ACCIONES ============ */
const ACCIONES = {
  apuntar: apuntar_,
  confirmar: confirmar_,
  rechazar: rechazar_,
  corregir: corregir_,
  aceptarCorreccion: aceptarCorreccion_,
  decidir: decidir_,
  recuperar: recuperar_,
  cambiarResultado: cambiarResultado_,
  cronica: cronica_,
  crearProximo: crearProximo_,
  editarProximo: editarProximo_,
  borrarProximo: borrarProximo_,
  apuntarseProximo: apuntarseProximo_,
  salirseProximo: salirseProximo_,
  parejasProximo: parejasProximo_,
  responderReto: responderReto_,
  apostar: apostar_,
  nuevoJugador: nuevoJugador_,
  americano: americano_,
  torneo: torneo_,
  guardarTorneoVivo: guardarTorneoVivo_,
  subirPortada: subirPortada_,
  subirFotoJugador: subirFotoJugador_,
  sugerencia: sugerencia_,
  verSugerencias: verSugerencias_,
  avisosAlta: avisosAlta_,
  avisosBaja: avisosBaja_,
  avisosPrueba: avisosPrueba_,
  disponibilidad: disponibilidad_,
  parte: parte_,
  gastoPista: gastoPista_,
  saldarPista: saldarPista_,
  borrarGasto: borrarGasto_,
  admin: admin_,
  votarMvp: votarMvp_,
  master: master_,
  resumenPrueba: (q, yo) => { if (!yo.admin) throw new Error('Solo el administrador'); return { soloEsto: { texto: resumenSemanal_(yo.id) } }; }
};

const ahora_ = () => new Date().toISOString();
const ms_ = iso => new Date(iso).getTime();
const marcador_ = m => m.pts ? m.pts[0] + '-' + m.pts[1] + ' pts' : (m.sets || []).map(s => s[0] + '-' + s[1]).join(' ');
const cuatro_ = m => m.a.concat(m.b);
const mismaParejaEn_ = (m, x, y) => (m.a.includes(x) && m.a.includes(y)) || (m.b.includes(x) && m.b.includes(y));
const nombre_ = id => { const j = leerJugadores_().find(x => x.id === id); return j ? j.n : id; };
const lista_ = ids => { const n = ids.map(nombre_); return n.length < 2 ? (n[0] || '') : n.slice(0, -1).join(', ') + ' y ' + n[n.length - 1]; };

function idsValidos_(ids, n) {
  const js = leerJugadores_().map(j => j.id);
  if (!Array.isArray(ids) || ids.length !== n || new Set(ids).size !== n || ids.some(x => !js.includes(x))) throw new Error('Jugadores no válidos');
  return ids.slice();
}
function setsValidos_(s) {
  if (!Array.isArray(s) || !s.length || s.length > 3) throw new Error('Marcador no válido');
  return s.map(x => {
    if (!Array.isArray(x) || x.length !== 2) throw new Error('Marcador no válido');
    return x.map(v => { v = Math.round(+v); if (!(v >= 0 && v <= 7)) throw new Error('Marcador no válido'); return v; });
  });
}

/* ---- partidos ---- */
function buscarPartido_(id) {
  const ps = leerTabla_('Partidos', 6), m = ps.find(x => x.id === id);
  if (!m) throw new Error('Ese partido ya no está');
  return { ps: ps, m: m };
}
function guardarPartidos_(ps) {
  escribirTabla_('Partidos', ps, m => [m.id, m.fecha, lista_(m.a), lista_(m.b), marcador_(m) + (m.inacabado ? ' (sin terminar)' : ''),
    m.estado + (m.disputa ? ' · en duda' : '') + (m.amistoso ? ' · amistoso' : '')]);
}
function puedeResolver_(m, q) {
  const c = cuatro_(m);
  if (!c.includes(q) || q === m.por) return false;
  if (!c.includes(m.por)) return true;
  return !(m.a.includes(m.por) ? m.a : m.b).includes(q);
}

function apuntar_(q, yo) {
  const a = idsValidos_(q.a, 2), b = idsValidos_(q.b, 2);
  if (a.some(x => b.includes(x))) throw new Error('Alguien está en las dos parejas');
  const sets = setsValidos_(q.sets), t = ahora_();
  const m = { id: 'm' + Date.now() + Math.floor(Math.random() * 1000), fecha: t, creado: t, a: a, b: b, sets: sets, estado: 'ok', por: yo.id, origen: 'partido', confirmado_por: '' };
  if (q.inacabado) m.inacabado = true;
  if (q.amistoso) m.amistoso = true;
  const ps = leerTabla_('Partidos', 6); ps.push(m); guardarPartidos_(ps);
  if (q.proximo) {
    const pr = leerTabla_('Proximos', 4), p = pr.find(x => x.id === q.proximo);
    if (p) { p.estado = 'jugado'; p.partido = m.id; guardarProximos_(pr); }
  }
  const otros = cuatro_(m).filter(x => x !== yo.id);
  avisar_(otros, 'duda', '🎾 Resultado apuntado', yo.n + ' ha apuntado ' + lista_(a) + ' contra ' + lista_(b) + ': ' + marcador_(m) + '. Tenéis 24 h para decir si no fue así.');
}

function confirmar_(q, yo) {
  const { ps, m } = buscarPartido_(q.id);
  const retiraQueja = m.disputa && mismaParejaEn_(m, m.disputa.por, yo.id);
  if (!puedeResolver_(m, yo.id) && !retiraQueja && !yo.admin) throw new Error('Esto lo confirma alguien de la otra pareja');
  m.estado = 'ok'; m.confirmado_por = yo.id;
  if (m.disputa) { m.movimiento = { que: 'sinQueja', por: yo.id, de: m.disputa.por, cuando: ahora_() }; delete m.disputa; }
  guardarPartidos_(ps);
}
function rechazar_(q, yo) {
  const { ps, m } = buscarPartido_(q.id);
  if (m.por !== yo.id && !yo.admin) throw new Error('Solo lo puede retirar quien lo apuntó');
  m.estado = 'rechazado'; m.confirmado_por = yo.id; delete m.disputa;
  m.movimiento = { que: 'retirado', por: yo.id, cuando: ahora_() };
  guardarPartidos_(ps);
}
function corregir_(q, yo) {
  const { ps, m } = buscarPartido_(q.id);
  if (!puedeResolver_(m, yo.id)) throw new Error('Esto lo dice alguien de la otra pareja');
  const motivo = String(q.motivo || '').replace(/\s+/g, ' ').trim().slice(0, 140);
  const d = { por: yo.id, cuando: ahora_() };
  if (q.sets) { d.sets = setsValidos_(q.sets).map(s => s[0] + '-' + s[1]).join(' '); if (q.inacabado) d.inacabado = true; d.motivo = motivo; }
  else { if (!motivo) throw new Error('Cuenta qué pasó'); d.motivo = motivo || 'No fue así'; }
  m.disputa = d;
  guardarPartidos_(ps);
  avisar_(cuatro_(m).filter(x => x !== yo.id), 'duda', '🤔 Partido en duda', yo.n + ' dice que ' + (d.sets ? 'fue ' + d.sets : 'no fue así') + ': ' + lista_(m.a) + ' contra ' + lista_(m.b) + '.');
}
function aplicarCorreccion_(m, yo, mov) {
  const d = m.disputa;
  if (d.sets) {
    mov.antes = marcador_(m) + (m.inacabado ? ' (sin terminar)' : '');
    m.sets = d.sets.split(' ').map(x => x.split('-').map(Number));
    if (d.inacabado) m.inacabado = true; else delete m.inacabado;
    m.estado = 'ok';
  } else m.estado = 'rechazado';
  m.confirmado_por = yo.id;
  m.movimiento = Object.assign({ por: yo.id, de: d.por, cuando: ahora_() }, d.motivo ? { motivo: d.motivo } : {}, mov);
  delete m.disputa;
}
function aceptarCorreccion_(q, yo) {
  const { ps, m } = buscarPartido_(q.id);
  if (!m.disputa) throw new Error('Ese partido ya no está en duda');
  if (!cuatro_(m).includes(yo.id) || mismaParejaEn_(m, m.disputa.por, yo.id)) throw new Error('Lo acepta la otra pareja');
  aplicarCorreccion_(m, yo, { que: m.disputa.sets ? 'corregido' : 'quitado' });
  guardarPartidos_(ps);
}
function decidir_(q, yo) {
  if (!yo.admin) throw new Error('Esto lo decide el administrador');
  const { ps, m } = buscarPartido_(q.id);
  if (!m.disputa) throw new Error('Ese partido ya no está en duda');
  const vale = q.vale, mov = { que: 'decidido', vale: vale };
  if (vale === 'correccion') aplicarCorreccion_(m, yo, mov);
  else if (vale === 'original' || vale === 'quitar') {
    m.estado = vale === 'quitar' ? 'rechazado' : 'ok'; m.confirmado_por = yo.id;
    m.movimiento = Object.assign({ por: yo.id, de: m.disputa.por, cuando: ahora_() }, mov); delete m.disputa;
  } else throw new Error('Opción no válida');
  guardarPartidos_(ps);
}
function recuperar_(q, yo) {
  if (!yo.admin) throw new Error('Esto lo hace el administrador');
  const { ps, m } = buscarPartido_(q.id);
  m.estado = 'ok'; m.confirmado_por = yo.id; delete m.disputa;
  m.movimiento = { que: 'recuperado', por: yo.id, cuando: ahora_() };
  guardarPartidos_(ps);
}
function cambiarResultado_(q, yo) {
  const { ps, m } = buscarPartido_(q.id);
  if (m.por !== yo.id) throw new Error('Solo lo cambia quien lo apuntó');
  if ((m.origen || 'partido') !== 'partido' || m.pts || m.disputa || m.estado === 'rechazado') throw new Error('Este partido ya no se puede cambiar');
  if (Date.now() - ms_(m.creado || m.fecha) > PLAZO_RECLAMAR) throw new Error('Han pasado las 24 h');
  const antes = marcador_(m) + (m.inacabado ? ' (sin terminar)' : '');
  m.sets = setsValidos_(q.sets);
  if (q.inacabado) m.inacabado = true; else delete m.inacabado;
  m.confirmado_por = '';
  m.movimiento = { que: 'cambiado', por: yo.id, antes: antes, cuando: ahora_() };
  guardarPartidos_(ps);
  avisar_(cuatro_(m).filter(x => x !== yo.id), 'duda', '✏️ Resultado cambiado', yo.n + ' ha cambiado el resultado: ahora ' + marcador_(m) + ' (antes ' + antes + ').');
}
function cronica_(q, yo) {
  const { ps, m } = buscarPartido_(q.id);
  if (m.estado === 'rechazado') throw new Error('Ese partido está quitado');
  if ((m.cronica || m.foto) && !cuatro_(m).includes(yo.id) && m.cronica_por !== yo.id) throw new Error('La crónica la cambian los cuatro o quien la escribió');
  const texto = String(q.texto || '').trim();
  if (texto.length > 280) throw new Error('Como mucho 280 letras');
  if (texto) { m.cronica = texto; m.cronica_por = yo.id; } else delete m.cronica;
  if (q.imagen) {
    const viejo = m.foto;
    m.foto = guardarImagen_(q.imagen, 'partido-' + m.id);
    if (!m.cronica) m.cronica_por = yo.id;
    if (viejo) borrarArchivo_(viejo);
  } else if (q.quitarFoto && m.foto) { borrarArchivo_(m.foto); delete m.foto; }
  if (!m.cronica && !m.foto) delete m.cronica_por;
  guardarPartidos_(ps);
}

/* ---- próximos partidos, retos, quedadas y torneos convocados ---- */
function guardarProximos_(pr) {
  escribirTabla_('Proximos', pr, p => [p.id, p.cuando, p.tipo, p.estado || 'abierto']);
}
function buscarProx_(id) {
  const pr = leerTabla_('Proximos', 4), p = pr.find(x => x.id === id && x.estado !== 'jugado' && x.estado !== 'borrado');
  if (!p) throw new Error('Esa convocatoria ya no está');
  return { pr: pr, p: p };
}
const cuandoValido_ = c => { if (!/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}$/.test(String(c || ''))) throw new Error('Pon el día y la hora'); return String(c); };
const textoCorto_ = (s, n) => String(s || '').replace(/\s+/g, ' ').trim().slice(0, n);
const yaEmpezo_ = p => new Date(p.cuando).getTime() < Date.now();
function quitarPorraDe_(id) { escribirPorra_(leerPorra_().filter(x => x.prox !== id)); }

function crearProximo_(q, yo) {
  const tipo = ['partido', 'reto', 'quedada', 'torneo'].includes(q.tipo) ? q.tipo : 'partido';
  const js = leerJugadores_().map(j => j.id);
  const jug = (Array.isArray(q.jugadores) ? q.jugadores : []).filter((x, i, l) => js.includes(x) && l.indexOf(x) === i);
  if (tipo !== 'quedada' && jug.length > 4) throw new Error('Como mucho cuatro');
  if (tipo === 'reto' && jug.length !== 4) throw new Error('Para retar hacen falta cuatro');
  if (!jug.length && tipo !== 'torneo') throw new Error('Elige al menos a uno');
  const titulo = textoCorto_(q.titulo, 40);
  if ((tipo === 'quedada' || tipo === 'torneo') && titulo.length < 2) throw new Error('Ponle nombre');
  const conPar = tipo === 'partido' && jug.length === 4 && !!q.conParejas;
  const p = {
    id: 'x' + Date.now() + Math.floor(Math.random() * 1000), tipo: tipo, titulo: titulo, cuando: cuandoValido_(q.cuando), sitio: textoCorto_(q.sitio, 40),
    jugadores: jug, por: yo.id, estado: 'abierto',
    parejas: tipo === 'reto' || conPar ? [jug.slice(0, 2), jug.slice(2, 4)] : null,
    reto: tipo === 'reto' ? 'pendiente' : '',
    plazas: tipo === 'torneo' ? Math.max(3, Math.min(24, +q.plazas || 8)) : undefined,
    parTo: tipo === 'torneo' && jug.length === 2 ? [jug.slice()] : []
  };
  const pr = leerTabla_('Proximos', 4); pr.push(p); guardarProximos_(pr);
  recordarSitio_(p.sitio);
  if (tipo === 'reto') avisar_(p.parejas[1], 'reto', '⚔️ Os retan', lista_(p.parejas[0]) + ' os retan: ' + fechaTxt_(p.cuando) + '. Contestad en la app.');
  else if (tipo === 'partido' && jug.length === 4) avisar_(jug.filter(x => x !== yo.id), 'completo', '🎾 Partido completo', fechaTxt_(p.cuando) + (p.sitio ? ' en ' + p.sitio : '') + ': ' + lista_(jug) + '.');
  else if (tipo === 'partido') avisar_(leerJugadores_().filter(j => j.activo && !j.lesion && !jug.includes(j.id)).map(j => j.id), 'hueco', '🙋 Hay hueco', fechaTxt_(p.cuando) + (p.sitio ? ' en ' + p.sitio : '') + ': ' + (jug.length === 3 ? 'falta uno' : 'faltan ' + (4 - jug.length)) + '.');
}
function editarProximo_(q, yo) {
  const { pr, p } = buscarProx_(q.id);
  if (p.por !== yo.id && !yo.admin) throw new Error('Lo cambia quien lo organizó');
  const c = cuandoValido_(q.cuando);
  if (new Date(c).getTime() < Date.now()) throw new Error('Esa hora ya ha pasado');
  const cambiaHora = c !== p.cuando || textoCorto_(q.sitio, 40) !== (p.sitio || '');
  if (c !== p.cuando) { delete p.rec1; delete p.rec2; }
  p.cuando = c; p.sitio = textoCorto_(q.sitio, 40);
  if ((p.tipo === 'quedada' || p.tipo === 'torneo') && q.titulo != null) {
    const t = textoCorto_(q.titulo, 40); if (t.length < 2) throw new Error('Ponle nombre'); p.titulo = t;
  }
  if (p.tipo === 'torneo' && q.plazas != null) p.plazas = Math.max(3, Math.min(24, +q.plazas || p.plazas || 8));
  let entran = [], salen = [];
  if (Array.isArray(q.jugadores) && (p.tipo === 'partido' || p.tipo === 'quedada')) {
    const js = leerJugadores_().map(j => j.id);
    const nuevos = q.jugadores.filter((x, i, l) => js.includes(x) && l.indexOf(x) === i);
    if (p.tipo === 'partido' && nuevos.length > 4) throw new Error('Como mucho cuatro');
    if (!nuevos.length) throw new Error('Tiene que quedar al menos uno');
    entran = nuevos.filter(x => !p.jugadores.includes(x)); salen = p.jugadores.filter(x => !nuevos.includes(x));
    p.jugadores = nuevos;
    p.espera = (p.espera || []).filter(x => !nuevos.includes(x));
    if ((entran.length || salen.length) && p.parejas) { p.parejas = null; quitarPorraDe_(p.id); }
  }
  guardarProximos_(pr); recordarSitio_(p.sitio);
  const que = (p.titulo || (p.tipo === 'reto' ? 'El reto' : 'El partido'));
  const siguen = p.jugadores.filter(x => x !== yo.id && !entran.includes(x));
  if (cambiaHora) avisar_(siguen, 'completo', '✏️ Cambio de convocatoria', que + ': ahora ' + fechaTxt_(p.cuando) + (p.sitio ? ' en ' + p.sitio : '') + '.');
  if (entran.length) avisar_(entran.filter(x => x !== yo.id), 'completo', '🎾 Te han apuntado', yo.n + ' te ha apuntado: ' + que.toLowerCase() + ' del ' + fechaTxt_(p.cuando) + (p.sitio ? ' en ' + p.sitio : '') + '.');
  if (salen.length) avisar_(salen.filter(x => x !== yo.id), 'completo', 'Cambio de convocatoria', yo.n + ' te ha quitado de ' + que.toLowerCase() + ' del ' + fechaTxt_(p.cuando) + '.');
  if (p.tipo === 'partido' && p.jugadores.length === 4 && entran.length) avisar_(siguen, 'completo', '🎾 Partido completo', fechaTxt_(p.cuando) + (p.sitio ? ' en ' + p.sitio : '') + ': ' + lista_(p.jugadores) + '.');
}
function borrarProximo_(q, yo) {
  const { pr, p } = buscarProx_(q.id);
  if (p.por !== yo.id && !yo.admin) throw new Error('Lo borra quien lo organizó');
  p.estado = 'borrado'; guardarProximos_(pr); quitarPorraDe_(p.id);
}
function apuntarseProximo_(q, yo) {
  const { pr, p } = buscarProx_(q.id);
  if (yaEmpezo_(p)) throw new Error('Ya ha empezado');
  if (p.tipo === 'reto') throw new Error('En un reto no se apunta nadie más');
  const lleno = p.tipo === 'partido' && p.jugadores.length >= 4;
  if (q.con) {
    if (p.tipo !== 'torneo') throw new Error('Solo en torneos');
    idsValidos_([q.con], 1);
    if (q.con === yo.id) throw new Error('Elige a otro');
    if ((p.parTo || []).some(par => par.includes(yo.id) || par.includes(q.con))) throw new Error('Alguno ya tiene pareja en ese torneo');
    if (!p.jugadores.includes(yo.id)) p.jugadores.push(yo.id);
    if (!p.jugadores.includes(q.con)) p.jugadores.splice(p.jugadores.indexOf(yo.id) + 1, 0, q.con);
    p.parTo = (p.parTo || []).concat([[yo.id, q.con]]);
  } else {
    if (p.jugadores.includes(yo.id) || (p.espera || []).includes(yo.id)) return;
    if (lleno) { p.espera = (p.espera || []).concat([yo.id]); guardarProximos_(pr); return; } // completo: a la lista de espera
    p.jugadores.push(yo.id);
  }
  guardarProximos_(pr);
  if (p.tipo === 'partido' && p.jugadores.length === 4) avisar_(p.jugadores.filter(x => x !== yo.id), 'completo', '🎾 Partido completo', fechaTxt_(p.cuando) + (p.sitio ? ' en ' + p.sitio : '') + ': ' + lista_(p.jugadores) + '.');
}
function salirseProximo_(q, yo) {
  const { pr, p } = buscarProx_(q.id);
  if ((p.espera || []).includes(yo.id) && !p.jugadores.includes(yo.id)) { // solo estaba de reserva
    p.espera = p.espera.filter(x => x !== yo.id); guardarProximos_(pr); return;
  }
  const estaba = p.jugadores.length;
  p.jugadores = p.jugadores.filter(x => x !== yo.id);
  if (p.parTo) p.parTo = p.parTo.filter(par => !par.includes(yo.id));
  if (p.parejas && p.tipo !== 'reto') { p.parejas = null; quitarPorraDe_(p.id); }
  let entra = null;
  if (p.tipo === 'partido' && estaba === 4 && p.jugadores.length === 3 && (p.espera || []).length && !yaEmpezo_(p)) {
    entra = p.espera.shift(); p.jugadores.push(entra); // entra el primero de la lista de espera
  }
  guardarProximos_(pr);
  if (entra) {
    avisar_([entra], 'espera', '🎾 ¡Entras al partido!', yo.n + ' se ha salido y entras tú desde la lista de espera: ' + fechaTxt_(p.cuando) + (p.sitio ? ' en ' + p.sitio : '') + '. Si no puedes, sal desde la app.');
    avisar_(p.jugadores.filter(x => x !== entra), 'completo', '🔄 Cambio en el partido', yo.n + ' se ha salido y entra ' + nombre_(entra) + ' (' + fechaTxt_(p.cuando) + ').');
  } else if (p.tipo === 'partido' && estaba === 4 && p.jugadores.length === 3) {
    const fuera = leerJugadores_().filter(j => j.activo && !j.lesion && !p.jugadores.includes(j.id)).map(j => j.id);
    avisar_(fuera, 'hueco', '🙋 Hay un hueco', yo.n + ' se ha salido del partido del ' + fechaTxt_(p.cuando) + '. ¿Te apuntas?');
  }
}
function parejasProximo_(q, yo) {
  const { pr, p } = buscarProx_(q.id);
  if (p.jugadores.length !== 4) throw new Error('Hacen falta los cuatro');
  if (!p.jugadores.includes(yo.id) && p.por !== yo.id && !yo.admin) throw new Error('Las ponen los cuatro o quien lo organizó');
  const a = idsValidos_(q.a, 2), b = idsValidos_(q.b, 2), todos = a.concat(b);
  if (todos.some(x => !p.jugadores.includes(x)) || new Set(todos).size !== 4) throw new Error('Esas parejas no son de este partido');
  p.parejas = [a, b]; guardarProximos_(pr); quitarPorraDe_(p.id);
}
function responderReto_(q, yo) {
  const { pr, p } = buscarProx_(q.id);
  if (p.tipo !== 'reto' || !p.parejas || !p.parejas[1].includes(yo.id)) throw new Error('Esto lo contestan los retados');
  if (q.acepta) p.reto = 'aceptado'; else p.estado = 'borrado';
  guardarProximos_(pr);
  avisar_(p.parejas[0], 'reto', q.acepta ? '🔥 Reto aceptado' : 'Reto rechazado', lista_(p.parejas[1]) + (q.acepta ? ' aceptan el reto del ' : ' no aceptan el reto del ') + fechaTxt_(p.cuando) + '.');
}
function apostar_(q, yo) {
  const { p } = buscarProx_(q.id);
  if (!p.parejas) throw new Error('Todavía no hay parejas');
  if (p.tipo === 'reto' && p.reto !== 'aceptado') throw new Error('El reto aún no está aceptado');
  if (yaEmpezo_(p)) throw new Error('La porra ya está cerrada');
  const gana = p.parejas[q.gana === 'b' ? 1 : 0].slice();
  const l = leerPorra_().filter(x => !(x.prox === p.id && x.quien === yo.id));
  l.push({ prox: p.id, quien: yo.id, gana: gana });
  escribirPorra_(l);
}

/* ---- jugadores ---- */
function nuevoJugador_(q, yo) {
  const n = String(q.nombre || '').trim().replace(/\s+/g, ' ');
  if (n.length < 2 || n.length > 20 || /[<>"&]/.test(n)) throw new Error('Pon un nombre de 2 a 20 letras');
  const js = leerJugadores_();
  if (js.some(j => j.n.toLowerCase() === n.toLowerCase())) throw new Error('Ya hay alguien con ese nombre');
  const max = Math.max(0, ...js.map(j => parseInt(String(j.id).replace(/\D/g, ''), 10) || 0));
  hoja_('Jugadores').appendRow(['p' + (max + 1), n, 'SÍ', 'NO', '']);
  delete MEMO_.js;
}

/* ---- americanos y torneos del día ---- */
function americano_(q, yo) {
  const id = String(q.idAmericano || 'am' + Date.now()), total = Math.max(1, +q.total || 24);
  const ts = leerTabla_('Torneos', 3);
  if (ts.some(x => x.id === id)) throw new Error('Ese americano ya estaba guardado');
  const ps = leerTabla_('Partidos', 6), base = Date.now(), js = leerJugadores_().map(j => j.id);
  (q.partidos || []).forEach((m, i) => {
    if (![...m.a, ...m.b].every(x => js.includes(x))) return;
    const pa = Math.max(0, Math.min(total, Math.round(+m.pa || 0)));
    ps.push({ id: id + '_' + i, fecha: new Date(base - 3600000 + i * 60000).toISOString(), a: m.a.slice(0, 2), b: m.b.slice(0, 2), pts: [pa, total - pa], estado: 'ok', por: yo.id, origen: 'americano' });
  });
  guardarPartidos_(ps);
  ts.push({ id: id, fecha: ahora_(), tipo: 'americano', datos: q.resumen || {}, por: yo.id });
  guardarTorneos_(ts);
}
function torneo_(q, yo) {
  const id = String(q.idTorneo || 'to' + Date.now());
  const ts = leerTabla_('Torneos', 3);
  if (ts.some(x => x.id === id)) throw new Error('Ese torneo ya estaba guardado');
  const ps = leerTabla_('Partidos', 6), base = Date.now(), js = leerJugadores_().map(j => j.id);
  (q.partidos || []).forEach((m, i) => {
    if (![...m.a, ...m.b].every(x => js.includes(x))) return;
    ps.push({ id: id + '_' + i, fecha: new Date(base - 3600000 + i * 60000).toISOString(), a: m.a.slice(0, 2), b: m.b.slice(0, 2), sets: [[+m.ga || 0, +m.gb || 0]], estado: 'ok', por: yo.id, origen: 'torneo' });
  });
  guardarPartidos_(ps);
  ts.push({ id: id, fecha: ahora_(), tipo: 'torneo', datos: q.resumen || {}, por: yo.id });
  guardarTorneos_(ts);
  if (q.proximo) {
    const pr = leerTabla_('Proximos', 4), p = pr.find(x => x.id === q.proximo);
    if (p) { p.estado = 'jugado'; guardarProximos_(pr); }
  }
}
function guardarTorneos_(ts) { escribirTabla_('Torneos', ts, x => [x.id, x.fecha, x.tipo]); }

/* ---- torneo en directo (enlace #ver=…) ---- */
function leerVivos_() {
  return leerFilas_('Vivos', 5).map(r => ({ ver: r.c[0], idTorneo: r.c[1], estado: r.c[2], por: r.c[3], actualizado: r.c[4], datos: r.json, fila: r.fila }));
}
function guardarTorneoVivo_(q, yo) {
  const ver = String(q.ver || '');
  if (!/^[a-z0-9]{12,24}$/.test(ver)) throw new Error('Enlace no válido');
  const est = ['abierto', 'cerrado', 'borrado'].includes(q.estado) ? q.estado : 'abierto';
  const vs = leerVivos_(), v = vs.find(x => x.ver === ver), t = ahora_();
  if (v && v.por !== yo.id && !yo.admin) throw new Error('Este torneo lo lleva ' + nombre_(v.por));
  const fila = [ver, String(q.idTorneo || ''), est, v ? v.por : yo.id, t];
  escribirFila_('Vivos', v ? v.fila : null, fila, q.datos || {});
  return { soloEsto: { actualizado: t } };
}
function verTorneo_(q) {
  const v = leerVivos_().find(x => x.ver === String(q.ver || ''));
  if (!v) throw new Error('No existe ese torneo');
  return { ok: true, torneo: { ver: v.ver, id: v.idTorneo, estado: v.estado, por: v.por, actualizado: v.actualizado, datos: v.datos } };
}

/* ---- fotos (en una carpeta de tu Google Drive) ---- */
function carpeta_() {
  const cfg = leerConfig_();
  try { if (cfg.carpetaFotos) return DriveApp.getFolderById(cfg.carpetaFotos); } catch (e) {}
  const f = DriveApp.createFolder((cfg.liga || LIGA_INICIAL) + ' · fotos');
  ponerConfig_('carpetaFotos', f.getId());
  return f;
}
function guardarImagen_(dataUrl, nombre) {
  const m = String(dataUrl || '').match(/^data:(image\/(?:jpeg|png));base64,([A-Za-z0-9+/=]+)$/);
  if (!m) throw new Error('Esa imagen no vale');
  if (m[2].length > 2500000) throw new Error('La foto es demasiado grande');
  const blob = Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], nombre + (m[1] === 'image/png' ? '.png' : '.jpg'));
  return carpeta_().createFile(blob).getId();
}
function leerImagen_(fid) {
  const b = DriveApp.getFileById(fid).getBlob();
  return 'data:' + (b.getContentType() === 'image/png' ? 'image/png' : 'image/jpeg') + ';base64,' + Utilities.base64Encode(b.getBytes());
}
function borrarArchivo_(fid) { try { DriveApp.getFileById(fid).setTrashed(true); } catch (e) {} }
function leerFotos_() {
  const sh = hoja_('Fotos'), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, 5).getValues().map((r, i) => ({ tipo: String(r[0]), clave: String(r[1]), fid: String(r[2]), fecha: texto_(r[3]), por: String(r[4]), fila: i + 2 }));
}
function portada_(q) {
  const l = leerFotos_().filter(f => f.tipo === 'portada'), f = l[l.length - 1];
  if (!f) return { ok: true, portada: null };
  if (q.tengo && q.tengo === f.fid) return { ok: true, portada: { igual: true, id: f.fid } };
  try { return { ok: true, portada: { id: f.fid, fecha: f.fecha, por: f.por, data: leerImagen_(f.fid) } }; }
  catch (e) { return { ok: true, portada: null }; }
}
function subirPortada_(q, yo) {
  const fid = guardarImagen_(q.imagen, 'portada-' + Date.now());
  const viejas = leerFotos_().filter(f => f.tipo === 'portada');
  hoja_('Fotos').appendRow(['portada', '', fid, ahora_(), yo.id]);
  // se guardan las 10 últimas portadas; las más viejas van a la papelera de Drive
  viejas.slice(0, Math.max(0, viejas.length - 9)).reverse().forEach(f => { borrarArchivo_(f.fid); hoja_('Fotos').deleteRow(f.fila); });
  return { soloEsto: {} };
}
function fotos_(q) {
  const tengo = q.tengo || {}, out = {};
  leerFotos_().filter(f => f.tipo === 'jugador').forEach(f => {
    if (tengo[f.clave] === f.fid) { out[f.clave] = { fid: f.fid }; return; }
    try { out[f.clave] = { fid: f.fid, data: leerImagen_(f.fid) }; } catch (e) {}
  });
  return { ok: true, fotos: out };
}
function subirFotoJugador_(q, yo) {
  const fid = guardarImagen_(q.imagen, 'jugador-' + yo.id + '-' + Date.now());
  const vieja = leerFotos_().find(f => f.tipo === 'jugador' && f.clave === yo.id);
  if (vieja) { borrarArchivo_(vieja.fid); hoja_('Fotos').getRange(vieja.fila, 1, 1, 5).setValues([['jugador', yo.id, fid, ahora_(), yo.id]]); }
  else hoja_('Fotos').appendRow(['jugador', yo.id, fid, ahora_(), yo.id]);
  return { soloEsto: {} };
}
function fotoPartido_(q) {
  const m = leerTabla_('Partidos', 6).find(x => x.id === q.id);
  if (!m || !m.foto) return { ok: true, foto: null };
  if (q.tengo && q.tengo === m.foto) return { ok: true, foto: { igual: true, fid: m.foto } };
  try { return { ok: true, foto: { fid: m.foto, data: leerImagen_(m.foto) } }; }
  catch (e) { return { ok: true, foto: null }; }
}

/* ---- sugerencias (las leen los admin desde la app) ---- */
function sugerencia_(q, yo) {
  const t = String(q.texto || '').trim();
  if (t.length < 3 || t.length > 500) throw new Error('Entre 3 y 500 letras');
  hoja_('Sugerencias').appendRow([ahora_(), yo.id, yo.n, t]);
  avisar_(leerJugadores_().filter(j => j.admin && j.id !== yo.id).map(j => j.id), null, '💡 Sugerencia de ' + yo.n, t.slice(0, 120));
}
function verSugerencias_(q, yo) {
  if (!yo.admin) throw new Error('Las sugerencias solo las ve el administrador');
  const sh = hoja_('Sugerencias'), n = sh.getLastRow() - 1;
  const l = n < 1 ? [] : sh.getRange(2, 1, n, 4).getValues().map(r => ({ fecha: texto_(r[0]), quien: String(r[1]), nombre: String(r[2]), texto: String(r[3]) }));
  return { soloEsto: { sugerencias: l.reverse() } };
}

/* ============ AVISOS AL MÓVIL (opcional: Firebase) ============
   Para activarlos: en Apps Script › ⚙️ Configuración del proyecto › Propiedades del script, añade tres:
     FCM_CUENTA → el JSON entero de la cuenta de servicio
                  (Firebase › Configuración del proyecto › Cuentas de servicio › Generar nueva clave privada)
     FB_WEB     → el bloque firebaseConfig de tu app web (Configuración del proyecto › General › Tus apps)
     FB_VAPID   → la clave de Web Push (Configuración del proyecto › Cloud Messaging › Certificados push web)
   Sin ellas todo funciona igual y la app no enseña la parte de avisos. */
function configFcm_() {
  const s = PropertiesService.getScriptProperties().getProperty('FCM_CUENTA');
  if (!s) return null;
  try { const c = JSON.parse(s); return c.client_email && c.private_key && c.project_id ? c : null; } catch (e) { return null; }
}
/** Configuración web de Firebase (es pública por diseño): FB_WEB = el objeto firebaseConfig en JSON, FB_VAPID = clave de Web Push. */
function configWeb_() {
  const pr = PropertiesService.getScriptProperties();
  let cfg = null;
  try { cfg = JSON.parse(String(pr.getProperty('FB_WEB') || '').replace(/^[^{]*/, '').replace(/[^}]*$/, '').replace(/([{,]\s*)([A-Za-z_]\w*)\s*:/g, '$1"$2":').replace(/'/g, '"').replace(/,\s*}/g, '}')); } catch (e) {}
  const vapid = String(pr.getProperty('FB_VAPID') || '').trim();
  return cfg && cfg.apiKey && vapid ? { cfg: cfg, vapid: vapid } : undefined;
}
function avisosAlta_(q, yo) {
  if (!configFcm_()) throw new Error('Los avisos no están configurados');
  const token = String(q.token || '');
  if (token.length < 20) throw new Error('Dirección de avisos no válida');
  const sh = hoja_('Avisos'), n = sh.getLastRow() - 1;
  const filas = n < 1 ? [] : sh.getRange(2, 1, n, 5).getValues();
  const i = filas.findIndex(r => String(r[1]) === token);
  const fila = [yo.id, token, JSON.stringify(q.prefs || {}), textoCorto_(q.disp, 40), ahora_()];
  if (i >= 0) sh.getRange(i + 2, 1, 1, 5).setValues([fila]); else sh.appendRow(fila);
}
function avisosBaja_(q, yo) {
  const sh = hoja_('Avisos'), n = sh.getLastRow() - 1;
  if (n < 1) return;
  const filas = sh.getRange(2, 1, n, 5).getValues();
  for (let i = filas.length - 1; i >= 0; i--) if (String(filas[i][1]) === String(q.token || '')) sh.deleteRow(i + 2);
}
function avisosPrueba_(q, yo) {
  const r = avisar_([yo.id], null, '🔔 Aviso de prueba', 'Si ves esto, los avisos funcionan.', true);
  return { soloEsto: Object.assign(estado_(), { aviso: r }) };
}
/** Manda un aviso a esos jugadores (según lo que cada uno haya elegido). Nunca hace fallar la acción. */
function avisar_(ids, tipo, titulo, cuerpo, incluirme) {
  const res = { enviados: 0, errores: [] };
  try {
    const c = configFcm_(); if (!c || !ids || !ids.length) { if (!c) res.errores.push('Los avisos no están configurados.'); return res; }
    const sh = hoja_('Avisos'), n = sh.getLastRow() - 1; if (n < 1) { res.errores.push('Este móvil no está en la lista.'); return res; }
    const filas = sh.getRange(2, 1, n, 5).getValues().filter(r => ids.includes(String(r[0])) && (!tipo || JSON.parse(r[2] || '{}')[tipo] !== false));
    if (!filas.length) { res.errores.push('Este móvil no está en la lista.'); return res; }
    const tok = tokenGoogle_(c), url = leerConfig_().url || '';
    const peticiones = filas.map(r => ({
      url: 'https://fcm.googleapis.com/v1/projects/' + c.project_id + '/messages:send', method: 'post', contentType: 'application/json',
      headers: { Authorization: 'Bearer ' + tok }, muteHttpExceptions: true,
      payload: JSON.stringify({ message: { token: String(r[1]), notification: { title: titulo, body: cuerpo }, webpush: url ? { fcm_options: { link: url } } : undefined } })
    }));
    UrlFetchApp.fetchAll(peticiones).forEach((rp, i) => {
      if (rp.getResponseCode() === 200) res.enviados++;
      else {
        res.errores.push('Firebase dice ' + rp.getResponseCode());
        if (rp.getResponseCode() === 404) avisosBaja_({ token: String(filas[i][1]) }); // móvil que ya no existe
      }
    });
  } catch (e) { res.errores.push(String(e.message || e)); }
  return res;
}
function tokenGoogle_(c) {
  const cache = CacheService.getScriptCache(), g = cache.get('fcm-token'); if (g) return g;
  const b64 = o => Utilities.base64EncodeWebSafe(JSON.stringify(o)).replace(/=+$/, '');
  const now = Math.floor(Date.now() / 1000);
  const sin = b64({ alg: 'RS256', typ: 'JWT' }) + '.' + b64({ iss: c.client_email, scope: 'https://www.googleapis.com/auth/firebase.messaging', aud: 'https://oauth2.googleapis.com/token', iat: now, exp: now + 3600 });
  const firma = Utilities.base64EncodeWebSafe(Utilities.computeRsaSha256Signature(sin, c.private_key)).replace(/=+$/, '');
  const r = UrlFetchApp.fetch('https://oauth2.googleapis.com/token', { method: 'post', payload: { grant_type: 'urn:ietf:params:oauth:grant-type:jwt-bearer', assertion: sin + '.' + firma } });
  const t = JSON.parse(r.getContentText()).access_token;
  cache.put('fcm-token', t, 3000);
  return t;
}
const DIAS_ = ['domingo', 'lunes', 'martes', 'miércoles', 'jueves', 'viernes', 'sábado'];
const fechaTxt_ = c => { const d = new Date(c), z = Session.getScriptTimeZone();
  return DIAS_[+Utilities.formatDate(d, z, 'u') % 7] + ' ' + Utilities.formatDate(d, z, 'd') + ' a las ' + Utilities.formatDate(d, z, 'HH:mm'); };

/* ============ HOJA: leer y escribir ============ */
let MEMO_ = {};
function hoja_(n) {
  if (MEMO_['sh' + n]) return MEMO_['sh' + n];
  let sh = SpreadsheetApp.getActive().getSheetByName(n);
  if (!sh && PESTANAS_NUEVAS[n]) { // pestañas de las mejoras de diciembre: se crean solas la primera vez
    try {
      sh = SpreadsheetApp.getActive().insertSheet(n);
      sh.getRange(1, 1, 1, PESTANAS_NUEVAS[n].length).setValues([PESTANAS_NUEVAS[n]]).setFontWeight('bold');
      sh.setFrozenRows(1); sh.getRange('A:Z').setNumberFormat('@');
    } catch (e) { sh = SpreadsheetApp.getActive().getSheetByName(n); } // otra petición la creó a la vez
  }
  if (!sh) throw new Error('Falta la pestaña «' + n + '». Ejecuta «configurar» en Apps Script');
  return (MEMO_['sh' + n] = sh);
}
const PESTANAS_NUEVAS = {
  Disponibilidad: ['jugador', 'fechas', 'actualizado'],
  Cuentas: ['id', 'fecha', 'pagó', 'importe', 'concepto', 'datos']
};
/** Sheets a veces devuelve fechas o números: todo a texto. */
function texto_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), "yyyy-MM-dd'T'HH:mm:ss");
  return v == null ? '' : String(v);
}
function leerConfig_() {
  if (MEMO_.cfg) return MEMO_.cfg;
  const sh = hoja_('Config'), n = sh.getLastRow() - 1, o = {};
  if (n > 0) sh.getRange(2, 1, n, 2).getValues().forEach(r => {
    const k = String(r[0]).trim(); if (!k) return;
    o[k] = r[1] instanceof Date ? Utilities.formatDate(r[1], Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(r[1]).trim();
  });
  return (MEMO_.cfg = o);
}
function ponerConfig_(k, v) {
  const sh = hoja_('Config'), n = sh.getLastRow() - 1;
  const ks = n > 0 ? sh.getRange(2, 1, n, 1).getValues().map(r => String(r[0]).trim()) : [];
  const i = ks.indexOf(k);
  if (i >= 0) sh.getRange(i + 2, 2).setValue(String(v)); else sh.appendRow([k, String(v)]);
  delete MEMO_.cfg;
}
const partirLista_ = v => String(v || '').split(/[,;\n]/).map(x => x.trim()).filter(Boolean);
/** Los sitios fijos (Config › sitiosFijos) salen siempre; los que se escriben nuevos se guardan aparte (los 6 últimos). */
function sitios_() {
  const cfg = leerConfig_(), fijos = partirLista_(cfg.sitiosFijos), vistos = new Set(fijos.map(x => x.toLowerCase()));
  return fijos.concat(partirLista_(cfg.sitios).filter(x => !vistos.has(x.toLowerCase())));
}
function recordarSitio_(s) {
  if (!s) return;
  if (sitios_().some(x => x.toLowerCase() === s.toLowerCase())) return;
  const l = partirLista_(leerConfig_().sitios); l.push(s.replace(/[,;]/g, ' '));
  ponerConfig_('sitios', l.slice(-6).join(', '));
}
const SI_ = v => /^(s[ií]|si|yes|true|1|x|✓|✔)$/i.test(String(v).trim());
function leerJugadores_() {
  if (MEMO_.js) return MEMO_.js;
  const sh = hoja_('Jugadores'), n = sh.getLastRow() - 1;
  const l = n < 1 ? [] : sh.getRange(2, 1, n, 6).getValues().map((r, i) => {
    let lesion = null; try { lesion = r[5] ? JSON.parse(String(r[5])) : null; } catch (e) {}
    return { id: String(r[0]).trim(), n: String(r[1]).trim(), activo: String(r[2]).trim() === '' ? true : SI_(r[2]),
      admin: SI_(r[3]), pinHash: String(r[4]).trim(), lesion: lesion, fila: i + 2 };
  }).filter(j => j.id && j.n);
  return (MEMO_.js = l);
}
/** Filas con columnas a la vista + el JSON (troceado) desde la columna «desde». */
function leerFilas_(n, desde) {
  const sh = hoja_(n), filas = sh.getLastRow() - 1;
  if (filas < 1) return [];
  const cols = Math.max(desde + 1, sh.getLastColumn());
  return sh.getRange(2, 1, filas, cols).getValues().map((r, i) => {
    const s = r.slice(desde).map(texto_).join('');
    let json = null; try { json = s ? JSON.parse(s) : null; } catch (e) {}
    return { c: r.slice(0, desde).map(texto_), json: json, fila: i + 2 };
  });
}
function leerTabla_(n, desde) {
  const k = 'tb' + n; if (MEMO_[k]) return MEMO_[k];
  return (MEMO_[k] = leerFilas_(n, desde).map(r => r.json).filter(Boolean));
}
function trozos_(o) {
  const s = JSON.stringify(o), out = [];
  for (let i = 0; i < s.length; i += TROZO) out.push(s.slice(i, i + TROZO));
  return out.length ? out : [''];
}
function escribirTabla_(n, lista, vista) {
  const sh = hoja_(n), cab = (PESTANAS[n] || PESTANAS_NUEVAS[n]).length - 1;
  const filas = lista.map(x => vista(x).map(texto_).concat(trozos_(x)));
  const ancho = Math.max(cab + 1, ...filas.map(f => f.length));
  filas.forEach(f => { while (f.length < ancho) f.push(''); });
  const viejas = sh.getLastRow() - 1;
  if (viejas > 0) sh.getRange(2, 1, viejas, Math.max(ancho, sh.getLastColumn())).clearContent();
  if (filas.length) sh.getRange(2, 1, filas.length, ancho).setNumberFormat('@').setValues(filas);
  delete MEMO_['tb' + n];
}
function escribirFila_(n, fila, vista, json) {
  const sh = hoja_(n), f = vista.map(texto_).concat(trozos_(json));
  const r = fila || sh.getLastRow() + 1;
  const ancho = Math.max(f.length, sh.getLastColumn());
  while (f.length < ancho) f.push('');
  sh.getRange(r, 1, 1, ancho).setNumberFormat('@').setValues([f]);
}
function leerPorra_() {
  const sh = hoja_('Porra'), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, 3).getValues().map(r => { let g = []; try { g = JSON.parse(r[2]); } catch (e) {} return { prox: String(r[0]), quien: String(r[1]), gana: g }; }).filter(x => x.prox);
}
function escribirPorra_(l) {
  const sh = hoja_('Porra'), n = sh.getLastRow() - 1;
  if (n > 0) sh.getRange(2, 1, n, 3).clearContent();
  if (l.length) sh.getRange(2, 1, l.length, 3).setNumberFormat('@').setValues(l.map(x => [x.prox, x.quien, JSON.stringify(x.gana)]));
}


/* ============ MEJORAS DE DICIEMBRE 2026 ============ */
const listaJSON_ = v => { try { const x = JSON.parse(v || '[]'); return Array.isArray(x) ? x : []; } catch (e) { return []; } };
const hoyISO_ = () => Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');

/* ---- ¿Quién puede esta semana? ---- */
function leerDisp_() {
  const sh = hoja_('Disponibilidad'), n = sh.getLastRow() - 1, hoy = hoyISO_(), out = {};
  if (n < 1) return out;
  sh.getRange(2, 1, n, 2).getValues().forEach(r => {
    const f = listaJSON_(r[1]).filter(x => x >= hoy); if (String(r[0]) && f.length) out[String(r[0])] = f;
  });
  return out;
}
function disponibilidad_(q, yo) {
  const hoy = hoyISO_(), lim = Utilities.formatDate(new Date(Date.now() + 15 * 864e5), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const f = (Array.isArray(q.fechas) ? q.fechas : []).map(String).filter((x, i, l) => /^\d{4}-\d{2}-\d{2}$/.test(x) && x >= hoy && x <= lim && l.indexOf(x) === i).sort();
  const sh = hoja_('Disponibilidad'), n = sh.getLastRow() - 1;
  const ids = n > 0 ? sh.getRange(2, 1, n, 1).getValues().map(r => String(r[0])) : [];
  const i = ids.indexOf(yo.id), fila = [yo.id, JSON.stringify(f), ahora_()];
  if (i >= 0) sh.getRange(i + 2, 1, 1, 3).setValues([fila]); else sh.appendRow(fila);
}

/* ---- Parte médico ---- */
const ZONAS_ = ['rodilla', 'codo', 'espalda', 'tobillo', 'hombro', 'otra'];
function parte_(q, yo) {
  const z = q.zona ? String(q.zona) : '';
  if (z && !ZONAS_.includes(z)) throw new Error('Zona no válida');
  hoja_('Jugadores').getRange(1, 6).setValue('lesion');
  hoja_('Jugadores').getRange(yo.fila, 6).setValue(z ? JSON.stringify({ zona: z, desde: hoyISO_() }) : '');
  delete MEMO_.js;
}

/* ---- Cuentas de la pista ---- */
function leerCuentas_() { return leerTabla_('Cuentas', 5); }
const saldado_ = c => (c.entre || []).filter(x => x !== c.por).every(x => (c.pagados || []).includes(x));
function guardarCuentas_(l) { escribirTabla_('Cuentas', l, c => [c.id, c.fecha, nombre_(c.por), String(c.importe).replace('.', ','), c.concepto]); }
function gastoPista_(q, yo) {
  const imp = Math.round(+String(q.importe).replace(',', '.') * 100) / 100;
  if (!(imp > 0 && imp <= 1000)) throw new Error('Pon un importe válido');
  const js = leerJugadores_().map(j => j.id);
  const entre = (Array.isArray(q.entre) ? q.entre : []).filter((x, i, l) => js.includes(x) && l.indexOf(x) === i);
  if (entre.length < 2) throw new Error('Elige entre quién se reparte');
  const c = { id: 'g' + Date.now() + Math.floor(Math.random() * 1000), fecha: ahora_(), por: yo.id, importe: imp,
    concepto: textoCorto_(q.concepto, 40) || 'Pista', entre: entre, pagados: [], prox: q.prox ? String(q.prox) : undefined };
  const l = leerCuentas_(); l.push(c); guardarCuentas_(l);
  const parte = Math.round(imp / entre.length * 100) / 100;
  avisar_(entre.filter(x => x !== yo.id), null, '💶 Cuentas de la pista', yo.n + ' pagó ' + c.concepto.toLowerCase() + ' (' + imp + ' €). Te toca ' + String(parte).replace('.', ',') + ' €.');
}
function saldarPista_(q, yo) {
  const l = leerCuentas_(), c = l.find(x => x.id === q.id);
  if (!c) throw new Error('Ese pago ya no está');
  const quien = String(q.quien || yo.id);
  if (!(c.entre || []).includes(quien) || quien === c.por) throw new Error('Esa persona no debe nada aquí');
  if (yo.id !== quien && yo.id !== c.por && !yo.admin) throw new Error('Lo marca quien pagó o quien debe');
  c.pagados = c.pagados || [];
  if (q.deshacer) c.pagados = c.pagados.filter(x => x !== quien); else if (!c.pagados.includes(quien)) c.pagados.push(quien);
  guardarCuentas_(l);
}
function borrarGasto_(q, yo) {
  const l = leerCuentas_(), c = l.find(x => x.id === q.id);
  if (!c) return;
  if (c.por !== yo.id && !yo.admin) throw new Error('Lo borra quien lo apuntó');
  guardarCuentas_(l.filter(x => x.id !== q.id));
}

/* ============ TAREAS AUTOMÁTICAS ============
   Para activarlas, ejecuta UNA VEZ «instalarTareas» desde el editor y acepta el permiso nuevo de Google.
   - Cada 15 minutos: recordatorio 2 h antes de cada partido y, 2 h después, «apunta el resultado» si nadie lo ha hecho.
   - Cada noche: copia de seguridad de la hoja (los lunes, se guardan las 8 últimas) y cierre de temporada cuando toca. */
function instalarTareas() {
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('tareaRecordatorios').timeBased().everyMinutes(15).create();
  ScriptApp.newTrigger('tareaNocturna').timeBased().atHour(4).everyDays(1).create();
  const cfg = leerConfig_();
  if (!cfg.sitiosFijos && cfg.sitios) { ponerConfig_('sitiosFijos', cfg.sitios); ponerConfig_('sitios', ''); }
  [['divisiones', 'NO'], ['divSuben', '2']].forEach(([k, v]) => { if (leerConfig_()[k] == null) ponerConfig_(k, v); });
  hoja_('Jugadores').getRange(1, 6).setValue('lesion').setFontWeight('bold');
  hoja_('Disponibilidad'); hoja_('Cuentas');
  copiaSeguridad_();
  Logger.log('Tareas instaladas: recordatorios cada 15 minutos y tarea nocturna a las 4:00. Primera copia de seguridad hecha.');
}
function tareaRecordatorios() {
  MEMO_ = {};
  const l = LockService.getScriptLock(); if (!l.tryLock(30000)) return;
  try {
    const pr = leerTabla_('Proximos', 4), ahora = Date.now(); let cambia = false;
    pr.forEach(p => {
      if (p.estado === 'jugado' || p.estado === 'borrado' || !(p.jugadores || []).length) return;
      const t = new Date(p.cuando).getTime(), hora = Utilities.formatDate(new Date(t), Session.getScriptTimeZone(), 'HH:mm');
      if (!p.rec1 && ahora >= t - 2 * 3600e3 && ahora < t) {
        p.rec1 = true; cambia = true;
        const que = p.tipo === 'quedada' ? '🍻 ' + (p.titulo || 'Quedada') : p.tipo === 'torneo' ? '🏆 ' + (p.titulo || 'Torneo') : p.tipo === 'reto' ? '⚔️ Reto' : '🎾 Partido';
        avisar_(p.jugadores, 'recordatorio', '⏰ Hoy a las ' + hora, que + (p.sitio ? ' en ' + p.sitio : '') + (p.tipo === 'partido' || p.tipo === 'reto' ? ': ' + lista_(p.jugadores) : '') + '.');
      }
      if (!p.rec2 && (p.tipo === 'partido' || p.tipo === 'reto') && p.jugadores.length === 4 && ahora >= t + 2 * 3600e3 && ahora < t + 26 * 3600e3) {
        p.rec2 = true; cambia = true;
        avisar_(p.jugadores, 'resultado', '✍️ ¿Quién ganó?', 'Apunta el resultado del partido de las ' + hora + ' en la app (y si quieres, la crónica y la foto).');
      }
    });
    if (cambia) guardarProximos_(pr);
    const cfgM = leerConfig_();
    if (cfgM.temporada === 'Temporada de invierno' && cfgM.inicio === '2026-12-15' && !cfgM.renombrada2627) { ponerConfig_('temporada', 'Temporada 2026-2027'); ponerConfig_('renombrada2627', 'SI'); }
    const tz = Session.getScriptTimeZone(), ya = new Date();
    if (Utilities.formatDate(ya, tz, 'u') === '1' && +Utilities.formatDate(ya, tz, 'HH') >= 10 && leerConfig_().resumenLunes !== hoyISO_()) {
      ponerConfig_('resumenLunes', hoyISO_());
      try { resumenSemanal_(); } catch (e) { console.error('resumen', e); }
    }
  } finally { l.releaseLock(); }
}
function tareaNocturna() {
  MEMO_ = {};
  const l = LockService.getScriptLock(); if (!l.tryLock(60000)) return;
  try {
    if (new Date().getDay() === 1) copiaSeguridad_();
    cierreTemporada_();
  } finally { l.releaseLock(); }
}
/** Copia de la hoja entera en una carpeta de tu Drive. Se quedan las 8 últimas. */
function copiaSeguridad_() {
  const cfg = leerConfig_(); let carpeta = null;
  try { if (cfg.carpetaCopias) carpeta = DriveApp.getFolderById(cfg.carpetaCopias); } catch (e) {}
  if (!carpeta) { carpeta = DriveApp.createFolder((cfg.liga || LIGA_INICIAL) + ' · copias de seguridad'); ponerConfig_('carpetaCopias', carpeta.getId()); }
  const ss = SpreadsheetApp.getActive();
  DriveApp.getFileById(ss.getId()).makeCopy('Copia ' + hoyISO_() + ' · ' + ss.getName(), carpeta);
  const fs = []; const it = carpeta.getFiles(); while (it.hasNext()) fs.push(it.next());
  fs.sort((a, b) => b.getDateCreated() - a.getDateCreated()).slice(8).forEach(f => f.setTrashed(true));
}
/** El día después del fin de temporada: se guarda la que acaba (con sus trofeos) y empieza otra de la misma duración, todos a 1000. */
/** Temporadas fijas por calendario (01-01-2027): ☀️ Verano (1 jul – 31 ago), 🍂 Otoño-invierno (1 sep – 31 ene)
    y 🌸 Primavera (1 feb – 30 jun). Devuelve la que empieza en la fecha dada (si queda muy corta, se junta con la siguiente). */
function siguienteTemporada_(iniISO) {
  const y = +iniISO.slice(0, 4), m = +iniISO.slice(5, 7);
  const tramo = (yy, mm) => mm >= 7 && mm <= 8 ? { nombre: 'Verano ' + yy, fin: yy + '-08-31' }
    : mm >= 9 ? { nombre: 'Otoño-invierno ' + yy + '-' + String(yy + 1).slice(2), fin: (yy + 1) + '-01-31' }
    : mm === 1 ? { nombre: 'Otoño-invierno ' + (yy - 1) + '-' + String(yy).slice(2), fin: yy + '-01-31' }
    : { nombre: 'Primavera ' + yy, fin: yy + '-06-30' };
  let t = tramo(y, m);
  const dias = (new Date(t.fin + 'T12:00:00') - new Date(iniISO + 'T12:00:00')) / 864e5;
  if (dias < 21) { const d = new Date(t.fin + 'T12:00:00'); d.setDate(d.getDate() + 1); t = { ...tramo(d.getFullYear(), d.getMonth() + 1) }; }
  return { nombre: t.nombre, inicio: iniISO, fin: t.fin };
}
/** Los 8 primeros de una temporada (con al menos un partido), calculados igual que en la app. */
function top8_(inicio, fin) {
  const js = leerJugadores_();
  const ps = leerTabla_('Partidos', 6).filter(m => m.estado === 'ok' && !m.amistoso && String(m.fecha).slice(0, 10) >= inicio && String(m.fecha).slice(0, 10) <= fin)
    .sort((x, y) => ms_(x.fecha) - ms_(y.fecha));
  const R = eloS_(ps, Infinity);
  return Object.keys(R).filter(p => js.some(j => j.id === p && j.activo)).sort((a, b) => R[b] - R[a]).slice(0, 8).map(p => ({ id: p, pts: R[p] }));
}
/** El día después del fin de temporada: se guarda la que acaba (con sus trofeos), empieza la siguiente del calendario con todos a 1000
    y, si era una temporada larga, se convoca el Máster de los 8 primeros. */
function cierreTemporada_() {
  const cfg = leerConfig_(), hoy = hoyISO_();
  if (!cfg.fin || !/^\d{4}-\d{2}-\d{2}$/.test(cfg.fin) || hoy <= cfg.fin) return false;
  const vieja = { nombre: cfg.temporada || 'Temporada', inicio: cfg.inicio, fin: cfg.fin };
  const pasadas = listaJSON_(cfg.temporadasPasadas); pasadas.push(vieja);
  const d = new Date(cfg.fin + 'T12:00:00'); d.setDate(d.getDate() + 1);
  const nueva = siguienteTemporada_(Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd'));
  ponerConfig_('temporadasPasadas', JSON.stringify(pasadas));
  ponerConfig_('inicio', nueva.inicio); ponerConfig_('fin', nueva.fin); ponerConfig_('temporada', nueva.nombre);
  const activos = leerJugadores_().filter(j => j.activo).map(j => j.id);
  const larga = (new Date(vieja.fin + 'T12:00:00') - new Date(vieja.inicio + 'T12:00:00')) / 864e5 > 90;
  let top = [];
  if (larga) {
    top = top8_(vieja.inicio, vieja.fin);
    if (top.length >= 4) {
      const ms = listaJSON_(cfg.masters); ms.push({ temporada: vieja.nombre, fin: vieja.fin, jugadores: top, ganador: [] });
      ponerConfig_('masters', JSON.stringify(ms));
      avisar_(top.map(x => x.id), null, '🏆 ¡Estás en el Máster!', 'Has terminado entre los ' + top.length + ' primeros de la ' + vieja.nombre + '. Toca organizar el Máster: mira la app.');
    } else top = [];
  }
  avisar_(activos.filter(p => !top.some(x => x.id === p)), null, '🏆 Fin de ' + vieja.nombre,
    'Se ha cerrado la temporada: el campeón y los trofeos ya están en la vitrina' + (top.length ? ' y los ' + top.length + ' primeros jugarán el Máster' : '') + '. Empieza «' + nueva.nombre + '» y todos volvéis a 1000.');
  return true;
}
/** El administrador apunta quién ganó el Máster (uno o dos, si se jugó por parejas). */
function master_(q, yo) {
  if (!yo.admin) throw new Error('Lo apunta el administrador');
  const ms = listaJSON_(leerConfig_().masters), m = ms[+q.i];
  if (!m) throw new Error('No encuentro ese Máster');
  const g = (Array.isArray(q.ganador) ? q.ganador : []).filter((x, i, l) => m.jugadores.some(j => j.id === x) && l.indexOf(x) === i).slice(0, 2);
  m.ganador = g; ponerConfig_('masters', JSON.stringify(ms));
  if (g.length) avisar_(leerJugadores_().filter(j => j.activo).map(j => j.id), null, '🏆 Campeón del Máster',
    g.map(id => (leerJugadores_().find(j => j.id === id) || {}).n || id).join(' y ') + ' gana el Máster de la ' + m.temporada + '. ¡Enhorabuena!');
}

/* ============ PANEL DEL ADMINISTRADOR ============ */
function nombreValido_(v) {
  const n = String(v || '').trim().replace(/\s+/g, ' ');
  if (n.length < 2 || n.length > 20 || /[<>"&]/.test(n)) throw new Error('Pon un nombre de 2 a 20 letras');
  return n;
}
const fechaISO_ = v => { const f = String(v || ''); if (!/^\d{4}-\d{2}-\d{2}$/.test(f) || isNaN(new Date(f + 'T12:00:00'))) throw new Error('Fecha no válida'); return f; };
function admin_(q, yo) {
  if (!yo.admin) throw new Error('Esto solo lo puede hacer el administrador');
  const js = leerJugadores_(), sh = hoja_('Jugadores');
  const j = q.id ? js.find(x => x.id === q.id) : null;
  if (q.id && !j) throw new Error('No existe ese jugador');
  const hace = { alta: 1, renombrar: 1, activo: 1, pin: 1, admin: 1, temporada: 1, divisiones: 1, sitios: 1 };
  if (!hace[q.que]) throw new Error('No sé hacer eso');
  if (['renombrar', 'activo', 'pin', 'admin'].includes(q.que) && !j) throw new Error('Elige un jugador');
  if (q.que === 'alta') { nuevoJugador_(q, yo); return; }
  if (q.que === 'renombrar') {
    const n = nombreValido_(q.nombre);
    if (js.some(x => x.id !== j.id && x.n.toLowerCase() === n.toLowerCase())) throw new Error('Ya hay alguien con ese nombre');
    sh.getRange(j.fila, 2).setValue(n);
  }
  if (q.que === 'activo') {
    if (!q.activo && j.id === yo.id) throw new Error('No puedes darte de baja a ti mismo');
    sh.getRange(j.fila, 3).setValue(q.activo ? 'SÍ' : 'NO');
  }
  if (q.que === 'pin') sh.getRange(j.fila, 5).setValue('');
  if (q.que === 'admin') {
    if (!q.admin && j.admin && js.filter(x => x.admin).length <= 1) throw new Error('Tiene que quedar al menos un administrador');
    sh.getRange(j.fila, 4).setValue(q.admin ? 'SÍ' : 'NO');
  }
  if (q.que === 'temporada') {
    const nom = textoCorto_(q.nombre, 40), ini = fechaISO_(q.inicio), fin = fechaISO_(q.fin);
    if (nom.length < 2) throw new Error('Ponle nombre a la temporada');
    if (fin <= ini) throw new Error('El fin tiene que ser después del inicio');
    ponerConfig_('temporada', nom); ponerConfig_('inicio', ini); ponerConfig_('fin', fin);
  }
  if (q.que === 'divisiones') {
    const antes = SI_(leerConfig_().divisiones || '');
    ponerConfig_('divisiones', q.on ? 'SÍ' : 'NO');
    ponerConfig_('divSuben', String(Math.max(1, Math.min(5, +q.suben || 2))));
    if (q.on && !antes) ponerConfig_('divInicio', hoyISO_().slice(0, 7));
  }
  if (q.que === 'sitios') {
    const l = (Array.isArray(q.lista) ? q.lista : partirLista_(q.lista)).map(x => textoCorto_(String(x).replace(/[,;]/g, ' '), 40)).filter(Boolean);
    if (!l.length) throw new Error('Pon al menos un sitio');
    ponerConfig_('sitiosFijos', l.filter((x, i) => l.findIndex(y => y.toLowerCase() === x.toLowerCase()) === i).slice(0, 12).join(', '));
  }
  delete MEMO_.js;
}

/* ============ CALENDARIO PARA SUSCRIBIRSE ============
   webcal://…/exec?cal=p1&c=CODIGO  → los partidos de p1;  cal=todos → todos los de la liga. */
function calendario_(pa) {
  const cfg = leerConfig_();
  if (String(pa.c || '').trim() !== String(cfg.codigo).trim()) return ContentService.createTextOutput('Código no válido');
  const quien = String(pa.cal), js = leerJugadores_(), liga = cfg.liga || LIGA_INICIAL;
  const desde = Date.now() - 45 * 864e5;
  const ps = leerTabla_('Proximos', 4).filter(p => p.estado !== 'borrado' && p.cuando && new Date(p.cuando).getTime() > desde
    && (quien === 'todos' || (p.jugadores || []).includes(quien) || (p.parejas || []).some(par => par.includes(quien))));
  const esc = t => String(t || '').replace(/\\/g, '\\\\').replace(/;/g, '\\;').replace(/,/g, '\\,').replace(/\r?\n/g, '\\n');
  const dt = c => String(c).replace(/[-:]/g, '').slice(0, 13) + '00';
  const fin = c => { const d = new Date(c + ':00Z'); d.setUTCMinutes(d.getUTCMinutes() + 90); return d.toISOString().replace(/[-:]/g, '').slice(0, 13) + '00'; };
  const sello = new Date().toISOString().replace(/[-:]/g, '').replace(/\.\d+/, '');
  const nom = id => { const j = js.find(x => x.id === id); return j ? j.n : id; };
  const lin = ['BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//Liga Angelines Padel//ES', 'CALSCALE:GREGORIAN', 'METHOD:PUBLISH',
    'X-WR-CALNAME:' + esc(quien === 'todos' ? liga : 'Pádel · ' + nom(quien)), 'X-WR-TIMEZONE:Europe/Madrid',
    'REFRESH-INTERVAL;VALUE=DURATION:PT1H', 'X-PUBLISHED-TTL:PT1H',
    'BEGIN:VTIMEZONE', 'TZID:Europe/Madrid',
    'BEGIN:DAYLIGHT', 'TZOFFSETFROM:+0100', 'TZOFFSETTO:+0200', 'TZNAME:CEST', 'DTSTART:19700329T020000', 'RRULE:FREQ=YEARLY;BYMONTH=3;BYDAY=-1SU', 'END:DAYLIGHT',
    'BEGIN:STANDARD', 'TZOFFSETFROM:+0200', 'TZOFFSETTO:+0100', 'TZNAME:CET', 'DTSTART:19701025T030000', 'RRULE:FREQ=YEARLY;BYMONTH=10;BYDAY=-1SU', 'END:STANDARD',
    'END:VTIMEZONE'];
  ps.forEach(p => {
    const tit = p.tipo === 'quedada' ? '🍻 ' + (p.titulo || 'Quedada') : p.tipo === 'torneo' ? '🏆 ' + (p.titulo || 'Torneo') : p.tipo === 'reto' ? '⚔️ Reto de pádel' : '🎾 Pádel';
    const quienes = (p.jugadores || []).map(nom).join(', ');
    const desc = (quienes ? 'Van: ' + quienes : '') + (p.parejas ? '\n' + p.parejas[0].map(nom).join(' y ') + ' contra ' + p.parejas[1].map(nom).join(' y ') : '')
      + ((p.espera || []).length ? '\nReservas: ' + p.espera.map(nom).join(', ') : '') + (cfg.url ? '\n' + cfg.url : '');
    lin.push('BEGIN:VEVENT', 'UID:' + p.id + '@angelines-padel', 'DTSTAMP:' + sello,
      'DTSTART;TZID=Europe/Madrid:' + dt(p.cuando), 'DTEND;TZID=Europe/Madrid:' + fin(p.cuando),
      'SUMMARY:' + esc(tit + (p.sitio ? ' · ' + p.sitio : '')), 'DESCRIPTION:' + esc(desc));
    if (p.sitio) lin.push('LOCATION:' + esc(p.sitio));
    if (p.tipo !== 'quedada') lin.push('BEGIN:VALARM', 'ACTION:DISPLAY', 'DESCRIPTION:' + esc(tit), 'TRIGGER:-PT2H', 'END:VALARM');
    lin.push('END:VEVENT');
  });
  lin.push('END:VCALENDAR');
  const plegar = l => { const c = Array.from(l), out = []; for (let i = 0; i < c.length; i += 60) out.push((i ? ' ' : '') + c.slice(i, i + 60).join('')); return out.join('\r\n'); };
  return ContentService.createTextOutput(lin.map(plegar).join('\r\n') + '\r\n').setMimeType(ContentService.MimeType.ICAL);
}


/* ============ JUGADOR DEL PARTIDO ============
   Los cuatro que jugaron votan (durante 7 días) a uno de los otros tres. */
function votarMvp_(q, yo) {
  const { ps, m } = buscarPartido_(q.id);
  if (m.estado !== 'ok' || m.amistoso) throw new Error('En este partido no se vota');
  const cu = cuatro_(m);
  if (!cu.includes(yo.id)) throw new Error('Votan los cuatro que jugaron');
  if (Date.now() - ms_(m.fecha) > 7 * 864e5) throw new Error('Ya pasó la semana para votar');
  const a = String(q.a || '');
  if (!cu.includes(a) || a === yo.id) throw new Error('Vota a uno de los otros tres');
  m.mvp = m.mvp || {}; m.mvp[yo.id] = a;
  guardarPartidos_(ps);
}

/* ============ RESUMEN DEL LUNES ============
   Lunes desde las 10:00 (lo lanza la tarea de cada 15 minutos): aviso a todos con la semana pasada y lo que viene.
   Los puntos se calculan igual que en la app. */
function juegosS_(m) { if (m.pts) return m.pts; let a = 0, b = 0; (m.sets || []).forEach(x => { a += x[0]; b += x[1]; }); return [a, b]; }
function ganadorS_(m) {
  if (m.pts) return m.pts[0] >= m.pts[1] ? 0 : 1;
  let a = 0, b = 0; (m.sets || []).forEach(x => { if (x[0] > x[1]) a++; else if (x[1] > x[0]) b++; });
  if (a !== b) return a > b ? 0 : 1; const g = juegosS_(m); return g[0] >= g[1] ? 0 : 1;
}
function porDelanteS_(m) {
  const acab = x => { const a = Math.max(x[0], x[1]), b = Math.min(x[0], x[1]); return (a === 6 && b <= 4) || (a === 7 && (b === 5 || b === 6)); };
  if (m.pts || !(m.sets || []).length) return null;
  const ac = m.sets.filter(acab), a = ac.filter(x => x[0] > x[1]).length, b = ac.length - a;
  if (a !== b) return a > b ? 0 : 1;
  const u = m.sets[m.sets.length - 1]; if (acab(u) || u[0] === u[1]) return null;
  return u[0] > u[1] ? 0 : 1;
}
function eloS_(ps, hasta) {
  const R = {}, n = {}, fi = k => k < 5 ? 1.6 : k < 10 ? 1.3 : 1;
  ps.filter(m => ms_(m.fecha) < hasta).forEach(m => {
    m.a.concat(m.b).forEach(p => { if (R[p] == null) R[p] = 1000; });
    const ra = (R[m.a[0]] + R[m.a[1]]) / 2, rb = (R[m.b[0]] + R[m.b[1]]) / 2, ea = 1 / (1 + Math.pow(10, (rb - ra) / 400));
    const g = juegosS_(m); let dif = Math.abs(g[0] - g[1]); if (m.pts) dif = dif / 3;
    const emp = (!!m.pts && m.pts[0] === m.pts[1]) || !!m.inacabado, sa = emp ? .5 : (ganadorS_(m) === 0 ? 1 : 0);
    const pd = m.inacabado ? porDelanteS_(m) : null, k = 32 * (1 + Math.min(dif, 8) / 16);
    const base = !m.inacabado ? k * (sa - ea) : pd == null ? 0 : .5 * k * ((pd === 0 ? 1 : 0) - ea);
    const c = {}; m.a.forEach(p => c[p] = Math.round(base * fi(n[p] || 0))); m.b.forEach(p => c[p] = -Math.round(base * fi(n[p] || 0)));
    Object.keys(c).forEach(p => { R[p] += c[p]; if (!m.inacabado) n[p] = (n[p] || 0) + 1; });
  });
  return R;
}
function resumenSemanal_(soloA) {
  const cfg = leerConfig_(), js = leerJugadores_(), nom = id => (js.find(j => j.id === id) || {}).n || id;
  const fin = new Date(hoyISO_() + 'T00:00:00').getTime() - ((+Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'u') - 1) * 864e5), ini = fin - 7 * 864e5;
  const ps = leerTabla_('Partidos', 6).filter(m => m.estado === 'ok' && !m.amistoso && String(m.fecha).slice(0, 10) >= String(cfg.inicio) && String(m.fecha).slice(0, 10) <= String(cfg.fin))
    .sort((x, y) => ms_(x.fecha) - ms_(y.fecha));
  const sem = ps.filter(m => ms_(m.fecha) >= ini && ms_(m.fecha) < fin);
  const R0 = eloS_(ps, ini), R1 = eloS_(ps, fin), partes = [];
  if (sem.length) {
    const jug = {}; sem.forEach(m => cuatro_(m).forEach(p => { if (!/^inv/.test(p)) jug[p] = 1; }));
    const sube = Object.keys(jug).map(p => [p, (R1[p] || 1000) - (R0[p] == null ? 1000 : R0[p])]).sort((a, b) => b[1] - a[1])[0];
    const lider = Object.keys(R1).filter(p => js.some(j => j.id === p)).sort((a, b) => R1[b] - R1[a])[0];
    partes.push(`${sem.length} partido${sem.length === 1 ? '' : 's'} la semana pasada.`);
    if (sube && sube[1] > 0) partes.push(`📈 El que más sube: ${nom(sube[0])} (+${sube[1]}).`);
    if (lider) partes.push(`👑 Líder: ${nom(lider)} (${R1[lider]}).`);
  } else partes.push('La semana pasada no hubo partidos.');
  const prox = leerTabla_('Proximos', 4).filter(p => p.estado !== 'borrado' && p.estado !== 'jugado' && ms_(p.cuando) >= Date.now() && ms_(p.cuando) < fin + 7 * 864e5);
  if (prox.length) {
    const huecos = prox.filter(p => p.tipo === 'partido' && (p.jugadores || []).length < 4).length;
    partes.push(`Esta semana: ${prox.length} convocatoria${prox.length === 1 ? '' : 's'}${huecos ? ` (a ${huecos} le${huecos === 1 ? '' : 's'} faltan jugadores)` : ''}.`);
  } else partes.push('Esta semana aún no hay nada organizado. ¿Quién se anima? 🎾');
  const texto = partes.join(' ');
  avisar_(soloA ? [soloA] : js.filter(j => j.activo).map(j => j.id), 'resumen', '📬 El resumen del lunes', texto);
  return texto;
}
