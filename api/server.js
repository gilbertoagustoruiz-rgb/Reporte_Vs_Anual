/* API del Reporte Vs Anual.
 * Guarda las ventas (ya agregadas por cadena/tienda/marca/año/mes/semana) en PostgreSQL,
 * en el esquema "reporte_vs_anual", para que todas las personas vean el mismo reporte.
 *
 * Variables de entorno:
 *   DATABASE_URL     Cadena de conexión de PostgreSQL (obligatoria)
 *   SESSION_SECRET   Clave para firmar las sesiones (obligatoria)
 *   ADMIN_DNI        DNI del primer administrador (se crea al iniciar si no existe)
 *   ADMIN_PASSWORD   Contraseña inicial de ese administrador (mín. 8 caracteres)
 *   ADMIN_NOMBRE     Nombre del administrador (opcional)
 *   ALLOWED_ORIGINS  Orígenes permitidos para CORS, separados por coma
 */
'use strict';

const express = require('express');
const compression = require('compression');
const cors = require('cors');
const crypto = require('crypto');
const { Pool } = require('pg');
const nodemailer = require('nodemailer');

const PORT = process.env.PORT || 3000;
const SCHEMA = 'reporte_vs_anual';
const SECRET = process.env.SESSION_SECRET;
if (!process.env.DATABASE_URL) { console.error('Falta DATABASE_URL'); process.exit(1); }
if (!SECRET || SECRET.length < 16) { console.error('Falta SESSION_SECRET (mínimo 16 caracteres)'); process.exit(1); }

const isLocalDb = /localhost|127\.0\.0\.1|\.internal|^postgres(ql)?:\/\/[^@]+@dpg-[^.]+(\/|:|$)/.test(process.env.DATABASE_URL);
const pool = new Pool({
  connectionString: process.env.DATABASE_URL,
  ssl: isLocalDb ? false : { rejectUnauthorized: false },
  max: 5,
});

// ---------------------------------------------------------------- esquema
async function migrate() {
  await pool.query(`
    CREATE SCHEMA IF NOT EXISTS ${SCHEMA};
    CREATE TABLE IF NOT EXISTS ${SCHEMA}.usuarios (
      dni         text PRIMARY KEY,
      nombre      text NOT NULL,
      hash        text NOT NULL,
      es_admin    boolean NOT NULL DEFAULT false,
      creado_en   timestamptz NOT NULL DEFAULT now()
    );
    CREATE TABLE IF NOT EXISTS ${SCHEMA}.cargas (
      id          bigserial PRIMARY KEY,
      usuario_dni text,
      usuario     text,
      archivos    text[] NOT NULL,
      anios       int[] NOT NULL,
      filas       int NOT NULL,
      total       numeric(16,2) NOT NULL,
      creado_en   timestamptz NOT NULL DEFAULT now()
    );
    CREATE TABLE IF NOT EXISTS ${SCHEMA}.anios (
      anio        int PRIMARY KEY,
      max_mes     int NOT NULL,
      max_dia     int,
      carga_id    bigint REFERENCES ${SCHEMA}.cargas(id) ON DELETE SET NULL,
      actualizado timestamptz NOT NULL DEFAULT now()
    );
    CREATE TABLE IF NOT EXISTS ${SCHEMA}.ventas (
      anio      int NOT NULL,
      mes       smallint NOT NULL,
      semana    smallint NOT NULL DEFAULT 0,
      cadena    text NOT NULL,
      tienda    text NOT NULL,
      marca     text NOT NULL DEFAULT '',
      venta     numeric(16,2) NOT NULL,
      unidades  numeric(16,2) NOT NULL DEFAULT 0
    );
    CREATE INDEX IF NOT EXISTS ventas_anio_idx ON ${SCHEMA}.ventas (anio);
    -- Cobertura: 1 = coberturado, 0 = no coberturado, NULL = el archivo no traía el dato.
    ALTER TABLE ${SCHEMA}.ventas ADD COLUMN IF NOT EXISTS cobertura smallint;
    -- Detalle diario por cadena/marca/cobertura para la vista "Comparativa" (segmentadores Mes/Semana/Día).
    CREATE TABLE IF NOT EXISTS ${SCHEMA}.ventas_dia (
      anio      int NOT NULL,
      mes       smallint NOT NULL,
      semana    smallint NOT NULL DEFAULT 0,
      dia       smallint NOT NULL DEFAULT 0,
      cadena    text NOT NULL,
      marca     text NOT NULL DEFAULT '',
      cobertura smallint,
      venta     numeric(16,2) NOT NULL,
      unidades  numeric(16,2) NOT NULL DEFAULT 0
    );
    CREATE INDEX IF NOT EXISTS ventas_dia_anio_idx ON ${SCHEMA}.ventas_dia (anio);
    -- Detalle diario por tienda y coordinador, para la comparativa por tienda y por coordinador (se calcula en el servidor).
    CREATE TABLE IF NOT EXISTS ${SCHEMA}.ventas_tienda_dia (
      anio        int NOT NULL,
      mes         smallint NOT NULL,
      semana      smallint NOT NULL DEFAULT 0,
      dia         smallint NOT NULL DEFAULT 0,
      cadena      text NOT NULL,
      tienda      text NOT NULL,
      coordinador text NOT NULL DEFAULT '',
      marca       text NOT NULL DEFAULT '',
      cobertura   smallint,
      venta       numeric(16,2) NOT NULL,
      unidades    numeric(16,2) NOT NULL DEFAULT 0
    );
    CREATE INDEX IF NOT EXISTS ventas_tienda_dia_anio_mes_idx ON ${SCHEMA}.ventas_tienda_dia (anio, mes);
    -- Nombres unificados en mayúsculas (los archivos traían "Tottus" y "TOTTUS", etc.).
    UPDATE ${SCHEMA}.ventas SET cadena = upper(cadena), tienda = upper(tienda), marca = upper(marca)
      WHERE cadena <> upper(cadena) OR tienda <> upper(tienda) OR marca <> upper(marca);
    UPDATE ${SCHEMA}.ventas_dia SET cadena = upper(cadena), marca = upper(marca)
      WHERE cadena <> upper(cadena) OR marca <> upper(marca);
  `);
  const existed = await pool.query(`SELECT to_regclass('${SCHEMA}.reemplazos') IS NOT NULL AS ok`);
  await pool.query(`CREATE TABLE IF NOT EXISTS ${SCHEMA}.reemplazos (
      tipo      text NOT NULL,
      original  text NOT NULL,
      nuevo     text NOT NULL,
      creado_en timestamptz NOT NULL DEFAULT now(),
      PRIMARY KEY (tipo, original)
    )`);
  if (!existed.rows[0].ok) {
    await pool.query(`INSERT INTO ${SCHEMA}.reemplazos (tipo, original, nuevo) VALUES ('coordinador', 'DIEGO AMIAS', 'HERLES CORNELIO') ON CONFLICT DO NOTHING`);
  }
  await pool.query(`
    CREATE TABLE IF NOT EXISTS ${SCHEMA}.perfiles (
      id              serial PRIMARY KEY,
      nombre          text NOT NULL UNIQUE,
      ver_todo        boolean NOT NULL DEFAULT false,
      subir           boolean NOT NULL DEFAULT false,
      eliminar        boolean NOT NULL DEFAULT false,
      gestionar_coord boolean NOT NULL DEFAULT false,
      descargar       boolean NOT NULL DEFAULT false,
      admin_usuarios  boolean NOT NULL DEFAULT false,
      sistema         boolean NOT NULL DEFAULT false,
      creado_en       timestamptz NOT NULL DEFAULT now()
    );
    ALTER TABLE ${SCHEMA}.usuarios ADD COLUMN IF NOT EXISTS perfil_id int REFERENCES ${SCHEMA}.perfiles(id);
    ALTER TABLE ${SCHEMA}.usuarios ADD COLUMN IF NOT EXISTS coordinador text NOT NULL DEFAULT '';
    CREATE INDEX IF NOT EXISTS ventas_tienda_dia_coord_idx ON ${SCHEMA}.ventas_tienda_dia (coordinador);
  `);
  // Perfiles iniciales (solo se crean si no existen; luego se editan desde la app).
  const seed = [
    ['Administrador', true, true, true, true, true, true, true],
    ['Analista', true, true, true, true, true, false, false],
    ['Coordinador', false, false, false, false, true, false, false],
    ['Gerencia', true, false, false, false, true, false, false],
  ];
  for (const [nombre, verTodo, subir, eliminar, coord, descargar, adminU, sistema] of seed) {
    await pool.query(`INSERT INTO ${SCHEMA}.perfiles (nombre, ver_todo, subir, eliminar, gestionar_coord, descargar, admin_usuarios, sistema)
      VALUES ($1, $2, $3, $4, $5, $6, $7, $8) ON CONFLICT (nombre) DO NOTHING`, [nombre, verTodo, subir, eliminar, coord, descargar, adminU, sistema]);
  }
  await pool.query(`
    CREATE TABLE IF NOT EXISTS ${SCHEMA}.usuario_accesos (
      dni   text NOT NULL REFERENCES ${SCHEMA}.usuarios(dni) ON DELETE CASCADE,
      tipo  text NOT NULL CHECK (tipo IN ('coordinador', 'cadena', 'tienda')),
      valor text NOT NULL,
      PRIMARY KEY (dni, tipo, valor)
    );
    INSERT INTO ${SCHEMA}.usuario_accesos (dni, tipo, valor)
      SELECT dni, 'coordinador', coordinador FROM ${SCHEMA}.usuarios WHERE coordinador <> '' ON CONFLICT DO NOTHING;
    UPDATE ${SCHEMA}.usuarios SET coordinador = '' WHERE coordinador <> '';
  `);
  // Ventas registradas en el APK por las promotoras (se cruzan contra la venta real de la base).
  await pool.query(`CREATE TABLE IF NOT EXISTS ${SCHEMA}.apk_ventas (
    fecha date NOT NULL, anio int NOT NULL, mes smallint NOT NULL, semana smallint NOT NULL, dia smallint NOT NULL,
    coordinador text NOT NULL DEFAULT '', cadena text NOT NULL, tienda text NOT NULL, marca text NOT NULL DEFAULT '',
    venta numeric(16,2) NOT NULL DEFAULT 0, unidades numeric(14,2) NOT NULL DEFAULT 0)`);
  await pool.query(`CREATE INDEX IF NOT EXISTS apk_ventas_am ON ${SCHEMA}.apk_ventas (anio, mes)`);
  await pool.query(`CREATE TABLE IF NOT EXISTS ${SCHEMA}.apk_cargas (id serial PRIMARY KEY, usuario text, archivo text, desde date, hasta date,
    filas int, total numeric(18,2), creado_en timestamptz NOT NULL DEFAULT now())`);
  // Ajustes simples (clave → valor), por ejemplo los destinatarios del correo de análisis.
  await pool.query(`CREATE TABLE IF NOT EXISTS ${SCHEMA}.ajustes (clave text PRIMARY KEY, valor jsonb NOT NULL, actualizado timestamptz NOT NULL DEFAULT now())`);
  // Usuarios que existían antes de los perfiles: administradores → Administrador; el resto → Gerencia.
  await pool.query(`UPDATE ${SCHEMA}.usuarios u SET perfil_id = (SELECT id FROM ${SCHEMA}.perfiles WHERE nombre = CASE WHEN u.es_admin THEN 'Administrador' ELSE 'Gerencia' END) WHERE perfil_id IS NULL`);
  const { ADMIN_DNI, ADMIN_PASSWORD, ADMIN_NOMBRE } = process.env;
  if (ADMIN_DNI && ADMIN_PASSWORD) {
    if (ADMIN_PASSWORD.length < 8) console.warn('ADMIN_PASSWORD debe tener al menos 8 caracteres: no se creó el administrador.');
    else {
      const r = await pool.query(`INSERT INTO ${SCHEMA}.usuarios (dni, nombre, hash, es_admin, perfil_id) VALUES ($1, $2, $3, true, (SELECT id FROM ${SCHEMA}.perfiles WHERE nombre = 'Administrador')) ON CONFLICT (dni) DO NOTHING`,
        [ADMIN_DNI.trim(), (ADMIN_NOMBRE || 'Administrador').trim(), hashPassword(ADMIN_PASSWORD)]);
      if (r.rowCount) console.log('Administrador inicial creado:', ADMIN_DNI);
    }
  }
}

// ---------------------------------------------------------------- textos
const clean = (v, n = 200) => String(v ?? '').replace(/\s+/g, ' ').trim().toUpperCase().slice(0, n);
async function coordMap(client = pool) {
  const r = await client.query(`SELECT original, nuevo FROM ${SCHEMA}.reemplazos WHERE tipo = 'coordinador'`);
  return new Map(r.rows.map((x) => [x.original, x.nuevo]));
}
async function chainMap(client = pool) {
  const r = await client.query(`SELECT original, nuevo FROM ${SCHEMA}.reemplazos WHERE tipo = 'cadena'`);
  return new Map(r.rows.map((x) => [x.original, x.nuevo]));
}

// ---------------------------------------------------------------- contraseñas y sesiones
function hashPassword(pw) {
  const salt = crypto.randomBytes(16);
  const hash = crypto.scryptSync(pw, salt, 64);
  return salt.toString('hex') + ':' + hash.toString('hex');
}
function checkPassword(pw, stored) {
  const [s, h] = String(stored).split(':');
  if (!s || !h) return false;
  const calc = crypto.scryptSync(pw, Buffer.from(s, 'hex'), 64);
  const exp = Buffer.from(h, 'hex');
  return exp.length === calc.length && crypto.timingSafeEqual(exp, calc);
}
const b64 = (s) => Buffer.from(s).toString('base64url');
const PERMS = ['ver_todo', 'subir', 'eliminar', 'gestionar_coord', 'descargar', 'admin_usuarios'];
const USER_SQL = `SELECT u.dni, u.nombre, u.hash, u.coordinador, p.id AS perfil_id, p.nombre AS perfil, ${PERMS.map((k) => `coalesce(p.${k}, false) AS ${k}`).join(', ')}
  FROM ${SCHEMA}.usuarios u LEFT JOIN ${SCHEMA}.perfiles p ON p.id = u.perfil_id WHERE u.dni = $1`;
const publicUser = (u, accesos = []) => ({ dni: u.dni, nombre: u.nombre, perfil: u.perfil || 'Sin perfil', perfil_id: u.perfil_id, perms: Object.fromEntries(PERMS.map((k) => [k, !!u[k]])), admin: !!u.admin_usuarios, accesos });
const ACC_TIPOS = ['coordinador', 'cadena', 'tienda'];
async function accesosOf(dni) {
  const r = await pool.query(`SELECT tipo, valor FROM ${SCHEMA}.usuario_accesos WHERE dni = $1 ORDER BY tipo, valor`, [dni]);
  return r.rows;
}
// Normaliza la lista que llega del formulario: tipo válido y valor en mayúsculas ("CADENA|TIENDA" para tiendas).
function cleanAccesos(list) {
  const out = new Map();
  for (const a of Array.isArray(list) ? list : []) {
    const tipo = String(a?.tipo || ''); if (!ACC_TIPOS.includes(tipo)) continue;
    let valor = tipo === 'tienda' ? String(a?.valor || '').split('|').map((x) => clean(x)).join('|') : clean(a?.valor, 200);
    if (!valor || (tipo === 'tienda' && !/^[^|]+\|[^|]+$/.test(valor))) continue;
    out.set(tipo + '\u0001' + valor, { tipo, valor });
  }
  return [...out.values()].slice(0, 200);
}
async function saveAccesos(client, dni, accesos) {
  await client.query(`DELETE FROM ${SCHEMA}.usuario_accesos WHERE dni = $1`, [dni]);
  if (accesos.length) await client.query(`INSERT INTO ${SCHEMA}.usuario_accesos (dni, tipo, valor) SELECT $1, * FROM unnest($2::text[], $3::text[])`, [dni, accesos.map((a) => a.tipo), accesos.map((a) => a.valor)]);
}
function signToken(user) {
  const payload = b64(JSON.stringify({ dni: user.dni, exp: Date.now() + 7 * 864e5 }));
  const sig = crypto.createHmac('sha256', SECRET).update(payload).digest('base64url');
  return payload + '.' + sig;
}
function readToken(tok) {
  const [payload, sig] = String(tok || '').split('.');
  if (!payload || !sig) return null;
  const exp = crypto.createHmac('sha256', SECRET).update(payload).digest('base64url');
  if (sig.length !== exp.length || !crypto.timingSafeEqual(Buffer.from(sig), Buffer.from(exp))) return null;
  try {
    const p = JSON.parse(Buffer.from(payload, 'base64url').toString());
    return p.exp > Date.now() ? p : null;
  } catch { return null; }
}
async function auth(req, res, next) {
  const p = readToken((req.headers.authorization || '').replace(/^Bearer\s+/i, ''));
  if (!p) return res.status(401).json({ error: 'Inicia sesión para continuar.' });
  // El perfil y los permisos se leen en cada pedido: un cambio de perfil rige de inmediato.
  const r = await pool.query(USER_SQL, [p.dni]);
  if (!r.rowCount) return res.status(401).json({ error: 'Tu usuario ya no existe.' });
  req.user = publicUser(r.rows[0], await accesosOf(p.dni));
  next();
}
const can = (perm, msg) => (req, res, next) => (req.user?.perms[perm] ? next() : res.status(403).json({ error: msg || 'Tu perfil no tiene permiso para hacer esto.' }));
const adminOnly = can('admin_usuarios', 'Solo un administrador puede gestionar usuarios y perfiles.');
// Alcance de datos: perfiles sin "ver todo" solo ven las tiendas del coordinador asignado.
// "elegido" (opcional, "tipo:valor"): mirar solo uno de los accesos del usuario. Si no es suyo, se ignora.
function scopeOf(u, elegido) {
  if (u.perms.ver_todo) return null;
  let acc = u.accesos;
  if (elegido) {
    const i = String(elegido).indexOf(':');
    const tipo = String(elegido).slice(0, i), valor = String(elegido).slice(i + 1);
    const uno = acc.filter((a) => a.tipo === tipo && a.valor === valor);
    if (uno.length) acc = uno;
  }
  const pick = (t) => acc.filter((a) => a.tipo === t).map((a) => a.valor);
  return { coords: pick('coordinador'), cadenas: pick('cadena'), tiendas: pick('tienda') };
}
// Condición SQL del alcance. "conCoord": la tabla tiene columna coordinador (ventas_tienda_dia);
// si no la tiene (ventas), las tiendas del coordinador se buscan año por año en ventas_tienda_dia.
function scopeSql(scope, params, conCoord, alias = '') {
  const a = alias ? alias + '.' : '';
  params.push(scope.coords, scope.cadenas, scope.tiendas);
  const [pc, pk, pt] = [params.length - 2, params.length - 1, params.length];
  const byCoord = conCoord
    ? `${a}coordinador = ANY($${pc}::text[])`
    : `(${a}anio, ${a}cadena, ${a}tienda) IN (SELECT DISTINCT anio, cadena, tienda FROM ${SCHEMA}.ventas_tienda_dia WHERE coordinador = ANY($${pc}::text[]))`;
  return `(${byCoord} OR ${a}cadena = ANY($${pk}::text[]) OR (${a}cadena || '|' || ${a}tienda) = ANY($${pt}::text[]))`;
}

// Límite simple de intentos de inicio de sesión por IP.
const attempts = new Map();
function loginLimiter(req, res, next) {
  const ip = req.ip, now = Date.now();
  const a = (attempts.get(ip) || []).filter((t) => now - t < 10 * 60e3);
  if (a.length >= 10) return res.status(429).json({ error: 'Demasiados intentos. Espera unos minutos.' });
  a.push(now); attempts.set(ip, a);
  next();
}

// ---------------------------------------------------------------- app
const app = express();
app.set('trust proxy', 1);
const origins = (process.env.ALLOWED_ORIGINS || 'https://reporte-vs-anual.onrender.com,http://localhost:8765,http://localhost:8000').split(',').map((s) => s.trim()).filter(Boolean);
app.use(cors({ origin: (o, cb) => cb(null, !o || origins.includes(o)), methods: ['GET', 'POST', 'DELETE'], allowedHeaders: ['Content-Type', 'Authorization'] }));
app.use(compression());
app.use(express.json({ limit: '60mb' }));
const wrap = (fn) => (req, res, next) => fn(req, res, next).catch(next);

app.get('/api/health', wrap(async (req, res) => { await pool.query('SELECT 1'); res.json({ ok: true }); }));

// Datos para el reporte (requiere sesión; un coordinador solo recibe las tiendas que le corresponden).
app.get('/api/data', wrap(auth), wrap(async (req, res) => {
  const scope = scopeOf(req.user, req.query.acc);
  const [ventas, anios, cargas] = await Promise.all([
    scope == null
      ? pool.query(`SELECT cadena, tienda, marca, anio, mes, semana, venta::float8 AS v, unidades::float8 AS u, cobertura FROM ${SCHEMA}.ventas`)
      : (() => { const ps = []; const cond = scopeSql(scope, ps, false, 'v');
          return pool.query(`SELECT v.cadena, v.tienda, v.marca, v.anio, v.mes, v.semana, v.venta::float8 AS v, v.unidades::float8 AS u, v.cobertura
          FROM ${SCHEMA}.ventas v WHERE ${cond}`, ps); })(),
    pool.query(`SELECT a.anio, a.max_mes, a.max_dia, a.actualizado, c.usuario, c.archivos,
                       (SELECT count(*) FROM ${SCHEMA}.ventas v WHERE v.anio = a.anio)::int AS filas,
                       (SELECT coalesce(sum(venta), 0)::float8 FROM ${SCHEMA}.ventas v WHERE v.anio = a.anio) AS total,
                       (SELECT coalesce(sum(venta), 0)::float8 FROM ${SCHEMA}.ventas v WHERE v.anio = a.anio AND v.cobertura = 1) AS cubierto,
                       (SELECT count(*) > 0 FROM ${SCHEMA}.ventas v WHERE v.anio = a.anio AND v.cobertura IS NOT NULL) AS con_cobertura
                FROM ${SCHEMA}.anios a LEFT JOIN ${SCHEMA}.cargas c ON c.id = a.carga_id ORDER BY a.anio`),
    pool.query(`SELECT id, usuario, archivos, anios, filas, total::float8 AS total, creado_en FROM ${SCHEMA}.cargas ORDER BY id DESC LIMIT 20`),
  ]);
  // Mes de corte por FECHA (no por semana): del día 1 al día de corte en cada año que tiene detalle diario.
  // Así noviembre 2025 se compara del 1 al 22, igual que noviembre 2026, aunque su semana 47 termine el 23.
  const corte = await pool.query(`SELECT anio, mes, dia FROM ${SCHEMA}.ventas_tienda_dia ORDER BY anio DESC, mes DESC, dia DESC LIMIT 1`);
  let mtd = null;
  if (corte.rows.length) {
    const { mes, dia } = corte.rows[0];
    const ps = [mes, dia];
    const cond = scope == null ? 'true' : scopeSql(scope, ps, true);
    const [m, ys] = await Promise.all([
      pool.query(`SELECT cadena, tienda, marca, anio, cobertura, sum(venta)::float8 AS v, sum(unidades)::float8 AS u
        FROM ${SCHEMA}.ventas_tienda_dia WHERE mes = $1 AND dia <= $2 AND ${cond} GROUP BY cadena, tienda, marca, anio, cobertura`, ps),
      pool.query(`SELECT DISTINCT anio FROM ${SCHEMA}.ventas_tienda_dia`),
    ]);
    mtd = { mes, dia, anios: ys.rows.map((x) => x.anio), rows: m.rows };
  }
  // Formato compacto: diccionarios de textos + filas con índices.
  const dict = { cadenas: [], tiendas: [], marcas: [] };
  const idx = { cadenas: new Map(), tiendas: new Map(), marcas: new Map() };
  const id = (k, v) => { let i = idx[k].get(v); if (i == null) { i = dict[k].length; dict[k].push(v); idx[k].set(v, i); } return i; };
  const rows = ventas.rows.map((r) => [id('cadenas', r.cadena), id('tiendas', r.tienda), id('marcas', r.marca), r.anio, r.mes, r.semana, r.v, r.u, r.cobertura]);
  if (mtd) mtd.rows = mtd.rows.map((r) => [id('cadenas', r.cadena), id('tiendas', r.tienda), id('marcas', r.marca), r.anio, r.cobertura, r.v, r.u]);
  res.set('Cache-Control', 'no-store');
  // Quien no ve todo no recibe totales ni el historial de cargas de la base completa.
  const aniosOut = scope == null ? anios.rows : anios.rows.map((a) => ({ anio: a.anio, max_mes: a.max_mes, max_dia: a.max_dia, actualizado: a.actualizado }));
  res.json({ anios: aniosOut, cargas: scope == null ? cargas.rows : [], dict, rows, mtd, alcance: scope == null ? null : req.user.accesos });
}));

// Detalle diario para la Comparativa y el Resumen (con el mismo alcance que /api/data).
app.get('/api/dias', wrap(auth), wrap(async (req, res) => {
  const scope = scopeOf(req.user, req.query.acc);
  const r = scope == null
    ? await pool.query(`SELECT cadena, marca, cobertura, anio, mes, semana, dia, venta::float8 AS v, unidades::float8 AS u FROM ${SCHEMA}.ventas_dia`)
    : await (async () => { const ps = []; const cond = scopeSql(scope, ps, true);
        return pool.query(`SELECT cadena, marca, cobertura, anio, mes, semana, dia, sum(venta)::float8 AS v, sum(unidades)::float8 AS u
        FROM ${SCHEMA}.ventas_tienda_dia WHERE ${cond} GROUP BY cadena, marca, cobertura, anio, mes, semana, dia`, ps); })();
  const dict = { cadenas: [], marcas: [] };
  const idx = { cadenas: new Map(), marcas: new Map() };
  const id = (k, v) => { let i = idx[k].get(v); if (i == null) { i = dict[k].length; dict[k].push(v); idx[k].set(v, i); } return i; };
  const rows = r.rows.map((x) => [id('cadenas', x.cadena), id('marcas', x.marca), x.cobertura, x.anio, x.mes, x.semana, x.dia, x.v, x.u]);
  res.set('Cache-Control', 'no-store');
  res.json({ dict, rows });
}));

// Un mes completo para descargar: detalle diario por tienda, coordinador y marca, de todos los años (mismo alcance que /api/data).
app.get('/api/mes', wrap(auth), wrap(async (req, res) => {
  const mes = Number(req.query.mes);
  if (!Number.isInteger(mes) || mes < 1 || mes > 12) return res.status(400).json({ error: 'Mes no válido.' });
  const params = [mes];
  const where = ['mes = $1'];
  const cob = String(req.query.cob || 'all');
  if (cob === 'si') where.push('cobertura = 1'); else if (cob === 'no') where.push('cobertura = 0'); else if (cob === 'sd') where.push('cobertura IS NULL');
  if (req.query.cadena) { params.push(clean(String(req.query.cadena))); where.push('cadena = $' + params.length); }
  if (req.query.desde) { params.push(Number(req.query.desde) || 0); where.push('anio >= $' + params.length); }
  const scope = scopeOf(req.user, req.query.acc);
  if (scope != null) where.push(scopeSql(scope, params, true));
  const r = await pool.query(`SELECT anio, semana, dia, cadena, tienda, coordinador, marca, cobertura, sum(venta)::float8 AS v, sum(unidades)::float8 AS u
    FROM ${SCHEMA}.ventas_tienda_dia WHERE ${where.join(' AND ')}
    GROUP BY anio, semana, dia, cadena, tienda, coordinador, marca, cobertura ORDER BY anio, dia, cadena, tienda, marca`, params);
  const dict = { cadenas: [], tiendas: [], coords: [], marcas: [] };
  const idx = { cadenas: new Map(), tiendas: new Map(), coords: new Map(), marcas: new Map() };
  const id = (k, v) => { let i = idx[k].get(v); if (i == null) { i = dict[k].length; dict[k].push(v); idx[k].set(v, i); } return i; };
  const rows = r.rows.map((x) => [x.anio, x.semana, x.dia, id('cadenas', x.cadena), id('tiendas', x.tienda), id('coords', x.coordinador), id('marcas', x.marca), x.cobertura, x.v, x.u]);
  res.set('Cache-Control', 'no-store');
  res.json({ mes, dict, rows });
}));

// Comparativa por tienda o por coordinador (se agrega en el servidor por volumen).
app.post('/api/comparativa', wrap(auth), wrap(async (req, res) => {
  const b = req.body || {};
  const ints = (a) => (Array.isArray(a) ? a.map(Number).filter(Number.isFinite) : []);
  const anios = ints(b.anios).slice(0, 6);
  if (!anios.length) return res.status(400).json({ error: 'Faltan los años.' });
  const where = ['anio = ANY($1::int[])'];
  const params = [anios];
  const add = (sql, v) => { params.push(v); where.push(sql.replace('$?', '$' + params.length)); };
  if (ints(b.meses).length) add('mes = ANY($?::smallint[])', ints(b.meses));
  if (ints(b.semanas).length) add('semana = ANY($?::smallint[])', ints(b.semanas));
  if (ints(b.dias).length) add('dia = ANY($?::smallint[])', ints(b.dias));
  if (b.cob === 'si') where.push('cobertura = 1'); else if (b.cob === 'no') where.push('cobertura = 0'); else if (b.cob === 'sd') where.push('cobertura IS NULL');
  if (Array.isArray(b.marcas)) add('marca = ANY($?::text[])', b.marcas.map((m) => clean(m, 120)));
  if (b.cadena) add('cadena = $?', clean(b.cadena));
  const scope = scopeOf(req.user, b.acc);
  if (scope != null) where.push(scopeSql(scope, params, true));
  const dims = b.por === 'coordinador' ? ['coordinador'] : ['cadena', 'tienda'];
  const coordCol = b.por === 'coordinador' ? '' : `, (array_agg(coordinador ORDER BY mes DESC, dia DESC) FILTER (WHERE coordinador <> ''))[1] AS coordinador`;
  const r = await pool.query(
    `SELECT ${dims.join(', ')}${coordCol}, anio, semana, sum(venta)::float8 AS v, sum(unidades)::float8 AS u
     FROM ${SCHEMA}.ventas_tienda_dia WHERE ${where.join(' AND ')}
     GROUP BY ${dims.join(', ')}, anio, semana`, params);
  const cnt = await pool.query(`SELECT count(*)::int AS n FROM ${SCHEMA}.ventas_tienda_dia WHERE anio = ANY($1::int[])`, [anios]);
  res.json({ rows: r.rows, disponible: cnt.rows[0].n > 0 });
}));

app.get('/api/coordinadores', wrap(auth), wrap(async (req, res) => {
  const scope = scopeOf(req.user, req.query.acc);
  const ps = [];
  const cond = scope == null ? 'true' : scopeSql(scope, ps, true);
  const r = await pool.query(`SELECT coordinador, count(DISTINCT tienda)::int AS tiendas, round(sum(venta))::float8 AS venta FROM ${SCHEMA}.ventas_tienda_dia
    WHERE coordinador <> '' AND ${cond} GROUP BY coordinador ORDER BY coordinador`, ps);
  const rep = scope == null ? await pool.query(`SELECT original, nuevo FROM ${SCHEMA}.reemplazos WHERE tipo = 'coordinador' ORDER BY original`) : { rows: [] };
  // Coordinador actual de cada tienda (el del año más reciente con detalle por tienda).
  const ps2 = [];
  const cond2 = scope == null ? 'true' : scopeSql(scope, ps2, true);
  const t = await pool.query(`SELECT cadena, tienda, (array_agg(coordinador ORDER BY mes DESC, dia DESC))[1] AS coordinador FROM ${SCHEMA}.ventas_tienda_dia
    WHERE coordinador <> '' AND anio = (SELECT max(anio) FROM ${SCHEMA}.ventas_tienda_dia) AND ${cond2} GROUP BY cadena, tienda`, ps2);
  let cadenas = [], repCad = [];
  if (scope == null) {
    cadenas = (await pool.query(`SELECT cadena, count(DISTINCT tienda)::int AS tiendas, round(sum(venta))::float8 AS venta FROM ${SCHEMA}.ventas GROUP BY cadena ORDER BY cadena`)).rows;
    repCad = (await pool.query(`SELECT original, nuevo FROM ${SCHEMA}.reemplazos WHERE tipo = 'cadena' ORDER BY original`)).rows;
  }
  res.json({ coordinadores: r.rows, reemplazos: rep.rows, tiendas: t.rows, cadenas, reemplazosCadena: repCad });
}));

// Reemplazar el nombre de un coordinador o de una cadena: se aplica a lo ya guardado y a las próximas cargas.
const REPL_TIPOS = ['coordinador', 'cadena'];
app.post('/api/reemplazos', wrap(auth), can('gestionar_coord'), wrap(async (req, res) => {
  const tipo = REPL_TIPOS.includes(req.body?.tipo) ? req.body.tipo : 'coordinador';
  const original = clean(req.body?.original, 120), nuevo = clean(req.body?.nuevo, 120);
  if (!original || !nuevo) return res.status(400).json({ error: 'Escribe el nombre actual y el nuevo.' });
  if (original === nuevo) return res.status(400).json({ error: 'El nombre nuevo es igual al actual.' });
  const client = await pool.connect();
  try {
    await client.query('BEGIN');
    await client.query(`INSERT INTO ${SCHEMA}.reemplazos (tipo, original, nuevo) VALUES ($1, $2, $3) ON CONFLICT (tipo, original) DO UPDATE SET nuevo = EXCLUDED.nuevo`, [tipo, original, nuevo]);
    // Si algún reemplazo apuntaba al nombre original, ahora apunta al nuevo (evita cadenas A→B→C).
    await client.query(`UPDATE ${SCHEMA}.reemplazos SET nuevo = $3 WHERE tipo = $1 AND nuevo = $2`, [tipo, original, nuevo]);
    let filas = 0;
    if (tipo === 'coordinador') {
      filas += (await client.query(`UPDATE ${SCHEMA}.ventas_tienda_dia SET coordinador = $2 WHERE coordinador = $1`, [original, nuevo])).rowCount;
      filas += (await client.query(`UPDATE ${SCHEMA}.apk_ventas SET coordinador = $2 WHERE coordinador = $1`, [original, nuevo])).rowCount;
      await client.query(`INSERT INTO ${SCHEMA}.usuario_accesos (dni, tipo, valor) SELECT dni, tipo, $2 FROM ${SCHEMA}.usuario_accesos WHERE tipo = 'coordinador' AND valor = $1 ON CONFLICT DO NOTHING`, [original, nuevo]);
      await client.query(`DELETE FROM ${SCHEMA}.usuario_accesos WHERE tipo = 'coordinador' AND valor = $1`, [original]);
    } else {
      for (const t of ['ventas', 'ventas_dia', 'ventas_tienda_dia', 'apk_ventas']) {
        filas += (await client.query(`UPDATE ${SCHEMA}.${t} SET cadena = $2 WHERE cadena = $1`, [original, nuevo])).rowCount;
      }
      // Accesos de usuarios: cadena completa y tiendas puntuales ("CADENA|TIENDA") pasan al nombre nuevo.
      await client.query(`INSERT INTO ${SCHEMA}.usuario_accesos (dni, tipo, valor) SELECT dni, tipo, $2 FROM ${SCHEMA}.usuario_accesos WHERE tipo = 'cadena' AND valor = $1 ON CONFLICT DO NOTHING`, [original, nuevo]);
      await client.query(`DELETE FROM ${SCHEMA}.usuario_accesos WHERE tipo = 'cadena' AND valor = $1`, [original]);
      await client.query(`INSERT INTO ${SCHEMA}.usuario_accesos (dni, tipo, valor) SELECT dni, tipo, $2 || substr(valor, length($1) + 1) FROM ${SCHEMA}.usuario_accesos WHERE tipo = 'tienda' AND left(valor, length($1) + 1) = $1 || '|' ON CONFLICT DO NOTHING`, [original, nuevo]);
      await client.query(`DELETE FROM ${SCHEMA}.usuario_accesos WHERE tipo = 'tienda' AND left(valor, length($1) + 1) = $1 || '|'`, [original]);
    }
    await client.query('COMMIT');
    res.json({ ok: true, filas });
  } catch (e) { await client.query('ROLLBACK'); throw e; } finally { client.release(); }
}));
app.delete('/api/reemplazos/:original', wrap(auth), can('gestionar_coord'), wrap(async (req, res) => {
  const tipo = REPL_TIPOS.includes(req.query.tipo) ? req.query.tipo : 'coordinador';
  await pool.query(`DELETE FROM ${SCHEMA}.reemplazos WHERE tipo = $1 AND original = $2`, [tipo, clean(req.params.original, 120)]);
  res.json({ ok: true });
}));

app.post('/api/login', loginLimiter, wrap(async (req, res) => {
  const dni = String(req.body?.dni || '').trim(), password = String(req.body?.password || '');
  const r = await pool.query(USER_SQL, [dni]);
  if (!r.rowCount || !checkPassword(password, r.rows[0].hash)) return res.status(401).json({ error: 'DNI o contraseña incorrectos.' });
  const u = r.rows[0];
  res.json({ token: signToken(u), user: publicUser(u, await accesosOf(u.dni)) });
}));

app.get('/api/me', wrap(auth), (req, res) => res.json({ user: req.user }));

// Guardar archivos: reemplaza por completo los años que vienen en la carga.
app.post('/api/cargas', wrap(auth), can('subir', 'Tu perfil no puede subir datos.'), wrap(async (req, res) => {
  const { archivos, anios, rows, dias, tdias } = req.body || {};
  if (!Array.isArray(rows) || !rows.length) return res.status(400).json({ error: 'No llegaron datos para guardar.' });
  if (!Array.isArray(anios) || !anios.length) return res.status(400).json({ error: 'No llegaron los años de la carga.' });
  const yearSet = new Set(anios.map((a) => +a.anio));
  const chmap = await chainMap();
  const cad_ = (x) => { const c = clean(x); return chmap.get(c) || c; };
  const cleanRows = [];
  for (const r of rows) {
    if (!Array.isArray(r) || r.length < 8) return res.status(400).json({ error: 'Formato de datos no válido.' });
    const [cad, tie, mar, y, m, w, v, u, cob] = r;
    if (!yearSet.has(+y) || !(m >= 1 && m <= 12) || !(w >= 0 && w <= 54) || !isFinite(v)) return res.status(400).json({ error: `Fila no válida: ${JSON.stringify(r).slice(0, 120)}` });
    cleanRows.push([cad_(cad), clean(tie), clean(mar, 120), +y, +m, +w, Math.round(v * 100) / 100, Math.round((+u || 0) * 100) / 100, cob === 1 || cob === 0 ? cob : null]);
  }
  const cleanDias = [];
  for (const r of Array.isArray(dias) ? dias : []) {
    if (!Array.isArray(r) || r.length < 9) return res.status(400).json({ error: 'Formato de datos diarios no válido.' });
    const [cad, mar, cob, y, m, w, d, v, u] = r;
    if (!yearSet.has(+y) || !(m >= 1 && m <= 12) || !(w >= 0 && w <= 54) || !(d >= 0 && d <= 31) || !isFinite(v)) return res.status(400).json({ error: `Fila diaria no válida: ${JSON.stringify(r).slice(0, 120)}` });
    cleanDias.push([cad_(cad), clean(mar, 120), cob === 1 || cob === 0 ? cob : null, +y, +m, +w, +d, Math.round(v * 100) / 100, Math.round((+u || 0) * 100) / 100]);
  }
  const cmap = await coordMap();
  const cleanTD = [];
  for (const r of Array.isArray(tdias) ? tdias : []) {
    if (!Array.isArray(r) || r.length < 11) return res.status(400).json({ error: 'Formato de datos por tienda no válido.' });
    const [cad, tie, coord, mar, cob, y, m, w, d, v, u] = r;
    if (!yearSet.has(+y) || !(m >= 1 && m <= 12) || !(w >= 0 && w <= 54) || !(d >= 0 && d <= 31) || !isFinite(v)) return res.status(400).json({ error: `Fila por tienda no válida: ${JSON.stringify(r).slice(0, 120)}` });
    const c = clean(coord, 120);
    cleanTD.push([cad_(cad), clean(tie), cmap.get(c) || c, clean(mar, 120), cob === 1 || cob === 0 ? cob : null, +y, +m, +w, +d, Math.round(v * 100) / 100, Math.round((+u || 0) * 100) / 100]);
  }
  const total = cleanRows.reduce((t, r) => t + r[6], 0);
  const years = [...yearSet].sort();
  const client = await pool.connect();
  try {
    await client.query('BEGIN');
    const c = await client.query(`INSERT INTO ${SCHEMA}.cargas (usuario_dni, usuario, archivos, anios, filas, total) VALUES ($1, $2, $3, $4, $5, $6) RETURNING id`,
      [req.user.dni, req.user.nombre, (archivos || []).map(String).slice(0, 50), years, cleanRows.length, total]);
    const cargaId = c.rows[0].id;
    await client.query(`DELETE FROM ${SCHEMA}.ventas WHERE anio = ANY($1::int[])`, [years]);
    for (let i = 0; i < cleanRows.length; i += 5000) {
      const chunk = cleanRows.slice(i, i + 5000);
      const col = (k) => chunk.map((r) => r[k]);
      await client.query(
        `INSERT INTO ${SCHEMA}.ventas (cadena, tienda, marca, anio, mes, semana, venta, unidades, cobertura)
         SELECT * FROM unnest($1::text[], $2::text[], $3::text[], $4::int[], $5::smallint[], $6::smallint[], $7::numeric[], $8::numeric[], $9::smallint[])`,
        [col(0), col(1), col(2), col(3), col(4), col(5), col(6), col(7), col(8)]);
    }
    await client.query(`DELETE FROM ${SCHEMA}.ventas_dia WHERE anio = ANY($1::int[])`, [years]);
    for (let i = 0; i < cleanDias.length; i += 5000) {
      const chunk = cleanDias.slice(i, i + 5000);
      const col = (k) => chunk.map((r) => r[k]);
      await client.query(
        `INSERT INTO ${SCHEMA}.ventas_dia (cadena, marca, cobertura, anio, mes, semana, dia, venta, unidades)
         SELECT * FROM unnest($1::text[], $2::text[], $3::smallint[], $4::int[], $5::smallint[], $6::smallint[], $7::smallint[], $8::numeric[], $9::numeric[])`,
        [col(0), col(1), col(2), col(3), col(4), col(5), col(6), col(7), col(8)]);
    }
    await client.query(`DELETE FROM ${SCHEMA}.ventas_tienda_dia WHERE anio = ANY($1::int[])`, [years]);
    for (let i = 0; i < cleanTD.length; i += 5000) {
      const chunk = cleanTD.slice(i, i + 5000);
      const col = (k) => chunk.map((r) => r[k]);
      await client.query(
        `INSERT INTO ${SCHEMA}.ventas_tienda_dia (cadena, tienda, coordinador, marca, cobertura, anio, mes, semana, dia, venta, unidades)
         SELECT * FROM unnest($1::text[], $2::text[], $3::text[], $4::text[], $5::smallint[], $6::int[], $7::smallint[], $8::smallint[], $9::smallint[], $10::numeric[], $11::numeric[])`,
        [col(0), col(1), col(2), col(3), col(4), col(5), col(6), col(7), col(8), col(9), col(10)]);
    }
    for (const a of anios) {
      await client.query(
        `INSERT INTO ${SCHEMA}.anios (anio, max_mes, max_dia, carga_id, actualizado) VALUES ($1, $2, $3, $4, now())
         ON CONFLICT (anio) DO UPDATE SET max_mes = EXCLUDED.max_mes, max_dia = EXCLUDED.max_dia, carga_id = EXCLUDED.carga_id, actualizado = now()`,
        [+a.anio, +a.max_mes, a.max_dia == null ? null : +a.max_dia, cargaId]);
    }
    await client.query('COMMIT');
    res.json({ ok: true, carga: cargaId, anios: years, filas: cleanRows.length, dias: cleanDias.length, tiendasDia: cleanTD.length, total });
  } catch (e) {
    await client.query('ROLLBACK');
    throw e;
  } finally {
    client.release();
  }
}));

app.delete('/api/anios/:anio', wrap(auth), can('eliminar', 'Tu perfil no puede eliminar datos.'), wrap(async (req, res) => {
  const y = +req.params.anio;
  const client = await pool.connect();
  try {
    await client.query('BEGIN');
    const d = await client.query(`DELETE FROM ${SCHEMA}.ventas WHERE anio = $1`, [y]);
    await client.query(`DELETE FROM ${SCHEMA}.ventas_dia WHERE anio = $1`, [y]);
    await client.query(`DELETE FROM ${SCHEMA}.ventas_tienda_dia WHERE anio = $1`, [y]);
    await client.query(`DELETE FROM ${SCHEMA}.anios WHERE anio = $1`, [y]);
    await client.query('COMMIT');
    res.json({ ok: true, filas: d.rowCount });
  } catch (e) { await client.query('ROLLBACK'); throw e; } finally { client.release(); }
}));

// ---------------------------------------------------------------- usuarios
const perfilExists = async (id) => (await pool.query(`SELECT 1 FROM ${SCHEMA}.perfiles WHERE id = $1`, [id])).rowCount > 0;
const adminCount = async (exceptDni) => (await pool.query(`SELECT count(*)::int AS n FROM ${SCHEMA}.usuarios u JOIN ${SCHEMA}.perfiles p ON p.id = u.perfil_id WHERE p.admin_usuarios AND u.dni <> $1`, [exceptDni || ''])).rows[0].n;

app.get('/api/usuarios', wrap(auth), adminOnly, wrap(async (req, res) => {
  const r = await pool.query(`SELECT u.dni, u.nombre, u.creado_en, p.id AS perfil_id, p.nombre AS perfil, coalesce(p.ver_todo, false) AS ver_todo,
      coalesce((SELECT json_agg(json_build_object('tipo', a.tipo, 'valor', a.valor) ORDER BY a.tipo, a.valor) FROM ${SCHEMA}.usuario_accesos a WHERE a.dni = u.dni), '[]') AS accesos
    FROM ${SCHEMA}.usuarios u LEFT JOIN ${SCHEMA}.perfiles p ON p.id = u.perfil_id ORDER BY u.nombre`);
  res.json({ usuarios: r.rows });
}));
app.post('/api/usuarios', wrap(auth), adminOnly, wrap(async (req, res) => {
  const dni = String(req.body?.dni || '').trim(), nombre = String(req.body?.nombre || '').trim(), pw = String(req.body?.password || '');
  const perfilId = +req.body?.perfil_id, accesos = cleanAccesos(req.body?.accesos);
  if (!/^\d{8,12}$/.test(dni)) return res.status(400).json({ error: 'El DNI debe tener entre 8 y 12 dígitos.' });
  if (!nombre) return res.status(400).json({ error: 'Escribe el nombre.' });
  if (pw.length < 8) return res.status(400).json({ error: 'La contraseña debe tener al menos 8 caracteres.' });
  if (!(await perfilExists(perfilId))) return res.status(400).json({ error: 'Elige un perfil.' });
  const client = await pool.connect();
  try {
    await client.query('BEGIN');
    const r = await client.query(`INSERT INTO ${SCHEMA}.usuarios (dni, nombre, hash, es_admin, perfil_id)
      VALUES ($1, $2, $3, (SELECT admin_usuarios FROM ${SCHEMA}.perfiles WHERE id = $4), $4) ON CONFLICT (dni) DO NOTHING`, [dni, nombre, hashPassword(pw), perfilId]);
    if (!r.rowCount) { await client.query('ROLLBACK'); return res.status(409).json({ error: 'Ya existe un usuario con ese DNI.' }); }
    await saveAccesos(client, dni, accesos);
    await client.query('COMMIT');
  } catch (e) { await client.query('ROLLBACK'); throw e; } finally { client.release(); }
  res.json({ ok: true });
}));
// Editar un usuario: nombre, perfil, coordinador asignado y, si se escribe, una contraseña nueva.
app.post('/api/usuarios/:dni', wrap(auth), adminOnly, wrap(async (req, res) => {
  const dni = req.params.dni;
  const cur = await pool.query(`SELECT dni FROM ${SCHEMA}.usuarios WHERE dni = $1`, [dni]);
  if (!cur.rowCount) return res.status(404).json({ error: 'No existe ese usuario.' });
  const nombre = String(req.body?.nombre || '').trim(), perfilId = +req.body?.perfil_id, accesos = cleanAccesos(req.body?.accesos), pw = String(req.body?.password || '');
  if (!nombre) return res.status(400).json({ error: 'Escribe el nombre.' });
  if (!(await perfilExists(perfilId))) return res.status(400).json({ error: 'Elige un perfil.' });
  if (pw && pw.length < 8) return res.status(400).json({ error: 'La contraseña nueva debe tener al menos 8 caracteres.' });
  const newIsAdmin = (await pool.query(`SELECT admin_usuarios FROM ${SCHEMA}.perfiles WHERE id = $1`, [perfilId])).rows[0].admin_usuarios;
  if (!newIsAdmin && (await adminCount(dni)) === 0) return res.status(400).json({ error: 'Debe quedar al menos un usuario que pueda administrar usuarios y perfiles.' });
  const client = await pool.connect();
  try {
    await client.query('BEGIN');
    await client.query(`UPDATE ${SCHEMA}.usuarios SET nombre = $2, perfil_id = $3, es_admin = $4${pw ? ', hash = $5' : ''} WHERE dni = $1`,
      pw ? [dni, nombre, perfilId, newIsAdmin, hashPassword(pw)] : [dni, nombre, perfilId, newIsAdmin]);
    await saveAccesos(client, dni, accesos);
    await client.query('COMMIT');
  } catch (e) { await client.query('ROLLBACK'); throw e; } finally { client.release(); }
  res.json({ ok: true });
}));
app.delete('/api/usuarios/:dni', wrap(auth), adminOnly, wrap(async (req, res) => {
  if (req.params.dni === req.user.dni) return res.status(400).json({ error: 'No puedes eliminar tu propio usuario.' });
  await pool.query(`DELETE FROM ${SCHEMA}.usuarios WHERE dni = $1`, [req.params.dni]);
  res.json({ ok: true });
}));

app.get('/api/catalogo', wrap(auth), adminOnly, wrap(async (req, res) => {
  const [c, t, k] = await Promise.all([
    pool.query(`SELECT DISTINCT cadena FROM ${SCHEMA}.ventas ORDER BY cadena`),
    pool.query(`SELECT DISTINCT cadena, tienda FROM ${SCHEMA}.ventas ORDER BY cadena, tienda`),
    pool.query(`SELECT DISTINCT coordinador FROM ${SCHEMA}.ventas_tienda_dia WHERE coordinador <> '' ORDER BY coordinador`),
  ]);
  res.json({ cadenas: c.rows.map((r) => r.cadena), tiendas: t.rows.map((r) => r.cadena + '|' + r.tienda), coordinadores: k.rows.map((r) => r.coordinador) });
}));

// ---------------------------------------------------------------- Ventas híbridas vs APK
// Subida del archivo del APK: reemplaza los meses que trae el archivo.
app.post('/api/apk', wrap(auth), can('subir'), wrap(async (req, res) => {
  const b = req.body || {};
  const rows = Array.isArray(b.rows) ? b.rows : [];
  if (!rows.length) return res.status(400).json({ error: 'El archivo no trae filas con venta.' });
  if (rows.length > 400000) return res.status(400).json({ error: 'El archivo es demasiado grande (máximo 400 mil filas agrupadas).' });
  const cmap = await coordMap(), chmap = await chainMap();
  const out = [];
  for (const r of rows) {
    const [f, coord, cad, tie, mar, v, u] = Array.isArray(r) ? r : [];
    const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(f || ''));
    if (!m) continue;
    const y = +m[1], mo = +m[2], d = +m[3];
    const dt = new Date(Date.UTC(y, mo - 1, d));
    if (dt.getUTCMonth() !== mo - 1 || y < 2015 || y > 2100) continue;
    const doy = Math.round((dt - Date.UTC(y, 0, 1)) / 864e5) + 1, wd = (new Date(Date.UTC(y, 0, 1)).getUTCDay() + 6) % 7;
    const w = Math.floor((doy - 1 + wd) / 7) + 1;
    const cadena = chmap.get(clean(cad)) || clean(cad), tienda = clean(tie);
    if (!cadena || !tienda || !Number.isFinite(+v)) continue;
    const c = clean(coord, 120);
    out.push([f, y, mo, w, d, cmap.get(c) || c, cadena, tienda, clean(mar, 120), Math.round(+v * 100) / 100, Math.round((+u || 0) * 100) / 100]);
  }
  if (!out.length) return res.status(400).json({ error: 'Ninguna fila tiene fecha, cadena, tienda y venta válidas.' });
  const meses = [...new Set(out.map((r) => r[1] * 100 + r[2]))];
  const col = (i) => out.map((r) => r[i]);
  const fechas = col(0).sort();
  const total = out.reduce((a, r) => a + r[9], 0);
  const client = await pool.connect();
  try {
    await client.query('BEGIN');
    await client.query(`DELETE FROM ${SCHEMA}.apk_ventas WHERE (anio * 100 + mes) = ANY($1::int[])`, [meses]);
    for (let i = 0; i < out.length; i += 20000) {
      const part = out.slice(i, i + 20000), pc = (k) => part.map((r) => r[k]);
      await client.query(`INSERT INTO ${SCHEMA}.apk_ventas (fecha, anio, mes, semana, dia, coordinador, cadena, tienda, marca, venta, unidades)
        SELECT * FROM unnest($1::date[], $2::int[], $3::smallint[], $4::smallint[], $5::smallint[], $6::text[], $7::text[], $8::text[], $9::text[], $10::numeric[], $11::numeric[])`,
        [pc(0), pc(1), pc(2), pc(3), pc(4), pc(5), pc(6), pc(7), pc(8), pc(9), pc(10)]);
    }
    await client.query(`INSERT INTO ${SCHEMA}.apk_cargas (usuario, archivo, desde, hasta, filas, total) VALUES ($1, $2, $3, $4, $5, $6)`,
      [req.user.nombre, String(b.archivo || '').slice(0, 200), fechas[0], fechas[fechas.length - 1], out.length, total]);
    await client.query('COMMIT');
  } catch (e) { await client.query('ROLLBACK'); throw e; } finally { client.release(); }
  res.json({ ok: true, filas: out.length, meses, desde: fechas[0], hasta: fechas[fechas.length - 1], total });
}));

// Cruce: venta real de la base (por marca, para separar Paraíso) vs venta APK, del último mes del año en curso.
app.get('/api/apk', wrap(auth), wrap(async (req, res) => {
  const scope = scopeOf(req.user, req.query.acc);
  const base = await pool.query(`SELECT anio, mes, max(dia) AS dia FROM ${SCHEMA}.ventas_tienda_dia
    WHERE anio = (SELECT max(anio) FROM ${SCHEMA}.ventas_tienda_dia) GROUP BY anio, mes ORDER BY mes DESC LIMIT 1`);
  const ultima = await pool.query(`SELECT usuario, archivo, desde, hasta, filas, total::float8 AS total, creado_en FROM ${SCHEMA}.apk_cargas ORDER BY id DESC LIMIT 1`);
  if (!base.rows.length) return res.json({ periodo: null, ultima: ultima.rows[0] || null, real: [], apk: [] });
  const { anio, mes } = base.rows[0];
  const apkMax = await pool.query(`SELECT max(dia) AS dia FROM ${SCHEMA}.apk_ventas WHERE anio = $1 AND mes = $2`, [anio, mes]);
  const diaBase = base.rows[0].dia, diaApk = apkMax.rows[0].dia;
  // Se compara hasta el día que tienen ambos (si el APK llega al 20 y la base al 22, se compara del 1 al 20).
  const dia = diaApk ? Math.min(diaBase, diaApk) : diaBase;
  const p1 = [anio, mes, dia], p2 = [anio, mes, dia];
  const c1 = scope == null ? 'true' : scopeSql(scope, p1, true);
  const c2 = scope == null ? 'true' : scopeSql(scope, p2, true);
  const [real, apk] = await Promise.all([
    pool.query(`SELECT cadena, tienda, marca, semana, (array_agg(coordinador ORDER BY dia DESC) FILTER (WHERE coordinador <> ''))[1] AS coordinador, sum(venta)::float8 AS v
      FROM ${SCHEMA}.ventas_tienda_dia WHERE anio = $1 AND mes = $2 AND dia <= $3 AND ${c1} GROUP BY cadena, tienda, marca, semana`, p1),
    pool.query(`SELECT coordinador, cadena, tienda, marca, semana, sum(venta)::float8 AS v, sum(unidades)::float8 AS u
      FROM ${SCHEMA}.apk_ventas WHERE anio = $1 AND mes = $2 AND dia <= $3 AND ${c2} GROUP BY coordinador, cadena, tienda, marca, semana`, p2),
  ]);
  const semanas = await pool.query(`SELECT semana, min(dia) AS desde, max(dia) AS hasta FROM ${SCHEMA}.ventas_tienda_dia
    WHERE anio = $1 AND mes = $2 AND dia <= $3 GROUP BY semana ORDER BY semana`, [anio, mes, dia]);
  res.set('Cache-Control', 'no-store');
  res.json({ periodo: { anio, mes, dia, diaBase, diaApk: diaApk || null }, semanas: semanas.rows, ultima: scope == null ? ultima.rows[0] || null : (ultima.rows[0] ? { hasta: ultima.rows[0].hasta, creado_en: ultima.rows[0].creado_en } : null), real: real.rows, apk: apk.rows });
}));

// Correo de análisis: destinatarios guardados (el correo se envía desde el correo del administrador).
const EMAIL_RE = /^[^\s@,;<>"]+@[^\s@,;<>"]+\.[^\s@,;<>"]+$/;
const emails = (v) => String(v ?? '').split(/[,;\s]+/).map((x) => x.trim().toLowerCase()).filter(Boolean);
// Envío desde la cuenta de correo configurada en el servidor (Gmail / Google Workspace con contraseña de aplicación).
const SMTP_USER = (process.env.SMTP_USER || '').trim(), SMTP_PASS = (process.env.SMTP_PASS || '').replace(/\s+/g, '');
// Plan gratis de Render: los puertos de correo están bloqueados. Entonces se envía por HTTPS a un
// script de Google Apps Script que corre con la cuenta de Gmail (ver api/gmail-apps-script.gs).
const HOOK_URL = (process.env.MAIL_WEBHOOK_URL || '').trim(), HOOK_SECRET = process.env.MAIL_WEBHOOK_SECRET || '';
const hookReady = () => /^https:\/\/script\.google\.com\/macros\/s\/[\w-]+\/exec$/.test(HOOK_URL) && HOOK_SECRET.length >= 12;
const smtpReady = () => hookReady() || !!(SMTP_USER && SMTP_PASS);
let mailer = null;
const getMailer = () => mailer || (mailer = nodemailer.createTransport({
  host: process.env.SMTP_HOST || 'smtp.gmail.com', port: +(process.env.SMTP_PORT || 465), secure: +(process.env.SMTP_PORT || 465) === 465,
  auth: { user: SMTP_USER, pass: SMTP_PASS }, connectionTimeout: 15e3, greetingTimeout: 15e3,
}));
const sendLog = [];
// La versión 2 del script de Google acepta gráficos incrustados; se consulta con un GET y se recuerda 10 minutos.
let hookInfo = { t: 0, v: 0 };
async function hookSupportsImages() {
  if (!hookReady()) return true; // por SMTP siempre se pueden incrustar
  if (Date.now() - hookInfo.t < 600e3) return hookInfo.v >= 2;
  let v = 1;
  try { const r = await fetch(HOOK_URL, { redirect: 'follow', signal: AbortSignal.timeout(8e3) }); const j = JSON.parse(await r.text()); v = +j.version || 1; } catch { v = 1; }
  hookInfo = { t: Date.now(), v };
  return v >= 2;
}

app.get('/api/correo', wrap(auth), adminOnly, wrap(async (req, res) => {
  const r = await pool.query(`SELECT valor FROM ${SCHEMA}.ajustes WHERE clave = 'correo'`);
  res.json({ para: [], cc: [], ...(r.rows[0]?.valor || {}), envio: { listo: smtpReady(), desde: SMTP_USER || null, graficos: await hookSupportsImages() } });
}));

app.post('/api/correo/enviar', wrap(auth), adminOnly, wrap(async (req, res) => {
  if (!smtpReady()) return res.status(503).json({ error: 'Falta configurar la cuenta de correo de envío en el servidor (SMTP_USER y SMTP_PASS en Render).' });
  const now = Date.now();
  while (sendLog.length && now - sendLog[0] > 3600e3) sendLog.shift();
  if (sendLog.length >= 30) return res.status(429).json({ error: 'Se alcanzó el límite de 30 correos por hora. Intenta más tarde.' });
  const b = req.body || {};
  const para = emails(b.para), cc = emails(b.cc);
  if (!para.length) return res.status(400).json({ error: 'Agrega al menos un destinatario en "Para".' });
  const malos = [...para, ...cc].filter((e) => !EMAIL_RE.test(e) || e.length > 120);
  if (malos.length) return res.status(400).json({ error: `Revisa estos correos: ${malos.slice(0, 3).join(', ')}.` });
  if (para.length + cc.length > 60) return res.status(400).json({ error: 'Máximo 60 destinatarios.' });
  const asunto = String(b.asunto || '').replace(/[\r\n]+/g, ' ').trim().slice(0, 250) || 'Reporte Vs Anual';
  const html = String(b.html || '');
  if (!html.trim()) return res.status(400).json({ error: 'El correo está vacío.' });
  if (html.length > 2e6) return res.status(400).json({ error: 'El correo es demasiado grande.' });
  const attachments = [];
  if (b.adjunto?.base64) {
    const content = Buffer.from(String(b.adjunto.base64), 'base64');
    if (content.length > 10e6) return res.status(400).json({ error: 'El adjunto es demasiado grande.' });
    const filename = String(b.adjunto.nombre || 'Analisis_Vs_Anual.xlsx').replace(/[^\w.\-]+/g, '_').slice(0, 100);
    attachments.push({ filename: filename.endsWith('.xlsx') ? filename : filename + '.xlsx', content, contentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }
  // Gráficos incrustados en el correo (cid).
  const imagenes = [];
  for (const im of (Array.isArray(b.imagenes) ? b.imagenes : []).slice(0, 6)) {
    const cid = String(im?.cid || ''), b64 = String(im?.base64 || '');
    if (!/^[\w-]{1,40}$/.test(cid) || !/^[A-Za-z0-9+/=]+$/.test(b64) || b64.length > 2e6) return res.status(400).json({ error: 'Uno de los gráficos no es válido.' });
    imagenes.push({ cid, base64: b64 });
  }
  const nombre = String(req.user.nombre || '').replace(/["\r\n<>]/g, '').trim();
  if (hookReady()) {
    try {
      const r = await fetch(HOOK_URL, {
        method: 'POST', redirect: 'follow', signal: AbortSignal.timeout(90e3),
        headers: { 'content-type': 'application/json' },
        body: JSON.stringify({ secret: HOOK_SECRET, para: para.join(','), cc: cc.join(','), asunto, html, nombre, imagenes,
          adjunto: attachments[0] ? { nombre: attachments[0].filename, tipo: attachments[0].contentType, base64: attachments[0].content.toString('base64') } : null }),
      });
      const txt = await r.text();
      let j; try { j = JSON.parse(txt); } catch { j = null; }
      if (!j) return res.status(502).json({ error: 'El script de Google no respondió bien. Revisa que esté implementado como Aplicación web con acceso "Cualquier usuario".' });
      if (!j.ok) return res.status(502).json({ error: `Google no envió el correo: ${j.error}` });
      sendLog.push(now);
      console.log(`Correo enviado (Apps Script) por ${req.user.dni} a ${para.length + cc.length} destinatarios.`);
      return res.json({ ok: true, enviados: para.length + cc.length, desde: j.desde || SMTP_USER });
    } catch (e) {
      console.error('Error al enviar por Apps Script:', e.message);
      return res.status(502).json({ error: `No se pudo enviar el correo: ${e.name === 'TimeoutError' ? 'Google tardó demasiado en responder' : e.message}` });
    }
  }
  try {
    const info = await getMailer().sendMail({
      from: nombre ? { name: nombre, address: SMTP_USER } : SMTP_USER,
      to: para, cc: cc.length ? cc : undefined, subject: asunto, html,
      attachments: [...attachments, ...imagenes.map((im) => ({ filename: im.cid + '.png', content: Buffer.from(im.base64, 'base64'), contentType: 'image/png', cid: im.cid }))],
      disableFileAccess: true, disableUrlAccess: true,
    });
    sendLog.push(now);
    console.log(`Correo enviado por ${req.user.dni} a ${para.length + cc.length} destinatarios (${info.messageId}).`);
    res.json({ ok: true, enviados: para.length + cc.length, desde: SMTP_USER });
  } catch (e) {
    console.error('Error al enviar correo:', e.code || '', e.message);
    if (['ETIMEDOUT', 'ESOCKET', 'ECONNECTION'].includes(e.code) || /timeout/i.test(e.message)) {
      return res.status(502).json({ error: 'El servidor no puede conectarse a Gmail: el plan gratis de Render bloquea el correo directo. Configura el envío por Google Apps Script (MAIL_WEBHOOK_URL y MAIL_WEBHOOK_SECRET).' });
    }
    const auth535 = e.code === 'EAUTH' || /535|Username and Password not accepted|Invalid login/i.test(e.message);
    res.status(502).json({ error: auth535
      ? 'Google rechazó el usuario o la contraseña de aplicación. Revisa SMTP_USER y SMTP_PASS en Render.'
      : `No se pudo enviar el correo: ${e.message}` });
  }
}));
app.post('/api/correo', wrap(auth), adminOnly, wrap(async (req, res) => {
  const para = emails(req.body?.para), cc = emails(req.body?.cc);
  const malos = [...para, ...cc].filter((e) => !EMAIL_RE.test(e) || e.length > 120);
  if (malos.length) return res.status(400).json({ error: `Revisa estos correos: ${malos.slice(0, 3).join(', ')}.` });
  if (para.length + cc.length > 60) return res.status(400).json({ error: 'Máximo 60 destinatarios.' });
  const valor = { para: [...new Set(para)], cc: [...new Set(cc)] };
  await pool.query(`INSERT INTO ${SCHEMA}.ajustes (clave, valor) VALUES ('correo', $1) ON CONFLICT (clave) DO UPDATE SET valor = EXCLUDED.valor, actualizado = now()`, [valor]);
  res.json(valor);
}));

app.get('/api/perfiles', wrap(auth), adminOnly, wrap(async (req, res) => {
  const r = await pool.query(`SELECT p.*, (SELECT count(*)::int FROM ${SCHEMA}.usuarios u WHERE u.perfil_id = p.id) AS usuarios FROM ${SCHEMA}.perfiles p ORDER BY p.sistema DESC, p.id`);
  res.json({ perfiles: r.rows, permisos: PERMS });
}));
// Crear o editar un perfil (con id = editar).
app.post('/api/perfiles', wrap(auth), adminOnly, wrap(async (req, res) => {
  const b = req.body || {};
  const nombre = String(b.nombre || '').replace(/\s+/g, ' ').trim().slice(0, 60);
  if (!nombre) return res.status(400).json({ error: 'Escribe el nombre del perfil.' });
  const vals = PERMS.map((k) => !!b[k]);
  if (b.id) {
    const cur = await pool.query(`SELECT * FROM ${SCHEMA}.perfiles WHERE id = $1`, [+b.id]);
    if (!cur.rowCount) return res.status(404).json({ error: 'No existe ese perfil.' });
    if (cur.rows[0].sistema) vals[PERMS.indexOf('admin_usuarios')] = true; // el perfil Administrador siempre administra
    if (cur.rows[0].admin_usuarios && !vals[PERMS.indexOf('admin_usuarios')]) {
      const others = (await pool.query(`SELECT count(*)::int AS n FROM ${SCHEMA}.usuarios u JOIN ${SCHEMA}.perfiles p ON p.id = u.perfil_id WHERE p.admin_usuarios AND p.id <> $1`, [+b.id])).rows[0].n;
      if (!others) return res.status(400).json({ error: 'Debe quedar al menos un perfil con usuarios que pueda administrar.' });
    }
    try {
      await pool.query(`UPDATE ${SCHEMA}.perfiles SET nombre = $2, ${PERMS.map((k, i) => `${k} = $${i + 3}`).join(', ')} WHERE id = $1`, [+b.id, cur.rows[0].sistema ? cur.rows[0].nombre : nombre, ...vals]);
    } catch (e) { if (e.code === '23505') return res.status(409).json({ error: 'Ya existe un perfil con ese nombre.' }); throw e; }
    await pool.query(`UPDATE ${SCHEMA}.usuarios SET es_admin = $2 WHERE perfil_id = $1`, [+b.id, vals[PERMS.indexOf('admin_usuarios')]]);
    return res.json({ ok: true });
  }
  try {
    const r = await pool.query(`INSERT INTO ${SCHEMA}.perfiles (nombre, ${PERMS.join(', ')}) VALUES ($1, ${PERMS.map((_, i) => '$' + (i + 2)).join(', ')}) RETURNING id`, [nombre, ...vals]);
    res.json({ ok: true, id: r.rows[0].id });
  } catch (e) { if (e.code === '23505') return res.status(409).json({ error: 'Ya existe un perfil con ese nombre.' }); throw e; }
}));
app.delete('/api/perfiles/:id', wrap(auth), adminOnly, wrap(async (req, res) => {
  const cur = await pool.query(`SELECT sistema, (SELECT count(*)::int FROM ${SCHEMA}.usuarios u WHERE u.perfil_id = p.id) AS n FROM ${SCHEMA}.perfiles p WHERE id = $1`, [+req.params.id]);
  if (!cur.rowCount) return res.status(404).json({ error: 'No existe ese perfil.' });
  if (cur.rows[0].sistema) return res.status(400).json({ error: 'El perfil Administrador no se puede eliminar.' });
  if (cur.rows[0].n) return res.status(400).json({ error: `Este perfil tiene ${cur.rows[0].n} usuario(s). Cámbiales el perfil antes de eliminarlo.` });
  await pool.query(`DELETE FROM ${SCHEMA}.perfiles WHERE id = $1`, [+req.params.id]);
  res.json({ ok: true });
}));

app.post('/api/password', wrap(auth), wrap(async (req, res) => {
  const actual = String(req.body?.actual || ''), nueva = String(req.body?.nueva || '');
  const r = await pool.query(`SELECT hash FROM ${SCHEMA}.usuarios WHERE dni = $1`, [req.user.dni]);
  if (!checkPassword(actual, r.rows[0].hash)) return res.status(400).json({ error: 'La contraseña actual no es correcta.' });
  if (nueva.length < 8) return res.status(400).json({ error: 'La nueva contraseña debe tener al menos 8 caracteres.' });
  await pool.query(`UPDATE ${SCHEMA}.usuarios SET hash = $2 WHERE dni = $1`, [req.user.dni, hashPassword(nueva)]);
  res.json({ ok: true });
}));

app.use((err, req, res, next) => {
  console.error(err);
  if (err.type === 'entity.too.large') return res.status(413).json({ error: 'La carga es demasiado grande. Sube menos archivos a la vez.' });
  res.status(500).json({ error: 'Error del servidor: ' + (err.message || 'desconocido') });
});

migrate()
  .then(() => app.listen(PORT, () => console.log(`API Reporte Vs Anual escuchando en el puerto ${PORT}`)))
  .catch((e) => { console.error('No se pudo preparar la base de datos:', e); process.exit(1); });
