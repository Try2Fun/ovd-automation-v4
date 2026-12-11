'use strict';
// Núcleo de limpieza y fusión: Incautaciones + Sustancias + Detenidos -> DBPARROQUIA / DETENIDOS
const fs = require('fs');
const path = require('path');

const DB_HEADERS = ['Fecha_Inc','Id','Presentacion','Sustancia','Nro_Unidades','Modus_Operandi','Modo_de_Hallazgo','Procedimiento','Linea_Aerea','Empresa_de_Encomienda','Remitente','Destinatario','Forma_de_Movilizacion','Pto_de_Control','Organismo','Unidad','Cuadrante_de_Paz','Origen','Destino','Peso_Droga_Kg','Sexo','Edad','Estado','Municipio','Parroquia','Modalidad','Contador','Año','Mes','Dia','Operacion_Militar','Latitud_E','Longitud_E','Pais','Latitud_P','Longitud_P','Ubicacion','Medio_Transporte_ARQ'];
const DET_HEADERS = ['Fecha_Det','Id','Nacionalidad','Procedencia','Numero_Correlativo','Nombre_Completo','Edad','Sexo','Funcionario','Organismo_de_Origen','Estado','Municipio','Parroquia','Sustancia','Peso_Droga_Kg','Modalidad','Organismo','Forma_de_Movilizacion','Modus_Operandi','Cuadrante_de_Paz','Empresa_de_Encomienda','Presentacion','Procedimiento','Nro_Unidades','Año','Mes','Dia','Origen','Destino','Operacion_Militar','Latitud_E','Longitud_E','Pais','Latitud_P','Longitud_P','Ubicacion','Medio_Transporte_ARQ'];

const norm = s => String(s ?? '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/\s+/g, ' ').trim().toUpperCase();
// Conectores que van en minúscula dentro de una frase: y, de, del, al, de la, de las, de los
// (la / las / los solo se bajan a minúscula cuando van después de "de": "Puerto La Cruz" se conserva)
const CONNECTORS = new Set(['y', 'de', 'del', 'al']);
const ARTICLES = new Set(['la', 'las', 'los']);
function fixConn(s) {
  const w = String(s ?? '').split(' ');
  return w.map((x, i) => {
    if (i === 0) return x;
    const l = x.toLowerCase();
    if (CONNECTORS.has(l)) return l;
    if (ARTICLES.has(l) && w[i - 1].toLowerCase() === 'de') return l;
    return x;
  }).join(' ');
}

// Escritura exigida (clave normalizada -> forma correcta). Tiene prioridad sobre el diccionario aprendido de la base.
const CANON = {
  // Sustancia
  'TUCSI': 'Tusi', 'TUSI': 'Tusi', 'EXTASIS': 'Éxtasis', 'HEROINA': 'Heroína', 'COCAINA': 'Cocaína',
  // Modus_Operandi
  'ESTADO DE ABANDONO': 'Estado de Abandono',
  'OCULTO EN ALIMENTOS': 'Oculta en Alimentos', 'OCULTA EN ALIMENTOS': 'Oculta en Alimentos',
  'OCULTO EN PERTENENCIA': 'Oculta en Pertenencia', 'OCULTA EN PERTENENCIA': 'Oculta en Pertenencia',
  // Procedimiento
  'PUNTO DE ATENCION AL CIUDADANO (PAC)': 'PAC', 'PUNTO DE ATENCION AL CIUDADANO': 'PAC', 'PAC': 'PAC',
  'VIA PUBLICA': 'Vía Pública', 'CENTRO MEDICO': 'Centro Médico', 'TERMINAL TERRESTRE PUBLICO': 'Terminal Terrestre Público',
  'PUNTO DE CONTROL FIJO (PCF)': 'PCF', 'PUNTO DE CONTROL FIJO': 'PCF',
  // Forma_de_Movilizacion
  'EMBARCACION': 'Embarcación', 'TRANSPORTE PUBLICO': 'Transporte Público',
  'VEHICULO PARTICULAR': 'Vehículo Particular', 'VIA AEREA': 'Vía Aérea', 'AEREA': 'Vía Aérea', 'AÉREA': 'Vía Aérea', 'TRANSPORTE AEREO': 'Vía Aérea', 'AEREO': 'Vía Aérea',
  // Organismo
  'POLICIA ESTADAL': 'Policía Estadal', 'POLICIA MUNICIPAL': 'Policía Municipal', 'CPNB': 'PNB',
  // Estado / Origen / Destino
  'ANZOATEGUI': 'Anzoátegui', 'BOLIVAR': 'Bolívar', 'FALCON': 'Falcón', 'GUARICO': 'Guárico', 'MERIDA': 'Mérida', 'TACHIRA': 'Táchira',
  // Otras correcciones conocidas del sistema de origen
  'REQUIZA': 'Requisa',
  'OPERACION RELAMPAGO DEL CATATUMBO': 'Operación Relámpago del Catatumbo',
  'MAPARARI': 'Mapararí',
};

// Municipio: correcciones puntuales (clave normalizada)
const MUN_FIX = {
  'OCUMARE DE LA COSTA DE ORO': 'Ocumare de la Costa de Oro',
  'INDIGENA GUAJIRA': 'Guajira',
};
// Parroquia: correcciones puntuales (clave normalizada). Incluye textos que el sistema de origen entrega cortados.
const PAR_FIX = {
  'OCUMARE DE LA COSTA Y ALTO DE LOS GODOS': 'Ocumare de la Costa y Alto de los Godos',
  'PUERTO LA CRUZ': 'Puerto La Cruz',
  'SAN ANTONIO DEL TACHIR': 'San Antonio del Táchira',
  'SAN ANTONIO DEL TACHIRA': 'San Antonio del Táchira',
  'GENERAL FRANCISCO ANTONIO VASQ': 'General Francisco Antonio Vásquez',
  'GENERAL FRANCISCO ANTONIO VASQUEZ': 'General Francisco Antonio Vásquez',
  'JUAN VICENTE BOLIVAR Y PONTE': 'Juan Vicente Bolívar y Ponte',
  'BOLIVAR DE ZULIA': 'Bolívar del Zulia',
};
// Parroquia "Bolívar": se renombra según el estado (y, en Sucre, el municipio Bermúdez)
const BOLIVAR_POR_ESTADO = { 'ARAGUA': 'Bolívar de Aragua', 'LARA': 'Bolívar de Lara', 'TACHIRA': 'Bolívar del Táchira', 'ZULIA': 'Bolívar del Zulia' };

function titleCase(s) {
  s = String(s ?? '').replace(/\s+/g, ' ').trim().toLowerCase();
  return fixConn(s.split(' ').map(w => w.replace(/(^|[-'.\/(])(\p{L})/gu, (m, a, b) => a + b.toUpperCase())).join(' '));
}
const serial = iso => { const [y, m, d] = iso.split('-').map(Number); return Math.round(Date.UTC(y, m - 1, d) / 864e5) + 25569; };
const num = s => { const n = parseFloat(String(s ?? '').replace(',', '.')); return isNaN(n) ? 0 : n; };

// ---------- lectura de reportes (TSV con extensión .xls) ----------
function readReport(file) {
  let buf = fs.readFileSync(file);
  let txt;
  try { txt = new TextDecoder('utf-8', { fatal: true }).decode(buf); }
  catch { txt = new TextDecoder('windows-1252').decode(buf); }
  txt = txt.replace(/^\uFEFF/, '');
  const lines = txt.split(/\r?\n/).filter(l => l.trim());
  if (!lines.length) return { headers: [], rows: [] };
  const headers = lines[0].split('\t').map(h => h.trim());
  const isDet = headers.includes('INCA_DETE_CODIGO');
  let repaired = 0;
  const rows = lines.slice(1).map(l => {
    let c = l.split('\t');
    if (isDet && c.length !== headers.length && c.length > headers.length) {
      // fila desalineada: CI duplicado / celdas vacías extra antes de la edad
      const tail = c.slice(-5), mid = c.slice(4, c.length - 5);
      const name = [...mid].reverse().find(x => /\p{L}/u.test(x)) || '';
      c = [...c.slice(0, 4), mid[0] || '', name, ...tail]; repaired++;
    }
    const o = {};
    headers.forEach((h, i) => o[h] = (c[i] ?? '').replace(/^"|"$/g, '').trim());
    return o;
  });
  return { headers, rows, repaired };
}

// Identifica qué reporte es cada archivo por sus columnas
function classify(headers) {
  if (headers.includes('INCA_SUS_ID')) return 'sustancias';
  if (headers.includes('INCA_DETE_CODIGO')) return 'detenidos';
  if (headers.includes('INCA_MODALIDAD') || headers.includes('EST_DESCRIPCION')) return 'incautaciones';
  return null;
}

// ---------- diccionario de escritura correcta (aprendido de la base purificada) ----------
function buildDict(dbRows, detRows) {
  const freq = {};
  const add = v => {
    if (typeof v !== 'string' || !v || v.length > 60) return;
    const k = norm(v); if (!k) return;
    (freq[k] = freq[k] || {})[v] = (freq[k][v] || 0) + 1;
  };
  const textCols = h => ['Presentacion','Sustancia','Modus_Operandi','Modo_de_Hallazgo','Procedimiento','Forma_de_Movilizacion','Organismo','Origen','Destino','Estado','Municipio','Parroquia','Modalidad','Operacion_Militar','Organismo_de_Origen','Nacionalidad','Procedencia','Empresa_de_Encomienda','Linea_Aerea'].includes(h);
  const feed = (rows, H) => rows.slice(1).forEach(r => H.forEach((h, i) => { if (textCols(h)) add(r[i]); }));
  feed(dbRows, DB_HEADERS); feed(detRows, DET_HEADERS);
  const dict = {};
  for (const k in freq) dict[k] = Object.entries(freq[k]).sort((a, b) => b[1] - a[1])[0][0];
  return dict;
}

const MODALIDAD = { '1': 'Microtráfico', '2': 'Tráfico Internacional', '3': 'Orden de Captura' };
const LATLONG = require('./latlong.json');
const LAT_P = '10.5°', LON_P = '-66.933333°';

function makeCleaner(dict, unknown) {
  const T = (raw, { empty = 'Sin Informacion', na = null } = {}) => {
    const k = norm(raw);
    if (!k) return empty;
    if (CANON[k]) return CANON[k];
    if (k === 'NO APLICA' && na !== null) return na;
    if (dict[k]) return fixConn(dict[k]);
    if (k === 'NO APLICA') return 'No Aplica';
    if (k === 'SIN INFORMACION') return 'Sin Informacion';
    const t = titleCase(raw);
    (unknown[t] = unknown[t] || 0); unknown[t]++;
    return t;
  };
  return T;
}

const RE_MUN_PREFIX = /(?<![\p{L}])(IND[IÍ]GENA BOLIVARIANO|BOLIVARIANO)(?![\p{L}])/giu;
const RE_PAR_PREFIX = /(?<![\p{L}])(SECCI[OÓ]N CAPITAL|SECCI[OÓ]N|CAPITAL|URBANA)(?![\p{L}])/giu;

function transform({ inc, sus, det }, dict, startCorrelativo, detCorrById = new Map()) {
  const unknown = {}; const warnings = []; const truncated = new Map(); const oddQuad = new Set();
  const T = makeCleaner(dict, unknown);
  const geo = new Map(LATLONG.map(r => [norm(r.Estado), r]));
  const incById = new Map(); inc.forEach(r => incById.set(r.INCA_ID, r));
  const susBy = new Map(); sus.forEach(r => (susBy.get(r.INCA_ID) || susBy.set(r.INCA_ID, []).get(r.INCA_ID)).push(r));
  const detBy = new Map(); det.forEach(r => (detBy.get(r.INCA_DETE_CODIGO) || detBy.set(r.INCA_DETE_CODIGO, []).get(r.INCA_DETE_CODIGO)).push(r));
  for (const [k, v] of susBy) v.sort((a, b) => num(a.INCA_SUS_ID) - num(b.INCA_SUS_ID));

  // validaciones cruzadas
  for (const id of susBy.keys()) if (!incById.has(id)) warnings.push(`El Id ${id} está en el reporte de Sustancias pero no en el de Incautaciones, por eso no se incluyó.`);
  for (const id of detBy.keys()) if (!incById.has(id)) warnings.push(`El Id ${id} está en el reporte de Detenidos pero no en el de Incautaciones, por eso no se incluyó.`);
  for (const id of incById.keys()) if (!susBy.has(id)) warnings.push(`El Id ${id} no tiene ninguna droga cargada en el reporte de Sustancias. Se colocó "Sin Informacion".`);

  // Estado / Origen / Destino: "Todos" pasa a "No Aplica"
  const EST = raw => norm(raw) === 'TODOS' ? 'No Aplica' : T(raw);
  const ED = raw => norm(raw) === 'TODOS' ? 'No Aplica' : T(raw, { empty: 'No Aplica', na: 'No Aplica' });

  // Municipio: se suprime "Bolivariano" e "Indígena Bolivariano"
  const MUN = raw => {
    let t = String(raw || '').replace(/\s+/g, ' ').trim();
    const u = t.replace(RE_MUN_PREFIX, ' ').replace(/\s+/g, ' ').trim();
    if (u) t = u;
    const k = norm(t);
    return MUN_FIX[k] || T(t);
  };
  // Parroquia: se suprime "Capital", "Sección", "Sección Capital" y "Urbana"; "Bolívar" se renombra según el estado
  const PAR = (raw, estado, mun) => {
    const orig = String(raw || '').replace(/\s+/g, ' ').trim();
    let t = orig;
    const u = t.replace(RE_PAR_PREFIX, ' ').replace(/\s+/g, ' ').trim();
    if (u) t = u;
    const k = norm(t);
    let out;
    if (k === 'BOLIVAR') {
      const e = norm(estado);
      out = BOLIVAR_POR_ESTADO[e] || (e === 'SUCRE' && norm(mun) === 'BERMUDEZ' ? 'Bolívar de Sucre' : 'Bolívar');
    } else if (PAR_FIX[k]) {
      out = PAR_FIX[k];
      if (orig.length === 30) truncated.set(orig, out + ' (corrección automática)');
    } else {
      out = T(t);
      // el sistema de origen corta los textos en 30 caracteres: se avisa para revisarlo
      if (orig.length === 30) truncated.set(orig, out);
    }
    return out;
  };

  const common = (i, s, estado) => {
    const f = i.INCA_FECHACARGA || i.INCA_FECHAINC;
    const g = geo.get(norm(estado)) || (/AGUAS INTERNACIONALES|MAR TERRITORIAL/.test(norm(estado)) ? { Latitud_E: LAT_P, Longitud_E: LON_P, Ubicacion: 'Venezuela,' + estado } : geo.get('SIN INFORMACION'));
    const [y, m, d] = f.split('-').map(Number);
    let forma = s ? T(s.INCA_SUS_MOVILIZACION) : 'Sin Informacion';
    const proc = s ? T(s.DESC_PROCEDIMIENTO) : 'Sin Informacion';
    if (/^(MAR TERRITORIAL|AGUAS INTERNACIONALES)$/.test(norm(proc)) && norm(forma) === 'EN SITIO') forma = 'Embarcación';
    let medio = 'Terrestre';
    const nf = norm(forma), np = norm(proc);
    const rawAerea = s ? norm(s.INCA_SUS_AEREA) : '';
    const hasAirline = rawAerea && !['NO APLICA', 'TODOS', 'SIN INFORMACION', '0', '-'].includes(rawAerea);
    if (np === 'EMPRESA DE ENCOMIENDA') medio = 'Correo';
    else if (nf === 'VIA AEREA' || /AEROPUERTO/.test(np) || hasAirline) medio = 'Aérea';
    else if (nf === 'EMBARCACION' || /MAR TERRITORIAL|AGUAS INTERNACIONALES|\bPUERTO\b|ORILLA DE PLAYA/.test(np)) medio = 'Maritima';
    else if (nf === 'SIN INFORMACION' && np === 'SIN INFORMACION') medio = 'Sin Informacion';
    return { f, serial: serial(f), y, m, d, estado, g, forma, proc, medio };
  };
  // Cuadrante de Paz: sin guion ("P-23" -> "P23") y "SIN CUADRANTE" -> "Sin Cuadrante"
  const quad = q => {
    const raw = String(q || '').trim();
    const k = norm(raw);
    if (!raw || raw === '0' || k === 'SIN CUADRANTE' || k === 'NO APLICA') return 'Sin Cuadrante';
    const c = raw.replace(/[-\s]/g, '').toUpperCase();
    if (/^[A-Z]{1,3}\d{1,3}$/.test(c)) return c;
    oddQuad.add(raw);
    return 'Sin Cuadrante';
  };
  const sexo = x => ({ M: 'Masculino', F: 'Femenino' }[String(x).trim().toUpperCase()] || 'No Aplica');
  const nz = (v, e) => { const k = norm(v); if (!k || k === 'NO APLICA' || !/[A-Z]/.test(k)) return e; return CANON[k] || (dict[k] ? fixConn(dict[k]) : titleCase(v)); };

  const cleanAirEnco = v => {
    const k = norm(v);
    if (!k || k === 'NO APLICA' || k === 'TODOS' || k === 'SIN INFORMACION' || k === '0' || k === '-') return 'Sin Informacion';
    return CANON[k] || (dict[k] ? fixConn(dict[k]) : titleCase(v));
  };
  const cleanRemDest = (v, fallback) => {
    const k = norm(v);
    if (!k || k === 'NO APLICA' || k === 'TODOS' || k === 'SIN INFORMACION' || k === '0' || k === '-' || k === norm(fallback)) return fallback;
    return CANON[k] || (dict[k] ? fixConn(dict[k]) : titleCase(v));
  };

  const dbRows = [], detRows = [];
  const ids = [...incById.keys()].sort((a, b) => num(a) - num(b));
  let corr = startCorrelativo;
  for (const id of ids) {
    const i = incById.get(id);
    const ss = susBy.get(id) || [null];
    const dd = detBy.get(id) || [];
    const d0 = dd[0];
    const modalidad = MODALIDAD[i.INCA_MODALIDAD] || (warnings.push(`El Id ${id} trae una modalidad que no conozco ("${i.INCA_MODALIDAD}"). Se colocó "Sin Informacion".`), 'Sin Informacion');
    const base = s => {
      const sustNorm = s ? norm(s.DESC_TIPO_SUSTANCIA) : '';
      const isZeroKg = sustNorm.includes('HOJA') || sustNorm.includes('SEMILLA');
      return {
        pres: s ? T(s.INCA_SUS_PRESENT) : 'Sin Informacion',
        sust: s ? T(s.DESC_TIPO_SUSTANCIA) : 'Sin Informacion',
        uni: s ? num(s.INCA_SUS_NRO_UNI) : 0,
        modus: s ? T(s.INCA_SUS_MODUS) : 'Sin Informacion',
        hall: s ? T(s.INCA_SUS_HALLAZGO) : 'Sin Informacion',
        aerea: s ? cleanAirEnco(s.INCA_SUS_AEREA) : 'Sin Informacion',
        enco: s ? cleanAirEnco(s.INCA_SUS_ENCOMI) : 'Sin Informacion',
        rem: s ? cleanRemDest(s.INCA_SUS_REMITENTE, 'Sin Remitente') : 'Sin Remitente',
        dest: s ? cleanRemDest(s.INCA_SUS_DESTINATA, 'Sin Destinatario') : 'Sin Destinatario',
        pto: s ? num(s.INCA_SUS_PTO_CONT) : 0,
        origen: s ? ED(s.INCA_SUS_ORIGEN) : 'No Aplica',
        destino: s ? ED(s.INCA_SUS_DESTINO) : 'No Aplica',
        peso: (s && !isZeroKg) ? num(s.INCA_SUS_CANTIDAD) : 0,
      };
    };
    const orgn = T(i.GRUORG_DESCRIPCION);
    const opmil = T(i.INCA_OPE_MILITAR, { na: 'No Aplica' });
    const estado = EST(i.EST_DESCRIPCION);
    const mun = MUN(i.MUN_DESCRIPCION);
    const par = PAR(i.PAR_DESCRIPCION, estado, mun);
    const cuad = quad(i.CUA_DESCRIPCION);
    for (const s of ss) {
      const c = common(i, s, estado), b = base(s);
      dbRows.push([c.serial, num(id), b.pres, b.sust, b.uni, b.modus, b.hall, c.proc, b.aerea, b.enco, b.rem, b.dest, c.forma, b.pto, orgn, num(i.COD_UNIDAD), cuad, b.origen, b.destino, b.peso, d0 ? sexo(d0.INCA_DETE_SEXO) : 'No Aplica', d0 ? num(d0.INCA_DETE_EDAD) : 0, c.estado, mun, par, modalidad, 1, c.y, c.m, c.d, opmil, c.g.Latitud_E, c.g.Longitud_E, 'Venezuela', LAT_P, LON_P, c.g.Ubicacion, c.medio]);
    }
    // Detenidos de procedimientos con varios tipos de droga: solo se colocan los datos de la PRIMERA sustancia
    const s0 = ss[0], c0 = common(i, s0, estado), b0 = base(s0);
    const existingCorrs = detCorrById && detCorrById.get(num(id));
    for (let di = 0; di < dd.length; di++) {
      const d = dd[di];
      let assignedCorr;
      if (existingCorrs && existingCorrs[di] !== undefined) {
        assignedCorr = existingCorrs[di];
      } else {
        corr++;
        assignedCorr = corr;
      }
      detRows.push([c0.serial, num(id), T(d.TIPO_NACIONALIDAD, { empty: 'No Aplica' }), T(d.NACIO_DESCRIPCION, { empty: 'No Aplica' }), assignedCorr, titleCase(d.INCA_DETE_NOMBRE) || 'Sin Informacion', num(d.INCA_DETE_EDAD), sexo(d.INCA_DETE_SEXO), titleCase(d.DESC_ES_FUNCIONARIO) || 'No', T(d.INCA_DETE_F_ORG, { na: 'No Aplica' }), c0.estado, mun, par, b0.sust, b0.peso, modalidad, orgn, c0.forma, b0.modus, cuad, b0.enco, b0.pres, c0.proc, b0.uni, c0.y, c0.m, c0.d, b0.origen, b0.destino, opmil, c0.g.Latitud_E, c0.g.Longitud_E, 'Venezuela', LAT_P, LON_P, c0.g.Ubicacion, c0.medio]);
    }
  }
  oddQuad.forEach(q => warnings.push(`El Cuadrante de Paz "${q}" vino escrito de forma rara; se colocó "Sin Cuadrante". Revísalo.`));
  return { dbRows, detRows, unknown, warnings, truncated: [...truncated.entries()] };
}

// Verificación automática: revisa que se cumplan TODAS las reglas de normalización sobre las filas generadas.
function selfCheck(dbRows, detRows) {
  const viol = {}; let checked = 0;
  const add = (rule, ex) => { (viol[rule] = viol[rule] || new Set()).add(String(ex)); };
  const badConn = s => String(s).split(' ').some((w, i, a) => i > 0 && (
    (CONNECTORS.has(w.toLowerCase()) && w !== w.toLowerCase()) ||
    (ARTICLES.has(w.toLowerCase()) && a[i - 1].toLowerCase() === 'de' && w !== w.toLowerCase())));
  const scan = (rows, H) => {
    const ix = Object.fromEntries(H.map((h, i) => [h, i]));
    for (const r of rows) {
      checked++;
      const g = n => (ix[n] === undefined ? undefined : r[ix[n]]);
      const par = String(g('Parroquia')), mun = String(g('Municipio')), est = String(g('Estado'));
      if (/(^|\s)(Capital|Secci[oó]n|Urbana)(\s|$)/i.test(par)) add('Parroquia con "Capital / Sección / Urbana"', par);
      if (/bolivariano/i.test(mun) || /^ind[ií]gena/i.test(mun)) add('Municipio con "Bolivariano / Indígena Bolivariano"', mun);
      if (badConn(par) || badConn(mun)) add('Conectores sin minúscula (y, de, del, al, de la/las/los)', `${mun} / ${par}`);
      if (par === 'Bolívar') {
        const e = norm(est);
        if (BOLIVAR_POR_ESTADO[e] || (e === 'SUCRE' && norm(mun) === 'BERMUDEZ')) add('Parroquia "Bolívar" sin renombrar según el estado', `${est} / ${mun}`);
      }
      for (const bad of ['San Antonio del Táchir', 'General Francisco Antonio Vásq', 'Puerto la Cruz']) if (par === bad) add('Parroquia con texto cortado o mal escrito', par);
      for (const f of ['Estado', 'Origen', 'Destino']) if (/^todos$/i.test(String(g(f)))) add(`"Todos" en ${f}`, g(f));
      for (const f of ['Linea_Aerea', 'Empresa_de_Encomienda']) if (g(f) === 'No Aplica') add(`"No Aplica" en ${f}`, g(f));
      if (g('Remitente') === 'No Aplica') add('"No Aplica" en Remitente', 'No Aplica');
      if (g('Destinatario') === 'No Aplica') add('"No Aplica" en Destinatario', 'No Aplica');
      const cu = String(g('Cuadrante_de_Paz'));
      if (/-/.test(cu) || (/^sin cuadrante$/i.test(cu) && cu !== 'Sin Cuadrante')) add('Cuadrante de Paz con guion o mal escrito', cu);
      if (g('Organismo_de_Origen') === 'NO APLICA') add('Organismo_de_Origen en mayúsculas', 'NO APLICA');
      // Validación estricta para medios y formas aéreas
      const medioVal = g('Medio_Transporte_ARQ');
      const formaVal = g('Forma_de_Movilizacion');
      const procVal = g('Procedimiento');
      if ((norm(procVal) === 'AEROPUERTO' || norm(formaVal) === 'VIA AEREA') && medioVal === 'Maritima') {
        add('Procedimiento/Forma aérea clasificada erróneamente como Maritima', `${procVal} / ${formaVal}`);
      }
      if (norm(formaVal) === 'VIA AEREA' && formaVal !== 'Vía Aérea') {
        add('Forma de Movilización "Vía Aérea" mal acentuada', formaVal);
      }
      if (norm(medioVal) === 'AEREA' && medioVal !== 'Aérea') {
        add('Medio_Transporte_ARQ "Aérea" mal acentuada', medioVal);
      }
      for (const f of ['Sustancia', 'Modus_Operandi', 'Procedimiento', 'Forma_de_Movilizacion', 'Organismo', 'Estado', 'Origen', 'Destino']) {
        const v = g(f);
        if (typeof v === 'string' && CANON[norm(v)] && CANON[norm(v)] !== v) add(`Ortografía exigida en ${f}`, `${v} -> ${CANON[norm(v)]}`);
      }
    }
  };
  scan(dbRows, DB_HEADERS); scan(detRows, DET_HEADERS);
  // Detenidos: deben llevar los datos de la primera sustancia de su procedimiento
  const first = new Map();
  for (const r of dbRows) if (!first.has(r[1])) first.set(r[1], r);
  for (const r of detRows) {
    const f = first.get(r[1]); if (!f) continue;
    if (f[3] !== r[13] || f[19] !== r[14] || f[4] !== r[23] || f[2] !== r[21]) add('Detenido sin los datos de la primera sustancia', r[1]);
  }
  return { checked, violations: Object.entries(viol).map(([rule, ex]) => ({ rule, count: ex.size, examples: [...ex].slice(0, 5) })) };
}

module.exports = { DB_HEADERS, DET_HEADERS, readReport, classify, buildDict, transform, selfCheck, norm, titleCase, fixConn };
