'use strict';
const XLSX = require('xlsx');

const MESES = [
  '01-Enero', '02-Febrero', '03-Marzo', '04-Abril',
  '05-Mayo', '06-Junio', '07-Julio', '08-Agosto',
  '09-Septiembre', '10-Octubre', '11-Noviembre', '12-Diciembre'
];

// 27 encabezados oficiales de BD ACTIVIDADES COMPILADA.xlsx
const BD_HEADERS = [
  'Fecha',
  'Fecha_Actividad',
  'Año',
  'Mes',
  'Dia',
  'Hora_Carga_Actividad',
  'Estado',
  'Municipio',
  'Parroquia',
  'Coordinador_Actividad',
  'Espacio_de_Acción',
  'Nivel_Educativo',
  'Tipo_de_Actividad',
  'Observatorios_Escolares',
  'Brigadas_Preventivas',
  'Comités_de_Prevención',
  'Comités_de_Prevención_Parroquial',
  'Población',
  'Actividad',
  'Área_Laboral',
  'Organismo_de_Seguridad',
  'Masculinos',
  'Femeninas',
  'Masculinos_Discapacitados',
  'Femeninas_Discapacitados',
  'Personas_Abordadas',
  'Contador'
];

// 22 encabezados del Prompt Actividades de Prevención
const PROMPT_HEADERS = [
  'Fecha',
  'Año',
  'Mes',
  'Dia',
  'Fecha Actividad',
  'Estado',
  'Municipio',
  'Parroquia',
  'Coordinador Actividad',
  'Espacio de Acción',
  'Nivel Educativo',
  'Tipo de Actividad',
  'Observatorios Escolares',
  'Brigadas Preventivas',
  'Comités de Prevención',
  'Comités de Prevención Parroquial',
  'Población',
  'Actividad',
  'Área Laboral',
  'Organismo de Seguridad',
  'Masculinos',
  'Femeninas'
];

// Anchos exactos de las 27 columnas tomados de BD ACTIVIDADES COMPILADA.xlsx
const BD_COL_WIDTHS = [
  15.13, 18.88, 7.13, 13.5, 6.63, 24.5, 13.5, 22.5, 14, 79.38,
  27.75, 18.63, 23.13, 59.75, 48.13, 61.63, 70.63, 26.88, 14.38, 16.75,
  27.75, 13.75, 13.63, 29, 28.88, 23.25, 12
];

function parseExcelDate(val) {
  if (typeof val === 'number' && !isNaN(val)) return val;
  const s = String(val || '').trim();
  if (!s) return 0;
  let dateSerial = 0;
  const m1 = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})/);
  const m2 = !m1 && s.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
  if (m1) {
    const d = Number(m1[1]), m = Number(m1[2]) - 1, y = Number(m1[3]);
    dateSerial = Math.round(Date.UTC(y, m, d) / 86400000) + 25569;
  } else if (m2) {
    const y = Number(m2[1]), m = Number(m2[2]) - 1, d = Number(m2[3]);
    dateSerial = Math.round(Date.UTC(y, m, d) / 86400000) + 25569;
  }
  if (!dateSerial) return 0;
  const tm = s.match(/(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(a\.?\s*m\.?|p\.?\s*m\.?)?/i);
  if (tm) {
    let hh = Number(tm[1]) || 0;
    const mm = Number(tm[2]) || 0;
    const ss = Number(tm[3]) || 0;
    const ap = (tm[4] || '').toLowerCase();
    if (ap.startsWith('p') && hh < 12) hh += 12;
    else if (ap.startsWith('a') && hh === 12) hh = 0;
    dateSerial += (hh * 3600 + mm * 60 + ss) / 86400;
  }
  return dateSerial;
}

function serialToParts(serial) {
  const days = Math.floor(Number(serial) || 0);
  if (!days) return { year: 2026, monthIdx: 0, mes: '01-Enero', day: 1, text: '' };
  const dt = new Date(Math.round((days - 25569) * 86400 * 1000));
  const year = dt.getUTCFullYear();
  const monthIdx = dt.getUTCMonth();
  const day = dt.getUTCDate();
  const dd = String(day).padStart(2, '0');
  const mm = String(monthIdx + 1).padStart(2, '0');
  return {
    year,
    monthIdx,
    mes: MESES[monthIdx] || '01-Enero',
    day,
    text: `${dd}/${mm}/${year}`
  };
}

function mtToHoraText(mt) {
  const num = Number(mt) || 0;
  const frac = num - Math.floor(num);
  const totalSec = Math.round(frac * 86400) % 86400;
  const hh24 = Math.floor(totalSec / 3600);
  const mm = String(Math.floor((totalSec % 3600) / 60)).padStart(2, '0');
  const ss = String(totalSec % 60).padStart(2, '0');
  const ampm = hh24 >= 12 ? 'p. m.' : 'a. m.';
  return `${String(hh24).padStart(2, '0')}:${mm}:${ss} ${ampm}`;
}

function mtToSecOfDay(mt) {
  const num = Number(mt) || 0;
  const frac = num - Math.floor(num);
  return Math.round(frac * 86400) % 86400;
}

function horaTextToSecOfDay(str) {
  if (typeof str === 'number') return mtToSecOfDay(str);
  const s = String(str || '').trim();
  const m = s.match(/(\d{1,2}):(\d{2}):(\d{2})/);
  if (!m) return -1;
  let hh = Number(m[1]);
  const mm = Number(m[2]);
  const ss = Number(m[3]);
  const isPM = /p/i.test(s);
  const isAM = /a/i.test(s);
  if (isPM && hh < 12) hh += 12;
  if (isAM && hh === 12) hh = 0;
  return hh * 3600 + mm * 60 + ss;
}

const LOWER_WORDS = new Set(['de', 'del', 'la', 'las', 'el', 'los', 'y', 'e', 'en', 'con', 'por', 'para', 'al', 'a']);
const UPPER_ACRONYMS = new Set(['TSU', 'SNA', 'OVD', 'GNB', 'PNB', 'CICPC', 'FANB', 'OSC', 'CPNB', 'ONU', 'MPPRIJP', 'FONA', 'SENADES', 'DPD', 'INASS', 'IDENA']);

function cleanCoordinador(raw) {
  let s = String(raw || '').replace(/\s+/g, ' ').trim();
  if (!s) return { val: 'Sin Información', fixed: false };
  const orig = s;
  // Convert words carefully to Title Case while preserving acronyms & titles
  const words = s.split(' ');
  const out = words.map((w, idx) => {
    const cleanW = w.replace(/[.,;:]/g, '');
    const upperW = cleanW.toUpperCase();
    if (UPPER_ACRONYMS.has(upperW)) {
      return w.toUpperCase();
    }
    if (/^(tsu|lcdo|lcda|prof|profa|dr|dra|abg|ing|msc|esp)\.?$/i.test(w)) {
      const base = cleanW.charAt(0).toUpperCase() + cleanW.slice(1).toLowerCase();
      return w.endsWith('.') ? base + '.' : base;
    }
    if (idx > 0 && LOWER_WORDS.has(w.toLowerCase())) {
      return w.toLowerCase();
    }
    // Handle comma-attached words like "Aponte,"
    return w.replace(/[A-Za-zÁÉÍÓÚÜÑáéíóúüñ]+/g, part => {
      if (UPPER_ACRONYMS.has(part.toUpperCase())) return part.toUpperCase();
      if (idx > 0 && LOWER_WORDS.has(part.toLowerCase())) return part.toLowerCase();
      return part.charAt(0).toUpperCase() + part.slice(1).toLowerCase();
    });
  });
  const res = out.join(' ');
  return { val: res, fixed: res !== orig };
}

function normalizeMunicipio(estado, rawMun) {
  const m = String(rawMun || '').replace(/\s+/g, ' ').trim();
  if (!m) return { val: 'No Aplica', fixed: false };
  if (/^bolivariano\s+libertador$/i.test(m) || (estado === 'Distrito Capital' && /libertador/i.test(m))) {
    return { val: 'Libertador', fixed: m !== 'Libertador' };
  }
  return { val: m, fixed: false };
}

function normalizeParroquia(rawPar) {
  if (rawPar === 46045 || String(rawPar).trim() === '46045') {
    return { val: '23 de Enero', fixed: true };
  }
  const p = String(rawPar || '').replace(/\s+/g, ' ').trim();
  if (!p) return { val: 'No Aplica', fixed: false };
  if (/^23\s+de\s+enero$/i.test(p)) {
    return { val: '23 de Enero', fixed: p !== '23 de Enero' };
  }
  return { val: p, fixed: false };
}

function normalizePoblacion(rawPob) {
  const p = String(rawPob || '').replace(/\s+/g, ' ').trim();
  if (!p) return { val: 'No Aplica', fixed: false };
  if (/j[oó]venes en conflicto con la ley/i.test(p)) {
    return { val: 'Jóvenes en Conflicto con la Ley', fixed: p !== 'Jóvenes en Conflicto con la Ley' };
  }
  if (/adulto privado de libertad/i.test(p)) {
    return { val: 'Adulto Privado de Libertad', fixed: p !== 'Adulto Privado de Libertad' };
  }
  return { val: p, fixed: false };
}

function normalizeOrganismo(rawOrg) {
  const o = String(rawOrg || '').replace(/\s+/g, ' ').trim();
  if (!o) return { val: 'No Aplica', fixed: false };
  const u = o.toUpperCase();
  if (u.includes('GUARDIA NACIONAL') || u === 'FANB - GNB' || u === 'GNB') {
    return { val: 'FANB - GNB', fixed: o !== 'FANB - GNB' };
  }
  if (u.includes('POLICIA NACIONAL') || u.includes('POLICÍA NACIONAL') || u === 'PNB') {
    return { val: 'PNB', fixed: o !== 'PNB' };
  }
  if (u === 'POLICIA ESTADAL' || u === 'POLICÍA ESTADAL') {
    return { val: 'POLICÍA ESTADAL', fixed: o !== 'POLICÍA ESTADAL' };
  }
  if (u === 'POLICIA MUNICIPAL' || u === 'POLICÍA MUNICIPAL') {
    return { val: 'POLICÍA MUNICIPAL', fixed: o !== 'POLICÍA MUNICIPAL' };
  }
  if (u === 'FANB - AVIACION' || u === 'FANB - AVIACIÓN') {
    return { val: 'FANB - AVIACIÓN', fixed: o !== 'FANB - AVIACIÓN' };
  }
  if (u === 'FANB - EJERCITO' || u === 'FANB - EJÉRCITO') {
    return { val: 'FANB - EJERCITO', fixed: o !== 'FANB - EJERCITO' };
  }
  if (u === 'PROTECCION CIVIL' || u === 'PROTECCIÓN CIVIL') {
    return { val: 'PROTECCIÓN CIVIL', fixed: o !== 'PROTECCIÓN CIVIL' };
  }
  return { val: u, fixed: o !== u };
}

function getVenezuelaTimeInfo() {
  const nowVeMs = Date.now() - 4 * 3600 * 1000;
  const dt = new Date(nowVeMs);
  const year = dt.getUTCFullYear();
  const monthIdx = dt.getUTCMonth();
  const day = dt.getUTCDate();
  const hh24 = dt.getUTCHours();
  const mm = String(dt.getUTCMinutes()).padStart(2, '0');
  const ss = String(dt.getUTCSeconds()).padStart(2, '0');
  const ampm = hh24 >= 12 ? 'p. m.' : 'a. m.';
  const ddStr = String(day).padStart(2, '0');
  const mmStr = String(monthIdx + 1).padStart(2, '0');
  const todayVeSerial = Math.round(Date.UTC(year, monthIdx, day) / 86400000) + 25569;
  const cutoffFecha = todayVeSerial - 1;
  return {
    todayVeSerial,
    cutoffFecha,
    todayText: `${ddStr}/${mmStr}/${year}`,
    horaActualText: `${String(hh24).padStart(2, '0')}:${mm}:${ss} ${ampm}`,
    cutoffFechaText: serialToParts(cutoffFecha).text
  };
}

function readBaseActividades(basePath) {
  const wb = XLSX.readFile(basePath, { cellStyles: false, cellHTML: false, cellFormula: false, cellNF: false });
  const sheetName = wb.SheetNames.find(n => /BD_ACTIVIDADES/i.test(n)) || wb.SheetNames[0];
  const ws = wb.Sheets[sheetName];
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });

  let rowsBD = 0;
  let maxFecha = 0;
  let maxFechaAct = 0;
  let lastRow = null;
  const tailInfos = [];
  const signatures = new Set();

  const { cutoffFecha } = getVenezuelaTimeInfo();

  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r || !r.some(x => x !== '')) continue;
    const f = parseExcelDate(r[0]);
    const fa = parseExcelDate(r[1]);
    // Ignore any row in local base that is beyond yesterday's cutoff date
    if (f > cutoffFecha) continue;
    const sec = horaTextToSecOfDay(r[5]);
    const est = String(r[6] || '').trim().toLowerCase();
    const masc = Number(r[21]) || 0;
    const fem = Number(r[22]) || 0;
    rowsBD++;
    if (f > maxFecha) maxFecha = f;
    if (fa > maxFechaAct) maxFechaAct = fa;
    lastRow = r;

    if (sec >= 0) {
      // Allow ±1 second tolerance in signature matching
      for (const ds of [-1, 0, 1]) {
        signatures.add(`${sec + ds}|${est}|${masc}|${fem}`);
      }
    }
    tailInfos.push({
      fecha: f,
      fechaText: serialToParts(f).text,
      fechaAct: fa,
      hora: String(r[5] || '').trim(),
      sec,
      estado: String(r[6] || '').trim(),
      municipio: String(r[7] || '').trim(),
      coordinador: String(r[9] || '').trim(),
      masc,
      fem
    });
    if (tailInfos.length > 60) tailInfos.shift();
  }

  const lastInfo = tailInfos.length ? tailInfos[tailInfos.length - 1] : null;

  return {
    sheetName,
    rowsBD,
    maxFecha,
    maxFechaAct,
    lastInfo,
    tailInfos,
    signatures
  };
}

function transformRespuestas(respPath, baseInfo) {
  const wb = XLSX.readFile(respPath, { cellStyles: false, cellHTML: false, cellFormula: false, cellNF: false });
  const sheetName = wb.SheetNames.find(n => /respuestas/i.test(n)) || wb.SheetNames[0];
  const ws = wb.Sheets[sheetName];
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
  if (!rows.length) throw new Error('El archivo de respuestas está vacío.');

  const headers = rows[0].map(h => String(h || '').trim());

  // Identify column groups dynamically
  const munCols = [];
  const parCols = [];
  const tipoActCols = [];
  const comitePrevCols = [];

  headers.forEach((h, i) => {
    if (/^municipio(\s+\d+)?$/i.test(h)) munCols.push(i);
    else if (/^parroquias?(\s+\d+)?$/i.test(h)) parCols.push(i);
    else if (/^tipo de actividad/i.test(h)) tipoActCols.push(i);
    else if (/^comit[eé]s de prevenci[oó]n(\s+\d+)?$/i.test(h)) comitePrevCols.push(i);
  });

  // Fallback to known indices if headers were renamed
  if (!munCols.length) munCols.push(3,4,5,6,7,8,9,10,11,12,13,14,16,17,19,20,21,22,23,24,25,26,27,28);
  if (!parCols.length) parCols.push(15, 18);
  if (!tipoActCols.length) tipoActCols.push(33,34,36,38,40,44,46,48,51,53,54,55);
  if (!comitePrevCols.length) comitePrevCols.push(39,47,49,52);

  // Filter non-empty data rows
  const validRows = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r || !r.some((x, idx) => idx > 0 && x !== '')) continue;
    validRows.push({ excelRow: i + 1, raw: r });
  }

  // Determine the cutoff date ("fecha de corte") strictly from the real Venezuela clock (UTC-4):
  // If today is day 22 (22/11/2026), cutoffFecha is day 21 (21/11/2026) up to 23:59:59,
  // and ONLY activities uploaded on day 22 (>= todayVeSerial) are painted RED ("de este día") and excluded.
  const veClock = getVenezuelaTimeInfo();
  const todayVeSerial = veClock.todayVeSerial;
  const cutoffFecha = veClock.cutoffFecha;
  const cutoffFechaText = veClock.cutoffFechaText;
  const excludedFechaText = veClock.todayText;

  // Find exact cutoff index in validRows matching baseInfo.lastInfo (restricted to rows <= cutoffFecha)
  let cutoffIdx = -1;
  if (baseInfo) {
    const candidates = (baseInfo.tailInfos && baseInfo.tailInfos.length)
      ? baseInfo.tailInfos.filter(t => t.fecha <= cutoffFecha)
      : (baseInfo.lastInfo ? [baseInfo.lastInfo] : []);
    const li = candidates.length ? candidates[candidates.length - 1] : baseInfo.lastInfo;
    if (li) {
      for (let i = validRows.length - 1; i >= 0; i--) {
        const r = validRows[i].raw;
        const mt = Number(r[1]) || parseExcelDate(r[1]);
        const f = Math.floor(mt);
        if (f > cutoffFecha) continue;
        const sec = mtToSecOfDay(mt);
        const est = String(r[2] || '').trim().toLowerCase();
        const masc = Number(r[56]) || 0;
        const fem = Number(r[57]) || 0;
        if (Math.abs(sec - li.sec) <= 2 && est === li.estado.toLowerCase() && masc === li.masc && fem === li.fem) {
          cutoffIdx = i;
          break;
        }
      }
    }
  }

  // Determine the dominant (current) month of the cutoff date
  let currentMonthIdx = -1;
  let currentYear = 2026;
  if (cutoffFecha > 0) {
    const p = serialToParts(cutoffFecha);
    currentMonthIdx = p.monthIdx;
    currentYear = p.year;
  }

  const bdRows = [];
  const newBdRows = [];
  const promptRows = [];
  const marks = []; // 'existing' | 'new' | 'late' | 'today'
  const lateList = [];
  const todayList = [];

  let fixedMunCount = 0;
  let fixedParCount = 0;
  let fixedOrgCount = 0;
  let fixedCoordCount = 0;
  let fixedPobCount = 0;
  let multiTipoJoinedCount = 0;

  let newMasc = 0, newFem = 0;
  let todayMasc = 0, todayFem = 0;
  const newByEstado = {};
  const newByEspacio = {};

  for (let i = 0; i < validRows.length; i++) {
    const { excelRow, raw } = validRows[i];
    const mt = Number(raw[1]) || parseExcelDate(raw[1]);
    const fecha = Math.floor(mt);
    const fechaAct = Math.floor(parseExcelDate(raw[30])) || fecha;

    const partsAct = serialToParts(fechaAct);
    const partsCarga = serialToParts(fecha);
    const horaCarga = mtToHoraText(mt);

    const estado = String(raw[2] || '').replace(/\s+/g, ' ').trim() || 'No Aplica';

    // Consolidate Municipio (24 cols -> 1)
    let rawMun = '';
    for (const c of munCols) {
      if (raw[c] !== '' && raw[c] !== null && raw[c] !== undefined) {
        rawMun = raw[c];
        break;
      }
    }
    const munObj = normalizeMunicipio(estado, rawMun);
    if (munObj.fixed) fixedMunCount++;

    // Consolidate Parroquia (2 cols -> 1)
    let rawPar = '';
    for (const c of parCols) {
      if (raw[c] !== '' && raw[c] !== null && raw[c] !== undefined) {
        rawPar = raw[c];
        break;
      }
    }
    const parObj = normalizeParroquia(rawPar);
    if (parObj.fixed) fixedParCount++;

    // Clean Coordinador
    const coordObj = cleanCoordinador(raw[29]);
    if (coordObj.fixed) fixedCoordCount++;

    const espacio = String(raw[31] || '').replace(/\s+/g, ' ').trim() || 'No Aplica';
    const nivelEdu = String(raw[32] || '').replace(/\s+/g, ' ').trim() || 'No Aplica';

    // Consolidate Tipo de Actividad (12 cols -> 1)
    const tipos = [];
    for (const c of tipoActCols) {
      const v = String(raw[c] || '').replace(/\s+/g, ' ').trim();
      if (v) tipos.push(v);
    }
    const uniqueTipos = [...new Set(tipos)];
    if (uniqueTipos.length > 1) multiTipoJoinedCount++;
    const tipoActividad = uniqueTipos.length ? uniqueTipos.join(' / ') : 'No Aplica';

    const obsEscolares = String(raw[35] || '').replace(/\s+/g, ' ').trim() || 'No Aplica';
    const brigadas = String(raw[37] || '').replace(/\s+/g, ' ').trim() || 'No Aplica';

    // Consolidate Comités de Prevención (4 cols -> 1)
    let comitePrev = 'No Aplica';
    for (const c of comitePrevCols) {
      const v = String(raw[c] || '').replace(/\s+/g, ' ').trim();
      if (v) { comitePrev = v; break; }
    }

    const comiteParr = String(raw[41] || '').replace(/\s+/g, ' ').trim() || 'No Aplica';

    const pobObj = normalizePoblacion(raw[42]);
    if (pobObj.fixed) fixedPobCount++;

    const actividadPen = String(raw[43] || '').replace(/\s+/g, ' ').trim() || 'Sin Información';
    const areaLaboral = String(raw[45] || '').replace(/\s+/g, ' ').trim() || 'No Aplica';

    const orgObj = normalizeOrganismo(raw[50]);
    if (orgObj.fixed) fixedOrgCount++;

    const masc = Number(raw[56]) || 0;
    const fem = Number(raw[57]) || 0;
    const mascDisc = 0;
    const femDisc = 0;
    const abordadas = masc + fem;
    const contador = 1;

    // Determine whether this row is Existing, Today (ROJO - excluded), New (VERDE), or New-Late (AMARILLO)
    let status = 'new';
    if (fecha > cutoffFecha) {
      status = 'today';
    } else if (cutoffIdx >= 0) {
      if (i <= cutoffIdx) status = 'existing';
    } else if (baseInfo && baseInfo.signatures && baseInfo.signatures.size > 0) {
      const sec = mtToSecOfDay(mt);
      const sig = `${sec}|${estado.toLowerCase()}|${masc}|${fem}`;
      if (baseInfo.signatures.has(sig)) status = 'existing';
    }

    if (status === 'today') {
      todayMasc += masc;
      todayFem += fem;
      todayList.push({
        filaResp: excelRow,
        fechaCarga: partsCarga.text,
        horaCarga,
        fechaAct: partsAct.text,
        estado,
        municipio: munObj.val,
        coordinador: coordObj.val,
        espacio,
        abordadas,
        why: `Cargada el día ${partsCarga.text} a las ${horaCarga} (fuera del corte del ${cutoffFechaText}). NO se copia hoy.`
      });
    } else if (status === 'new') {
      // Check if it belongs to a previous month (e.g. October activity uploaded in November)
      const isPreviousMonth = (partsAct.year < currentYear) || (partsAct.year === currentYear && partsAct.monthIdx < currentMonthIdx);
      if (isPreviousMonth) {
        status = 'late';
        lateList.push({
          filaResp: excelRow,
          fechaCarga: partsCarga.text,
          fechaAct: partsAct.text,
          mesAct: partsAct.mes,
          estado,
          municipio: munObj.val,
          coordinador: coordObj.val,
          espacio,
          abordadas,
          why: `Cargada el ${partsCarga.text}, pero realizada el ${partsAct.text} (${partsAct.mes}). Corresponde a un mes anterior.`
        });
      }
      newMasc += masc;
      newFem += fem;
      newByEstado[estado] = (newByEstado[estado] || 0) + 1;
      newByEspacio[espacio] = (newByEspacio[espacio] || 0) + 1;
    }

    marks.push(status);

    const row27 = [
      fecha,
      fechaAct,
      partsAct.year,
      partsAct.mes,
      partsAct.day,
      horaCarga,
      estado,
      munObj.val,
      parObj.val,
      coordObj.val,
      espacio,
      nivelEdu,
      tipoActividad,
      obsEscolares,
      brigadas,
      comitePrev,
      comiteParr,
      pobObj.val,
      actividadPen,
      areaLaboral,
      orgObj.val,
      masc,
      fem,
      mascDisc,
      femDisc,
      abordadas,
      contador
    ];

    bdRows.push(row27);
    // ONLY 'new' and 'late' (within cutoffFecha) go to NUEVAS_PARA_COPIAR and Google Drive!
    // 'today' (ROJO) is explicitly excluded so activities of day 21 are not copied on day 20's cutoff.
    if (status === 'new' || status === 'late') {
      newBdRows.push({ row: row27, status });
    }

    // 22-column row matching the user's Prompt Actividades de Prevención
    const row22 = [
      fecha,
      partsAct.year,
      partsAct.mes,
      partsAct.day,
      fechaAct,
      estado,
      munObj.val,
      parObj.val,
      coordObj.val,
      espacio,
      nivelEdu,
      tipoActividad,
      obsEscolares,
      brigadas,
      comitePrev,
      comiteParr,
      pobObj.val,
      actividadPen,
      areaLaboral,
      orgObj.val,
      masc,
      fem
    ];
    promptRows.push(row22);
  }

  const existingCount = marks.filter(m => m === 'existing').length;
  const newGreenCount = marks.filter(m => m === 'new').length;
  const newLateCount = marks.filter(m => m === 'late').length;
  const todayRedCount = marks.filter(m => m === 'today').length;
  const totalNewCount = newGreenCount + newLateCount;

  return {
    bdRows,
    newBdRows,
    promptRows,
    marks,
    lateList,
    todayList,
    stats: {
      totalResp: validRows.length,
      existingCount,
      newGreenCount,
      newLateCount,
      todayRedCount,
      totalNewCount,
      cutoffFechaText,
      excludedFechaText,
      horaActualText: veClock.horaActualText,
      cutoffExcelRow: cutoffIdx >= 0 ? validRows[cutoffIdx].excelRow : null,
      newMasc,
      newFem,
      newAbordadas: newMasc + newFem,
      todayMasc,
      todayFem,
      todayAbordadas: todayMasc + todayFem,
      newByEstado,
      newByEspacio,
      fixedMunCount,
      fixedParCount,
      fixedOrgCount,
      fixedCoordCount,
      fixedPobCount,
      multiTipoJoinedCount
    }
  };
}

module.exports = {
  BD_HEADERS,
  PROMPT_HEADERS,
  BD_COL_WIDTHS,
  readBaseActividades,
  transformRespuestas,
  parseExcelDate,
  serialToParts,
  horaTextToSecOfDay
};

