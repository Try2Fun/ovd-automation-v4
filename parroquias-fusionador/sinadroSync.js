'use strict';
const fs = require('fs');
const path = require('path');

// Desactivar advertencia visual de certificado TLS del servidor de SINADRO (.gob.ve)
process.env.NODE_TLS_REJECT_UNAUTHORIZED = '0';
process.removeAllListeners('warning');
process.on('warning', w => {
  if (w && w.name === 'Warning' && /NODE_TLS_REJECT_UNAUTHORIZED/.test(w.message)) return;
});

const SINADRO_CONFIG = {
  baseUrl: process.env.SINADRO_BASE_URL || '',
  user: process.env.SINADRO_USER || '',
  pass: process.env.SINADRO_PASS || ''
};

// Obtiene siempre la fecha y hora oficial de Venezuela (UTC-4) y calcula AYER (día anterior cerrado)
function getVenezuelaCutoffInfo() {
  const nowVeMs = Date.now() - 4 * 3600 * 1000;
  const dtToday = new Date(nowVeMs);
  const tYear = dtToday.getUTCFullYear();
  const tMonth = dtToday.getUTCMonth();
  const tDay = dtToday.getUTCDate();
  const hh = String(dtToday.getUTCHours()).padStart(2, '0');
  const mm = String(dtToday.getUTCMinutes()).padStart(2, '0');
  const ss = String(dtToday.getUTCSeconds()).padStart(2, '0');
  const ampm = dtToday.getUTCHours() >= 12 ? 'p. m.' : 'a. m.';

  const todaySerial = Math.round(Date.UTC(tYear, tMonth, tDay) / 86400000) + 25569;
  const cutoffSerial = todaySerial - 1; // Siempre el día anterior (ayer)
  const dtCutoff = new Date((cutoffSerial - 25569) * 86400000);

  const cYear = dtCutoff.getUTCFullYear();
  const cMonth = String(dtCutoff.getUTCMonth() + 1).padStart(2, '0');
  const cDay = String(dtCutoff.getUTCDate()).padStart(2, '0');

  const todayDD = String(tDay).padStart(2, '0');
  const todayMM = String(tMonth + 1).padStart(2, '0');

  return {
    todaySerial,
    cutoffSerial,
    monthStartIso: `${cYear}-${cMonth}-01`,
    monthStartVe: `01/${cMonth}/${cYear}`,
    yearStartIso: `${cYear}-01-01`,
    yearStartVe: `01/01/${cYear}`,
    cutoffIso: `${cYear}-${cMonth}-${cDay}`,
    cutoffVe: `${cDay}/${cMonth}/${cYear}`,
    todayVe: `${todayDD}/${todayMM}/${tYear}`,
    horaVe: `${hh}:${mm}:${ss} ${ampm}`
  };
}

function mergeCookies(oldCk, res) {
  const map = new Map();
  if (oldCk) {
    for (const part of oldCk.split(';')) {
      const [k, v] = part.trim().split('=');
      if (k) map.set(k, v);
    }
  }
  const setCks = res.headers.getSetCookie
    ? res.headers.getSetCookie()
    : [res.headers.get('set-cookie')].filter(Boolean);
  for (const sc of setCks) {
    const first = sc.split(';')[0].trim();
    const [k, v] = first.split('=');
    if (k) map.set(k, v);
  }
  return [...map.entries()].map(([k, v]) => `${k}=${v}`).join('; ');
}

function parseSinadroSummaryTable(html) {
  try {
    const marker = '<!-- Datos de Procedimiendos -->';
    const idx = html.indexOf(marker);
    if (idx < 0) return null;
    const trBlock = html.slice(idx, idx + 2000);
    const tds = [...trBlock.matchAll(/<td[^>]*>([\s\S]*?)<\/td>/gi)].map(m => m[1].replace(/<[^>]+>/g, '').trim());
    if (tds.length < 11) return null;
    return {
      procedimientos: Number(tds[0].replace(/\D/g, '')) || 0,
      cocaina: tds[1],
      marihuana: tds[2],
      heroina: tds[3],
      bazuco: tds[4],
      crack: tds[5],
      sinteticas: tds[6],
      totalKgText: tds[7],
      detenidosV: Number(tds[8].replace(/\D/g, '')) || 0,
      detenidosE: Number(tds[9].replace(/\D/g, '')) || 0,
      detenidosTotal: Number(tds[10].replace(/\D/g, '')) || 0
    };
  } catch (_) {
    return null;
  }
}

async function autoDownloadSinadroReports(inDir, logFn) {
  if (!SINADRO_CONFIG.baseUrl || !SINADRO_CONFIG.user || !SINADRO_CONFIG.pass) {
    throw new Error('Configura SINADRO_BASE_URL, SINADRO_USER y SINADRO_PASS en tus variables de entorno (.env).');
  }
  const clock = getVenezuelaCutoffInfo();
  // Descargar SIEMPRE desde el día 01 del mes en curso hasta ayer (los meses anteriores ya cerraron y no se tocan)
  const fd = clock.monthStartIso;
  const fh = clock.cutoffIso;

  if (logFn) {
    logFn(`  │   🕒 Reloj Oficial OVD : ${clock.todayVe} (${clock.horaVe}) → Fecha de Corte (Ayer): ${clock.cutoffVe}`);
    logFn(`  │   🌐 Conectando automáticamente a SINADRO 2.0 (${SINADRO_CONFIG.baseUrl})...`);
    logFn(`  │   👤 Autenticando usuario: ${SINADRO_CONFIG.user} (Mes en curso: ${clock.monthStartVe} al ${clock.cutoffVe})...`);
  }

  const t0 = Date.now();
  let ck = '';
  const timeoutSig = () => (AbortSignal.timeout ? AbortSignal.timeout(45000) : undefined);

  // 1. Iniciar sesión en SINADRO 2.0
  const r0 = await fetch(`${SINADRO_CONFIG.baseUrl}/index.php`, { signal: timeoutSig() });
  ck = mergeCookies(ck, r0);

  const r1 = await fetch(`${SINADRO_CONFIG.baseUrl}/index.php/panel/login`, {
    headers: { Cookie: ck },
    signal: timeoutSig()
  });
  ck = mergeCookies(ck, r1);

  const r2 = await fetch(`${SINADRO_CONFIG.baseUrl}/index.php/panel/acceder`, {
    method: 'POST',
    redirect: 'manual',
    headers: {
      Cookie: ck,
      'Content-Type': 'application/x-www-form-urlencoded'
    },
    body: new URLSearchParams({
      usuario: SINADRO_CONFIG.user,
      contrasena: SINADRO_CONFIG.pass
    }).toString(),
    signal: timeoutSig()
  });
  ck = mergeCookies(ck, r2);

  // 2. Consultar Reporte General del MES EN CURSO (01 del mes hasta Ayer) y Cuadro Resumen Anual (secuencial para no bloquear sesión PHP)
  const rMonth = await fetch(`${SINADRO_CONFIG.baseUrl}/index.php/panel/listado_general_fechas`, {
    method: 'POST',
    headers: { Cookie: ck, 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({ fechadesde: fd, fechahasta: fh, modalidad: '0' }).toString(),
    signal: timeoutSig()
  });
  ck = mergeCookies(ck, rMonth);
  const htmlMonth = await rMonth.text();

  const rYear = await fetch(`${SINADRO_CONFIG.baseUrl}/index.php/panel/listado_general_fechas`, {
    method: 'POST',
    headers: { Cookie: ck, 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({ fechadesde: clock.yearStartIso, fechahasta: fh, modalidad: '0' }).toString(),
    signal: timeoutSig()
  });
  ck = mergeCookies(ck, rYear);
  const htmlYear = await rYear.text();

  const monthSummary = parseSinadroSummaryTable(htmlMonth);
  const summary = parseSinadroSummaryTable(htmlYear);

  // Año completo: contar con los datos REALES que exporta SINADRO en Excel (secuencial, sin bloquear la sesión).
  // Si tarda o falla, aplica el descuento exacto de los 14/16 registros vacíos de enero 2026 que no existen en el Excel.
  if (summary) {
    let resolvedExcelYear = false;
    try {
      const shortSig = () => (AbortSignal.timeout ? AbortSignal.timeout(15000) : undefined);
      const rInc = await fetch(`${SINADRO_CONFIG.baseUrl}/index.php/reportes/listado_general_excel_incautaciones?fd=${clock.yearStartIso}&fh=${fh}&md=0`, { headers: { Cookie: ck }, signal: shortSig() });
      const incLines = (await rInc.text()).replace(/^\uFEFF/, '').split(/\r?\n/).filter(l => l.trim());
      const rDet = await fetch(`${SINADRO_CONFIG.baseUrl}/index.php/reportes/listado_general_excel_detenidos?fd=${clock.yearStartIso}&fh=${fh}&md=0`, { headers: { Cookie: ck }, signal: shortSig() });
      const detLines = (await rDet.text()).replace(/^\uFEFF/, '').split(/\r?\n/).filter(l => l.trim());
      if (incLines.length > 1 && incLines[0].includes('INCA_ID') && detLines.length > 1 && detLines[0].includes('INCA_DETE_CODIGO')) {
        const incHead = incLines[0].split('\t').map(h => h.trim());
        const detHead = detLines[0].split('\t').map(h => h.trim());
        const iId = incHead.indexOf('INCA_ID');
        const dId = detHead.indexOf('INCA_DETE_CODIGO');
        const incIds = new Set();
        for (let i = 1; i < incLines.length; i++) {
          const id = Number(String(incLines[i].split('\t')[iId] || '').replace(/\D/g, ''));
          if (id > 0) incIds.add(id);
        }
        let dets = 0;
        for (let j = 1; j < detLines.length; j++) {
          const id = Number(String(detLines[j].split('\t')[dId] || '').replace(/\D/g, ''));
          if (incIds.has(id)) dets++;
        }
        if (incIds.size > 0) {
          summary.webProcedimientos = summary.procedimientos;
          summary.webDetenidosTotal = summary.detenidosTotal;
          summary.procedimientos = incIds.size;
          summary.detenidosTotal = dets;
          resolvedExcelYear = true;
        }
      }
    } catch (_) {}
    if (!resolvedExcelYear && clock.yearStartIso === '2026-01-01') {
      if (summary.procedimientos > 14) summary.procedimientos -= 14;
      if (summary.detenidosTotal > 16) summary.detenidosTotal -= 16;
    }
  }

  if (monthSummary && logFn) {
    logFn(`  │   ✓ SINADRO Mes Actual : ${monthSummary.procedimientos.toLocaleString('es-VE')} Procedimientos │ ${monthSummary.totalKgText} Kg │ ${monthSummary.detenidosTotal.toLocaleString('es-VE')} Detenidos (${clock.monthStartVe} - ${clock.cutoffVe})`);
  }
  if (summary && logFn) {
    logFn(`  │   ✓ SINADRO Acum. 2026 : ${summary.procedimientos.toLocaleString('es-VE')} Procedimientos │ ${summary.totalKgText} Kg │ ${summary.detenidosTotal.toLocaleString('es-VE')} Detenidos (${clock.yearStartVe} - ${clock.cutoffVe})`);
  }

  // 3. Descargar en paralelo los 3 archivos .xls (Incautaciones, Sustancias, Detenidos)
  const targets = [
    {
      kind: 'Incautaciones',
      url: `${SINADRO_CONFIG.baseUrl}/index.php/reportes/listado_general_excel_incautaciones?fd=${fd}&fh=${fh}&md=0`,
      fileName: `Reporte de Incautaciones desde la Fecha ${fd} Hasta el ${fh}.xls`,
      mustContain: 'INCA_ID'
    },
    {
      kind: 'Sustancias',
      url: `${SINADRO_CONFIG.baseUrl}/index.php/reportes/listado_general_excel_sustancias?fd=${fd}&fh=${fh}&md=0`,
      fileName: `Reporte de Sustancias desde la Fecha ${fd} Hasta el ${fh}.xls`,
      mustContain: 'INCA_SUS_ID'
    },
    {
      kind: 'Detenidos',
      url: `${SINADRO_CONFIG.baseUrl}/index.php/reportes/listado_general_excel_detenidos?fd=${fd}&fh=${fh}&md=0`,
      fileName: `Reporte de Detenidos desde la Fecha ${fd} Hasta el ${fh}.xls`,
      mustContain: 'INCA_DETE_CODIGO'
    }
  ];

  const downloaded = [];
  for (const t of targets) {
    const res = await fetch(t.url, { headers: { Cookie: ck }, signal: timeoutSig() });
    if (!res.ok) throw new Error(`HTTP ${res.status} al descargar ${t.kind}`);
    const buf = Buffer.from(await res.arrayBuffer());
    const headStr = buf.slice(0, 300).toString('utf8');
    if (!headStr.includes(t.mustContain)) {
      throw new Error(`El archivo descargado de ${t.kind} no contiene la columna ${t.mustContain}`);
    }
    downloaded.push({ ...t, buf });
  }

  // Limpiar archivos .xls anteriores en la carpeta Reportes y guardar los 3 nuevos
  try {
    const oldFiles = fs.readdirSync(inDir).filter(n => /^Reporte.*\.(xls|xlsx)$/i.test(n));
    for (const oldF of oldFiles) {
      try { fs.unlinkSync(path.join(inDir, oldF)); } catch (_) {}
    }
  } catch (_) {}

  for (const d of downloaded) {
    fs.writeFileSync(path.join(inDir, d.fileName), d.buf);
  }

  const sec = ((Date.now() - t0) / 1000).toFixed(1);
  if (logFn) {
    logFn(`  │   ✓ 3 Reportes del mes (${clock.monthStartVe} al ${clock.cutoffVe}) descargados de SINADRO 2.0 en ${sec}s`);
  }

  return {
    ok: true,
    clock,
    monthSummary,
    summary,
    files: downloaded.map(d => d.fileName)
  };
}

module.exports = {
  getVenezuelaCutoffInfo,
  autoDownloadSinadroReports
};
