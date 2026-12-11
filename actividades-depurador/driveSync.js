'use strict';
const fs = require('fs');
const path = require('path');
const XLSX = require('xlsx');

const DEFAULT_DRIVE_CONFIG = {
  webAppUrl: process.env.OVD_DRIVE_WEBAPP_URL || '',
  minAllowedId: 40000,
  bases: {
    actividadesCompilada: {
      name: 'BD ACTIVIDADES COMPILADA',
      id: '',
      sheet: 'BD_ACTIVIDADES'
    },
    actividadesRespuestas: {
      name: 'ACTIVIDADES DE PREVENCIÓN EJECUTADAS (respuestas)',
      id: '',
      sheet: 'Respuestas de formulario 1'
    }
  }
};

function loadDriveConfig(appDir) {
  const candidates = [
    path.join(appDir, 'codigo_fuente (No Tocar)', 'drive_config.json'),
    path.join(appDir, 'drive_config.json'),
    path.join(appDir, '..', 'drive_config.json'),
    path.join(appDir, '..', '..', 'drive_config.json')
  ];
  for (const p of candidates) {
    try {
      if (fs.existsSync(p)) {
        return JSON.parse(fs.readFileSync(p, 'utf8'));
      }
    } catch (_) {}
  }
  return DEFAULT_DRIVE_CONFIG;
}

async function requestAppsScript(urlStr, method = 'GET', bodyObj = null) {
  const opts = {
    method,
    redirect: 'follow',
    headers: bodyObj ? { 'Content-Type': 'application/json; charset=utf-8' } : {},
    body: bodyObj ? JSON.stringify(bodyObj) : undefined,
    signal: AbortSignal.timeout ? AbortSignal.timeout(300000) : undefined
  };
  const res = await fetch(urlStr, opts);
  const text = await res.text();
  try {
    return JSON.parse(text);
  } catch (e) {
    throw new Error('Respuesta no válida de Google Drive: ' + text.slice(0, 180));
  }
}

function getSyncedActStatePath(appDir) {
  return path.join(appDir, 'codigo_fuente (No Tocar)', 'synced_act_state.json');
}

function loadSyncedActState(appDir) {
  try {
    const p = getSyncedActStatePath(appDir);
    if (fs.existsSync(p)) return JSON.parse(fs.readFileSync(p, 'utf8'));
  } catch (_) {}
  return { syncedInitialState: false };
}

function saveSyncedActState(appDir) {
  try {
    fs.writeFileSync(getSyncedActStatePath(appDir), JSON.stringify({ syncedInitialState: true }, null, 2));
  } catch (_) {}
}

const { parseExcelDate, horaTextToSecOfDay } = require('./core.js');

async function syncActividadesDrive(appDir, newBdRowsToPush, logFn) {
  const cfg = loadDriveConfig(appDir);
  if (!cfg || !cfg.webAppUrl || !cfg.webAppUrl.trim()) {
    return { configured: false };
  }
  const url = cfg.webAppUrl.trim();
  const target = (cfg.bases && cfg.bases.actividadesCompilada) || {
    name: 'BD ACTIVIDADES COMPILADA',
    id: ''
  };

  if (!newBdRowsToPush || !newBdRowsToPush.length) {
    if (logFn) logFn(`  │   ✓ Google Drive (${target.name}): Ya está 100% al día (0 actividades nuevas por subir).`);
    return { configured: true, ok: true, addedAct: 0 };
  }

  // Consultar primero hasta qué fecha/hora llegó Google Drive para jamás duplicar si el Excel local está atrasado
  let rowsForDrive = newBdRowsToPush;
  try {
    const sep = url.includes('?') ? '&' : '?';
    const tailRes = await requestAppsScript(`${url}${sep}action=getActividadesTail`, 'GET');
    if (tailRes && tailRes.ok && Array.isArray(tailRes.lastCompRow) && tailRes.lastCompRow.length >= 6) {
      const drvFecha = Math.floor(parseExcelDate(tailRes.lastCompRow[0]));
      const drvSec = horaTextToSecOfDay(tailRes.lastCompRow[5]);
      if (drvFecha > 40000) {
        rowsForDrive = newBdRowsToPush.filter(x => {
          const r = x.row || x;
          const rFecha = Math.floor(Number(r[0]) || parseExcelDate(r[0]));
          if (rFecha > drvFecha) return true;
          if (rFecha < drvFecha) return false;
          const rSec = horaTextToSecOfDay(r[5]);
          return drvSec >= 0 ? (rSec > drvSec + 1) : true;
        });
      }
    }
  } catch (_) {}

  if (!rowsForDrive.length) {
    if (logFn) logFn(`  │   ✓ Google Drive (${target.name}): Ya está 100% al día con el último corte (0 filas nuevas por subir).`);
    return { configured: true, ok: true, addedAct: 0 };
  }

  if (logFn) logFn(`  │   ⏳ Sincronizando en vivo con ${target.name} en Google Drive (${rowsForDrive.length} nuevas)...`);
  try {
    const res = await requestAppsScript(url, 'POST', {
      action: 'syncActividadesBase',
      spreadsheetId: target.id,
      rows: rowsForDrive.map(x => {
        const r = (x.row || x).slice();
        // Proteger Mes ("11-Noviembre") y Parroquias como "23 de Enero" para que Google Sheets no los convierta en fecha
        if (typeof r[3] === 'string' && !r[3].startsWith("'")) r[3] = "'" + r[3];
        if (typeof r[8] === 'string' && /^\d/.test(r[8]) && !r[8].startsWith("'")) r[8] = "'" + r[8];
        return r;
      })
    });
    if (!res || !res.ok) {
      const errMsg = (res && res.error) || 'Error desconocido';
      if (logFn) logFn(`  │       ✖ Error en ${target.name}: ${errMsg}`);
      return { configured: true, ok: false, error: errMsg };
    }
    if (logFn) logFn(`  │       ✓ ${target.name} actualizada en Drive: +${res.addedAct} actividades nuevas (Total: ${res.totalRowsAfter})`);
    saveSyncedActState(appDir);
    return { configured: true, ok: true, addedAct: res.addedAct, totalRowsAfter: res.totalRowsAfter };
  } catch (err) {
    if (logFn) logFn(`  │       ✖ No se pudo conectar con ${target.name}: ${err.message}`);
    return { configured: true, ok: false, error: err.message };
  }
}

async function autoDownloadActividadesRespuestas(appDir, inDir, logFn) {
  const cfg = loadDriveConfig(appDir);
  const respCfg = (cfg && cfg.bases && cfg.bases.actividadesRespuestas) || DEFAULT_DRIVE_CONFIG.bases.actividadesRespuestas;
  const sheetId = respCfg && respCfg.id;
  if (!sheetId) return { ok: false, reason: 'Sin ID de hoja de respuestas configurado' };

  const outFileName = 'ACTIVIDADES DE PREVENCIÓN EJECUTADAS (respuestas).xlsx';
  const outPath = path.join(inDir, outFileName);
  const t0 = Date.now();

  if (logFn) {
    logFn('  │   ☁️  Conectando en vivo a Google Drive para descargar respuestas del formulario...');
  }

  // Vía 1: Descarga directa del .xlsx desde Google Sheets (si el archivo tiene acceso de lector por enlace)
  try {
    const exportUrl = `https://docs.google.com/spreadsheets/d/${sheetId}/export?format=xlsx`;
    const res = await fetch(exportUrl, {
      redirect: 'follow',
      signal: AbortSignal.timeout ? AbortSignal.timeout(45000) : undefined
    });
    if (res.ok) {
      const buf = Buffer.from(await res.arrayBuffer());
      if (buf.length > 2000 && buf[0] === 0x50 && buf[1] === 0x4B) {
        fs.writeFileSync(outPath, buf);
        const sec = ((Date.now() - t0) / 1000).toFixed(1);
        if (logFn) logFn(`  │   ✓ Respuestas descargadas directo de Google Drive en ${sec}s (${(buf.length / 1048576).toFixed(2)} MB)`);
        return { ok: true, method: 'direct', path: outPath };
      }
    }
  } catch (_) {}

  // Vía 2: Descarga vía Puente Google Apps Script (funciona con archivo 100% privado)
  const url = cfg && cfg.webAppUrl && cfg.webAppUrl.trim();
  if (url) {
    try {
      const sep = url.includes('?') ? '&' : '?';
      const bridgeUrl = `${url}${sep}action=getActividadesRespuestas&spreadsheetId=${encodeURIComponent(sheetId)}`;
      const res = await requestAppsScript(bridgeUrl, 'GET');
      if (res && res.ok && Array.isArray(res.rows) && res.rows.length > 1) {
        const wb = XLSX.utils.book_new();
        const ws = XLSX.utils.aoa_to_sheet(res.rows);
        XLSX.utils.book_append_sheet(wb, ws, res.sheetName || respCfg.sheet || 'Respuestas de formulario 1');
        XLSX.writeFile(wb, outPath);
        const sec = ((Date.now() - t0) / 1000).toFixed(1);
        if (logFn) logFn(`  │   ✓ Respuestas descargadas vía Puente Drive en ${sec}s (${(res.rows.length - 1).toLocaleString('es-VE')} filas)`);
        return { ok: true, method: 'bridge', path: outPath, rows: res.rows.length - 1 };
      }
    } catch (_) {}
  }

  if (logFn) {
    logFn('  │   ⚠️ Descarga automática pendiente de permiso en Drive; usando archivo local en Reportes...');
  }
  return { ok: false, reason: 'Requiere acceso de lectura por enlace o actualizar el Apps Script' };
}

module.exports = {
  loadDriveConfig,
  requestAppsScript,
  syncActividadesDrive,
  autoDownloadActividadesRespuestas,
  loadSyncedActState,
  saveSyncedActState
};
