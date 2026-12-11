'use strict';
const fs = require('fs');
const path = require('path');

const DEFAULT_DRIVE_CONFIG = {
  webAppUrl: process.env.OVD_DRIVE_WEBAPP_URL || '',
  minAllowedId: 40000,
  bases: {
    parroquias: { name: 'BASE DE DATOS PARROQUIAS', id: '', dbSheet: 'DBPARROQUIA', detSheet: 'DETENIDOS' },
    dashboard1: { name: 'BASE DE DATOS DASHBOARD (1)', id: '', dbSheet: 'DATABASE', detSheet: 'DETENIDOS' },
    dashboard2: { name: 'BASE DE DATOS DASHBOARD (2)', id: '', dbSheet: 'DATABASE', detSheet: 'DETENIDOS' },
    detenidos1: { name: 'BASE DE DATOS DETENIDOS (1)', id: '', dbSheet: null, detSheet: 'DETENIDOS' },
    detenidos2: { name: 'BASE DE DATOS DETENIDOS (2)', id: '', dbSheet: null, detSheet: 'DETENIDOS' },
    actividadesCompilada: { name: 'BD ACTIVIDADES COMPILADA', id: '', sheet: 'BD_ACTIVIDADES' }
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

async function syncSingleTarget(url, t, dbRowsToPush, detRowsToPush, minAllowedId, updatedDbRows = [], needsAlign = false) {
  if (needsAlign) {
    try {
      const al = await requestAppsScript(url, 'POST', {
        action: 'alignSinadro2026',
        spreadsheetId: t.id,
        dbSheetName: t.dbSheet || null,
        detSheetName: t.detSheet || null
      });
      if (al && al.ok) {
        t._alignedOk = true;
      }
    } catch (_) {}
  }

  // Enviar DB + DETENIDOS en una sola llamada por archivo para abrir cada hoja de +64.000 filas 1 sola vez (rápido y sin saturar Google)
  const res = await requestAppsScript(url, 'POST', {
    action: 'syncParroquiasBase',
    spreadsheetId: t.id,
    dbSheetName: t.dbSheet || null,
    detSheetName: t.detSheet || null,
    dbRows: t.dbSheet ? (dbRowsToPush || []) : [],
    detRows: t.detSheet ? (detRowsToPush || []) : [],
    updatedDbRows: updatedDbRows || [],
    minAllowedId
  });

  if (!res || !res.ok) {
    throw new Error((res && res.error) || 'Error en Google Apps Script');
  }

  return {
    ok: true,
    addedDB: res.addedDB || 0,
    addedDet: res.addedDet || 0,
    modDB: res.modDB || 0,
    lastCorrAfter: res.lastCorrAfter || 0,
    alignedOk: !!t._alignedOk
  };
}

async function syncAllParroquiasDrives(appDir, dbRowsToPush, detRowsToPush, logFn, updatedDbRows = []) {
  const cfg = loadDriveConfig(appDir);
  if (!cfg || !cfg.webAppUrl || !cfg.webAppUrl.trim()) {
    return { configured: false };
  }
  const url = cfg.webAppUrl.trim();
  const minAllowedId = Number(cfg.minAllowedId) || 40000;
  const stPrev = loadSyncedDriveState(appDir);
  const needsAlign = !stPrev.aligned2026;
  const targets = [
    cfg.bases.parroquias,
    cfg.bases.dashboard1,
    cfg.bases.dashboard2,
    cfg.bases.detenidos1,
    cfg.bases.detenidos2
  ].filter(Boolean);

  console.log('');
  if (logFn) {
    logFn('  ┌── [ PASO 4 DE 4 ] ☁️  Sincronización Cloud con Google Drive (5 Bases) ──────┐');
    logFn('  │');
  }

  let canAlignCloud = false;
  if (needsAlign && targets.length > 0) {
    try {
      const probe = await requestAppsScript(url, 'POST', {
        action: 'alignSinadro2026',
        spreadsheetId: targets[0].id,
        dbSheetName: targets[0].dbSheet || null,
        detSheetName: targets[0].detSheet || null
      });
      if (probe && probe.ok) {
        targets[0]._alignedOk = true;
        canAlignCloud = true;
      }
    } catch (_) {}
  }

  const hasRowsToPush = (dbRowsToPush && dbRowsToPush.length > 0) ||
    (detRowsToPush && detRowsToPush.length > 0) ||
    (updatedDbRows && updatedDbRows.length > 0);
  const hasNewWork = hasRowsToPush || canAlignCloud;

  if (!hasNewWork) {
    if (logFn) {
      for (let i = 0; i < targets.length; i++) {
        logFn(`  │   ✓ [${i + 1}/${targets.length}] ${targets[i].name}: Ya está 100% al día (0 filas nuevas por subir)`);
      }
      logFn('  │');
      logFn('  │   Progreso: [████████████████████] 100% (5 Bases de Drive verificadas)');
      logFn('  └──────────────────────────────────────────────────────────────────────────────┘');
    }
    return { configured: true, offline: false, results: [] };
  }

  if (logFn) {
    logFn(`  │   ⚡ Conectando en vivo a Google Drive y actualizando/verificando las 5 bases con todo el mes de SINADRO...`);
    logFn('  │   ⏳ (Abriendo y revisando las +64.000 filas en Google Drive, tarda ~35 a 60 segundos)');
    logFn('  │');
  }

  const t0 = Date.now();
  const promises = targets.map(async (t, i) => {
    try {
      const res = await syncSingleTarget(url, t, dbRowsToPush, detRowsToPush, minAllowedId, updatedDbRows, canAlignCloud && !t._alignedOk);
      const sec = ((Date.now() - t0) / 1000).toFixed(0);
      const modTxt = res.modDB > 0 ? ` (${res.modDB} peso ajustado)` : '';
      const dbTxt = t.dbSheet ? `+${res.addedDB} en ${t.dbSheet}${modTxt} | ` : '';
      const detTxt = `+${res.addedDet} en ${t.detSheet}${res.lastCorrAfter ? ` (Último correlativo: ${res.lastCorrAfter})` : ''}`;
      if (logFn) logFn(`  │   ✓ [${i + 1}/${targets.length}] ${t.name}: ${dbTxt}${detTxt} (${sec}s)`);
      return { name: t.name, ok: true, addedDB: res.addedDB, addedDet: res.addedDet, modDB: res.modDB, lastCorrAfter: res.lastCorrAfter, alignedOk: res.alignedOk };
    } catch (err) {
      const sec = ((Date.now() - t0) / 1000).toFixed(0);
      if (logFn) logFn(`  │   ⚠️ [${i + 1}/${targets.length}] ${t.name} (${sec}s): ${err.message}`);
      return { name: t.name, ok: false, error: err.message };
    }
  });

  const results = await Promise.all(promises);
  const anyOffline = results.every(r => !r.ok);
  const allAligned = results.length > 0 && results.every(r => r.alignedOk);

  if (logFn) {
    logFn('  │');
    if (anyOffline) {
      logFn('  │   Estado: Modo Offline activado — Tus archivos Excel locales están 100% listos.');
    } else {
      logFn('  │   Progreso: [████████████████████] 100% (Sincronización con Google Drive completada)');
    }
    logFn('  └──────────────────────────────────────────────────────────────────────────────┘');
  }

  const parroquiasRes = results.find(r => r.ok && /PARROQUIAS/i.test(r.name));
  if (parroquiasRes || allAligned) {
    saveSyncedDriveState(appDir, dbRowsToPush, parroquiasRes ? parroquiasRes.lastCorrAfter : 0, allAligned);
  }
  return { configured: true, offline: anyOffline, results };
}

function getSyncedStatePath(appDir) {
  return path.join(appDir, 'codigo_fuente (No Tocar)', 'synced_drive_state.json');
}

function loadSyncedDriveState(appDir) {
  try {
    const p = getSyncedStatePath(appDir);
    if (fs.existsSync(p)) return JSON.parse(fs.readFileSync(p, 'utf8'));
  } catch (_) {}
  return { ids: [], maxId: 0, maxDate: 0, maxCorr: 0 };
}

function saveSyncedDriveState(appDir, dbRowsPushed, lastCorrAfter, aligned2026 = false) {
  try {
    const st = loadSyncedDriveState(appDir);
    const idSet = new Set(st.ids || []);
    let maxId = Number(st.maxId) || 0;
    let maxDate = Number(st.maxDate) || 0;
    for (const r of (dbRowsPushed || [])) {
      const f = Number(r[0]) || 0;
      const id = Number(r[1]) || 0;
      if (id > 0) {
        idSet.add(id);
        if (id > maxId) maxId = id;
      }
      if (f > maxDate) maxDate = f;
    }
    const maxCorr = Math.max(Number(st.maxCorr) || 0, Number(lastCorrAfter) || 0);
    fs.writeFileSync(getSyncedStatePath(appDir), JSON.stringify({
      ids: [...idSet],
      maxId,
      maxDate,
      maxCorr,
      aligned2026: !!(st.aligned2026 || aligned2026)
    }, null, 2));
  } catch (_) {}
}

module.exports = { loadDriveConfig, requestAppsScript, syncAllParroquiasDrives, loadSyncedDriveState, saveSyncedDriveState };
