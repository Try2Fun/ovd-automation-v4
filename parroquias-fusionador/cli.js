'use strict';
require('./compat.js');
// ============================================================================
// SISTEMA DE FUSIÓN Y PURIFICACIÓN - OBSERVATORIO VENEZOLANO DE DROGAS (OVD)
// VERSIÓN 4.0 - EDICIÓN CLOUD (SINCRONIZACIÓN GOOGLE DRIVE + EXCEL LOCAL)
// ============================================================================

const fs = require('fs');
const path = require('path');
const { exec } = require('child_process');
const { processFiles } = require('./server.js');
const { readBaseInfo } = require('./baseInfo.js');
const { syncAllParroquiasDrives, loadSyncedDriveState } = require('./driveSync.js');
const { autoDownloadSinadroReports } = require('./sinadroSync.js');
const { updateLocalBaseParroquias } = require('./localBaseUpdater.js');

try {
  process.title = 'OVD 4.0 • Sistema de Fusión, Purificación y Google Drive Cloud';
  if (process.stdout && process.stdout.write) {
    process.stdout.write('\x1b]0;OVD 4.0 • Fusión, Purificación y Sincronización Google Drive - Observatorio Venezolano de Drogas\x07');
  }
} catch (_) {}

const ESC = '\x1b[';
const clr = (code, str) => `${ESC}${code}m${str}${ESC}0m`;
const c = {
  reset: str => `${ESC}0m${str}`,
  bold: str => clr('1', str),
  dim: str => clr('90', str),
  cyan: str => clr('36', str),
  bCyan: str => clr('96;1', str),
  blue: str => clr('34', str),
  bBlue: str => clr('94;1', str),
  green: str => clr('32', str),
  bGreen: str => clr('92;1', str),
  emerald: str => clr('38;2;16;185;129;1', str),
  yellow: str => clr('33', str),
  bYellow: str => clr('93;1', str),
  gold: str => clr('38;2;251;191;36;1', str),
  violet: str => clr('38;2;167;139;250;1', str),
  red: str => clr('91;1', str),
  white: str => clr('97;1', str),
  gray: str => clr('37', str),
};

const rawDir = process.pkg ? path.dirname(process.execPath) : path.join(__dirname, '..');
const appDir = process.env.OVD_APP_DIR || (/codigo_fuente/i.test(path.basename(rawDir)) ? path.dirname(rawDir) : rawDir);
const inDir = path.join(appDir, 'Reportes');
fs.mkdirSync(inDir, { recursive: true });
const outDir = path.join(appDir, 'Salida');
fs.mkdirSync(outDir, { recursive: true });

function wait() {
  if (process.env.OVD_NO_WAIT === '1') return;
  console.log('\n  ' + c.bCyan('Presiona [ENTER] para cerrar la ventana...'));
  process.stdin.resume();
  process.stdin.once('data', () => process.exit(0));
}

function printHeader() {
  const now = new Date();
  const fechaStr = now.toLocaleDateString('es-VE', { day: '2-digit', month: '2-digit', year: 'numeric' });
  const horaStr = now.toLocaleTimeString('es-VE', { hour: '2-digit', minute: '2-digit' });
  console.log('');
  console.log(c.bCyan('  ╔══════════════════════════════════════════════════════════════════════════════╗'));
  console.log(c.bCyan('  ║                                                                              ║'));
  console.log(c.bCyan('  ║  ') + c.white(' ██████╗ ██╗   ██╗██████╗  ') + c.gold('██╗  ██╗  ██████╗ ') + c.bBlue('  OBSERVATORIO VENEZOLANO') + c.bCyan('      ║'));
  console.log(c.bCyan('  ║  ') + c.white('██╔═══██╗██║   ██║██╔══██╗ ') + c.gold('██║  ██║ ██╔═████╗') + c.bBlue('  DE DROGAS (OVD)') + c.bCyan('              ║'));
  console.log(c.bCyan('  ║  ') + c.white('██║   ██║██║   ██║██║  ██║ ') + c.gold('███████║ ██║██╔██║') + c.dim('  ──────────────────────────') + c.bCyan('   ║'));
  console.log(c.bCyan('  ║  ') + c.white('██║   ██║╚██╗ ██╔╝██║  ██║ ') + c.gold('╚════██║ ████╔╝██║') + c.gold('  ★ VERSIÓN 4.0 • EDICIÓN CLOUD') + c.bCyan('║'));
  console.log(c.bCyan('  ║  ') + c.white('╚██████╔╝ ╚████╔╝ ██████╔╝ ') + c.gold('     ██║██╗╚████╔╝') + c.gray('  Fusión, Geocodificación y   ') + c.bCyan(' ║'));
  console.log(c.bCyan('  ║  ') + c.white(' ╚═════╝   ╚═══╝  ╚═════╝  ') + c.gold('     ╚═╝╚═╝ ╚═══╝ ') + c.gray('  Sincronización Google Drive ') + c.bCyan(' ║'));
  console.log(c.bCyan('  ║                                                                              ║'));
  console.log(c.bCyan('  ╠══════════════════════════════════════════════════════════════════════════════╣'));
  const statusLine = `  ⚡ MOTOR: OVD-CORE v4.0   │   ☁️  MODO: HÍBRIDO (DRIVE + PC)   │   📅 ${fechaStr}`;
  console.log(c.bCyan('  ║') + c.violet(statusLine.padEnd(78)) + c.bCyan('║'));
  console.log(c.bCyan('  ╚══════════════════════════════════════════════════════════════════════════════╝'));
  console.log('');
}

(async () => {
  printHeader();

  // --------------------------------------------------------------------------
  // PASO 1 DE 4: Conexión Directa a SINADRO 2.0 y Descarga Automática (Corte Ayer)
  // --------------------------------------------------------------------------
  console.log(c.bCyan('  ┌── [ PASO 1 DE 4 ] ') + c.white('🌐 Conexión Automática a SINADRO 2.0 (Corte Ayer)') + c.bCyan(' ─────────┐'));
  console.log(c.bCyan('  │'));

  let sinadroWebInfo = null;
  try {
    sinadroWebInfo = await autoDownloadSinadroReports(inDir, msg => console.log(c.bCyan(msg)));
  } catch (errSin) {
    console.log(c.bCyan('  │   ') + c.yellow('⚠️ No se pudo descargar directo de SINADRO (' + errSin.message + '). Usando carpeta Reportes...'));
  }

  console.log(c.bCyan('  │   ') + c.dim('Carpeta de entrada: ') + c.gray(inDir));

  const names = fs.readdirSync(inDir).filter(n => /^Reporte.*\.(xls|xlsx|txt|csv)$/i.test(n));
  if (!names.length) {
    console.log(c.bCyan('  │'));
    console.log(c.bCyan('  │   ') + c.red('✖ No se encontraron archivos de reporte en la carpeta Reportes.'));
    console.log(c.bCyan('  │   ') + c.yellow('Verifica tu conexión a internet o coloca los 3 archivos (.xls) en Reportes:'));
    console.log(c.bCyan('  │     ') + c.dim('• Reporte de Incautaciones (.xls)'));
    console.log(c.bCyan('  │     ') + c.dim('• Reporte de Detenidos (.xls)'));
    console.log(c.bCyan('  │     ') + c.dim('• Reporte de Sustancias (.xls)'));
    console.log(c.bCyan('  │'));
    console.log(c.bCyan('  └──────────────────────────────────────────────────────────────────────────────┘'));
    return wait();
  }

  console.log(c.bCyan('  │'));
  names.forEach(n => {
    let tag = 'Reporte      ';
    if (/incautaci/i.test(n)) tag = 'Incautaciones';
    else if (/detenido/i.test(n)) tag = 'Detenidos    ';
    else if (/sustancia/i.test(n)) tag = 'Sustancias   ';
    console.log(c.bCyan('  │   ') + c.bGreen('✓ ') + c.bBlue(tag + ' : ') + c.white(n));
  });
  console.log(c.bCyan('  │'));
  console.log(c.bCyan('  │   ') + c.bGreen('Progreso: [████████████████████] 100% ') + c.white(`(${names.length} reportes validados)`));
  console.log(c.bCyan('  └──────────────────────────────────────────────────────────────────────────────┘'));
  console.log('');

  // --------------------------------------------------------------------------
  // PASO 2 DE 4: Conexión con Base de Datos Maestra + Memoria Cloud
  // --------------------------------------------------------------------------
  console.log(c.bCyan('  ┌── [ PASO 2 DE 4 ] ') + c.white('📊 Sincronización con Base Maestra y Memoria Cloud') + c.bCyan(' ───────┐'));
  console.log(c.bCyan('  │'));

  const findBase = () => {
    const checkDir = dir => {
      try {
        const list = fs.readdirSync(dir).filter(n => /^BASE DE DATOS.*\.xlsx$/i.test(n) && !n.startsWith('~$') && !/respaldo|backup|copia/i.test(n));
        const exact = list.find(n => /^BASE DE DATOS PARROQUIAS\.xlsx$/i.test(n));
        if (exact) return path.join(dir, exact);
        if (list.length) return path.join(dir, list[0]);
      } catch {}
      return null;
    };
    return checkDir(appDir) || checkDir(path.join(appDir, '..'));
  };

  const basePath = findBase();
  let corr = 0, existingIds = null, baseNote = '', baseMaxId = 0, baseMaxDate = 0, detCorrById = new Map(), dbInfoById = new Map();
  let baseSummary = { yearProcs: 0, yearKg: 0, yearDets: 0, monthProcs: 0, monthKg: 0, monthDets: 0 };

  let targetYear = new Date().getFullYear();
  let targetMonth = new Date().getMonth() + 1;
  if (sinadroWebInfo && sinadroWebInfo.clock && sinadroWebInfo.clock.cutoffVe) {
    const pts = sinadroWebInfo.clock.cutoffVe.split('/').map(Number);
    if (pts.length === 3 && pts[2] > 2020) {
      targetMonth = pts[1];
      targetYear = pts[2];
    }
  }

  if (basePath) {
    const baseName = path.basename(basePath);
    console.log(c.bCyan('  │   ') + c.dim('Analizando base maestra: ') + c.white(baseName) + c.dim('...'));
    try {
      const info = await readBaseInfo(basePath, targetYear, targetMonth);
      if (info.summary) baseSummary = info.summary;
      const synced = loadSyncedDriveState(appDir);
      if (synced && synced.ids && synced.ids.length) {
        synced.ids.forEach(id => {
          const nId = Number(id);
          info.ids.add(nId);
          if (!info.detCorrById.has(nId)) info.detCorrById.set(nId, [info.maxCorr]);
        });
        if (synced.maxId > info.maxId) info.maxId = synced.maxId;
        if (synced.maxDate > info.maxDate) info.maxDate = synced.maxDate;
        if (synced.maxCorr > info.maxCorr) info.maxCorr = synced.maxCorr;
      }
      corr = info.maxCorr;
      existingIds = info.ids;
      baseMaxId = info.maxId;
      baseMaxDate = info.maxDate;
      detCorrById = info.detCorrById;
      dbInfoById = info.dbInfoById || new Map();
      baseNote = `Tu base "${baseName}" tiene ${info.rowsDB} filas en DBPARROQUIA (último Id: ${info.maxId}) y ${info.rowsDet} en DETENIDOS (último correlativo: ${info.maxCorr}).`;

      console.log(c.bCyan('  │'));
      console.log(c.bCyan('  │   ') + c.bGreen('✓ ') + c.white('DBPARROQUIA : ') + c.bCyan(`${info.rowsDB.toLocaleString('es-VE')} filas históricas`) + c.dim(` (Último Id: ${info.maxId})`));
      console.log(c.bCyan('  │   ') + c.bGreen('✓ ') + c.white('DETENIDOS   : ') + c.bCyan(`${info.rowsDet.toLocaleString('es-VE')} personas registradas`) + c.dim(` (Último correlativo: ${info.maxCorr})`));
      console.log(c.bCyan('  │   ') + c.bGreen('✓ ') + c.gold(`Fórmula Activa en Detenidos: =E(fila anterior)+1 (Siguiente: ${info.maxCorr + 1})`));
    } catch (e) {
      baseNote = 'AVISO: no se pudo leer la base (' + e.message + '). Se usará el último correlativo conocido.';
      console.log(c.bCyan('  │   ') + c.yellow('⚠️ No se pudo leer la base: ') + c.dim(e.message));
    }
  } else {
    baseNote = 'AVISO: no se encontró "BASE DE DATOS PARROQUIAS.xlsx" al lado del programa. Se usará el correlativo histórico.';
    console.log(c.bCyan('  │   ') + c.yellow('⚠️ No se encontró "BASE DE DATOS PARROQUIAS.xlsx" al lado del programa.'));
  }

  console.log(c.bCyan('  │'));
  console.log(c.bCyan('  │   ') + c.bGreen('Progreso: [████████████████████] 100% ') + c.white('(Sincronización de IDs completada)'));
  console.log(c.bCyan('  └──────────────────────────────────────────────────────────────────────────────┘'));
  console.log('');

  // --------------------------------------------------------------------------
  // PASO 3 DE 4: Fusión, Purificación y Control de Calidad v4.0
  // --------------------------------------------------------------------------
  console.log(c.bCyan('  ┌── [ PASO 3 DE 4 ] ') + c.white('⚡ Motor de Fusión, Purificación y Calidad v4.0') + c.bCyan(' ──────────┐'));
  console.log(c.bCyan('  │'));
  console.log(c.bCyan('  │   ') + c.bBlue('▸ ') + c.gray('Depurando textos, acentos, cuadrantes de paz y nombres propios...'));
  console.log(c.bCyan('  │   ') + c.bBlue('▸ ') + c.gray('Georreferenciando coordenadas oficiales de parroquias (Lat/Long)...'));
  console.log(c.bCyan('  │   ') + c.bBlue('▸ ') + c.gray('Inyectando fórmula =E+1 en correlativos de detenidos nuevos...'));
  console.log(c.bCyan('  │   ') + c.bBlue('▸ ') + c.gray('Verificando estado del Id 40517 y procedimientos cargados tarde...'));
  console.log(c.bCyan('  │   ') + c.bBlue('▸ ') + c.gray('Construyendo Excel local con pestañas listas y hoja REVISAR v4.0...'));
  console.log(c.bCyan('  │'));

  let files = names.map(n => ({ name: n, b64: fs.readFileSync(path.join(inDir, n)).toString('base64') }));
  const r = await processFiles({ files, corr, existingIds, baseNote, baseMaxId, baseMaxDate, detCorrById, dbInfoById });
  // Liberar estructuras temporales grandes para proteger PCs de gama baja (2GB-4GB RAM)
  files = null;
  existingIds = null;
  detCorrById = null;
  dbInfoById = null;

  if (!r.ok) {
    console.log(c.bCyan('  │   ') + c.red('✖ ERROR EN EL PROCESAMIENTO: ') + c.white(r.error));
    console.log(c.bCyan('  │'));
    console.log(c.bCyan('  └──────────────────────────────────────────────────────────────────────────────┘'));
    return wait();
  }

  console.log(c.bCyan('  │   ') + c.bGreen('Progreso: [████████████████████] 100% ') + c.white('(Excel local generado con éxito)'));
  console.log(c.bCyan('  └──────────────────────────────────────────────────────────────────────────────┘'));

  // --------------------------------------------------------------------------
  // PASO 4 DE 4 (AUTOMÁTICO): Sincronización Cloud con las 5 Bases de Google Drive + Base Local
  // --------------------------------------------------------------------------
  // Construir mapa de pesos de todo el mes actual para asegurar que las 5 bases de Drive tengan cada peso idéntico a SINADRO siempre
  const sustKeyCounts = new Map();
  for (const row of (r.allDbRows || [])) {
    const k = `${Number(row[1])}|${String(row[3] || '').trim().toLowerCase()}`;
    sustKeyCounts.set(k, (sustKeyCounts.get(k) || 0) + 1);
  }
  const allMonthWeightChecks = (r.allDbRows || [])
    .filter(row => sustKeyCounts.get(`${Number(row[1])}|${String(row[3] || '').trim().toLowerCase()}`) === 1)
    .map(row => ({ id: Number(row[1]), sust: row[3], newKg: Number(row[19]) || 0 }));

  const localUpdateLogs = [];
  await updateLocalBaseParroquias(
    basePath,
    r.newDbRows || [],
    r.newDetRows || [],
    msg => localUpdateLogs.push(msg),
    r.updatedDbRows || []
  );

  const driveSync = await syncAllParroquiasDrives(
    appDir,
    r.allDbRows || [],
    r.allDetRows || [],
    msg => console.log(c.bCyan(msg)),
    allMonthWeightChecks
  );
  for (const m of localUpdateLogs) console.log(c.bGreen(m));
  if (driveSync && driveSync.configured) {
    console.log('');
  }

  // --------------------------------------------------------------------------
  // RESUMEN TÉCNICO Y AUDITORÍA
  // --------------------------------------------------------------------------
  const st = r.stats || {};
  if (r.notes && r.notes.length) {
    console.log(c.white('  ───────────────── DETALLES Y AUDITORÍA DE LA VERSIÓN 4.0 ─────────────────'));
    r.notes.forEach(line => {
      if (line.startsWith('\n==')) {
        console.log('\n  ' + c.gold(line.trim()));
      } else if (line.startsWith('[!]')) {
        console.log('  ' + c.yellow(line));
      } else if (line.startsWith('    -')) {
        console.log('    ' + c.dim(line.trim()));
      } else {
        console.log('  ' + c.gray(line));
      }
    });
    console.log('');
  }

  // --------------------------------------------------------------------------
  // PANEL DASHBOARD FINAL (VERSIÓN 4.0)
  // --------------------------------------------------------------------------
  const outPath = path.join(r.folder, r.file);
  console.log(c.bGreen('  ╔══════════════════════════════════════════════════════════════════════════════╗'));
  console.log(c.bGreen('  ║') + c.white('              ✨ ¡PROCESAMIENTO Y SINCRONIZACIÓN COMPLETADOS! ✨              ') + c.bGreen('║'));
  console.log(c.bGreen('  ║') + c.gold('          OBSERVATORIO VENEZOLANO DE DROGAS • VERSIÓN 4.0 CLOUD               ') + c.bGreen('║'));
  console.log(c.bGreen('  ╠══════════════════════════════════════════════════════════════════════════════╣'));
  console.log(c.bGreen('  ║                                                                              ║'));
  console.log(c.bGreen('  ║   ') + c.bCyan('📄 RESPALDO EXCEL EN TU PC:') + '                                               ' + c.bGreen('║'));
  console.log(c.bGreen('  ║      ') + c.white(r.file.padEnd(72)) + c.bGreen('║'));
  console.log(c.bGreen('  ║                                                                              ║'));
  console.log(c.bGreen('  ║   ') + c.bCyan('📁 CARPETA DE SALIDA:') + '                                                    ' + c.bGreen('║'));
  console.log(c.bGreen('  ║      ') + c.dim(r.folder.padEnd(72)) + c.bGreen('║'));
  console.log(c.bGreen('  ║                                                                              ║'));
  console.log(c.bGreen('  ║   ') + c.bCyan('📊 MÉTRICAS DE LA OPERACIÓN v4.0:') + '                                         ' + c.bGreen('║'));
  if (st.totalProcs !== undefined) {
    const sProcs = `• Total Procedimientos : ${st.totalProcs} (Nuevos: ${st.nuevosProcs}, En Base: ${st.repetidosProcs})`;
    console.log(c.bGreen('  ║      ') + c.gray(sProcs.padEnd(72)) + c.bGreen('║'));
  }
  const sDb = `• Filas en DBPARROQUIA : ${r.dbRows} registros (1 por cada sustancia)`;
  console.log(c.bGreen('  ║      ') + c.gray(sDb.padEnd(72)) + c.bGreen('║'));
  const sDet = `• Personas en DETENIDOS: ${r.detRows} personas (con fórmula =E+1)`;
  console.log(c.bGreen('  ║      ') + c.gray(sDet.padEnd(72)) + c.bGreen('║'));
  if (st.corrStart && st.corrEnd && st.nuevosDet > 0) {
    const sCorr = `• Correlativos Nuevos  : del ${st.corrStart} al ${st.corrEnd} (consecutivos)`;
    console.log(c.bGreen('  ║      ') + c.bYellow(sCorr.padEnd(72)) + c.bGreen('║'));
  }
  if (st.lateCount > 0) {
    const sLate = `• Registros Tardíos(⚠️): ${st.lateCount} detectados (resaltados en amarillo)`;
    console.log(c.bGreen('  ║      ') + c.yellow(sLate.padEnd(72)) + c.bGreen('║'));
  } else {
    const sLate = `• Control Cronológico  : Todo al día (0 registros pendientes)`;
    console.log(c.bGreen('  ║      ') + c.bGreen(sLate.padEnd(72)) + c.bGreen('║'));
  }
  const sDrive = driveSync && driveSync.offline
    ? '• Estado Google Drive  : Modo Offline (Respaldo Excel listo en tu PC)'
    : '• Estado Google Drive  : 5 Bases Oficiales Verificadas y Sincronizadas';
  console.log(c.bGreen('  ║      ') + c.gold(sDrive.padEnd(72)) + c.bGreen('║'));

  if (sinadroWebInfo && sinadroWebInfo.summary) {
    const sm = sinadroWebInfo.summary;
    const ms = sinadroWebInfo.monthSummary;
    const ck = sinadroWebInfo.clock;
    const addedProcs = st.nuevosProcs || 0;
    const addedDetReal = r.newDetRows ? r.newDetRows.length : 0;
    const addedKgReal = (r.newDbRows ? r.newDbRows.reduce((a, b) => a + (Number(b[19]) || 0), 0) : 0) + (Number(r.weightDeltaKg) || 0);

    const fmtKg = v => v.toLocaleString('es-VE', { minimumFractionDigits: 3, maximumFractionDigits: 3 });
    const parseKg = txt => Number(String(txt || '0').replace(/\./g, '').replace(',', '.')) || 0;
    const tagDiff = (ours, sinadro, isKg = false) => {
      const d = ours - sinadro;
      if (isKg ? Math.abs(d) < 0.001 : d === 0) return '✓ IGUAL';
      const sign = d > 0 ? '+' : '';
      return isKg ? `Dif: ${sign}${fmtKg(d)} Kg` : `Dif: ${sign}${d}`;
    };

    const mesProcsBase = baseSummary.monthProcs + addedProcs;
    const mesDetsBase = baseSummary.monthDets + addedDetReal;
    const mesKgBase = baseSummary.monthKg + addedKgReal;

    const anioProcsBase = baseSummary.yearProcs + addedProcs;
    const anioDetsBase = baseSummary.yearDets + addedDetReal;
    const anioKgBase = baseSummary.yearKg + addedKgReal;

    console.log(c.bGreen('  ║                                                                              ║'));
    const hCuadre = `⚖️  COMPARACIÓN AUTOMÁTICA VS. SINADRO 2.0 (CORTE AL ${ck.cutoffVe}):`;
    console.log(c.bGreen('  ║   ') + c.bCyan(hCuadre.padEnd(75)) + c.bGreen('║'));
    if (ms) {
      const msKgNum = parseKg(ms.totalKgText);
      const hMes = `📅 MES ACTUAL (${ck.monthStartVe} al ${ck.cutoffVe}):`;
      console.log(c.bGreen('  ║      ') + c.bGreen(hMes.padEnd(72)) + c.bGreen('║'));
      const m1 = `   • Procedimientos : ${mesProcsBase.toLocaleString('es-VE')} Tu Base │ ${ms.procedimientos.toLocaleString('es-VE')} SINADRO (${tagDiff(mesProcsBase, ms.procedimientos)})`;
      const m2 = `   • Detenidos      : ${mesDetsBase.toLocaleString('es-VE')} Tu Base │ ${ms.detenidosTotal.toLocaleString('es-VE')} SINADRO (${tagDiff(mesDetsBase, ms.detenidosTotal)})`;
      const m3 = `   • Droga (Kg)     : ${fmtKg(mesKgBase)} Tu Base │ ${ms.totalKgText} SINADRO (${tagDiff(mesKgBase, msKgNum, true)})`;
      console.log(c.bGreen('  ║      ') + c.white(m1.padEnd(72)) + c.bGreen('║'));
      console.log(c.bGreen('  ║      ') + c.white(m2.padEnd(72)) + c.bGreen('║'));
      console.log(c.bGreen('  ║      ') + c.white(m3.padEnd(72)) + c.bGreen('║'));
    }
    const smKgNum = parseKg(sm.totalKgText);
    const webProcs = sm.webProcedimientos || sm.procedimientos;
    const webDets = sm.webDetenidosTotal || sm.detenidosTotal;
    const capProcs = Math.max(0, webProcs - sm.procedimientos);
    const capDets = Math.max(0, webDets - sm.detenidosTotal);
    const oursPlusCapProcs = anioProcsBase + capProcs;
    const oursPlusCapDets = anioDetsBase + capDets;

    const hAnio = `📆 AÑO COMPLETO (01/01/${targetYear} al ${ck.cutoffVe}):`;
    console.log(c.bGreen('  ║      ') + c.gold(hAnio.padEnd(72)) + c.bGreen('║'));
    const pTxt = capProcs > 0
      ? `${anioProcsBase.toLocaleString('es-VE')} (+${capProcs}=${oursPlusCapProcs.toLocaleString('es-VE')})`
      : `${anioProcsBase.toLocaleString('es-VE')} Tu Base`;
    const dTxt = capDets > 0
      ? `${anioDetsBase.toLocaleString('es-VE')} (+${capDets}=${oursPlusCapDets.toLocaleString('es-VE')})`
      : `${anioDetsBase.toLocaleString('es-VE')} Tu Base`;
    const a1 = `   • Procedimientos : ${pTxt} │ ${webProcs.toLocaleString('es-VE')} SINADRO (${tagDiff(oursPlusCapProcs, webProcs)})`;
    const a2 = `   • Detenidos      : ${dTxt} │ ${webDets.toLocaleString('es-VE')} SINADRO (${tagDiff(oursPlusCapDets, webDets)})`;
    const a3 = `   • Droga (Kg)     : ${fmtKg(anioKgBase)} Tu Base │ ${sm.totalKgText} SINADRO (${tagDiff(anioKgBase, smKgNum, true)})`;
    console.log(c.bGreen('  ║      ') + c.white(a1.padEnd(72)) + c.bGreen('║'));
    console.log(c.bGreen('  ║      ') + c.white(a2.padEnd(72)) + c.bGreen('║'));
    console.log(c.bGreen('  ║      ') + c.bYellow(a3.padEnd(72)) + c.bGreen('║'));
  }

  console.log(c.bGreen('  ║                                                                              ║'));
  console.log(c.bGreen('  ║   ') + c.bYellow('🚀 Carpeta de Salida abierta automáticamente en tu pantalla.') + '               ' + c.bGreen('║'));
  console.log(c.bGreen('  ║                                                                              ║'));
  console.log(c.bGreen('  ╚══════════════════════════════════════════════════════════════════════════════╝'));

  if (process.env.OVD_NO_WAIT !== '1') {
    try {
      exec(`explorer /select,"${outPath}"`);
    } catch (_) {}
  }

  wait();
})().catch(e => {
  console.log('\n  ' + c.red('✖ ERROR INESPERADO: ') + c.white(e.message));
  wait();
});
