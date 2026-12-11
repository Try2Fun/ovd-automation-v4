'use strict';
require('./compat.js');
// ============================================================================
// DEPURADOR Y COMPILADOR DE ACTIVIDADES DE PREVENCIÓN - OVD
// VERSIÓN 4.0 - EDICIÓN CLOUD (SINCRONIZACIÓN GOOGLE DRIVE + EXCEL LOCAL)
// ============================================================================

const fs = require('fs');
const path = require('path');
const { exec } = require('child_process');
const { readBaseActividades, transformRespuestas } = require('./core.js');
const { writeActividadesXlsx } = require('./writer.js');
const { syncActividadesDrive, autoDownloadActividadesRespuestas, loadSyncedActState } = require('./driveSync.js');
const { updateLocalBaseActividades } = require('./localBaseUpdater.js');

try {
  process.title = 'OVD 4.0 • Depurador de Actividades de Prevención y Google Drive Cloud';
  if (process.stdout && process.stdout.write) {
    process.stdout.write('\x1b]0;OVD 4.0 • Depurador de Actividades de Prevención y Google Drive - Observatorio Venezolano de Drogas\x07');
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
  console.log('');
  console.log(c.bCyan('  ╔══════════════════════════════════════════════════════════════════════════════╗'));
  console.log(c.bCyan('  ║                                                                              ║'));
  console.log(c.bCyan('  ║  ') + c.white(' ██████╗ ██╗   ██╗██████╗  ') + c.gold('██╗  ██╗  ██████╗ ') + c.bBlue('  OBSERVATORIO VENEZOLANO') + c.bCyan('      ║'));
  console.log(c.bCyan('  ║  ') + c.white('██╔═══██╗██║   ██║██╔══██╗ ') + c.gold('██║  ██║ ██╔═████╗') + c.bBlue('  DE DROGAS (OVD)') + c.bCyan('              ║'));
  console.log(c.bCyan('  ║  ') + c.white('██║   ██║██║   ██║██║  ██║ ') + c.gold('███████║ ██║██╔██║') + c.dim('  ──────────────────────────') + c.bCyan('   ║'));
  console.log(c.bCyan('  ║  ') + c.white('██║   ██║╚██╗ ██╔╝██║  ██║ ') + c.gold('╚════██║ ████╔╝██║') + c.gold('  ★ VERSIÓN 4.0 • EDICIÓN CLOUD') + c.bCyan('║'));
  console.log(c.bCyan('  ║  ') + c.white('╚██████╔╝ ╚████╔╝ ██████╔╝ ') + c.gold('     ██║██╗╚████╔╝') + c.gray('  Depurador de Actividades y  ') + c.bCyan(' ║'));
  console.log(c.bCyan('  ║  ') + c.white(' ╚═════╝   ╚═══╝  ╚═════╝  ') + c.gold('     ╚═╝╚═╝ ╚═══╝ ') + c.gray('  Sincronización Google Drive ') + c.bCyan(' ║'));
  console.log(c.bCyan('  ║                                                                              ║'));
  console.log(c.bCyan('  ╠══════════════════════════════════════════════════════════════════════════════╣'));
  const statusLine = `  ⚡ MOTOR: OVD-ACT v4.0    │   ☁️  MODO: HÍBRIDO (DRIVE + PC)   │   📅 ${fechaStr}`;
  console.log(c.bCyan('  ║') + c.violet(statusLine.padEnd(78)) + c.bCyan('║'));
  console.log(c.bCyan('  ╚══════════════════════════════════════════════════════════════════════════════╝'));
  console.log('');
}

function findRespuestasFile() {
  const isRespFile = n =>
    /\.(xlsx|xls)$/i.test(n) &&
    !n.startsWith('~$') &&
    !/^BD[\s_]*ACTIVIDADES/i.test(n) &&
    !/^Actividades_Depuradas/i.test(n);

  const inReportes = fs.readdirSync(inDir).filter(isRespFile);
  if (inReportes.length) return path.join(inDir, inReportes[0]);

  const inRoot = fs.readdirSync(appDir).filter(n => isRespFile(n) && /respuestas|ejecutadas/i.test(n));
  if (inRoot.length) return path.join(appDir, inRoot[0]);

  return null;
}

function findBaseFile() {
  const checkDir = dir => {
    try {
      const list = fs.readdirSync(dir).filter(n => /^BD[\s_]*ACTIVIDADES.*\.xlsx$/i.test(n) && !n.startsWith('~$') && !/respaldo|backup|copia/i.test(n));
      const exact = list.find(n => /^BD ACTIVIDADES COMPILADA\.xlsx$/i.test(n));
      if (exact) return path.join(dir, exact);
      if (list.length) return path.join(dir, list[0]);
    } catch {}
    return null;
  };
  return checkDir(appDir) || checkDir(path.join(appDir, '..'));
}

(async () => {
  printHeader();

  // --------------------------------------------------------------------------
  // PASO 1 DE 4: Descarga Automática desde Google Drive + Detección de Respuestas
  // --------------------------------------------------------------------------
  console.log(c.bCyan('  ┌── [ PASO 1 DE 4 ] ') + c.white('🌐 Descarga Automática de Respuestas (Google Drive)') + c.bCyan(' ─────┐'));
  console.log(c.bCyan('  │'));

  try {
    await autoDownloadActividadesRespuestas(appDir, inDir, msg => console.log(c.bCyan(msg)));
  } catch (errDl) {
    console.log(c.bCyan('  │   ') + c.yellow('⚠️ No se pudo descargar de Drive (' + errDl.message + '). Usando carpeta Reportes...'));
  }

  console.log(c.bCyan('  │   ') + c.dim('Carpeta de entrada: ') + c.gray(inDir));

  const respPath = findRespuestasFile();
  if (!respPath) {
    console.log(c.bCyan('  │'));
    console.log(c.bCyan('  │   ') + c.red('✖ No encontré el archivo "ACTIVIDADES DE PREVENCIÓN EJECUTADAS (respuestas).xlsx"'));
    console.log(c.bCyan('  │   ') + c.yellow('Por favor coloca el archivo de respuestas en la carpeta Reportes y vuelve a abrir.'));
    console.log(c.bCyan('  │'));
    console.log(c.bCyan('  └──────────────────────────────────────────────────────────────────────────────┘'));
    return wait();
  }

  console.log(c.bCyan('  │'));
  console.log(c.bCyan('  │   ') + c.bGreen('✓ ') + c.bBlue('Formulario : ') + c.white(path.basename(respPath)));
  console.log(c.bCyan('  │   ') + c.bGreen('Progreso: [████████████████████] 100% ') + c.white('(Formulario localizado)'));
  console.log(c.bCyan('  └──────────────────────────────────────────────────────────────────────────────┘'));
  console.log('');

  // --------------------------------------------------------------------------
  // PASO 2 DE 4: Conexión con BD ACTIVIDADES COMPILADA.xlsx
  // --------------------------------------------------------------------------
  console.log(c.bCyan('  ┌── [ PASO 2 DE 4 ] ') + c.white('📊 Sincronización con Base Compilada') + c.bCyan(' ────────────────────┐'));
  console.log(c.bCyan('  │'));

  const basePath = findBaseFile();
  let baseInfo = null;
  let baseNote = '';

  if (basePath) {
    const baseName = path.basename(basePath);
    console.log(c.bCyan('  │   ') + c.dim('Leyendo base maestra: ') + c.white(baseName) + c.dim('...'));
    try {
      baseInfo = readBaseActividades(basePath);
      const li = baseInfo.lastInfo;
      baseNote = `Tu base "${baseName}" tiene ${baseInfo.rowsBD.toLocaleString('es-VE')} actividades en BD_ACTIVIDADES. El último registro cargado es del ${li ? li.fechaText + ' (' + li.hora + ') - ' + li.estado + ' - ' + li.coordinador : 'N/A'}.`;
      console.log(c.bCyan('  │'));
      console.log(c.bCyan('  │   ') + c.bGreen('✓ ') + c.white('Hoja BD_ACTIVIDADES : ') + c.bCyan(`${baseInfo.rowsBD.toLocaleString('es-VE')} actividades históricas`));
      if (li) {
        console.log(c.bCyan('  │   ') + c.bGreen('✓ ') + c.white('Última carga en base: ') + c.bYellow(`${li.fechaText} a las ${li.hora} (${li.estado} - ${li.coordinador})`));
      }
    } catch (e) {
      baseNote = 'AVISO: no pude leer la base compilada (' + e.message + '). Se depurará todo el archivo completo.';
      console.log(c.bCyan('  │   ') + c.yellow('⚠️ No se pudo leer la base: ') + c.dim(e.message));
    }
  } else {
    baseNote = 'AVISO: no se encontró "BD ACTIVIDADES COMPILADA.xlsx" junto al programa. Se depuraron todas las filas del formulario.';
    console.log(c.bCyan('  │   ') + c.yellow('⚠️ No se encontró "BD ACTIVIDADES COMPILADA.xlsx"; se depurará todo el formulario.'));
  }

  console.log(c.bCyan('  │'));
  console.log(c.bCyan('  │   ') + c.bGreen('Progreso: [████████████████████] 100% ') + c.white('(Sincronización completada)'));
  console.log(c.bCyan('  └──────────────────────────────────────────────────────────────────────────────┘'));
  console.log('');

  // --------------------------------------------------------------------------
  // PASO 3 DE 4: Unificación de Columnas Salteadas y Depuración v4.0
  // --------------------------------------------------------------------------
  console.log(c.bCyan('  ┌── [ PASO 3 DE 4 ] ') + c.white('⚡ Depuración y Unificación de Columnas v4.0') + c.bCyan(' ────────────┐'));
  console.log(c.bCyan('  │'));
  console.log(c.bCyan('  │   ') + c.bBlue('▸ ') + c.gray('Unificando las 24 columnas salteadas de Municipio en 1 sola columna...'));
  console.log(c.bCyan('  │   ') + c.bBlue('▸ ') + c.gray('Unificando las 2 columnas de Parroquia y protegiendo "23 de Enero"...'));
  console.log(c.bCyan('  │   ') + c.bBlue('▸ ') + c.gray('Unificando las 12 columnas de Tipo de Actividad y 4 de Comités...'));
  console.log(c.bCyan('  │   ') + c.bBlue('▸ ') + c.gray('Normalizando Coordinadores, Organismos (FANB - GNB, PNB) y Fechas...'));
  console.log(c.bCyan('  │   ') + c.bBlue('▸ ') + c.gray('Calculando Personas Abordadas (SUM) y separando actividades nuevas...'));
  console.log(c.bCyan('  │'));

  const data = transformRespuestas(respPath, baseInfo);
  const st = data.stats;

  console.log(c.bCyan('  │   ') + c.bGreen('✓ ') + c.white('Reloj Oficial OVD : ') + c.bCyan(`${st.excludedFechaText} a las ${st.horaActualText} (Hora Venezuela)`));
  console.log(c.bCyan('  │   ') + c.bGreen('✓ ') + c.white('Corte Habilitado  : ') + c.bGreen(`Hasta el ${st.cutoffFechaText} (VERDE)`) + c.dim(' │ ') + c.red(`Bloqueadas en ROJO: solo las del ${st.excludedFechaText}`));
  console.log(c.bCyan('  │'));

  // Build audit items for REVISAR sheet and console
  const items = [];
  const I = (lvl, t) => items.push({ lvl, t });

  I('title', 'DEPURADOR DE ACTIVIDADES DE PREVENCIÓN OVD - VERSIÓN 4.0 CLOUD');
  I('info', 'Informe automático de depuración de columnas salteadas, control de fecha de corte y sincronización Cloud v4.0.');
  I('legendNew', '   VERDE = Actividad NUEVA dentro de la Fecha de Corte (' + st.cutoffFechaText + '). Lista para copiar y sincronizar.');
  I('legendLate', '   AMARILLO = Actividad NUEVA dentro del corte pero realizada en un MES ANTERIOR (cargada tarde). ¡Revísala!');
  I('legendToday', '   ROJO = Actividad cargada DESPUÉS del corte (día ' + st.excludedFechaText + '). NO se copia ni se sube hoy.');
  I('info', '   Sin color = Ya estaba en tu base BD ACTIVIDADES COMPILADA.xlsx. No la copies de nuevo.');
  I('blank', '');

  I('head', '1. ¿QUÉ HAY DE NUEVO EN EL FORMULARIO? (CORTE HASTA EL ' + st.cutoffFechaText + ')');
  if (baseInfo) {
    I('info', baseNote);
    if (st.cutoffExcelRow) {
      I('ok', `Tu base compilada llega exactamente hasta la fila ${st.cutoffExcelRow} del formulario de respuestas.`);
    }
    if (st.totalNewCount === 0) {
      I('ok', `No hay actividades nuevas para copiar hasta la fecha de corte (${st.cutoffFechaText}): todas las respuestas hasta el ${st.cutoffFechaText} ya están en tu base.`);
    } else {
      I('ok', `Se detectaron ${st.totalNewCount} ACTIVIDAD(ES) NUEVA(S) dentro del corte (${st.cutoffFechaText}) con un total de ${st.newAbordadas.toLocaleString('es-VE')} personas abordadas (${st.newMasc.toLocaleString('es-VE')} masculinos y ${st.newFem.toLocaleString('es-VE')} femeninas).`);
      I('ok', `Además te creé la pestaña "NUEVAS_PARA_COPIAR" que contiene únicamente esas ${st.totalNewCount} filas nuevas del corte (excluyendo las ROJAS del día ${st.excludedFechaText}) para pegar directo al final de BD ACTIVIDADES COMPILADA.xlsx.`);
    }
    if (st.newLateCount > 0) {
      I('warn', `¡ATENCIÓN! De las ${st.totalNewCount} actividades nuevas del corte, ${st.newGreenCount} son del mes actual (VERDE) y ${st.newLateCount} tienen Fecha de Actividad de un MES ANTERIOR (AMARILLO):`);
      items.push({ lvl: 'lateTable' });
    } else if (st.totalNewCount > 0) {
      I('ok', 'Todas las actividades nuevas del corte pertenecen al mes en curso.');
    }
    if (st.todayRedCount > 0) {
      I('err', `🛑 ACTIVIDADES EN ROJO (FUERA DE LA FECHA DE CORTE - DÍA ${st.excludedFechaText}): Se detectaron ${st.todayRedCount} actividad(es) cargadas el día ${st.excludedFechaText} (${st.todayAbordadas.toLocaleString('es-VE')} personas). Se pintaron de ROJO en BD_ACTIVIDADES y NO se incluyeron en NUEVAS_PARA_COPIAR ni se subieron a Google Drive porque solo se pueden colocar hasta el día ${st.cutoffFechaText}:`);
      items.push({ lvl: 'todayTable' });
    }
  } else {
    I('warn', baseNote);
  }
  I('blank', '');

  I('head', '2. DISTRIBUCIÓN DE LAS ACTIVIDADES NUEVAS');
  if (st.totalNewCount > 0) {
    const estSummary = Object.entries(st.newByEstado).map(([k, v]) => `${k} (${v})`).join(', ');
    const espSummary = Object.entries(st.newByEspacio).map(([k, v]) => `${k} (${v})`).join(', ');
    I('item', `Por Estado: ${estSummary}`);
    I('item', `Por Espacio de Acción: ${espSummary}`);
  } else {
    I('info', 'No hay actividades nuevas en este corte.');
  }
  I('blank', '');

  I('head', '3. DEPURACIÓN Y CORRECCIONES AUTOMÁTICAS REALIZADAS');
  I('ok', `Se unificaron las 64 columnas salteadas del formulario de Google en las 27 columnas exactas de BD_ACTIVIDADES (y también en la hoja TABLA_22_CAMPOS de 22 columnas).`);
  I('item', `24 columnas de Municipio consolidadas en 1 sola (${st.fixedMunCount} normalizados de "Bolivariano Libertador" a "Libertador").`);
  I('item', `2 columnas de Parroquia consolidadas en 1 sola (${st.fixedParCount} protegidos como texto "23 de Enero" para evitar que Excel lo cambie a número 46045).`);
  I('item', `12 columnas de Tipo de Actividad consolidadas en 1 sola (${st.multiTipoJoinedCount} actividades múltiples combinadas con " / ").`);
  I('item', `4 columnas de Comités de Prevención consolidadas en 1 sola.`);
  I('item', `${st.fixedOrgCount} nombres de Organismos de Seguridad estandarizados al catálogo oficial (FANB - GNB, PNB, POLICÍA ESTADAL, POLICÍA MUNICIPAL, etc.).`);
  I('item', `${st.fixedCoordCount} nombres de Coordinadores limpiados (espacios dobles y formato Nombre Propio respetando siglas TSU, SNA, OVD, Lcdo., Profa.).`);

  const stamp = new Date().toISOString().slice(0, 16).replace(/[:T]/g, '-');
  const outName = `Actividades_Depuradas_${stamp}.xlsx`;
  const outPath = path.join(outDir, outName);

  await writeActividadesXlsx(outPath, data, items);
  // Liberar tablas completas en memoria tras generar el Excel de salida (ideal para PCs de 2GB-4GB RAM)
  data.bdRows = null;
  data.promptRows = null;
  data.marks = null;
  baseInfo = null;

  console.log(c.bCyan('  │   ') + c.bGreen('Progreso: [████████████████████] 100% ') + c.white('(Excel local generado con éxito)'));
  console.log(c.bCyan('  └──────────────────────────────────────────────────────────────────────────────┘'));
  console.log('');

  // --------------------------------------------------------------------------
  // PASO 4 DE 4: Sincronización Cloud con BD ACTIVIDADES COMPILADA en Drive + Base Local
  // --------------------------------------------------------------------------
  console.log(c.bCyan('  ┌── [ PASO 4 DE 4 ] ') + c.white('☁️  Sincronización Cloud con Google Drive y Base Local') + c.bCyan(' ──┐'));
  console.log(c.bCyan('  │'));
  await updateLocalBaseActividades(basePath, data.newBdRows || [], msg => console.log(c.bGreen(msg)));
  await syncActividadesDrive(appDir, data.newBdRows || [], msg => console.log(c.bCyan(msg)));
  console.log(c.bCyan('  │'));
  console.log(c.bCyan('  │   ') + c.bGreen('Progreso: [████████████████████] 100% ') + c.white('(Base Compilada en Drive verificada)'));
  console.log(c.bCyan('  └──────────────────────────────────────────────────────────────────────────────┘'));
  console.log('');

  // Print audit summary in terminal
  console.log(c.white('  ───────────────── DETALLES Y AUDITORÍA DE ACTIVIDADES V4.0 ─────────────────'));
  items.forEach(it => {
    if (it.lvl === 'blank') return;
    if (it.lvl === 'todayTable') {
      if (data.todayList && data.todayList.length > 0) {
        data.todayList.slice(0, 12).forEach(l => {
          console.log('    ' + c.red(`- [ROJO • NO COPIADA] Fila ${l.filaResp} | Cargada: ${l.fechaCarga} ${l.horaCarga} | ${l.estado} | ${l.coordinador} (${l.abordadas} pers.)`));
        });
        if (data.todayList.length > 12) {
          console.log('    ' + c.dim(`  ... y ${data.todayList.length - 12} más en ROJO (ver tabla completa en la hoja REVISAR).`));
        }
      }
      return;
    }
    if (it.lvl === 'lateTable') {
      if (data.lateList.length > 0) {
        data.lateList.slice(0, 8).forEach(l => {
          console.log('    ' + c.yellow(`- Fila ${l.filaResp} | Realizada: ${l.fechaAct} (${l.mesAct}) | ${l.estado} | ${l.coordinador}`));
        });
        if (data.lateList.length > 8) {
          console.log('    ' + c.dim(`  ... y ${data.lateList.length - 8} más (ver tabla completa en la hoja REVISAR).`));
        }
      }
      return;
    }
    if (it.lvl === 'head') console.log('\n  ' + c.gold('== ' + it.t + ' =='));
    else if (it.lvl === 'err' || it.lvl === 'legendToday') console.log('  ' + c.red('[ROJO] ' + it.t));
    else if (it.lvl === 'warn') console.log('  ' + c.yellow('[!] ' + it.t));
    else if (it.lvl === 'item') console.log('    ' + c.dim('- ' + it.t));
    else console.log('  ' + c.gray(it.t));
  });
  console.log('');

  // --------------------------------------------------------------------------
  // PANEL DASHBOARD FINAL (VERSIÓN 4.0)
  // --------------------------------------------------------------------------
  console.log(c.bGreen('  ╔══════════════════════════════════════════════════════════════════════════════╗'));
  console.log(c.bGreen('  ║') + c.white('              ✨ ¡DEPURACIÓN Y SINCRONIZACIÓN COMPLETADAS! ✨                 ') + c.bGreen('║'));
  console.log(c.bGreen('  ║') + c.gold('        DEPURADOR DE ACTIVIDADES DE PREVENCIÓN OVD • VERSIÓN 4.0 CLOUD        ') + c.bGreen('║'));
  console.log(c.bGreen('  ╠══════════════════════════════════════════════════════════════════════════════╣'));
  console.log(c.bGreen('  ║                                                                              ║'));
  console.log(c.bGreen('  ║   ') + c.bCyan('📄 RESPALDO EXCEL EN TU PC:') + '                                               ' + c.bGreen('║'));
  console.log(c.bGreen('  ║      ') + c.white(outName.padEnd(72)) + c.bGreen('║'));
  console.log(c.bGreen('  ║                                                                              ║'));
  console.log(c.bGreen('  ║   ') + c.bCyan('📁 CARPETA DE SALIDA:') + '                                                    ' + c.bGreen('║'));
  console.log(c.bGreen('  ║      ') + c.dim(outDir.padEnd(72)) + c.bGreen('║'));
  console.log(c.bGreen('  ║                                                                              ║'));
  console.log(c.bGreen('  ║   ') + c.bCyan('📊 MÉTRICAS DE LA OPERACIÓN v4.0:') + '                                         ' + c.bGreen('║'));
  const sTot = `• Total Respuestas Depuradas : ${st.totalResp.toLocaleString('es-VE')} actividades (Corte: ${st.cutoffFechaText})`;
  console.log(c.bGreen('  ║      ') + c.gray(sTot.padEnd(72)) + c.bGreen('║'));
  const sNuevas = `• Actividades Nuevas (Corte) : ${st.totalNewCount} (${st.newGreenCount} VERDE + ${st.newLateCount} AMARILLO)`;
  console.log(c.bGreen('  ║      ') + c.bYellow(sNuevas.padEnd(72)) + c.bGreen('║'));
  const sRojas = `• En ROJO (Día ${st.excludedFechaText})   : ${st.todayRedCount} excluidas (${st.todayAbordadas.toLocaleString('es-VE')} pers. • No se copian hoy)`;
  console.log(c.bGreen('  ║      ') + c.red(sRojas.padEnd(72)) + c.bGreen('║'));
  const sPers = `• Personas Abordadas (Nuevas): ${st.newAbordadas.toLocaleString('es-VE')} (${st.newMasc.toLocaleString('es-VE')} Masc. / ${st.newFem.toLocaleString('es-VE')} Fem.)`;
  console.log(c.bGreen('  ║      ') + c.gray(sPers.padEnd(72)) + c.bGreen('║'));
  const sHojas = `• Hojas en el Excel          : BD_ACTIVIDADES, NUEVAS_PARA_COPIAR, TABLA_22, REVISAR`;
  console.log(c.bGreen('  ║      ') + c.bCyan(sHojas.padEnd(72)) + c.bGreen('║'));
  const sDrive = `• Estado Google Drive        : BD ACTIVIDADES COMPILADA Sincronizada`;
  console.log(c.bGreen('  ║      ') + c.gold(sDrive.padEnd(72)) + c.bGreen('║'));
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
