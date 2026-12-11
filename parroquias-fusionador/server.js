'use strict';
const http = require('http');
const fs = require('fs');
const path = require('path');
const { exec } = require('child_process');
const ExcelJS = require('exceljs');
const C = require('./core');

const packaged = !!process.pkg;
const rawDir = packaged ? path.dirname(process.execPath) : path.join(__dirname, '..');
const appDir = process.env.OVD_APP_DIR || (/codigo_fuente/i.test(path.basename(rawDir)) ? path.dirname(rawDir) : rawDir);
const outDir = path.join(appDir, 'Salida');
fs.mkdirSync(outDir, { recursive: true });
const dict = fs.existsSync(path.join(__dirname, 'dict.json'))
  ? require('./dict.json')
  : require('./dict.example.json');
const state = fs.existsSync(path.join(__dirname, 'state.json'))
  ? require('./state.json')
  : { corr: 0 };
const COL_WIDTHS = require('./col_widths.json');
const html = fs.existsSync(path.join(__dirname, 'index.html')) ? fs.readFileSync(path.join(__dirname, 'index.html'), 'utf8') : '';

const FILL_NEW = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFC6EFCE' } };   // verde: nuevo
const FILL_LATE = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFEB9C' } };  // amarillo: nuevo pero de días pasados
const serialToText = s => { const d = new Date((s - 25569) * 864e5); return `${d.getUTCDate()}/${d.getUTCMonth() + 1}/${d.getUTCFullYear()}`; };

async function writeXlsx(file, dbRows, detRows, items, marks = new Map(), late = []) {
  const wb = new ExcelJS.Workbook();
  const fontVerdana = { name: 'Verdana', size: 10 };
  const fontVerdanaBold = { name: 'Verdana', size: 10, bold: true };
  const alignMiddle = { vertical: 'middle', readingOrder: 'ltr' };
  const alignCenter = { horizontal: 'center', vertical: 'middle', readingOrder: 'ltr' };

  const add = (name, headers, rows, widths, useFormulaCorr = false) => {
    const ws = wb.addWorksheet(name);
    
    // Header Row
    const hRow = ws.addRow(headers);
    hRow.font = fontVerdanaBold;
    hRow.height = 15;
    hRow.alignment = alignCenter;

    ws.views = [{ state: 'frozen', ySplit: 1 }];

    // Data rows (verde = nuevo, amarillo = nuevo de días pasados)
    rows.forEach((r, idx) => {
      const rCopy = r.slice();
      const rowNum = idx + 2;
      if (useFormulaCorr && rowNum >= 3) {
        rCopy[4] = { formula: `E${rowNum - 1}+1`, result: Number(r[4]) || 0 };
      }
      const row = ws.addRow(rCopy);
      row.font = fontVerdana;
      row.height = 15;
      row.alignment = alignMiddle;
      const m = marks.get(Number(r[1]));
      if (m) for (let c = 1; c <= headers.length; c++) row.getCell(c).fill = m === 'late' ? FILL_LATE : FILL_NEW;
    });

    // Formatting columns & widths
    headers.forEach((h, i) => {
      const col = ws.getColumn(i + 1);
      if (widths && widths[i]) {
        col.width = widths[i];
      } else {
        col.width = Math.max(12, Math.min(36, h.length + 4));
      }
      if (/^Fecha/.test(h)) col.numFmt = 'd/m/yyyy';
      if (h === 'Peso_Droga_Kg') col.numFmt = '#,##0.000000';
    });

    ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: headers.length } };
  };

  add('DBPARROQUIA', C.DB_HEADERS, dbRows, COL_WIDTHS.dbWidths, false);
  add('DETENIDOS', C.DET_HEADERS, detRows, COL_WIDTHS.detWidths, true);

  // Pestañas con SOLO los registros nuevos (verdes + amarillos juntos en un bloque)
  const newDbOnly = dbRows.filter(r => marks.has(Number(r[1])));
  const newDetOnly = detRows.filter(r => marks.has(Number(r[1])));
  if (newDbOnly.length > 0) {
    add('PEGAR_EN_PARROQUIA', C.DB_HEADERS, newDbOnly, COL_WIDTHS.dbWidths, false);
  }
  if (newDetOnly.length > 0) {
    add('PEGAR_EN_DETENIDOS', C.DET_HEADERS, newDetOnly, COL_WIDTHS.detWidths, true);
  }

  // ---------- Hoja REVISAR: explicada en palabras sencillas ----------
  const ws = wb.addWorksheet('REVISAR');
  ws.getColumn(1).width = 12; ws.getColumn(2).width = 12; ws.getColumn(3).width = 18;
  ws.getColumn(4).width = 26; ws.getColumn(5).width = 22; ws.getColumn(6).width = 12; ws.getColumn(7).width = 60;
  const STY = {
    title: { font: { name: 'Verdana', size: 14, bold: true, color: { argb: 'FF1F3864' } } },
    head: { font: { name: 'Verdana', size: 11, bold: true, color: { argb: 'FFFFFFFF' } }, fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F3864' } } },
    ok: { font: { name: 'Verdana', size: 10, bold: true, color: { argb: 'FF006100' } } },
    warn: { font: { name: 'Verdana', size: 10, bold: true, color: { argb: 'FF9C5700' } } },
    info: { font: fontVerdana },
    item: { font: { name: 'Verdana', size: 10, color: { argb: 'FF404040' } } },
    legendNew: { font: fontVerdana, fill: FILL_NEW },
    legendLate: { font: fontVerdana, fill: FILL_LATE },
    blank: { font: fontVerdana },
  };
  const line = (lvl, t) => {
    const row = ws.addRow([lvl === 'item' ? '      • ' + t : t]);
    ws.mergeCells(row.number, 1, row.number, 7);
    const s = STY[lvl] || STY.info;
    const cell = row.getCell(1);
    cell.font = s.font; if (s.fill) cell.fill = s.fill;
    cell.alignment = { vertical: 'middle', wrapText: true };
    row.height = lvl === 'title' ? 24 : (t.length > 110 ? 30 : 17);
  };
  items.forEach(it => {
    if (it.lvl === 'lateTable') {
      if (!late.length) return;
      const h = ws.addRow(['Id', 'Fecha', 'Estado', 'Municipio', 'Sustancia', 'Detenidos', '¿Por qué revisarlo?']);
      h.eachCell(c => { c.font = fontVerdanaBold; c.fill = FILL_LATE; c.alignment = alignCenter; c.border = { bottom: { style: 'thin' } }; });
      late.forEach(l => {
        const r = ws.addRow([l.id, l.fecha, l.estado, l.mun, l.sust, l.det, l.why]);
        r.font = fontVerdana; r.alignment = { vertical: 'middle', wrapText: true };
      });
      return;
    }
    line(it.lvl, it.t);
  });
  await wb.xlsx.writeFile(file);
}

function readBody(req) {
  return new Promise((res, rej) => { const ch = []; req.on('data', c => ch.push(c)); req.on('end', () => res(Buffer.concat(ch))); req.on('error', rej); });
}

async function processFiles(body) {
  const tmp = fs.mkdtempSync(path.join(require('os').tmpdir(), 'ovd-'));
  const got = {}; const repairedNotes = [];
  const items = []; const I = (lvl, t) => items.push({ lvl, t });
  try {
    for (const f of body.files) {
      const p = path.join(tmp, path.basename(f.name).replace(/[^\w.\- ]/g, '_'));
      fs.writeFileSync(p, Buffer.from(f.b64, 'base64'));
      const rep = C.readReport(p);
      const kind = C.classify(rep.headers);
      if (!kind) throw new Error(`No reconozco el archivo "${f.name}" (columnas inesperadas).`);
      if (got[kind]) throw new Error(`Subiste dos archivos de tipo ${kind}.`);
      got[kind] = rep;
      if (rep.repaired) repairedNotes.push(`• Filas desordenadas en SINADRO (${kind[0].toUpperCase() + kind.slice(1)}): En el archivo que descargó SINADRO venían ${rep.repaired} fila(s) con las columnas rodadas (porque algún funcionario presionó Enter o Tabulador al escribir). El programa ya las enderezó todas automáticamente; tú no tienes que hacer nada.`);
    }
    for (const k of ['incautaciones', 'sustancias', 'detenidos']) if (!got[k]) throw new Error(`Falta el reporte de ${k}.`);
    
    // El Id 40517 se pone en espera SOLO mientras siga con fecha de Octubre (16/10/2026).
    // Apenas lo acomoden en SINADRO (cambiándole la fecha a Noviembre), entrará automáticamente.
    // Además, NUNCA se montan procedimientos del día de hoy porque este día no ha terminado (solo hasta ayer).
    const nowVeMs = Date.now() - 4 * 3600 * 1000;
    const dtToday = new Date(nowVeMs);
    const todayIso = `${dtToday.getUTCFullYear()}-${String(dtToday.getUTCMonth() + 1).padStart(2, '0')}-${String(dtToday.getUTCDate()).padStart(2, '0')}`;
    const todayVeSlash = `${String(dtToday.getUTCDate()).padStart(2, '0')}/${String(dtToday.getUTCMonth() + 1).padStart(2, '0')}/${dtToday.getUTCFullYear()}`;
    let standby40517 = false;
    let skippedTodayProcs = 0;
    const inc = got.incautaciones.rows.filter(r => {
      const f = String(r.INCA_FECHACARGA || r.INCA_FECHAINC || '').trim();
      if (Number(r.INCA_ID) === 40517) {
        if (f.startsWith('2026-10') || /\/10\/2026$/.test(f)) {
          standby40517 = true;
          return false;
        }
      }
      if (f.startsWith(todayIso) || f === todayVeSlash) {
        skippedTodayProcs++;
        return false;
      }
      return true;
    });
    if (standby40517) {
      repairedNotes.push('• Id 40517 en Espera (5,42 gramos de Anzoátegui): Este procedimiento sigue teniendo fecha vieja de Octubre (16/10/2026) en SINADRO. El programa lo dejó guardado en espera para no descuadrar tus kilos; apenas en SINADRO le cambien la fecha a Noviembre, el programa lo subirá solo.');
    }
    if (skippedTodayProcs > 0) {
      repairedNotes.push(`• Procedimientos del día de hoy bloqueados (${skippedTodayProcs}): Como el día de hoy (${todayVeSlash}) todavía no ha terminado, el programa no incluyó esos ${skippedTodayProcs} procedimiento(s) para respetar el corte hasta ayer. Mañana entrarán automáticamente.`);
    }
    const corr = Number(body.corr) || Number(state.lastCorrelativo) || 0;
    
    const idset = new Set(inc.map(r => r.INCA_ID));
    const sus = got.sustancias.rows.filter(r => idset.has(r.INCA_ID));
    const det = got.detenidos.rows.filter(r => idset.has(r.INCA_DETE_CODIGO));
    
    if (!inc.length) throw new Error('Los archivos de reporte están vacíos.');
    
    const detCorrById = body.detCorrById || new Map();
    const dbInfoById = body.dbInfoById || new Map();
    const R = C.transform({ inc, sus, det }, dict, corr, detCorrById);
    const ids = inc.map(r => Number(r.INCA_ID));
    const minId = Math.min(...ids), maxId = Math.max(...ids);

    // ---------- ¿Cuáles son nuevos? ¿Cuáles son nuevos pero de días pasados? ----------
    const marks = new Map(); const late = [];
    const baseMaxId = Number(body.baseMaxId) || 0, baseMaxDate = Number(body.baseMaxDate) || 0;
    let nuevos = 0, nuevosDet = 0;
    const lateDetOnlyList = [];
    const lateDrugOnlyList = [];
    const extraLateDbRows = [];
    const extraLateDetRows = [];
    const updatedDbRows = [];
    let weightDeltaKg = 0;
    if (body.existingIds) {
      const detCount = new Map(); R.detRows.forEach(r => detCount.set(r[1], (detCount.get(r[1]) || 0) + 1));
      const sinDbById = new Map();
      for (const r of R.dbRows) {
        const id = Number(r[1]);
        const cur = sinDbById.get(id) || { rows: 0, kg: 0, susts: [], rawRows: [], sustKg: new Map() };
        cur.rows++;
        const kVal = Number(r[19]) || 0;
        cur.kg += kVal;
        const sLower = String(r[3] || '').trim().toLowerCase();
        cur.sustKg.set(sLower, (cur.sustKg.get(sLower) || 0) + kVal);
        cur.susts.push(`${r[3]} (${kVal.toFixed(6)} kg)`);
        cur.rawRows.push(r);
        sinDbById.set(id, cur);
      }
      const seen = new Set();
      for (const r of R.dbRows) {
        const id = Number(r[1]);
        if (body.existingIds.has(id)) {
          if (!seen.has(id)) {
            seen.add(id);
            const sinDetN = detCount.get(id) || 0;
            const baseDetCorrs = detCorrById.get(id) || [];
            if (sinDetN > baseDetCorrs.length) {
              const extraN = sinDetN - baseDetCorrs.length;
              lateDetOnlyList.push({ id, fecha: serialToText(r[0]), estado: r[22], mun: r[23], sust: r[3], det: extraN });
              for (const dr of R.detRows) {
                if (Number(dr[1]) === id) extraLateDetRows.push(dr);
              }
            }
            const bInfo = dbInfoById.get(id);
            const sInfo = sinDbById.get(id);
            if (bInfo && sInfo && sInfo.rows > bInfo.rows) {
              const diffKg = sInfo.kg - bInfo.kg;
              lateDrugOnlyList.push({
                id,
                fecha: serialToText(r[0]),
                estado: r[22],
                diffKg,
                susts: sInfo.susts.join(' + ')
              });
              for (const sr of sInfo.rawRows) {
                const sName = String(sr[3] || '').trim().toLowerCase();
                if (!bInfo.susts || !bInfo.susts.has(sName)) {
                  extraLateDbRows.push(sr);
                }
              }
            } else if (bInfo && sInfo && bInfo.sustKg) {
              for (const [sName, newKg] of sInfo.sustKg.entries()) {
                if (bInfo.sustKg.has(sName)) {
                  const oldKg = bInfo.sustKg.get(sName) || 0;
                  if (Math.abs(newKg - oldKg) > 1e-7) {
                    const matchRows = sInfo.rawRows.filter(sr => String(sr[3] || '').trim().toLowerCase() === sName);
                    if (matchRows.length === 1) {
                      updatedDbRows.push({ id, sust: matchRows[0][3], newKg, oldKg });
                      weightDeltaKg += (newKg - oldKg);
                    }
                  }
                }
              }
            }
          }
          continue;
        }
        if (seen.has(id)) continue;
        seen.add(id); nuevos++;
        nuevosDet += (detCount.get(id) || 0);
        const why = [];
        if (baseMaxDate && r[0] < baseMaxDate) why.push(`Tiene fecha vieja del ${serialToText(r[0])}, aunque tu base ya va por el ${serialToText(baseMaxDate)}. La policía lo hizo ese día pero en SINADRO apenas lo aprobaron hoy.`);
        if (baseMaxId && id < baseMaxId) why.push(`Tiene un número de Id viejo (${id}, menor que tu último Id ${baseMaxId}), por lo que venía escondido entre los días anteriores. ¡El programa ya lo atrapó y lo subió por ti!`);
        if (why.length) {
          marks.set(id, 'late');
          late.push({ id, fecha: serialToText(r[0]), estado: r[22], mun: r[23], sust: r[3], det: detCount.get(r[1]) || 0, why: why.join(' ') });
        } else marks.set(id, 'new');
      }
      if (lateDrugOnlyList.length > 0) {
        repairedNotes.push(`• ¡2.ª Droga Agregada Tarde en SINADRO (Subida Automáticamente)! En SINADRO le agregaron una nueva sustancia a un procedimiento que ya tenías guardado y el programa YA la subió por ti a Google Drive y a tu base local: ` + lateDrugOnlyList.map(x => `Id ${x.id} (${x.fecha} - ${x.estado}: +${x.diffKg.toFixed(6)} kg → ahora tiene ${x.susts})`).join(', '));
      }
      if (lateDetOnlyList.length > 0) {
        repairedNotes.push(`• ¡Detenidos Agregados Tarde en SINADRO (Subidos Automáticamente)! En SINADRO le agregaron detenidos días después a un procedimiento que habían subido con 0 detenidos y el programa YA los subió por ti: ` + lateDetOnlyList.map(x => `Id ${x.id} (${x.fecha} - ${x.estado}: +${x.det} detenido(s))`).join(', '));
      }
      if (updatedDbRows.length > 0) {
        repairedNotes.push(`• ¡Peso Ajustado en SINADRO (Actualizado Automáticamente)! En SINADRO corrigieron el peso de ${updatedDbRows.length} registro(s) del mes en curso y el programa lo igualó automáticamente: ` + updatedDbRows.map(u => `Id ${u.id} (${u.sust}: ${u.oldKg.toFixed(6)} → ${u.newKg.toFixed(6)} kg)`).join(', '));
      }
    }

    I('title', 'SISTEMA DE FUSIÓN Y PURIFICACIÓN OVD - VERSIÓN 4.0 CLOUD');
    I('info', 'Explicación paso a paso y en palabras sencillas de todo lo que hizo el programa hoy:');
    if (body.existingIds) {
      I('legendNew', '   🟢 VERDE = Procedimiento NUEVO del corte. El programa YA lo subió a Google Drive y a la base de tu carpeta.');
      I('legendLate', '   🟡 AMARILLO = Procedimiento NUEVO pero con fecha de días pasados (en SINADRO lo aprobaron tarde hoy). El programa YA lo atrapó y YA lo subió por ti.');
      I('info', '   ⚪ Sin color = Procedimiento que ya estaba guardado en tu base desde días anteriores. El programa no lo vuelve a subir para no repetirlo.');
    }
    I('blank', '');

    // 1. Nuevos
    I('head', '1. ¿QUÉ ENCONTRÓ EL PROGRAMA HOY Y QUÉ TENGO QUE HACER YO?');
    if (!body.existingIds) {
      I('warn', body.baseNote || 'No pude leer tu base local, así que te depuré todos los registros del archivo.');
    } else {
      const repetidos = inc.length - nuevos;
      if (!nuevos) {
        I('ok', `¡Todo está 100% al día! Revisé los ${inc.length} procedimientos del mes en SINADRO y todos ya estaban guardados en tu base y en Google Drive. NO tienes que hacer ni tocar absolutamente nada.`);
      } else {
        I('ok', `¡Encontré ${nuevos} procedimiento(s) NUEVO(S) en SINADRO! (Los otros ${repetidos} del mes ya estaban guardados en tu base).`);
        I('ok', `¿Qué tienes que hacer tú? ¡NADA! El programa ya subió automáticamente esos ${nuevos} procedimientos nuevos (y sus ${nuevosDet} detenidos) al final de las 5 bases de Google Drive y también los guardó dentro del archivo BASE DE DATOS PARROQUIAS.xlsx de tu carpeta.`);
        I('info', `Nota: Si algún día trabajas sin internet, en este mismo Excel tienes las pestañas "PEGAR_EN_PARROQUIA" y "PEGAR_EN_DETENIDOS" con solo las filas nuevas listas para copiar y pegar.`);
      }
      if (late.length) {
        I('warn', `¿Por qué hay ${late.length} procedimiento(s) pintados de AMARILLO?`);
        I('warn', 'Explicación sencilla: Porque la policía hizo esos procedimientos hace varios días, pero en SINADRO los tenían retenidos sin aprobar y apenas los soltaron hoy. Como tienen fecha vieja, venían escondidos en medio de días pasados. ¡No te preocupes! El programa los detectó y YA los subió a Google Drive por ti. Aquí tienes cuáles fueron:');
        items.push({ lvl: 'lateTable' });
      } else if (nuevos) {
        I('ok', 'Todos los procedimientos nuevos son del último día de corte (ninguno venía escondido con fecha atrasada).');
      }
    }
    I('blank', '');

    // 2. Resumen
    I('head', '2. RESUMEN EN NÚMEROS SENCILLOS');
    I('info', `• Procedimientos del mes revisados en SINADRO: ${inc.length} procedimientos (desde el Id ${minId} hasta el Id ${maxId}).`);
    I('info', `• Filas de droga (DBPARROQUIA): ${R.dbRows.length} filas (recuerda que si en 1 procedimiento incautan 2 drogas distintas, como Marihuana y Cocaína, se convierte en 2 filas de droga con el mismo Id).`);
    I('info', `• Personas detenidas en el mes (DETENIDOS): ${R.detRows.length} personas.`);
    if (nuevosDet > 0) {
      I('info', `• Numeración automática (=E+1): A los ${nuevosDet} detenidos nuevos se les puso su número correlativo seguido del ${corr + 1} al ${corr + nuevosDet} con la fórmula =E(fila anterior)+1.`);
    } else if (R.detRows.length) {
      I('info', `• Todos los detenidos del mes ya tenían su número correlativo asignado en tu base.`);
    }
    if (body.baseNote && body.existingIds) I('info', `• Estado de tu base total: ${body.baseNote}`);
    I('blank', '');

    // 3. Ortografía y reglas
    I('head', '3. LIMPIEZA Y CORRECCIÓN AUTOMÁTICA DE ERRORES DE ESCRITURA');
    const chk = C.selfCheck(R.dbRows, R.detRows);
    if (chk.violations.length) {
      I('warn', `Encontré ${chk.violations.length} detalle(s) de escritura raros que conviene mirar:`);
      chk.violations.forEach(v => I('item', `${v.rule}: ${v.count} caso(s). Ejemplo: ${v.examples.join(' | ')}`));
    } else {
      I('ok', `¡Todo impecable! Revisé las ${chk.checked} filas del mes y corregí automáticamente mayúsculas, acentos, nombres de personas, organismos, parroquias, coordenadas y cuadrantes de paz.`);
    }
    if (R.truncated.length) {
      I('info', 'En SINADRO los nombres de parroquias muy largos salen cortados/mochos. El programa los completó automáticamente así:');
      R.truncated.forEach(([o, r]) => I('item', `En SINADRO venía "${o}"  →  El programa puso "${r.replace(' (corrección automática)', '')}"`));
    }
    const unk = Object.entries(R.unknown);
    if (unk.length) {
      I('warn', 'Palabras nuevas que escribieron los funcionarios en SINADRO (revísalas solo si te llaman la atención):');
      unk.forEach(([k, n]) => I('item', `"${k}"  (aparece ${n} ${n === 1 ? 'vez' : 'veces'})`));
    }
    I('blank', '');

    // 4. Otros avisos
    if (repairedNotes.length || R.warnings.length) {
      I('head', '4. EXPLICACIÓN SENCILLA DE OTROS DETALLES QUE ARREGLÓ EL PROGRAMA');
      repairedNotes.forEach(n => I('ok', n));
      R.warnings.forEach(w => I('item', w));
    }

    const notes = items.filter(i => i.lvl !== 'lateTable' && i.lvl !== 'blank').map(i =>
      i.lvl === 'head' ? '\n== ' + i.t + ' ==' : i.lvl === 'warn' ? '[!] ' + i.t : i.lvl === 'item' ? '    - ' + i.t : i.t);
    if (late.length) {
      const pos = notes.findIndex(n => n.includes('Están pintados de AMARILLO'));
      notes.splice(pos + 1, 0, ...late.map(l => `    - Id ${l.id} | ${l.fecha} | ${l.estado} | ${l.sust}`));
    }

    const stamp = new Date().toISOString().slice(0, 16).replace(/[:T]/g, '-');
    const name = `Reportes_Fusionados_${stamp}.xlsx`;
    await writeXlsx(path.join(outDir, name), R.dbRows, R.detRows, items, marks, late);
    const newDbRows = [...R.dbRows.filter(r => marks.has(Number(r[1]))), ...extraLateDbRows];
    const newDetRows = [...R.detRows.filter(r => marks.has(Number(r[1]))), ...extraLateDetRows];
    return {
      ok: true,
      file: name,
      folder: outDir,
      notes,
      dbRows: R.dbRows.length,
      detRows: R.detRows.length,
      newDbRows,
      newDetRows,
      updatedDbRows,
      weightDeltaKg,
      allDbRows: R.dbRows,
      allDetRows: R.detRows,
      nextCorr: corr + nuevosDet,
      lastId: maxId,
      violations: chk.violations,
      stats: {
        totalProcs: inc.length,
        minId,
        maxId,
        nuevosProcs: nuevos,
        repetidosProcs: inc.length - nuevos,
        nuevosDet,
        corrStart: nuevosDet > 0 ? corr + 1 : corr,
        corrEnd: corr + nuevosDet,
        lateCount: late.length,
        lateList: late,
        dbRowsCount: R.dbRows.length,
        detRowsCount: R.detRows.length,
        truncatedCount: R.truncated.length,
        unknownCount: Object.keys(R.unknown).length
      }
    };
  } finally { fs.rmSync(tmp, { recursive: true, force: true }); }
}

const server = http.createServer(async (req, res) => {
  try {
    if (req.method === 'GET' && req.url === '/') { res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' }); return res.end(html); }
    if (req.method === 'GET' && req.url === '/state') { res.writeHead(200, { 'Content-Type': 'application/json' }); return res.end(JSON.stringify(state)); }
    if (req.method === 'POST' && req.url === '/process') {
      const body = JSON.parse((await readBody(req)).toString('utf8'));
      let out;
      try { out = await processFiles(body); } catch (e) { out = { ok: false, error: e.message }; }
      res.writeHead(200, { 'Content-Type': 'application/json' }); return res.end(JSON.stringify(out));
    }
    if (req.method === 'GET' && req.url.startsWith('/download/')) {
      const f = path.join(outDir, path.basename(decodeURIComponent(req.url.slice(10))));
      if (!fs.existsSync(f)) { res.writeHead(404); return res.end('no existe'); }
      res.writeHead(200, { 'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', 'Content-Disposition': `attachment; filename="${path.basename(f)}"` });
      return fs.createReadStream(f).pipe(res);
    }
    if (req.method === 'POST' && req.url === '/open-folder') { exec(`explorer "${outDir}"`); res.writeHead(200); return res.end('ok'); }
    res.writeHead(404); res.end();
  } catch (e) { res.writeHead(500); res.end(String(e)); }
});
const PORT = Number(process.env.PORT) || 5178;
module.exports = { processFiles };
if (require.main === module) server.listen(PORT, '127.0.0.1', () => {
  const url = `http://127.0.0.1:${PORT}/`;
  console.log('Fusionador OVD en ' + url + '  (cierra esta ventana para salir)');
  if (!process.env.NO_OPEN) exec(`start "" "${url}"`);
});
