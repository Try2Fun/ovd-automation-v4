'use strict';
// Lee BASE DE DATOS PARROQUIAS.xlsx (solo lectura, en streaming) para saber:
//  - el último Numero_Correlativo de la hoja DETENIDOS (para continuar la numeración al final de la tabla)
//  - los Id que ya existen en la hoja DBPARROQUIA (para avisar de registros repetidos)
const ExcelJS = require('exceljs');

const val = v => (v && typeof v === 'object' && 'result' in v) ? v.result : v;

async function readBaseInfo(file, targetYear, targetMonth) {
  const reader = new ExcelJS.stream.xlsx.WorkbookReader(file, { sharedStrings: 'cache', hyperlinks: 'ignore', styles: 'ignore', worksheets: 'emit' });
  const ids = new Set();
  const detCorrById = new Map();
  const dbInfoById = new Map(); // id -> { rows: 0, kg: 0, keys: Set('Sustancia|Kg') }
  const yearIds = new Set();
  const monthIds = new Set();
  let yearKg = 0, monthKg = 0, yearDets = 0, monthDets = 0;
  let maxCorr = 0, maxId = 0, rowsDB = 0, rowsDet = 0, maxDate = 0;
  // Fecha_Inc puede venir como número de Excel o como fecha
  const toSerial = v => {
    v = val(v);
    if (v instanceof Date) return Math.round(v.getTime() / 864e5) + 25569;
    const n = Number(v);
    return n > 30000 && n < 80000 ? Math.floor(n) : 0;
  };
  for await (const ws of reader) {
    if (ws.name === 'DBPARROQUIA') {
      for await (const row of ws) {
        if (row.number === 1) continue;
        const id = Number(val(row.getCell(2).value));
        const sust = String(val(row.getCell(4).value) || '').trim().toLowerCase();
        const kg = Number(val(row.getCell(20).value)) || 0;
        const yr = Number(val(row.getCell(28).value)) || 0;
        const mo = Number(val(row.getCell(29).value)) || 0;
        if (targetYear && yr === targetYear) {
          yearKg += kg;
          if (targetMonth && mo === targetMonth) {
            monthKg += kg;
          }
        }
        if (id > 0) {
          ids.add(id);
          rowsDB++;
          if (id > maxId) maxId = id;
          const prev = dbInfoById.get(id) || { rows: 0, kg: 0, susts: new Set(), sustKg: new Map() };
          prev.rows++;
          prev.kg += kg;
          if (sust) {
            prev.susts.add(sust);
            prev.sustKg.set(sust, (prev.sustKg.get(sust) || 0) + kg);
          }
          dbInfoById.set(id, prev);
          if (targetYear && yr === targetYear) {
            yearIds.add(id);
            if (targetMonth && mo === targetMonth) {
              monthIds.add(id);
            }
          }
        }
        const f = toSerial(row.getCell(1).value);
        if (f > maxDate) maxDate = f;
      }
    } else if (ws.name === 'DETENIDOS') {
      for await (const row of ws) {
        if (row.number === 1) continue;
        const id = Number(val(row.getCell(2).value));
        const c = Number(val(row.getCell(5).value));
        const yr = Number(val(row.getCell(25).value)) || 0;
        const mo = Number(val(row.getCell(26).value)) || 0;
        if (c > 0) {
          rowsDet++;
          if (c > maxCorr) maxCorr = c;
          if (id > 0) {
            if (!detCorrById.has(id)) detCorrById.set(id, []);
            detCorrById.get(id).push(c);
          }
          if (targetYear && yr === targetYear) {
            yearDets++;
            if (targetMonth && mo === targetMonth) {
              monthDets++;
            }
          }
        }
      }
    }
  }
  return {
    ids, maxCorr, maxId, rowsDB, rowsDet, maxDate, detCorrById, dbInfoById,
    summary: {
      yearProcs: yearIds.size, yearKg, yearDets,
      monthProcs: monthIds.size, monthKg, monthDets
    }
  };
}

module.exports = { readBaseInfo };

