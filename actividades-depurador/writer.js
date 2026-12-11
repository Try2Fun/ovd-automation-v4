'use strict';
const ExcelJS = require('exceljs');
const { BD_HEADERS, PROMPT_HEADERS, BD_COL_WIDTHS } = require('./core.js');

const FILL_NEW = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFC6EFCE' } };
const FILL_LATE = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFEB9C' } };
const FILL_TODAY = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFC7CE' } };
const fontVerdana = { name: 'Verdana', size: 10, color: { argb: 'FF000000' } };
const fontVerdanaBold = { name: 'Verdana', size: 10, bold: true, color: { argb: 'FF000000' } };
const fontRedBold = { name: 'Verdana', size: 10, bold: true, color: { argb: 'FF9C0006' } };
const alignCenter = { horizontal: 'center', vertical: 'middle' };
const alignMiddle = { vertical: 'middle' };
const alignRight = { horizontal: 'right', vertical: 'middle' };

function addSheet27(wb, sheetName, rows, marksList) {
  const ws = wb.addWorksheet(sheetName);
  const hRow = ws.addRow(BD_HEADERS);
  hRow.font = fontVerdanaBold;
  hRow.height = 15;
  hRow.alignment = alignCenter;
  ws.views = [{ state: 'frozen', ySplit: 1 }];

  for (let i = 0; i < rows.length; i++) {
    const r = rows[i].slice();
    const rowNum = i + 2;
    // Put formula SUM(V{row}+W{row}) in column 26 (Personas_Abordadas) just like BD ACTIVIDADES COMPILADA.xlsx
    const totalPersonas = r[25];
    r[25] = { formula: `SUM(V${rowNum}+W${rowNum})`, result: totalPersonas };

    const row = ws.addRow(r);
    row.font = fontVerdana;
    row.height = 14;
    row.alignment = alignMiddle;

    const m = marksList ? marksList[i] : null;
    if (m === 'new' || m === 'late' || m === 'today') {
      const fill = m === 'today' ? FILL_TODAY : (m === 'late' ? FILL_LATE : FILL_NEW);
      for (let c = 1; c <= BD_HEADERS.length; c++) {
        row.getCell(c).fill = fill;
      }
    }
  }

  BD_HEADERS.forEach((h, idx) => {
    const col = ws.getColumn(idx + 1);
    col.width = BD_COL_WIDTHS[idx] || Math.max(14, h.length + 4);
    if (idx === 0 || idx === 1) {
      col.numFmt = 'dd/mm/yyyy';
    } else if (idx === 3 || idx === 8) {
      col.numFmt = '@';
    }
  });

  ws.autoFilter = {
    from: { row: 1, column: 1 },
    to: { row: Math.max(1, rows.length + 1), column: BD_HEADERS.length }
  };
}

function addSheet22(wb, sheetName, rows, marksList) {
  const ws = wb.addWorksheet(sheetName);
  const hRow = ws.addRow(PROMPT_HEADERS);
  hRow.font = fontVerdanaBold;
  hRow.height = 15;
  hRow.alignment = alignCenter;
  ws.views = [{ state: 'frozen', ySplit: 1 }];

  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    const row = ws.addRow(r);
    row.font = fontVerdana;
    row.height = 14;
    row.alignment = alignMiddle;

    const m = marksList ? marksList[i] : null;
    if (m === 'new' || m === 'late' || m === 'today') {
      const fill = m === 'today' ? FILL_TODAY : (m === 'late' ? FILL_LATE : FILL_NEW);
      for (let c = 1; c <= PROMPT_HEADERS.length; c++) {
        row.getCell(c).fill = fill;
      }
    }
  }

  const widths22 = [
    15.13, 7.13, 13.5, 6.63, 18.88, 13.5, 22.5, 16, 55,
    27.75, 18.63, 23.13, 55, 45, 58, 65, 26.88, 16, 16.75, 27.75, 13.75, 13.63
  ];
  PROMPT_HEADERS.forEach((h, idx) => {
    const col = ws.getColumn(idx + 1);
    col.width = widths22[idx] || 18;
    if (idx === 0 || idx === 4) col.numFmt = 'dd/mm/yyyy';
    else if (idx === 2 || idx === 7) col.numFmt = '@';
  });

  ws.autoFilter = {
    from: { row: 1, column: 1 },
    to: { row: Math.max(1, rows.length + 1), column: PROMPT_HEADERS.length }
  };
}

async function writeActividadesXlsx(outPath, data, items) {
  const wb = new ExcelJS.Workbook();

  // 1. Hoja principal idéntica a BD ACTIVIDADES COMPILADA.xlsx (27 columnas)
  addSheet27(wb, 'BD_ACTIVIDADES', data.bdRows, data.marks);

  // 2. Hoja con SOLO las filas nuevas listas para copiar y pegar al final de BD ACTIVIDADES COMPILADA.xlsx
  if (data.newBdRows.length > 0) {
    addSheet27(
      wb,
      'NUEVAS_PARA_COPIAR',
      data.newBdRows.map(x => x.row),
      data.newBdRows.map(x => x.status)
    );
  }

  // 3. Hoja con los 22 campos exactos del Prompt Actividades de Prevención
  addSheet22(wb, 'TABLA_22_CAMPOS', data.promptRows, data.marks);

  // 4. Hoja REVISAR explicada en palabras sencillas
  const ws = wb.addWorksheet('REVISAR');
  ws.getColumn(1).width = 12;
  ws.getColumn(2).width = 14;
  ws.getColumn(3).width = 16;
  ws.getColumn(4).width = 16;
  ws.getColumn(5).width = 18;
  ws.getColumn(6).width = 24;
  ws.getColumn(7).width = 32;
  ws.getColumn(8).width = 12;
  ws.getColumn(9).width = 58;

  const STY = {
    title: { font: { name: 'Verdana', size: 14, bold: true, color: { argb: 'FF1F3864' } } },
    head: {
      font: { name: 'Verdana', size: 11, bold: true, color: { argb: 'FFFFFFFF' } },
      fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F3864' } }
    },
    ok: { font: { name: 'Verdana', size: 10, bold: true, color: { argb: 'FF006100' } } },
    warn: { font: { name: 'Verdana', size: 10, bold: true, color: { argb: 'FF9C5700' } } },
    err: { font: fontRedBold },
    info: { font: fontVerdana },
    item: { font: { name: 'Verdana', size: 10, color: { argb: 'FF404040' } } },
    legendNew: { font: fontVerdana, fill: FILL_NEW },
    legendLate: { font: fontVerdana, fill: FILL_LATE },
    legendToday: { font: fontRedBold, fill: FILL_TODAY },
    blank: { font: fontVerdana }
  };

  const line = (lvl, t) => {
    const row = ws.addRow([lvl === 'item' ? '      • ' + t : t]);
    ws.mergeCells(row.number, 1, row.number, 9);
    const s = STY[lvl] || STY.info;
    const cell = row.getCell(1);
    cell.font = s.font;
    if (s.fill) cell.fill = s.fill;
    cell.alignment = { vertical: 'middle', wrapText: true };
    row.height = lvl === 'title' ? 24 : (t.length > 110 ? 28 : 17);
  };

  items.forEach(it => {
    if (it.lvl === 'todayTable') {
      if (!data.todayList || !data.todayList.length) return;
      const h = ws.addRow([
        'Fila Form.',
        'Fecha Carga',
        'Hora Carga',
        'Fecha Actividad',
        'Estado',
        'Municipio',
        'Coordinador',
        'Personas',
        '¿Por qué está en ROJO y no se copia?'
      ]);
      h.eachCell(c => {
        c.font = fontRedBold;
        c.fill = FILL_TODAY;
        c.alignment = alignCenter;
        c.border = { bottom: { style: 'thin' } };
      });
      data.todayList.forEach(l => {
        const r = ws.addRow([
          l.filaResp,
          l.fechaCarga,
          l.horaCarga,
          l.fechaAct,
          l.estado,
          l.municipio,
          l.coordinador,
          l.abordadas,
          l.why
        ]);
        r.font = fontVerdana;
        r.alignment = { vertical: 'middle', wrapText: true };
        r.eachCell(c => { c.fill = FILL_TODAY; });
      });
      return;
    }
    if (it.lvl === 'lateTable') {
      if (!data.lateList.length) return;
      const h = ws.addRow([
        'Fila Form.',
        'Fecha Carga',
        'Fecha Actividad',
        'Mes Actividad',
        'Estado',
        'Municipio',
        'Coordinador',
        'Personas',
        '¿Por qué revisarlo?'
      ]);
      h.eachCell(c => {
        c.font = fontVerdanaBold;
        c.fill = FILL_LATE;
        c.alignment = alignCenter;
        c.border = { bottom: { style: 'thin' } };
      });
      data.lateList.forEach(l => {
        const r = ws.addRow([
          l.filaResp,
          l.fechaCarga,
          l.fechaAct,
          l.mesAct,
          l.estado,
          l.municipio,
          l.coordinador,
          l.abordadas,
          l.why
        ]);
        r.font = fontVerdana;
        r.alignment = { vertical: 'middle', wrapText: true };
      });
      return;
    }
    line(it.lvl, it.t);
  });

  await wb.xlsx.writeFile(outPath);
}

module.exports = { writeActividadesXlsx };

