// ============================================================================
// PUENTE AUTOMÁTICO OVD v4.0 — ACTUALIZADOR Y CUADRADOR OFICIAL SINADRO + DRIVE
// ============================================================================

var BASES_OVD = {
  PARROQUIAS: 'YOUR_SPREADSHEET_ID_PARROQUIAS',
  DASHBOARD_1: 'YOUR_SPREADSHEET_ID_DASHBOARD_1',
  DASHBOARD_2: 'YOUR_SPREADSHEET_ID_DASHBOARD_2',
  DETENIDOS_1: 'YOUR_SPREADSHEET_ID_DETENIDOS_1',
  DETENIDOS_2: 'YOUR_SPREADSHEET_ID_DETENIDOS_2',
  ACTIVIDADES_COMPILADA: 'YOUR_SPREADSHEET_ID_ACTIVIDADES_COMPILADA',
  ACTIVIDADES_RESPUESTAS: 'YOUR_SPREADSHEET_ID_ACTIVIDADES_RESPUESTAS'
};

// Opcional: lista de registros manuales de respaldo si se requiere reconciliación histórica
var MISSING_SEP_DETS = [];

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// Encuentra la última fila real con datos leyendo una sola columna (ultrarrápido)
function getSheetStateByIdCol(sheet) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return { trueLastRow: 1, existingIds: {}, maxId: 0 };
  }
  var colAB = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
  var trueLastRow = 1;
  var existingIds = {};
  var maxId = 0;
  for (var i = 0; i < colAB.length; i++) {
    var valA = colAB[i][0];
    var valB = colAB[i][1];
    if ((valB !== '' && valB !== null && valB !== undefined) || (valA !== '' && valA !== null && valA !== undefined)) {
      trueLastRow = i + 2;
      var numId = Number(valB);
      if (!isNaN(numId) && numId > 0) {
        existingIds[numId] = true;
        if (numId > maxId) maxId = numId;
      }
    }
  }
  return { trueLastRow: trueLastRow, existingIds: existingIds, maxId: maxId };
}

// Inserta filas únicamente al final
function appendRowsSafely(sheet, rowsToInsert) {
  if (!rowsToInsert || !rowsToInsert.length) return 0;
  var lastCol = rowsToInsert[0].length;
  var lastRow = sheet.getLastRow();
  var trueLastRow = 1;
  if (lastRow >= 2) {
    var startScan = Math.max(2, lastRow - 500);
    var colA = sheet.getRange(startScan, 1, lastRow - startScan + 1, 1).getValues();
    for (var i = colA.length - 1; i >= 0; i--) {
      if (colA[i][0] !== '' && colA[i][0] !== null) {
        trueLastRow = startScan + i;
        break;
      }
    }
  }
  var nextRow = trueLastRow + 1;
  var neededLastRow = nextRow + rowsToInsert.length - 1;
  if (neededLastRow > sheet.getMaxRows()) {
    sheet.insertRowsAfter(sheet.getMaxRows(), neededLastRow - sheet.getMaxRows());
  }

  var targetRange = sheet.getRange(nextRow, 1, rowsToInsert.length, lastCol);
  if (trueLastRow >= 2) {
    var templateRange = sheet.getRange(trueLastRow, 1, 1, lastCol);
    templateRange.copyTo(targetRange, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  }
  targetRange.setValues(rowsToInsert);
  return rowsToInsert.length;
}

// Cuadra una base con SINADRO 2026 (Hojas de Coca = 0, Semillas = 0, Id 41461 = 0.00543, y DETENIDOS sin duplicados = 11.479 en 2026 / 780 en Nov)
function alignSingleBaseWithSinadro(spreadsheetId, dbSheetName, detSheetName) {
  var ss = SpreadsheetApp.openById(spreadsheetId);
  var dbFixed = 0;
  var detFixed = 0;

  if (dbSheetName) {
    var wsDB = ss.getSheetByName(dbSheetName);
    if (wsDB) {
      var lr = wsDB.getLastRow();
      var startScan = Math.max(2, lr - 12000);
      var countScan = lr - startScan + 1;
      var ids = wsDB.getRange(startScan, 2, countScan, 1).getValues();
      var susts = wsDB.getRange(startScan, 4, countScan, 1).getValues();
      var kgs = wsDB.getRange(startScan, 20, countScan, 1).getValues();
      var yrs = wsDB.getRange(startScan, 28, countScan, 1).getValues();
      for (var i = 0; i < countScan; i++) {
        if (Number(yrs[i][0]) !== 2026) continue;
        var id = Number(ids[i][0]) || 0;
        var s = String(susts[i][0] || '').toLowerCase();
        var k = Number(kgs[i][0]) || 0;
        var rNum = startScan + i;
        if ((s.indexOf('hoja') >= 0 || s.indexOf('semilla') >= 0) && k !== 0) {
          wsDB.getRange(rNum, 20).setValue(0);
          dbFixed++;
        } else if (id === 41461 && s.indexOf('coca') >= 0 && Math.abs(k - 0.00543) > 1e-7) {
          wsDB.getRange(rNum, 20).setValue(0.00543);
          dbFixed++;
        }
      }
    }
  }

  if (detSheetName) {
    var wsDet = ss.getSheetByName(detSheetName);
    if (wsDet) {
      var lrD = wsDet.getLastRow();
      var startD = Math.max(2, lrD - 12500);
      var cntD = lrD - startD + 1;
      var dVals = wsDet.getRange(startD, 1, cntD, 27).getValues();
      var has38821 = false;
      var insertBeforeRow = 0;
      var rowsToDelete = [];
      var seenSep = {};
      for (var d = 0; d < cntD; d++) {
        var yrD = Number(dVals[d][24]) || 0;
        if (yrD !== 2026) continue;
        var rD = startD + d;
        var idD = Number(dVals[d][1]) || 0;
        var moD = Number(dVals[d][25]) || 0;
        var sustD = String(dVals[d][13] || '').toLowerCase();
        var kgD = Number(dVals[d][14]) || 0;
        if ((sustD.indexOf('hoja') >= 0 || sustD.indexOf('semilla') >= 0) && kgD !== 0) {
          wsDet.getRange(rD, 15).setValue(0);
          detFixed++;
        }
        if (idD === 38821) has38821 = true;
        if (moD === 9 && insertBeforeRow === 0 && idD > 38826) {
          insertBeforeRow = rD;
        }
        if (moD === 9 && idD > 0) {
          var nomKey = idD + '|' + String(dVals[d][5] || '').trim().toUpperCase();
          if (seenSep[nomKey]) {
            rowsToDelete.push(rD);
          } else {
            seenSep[nomKey] = true;
          }
        }
      }

      // 1. Eliminar duplicados de Septiembre de abajo hacia arriba
      for (var delIdx = rowsToDelete.length - 1; delIdx >= 0; delIdx--) {
        wsDet.deleteRow(rowsToDelete[delIdx]);
        detFixed++;
      }

      // 2. Si faltaban los 6 detenidos del 04/09/2026 (38821..38826), insertarlos en su posición cronológica
      if (!has38821 && insertBeforeRow > 2) {
        wsDet.insertRowsBefore(insertBeforeRow, MISSING_SEP_DETS.length);
        var insRange = wsDet.getRange(insertBeforeRow, 1, MISSING_SEP_DETS.length, 37);
        wsDet.getRange(insertBeforeRow - 1, 1, 1, 37).copyTo(insRange, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
        var toIns = [];
        for (var m = 0; m < MISSING_SEP_DETS.length; m++) {
          var copyM = MISSING_SEP_DETS[m].slice();
          var targetR = insertBeforeRow + m;
          copyM[4] = '=E' + (targetR - 1) + '+1';
          toIns.push(copyM);
        }
        insRange.setValues(toIns);
        detFixed += MISSING_SEP_DETS.length;
      }

      // 3. Re-encadenar fórmulas =E(fila-1)+1 desde el punto modificado hasta la última fila real
      if (rowsToDelete.length > 0 || (!has38821 && insertBeforeRow > 2)) {
        var newStDet = getSheetStateByIdCol(wsDet);
        var fixFrom = insertBeforeRow > 2 ? insertBeforeRow : (rowsToDelete.length > 0 ? rowsToDelete[0] : 0);
        if (fixFrom >= 3 && newStDet.trueLastRow >= fixFrom) {
          var formulas = [];
          for (var fr = fixFrom; fr <= newStDet.trueLastRow; fr++) {
            formulas.push(['=E' + (fr - 1) + '+1']);
          }
          wsDet.getRange(fixFrom, 5, formulas.length, 1).setFormulas(formulas);
        }
      }
      SpreadsheetApp.flush();
    }
  }

  return { ok: true, dbFixed: dbFixed, detFixed: detFixed };
}

// Puedes ejecutar esta función manualmente desde el editor de Google Apps Script con 1 clic si deseas cuadrar todo al instante
function CUADRAR_5_BASES_CON_SINADRO() {
  alignSingleBaseWithSinadro(BASES_OVD.PARROQUIAS, 'DBPARROQUIA', 'DETENIDOS');
  alignSingleBaseWithSinadro(BASES_OVD.DASHBOARD_1, 'DATABASE', 'DETENIDOS');
  alignSingleBaseWithSinadro(BASES_OVD.DASHBOARD_2, 'DATABASE', 'DETENIDOS');
  alignSingleBaseWithSinadro(BASES_OVD.DETENIDOS_1, null, 'DETENIDOS');
  alignSingleBaseWithSinadro(BASES_OVD.DETENIDOS_2, null, 'DETENIDOS');
}

function doGet(e) {
  try {
    var action = (e && e.parameter && e.parameter.action) || 'status';

    if (action === 'auditDet') {
      var targets = [
        { name: 'PARROQUIAS',  id: BASES_OVD.PARROQUIAS },
        { name: 'DASHBOARD_1', id: BASES_OVD.DASHBOARD_1 },
        { name: 'DASHBOARD_2', id: BASES_OVD.DASHBOARD_2 }
      ];
      var out = [];
      for (var i = 0; i < targets.length; i++) {
        var ssA = SpreadsheetApp.openById(targets[i].id);
        var wsD = ssA.getSheetByName('DETENIDOS');
        var lr = wsD.getLastRow();
        var startR = Math.max(2, lr - 1000);
        var vals = wsD.getRange(startR, 1, lr - startR + 1, 26).getValues();
        var novCount = 0;
        var lastRowReal = 1;
        var lastId = 0;
        var lastCorr = 0;
        for (var r = 0; r < vals.length; r++) {
          var id = Number(vals[r][1]) || 0;
          if (id > 0) {
            lastRowReal = startR + r;
            lastId = id;
            lastCorr = Number(vals[r][4]) || lastCorr;
            if (Number(vals[r][24]) === 2026 && Number(vals[r][25]) === 11) novCount++;
          }
        }
        out.push({ name: targets[i].name, lastRowReal: lastRowReal, novDetCount: novCount, lastId: lastId, lastCorr: lastCorr });
      }
      return jsonResponse({ ok: true, audit: out });
    }

    if (action === 'status') {
      var ss = SpreadsheetApp.openById(BASES_OVD.PARROQUIAS);
      var wsDB = ss.getSheetByName('DBPARROQUIA');
      var wsDet = ss.getSheetByName('DETENIDOS');
      var stDB = getSheetStateByIdCol(wsDB);
      var stDet = getSheetStateByIdCol(wsDet);
      var lastCorr = stDet.trueLastRow >= 2 ? wsDet.getRange(stDet.trueLastRow, 5).getValue() : 0;
      return jsonResponse({
        ok: true,
        msg: 'Puente OVD v4.0 conectado correctamente a Google Drive (Sincronizado con SINADRO)',
        parroquiasRows: stDB.trueLastRow - 1,
        maxId: stDB.maxId,
        detenidosRows: stDet.trueLastRow - 1,
        lastCorr: Number(lastCorr) || 0
      });
    }

    if (action === 'getActividadesTail') {
      var ssComp = SpreadsheetApp.openById(BASES_OVD.ACTIVIDADES_COMPILADA);
      var wsComp = ssComp.getSheetByName('BD_ACTIVIDADES') || ssComp.getSheets()[0];
      var lastComp = wsComp.getLastRow();
      var colAComp = wsComp.getRange(2, 1, Math.max(1, lastComp - 1), 1).getValues();
      var trueLastComp = 1;
      for (var i = colAComp.length - 1; i >= 0; i--) {
        if (colAComp[i][0] !== '' && colAComp[i][0] !== null) {
          trueLastComp = i + 2;
          break;
        }
      }
      var lastCompRow = trueLastComp >= 2 ? wsComp.getRange(trueLastComp, 1, 1, 27).getDisplayValues()[0] : null;
      return jsonResponse({
        ok: true,
        rowsBD: trueLastComp - 1,
        trueLastRow: trueLastComp,
        lastCompRow: lastCompRow
      });
    }

    if (action === 'getActividadesRespuestas') {
      var targetRespId = (e && e.parameter && e.parameter.spreadsheetId) || BASES_OVD.ACTIVIDADES_RESPUESTAS;
      var ssResp = SpreadsheetApp.openById(targetRespId);
      var wsResp = ssResp.getSheetByName('Respuestas de formulario 1') || ssResp.getSheets()[0];
      var lastR = wsResp.getLastRow();
      var lastC = wsResp.getLastColumn();
      var headerRow = wsResp.getRange(1, 1, 1, lastC).getDisplayValues()[0];
      var maxTail = 2500;
      var startRow = Math.max(2, lastR - maxTail + 1);
      var dataRows = lastR >= 2 ? wsResp.getRange(startRow, 1, lastR - startRow + 1, lastC).getDisplayValues() : [];
      var allOut = [headerRow].concat(dataRows);
      return jsonResponse({
        ok: true,
        sheetName: wsResp.getName(),
        totalRows: Math.max(0, lastR - 1),
        rows: allOut
      });
    }

    return jsonResponse({ ok: true, msg: 'Puente OVD v4.0 activo y cuadrado con SINADRO' });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err.message || err) });
  }
}

function doPost(e) {
  try {
    var body = JSON.parse(e.postData.contents);
    var action = body.action;

    // 0. Cuadre exacto con SINADRO 2026 (Mes y Año Completo)
    if (action === 'alignSinadro2026') {
      var resAlign = alignSingleBaseWithSinadro(body.spreadsheetId, body.dbSheetName, body.detSheetName);
      return jsonResponse(resAlign);
    }

    // 1. Sincronizar una base de Parroquias / Dashboard / Detenidos
    if (action === 'syncParroquiasBase') {
      var targetId = body.spreadsheetId;
      var dbSheetName = body.dbSheetName;
      var detSheetName = body.detSheetName;
      var incomingDbRows = body.dbRows || [];
      var incomingDetRows = body.detRows || [];
      var updatedDbRows = body.updatedDbRows || [];
      var minAllowedId = Number(body.minAllowedId) || 40000;

      var ss = SpreadsheetApp.openById(targetId);
      var addedDB = 0;
      var addedDet = 0;
      var modDB = 0;
      var lastCorrAfter = 0;

      var updMap = {};
      for (var u = 0; u < updatedDbRows.length; u++) {
        var uItem = updatedDbRows[u];
        updMap[Number(uItem.id) + '|' + String(uItem.sust || '').trim().toLowerCase()] = Number(uItem.newKg) || 0;
      }

      if (dbSheetName && (incomingDbRows.length > 0 || updatedDbRows.length > 0)) {
        var wsDB = ss.getSheetByName(dbSheetName);
        if (!wsDB) throw new Error('No se encontró la pestaña ' + dbSheetName);
        var stDB = getSheetStateByIdCol(wsDB);
        var recentIdSust = {};
        if (stDB.trueLastRow >= 2) {
          var startRecent = Math.max(2, stDB.trueLastRow - 1200);
          var recentCount = stDB.trueLastRow - startRecent + 1;
          var recentCols = wsDB.getRange(startRecent, 2, recentCount, 3).getValues();
          var recentKgs = updatedDbRows.length > 0 ? wsDB.getRange(startRecent, 20, recentCount, 1).getValues() : null;
          for (var rr = 0; rr < recentCols.length; rr++) {
            var rId = Number(recentCols[rr][0]);
            var rSust = String(recentCols[rr][2] || '').trim().toLowerCase();
            if (rId > 0) {
              var keyRS = rId + '|' + rSust;
              recentIdSust[keyRS] = true;
              if (recentKgs && updMap.hasOwnProperty(keyRS)) {
                var targetKg = updMap[keyRS];
                if (Math.abs((Number(recentKgs[rr][0]) || 0) - targetKg) > 1e-7) {
                  wsDB.getRange(startRecent + rr, 20).setValue(targetKg);
                  modDB++;
                }
              }
            }
          }
        }
        var newDb = [];
        for (var i = 0; i < incomingDbRows.length; i++) {
          var row = incomingDbRows[i];
          var id = Number(row[1]);
          var sustKey = id + '|' + String(row[3] || '').trim().toLowerCase();
          if (id >= minAllowedId && (!stDB.existingIds[id] || !recentIdSust[sustKey])) {
            newDb.push(row);
          }
        }
        if (newDb.length > 0) {
          var nextRowDB = stDB.trueLastRow + 1;
          var neededDB = nextRowDB + newDb.length - 1;
          if (neededDB > wsDB.getMaxRows()) {
            wsDB.insertRowsAfter(wsDB.getMaxRows(), neededDB - wsDB.getMaxRows());
          }
          var rangeDB = wsDB.getRange(nextRowDB, 1, newDb.length, 38);
          if (stDB.trueLastRow >= 2) {
            wsDB.getRange(stDB.trueLastRow, 1, 1, 38).copyTo(rangeDB, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
          }
          rangeDB.setValues(newDb);
          addedDB = newDb.length;
        }
      }

      if (detSheetName && (incomingDetRows.length > 0 || updatedDbRows.length > 0)) {
        var wsDet = ss.getSheetByName(detSheetName);
        if (!wsDet) throw new Error('No se encontró la pestaña ' + detSheetName);
        var stDet = getSheetStateByIdCol(wsDet);
        var recentDetKeys = {};
        if (stDet.trueLastRow >= 2) {
          var startRecentDet = Math.max(2, stDet.trueLastRow - 1200);
          var recentDetCount = stDet.trueLastRow - startRecentDet + 1;
          var recentDetCols = wsDet.getRange(startRecentDet, 2, recentDetCount, 14).getValues();
          for (var rd = 0; rd < recentDetCols.length; rd++) {
            var rdId = Number(recentDetCols[rd][0]);
            var rdNom = String(recentDetCols[rd][4] || '').trim().toLowerCase();
            var rdEdad = Number(recentDetCols[rd][5]) || 0;
            var rdSexo = String(recentDetCols[rd][6] || '').trim().toLowerCase();
            var rdSust = String(recentDetCols[rd][12] || '').trim().toLowerCase();
            var rdKg = Number(recentDetCols[rd][13]) || 0;
            if (rdId > 0) {
              recentDetKeys[rdId + '|' + rdNom + '|' + rdEdad + '|' + rdSexo] = true;
              var detKeyUpd = rdId + '|' + rdSust;
              if (updMap.hasOwnProperty(detKeyUpd) && Math.abs(rdKg - updMap[detKeyUpd]) > 1e-7) {
                wsDet.getRange(startRecentDet + rd, 15).setValue(updMap[detKeyUpd]);
              }
            }
          }
        }
        var newDet = [];
        for (var j = 0; j < incomingDetRows.length; j++) {
          var dRow = incomingDetRows[j].slice();
          var dId = Number(dRow[1]);
          var dKey = dId + '|' + String(dRow[5] || '').trim().toLowerCase() + '|' + (Number(dRow[6]) || 0) + '|' + String(dRow[7] || '').trim().toLowerCase();
          if (dId >= minAllowedId && (!stDet.existingIds[dId] || !recentDetKeys[dKey])) {
            newDet.push(dRow);
          }
        }
        if (newDet.length > 0) {
          var nextRowDet = stDet.trueLastRow + 1;
          for (var k = 0; k < newDet.length; k++) {
            var targetRowNum = nextRowDet + k;
            newDet[k][4] = '=E' + (targetRowNum - 1) + '+1';
          }
          var neededDet = nextRowDet + newDet.length - 1;
          if (neededDet > wsDet.getMaxRows()) {
            wsDet.insertRowsAfter(wsDet.getMaxRows(), neededDet - wsDet.getMaxRows());
          }
          var rangeDet = wsDet.getRange(nextRowDet, 1, newDet.length, 37);
          if (stDet.trueLastRow >= 2) {
            wsDet.getRange(stDet.trueLastRow, 1, 1, 37).copyTo(rangeDet, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
          }
          rangeDet.setValues(newDet);
          addedDet = newDet.length;
          SpreadsheetApp.flush();
          lastCorrAfter = Number(wsDet.getRange(nextRowDet + newDet.length - 1, 5).getValue()) || 0;
        } else if (stDet.trueLastRow >= 2) {
          lastCorrAfter = Number(wsDet.getRange(stDet.trueLastRow, 5).getValue()) || 0;
        }
      }

      return jsonResponse({
        ok: true,
        addedDB: addedDB,
        addedDet: addedDet,
        modDB: modDB,
        lastCorrAfter: lastCorrAfter
      });
    }

    // 2. Sincronizar BD ACTIVIDADES COMPILADA (27 columnas con fórmula =SUM(V+W) en Columna Z)
    if (action === 'syncActividadesBase') {
      var targetActId = body.spreadsheetId || BASES_OVD.ACTIVIDADES_COMPILADA;
      var newActRows = body.rows || [];
      var ssAct = SpreadsheetApp.openById(targetActId);
      var wsAct = ssAct.getSheetByName('BD_ACTIVIDADES') || ssAct.getSheets()[0];

      var lastRowAct = wsAct.getLastRow();
      var trueLastAct = 1;
      if (lastRowAct >= 2) {
        var colAAct = wsAct.getRange(2, 1, lastRowAct - 1, 1).getValues();
        for (var a = colAAct.length - 1; a >= 0; a--) {
          if (colAAct[a][0] !== '' && colAAct[a][0] !== null) {
            trueLastAct = a + 2;
            break;
          }
        }
      }

      var existingSigs = {};
      if (trueLastAct >= 2) {
        var startCheck = Math.max(2, trueLastAct - 300);
        var checkVals = wsAct.getRange(startCheck, 1, trueLastAct - startCheck + 1, 23).getDisplayValues();
        for (var c = 0; c < checkVals.length; c++) {
          var rCheck = checkVals[c];
          var sig = String(rCheck[5]).trim() + '|' + String(rCheck[6]).trim().toLowerCase() + '|' + Number(rCheck[21] || 0) + '|' + Number(rCheck[22] || 0);
          existingSigs[sig] = true;
        }
      }

      var toInsertAct = [];
      for (var m = 0; m < newActRows.length; m++) {
        var ar = newActRows[m].slice();
        var aSig = String(ar[5]).trim() + '|' + String(ar[6]).trim().toLowerCase() + '|' + Number(ar[21] || 0) + '|' + Number(ar[22] || 0);
        if (!existingSigs[aSig]) {
          toInsertAct.push(ar);
        }
      }

      var addedAct = 0;
      if (toInsertAct.length > 0) {
        var nextRowAct = trueLastAct + 1;
        for (var n = 0; n < toInsertAct.length; n++) {
          var rNum = nextRowAct + n;
          toInsertAct[n][25] = '=SUM(V' + rNum + '+W' + rNum + ')';
        }
        addedAct = appendRowsSafely(wsAct, toInsertAct);
      }

      return jsonResponse({
        ok: true,
        addedAct: addedAct,
        totalRowsAfter: trueLastAct - 1 + addedAct
      });
    }

    return jsonResponse({ ok: false, error: 'Acción no reconocida: ' + action });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err.message || err) });
  }
}
