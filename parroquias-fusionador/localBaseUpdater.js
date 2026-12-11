'use strict';
const fs = require('fs');
const path = require('path');
const JSZip = require('jszip');

const ROW_OPEN = Buffer.from('<row ');
const ROW_CLOSE = Buffer.from('</row>');
const SHEETDATA_OPEN = Buffer.from('<sheetData');
const SHEETDATA_CLOSE = Buffer.from('</sheetData>');
const V_OPEN = Buffer.from('<v>');

function colToLetter(idx0) {
  let n = idx0 + 1;
  let s = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function unescapeXml(s) {
  if (!s || s.indexOf('&') === -1) return s || '';
  return s
    .replace(/&#x([0-9a-fA-F]+);/g, (_, h) => String.fromCodePoint(parseInt(h, 16)))
    .replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(parseInt(d, 10)))
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&amp;/g, '&');
}

function escapeXml(s) {
  return String(s)
    .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function escapeAttr(s) {
  return escapeXml(s).replace(/"/g, '&quot;');
}

function loadSharedStrings(ssXml) {
  const sstList = [];
  const sstMap = new Map();
  let origCount = 0;
  if (!ssXml) {
    return {
      sstList,
      sstMap,
      addedSiXml: [],
      addedRefCount: 0,
      origXml: '',
      origCount: 0
    };
  }
  const cm = ssXml.match(/<sst\b[^>]*?\bcount="(\d+)"/);
  if (cm) origCount = Number(cm[1]) || 0;

  const siRe = /<si>([\s\S]*?)<\/si>/g;
  let m;
  while ((m = siRe.exec(ssXml)) !== null) {
    const body = m[1];
    const simple = body.match(/^<t(?:\s[^>]*)?>([\s\S]*?)<\/t>$/);
    if (simple) {
      const txt = unescapeXml(simple[1]);
      const idx = sstList.length;
      sstList.push(txt);
      if (!sstMap.has(txt)) sstMap.set(txt, idx);
    } else {
      const tRe = /<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g;
      let parts = '';
      let tm;
      while ((tm = tRe.exec(body)) !== null) parts += unescapeXml(tm[1]);
      sstList.push(parts);
    }
  }

  return {
    sstList,
    sstMap,
    addedSiXml: [],
    addedRefCount: 0,
    origXml: ssXml,
    origCount
  };
}

function internString(sst, str) {
  const s = String(str);
  sst.addedRefCount++;
  let idx = sst.sstMap.get(s);
  if (idx === undefined) {
    idx = sst.sstList.length;
    sst.sstList.push(s);
    sst.sstMap.set(s, idx);
    const preserve = (s.length > 0 && (/^\s|\s$|[\r\n\t]/.test(s))) ? ' xml:space="preserve"' : '';
    sst.addedSiXml.push(`<si><t${preserve}>${escapeXml(s)}</t></si>`);
  }
  return idx;
}

function buildSharedStringsXml(sst) {
  if (!sst.origXml) {
    const body = sst.addedSiXml.join('');
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${sst.addedRefCount}" uniqueCount="${sst.sstList.length}">${body}</sst>`;
  }
  if (sst.addedSiXml.length === 0 && sst.addedRefCount === 0) return null;

  const newTotal = sst.origCount + sst.addedRefCount;
  const newUnique = sst.sstList.length;
  let xml = sst.origXml.replace(/<sst\b([^>]*?)(\/?)>/, (full, attrs, selfClose) => {
    let a = attrs;
    if (/\bcount="\d+"/.test(a)) a = a.replace(/\bcount="\d+"/, `count="${newTotal}"`);
    else a += ` count="${newTotal}"`;
    if (/\buniqueCount="\d+"/.test(a)) a = a.replace(/\buniqueCount="\d+"/, `uniqueCount="${newUnique}"`);
    else a += ` uniqueCount="${newUnique}"`;
    return selfClose ? `<sst${a}></sst>` : `<sst${a}>`;
  });

  const closeIdx = xml.lastIndexOf('</sst>');
  if (closeIdx === -1) return xml;
  return xml.slice(0, closeIdx) + sst.addedSiXml.join('') + xml.slice(closeIdx);
}

function resolveSheetZipPath(wbXml, relsXml, sheetName) {
  const targetLower = sheetName.toLowerCase();
  const sheetRe = /<sheet\b([^>]*?)\/?>/g;
  let rId = null;
  let m;
  while ((m = sheetRe.exec(wbXml)) !== null) {
    const attrs = m[1];
    const nm = attrs.match(/\bname="([^"]+)"/);
    if (nm && unescapeXml(nm[1]).toLowerCase() === targetLower) {
      const rm = attrs.match(/\br:id="([^"]+)"/);
      if (rm) rId = rm[1];
      break;
    }
  }
  if (!rId) return null;

  const relRe = /<Relationship\b([^>]*?)\/?>/g;
  while ((m = relRe.exec(relsXml)) !== null) {
    const attrs = m[1];
    const idm = attrs.match(/\bId="([^"]+)"/);
    if (idm && idm[1] === rId) {
      const tm = attrs.match(/\bTarget="([^"]+)"/);
      if (tm) {
        const tgt = tm[1].replace(/^\/+/, '');
        return tgt.startsWith('xl/') ? tgt : 'xl/' + tgt;
      }
    }
  }
  return null;
}

function readCell(rowXml, colLetter, sstList) {
  const needle = `<c r="${colLetter}`;
  let pos = 0;
  while (true) {
    const idx = rowXml.indexOf(needle, pos);
    if (idx === -1) return undefined;
    const nextCh = rowXml.charCodeAt(idx + needle.length);
    if (nextCh >= 48 && nextCh <= 57) {
      const tagEnd = rowXml.indexOf('>', idx + needle.length);
      if (tagEnd === -1) return undefined;
      if (rowXml.charCodeAt(tagEnd - 1) === 47) return undefined;
      const cEnd = rowXml.indexOf('</c>', tagEnd + 1);
      if (cEnd === -1) return undefined;
      const openTag = rowXml.slice(idx, tagEnd + 1);
      const inner = rowXml.slice(tagEnd + 1, cEnd);
      if (openTag.indexOf('t="inlineStr"') !== -1) {
        const im = inner.match(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/);
        return im ? unescapeXml(im[1]) : '';
      }
      const vm = inner.match(/<v>([^<]*)<\/v>/);
      if (!vm) return undefined;
      const rawV = vm[1];
      if (openTag.indexOf('t="s"') !== -1) {
        const sIdx = Number(rawV);
        return sstList[sIdx] !== undefined ? sstList[sIdx] : '';
      }
      if (openTag.indexOf('t="str"') !== -1 || openTag.indexOf('t="e"') !== -1) {
        return unescapeXml(rawV);
      }
      const num = Number(rawV);
      return Number.isNaN(num) ? unescapeXml(rawV) : num;
    }
    pos = idx + needle.length;
  }
}

function updateNumericCellInRow(rowXml, colLetter, rNum, newNumVal) {
  const ref = `${colLetter}${rNum}`;
  const re = new RegExp(`<c r="${ref}"([^>]*?)(?:\\/>|>[\\s\\S]*?<\\/c>)`);
  if (re.test(rowXml)) {
    return rowXml.replace(re, (_, attrs) => {
      const cleanAttrs = attrs.replace(/\s+t="[^"]*"/g, '');
      return `<c r="${ref}"${cleanAttrs}><v>${newNumVal}</v></c>`;
    });
  }
  return rowXml;
}

function extractRowTemplate(lastRowXml, totalCols, defaultHt = '15') {
  const colStyles = new Map();
  let rowOpenTemplate = `ht="${defaultHt}" customHeight="1" spans="1:${totalCols}"`;
  let defaultStyleAttr = '';

  if (lastRowXml) {
    const openEnd = lastRowXml.indexOf('>');
    if (openEnd !== -1) {
      const openAttrs = lastRowXml.slice(5, openEnd).replace(/\/$/, '').trim();
      const stripped = openAttrs.replace(/\br="\d+"\s*/g, '').trim();
      if (stripped) rowOpenTemplate = stripped;
    }
    const styleCounts = new Map();
    const cellRe = /<c r="([A-Z]+)\d+"([^>]*?)\/?>/g;
    let cm;
    while ((cm = cellRe.exec(lastRowXml)) !== null) {
      const colL = cm[1];
      const sm = cm[2].match(/\bs="(\d+)"/);
      const sAttr = sm ? ` s="${sm[1]}"` : '';
      colStyles.set(colL, sAttr);
      if (sAttr) styleCounts.set(sAttr, (styleCounts.get(sAttr) || 0) + 1);
    }
    let bestCnt = 0;
    for (const [k, cnt] of styleCounts.entries()) {
      if (cnt > bestCnt) {
        bestCnt = cnt;
        defaultStyleAttr = k;
      }
    }
  }

  return { rowOpenTemplate, colStyles, defaultStyleAttr };
}

function buildRowXml(rowNum, valuesArr, totalCols, tpl, sst) {
  const maxC = Math.max(totalCols, valuesArr.length);
  let cells = '';
  for (let c = 0; c < maxC; c++) {
    const colL = colToLetter(c);
    const ref = `${colL}${rowNum}`;
    const sAttr = tpl.colStyles.has(colL) ? tpl.colStyles.get(colL) : tpl.defaultStyleAttr;
    const v = valuesArr[c];

    if (v === null || v === undefined || v === '') {
      cells += `<c r="${ref}"${sAttr}/>`;
    } else if (typeof v === 'object' && v !== null && 'formula' in v) {
      const resTag = (v.result !== undefined && v.result !== null && v.result !== '')
        ? `<v>${escapeXml(v.result)}</v>`
        : '';
      cells += `<c r="${ref}"${sAttr}><f>${escapeAttr(v.formula)}</f>${resTag}</c>`;
    } else if (v instanceof Date) {
      const serial = Math.round(v.getTime() / 86400000) + 25569;
      cells += `<c r="${ref}"${sAttr}><v>${serial}</v></c>`;
    } else if (typeof v === 'number' && Number.isFinite(v)) {
      cells += `<c r="${ref}"${sAttr}><v>${v}</v></c>`;
    } else if (typeof v === 'boolean') {
      cells += `<c r="${ref}"${sAttr} t="b"><v>${v ? 1 : 0}</v></c>`;
    } else {
      const sIdx = internString(sst, String(v));
      cells += `<c r="${ref}"${sAttr} t="s"><v>${sIdx}</v></c>`;
    }
  }
  return `<row r="${rowNum}" ${tpl.rowOpenTemplate}>${cells}</row>`;
}

function patchSheetBuffer(sheetBuf, dataEndOffset, sheetDataCloseIdx, edits, appendedRowsXml, finalLastRow, lastColLetter) {
  const sdIdx = sheetBuf.indexOf(SHEETDATA_OPEN);
  const sdTagEnd = sheetBuf.indexOf(0x3E, sdIdx) + 1;

  let headerXml = sheetBuf.toString('utf8', 0, sdTagEnd);
  headerXml = headerXml.replace(
    /<dimension ref="([A-Z]+\d+):([A-Z]+)\d+"\/>/,
    `<dimension ref="$1:${lastColLetter}${finalLastRow}"/>`
  );

  let footerXml = sheetBuf.toString('utf8', sheetDataCloseIdx);
  footerXml = footerXml.replace(
    /<autoFilter ref="(\$?[A-Z]+\$?\d+):(\$?[A-Z]+\$?)\d+"/,
    `<autoFilter ref="$1:$2${finalLastRow}"`
  );

  const chunks = [Buffer.from(headerXml, 'utf8')];
  let cursor = sdTagEnd;
  for (const ed of edits) {
    if (ed.start > cursor) {
      chunks.push(sheetBuf.subarray(cursor, ed.start));
    }
    chunks.push(Buffer.from(ed.xml, 'utf8'));
    cursor = ed.end;
  }
  if (dataEndOffset > cursor) {
    chunks.push(sheetBuf.subarray(cursor, dataEndOffset));
  }
  if (appendedRowsXml.length > 0) {
    chunks.push(Buffer.from(appendedRowsXml.join(''), 'utf8'));
  }
  chunks.push(Buffer.from(footerXml, 'utf8'));
  return Buffer.concat(chunks);
}

function scanWorksheetRows(sheetBuf, onRow) {
  const sdIdx = sheetBuf.indexOf(SHEETDATA_OPEN);
  if (sdIdx === -1) return null;
  const sdTagEnd = sheetBuf.indexOf(0x3E, sdIdx);
  if (sdTagEnd === -1 || sheetBuf[sdTagEnd - 1] === 0x2F) return null;
  const sdCloseIdx = sheetBuf.indexOf(SHEETDATA_CLOSE, sdTagEnd + 1);
  if (sdCloseIdx === -1) return null;

  let pos = sdTagEnd + 1;
  while (pos < sdCloseIdx) {
    const rStart = sheetBuf.indexOf(ROW_OPEN, pos);
    if (rStart === -1 || rStart >= sdCloseIdx) break;
    const gtIdx = sheetBuf.indexOf(0x3E, rStart + 5);
    if (gtIdx === -1 || gtIdx >= sdCloseIdx) break;

    if (sheetBuf[gtIdx - 1] === 0x2F) {
      // Self-closing empty <row .../>
      pos = gtIdx + 1;
      continue;
    }

    const rClose = sheetBuf.indexOf(ROW_CLOSE, gtIdx + 1);
    if (rClose === -1 || rClose > sdCloseIdx) break;
    const rEnd = rClose + 6;

    // Fast skip if row contains no <v> tag at all (ghost formatted row)
    if (sheetBuf.subarray(gtIdx + 1, rClose).indexOf(V_OPEN) !== -1) {
      const rowXml = sheetBuf.toString('utf8', rStart, rEnd);
      const rm = rowXml.match(/^<row\s+[^>]*?\br="(\d+)"/);
      const rNum = rm ? Number(rm[1]) : 0;
      if (rNum > 0) {
        onRow(rNum, rowXml, rStart, rEnd);
      }
    }
    pos = rEnd;
  }

  return { sdTagEnd: sdTagEnd + 1, sdCloseIdx };
}

async function updateLocalBaseParroquias(basePath, newDbRows, newDetRows, logFn, updatedDbRows = []) {
  if (!basePath || !fs.existsSync(basePath)) return { updated: false };
  if ((!newDbRows || !newDbRows.length) && (!newDetRows || !newDetRows.length) && (!updatedDbRows || !updatedDbRows.length)) {
    return { updated: false, addedDB: 0, addedDet: 0, modDB: 0 };
  }

  try {
    const zip = await JSZip.loadAsync(fs.readFileSync(basePath));
    const wbXml = await zip.file('xl/workbook.xml').async('string');
    const relsXml = await zip.file('xl/_rels/workbook.xml.rels').async('string');
    const ssFile = zip.file('xl/sharedStrings.xml');
    const sst = loadSharedStrings(ssFile ? await ssFile.async('string') : '');

    let addedDB = 0;
    let addedDet = 0;
    let modDB = 0;
    let modDet = 0;
    let lastCorrAfter = 0;
    let anyGhostCleaned = false;

    const updateMap = new Map();
    for (const u of (updatedDbRows || [])) {
      updateMap.set(`${Number(u.id)}|${String(u.sust || '').trim().toLowerCase()}`, Number(u.newKg) || 0);
    }

    // 1. Hoja DBPARROQUIA (procesada como Buffer para usar ~0 MB extra de RAM)
    const dbZipPath = resolveSheetZipPath(wbXml, relsXml, 'DBPARROQUIA');
    if (dbZipPath && zip.file(dbZipPath) && ((newDbRows && newDbRows.length > 0) || updateMap.size > 0)) {
      let dbBuf = await zip.file(dbZipPath).async('nodebuffer');
      const existingDbKeys = new Set();
      const dbEdits = [];
      let trueLastDB = 1;
      let lastDbEndOffset = 0;
      let lastDbRowXml = '';

      const bounds = scanWorksheetRows(dbBuf, (rNum, rowXml, rStart, rEnd) => {
        if (rNum === 1) {
          if (rEnd > lastDbEndOffset) lastDbEndOffset = rEnd;
          return;
        }
        const id = Number(readCell(rowXml, 'B', sst.sstList)) || 0;
        const f = readCell(rowXml, 'A', sst.sstList);
        if (id > 0 || (f !== undefined && f !== '')) {
          if (id > 0) {
            const sust = String(readCell(rowXml, 'D', sst.sstList) || '').trim().toLowerCase();
            const key = `${id}|${sust}`;
            existingDbKeys.add(key);
            if (updateMap.has(key)) {
              const targetKg = updateMap.get(key);
              const curKg = Number(readCell(rowXml, 'T', sst.sstList)) || 0;
              if (Math.abs(curKg - targetKg) > 1e-7) {
                dbEdits.push({
                  start: rStart,
                  end: rEnd,
                  xml: updateNumericCellInRow(rowXml, 'T', rNum, targetKg)
                });
                modDB++;
              }
            }
          }
          if (rNum >= trueLastDB) {
            trueLastDB = rNum;
            lastDbEndOffset = rEnd;
            lastDbRowXml = rowXml;
          }
        }
      });

      if (bounds) {
        if (!lastDbEndOffset) lastDbEndOffset = bounds.sdTagEnd;
        const toAddDB = (newDbRows || []).filter(r => {
          const id = Number(r[1]);
          const sust = String(r[3] || '').trim().toLowerCase();
          return !existingDbKeys.has(`${id}|${sust}`);
        });

        const tpl = extractRowTemplate(lastDbRowXml, 38, '15');
        const appendedXml = [];
        let writeDB = trueLastDB;
        for (const r of toAddDB) {
          writeDB++;
          appendedXml.push(buildRowXml(writeDB, r, 38, tpl, sst));
          addedDB++;
        }

        const hasTrailingGhosts = (bounds.sdCloseIdx - lastDbEndOffset) > 64;
        if (addedDB > 0 || modDB > 0 || hasTrailingGhosts) {
          if (hasTrailingGhosts) anyGhostCleaned = true;
          const patchedDb = patchSheetBuffer(
            dbBuf,
            lastDbEndOffset,
            bounds.sdCloseIdx,
            dbEdits,
            appendedXml,
            writeDB,
            'AL'
          );
          zip.file(dbZipPath, patchedDb, { compression: 'DEFLATE', compressionOptions: { level: 6 } });
        }
      }
      dbBuf = null;
    }

    // 2. Hoja DETENIDOS (con fórmula =E(fila_anterior)+1 en Columna E)
    const detZipPath = resolveSheetZipPath(wbXml, relsXml, 'DETENIDOS');
    if (detZipPath && zip.file(detZipPath) && ((newDetRows && newDetRows.length > 0) || updateMap.size > 0)) {
      let detBuf = await zip.file(detZipPath).async('nodebuffer');
      const existingDetKeys = new Set();
      const detEdits = [];
      let trueLastDet = 1;
      let lastDetEndOffset = 0;
      let lastDetRowXml = '';
      let lastCorr = 0;

      const bounds = scanWorksheetRows(detBuf, (rNum, rowXml, rStart, rEnd) => {
        if (rNum === 1) {
          if (rEnd > lastDetEndOffset) lastDetEndOffset = rEnd;
          return;
        }
        const id = Number(readCell(rowXml, 'B', sst.sstList)) || 0;
        const c = Number(readCell(rowXml, 'E', sst.sstList)) || 0;
        if (id > 0 || c > 0) {
          if (id > 0) {
            const nom = String(readCell(rowXml, 'F', sst.sstList) || '').trim().toLowerCase();
            const edad = Number(readCell(rowXml, 'G', sst.sstList)) || 0;
            const sexo = String(readCell(rowXml, 'H', sst.sstList) || '').trim().toLowerCase();
            existingDetKeys.add(`${id}|${nom}|${edad}|${sexo}`);

            if (updateMap.size > 0) {
              const sustDet = String(readCell(rowXml, 'N', sst.sstList) || '').trim().toLowerCase();
              const uKey = `${id}|${sustDet}`;
              if (updateMap.has(uKey)) {
                const targetKg = updateMap.get(uKey);
                const curKg = Number(readCell(rowXml, 'O', sst.sstList)) || 0;
                if (Math.abs(curKg - targetKg) > 1e-7) {
                  detEdits.push({
                    start: rStart,
                    end: rEnd,
                    xml: updateNumericCellInRow(rowXml, 'O', rNum, targetKg)
                  });
                  modDet++;
                }
              }
            }
          }
          if (c > lastCorr) lastCorr = c;
          if (rNum >= trueLastDet) {
            trueLastDet = rNum;
            lastDetEndOffset = rEnd;
            lastDetRowXml = rowXml;
          }
        }
      });

      if (bounds) {
        if (!lastDetEndOffset) lastDetEndOffset = bounds.sdTagEnd;
        const toAddDet = (newDetRows || []).filter(r => {
          const id = Number(r[1]);
          const nom = String(r[5] || '').trim().toLowerCase();
          const edad = Number(r[6]) || 0;
          const sexo = String(r[7] || '').trim().toLowerCase();
          return !existingDetKeys.has(`${id}|${nom}|${edad}|${sexo}`);
        });

        const tpl = extractRowTemplate(lastDetRowXml, 37, '15');
        const appendedXml = [];
        let writeDet = trueLastDet;
        for (const r of toAddDet) {
          const rCopy = r.slice();
          writeDet++;
          lastCorr++;
          rCopy[4] = { formula: `E${writeDet - 1}+1`, result: lastCorr };
          appendedXml.push(buildRowXml(writeDet, rCopy, 37, tpl, sst));
          addedDet++;
        }
        lastCorrAfter = lastCorr;

        const hasTrailingGhosts = (bounds.sdCloseIdx - lastDetEndOffset) > 64;
        if (addedDet > 0 || modDet > 0 || hasTrailingGhosts) {
          if (hasTrailingGhosts) anyGhostCleaned = true;
          const patchedDet = patchSheetBuffer(
            detBuf,
            lastDetEndOffset,
            bounds.sdCloseIdx,
            detEdits,
            appendedXml,
            writeDet,
            'AK'
          );
          zip.file(detZipPath, patchedDet, { compression: 'DEFLATE', compressionOptions: { level: 6 } });
        }
      }
      detBuf = null;
    }

    if (addedDB > 0 || addedDet > 0 || modDB > 0 || modDet > 0 || anyGhostCleaned) {
      const updatedSs = buildSharedStringsXml(sst);
      if (updatedSs !== null) {
        zip.file('xl/sharedStrings.xml', updatedSs, { compression: 'DEFLATE', compressionOptions: { level: 6 } });
      }

      const tmpPath = basePath + '.tmp';
      const outBuf = await zip.generateAsync({ type: 'nodebuffer' });
      fs.writeFileSync(tmpPath, outBuf);
      fs.renameSync(tmpPath, basePath);

      if ((addedDB > 0 || addedDet > 0 || modDB > 0) && logFn) {
        const modTxt = modDB > 0 ? ` | ${modDB} peso(s) igualado(s)` : '';
        logFn(`  │   ✓ [LOCAL PC] ${path.basename(basePath)}: +${addedDB} en DBPARROQUIA | +${addedDet} en DETENIDOS${modTxt} (Auto-actualizada en tu carpeta)`);
      }
    }
    return { updated: true, addedDB, addedDet, modDB, lastCorrAfter };
  } catch (err) {
    if (logFn) {
      logFn(`  │   ⚠️ [LOCAL PC] No se pudo auto-guardar en ${path.basename(basePath)} (¿está abierto en Excel?): ${err.message}`);
    }
    return { updated: false, error: err.message };
  }
}

module.exports = { updateLocalBaseParroquias };
