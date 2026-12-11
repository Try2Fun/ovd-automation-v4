'use strict';
const fs = require('fs');
const path = require('path');
const JSZip = require('jszip');
const { horaTextToSecOfDay } = require('./core.js');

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
    return { sstList, sstMap, addedSiXml: [], addedRefCount: 0, origXml: '', origCount: 0 };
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
  return { sstList, sstMap, addedSiXml: [], addedRefCount: 0, origXml: ssXml, origCount };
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
  const xml = sst.origXml.replace(/<sst\b([^>]*?)(\/?)>/, (_, attrs, selfClose) => {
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

function resolveSheetZipPath(wbXml, relsXml, preferredName) {
  const targetLower = preferredName.toLowerCase();
  const sheetRe = /<sheet\b([^>]*?)\/?>/g;
  let rId = null;
  let firstRId = null;
  let m;
  while ((m = sheetRe.exec(wbXml)) !== null) {
    const attrs = m[1];
    const rm = attrs.match(/\br:id="([^"]+)"/);
    if (rm && !firstRId) firstRId = rm[1];
    const nm = attrs.match(/\bname="([^"]+)"/);
    if (nm && unescapeXml(nm[1]).toLowerCase() === targetLower && rm) {
      rId = rm[1];
      break;
    }
  }
  rId = rId || firstRId;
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

function extractRowTemplate(lastRowXml, totalCols, defaultHt = '14') {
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

async function updateLocalBaseActividades(basePath, newBdRowsToPush, logFn) {
  if (!basePath || !fs.existsSync(basePath)) return { updated: false };
  if (!newBdRowsToPush || !newBdRowsToPush.length) return { updated: false, addedAct: 0 };

  try {
    const zip = await JSZip.loadAsync(fs.readFileSync(basePath));
    const wbXml = await zip.file('xl/workbook.xml').async('string');
    const relsXml = await zip.file('xl/_rels/workbook.xml.rels').async('string');
    const sheetZipPath = resolveSheetZipPath(wbXml, relsXml, 'BD_ACTIVIDADES');
    if (!sheetZipPath || !zip.file(sheetZipPath)) return { updated: false };

    const ssFile = zip.file('xl/sharedStrings.xml');
    const sst = loadSharedStrings(ssFile ? await ssFile.async('string') : '');
    let sheetBuf = await zip.file(sheetZipPath).async('nodebuffer');

    const sdIdx = sheetBuf.indexOf(SHEETDATA_OPEN);
    if (sdIdx === -1) return { updated: false };
    const sdTagEnd = sheetBuf.indexOf(0x3E, sdIdx);
    if (sdTagEnd === -1 || sheetBuf[sdTagEnd - 1] === 0x2F) return { updated: false };
    const sdCloseIdx = sheetBuf.indexOf(SHEETDATA_CLOSE, sdTagEnd + 1);
    if (sdCloseIdx === -1) return { updated: false };

    let trueLastRow = 1;
    let lastDataEndOffset = sdTagEnd + 1;
    let lastDataRowXml = '';
    const existingSigs = new Set();

    let pos = sdTagEnd + 1;
    while (pos < sdCloseIdx) {
      const rStart = sheetBuf.indexOf(ROW_OPEN, pos);
      if (rStart === -1 || rStart >= sdCloseIdx) break;
      const gtIdx = sheetBuf.indexOf(0x3E, rStart + 5);
      if (gtIdx === -1 || gtIdx >= sdCloseIdx) break;

      if (sheetBuf[gtIdx - 1] === 0x2F) {
        pos = gtIdx + 1;
        continue;
      }

      const rClose = sheetBuf.indexOf(ROW_CLOSE, gtIdx + 1);
      if (rClose === -1 || rClose > sdCloseIdx) break;
      const rEnd = rClose + 6;

      if (sheetBuf.subarray(gtIdx + 1, rClose).indexOf(V_OPEN) !== -1) {
        const rowXml = sheetBuf.toString('utf8', rStart, rEnd);
        const rm = rowXml.match(/^<row\s+[^>]*?\br="(\d+)"/);
        const rNum = rm ? Number(rm[1]) : 0;
        if (rNum === 1) {
          if (rEnd > lastDataEndOffset) lastDataEndOffset = rEnd;
        } else if (rNum > 1) {
          const v1 = readCell(rowXml, 'A', sst.sstList);
          if (v1 !== null && v1 !== undefined && v1 !== '') {
            const v6 = readCell(rowXml, 'F', sst.sstList);
            const sec = horaTextToSecOfDay(v6);
            const est = String(readCell(rowXml, 'G', sst.sstList) || '').trim().toLowerCase();
            const masc = Number(readCell(rowXml, 'V', sst.sstList)) || 0;
            const fem = Number(readCell(rowXml, 'W', sst.sstList)) || 0;
            if (sec >= 0) {
              for (const ds of [-1, 0, 1]) {
                existingSigs.add(`${sec + ds}|${est}|${masc}|${fem}`);
              }
            }
            if (rNum >= trueLastRow) {
              trueLastRow = rNum;
              lastDataEndOffset = rEnd;
              lastDataRowXml = rowXml;
            }
          }
        }
      }
      pos = rEnd;
    }

    const tpl = extractRowTemplate(lastDataRowXml, 27, '14');
    const appendedXml = [];
    let addedAct = 0;
    let writeRow = trueLastRow;

    for (const item of newBdRowsToPush) {
      const r = (item.row || item).slice();
      const sec = horaTextToSecOfDay(r[5]);
      const est = String(r[6] || '').trim().toLowerCase();
      const masc = Number(r[21]) || 0;
      const fem = Number(r[22]) || 0;
      if (existingSigs.has(`${sec}|${est}|${masc}|${fem}`)) continue;

      writeRow++;
      const totalPers = Number(r[25]) || (masc + fem);
      r[25] = { formula: `SUM(V${writeRow}+W${writeRow})`, result: totalPers };
      appendedXml.push(buildRowXml(writeRow, r, 27, tpl, sst));
      addedAct++;
    }

    const hasTrailingGhosts = (sdCloseIdx - lastDataEndOffset) > 64;
    if (addedAct > 0 || hasTrailingGhosts) {
      let headerXml = sheetBuf.toString('utf8', 0, sdTagEnd + 1);
      headerXml = headerXml.replace(
        /<dimension ref="([A-Z]+\d+):([A-Z]+)\d+"\/>/,
        `<dimension ref="$1:AA${writeRow}"/>`
      );
      let footerXml = sheetBuf.toString('utf8', sdCloseIdx);
      footerXml = footerXml.replace(
        /<autoFilter ref="(\$?[A-Z]+\$?\d+):(\$?[A-Z]+\$?)\d+"/,
        `<autoFilter ref="$1:$2${writeRow}"`
      );

      const patchedSheet = Buffer.concat([
        Buffer.from(headerXml, 'utf8'),
        sheetBuf.subarray(sdTagEnd + 1, lastDataEndOffset),
        Buffer.from(appendedXml.join(''), 'utf8'),
        Buffer.from(footerXml, 'utf8')
      ]);
      sheetBuf = null;

      zip.file(sheetZipPath, patchedSheet, { compression: 'DEFLATE', compressionOptions: { level: 6 } });
      const updatedSs = buildSharedStringsXml(sst);
      if (updatedSs !== null) {
        zip.file('xl/sharedStrings.xml', updatedSs, { compression: 'DEFLATE', compressionOptions: { level: 6 } });
      }

      const tmpPath = basePath + '.tmp';
      const outBuf = await zip.generateAsync({ type: 'nodebuffer' });
      fs.writeFileSync(tmpPath, outBuf);
      fs.renameSync(tmpPath, basePath);

      if (addedAct > 0 && logFn) {
        logFn(`  │       ✓ [LOCAL PC] ${path.basename(basePath)} auto-actualizada en tu carpeta: +${addedAct} actividades nuevas (Total: ${writeRow - 1})`);
      }
    }
    return { updated: true, addedAct, totalRowsAfter: writeRow - 1 };
  } catch (err) {
    if (logFn) {
      logFn(`  │       ⚠️ [LOCAL PC] No se pudo auto-guardar en ${path.basename(basePath)} (¿está abierto en Excel?): ${err.message}`);
    }
    return { updated: false, error: err.message };
  }
}

module.exports = { updateLocalBaseActividades };
