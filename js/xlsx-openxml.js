// ============================================================================
// xlsx-openxml.js — OpenXML ZIP Archive Preservation/Repair, ExcelJS Load/Save,
//                   Schema Bootstrap/Repair, Daily Tab CRUD, Fail-Safe Primary
//                   Save Staging & Dual-Write Mirroring
// ============================================================================

// --- 2. READ WORKBOOK, PARSE REFERENCE SHEETS, CHECK SCHEMA & INDEX ALL DAILY TABS ---
const CRC32_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let i = 0; i < 256; i++) {
    let c = i;
    for (let k = 0; k < 8; k++) {
      c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
    }
    table[i] = c >>> 0;
  }
  return table;
})();

function crc32Bytes(u8) {
  let crc = 0xFFFFFFFF;
  for (let i = 0; i < u8.length; i++) {
    crc = CRC32_TABLE[(crc ^ u8[i]) & 0xFF] ^ (crc >>> 8);
  }
  return (crc ^ 0xFFFFFFFF) >>> 0;
}

async function inflateRawBytes(compBytes) {
  const ds = new DecompressionStream('deflate-raw');
  const writer = ds.writable.getWriter();
  writer.write(compBytes);
  writer.close();
  const ab = await new Response(ds.readable).arrayBuffer();
  return new Uint8Array(ab);
}

async function deflateRawBytes(rawBytes) {
  const cs = new CompressionStream('deflate-raw');
  const writer = cs.writable.getWriter();
  writer.write(rawBytes);
  writer.close();
  const ab = await new Response(cs.readable).arrayBuffer();
  return new Uint8Array(ab);
}

async function unpackZipArchive(arrayBuffer) {
  const bytes = new Uint8Array(arrayBuffer);
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const len = bytes.length;

  let eocdOffset = -1;
  for (let i = len - 22; i >= Math.max(0, len - 65557); i--) {
    if (view.getUint32(i, true) === 0x06054b50) {
      eocdOffset = i;
      break;
    }
  }
  if (eocdOffset === -1) {
    throw new Error('Invalid XLSX archive: End of Central Directory not found.');
  }

  const totalEntries = view.getUint16(eocdOffset + 10, true);
  const cdOffset = view.getUint32(eocdOffset + 16, true);
  const entries = new Map();
  const dec = new TextDecoder('utf-8');

  let ptr = cdOffset;
  for (let e = 0; e < totalEntries; e++) {
    if (ptr + 46 > len || view.getUint32(ptr, true) !== 0x02014b50) break;
    const compMethod = view.getUint16(ptr + 10, true);
    const compSize = view.getUint32(ptr + 20, true);
    const nameLen = view.getUint16(ptr + 28, true);
    const extraLen = view.getUint16(ptr + 30, true);
    const commentLen = view.getUint16(ptr + 32, true);
    const localHeaderOffset = view.getUint32(ptr + 42, true);

    const name = dec.decode(bytes.subarray(ptr + 46, ptr + 46 + nameLen)).replace(/\\/g, '/');
    const localNameLen = view.getUint16(localHeaderOffset + 26, true);
    const localExtraLen = view.getUint16(localHeaderOffset + 28, true);
    const dataStart = localHeaderOffset + 30 + localNameLen + localExtraLen;
    const compData = bytes.subarray(dataStart, dataStart + compSize);

    let rawData;
    if (compMethod === 0) {
      rawData = compData.slice();
    } else if (compMethod === 8) {
      rawData = await inflateRawBytes(compData);
    } else {
      rawData = compData.slice();
    }
    entries.set(name, rawData);
    ptr += 46 + nameLen + extraLen + commentLen;
  }

  return entries;
}

async function packZipArchive(entriesMap) {
  const enc = new TextEncoder();
  const localParts = [];
  const cdParts = [];
  let localOffset = 0;
  let totalCdBytes = 0;

  for (const [name, rawData] of entriesMap.entries()) {
    const nameBytes = enc.encode(name);
    const u8Raw = rawData instanceof Uint8Array ? rawData : enc.encode(String(rawData));
    const crc = crc32Bytes(u8Raw);
    const compData = await deflateRawBytes(u8Raw);
    const compSize = compData.length;
    const uncompSize = u8Raw.length;

    const lfh = new Uint8Array(30 + nameBytes.length);
    const lfhView = new DataView(lfh.buffer);
    lfhView.setUint32(0, 0x04034b50, true);
    lfhView.setUint16(4, 20, true);
    lfhView.setUint16(6, 0, true);
    lfhView.setUint16(8, 8, true); // deflate
    lfhView.setUint16(10, 0, true);
    lfhView.setUint16(12, 0x21, true);
    lfhView.setUint32(14, crc, true);
    lfhView.setUint32(18, compSize, true);
    lfhView.setUint32(22, uncompSize, true);
    lfhView.setUint16(26, nameBytes.length, true);
    lfhView.setUint16(28, 0, true);
    lfh.set(nameBytes, 30);

    localParts.push(lfh, compData);

    const cdfh = new Uint8Array(46 + nameBytes.length);
    const cdView = new DataView(cdfh.buffer);
    cdView.setUint32(0, 0x02014b50, true);
    cdView.setUint16(4, 20, true);
    cdView.setUint16(6, 20, true);
    cdView.setUint16(8, 0, true);
    cdView.setUint16(10, 8, true);
    cdView.setUint16(12, 0, true);
    cdView.setUint16(14, 0x21, true);
    cdView.setUint32(16, crc, true);
    cdView.setUint32(20, compSize, true);
    cdView.setUint32(24, uncompSize, true);
    cdView.setUint16(28, nameBytes.length, true);
    cdView.setUint16(30, 0, true);
    cdView.setUint16(32, 0, true);
    cdView.setUint16(34, 0, true);
    cdView.setUint16(36, 0, true);
    cdView.setUint32(38, 0, true);
    cdView.setUint32(42, localOffset, true);
    cdfh.set(nameBytes, 46);

    cdParts.push(cdfh);
    totalCdBytes += cdfh.length;
    localOffset += lfh.length + compData.length;
  }

  const eocd = new Uint8Array(22);
  const eocdView = new DataView(eocd.buffer);
  const count = cdParts.length;
  eocdView.setUint32(0, 0x06054b50, true);
  eocdView.setUint16(4, 0, true);
  eocdView.setUint16(6, 0, true);
  eocdView.setUint16(8, count, true);
  eocdView.setUint16(10, count, true);
  eocdView.setUint32(12, totalCdBytes, true);
  eocdView.setUint32(16, localOffset, true);
  eocdView.setUint16(20, 0, true);

  const out = new Uint8Array(localOffset + totalCdBytes + 22);
  let pos = 0;
  for (const part of localParts) {
    out.set(part, pos);
    pos += part.length;
  }
  for (const part of cdParts) {
    out.set(part, pos);
    pos += part.length;
  }
  out.set(eocd, pos);
  return out.buffer;
}

const STANDARD_DYNAMIC_ARRAY_METADATA_XML =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
  '<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">' +
  '<metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes>' +
  '<futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>' +
  '<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>';

const WORKBOOK_CALC_FEATURES_EXT =
  '<ext uri="{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}" xmlns:xcalcf="http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures">' +
  '<xcalcf:calcFeatures>' +
  '<xcalcf:feature name="microsoft.com:RD"/>' +
  '<xcalcf:feature name="microsoft.com:Single"/>' +
  '<xcalcf:feature name="microsoft.com:FV"/>' +
  '<xcalcf:feature name="microsoft.com:CNMTM"/>' +
  '<xcalcf:feature name="microsoft.com:LET_WF"/>' +
  '<xcalcf:feature name="microsoft.com:LAMBDA_WF"/>' +
  '<xcalcf:feature name="microsoft.com:ARRAYTEXT_WF"/>' +
  '</xcalcf:calcFeatures></ext>';

const DAILY_SHEET_DATA_VALIDATIONS_EXTLST =
  '<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">' +
  '<x14:dataValidations count="2" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">' +
  '<x14:dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1">' +
  '<x14:formula1><xm:f>\'Validation List\'!$E$2:$E$100</xm:f></x14:formula1><xm:sqref>I2:I101</xm:sqref>' +
  '</x14:dataValidation>' +
  '<x14:dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1">' +
  '<x14:formula1><xm:f>\'Validation List\'!$A$2:$A$50</xm:f></x14:formula1><xm:sqref>F2:F108</xm:sqref>' +
  '</x14:dataValidation>' +
  '</x14:dataValidations></ext></extLst>';

const DEFAULT_EXTERNAL_LINK_RELS_XML =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
  '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="LKQ-Bidder%20Support%20shared%20lists.xlsx" TargetMode="External"/>' +
  '</Relationships>';

function parseWorksheetPathsFromZipEntries(entries) {
  const dec = new TextDecoder('utf-8');
  const wbBytes = entries.get('xl/workbook.xml');
  const relsBytes = entries.get('xl/_rels/workbook.xml.rels');
  const map = new Map(); // sheetName -> zipPath
  if (!wbBytes || !relsBytes) return map;

  const wbXml = dec.decode(wbBytes);
  const relsXml = dec.decode(relsBytes);

  const rIdToTarget = new Map();
  const relRegex = /<Relationship\b[^>]*>/g;
  let m;
  while ((m = relRegex.exec(relsXml)) !== null) {
    const tag = m[0];
    const idMatch = tag.match(/\bId="([^"]+)"/);
    const targetMatch = tag.match(/\bTarget="([^"]+)"/);
    if (idMatch && targetMatch) {
      let target = targetMatch[1].replace(/^\/+/, '');
      if (!target.startsWith('xl/')) target = 'xl/' + target;
      rIdToTarget.set(idMatch[1], target);
    }
  }

  const sheetRegex = /<sheet\b[^>]*>/g;
  while ((m = sheetRegex.exec(wbXml)) !== null) {
    const tag = m[0];
    const nameMatch = tag.match(/\bname="([^"]+)"/);
    const rIdMatch = tag.match(/\br:id="([^"]+)"/);
    if (nameMatch && rIdMatch) {
      const sName = nameMatch[1]
        .replace(/&amp;/g, '&')
        .replace(/&lt;/g, '<')
        .replace(/&gt;/g, '>')
        .replace(/&quot;/g, '"')
        .replace(/&apos;/g, "'");
      const targetPath = rIdToTarget.get(rIdMatch[1]);
      if (targetPath && entries.has(targetPath)) {
        map.set(sName, targetPath);
      }
    }
  }
  return map;
}

function ensureExtLstNamespaces(xmlFragment) {
  if (!xmlFragment) return xmlFragment;
  let out = xmlFragment;
  if (/\bx14:/.test(out) && !/\bxmlns:x14=/.test(out)) {
    out = out.replace(
      /<ext\b([^>]*)>/,
      '<ext$1 xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">'
    );
  }
  if (/\bxm:/.test(out) && !/\bxmlns:xm=/.test(out)) {
    if (/<x14:dataValidations\b/.test(out)) {
      out = out.replace(
        /<x14:dataValidations\b([^>]*)>/,
        '<x14:dataValidations$1 xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">'
      );
    } else {
      out = out.replace(
        /<ext\b([^>]*)>/,
        '<ext$1 xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">'
      );
    }
  }
  return out;
}

function expandValidationSqrefRanges(xmlFragment) {
  if (!xmlFragment) return xmlFragment;
  const expandRangeToken = (token) => {
    const m = token.match(/^(\$?[A-Z]+)\$?2(?::(\$?[A-Z]+)\$?(\d+))?$/i);
    if (!m) return token;
    const col1 = m[1].replace(/\$/g, '');
    const col2 = (m[2] || col1).replace(/\$/g, '');
    if (col1.toUpperCase() !== col2.toUpperCase()) return token;
    const endRow = m[3] ? parseInt(m[3], 10) : 2;
    if (endRow >= 100) return token;
    return `${col1}2:${col1}200`;
  };
  return ensureExtLstNamespaces(xmlFragment)
    .replace(/<xm:sqref>([^<]+)<\/xm:sqref>/g, (_, inner) => {
      const updated = inner.trim().split(/\s+/).map(expandRangeToken).join(' ');
      return `<xm:sqref>${updated}</xm:sqref>`;
    })
    .replace(/\bsqref="([^"]+)"/g, (_, inner) => {
      const updated = inner.trim().split(/\s+/).map(expandRangeToken).join(' ');
      return `sqref="${updated}"`;
    });
}

async function captureOriginalArchiveState(arrayBuffer) {
  try {
    const entries = await unpackZipArchive(arrayBuffer);
    const dec = new TextDecoder('utf-8');
    const externalLinkFiles = new Map();
    for (const [k, v] of entries.entries()) {
      if (k.startsWith('xl/externalLinks/')) {
        externalLinkFiles.set(k, v);
      }
    }
    const metadataXmlBytes = entries.get('xl/metadata.xml') || null;
    const sheetPaths = parseWorksheetPathsFromZipEntries(entries);
    const arrayFormulasBySheet = new Map(); // lowerSheetName -> Map(cellRef -> { fTag, cm, t })
    let capturedExtLstXml = null;
    let bestExtScore = -1;
    let capturedStdDataValidationsXml = null;
    let bestStdScore = -1;

    for (const [sheetName, zipPath] of sheetPaths.entries()) {
      const trimmedName = sheetName.trim();
      const lower = trimmedName.toLowerCase();
      const xml = dec.decode(entries.get(zipPath));
      const isDateSheet = DATE_TAB_REGEX.test(trimmedName);
      const dateWeight = isDateSheet ? parseDateTab(trimmedName) : 0;

      if (lower === 'template' || isTemplatePlaceholderTab(lower) || isDateSheet) {
        const extMatch = xml.match(/<extLst>[\s\S]*?<\/extLst>/);
        if (extMatch && extMatch[0].includes('dataValidations')) {
          const cleanedExt = expandValidationSqrefRanges(extMatch[0].replace(/\s+xr:uid="[^"]*"/g, ''));
          const dvCount = (cleanedExt.match(/<x14:dataValidation\b/g) || []).length;
          const score = dvCount * 1e15 + dateWeight;
          if (score > bestExtScore) {
            bestExtScore = score;
            capturedExtLstXml = cleanedExt;
          }
        }

        const stdMatch = xml.match(/<dataValidations\b[^>]*>[\s\S]*?<\/dataValidations>/);
        if (stdMatch) {
          const cleanedStd = expandValidationSqrefRanges(stdMatch[0].replace(/\s+xr:uid="[^"]*"/g, ''));
          const stdCount = (cleanedStd.match(/<dataValidation\b/g) || []).length;
          const stdScore = stdCount * 1e15 + dateWeight;
          if (stdScore > bestStdScore) {
            bestStdScore = stdScore;
            capturedStdDataValidationsXml = cleanedStd;
          }
        }
      }

      const cellMap = new Map();
      const cellRegex = /<c\b([^>]*\br="([A-Z]+\d+)"[^>]*)>(<f\b[^>]*>[\s\S]*?<\/f>)(<v[^>]*>[\s\S]*?<\/v>|<v\/>)?<\/c>/g;
      let cm;
      while ((cm = cellRegex.exec(xml)) !== null) {
        const cAttrs = cm[1];
        const cellRef = cm[2];
        const fTag = cm[3];
        if (/\bt="array"/.test(fTag) || /\bcm="/.test(cAttrs) || /_xlfn\._xlws\.(?:FILTER|SORT)|_xlfn\.(?:UNIQUE|LET|XLOOKUP)/.test(fTag)) {
          const tAttr = (cAttrs.match(/\bt="([^"]+)"/) || [])[1] || null;
          cellMap.set(cellRef, { fTag, tAttr });
        }
      }
      if (cellMap.size > 0) {
        arrayFormulasBySheet.set(lower, cellMap);
      }
    }

    return {
      externalLinkFiles,
      metadataXmlBytes,
      arrayFormulasBySheet,
      capturedExtLstXml,
      capturedStdDataValidationsXml,
      templateExtLstXml: capturedExtLstXml || DAILY_SHEET_DATA_VALIDATIONS_EXTLST
    };
  } catch (err) {
    console.warn('Could not capture original archive metadata:', err);
    return null;
  }
}

function parseSharedStringsFromXml(ssXml) {
  if (!ssXml) return [];
  const list = [];
  const siRegex = /<si\b[^>]*>([\s\S]*?)<\/si>/g;
  let m;
  while ((m = siRegex.exec(ssXml)) !== null) {
    const inner = m[1].replace(/<rPh\b[^>]*>[\s\S]*?<\/rPh>/g, '');
    const tParts = [];
    const tRegex = /<t\b[^>]*>([\s\S]*?)<\/t>/g;
    let tm;
    while ((tm = tRegex.exec(inner)) !== null) {
      tParts.push(tm[1]);
    }
    list.push(tParts.join(''));
  }
  return list;
}

function synthesizeExternalLinkXmlFromSheets(validationXml, masterXml) {
  const extractRowsForExternalSheet = (sheetXml) => {
    if (!sheetXml) return '';
    const rowsOut = [];
    const rowRegex = /<row\b[^>]*\br="(\d+)"[^>]*>([\s\S]*?)<\/row>/g;
    let rm;
    while ((rm = rowRegex.exec(sheetXml)) !== null) {
      const rNum = rm[1];
      const rInner = rm[2];
      const cellsOut = [];
      const cRegex = /<c\b([^>]*\br="([A-Z]+\d+)"[^>]*)>(?:<f\b[^>]*>[\s\S]*?<\/f>)?(?:<v([^>]*)>([\s\S]*?)<\/v>|<v\/>)?<\/c>/g;
      let cm;
      while ((cm = cRegex.exec(rInner)) !== null) {
        const cAttrs = cm[1];
        const cRef = cm[2];
        const vAttrs = cm[3] || '';
        const vVal = cm[4];
        if (vVal === undefined || vVal === '') continue;
        const isStr = /\bt="str"/.test(cAttrs);
        cellsOut.push(`<cell r="${cRef}"${isStr ? ' t="str"' : ''}><v${vAttrs}>${vVal}</v></cell>`);
      }
      if (cellsOut.length > 0) {
        rowsOut.push(`<row r="${rNum}">${cellsOut.join('')}</row>`);
      }
    }
    return rowsOut.join('');
  };

  const valRows = extractRowsForExternalSheet(validationXml);
  const masterRows = extractRowsForExternalSheet(masterXml);

  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<externalBook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1">' +
    '<sheetNames><sheetName val="Validation List"/><sheetName val="Master Account List"/></sheetNames>' +
    '<sheetDataSet>' +
    `<sheetData sheetId="0">${valRows}</sheetData>` +
    `<sheetData sheetId="1">${masterRows}</sheetData>` +
    '</sheetDataSet>' +
    '</externalBook></externalLink>'
  );
}

/**
 * Post-processes the XLSX archive produced by ExcelJS so Desktop Excel never flags
 * the workbook as corrupted or strips formulas:
 * 1. Restores dynamic array metadata (`xl/metadata.xml` + `cm="1"` on array cells) and
 *    converts ghost spill cells on `Master Accounts` & `Validation List` from `t="s"` back to `t="str"`.
 * 2. Restores `xl/externalLinks/*` and `<externalReferences>` when `[1]` external links exist.
 * 3. Ensures `Column C` XLOOKUP formula cells on `Template` and daily sheets have `t="str"` and `<v/>`.
 * 4. Restores `<extLst>` cross-sheet Data Validation dropdowns (`Requested Action` & `Status`) on daily sheets.
 */
async function repairSavedXlsxArchive(excelJsBuffer, archiveState) {
  try {
    const entries = await unpackZipArchive(excelJsBuffer);
    const dec = new TextDecoder('utf-8');
    const enc = new TextEncoder();

    const ssBytes = entries.get('xl/sharedStrings.xml');
    const sharedStrings = ssBytes ? parseSharedStringsFromXml(dec.decode(ssBytes)) : [];
    const sheetPaths = parseWorksheetPathsFromZipEntries(entries);

    let hasAnyDynamicArrayFormula = false;
    let hasAnyExternalRefFormula = false;
    let hasValidationSheetInWb = false;
    let repairedValidationXml = '';
    let repairedMasterXml = '';

    for (const [sName] of sheetPaths.entries()) {
      const low = sName.trim().toLowerCase();
      if (low === 'validation list' || low === 'validation lists') {
        hasValidationSheetInWb = true;
      }
    }

    for (const [sheetName, zipPath] of sheetPaths.entries()) {
      const lower = sheetName.trim().toLowerCase();
      let xml = dec.decode(entries.get(zipPath));

      if (/<f\b[^>]*>[\s\S]*?\[1\]/.test(xml)) {
        hasAnyExternalRefFormula = true;
      }

      const isLegacyRefSheet =
        lower === 'master accounts' ||
        lower === 'master account' ||
        lower === 'validation list' ||
        lower === 'validation lists';

      const isDynamicArrayRefSheet =
        isLegacyRefSheet ||
        /\bt="array"|_xlfn\._xlws\.(?:FILTER|SORT)|_xlfn\.(?:UNIQUE|LET|XLOOKUP)/.test(xml);

      if (isDynamicArrayRefSheet) {
        const origCellMap = archiveState && archiveState.arrayFormulasBySheet
          ? archiveState.arrayFormulasBySheet.get(lower)
          : null;
        const activeMultiCellSpillRects = [];

        // 1. Restore cm="1" and <f t="array" ref="..."> on dynamic array anchor cells
        //    so Excel never inserts legacy '@' implicit intersection before FILTER/SORT/UNIQUE.
        xml = xml.replace(
          /<c\b([^>]*\br="([A-Z]+\d+)"[^>]*)>(<f\b[^>]*>([\s\S]*?)<\/f>)(<v[^>]*>([\s\S]*?)<\/v>|<v\/>)?<\/c>/g,
          (full, cAttrs, cellRef, fTag, fInner, vFull, vInner) => {
            const origInfo = origCellMap ? origCellMap.get(cellRef) : null;
            const origInner = origInfo
              ? origInfo.fTag.replace(/^<f\b[^>]*>([\s\S]*?)<\/f>$/, '$1')
              : null;
            const isFormulaUnchanged = Boolean(origInfo && origInner === fInner);
            const hasDynFn = /_xlfn\._xlws\.(?:FILTER|SORT)|_xlfn\.(?:UNIQUE|LET|XLOOKUP)/.test(fTag);
            const isArrayF = Boolean(
              isFormulaUnchanged ||
              /\bt="array"/.test(fTag) ||
              hasDynFn
            );
            if (!isArrayF) return full;

            hasAnyDynamicArrayFormula = true;
            let finalFTag = isFormulaUnchanged ? origInfo.fTag : fTag;
            if (!/\bt="array"/.test(finalFTag)) {
              finalFTag = finalFTag.replace(/^<f\b([^>]*)>/, (_m, fAttrs) => {
                const cleanedFAttrs = fAttrs.replace(/\s+ref="[^"]*"/g, '').replace(/\s+t="[^"]*"/g, '');
                return `<f${cleanedFAttrs} t="array" ref="${cellRef}">`;
              });
            }
            if (/\[1\]/.test(finalFTag)) {
              hasAnyExternalRefFormula = true;
            }

            const spillRangeMatch = finalFTag.match(/\bref="([A-Za-z]+)(\d+):([A-Za-z]+)(\d+)"/i);
            if (spillRangeMatch) {
              const c1 = excelLettersToColNumber(spillRangeMatch[1]);
              const r1 = parseInt(spillRangeMatch[2], 10);
              const c2 = excelLettersToColNumber(spillRangeMatch[3]);
              const r2 = parseInt(spillRangeMatch[4], 10);
              if (c1 >= 1 && c2 >= 1 && r1 >= 1 && r2 >= 1) {
                activeMultiCellSpillRects.push({
                  minC: Math.min(c1, c2),
                  maxC: Math.max(c1, c2),
                  minR: Math.min(r1, r2),
                  maxR: Math.max(r1, r2),
                  anchorRef: cellRef.toUpperCase()
                });
              }
            }

            let attrs = cAttrs;
            if (!/\bcm="/.test(attrs)) {
              attrs += ' cm="1"';
            }
            const isErrVal = typeof vInner === 'string' && /^#[A-Z0-9/!?]+$/.test(vInner.trim());
            const isNumVal = typeof vInner === 'string' && vInner.trim() !== '' && !isNaN(Number(vInner.trim()));
            if (isErrVal) {
              if (!/\bt="/.test(attrs)) attrs += ' t="e"';
            } else if (isNumVal) {
              attrs = attrs.replace(/\s+t="str"/g, '');
            } else if (origInfo && origInfo.tAttr && !/\bt="/.test(attrs)) {
              attrs += ` t="${origInfo.tAttr}"`;
            } else if (!/\bt="/.test(attrs)) {
              attrs += ' t="str"';
            }
            return `<c${attrs}>${finalFTag}${vFull || '<v/>'}</c>`;
          }
        );

        // 2. Only convert static t="s" cells to XML-escaped t="str" when the cell is inside an active
        //    multi-cell ref="Start:End" spill rectangle (or on Master Accounts / Validation List sheets),
        //    never on unrelated static string cells.
        const isInActiveSpillRect = (colIdx, rowIdx, cellRefUpper) => {
          return activeMultiCellSpillRects.some(rect =>
            cellRefUpper !== rect.anchorRef &&
            rowIdx >= rect.minR && rowIdx <= rect.maxR &&
            colIdx >= rect.minC && colIdx <= rect.maxC
          );
        };
        const escapeXmlStrSafe = (s) => String(s || '')
          .replace(/&(?!amp;|lt;|gt;|quot;|apos;|#\d+;|#x[0-9a-fA-F]+;)/g, '&amp;')
          .replace(/</g, '&lt;')
          .replace(/>/g, '&gt;');

        if (isLegacyRefSheet || activeMultiCellSpillRects.length > 0) {
          xml = xml.replace(
            /<row\b([^>]*\br="(\d+)"[^>]*)>([\s\S]*?)<\/row>/g,
            (rowFull, rowAttrs, rNumStr, rowInner) => {
              const rNum = parseInt(rNumStr, 10);
              if (rNum < 2) return rowFull;
              const fixedInner = rowInner.replace(
                /<c\b([^>]*?)\bt="s"([^>]*)><v>(\d+)<\/v><\/c>/g,
                (cFull, a1, a2, idxStr) => {
                  const refM = `${a1} ${a2}`.match(/\br="(([A-Za-z]+)\d+)"/);
                  if (!isLegacyRefSheet) {
                    if (!refM) return cFull;
                    const cellRefUpper = refM[1].toUpperCase();
                    const colIdx = excelLettersToColNumber(refM[2]);
                    if (!isInActiveSpillRect(colIdx, rNum, cellRefUpper)) {
                      return cFull;
                    }
                  }
                  const idx = parseInt(idxStr, 10);
                  const resolved = sharedStrings[idx] !== undefined ? escapeXmlStrSafe(sharedStrings[idx]) : '';
                  const needsSpace = resolved.startsWith(' ') || resolved.endsWith(' ');
                  return `<c${a1}t="str"${a2}><v${needsSpace ? ' xml:space="preserve"' : ''}>${resolved}</v></c>`;
                }
              );
              return `<row${rowAttrs}>${fixedInner}</row>`;
            }
          );
        }

        if (lower === 'validation list' || lower === 'validation lists') {
          repairedValidationXml = xml;
        } else if (lower === 'master accounts' || lower === 'master account') {
          repairedMasterXml = xml;
        }
      }

      // 3. For Template & Daily Sheets: ensure Column C XLOOKUP formulas have t="str" and <v/>, and restore Data Validations <extLst>
      const isDailyOrTemplate =
        lower === 'template' ||
        isTemplatePlaceholderTab(lower) ||
        DATE_TAB_REGEX.test(sheetName.trim());

      if (isDailyOrTemplate) {
        if (!activeSchemaConfig || activeSchemaConfig.isStandardSchema) {
          xml = xml.replace(
            /<c\b([^>]*\br="C(\d+)"[^>]*)>(<f\b[^>]*>[\s\S]*?<\/f>)(<v[^>]*>[\s\S]*?<\/v>|<v\/>)?<\/c>/g,
            (full, cAttrs, rNumStr, fTag, vFull) => {
              if (!/XLOOKUP|Master Accounts/i.test(fTag)) return full;
              let cleanAttrs = cAttrs.replace(/\s+cm="[^"]*"/g, '');
              if (/\bt="[^"]*"/.test(cleanAttrs)) {
                cleanAttrs = cleanAttrs.replace(/\bt="[^"]*"/, 't="str"');
              } else {
                cleanAttrs += ' t="str"';
              }
              const cleanFTag = fTag.replace(/^<f\b[^>]*>/, '<f>');
              let cleanV = vFull || '<v/>';
              if (cleanV === '<v></v>') cleanV = '<v/>';
              return `<c${cleanAttrs}>${cleanFTag}${cleanV}</c>`;
            }
          );
        }

        if ( archiveState && archiveState.capturedStdDataValidationsXml ) {
          const targetStdXml = archiveState.capturedStdDataValidationsXml;
          const targetStdCount = (targetStdXml.match(/<dataValidation\b/g) || []).length;
          const existingStdMatch = xml.match(/<dataValidations\b[^>]*>[\s\S]*?<\/dataValidations>/);
          if (!existingStdMatch) {
            if (/(<hyperlinks|<printOptions|<pageMargins|<pageSetup|<headerFooter|<drawing|<extLst|<\/worksheet>)/.test(xml)) {
              xml = xml.replace(
                /(<hyperlinks|<printOptions|<pageMargins|<pageSetup|<headerFooter|<drawing|<extLst|<\/worksheet>)/,
                `${targetStdXml}$1`
              );
            }
          } else {
            const existingStdCount = (existingStdMatch[0].match(/<dataValidation\b/g) || []).length;
            if (existingStdCount < targetStdCount) {
              xml = xml.replace(/<dataValidations\b[^>]*>[\s\S]*?<\/dataValidations>/, targetStdXml);
            }
          }
        }

        const customSynthesizedExtLst = (!activeSchemaConfig.isStandardSchema && hasValidationSheetInWb && typeof buildCustomSchemaDataValidationsExtLst === 'function')
          ? buildCustomSchemaDataValidationsExtLst()
          : null;
        const standardSynthesizedExtLst = (activeSchemaConfig.isStandardSchema && hasValidationSheetInWb && typeof buildStandardSchemaDataValidationsExtLst === 'function')
          ? buildStandardSchemaDataValidationsExtLst()
          : null;

        let desiredExtLst = (archiveState && archiveState.capturedExtLstXml)
          ? archiveState.capturedExtLstXml
          : (customSynthesizedExtLst || standardSynthesizedExtLst || (activeSchemaConfig.isStandardSchema && hasValidationSheetInWb ? DAILY_SHEET_DATA_VALIDATIONS_EXTLST : null));

        // If custom schema has a status column validation on the validation sheet that wasn't in an older capturedExtLstXml, merge or prefer the fuller one
        if (
          desiredExtLst &&
          customSynthesizedExtLst &&
          desiredExtLst !== customSynthesizedExtLst &&
          activeSchemaConfig &&
          activeSchemaConfig.statusCol
        ) {
          const stLetter = colNumberToExcelLetters(activeSchemaConfig.statusCol);
          const sqrefRe = new RegExp(`\\b${stLetter}2:`, 'i');
          if (!sqrefRe.test(desiredExtLst) && !(archiveState && archiveState.capturedStdDataValidationsXml && sqrefRe.test(archiveState.capturedStdDataValidationsXml))) {
            desiredExtLst = customSynthesizedExtLst;
          }
        }

        if (desiredExtLst) {
          desiredExtLst = ensureExtLstNamespaces(desiredExtLst);
          const desiredExtCount = (desiredExtLst.match(/<x14:dataValidation\b/g) || []).length;
          if (!xml.includes('dataValidations')) {
            if (!xml.includes('<extLst>')) {
              xml = xml.replace(/<\/worksheet>\s*$/, `${desiredExtLst}</worksheet>`);
            }
          } else if (xml.includes('<x14:dataValidations')) {
            const currentExtCount = (xml.match(/<x14:dataValidation\b/g) || []).length;
            if (currentExtCount < desiredExtCount) {
              xml = xml.replace(/<extLst>[\s\S]*?<\/extLst>/, desiredExtLst);
            } else {
              xml = xml.replace(/<extLst>[\s\S]*?<\/extLst>/, (m) => ensureExtLstNamespaces(m));
            }
          }
        }
      }

      entries.set(zipPath, enc.encode(xml));
    }

    // 4. Remove stale calcChain.xml if present so Excel cleanly rebuilds the calculation chain
    entries.delete('xl/calcChain.xml');

    // 5. Restore or synthesize xl/externalLinks/* and xl/metadata.xml when needed
    let ctXml = dec.decode(entries.get('[Content_Types].xml'));
    let relsXml = dec.decode(entries.get('xl/_rels/workbook.xml.rels'));
    let wbXml = dec.decode(entries.get('xl/workbook.xml'));

    ctXml = ctXml.replace(/<Override[^>]*PartName="\/xl\/calcChain\.xml"[^>]*\/>/g, '');
    relsXml = relsXml.replace(/<Relationship[^>]*Target="calcChain\.xml"[^>]*\/>/g, '');

    let maxRId = 0;
    const rIdMatches = relsXml.match(/\bId="rId(\d+)"/g) || [];
    for (const rm of rIdMatches) {
      const n = parseInt(rm.replace(/\D+/g, ''), 10);
      if (n > maxRId) maxRId = n;
    }

    if (hasAnyExternalRefFormula) {
      if (archiveState && archiveState.externalLinkFiles && archiveState.externalLinkFiles.size > 0) {
        for (const [extPath, extBytes] of archiveState.externalLinkFiles.entries()) {
          entries.set(extPath, extBytes);
        }
      } else {
        entries.set(
          'xl/externalLinks/externalLink1.xml',
          enc.encode(synthesizeExternalLinkXmlFromSheets(repairedValidationXml, repairedMasterXml))
        );
        entries.set(
          'xl/externalLinks/_rels/externalLink1.xml.rels',
          enc.encode(DEFAULT_EXTERNAL_LINK_RELS_XML)
        );
      }

      if (!ctXml.includes('/xl/externalLinks/externalLink1.xml')) {
        ctXml = ctXml.replace(
          /<\/Types>\s*$/,
          '<Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/></Types>'
        );
      }

      let extRId = null;
      const existingExtRel = relsXml.match(/<Relationship\b[^>]*\bId="(rId\d+)"[^>]*externalLinks\/externalLink1\.xml[^>]*\/>/);
      if (existingExtRel) {
        extRId = existingExtRel[1];
      } else {
        extRId = `rId${++maxRId}`;
        relsXml = relsXml.replace(
          /<\/Relationships>\s*$/,
          `<Relationship Id="${extRId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/></Relationships>`
        );
      }

      if (!wbXml.includes('<externalReferences')) {
        wbXml = wbXml.replace(
          /<\/sheets>/,
          `</sheets><externalReferences><externalReference r:id="${extRId}"/></externalReferences>`
        );
      }
    }

    if (hasAnyDynamicArrayFormula) {
      const metaBytes = (archiveState && archiveState.metadataXmlBytes)
        ? archiveState.metadataXmlBytes
        : enc.encode(STANDARD_DYNAMIC_ARRAY_METADATA_XML);
      entries.set('xl/metadata.xml', metaBytes);

      if (!ctXml.includes('/xl/metadata.xml')) {
        ctXml = ctXml.replace(
          /<\/Types>\s*$/,
          '<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/></Types>'
        );
      }

      if (!relsXml.includes('Target="metadata.xml"')) {
        const metaRId = `rId${++maxRId}`;
        relsXml = relsXml.replace(
          /<\/Relationships>\s*$/,
          `<Relationship Id="${metaRId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/></Relationships>`
        );
      }
    }

    if (!wbXml.includes('xcalcf:calcFeatures')) {
      if (wbXml.includes('</extLst>')) {
        wbXml = wbXml.replace(/<\/extLst>/, `${WORKBOOK_CALC_FEATURES_EXT}</extLst>`);
      } else {
        wbXml = wbXml.replace(/<\/workbook>\s*$/, `<extLst>${WORKBOOK_CALC_FEATURES_EXT}</extLst></workbook>`);
      }
    }

    entries.set('[Content_Types].xml', enc.encode(ctXml));
    entries.set('xl/_rels/workbook.xml.rels', enc.encode(relsXml));
    entries.set('xl/workbook.xml', enc.encode(wbXml));

    return await packZipArchive(entries);
  } catch (err) {
    console.warn('OpenXML post-processor warning (falling back to ExcelJS buffer):', err);
    return excelJsBuffer;
  }
}

/**
 * Neutralizes docProps/core.xml and docProps/app.xml in the in-memory ZIP headers
 * before passing to ExcelJS. ExcelJS's CoreXform / AppXform parsers throw
 * `Unexpected xml node in parseOpen: {"name":"lastModifiedBy",...}` when reading
 * workbooks whose docProps/core.xml uses a default XML namespace without `cp:` prefixes.
 */
function sanitizeXlsxBufferForExcelJS(arrayBuffer) {
  const bytes = new Uint8Array(arrayBuffer.slice(0));
  const len = bytes.length;

  for (let i = 0; i <= len - 30; i++) {
    if (bytes[i] !== 0x50 || bytes[i + 1] !== 0x4b) continue;

    const b2 = bytes[i + 2];
    const b3 = bytes[i + 3];
    let nameLen = 0;
    let nameOffset = 0;

    if (b2 === 0x03 && b3 === 0x04) {
      nameLen = bytes[i + 26] | (bytes[i + 27] << 8);
      nameOffset = i + 30;
    } else if (b2 === 0x01 && b3 === 0x02 && i + 46 <= len) {
      nameLen = bytes[i + 28] | (bytes[i + 29] << 8);
      nameOffset = i + 46;
    } else {
      continue;
    }

    if (nameLen <= 0 || nameLen > 256 || nameOffset + nameLen > len) continue;

    let rawName = '';
    for (let k = 0; k < nameLen; k++) {
      rawName += String.fromCharCode(bytes[nameOffset + k]);
    }
    const normName = rawName.replace(/\\/g, '/').replace(/^\/+/, '').toLowerCase();

    if (normName === 'docprops/core.xml') {
      const replacement = 'skip.xml';
      const targetStart = nameOffset + nameLen - replacement.length;
      for (let k = 0; k < replacement.length; k++) {
        bytes[targetStart + k] = replacement.charCodeAt(k);
      }
    } else if (normName === 'docprops/app.xml') {
      const replacement = 'skp.xml';
      const targetStart = nameOffset + nameLen - replacement.length;
      for (let k = 0; k < replacement.length; k++) {
        bytes[targetStart + k] = replacement.charCodeAt(k);
      }
    }
  }

  return bytes.buffer;
}

async function loadWorkbookFromDisk(preserveSelectedSheet = null, options = {}) {
  if (!workingFileHandle) return;
  commitActiveScratchInlineEdit();
  if (hasAnyPendingScratchMutations() && !options.skipFlushPendingScratch && workbook) {
    await flushPendingScratchEditsToDisk({ reloadAfter: false, silentToast: true });
  }
  if (!options.preserveStatus && !pendingMirrorBuffer && !pendingPrimarySaveState) {
    setStatus('Reading...', '');
  }

  let file = await workingFileHandle.getFile();
  let arrayBuffer = await file.arrayBuffer();
  if (typeof lastLoadedDiskModifiedMs !== 'undefined') {
    lastLoadedDiskModifiedMs = file.lastModified || 0;
  }

  // Check IndexedDB Fail-Safe Staging Cache for unsaved primary .xlsx edits (e.g., from when Desktop Excel locked the file)
  if (!options.skipStagedRecoveryCheck) {
    const stagedKey = getStagedPrimarySaveIDBKey(workingFileHandle.name, activeProfileId);
    const stagedRecord = await getHandleFromIDB(stagedKey);
    if (stagedRecord && stagedRecord.buffer && stagedRecord.savedAt) {
      const stagedDateStr = new Date(stagedRecord.savedAt).toLocaleString();
      const diskDateStr = file.lastModified ? new Date(file.lastModified).toLocaleString() : 'Unknown';
      const recoverNow = await showModalConfirm({
        title: '🛡️ Recover Staged Fail-Safe Edits?',
        badge: workingFileHandle.name,
        message:
          `TrackerUI found unsaved edits for "${workingFileHandle.name}" staged in browser fail-safe storage (from ${stagedDateStr} while the file was locked in Excel; current disk timestamp: ${diskDateStr}).\n\n` +
          `Would you like to write and restore those staged edits now?`,
        confirmText: '💾 Restore & Save Staged Edits',
        cancelText: '🗑️ Discard Staged Cache'
      });

      if (recoverNow) {
        if (typeof window !== 'undefined') {
          window.__trackerDiskWriteInFlight = true;
          window.__lastTrackerWorkbookWriteAt = Date.now();
        }
        try {
          const writable = await workingFileHandle.createWritable();
          await writable.write(stagedRecord.buffer);
          await writable.close();
          if (typeof window !== 'undefined') {
            window.__lastTrackerWorkbookWriteAt = Date.now();
          }
          await deleteHandleFromIDB(stagedKey);
          clearPrimarySaveRetryUI();
          await attemptMirrorWrite(stagedRecord.buffer, false);
          file = await workingFileHandle.getFile();
          arrayBuffer = await file.arrayBuffer();
          if (typeof lastLoadedDiskModifiedMs !== 'undefined') {
            lastLoadedDiskModifiedMs = file.lastModified || 0;
          }
          showToast(`Recovered and saved staged edits to "${workingFileHandle.name}".`, 'success');
        } catch (lockErr) {
          // File is still locked in Excel; load the staged buffer into memory and keep Retry Primary Save active!
          arrayBuffer = stagedRecord.buffer.slice ? stagedRecord.buffer.slice(0) : stagedRecord.buffer;
          pendingPrimarySaveState = {
            profileId: activeProfileId,
            workbookName: workingFileHandle.name,
            savedAt: stagedRecord.savedAt,
            buffer: stagedRecord.buffer
          };
          showPrimarySaveRetryUI();
          showToast('Loaded your staged edits in memory (file is still open in Excel — click Retry Primary Save when closed).', 'warning');
        } finally {
          if (typeof window !== 'undefined') {
            window.__trackerDiskWriteInFlight = false;
            window.__lastTrackerWorkbookWriteAt = Date.now();
          }
        }
      } else {
        await deleteHandleFromIDB(stagedKey);
        clearPrimarySaveRetryUI();
      }
    }
  }

  originalArchiveState = await captureOriginalArchiveState(arrayBuffer);
  const sanitizedBuffer = sanitizeXlsxBufferForExcelJS(arrayBuffer);

  const loadedWorkbook = new ExcelJS.Workbook();
  await loadedWorkbook.xlsx.load(sanitizedBuffer);
  workbook = loadedWorkbook;
  reapplyPendingScratchEditsToWorkbook(workbook);

  if (typeof readTrackerConfigSheetFromWorkbook === 'function') {
    readTrackerConfigSheetFromWorkbook(workbook, workingFileHandle.name);
  }

  allRows = [];
  dateSheets = [];
  scratchSheets = [];
  masterAccountsMap = [];
  hasMasterAccountsSheet = false;
  validationActions = [];
  validationStatuses = [];
  validationYards = [];
  validationListsByHeader = new Map();
  validationSheetMeta = null;
  actionCategoryMap = new Map();

  let hasTemplate = false;
  let hasValidation = false;
  let placeholderDateSheet = null;
  const dailySheetObjs = [];

  // Safety check for optional Master Accounts & Yard List sheets
  const masterAccountsWs = getMasterAccountsWorksheet(workbook);
  const yardListWs = getYardListWorksheet(workbook);
  hasMasterAccountsSheet = Boolean(masterAccountsWs);

  if (useDevMockAccounts) {
    // Dev / Localhost Mock Mode: bypass Excel 'Master Accounts' sheet lookup and populate dummy test records
    masterAccountsMap = getMockMasterAccountsList();
    validationYards = getMockYardList();
  } else {
    if (masterAccountsWs) {
      parseMasterAccountsSheet(masterAccountsWs);
    }
    if (yardListWs) {
      parseYardListSheet(yardListWs);
    }
  }

  // Pass 1: Parse Reference Sheets, collect daily MM-DD-YYYY tabs, and discover custom Scratch Sheets
  workbook.eachSheet((worksheet) => {
    const rawName = worksheet.name.trim();
    const lowerName = rawName.toLowerCase();

    if (DATE_TAB_REGEX.test(rawName)) {
      dateSheets.push(rawName);
      dailySheetObjs.push({ worksheet, rawName });
    } else if (isTemplatePlaceholderTab(rawName)) {
      placeholderDateSheet = worksheet;
    } else if (lowerName === 'template') {
      hasTemplate = true;
    } else if (lowerName === 'validation lists' || lowerName === 'validation list') {
      hasValidation = true;
      parseValidationSheet(worksheet);
    } else if (isCustomScratchSheetName(rawName, worksheet.state)) {
      const bounds = measureScratchWorksheetBounds(worksheet);
      scratchSheets.push({
        name: worksheet.name,
        nonEmptyRows: bounds.nonEmptyRows,
        maxRow: bounds.maxRow,
        maxCol: bounds.maxCol
      });
    }
  });

  // Resolve Standard vs Dynamic Custom Department Schema before indexing daily rows
  resolveWorkbookSchemaConfig(workbook, workingFileHandle.name);
  syncWorkbookSheetsWithActiveSchema(workbook);

  // Pass 2: Sort Daily MM-DD-YYYY Tabs oldest -> newest before indexing so un-keyed cross-day rows inherit prior Tracking IDs
  dailySheetObjs.sort((a, b) => parseDateTab(a.rawName) - parseDateTab(b.rawName));
  dailySheetObjs.forEach(({ worksheet, rawName }) => {
    indexWorksheetRows(worksheet, rawName);
  });

  // Clean validationStatuses of any accidental UUIDs and fall back to DEFAULT_STATUSES without scraping arbitrary past sheet cells
  validationStatuses = validationStatuses.filter(s => s && !UUID_REGEX.test(String(s).trim()));
  if (!activeSchemaConfig.isStandardSchema && validationStatuses.length === 0) {
    const stColObj = activeSchemaConfig.statusCol
      ? activeSchemaConfig.columns.find(c => c.colIndex === activeSchemaConfig.statusCol)
      : null;
    if (stColObj && Array.isArray(stColObj.dropdownOptions) && stColObj.dropdownOptions.length > 0) {
      validationStatuses = stColObj.dropdownOptions.filter(s => s && !UUID_REGEX.test(String(s).trim()));
    } else {
      validationStatuses = [...DEFAULT_STATUSES];
    }
  }

  // Enrich masterAccountsMap (Broker <-> Master # only) from existing daily rows when standard schema is active and not running isolated Dev Mock Mode
  if (activeSchemaConfig.isStandardSchema && !useDevMockAccounts) {
    const seenAccountKeys = new Set(
      masterAccountsMap.map(m => `${String(m.broker || '').trim().toLowerCase()}::${String(m.master || '').trim().toLowerCase()}`)
    );
    allRows.forEach(r => {
      const cleanBroker = String(r.broker || '').trim();
      const cleanMaster = String(r.master || '').trim().toUpperCase();
      if (!cleanBroker && !cleanMaster) return;
      const k = `${cleanBroker.toLowerCase()}::${cleanMaster.toLowerCase()}`;
      if (!seenAccountKeys.has(k)) {
        seenAccountKeys.add(k);
        masterAccountsMap.push({
          broker: cleanBroker,
          master: cleanMaster
        });
      }
    });
  }

  // If validationYards is still empty on a Standard workbook, check if Column G (7) has an Excel dataValidation list
  if (validationYards.length === 0 && !useDevMockAccounts) {
    const col7ColObj = activeSchemaConfig.columns && activeSchemaConfig.columns.find(c => c.colIndex === 7);
    if (col7ColObj && Array.isArray(col7ColObj.dropdownOptions) && col7ColObj.dropdownOptions.length > 0) {
      col7ColObj.dropdownOptions.forEach(raw => addYardListEntry(raw, ''));
    }
  }

  if (typeof renderTableHeader === 'function') {
    renderTableHeader();
  }
  populateReferenceControls();
  if (typeof syncDynamicEditorFormsUI === 'function') {
    syncDynamicEditorFormsUI();
  }
  updateDevMockAccountsUI();

  // Sort date tabs newest first for UI dropdown
  dateSheets.sort((a, b) => parseDateTab(b) - parseDateTab(a));

  populateSheetDropdown(preserveSelectedSheet);
  renderSheetTabsBar();
  updateSheetStepperState();

  sheetSelect.disabled = dateSheets.length === 0;
  scopeSelect.disabled = dateSheets.length === 0;
  if (typeof btnToggleHideCompleted !== 'undefined' && btnToggleHideCompleted) {
    btnToggleHideCompleted.disabled = dateSheets.length === 0;
  }
  if (typeof btnToggleHideUuid !== 'undefined' && btnToggleHideUuid) {
    btnToggleHideUuid.disabled = dateSheets.length === 0;
  }
  searchInput.disabled = dateSheets.length === 0;
  if (searchInput) {
    if (!activeSchemaConfig.isStandardSchema && activeSchemaConfig.columns.length > 0) {
      const sampleHeaders = activeSchemaConfig.columns.slice(0, 5).map(c => c.header).join(', ');
      searchInput.placeholder = `Search across ALL daily tabs (${sampleHeaders}, or Tracking ID)...`;
    } else {
      searchInput.placeholder = 'Search across ALL daily tabs (Subject, Ticket #, Broker, Master #, Bidder #, Lot #, or Tracking ID)...';
    }
  }

  btnNewEntry.style.display = 'inline-flex';
  btnRollover.style.display = 'inline-flex';
  btnRepairSchema.disabled = false;
  if (btnOpenSchemaMapper) {
    btnOpenSchemaMapper.disabled = false;
  }
  if (menuNewScratchSheet) {
    menuNewScratchSheet.disabled = false;
  }
  btnAddBlankTab.disabled = false;
  if (btnRolloverPrevSheet) {
    btnRolloverPrevSheet.disabled = dateSheets.length === 0;
  }
  btnRenameTab.disabled = dateSheets.length === 0;
  btnDeleteTab.disabled = dateSheets.length === 0;
  btnDeleteMode.disabled = allRows.length === 0;
  if (bottomEditorDock) {
    bottomEditorDock.style.display = 'block';
    syncBottomDockStateAfterLoad();
  }
  restoreOpenScratchTabsForWorkbook();
  updateFilePathsBarUI();

  // Check if workbook is a fresh template with "Rename to Current Date" or missing reference tabs
  const missingParts = [];
  if (dateSheets.length === 0 && !placeholderDateSheet) missingParts.push('Daily MM-DD-YYYY Tab');
  if (activeSchemaConfig.isStandardSchema) {
    if (!hasTemplate) missingParts.push('template');
    if (!hasValidation) missingParts.push('validation lists');
  }

  if (dateSheets.length === 0 && placeholderDateSheet && missingParts.length === 0) {
    const todayStr = getTodayFormatted();
    schemaBanner.style.display = 'flex';
    schemaBannerText.innerHTML = `
      <strong>📅 New Tracker Template Ready:</strong> Found initial tab <code>${escapeHtml(placeholderDateSheet.name)}</code>.
      Click <strong>Set Today's Date (${escapeHtml(todayStr)})</strong> to rename it to today's tab with all formulas &amp; dropdowns intact.
    `;
    btnBannerBootstrap.textContent = `📅 Set Today's Date (${todayStr})`;
  } else if (missingParts.length > 0) {
    schemaBanner.style.display = 'flex';
    schemaBannerText.innerHTML = !activeSchemaConfig.isStandardSchema
      ? `<strong>📅 Custom Department Workbook Ready:</strong> Detected ${activeSchemaConfig.columns.length} custom columns, but no <code>MM-DD-YYYY</code> daily tab yet. Click below to initialize today's daily tab preserving your custom headers.`
      : `
        <strong>✨ Workbook Schema Incomplete:</strong> Missing <code>${escapeHtml(missingParts.join(', '))}</code>.
        Click Bootstrap to initialize all missing standard tabs and headers non-destructively.
      `;
    btnBannerBootstrap.textContent = !activeSchemaConfig.isStandardSchema
      ? `📅 Initialize Today's Tab (${getTodayFormatted()})`
      : '🛠️ Bootstrap Schema';
  } else {
    schemaBanner.style.display = 'none';
    btnBannerBootstrap.textContent = '🛠️ Bootstrap Schema';
  }

  if (!options.preserveStatus && !pendingMirrorBuffer && !pendingPrimarySaveState) {
    if (typeof isLockedByOtherTab !== 'undefined' && isLockedByOtherTab) {
      setStatus('🔒 Standby (Open in Another Tab)', 'locked');
    } else {
      setStatus(`Synced: ${file.name}`, 'ready');
    }
  }
  renderList();
  syncWorkspaceTabsUI();
  if (btnOpenBackupRestore) {
    btnOpenBackupRestore.disabled = !(parentDirHandle || backupsDirHandle);
  }
  if (typeof syncQueue4ActionStates === 'function') syncQueue4ActionStates();
  if (typeof ensureDailyWorkbookBackup === 'function' && workingFileHandle) {
    ensureDailyWorkbookBackup({ fileName: workingFileHandle.name, sourceBuffer: arrayBuffer }).catch(() => {});
  }
}


function cellText(row, colIndex) {
  const val = row.getCell(colIndex).value;
  if (val === null || val === undefined) return '';
  if (typeof val === 'object') {
    if (val instanceof Date) return val.toISOString().split('T')[0];
    if (Array.isArray(val.richText)) return val.richText.map(t => t.text || '').join('').trim();
    if (val.text !== undefined && val.text !== null && typeof val.text !== 'object') {
      const s = String(val.text).trim();
      return s === '[object Object]' ? '' : s;
    }
    if (val.formula !== undefined || val.sharedFormula !== undefined) {
      if (val.result === undefined || val.result === null || typeof val.result === 'object') {
        return '';
      }
      const s = String(val.result).trim();
      return s === '[object Object]' ? '' : s;
    }
    if (val.result !== undefined && val.result !== null && typeof val.result !== 'object') {
      const s = String(val.result).trim();
      return s === '[object Object]' ? '' : s;
    }
    return '';
  }
  const str = String(val).trim();
  return str === '[object Object]' ? '' : str;
}

function getStandardWorksheetColumnMapOnly(worksheet) {
  const row1 = worksheet.getRow(1);
  const h9 = cellText(row1, 9).toLowerCase();
  const h10 = cellText(row1, 10).toLowerCase();
  const h11 = cellText(row1, 11).toLowerCase();

  const isTemplateLayout =
    h9.includes('status') ||
    h10.includes('action taken') ||
    h11.includes('sent email');

  if (isTemplateLayout) {
    return {
      isStandardSchema: true,
      isCustomSchema: false,
      isTemplateLayout: true,
      statusCol: 9,     // Col I: Status
      notesCol: 10,     // Col J: Action Taken/Notes
      emailSubjCol: 11, // Col K: Sent Email Subject (remains visible)
      trackingCol: 12   // Col L: Hidden Tracking ID (UUIDv4)
    };
  }

  return {
    isStandardSchema: true,
    isCustomSchema: false,
    isTemplateLayout: false,
    notesCol: 9,        // Col I: Action Notes
    statusCol: 10,      // Col J: Request Status
    emailSubjCol: null,
    trackingCol: 11     // Col K: Hidden Tracking ID (UUIDv4)
  };
}

function getWorksheetColumnMap(worksheet) {
  const ownerWb = worksheet && worksheet.workbook ? worksheet.workbook : workbook;
  if (ownerWb === workbook && activeSchemaConfig && !activeSchemaConfig.isStandardSchema) {
    return {
      isStandardSchema: false,
      isCustomSchema: true,
      isTemplateLayout: false,
      columns: activeSchemaConfig.columns,
      primaryCol: activeSchemaConfig.primaryCol,
      ticketCol: activeSchemaConfig.ticketCol,
      secondaryCol: activeSchemaConfig.secondaryCol,
      statusCol: activeSchemaConfig.statusCol,
      notesCol: activeSchemaConfig.notesCol,
      emailSubjCol: null,
      trackingCol: activeSchemaConfig.trackingCol
    };
  }
  return getStandardWorksheetColumnMapOnly(worksheet);
}

function buildTemplateBrokerFormula(rowNumber, brokerVal, masterVal) {
  let fallbackLiteral = '""';
  const cleanBroker = String(brokerVal || '').trim();
  const cleanMaster = String(masterVal || '').trim();

  if (cleanBroker) {
    const matchedInMaster = cleanMaster && masterAccountsMap.some(
      m => String(m.master || '').trim().toLowerCase() === cleanMaster.toLowerCase()
    );
    if (!matchedInMaster) {
      fallbackLiteral = `"${cleanBroker.replace(/"/g, '""')}"`;
    }
  }
  return `IF($D${rowNumber}="", ${fallbackLiteral}, IF(_xlfn.XLOOKUP($D${rowNumber}, 'Master Accounts'!A:A, 'Master Accounts'!B:B, "")="", ${fallbackLiteral}, _xlfn.XLOOKUP($D${rowNumber}, 'Master Accounts'!A:A, 'Master Accounts'!B:B, "")))`;
}

function resolveBrokerFromMaster(masterVal, currentBrokerVal) {
  const cleanBroker = String(currentBrokerVal || '').trim();
  if (cleanBroker) return cleanBroker;
  const cleanMaster = String(masterVal || '').trim().toLowerCase();
  if (!cleanMaster) return '';
  const match = masterAccountsMap.find(m => String(m.master || '').trim().toLowerCase() === cleanMaster);
  return match ? match.broker : '';
}

function setBrokerCellWithFormula(row, rowNumber, brokerVal, masterVal, colMap) {
  const resolvedBroker = resolveBrokerFromMaster(masterVal, brokerVal);
  const ownerWb = (row && row.worksheet && row.worksheet.workbook) ? row.worksheet.workbook : workbook;
  const wbHasMasterSheet = Boolean(getMasterAccountsWorksheet(ownerWb));
  if (colMap && colMap.isTemplateLayout && wbHasMasterSheet) {
    row.getCell(3).value = {
      formula: buildTemplateBrokerFormula(rowNumber, resolvedBroker, masterVal),
      result: resolvedBroker || ''
    };
  } else {
    row.getCell(3).value = resolvedBroker;
  }
}

// --- 3. WORKBOOK BOOTSTRAPPING, SCHEMA REPAIR & TAB MANAGEMENT ---
function applyStandardSheetFormatting(ws) {
  const widths = [30, 16, 22, 14, 14, 22, 10, 20, 36, 16, 38];
  const headerRow = ws.getRow(1);
  headerRow.height = 22;

  STANDARD_HEADERS.forEach((title, idx) => {
    const colIdx = idx + 1;
    ws.getColumn(colIdx).width = widths[idx] || 16;
    const cell = headerRow.getCell(colIdx);
    cell.value = title;
    cell.font = { bold: true, color: { argb: 'FFF8FAFC' }, size: 11 };
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FF1E293B' }
    };
    cell.alignment = { vertical: 'middle', horizontal: 'left' };
  });

  headerRow.commit();
  ws.getColumn(11).hidden = true;
}

function applyCustomHeadersSheetFormatting(ws, customHeadersList) {
  const cleanHeaders = Array.isArray(customHeadersList)
    ? customHeadersList.map(h => String(h || '').trim()).filter(Boolean)
    : [];
  const headersWithTracking = [...cleanHeaders];
  if (!headersWithTracking.some(h => /^(tracking\s*id|tracking_id|uuid|guid)$/i.test(h))) {
    headersWithTracking.push('Tracking ID');
  }

  const headerRow = ws.getRow(1);
  headerRow.height = 22;

  headersWithTracking.forEach((title, idx) => {
    const colIdx = idx + 1;
    const isTracking = idx === headersWithTracking.length - 1 && /^(tracking\s*id|tracking_id|uuid|guid)$/i.test(title);
    ws.getColumn(colIdx).width = isTracking ? 38 : Math.max(16, Math.min(34, title.length + 8));
    const cell = headerRow.getCell(colIdx);
    cell.value = title;
    cell.font = { bold: true, color: { argb: 'FFF8FAFC' }, size: 11 };
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FF1E293B' }
    };
    cell.alignment = { vertical: 'middle', horizontal: 'left' };
    if (isTracking) {
      ws.getColumn(colIdx).hidden = true;
    }
  });

  headerRow.commit();
}

function bootstrapWorkbookSchemaInMemory(wb, customHeadersList = null) {
  const todayStr = getTodayFormatted();
  let templateWs = null;
  let validationWs = null;
  let placeholderDateWs = null;
  let hasAnyDateTab = false;
  let customHeaderSourceWs = null;

  wb.eachSheet((ws) => {
    const raw = ws.name.trim();
    const lower = raw.toLowerCase();
    if (DATE_TAB_REGEX.test(raw)) hasAnyDateTab = true;
    else if (isTemplatePlaceholderTab(raw)) placeholderDateWs = ws;
    else if (lower === 'template') templateWs = ws;
    else if (lower === 'validation lists' || lower === 'validation list') validationWs = ws;
    else if (!isProtectedReferenceSheetName(raw) && !customHeaderSourceWs) {
      const det = extractDetectedRow1HeadersFromSheet(ws);
      if (det.columns.length >= 2 && !isBrokerStandardHeaderRow(ws)) {
        customHeaderSourceWs = ws;
      }
    }
  });

  // 1. Ensure template sheet exists (preserve existing or custom department columns if present)
  if (!templateWs) {
    templateWs = wb.addWorksheet('template');
    if (Array.isArray(customHeadersList) && customHeadersList.length > 0) {
      applyCustomHeadersSheetFormatting(templateWs, customHeadersList);
    } else if (customHeaderSourceWs) {
      cloneTemplateStructure(customHeaderSourceWs, templateWs);
      const det = extractDetectedRow1HeadersFromSheet(templateWs);
      const trkCol = det.existingTrackingCol || (det.maxCol + 1);
      if (!det.existingTrackingCol) {
        templateWs.getRow(1).getCell(trkCol).value = 'Tracking ID';
        templateWs.getRow(1).commit();
      }
      templateWs.getColumn(trkCol).hidden = true;
    } else {
      applyStandardSheetFormatting(templateWs);
    }
  } else {
    const det = extractDetectedRow1HeadersFromSheet(templateWs);
    if (!isBrokerStandardHeaderRow(templateWs) && det.columns.length > 0) {
      const trkCol = det.existingTrackingCol || (det.maxCol + 1);
      if (!det.existingTrackingCol) {
        templateWs.getRow(1).getCell(trkCol).value = 'Tracking ID';
        templateWs.getRow(1).commit();
      }
      templateWs.getColumn(trkCol).hidden = true;
    } else {
      const tplMap = getStandardWorksheetColumnMapOnly(templateWs);
      templateWs.getColumn(tplMap.trackingCol).hidden = true;
      if (tplMap.emailSubjCol) {
        templateWs.getColumn(tplMap.emailSubjCol).hidden = false;
      }
    }
  }

  // 2. Ensure validation lists sheet exists
  if (!validationWs) {
    validationWs = wb.addWorksheet('validation lists');
    validationWs.getColumn(1).width = 26;
    validationWs.getColumn(2).width = 22;
    const hRow = validationWs.getRow(1);
    hRow.getCell(1).value = 'Requested Actions';
    hRow.getCell(2).value = 'Status Options';
    hRow.font = { bold: true };
    hRow.commit();

    const maxLen = Math.max(DEFAULT_ACTIONS.length, DEFAULT_STATUSES.length);
    for (let i = 0; i < maxLen; i++) {
      const r = validationWs.getRow(i + 2);
      if (DEFAULT_ACTIONS[i]) r.getCell(1).value = DEFAULT_ACTIONS[i];
      if (DEFAULT_STATUSES[i]) r.getCell(2).value = DEFAULT_STATUSES[i];
      r.commit();
    }
  }

  // Note: Master Accounts sheet is intentionally excluded when creating/bootstrapping monthly workbooks.

  // 3. Ensure at least one MM-DD-YYYY daily tab exists:
  //    If the workbook has "Rename to Current Date", rename it in-place to today's date so all 74 template rows & formulas stay intact!
  let createdDateTab = null;
  if (!hasAnyDateTab) {
    createdDateTab = todayStr;
    if (placeholderDateWs) {
      placeholderDateWs.name = todayStr;
      const det = extractDetectedRow1HeadersFromSheet(placeholderDateWs);
      if (!isBrokerStandardHeaderRow(placeholderDateWs) && det.columns.length > 0) {
        const trkCol = det.existingTrackingCol || (det.maxCol + 1);
        placeholderDateWs.getColumn(trkCol).hidden = true;
      } else {
        const colMap = getStandardWorksheetColumnMapOnly(placeholderDateWs);
        placeholderDateWs.getColumn(colMap.trackingCol).hidden = true;
        if (colMap.emailSubjCol) {
          placeholderDateWs.getColumn(colMap.emailSubjCol).hidden = false;
        }
      }
    } else if (customHeaderSourceWs && customHeaderSourceWs.name.toLowerCase() === 'sheet1') {
      // Rename custom-header Sheet1 directly to today's daily tab so any existing rows on Sheet1 are preserved!
      customHeaderSourceWs.name = todayStr;
      const det = extractDetectedRow1HeadersFromSheet(customHeaderSourceWs);
      const trkCol = det.existingTrackingCol || (det.maxCol + 1);
      if (!det.existingTrackingCol) {
        customHeaderSourceWs.getRow(1).getCell(trkCol).value = 'Tracking ID';
        customHeaderSourceWs.getRow(1).commit();
      }
      customHeaderSourceWs.getColumn(trkCol).hidden = true;
      placeWorksheetFirstInWorkbook(wb, customHeaderSourceWs);
    } else {
      const dailyWs = wb.addWorksheet(todayStr);
      cloneTemplateStructure(templateWs, dailyWs);
      placeWorksheetFirstInWorkbook(wb, dailyWs);
    }
  }

  // 4. Remove default empty "Sheet1" if it is completely blank and other sheets exist
  const sheet1 = wb.getWorksheet('Sheet1');
  if (sheet1 && wb.worksheets.length > 1) {
    let sheet1HasData = false;
    sheet1.eachRow({ includeEmpty: false }, (row) => {
      for (let c = 1; c <= 20; c++) {
        if (cellText(row, c) !== '') sheet1HasData = true;
      }
    });
    if (!sheet1HasData) {
      wb.removeWorksheet(sheet1.id);
    }
  }

  return createdDateTab;
}

async function promptCreateNewWorkbook() {
  closeToolsMenu();
  if (!parentDirHandle) {
    return showModalAlert({
      title: 'Select Agent Folder First',
      message: 'Please connect an Agent Folder before creating a new workbook.'
    });
  }

  if (templatesDirHandle) {
    await scanTemplatesDirectory();
  }

  const now = new Date();
  const monthName = now.toLocaleString('en-US', { month: 'long' });
  const activeProf = getActiveTrackerProfile();
  const isDefaultProf = !activeProf || activeProf.id === DEFAULT_TRACKER_PROFILE_ID;
  const defaultFileName = isDefaultProf
    ? `Agent Bidder Support Tracker - ${monthName} ${now.getFullYear()}.xlsx`
    : `${activeProf.name} - ${monthName} ${now.getFullYear()}.xlsx`;

  const selectOptions = [
    ...availableTemplates.map((t, idx) => ({
      value: `tpl::${idx}`,
      label: `📋 From Templates Folder: ${t.name}`
    })),
    {
      value: 'builtin',
      label: '✨ Built-in Broker Support Schema (11 standard columns — no Master Accounts)'
    },
    {
      value: 'custom_cols',
      label: '🧩 Custom Department Schema (Specify your own Row-1 column headers...)'
    }
  ];

  const promptResult = await showModalPrompt({
    title: '✨ Create New Monthly Workbook',
    badge: parentDirHandle.name,
    message: availableTemplates.length > 0
      ? `Choose a template from "${templatesDirHandle.name}", the standard schema, or custom department columns, and enter a filename (.xlsx):`
      : 'Choose the standard schema or custom department columns, and enter a filename for the new monthly tracker (.xlsx):',
    selectLabel: 'Workbook Blueprint / Schema Source',
    selectOptions,
    defaultSelectValue: availableTemplates.length > 0 ? 'tpl::0' : (isDefaultProf ? 'builtin' : 'custom_cols'),
    inputLabel: 'Workbook Filename (.xlsx)',
    defaultValue: defaultFileName,
    confirmText: '✨ Continue',
    validate: (val) => {
      let checkName = val.trim();
      if (!checkName.toLowerCase().endsWith('.xlsx')) checkName += '.xlsx';
      if (checkName.toLowerCase().endsWith('(view only).xlsx') || checkName.startsWith('~$')) {
        return 'Filename cannot start with "~$" or end with "(VIEW ONLY).xlsx".';
      }
      return null;
    }
  });
  if (!promptResult) return;

  const rawName = typeof promptResult === 'object' ? promptResult.value : promptResult;
  const chosenSource = typeof promptResult === 'object' ? promptResult.selectValue : 'builtin';

  let customHeadersList = null;
  if (chosenSource === 'custom_cols') {
    const rawColsPrompt = await showModalPrompt({
      title: '🧩 Define Custom Department Columns',
      badge: 'Row-1 Headers',
      message:
        'Enter your department tracker\'s column headers separated by commas.\n' +
        '(A hidden immutable UUIDv4 "Tracking ID" column will be added automatically at the end.)',
      inputLabel: 'Comma-Separated Column Headers',
      defaultValue: 'Subject / Item, Ticket #, Account #, Department Action, Notes, Status',
      confirmText: '✨ Create Custom Workbook',
      validate: (val) => {
        const parts = String(val || '').split(',').map(s => s.trim()).filter(Boolean);
        if (parts.length < 2) {
          return 'Please enter at least 2 column headers separated by commas.';
        }
        return null;
      }
    });
    if (!rawColsPrompt) return;
    const rawColsStr = typeof rawColsPrompt === 'object' ? rawColsPrompt.value : rawColsPrompt;
    customHeadersList = String(rawColsStr).split(',').map(s => s.trim()).filter(Boolean);
  }

  let fileName = rawName.trim();
  if (!fileName.toLowerCase().endsWith('.xlsx')) {
    fileName += '.xlsx';
  }

  try {
    let exists = false;
    try {
      await parentDirHandle.getFileHandle(fileName, { create: false });
      exists = true;
    } catch (_) {
      exists = false;
    }

    if (exists) {
      const overwrite = await showModalConfirm({
        title: '⚠️ Workbook Already Exists',
        badge: fileName,
        message: `"${fileName}" already exists in "${parentDirHandle.name}".\n\nDo you want to overwrite it with a fresh workbook?`,
        confirmText: 'Overwrite Workbook',
        variant: 'danger'
      });
      if (!overwrite) return;
    }

    const newWb = new ExcelJS.Workbook();
    if (chosenSource && chosenSource.startsWith('tpl::')) {
      const tplIdx = parseInt(chosenSource.replace('tpl::', ''), 10);
      const tplEntry = availableTemplates[tplIdx];
      if (tplEntry && tplEntry.handle) {
        const tplFile = await tplEntry.handle.getFile();
        const tplBuffer = await tplFile.arrayBuffer();
        originalArchiveState = await captureOriginalArchiveState(tplBuffer);
        const sanitizedTpl = sanitizeXlsxBufferForExcelJS(tplBuffer);
        await newWb.xlsx.load(sanitizedTpl);
      } else {
        originalArchiveState = null;
      }
    } else {
      originalArchiveState = null;
    }

    bootstrapWorkbookSchemaInMemory(newWb, customHeadersList);
    if (customHeadersList) {
      saveSchemaOverrideForWorkbook(fileName, { mode: 'custom' }, activeProfileId);
    }

    const newFileHandle = await parentDirHandle.getFileHandle(fileName, { create: true });
    workingFileHandle = newFileHandle;
    workbook = newWb;
    activeWorkbookTrackerConfig = { appVersion: APP_VERSION };
    if (typeof markWorkbookRecordedVersion === 'function') {
      markWorkbookRecordedVersion(fileName, APP_VERSION);
    }
    resolveWorkbookSchemaConfig(workbook, fileName);

    const saved = await saveWorkbookToDisk();
    if (saved) {
      showToast(`Created new monthly workbook: "${fileName}"`, 'success');
      await scanDirectoryAndLoadWorkbooks(fileName);
    }
  } catch (err) {
    console.error('Error creating new workbook:', err);
    await showModalAlert({
      title: 'Could Not Create Workbook',
      message: err.message
    });
  }
}

async function handleRepairCurrentWorkbookSchema() {
  closeToolsMenu();
  if (!workbook || !workingFileHandle) return;

  await loadWorkbookFromDisk(sheetSelect.value);
  const createdTab = bootstrapWorkbookSchemaInMemory(workbook);

  // Ensure any existing MM-DD-YYYY tabs have headers on Row 1 and proper tracking column visibility
  dateSheets.forEach(tabName => {
    const ws = workbook.getWorksheet(tabName);
    if (!ws) return;
    const row1 = ws.getRow(1);
    const hasHeader = [1, 2, 3].some(c => cellText(row1, c) !== '');
    if (!hasHeader) {
      const templateSheet = findTemplateSheet();
      if (templateSheet) {
        cloneTemplateStructure(templateSheet, ws);
      } else if (!activeSchemaConfig.isStandardSchema && activeSchemaConfig.columns.length > 0) {
        applyCustomHeadersSheetFormatting(ws, activeSchemaConfig.columns.map(c => c.header));
      } else {
        applyStandardSheetFormatting(ws);
      }
    } else {
      const colMap = getWorksheetColumnMap(ws);
      ws.getColumn(colMap.trackingCol).hidden = true;
      if (colMap.emailSubjCol) {
        ws.getColumn(colMap.emailSubjCol).hidden = false;
      }
    }
  });

  const targetSelectTab = createdTab || sheetSelect.value;
  const saved = await saveWorkbookToDisk();
  if (saved) {
    await loadWorkbookFromDisk(targetSelectTab, {
      preserveStatus: saved === 'mirror-locked'
    });
    showToast(
      createdTab
        ? `Initialized daily tab "${createdTab}" with all formulas & validations intact.`
        : 'Workbook schema verified.',
      'success'
    );
  }
}

btnNewWorkbook.addEventListener('click', promptCreateNewWorkbook);
btnRepairSchema.addEventListener('click', handleRepairCurrentWorkbookSchema);
btnBannerBootstrap.addEventListener('click', handleRepairCurrentWorkbookSchema);

// --- SHEET CREATION, ROLLOVER FROM PREVIOUS SHEET, RENAMING & DELETION ---
btnAddBlankTab.addEventListener('click', async () => {
  closeToolsMenu();
  if (!workbook) return;

  const latestSheet = dateSheets.length > 0 ? dateSheets[0] : getTodayFormatted();
  const suggestedDate = dateSheets.includes(getTodayFormatted())
    ? addDaysToDateTab(latestSheet, 1)
    : getTodayFormatted();

  const hasPriorSheets = dateSheets.length > 0;
  const selectOptions = hasPriorSheets
    ? [
        {
          value: 'rollover_prev',
          label: `↪ Rollover unfinished requests from previous sheet (${latestSheet})`
        },
        {
          value: 'blank',
          label: '📄 Create blank daily tab only (headers & template formulas)'
        }
      ]
    : null;

  const rawInput = await showModalPrompt({
    title: '➕ New Daily Tab',
    badge: 'MM-DD-YYYY',
    message: hasPriorSheets
      ? `Enter the date for the new daily tab and choose whether to roll over unfinished items from the previous sheet or start blank:`
      : 'Enter the date for the new blank daily worksheet tab (cloned from your template headers):',
    selectLabel: 'Initial Tab Contents',
    selectOptions,
    defaultSelectValue: hasPriorSheets ? 'rollover_prev' : '',
    inputLabel: 'Daily Tab Date (MM-DD-YYYY)',
    defaultValue: suggestedDate,
    placeholder: 'MM-DD-YYYY',
    confirmText: '➕ Create Tab',
    validate: (val) => {
      if (!DATE_TAB_REGEX.test(val)) {
        return 'Please use exact MM-DD-YYYY format (e.g., 11-06-2026).';
      }
      if (workbook.getWorksheet(val)) {
        return `Worksheet tab "${val}" already exists in this workbook.`;
      }
      return null;
    }
  });
  if (!rawInput) return;
  const newTabName = (typeof rawInput === 'object' ? rawInput.value : rawInput).trim();
  const creationMode = (typeof rawInput === 'object' && rawInput.selectValue) ? rawInput.selectValue : 'blank';

  await loadWorkbookFromDisk(sheetSelect.value);
  if (workbook.getWorksheet(newTabName)) {
    return showModalAlert({
      title: 'Tab Already Exists',
      message: `Worksheet tab "${newTabName}" already exists!`
    });
  }

  let placeholderWs = null;
  workbook.eachSheet(ws => {
    if (isTemplatePlaceholderTab(ws.name)) placeholderWs = ws;
  });

  let newSheet = null;
  if (placeholderWs && dateSheets.length === 0) {
    placeholderWs.name = newTabName;
    newSheet = placeholderWs;
  } else {
    const templateSheet = findTemplateSheet();
    newSheet = workbook.addWorksheet(newTabName);
    placeWorksheetFirst(newSheet);

    if (templateSheet) {
      cloneTemplateStructure(templateSheet, newSheet);
    } else if (!activeSchemaConfig.isStandardSchema && activeSchemaConfig.columns.length > 0) {
      applyCustomHeadersSheetFormatting(newSheet, activeSchemaConfig.columns.map(c => c.excelHeader || c.header));
    } else {
      applyStandardSheetFormatting(newSheet);
    }
  }

  let rolledCount = 0;
  let prevSourceName = null;
  if (creationMode === 'rollover_prev' && dateSheets.length > 0 && newSheet) {
    if (typeof createWorkbookBackupSnapshot === 'function' && workingFileHandle) {
      await createWorkbookBackupSnapshot('pre-rollover', { fileName: workingFileHandle.name, silent: true });
    }
    const plan = computeRolloverAnalysis(newTabName, false, 'previous');
    prevSourceName = plan.immediatePrevSheet || null;
    if (plan.valid && plan.toRollOver.length > 0) {
      const targetColMap = getWorksheetColumnMap(newSheet);
      newSheet.getColumn(targetColMap.trackingCol).hidden = true;
      if (targetColMap.emailSubjCol) {
        newSheet.getColumn(targetColMap.emailSubjCol).hidden = false;
      }
      let writeRowIdx = getNextEmptyRow(newSheet);
      for (const item of plan.toRollOver) {
        const rNum = writeRowIdx++;
        const r = newSheet.getRow(rNum);
        writeItemToWorksheetRow(r, rNum, item, targetColMap);
        unifyHistoricalGroupTrackingIds(item._entries, item.key);
        rolledCount++;
      }
    }
  }

  const saved = await saveWorkbookToDisk();
  if (saved) {
    activeWorkspaceTab = DAILY_TRACKER_WS_TAB;
    clearTransientFiltersOnNavigation({ resetScopeToCurrent: true });
    await loadWorkbookFromDisk(newTabName, {
      preserveStatus: saved === 'mirror-locked'
    });
    if (creationMode === 'rollover_prev' && prevSourceName) {
      showToast(
        `Created "${newTabName}" and rolled over ${rolledCount} unfinished request(s) from ${prevSourceName}.`,
        'success'
      );
    } else {
      showToast(`Created blank daily tab "${newTabName}".`, 'success');
    }
  }
});

if (btnRolloverPrevSheet) {
  btnRolloverPrevSheet.addEventListener('click', async () => {
    closeToolsMenu();
    if (!workbook) return;
    try {
      const activeSheet = sheetSelect.value;
      await loadWorkbookFromDisk(activeSheet);
      const preferredTarget = (activeSheet && DATE_TAB_REGEX.test(activeSheet)) ? activeSheet : null;
      openRolloverModal({ preferredSourceMode: 'previous', preferredTargetDate: preferredTarget });
    } catch (err) {
      console.error('Error opening rollover from previous sheet:', err);
      await showModalAlert({
        title: 'Rollover Read Error',
        message: 'Could not read workbook for rollover: ' + err.message,
        variant: 'danger'
      });
    }
  });
}

btnRenameTab.addEventListener('click', async () => {
  closeToolsMenu();
  const currentTab = sheetSelect.value;
  if (!workbook || !currentTab || !DATE_TAB_REGEX.test(currentTab)) {
    return showModalAlert({
      title: 'No Daily Tab Selected',
      message: 'Select a valid daily MM-DD-YYYY tab to rename.'
    });
  }

  const rawNewName = await showModalPrompt({
    title: '✏️ Rename Current Day Tab',
    badge: currentTab,
    message: `Enter a new date name (MM-DD-YYYY) for worksheet tab "${currentTab}":`,
    inputLabel: 'New Tab Name (MM-DD-YYYY)',
    defaultValue: currentTab,
    placeholder: 'MM-DD-YYYY',
    confirmText: '✏️ Rename Tab',
    validate: (val) => {
      if (!DATE_TAB_REGEX.test(val)) {
        return 'New tab name must use exact MM-DD-YYYY format.';
      }
      if (val !== currentTab && workbook.getWorksheet(val)) {
        return `A worksheet named "${val}" already exists in this workbook.`;
      }
      return null;
    }
  });
  if (!rawNewName) return;
  const newTabName = (typeof rawNewName === 'object' ? rawNewName.value : rawNewName).trim();

  if (newTabName === currentTab) return;

  await loadWorkbookFromDisk(currentTab);
  if (workbook.getWorksheet(newTabName)) {
    return showModalAlert({
      title: 'Tab Already Exists',
      message: `A worksheet named "${newTabName}" already exists in this workbook.`
    });
  }

  const ws = workbook.getWorksheet(currentTab);
  if (!ws) {
    return showModalAlert({
      title: 'Worksheet Not Found',
      message: `Worksheet "${currentTab}" was not found.`
    });
  }

  ws.name = newTabName;
  const saved = await saveWorkbookToDisk();
  if (saved) {
    activeWorkspaceTab = DAILY_TRACKER_WS_TAB;
    clearTransientFiltersOnNavigation({ resetScopeToCurrent: true });
    await loadWorkbookFromDisk(newTabName, {
      preserveStatus: saved === 'mirror-locked'
    });
    showToast(`Renamed tab "${currentTab}" → "${newTabName}".`, 'success');
  }
});

btnDeleteTab.addEventListener('click', async () => {
  closeToolsMenu();
  const currentTab = sheetSelect.value;
  if (!workbook || !currentTab || !DATE_TAB_REGEX.test(currentTab)) {
    return showModalAlert({
      title: 'No Daily Tab Selected',
      message: 'Select a valid daily MM-DD-YYYY tab to delete.'
    });
  }

  const rowsOnTab = allRows.filter(r => r.sheetName === currentTab);
  const confirmed = await showModalConfirm({
    title: `🗑️ Delete Daily Tab "${currentTab}"?`,
    badge: `${rowsOnTab.length} request(s)`,
    message:
      `Are you sure you want to permanently delete worksheet tab "${currentTab}"?\n\n` +
      `This tab currently contains ${rowsOnTab.length} request(s).\n` +
      `Reference tabs (template, validation lists) will not be affected.`,
    confirmText: '🗑️ Delete Tab',
    variant: 'danger'
  });
  if (!confirmed) return;

  await loadWorkbookFromDisk(currentTab);
  const ws = workbook.getWorksheet(currentTab);
  if (!ws) {
    return showModalAlert({
      title: 'Worksheet Not Found',
      message: `Worksheet "${currentTab}" was not found.`
    });
  }

  if (workbook.worksheets.length <= 1) {
    const fallbackTemplate = workbook.addWorksheet('template');
    if (!activeSchemaConfig.isStandardSchema && activeSchemaConfig.columns.length > 0) {
      applyCustomHeadersSheetFormatting(fallbackTemplate, activeSchemaConfig.columns.map(c => c.excelHeader || c.header));
    } else {
      applyStandardSheetFormatting(fallbackTemplate);
    }
  }

  if (typeof createWorkbookBackupSnapshot === 'function' && workingFileHandle) {
    await createWorkbookBackupSnapshot('pre-tab-delete', { fileName: workingFileHandle.name, silent: true });
  }

  workbook.removeWorksheet(ws.id);

  const saved = await saveWorkbookToDisk();
  if (saved) {
    activeWorkspaceTab = DAILY_TRACKER_WS_TAB;
    clearTransientFiltersOnNavigation({ resetScopeToCurrent: true });
    await loadWorkbookFromDisk(null, {
      preserveStatus: saved === 'mirror-locked'
    });
    showToast(`Deleted worksheet tab "${currentTab}".`, 'success');
  }
});

function getNextEmptyRow(worksheet) {
  const colMap = getWorksheetColumnMap(worksheet);
  let lastRow = 1;
  worksheet.eachRow({ includeEmpty: false }, (row, rowNumber) => {
    if (rowNumber === 1) return;
    if (colMap.isCustomSchema) {
      const hasCustomData =
        (Array.isArray(colMap.columns) && colMap.columns.some(c => cellText(row, c.colIndex) !== '')) ||
        (colMap.notesCol && cellText(row, colMap.notesCol) !== '') ||
        (colMap.statusCol && cellText(row, colMap.statusCol) !== '');
      if (hasCustomData && rowNumber > lastRow) lastRow = rowNumber;
      return;
    }
    const subject = cellText(row, 1);
    const ticket = cellText(row, 2);
    const master = cellText(row, 4);
    const broker = resolveBrokerFromMaster(master, cellText(row, 3));
    const bidder = cellText(row, 5);
    const action = cellText(row, 6);
    const yard = cellText(row, 7);
    const lots = cellText(row, 8);
    const status = cellText(row, colMap.statusCol);
    const notes = cellText(row, colMap.notesCol);
    let hasExtraStdData = false;
    if (activeSchemaConfig && activeSchemaConfig.isStandardSchema && Array.isArray(activeSchemaConfig.columns)) {
      const coreSet = new Set([1, 2, 3, 4, 5, 6, 7, 8, colMap.notesCol, colMap.statusCol, colMap.trackingCol]);
      hasExtraStdData = activeSchemaConfig.columns.some(c => !coreSet.has(c.colIndex) && cellText(row, c.colIndex) !== '');
    }
    const hasData = [subject, ticket, broker, master, bidder, action, yard, lots, notes, status]
      .some(val => val !== '') || hasExtraStdData;
    if (hasData && rowNumber > lastRow) lastRow = rowNumber;
  });
  return lastRow + 1;
}

function findTemplateSheet() {
  let tplWs = null;
  workbook.eachSheet((ws) => {
    if (ws.name.trim().toLowerCase() === 'template') {
      tplWs = ws;
    }
  });
  const primaryDailyWs = findPrimarySchemaHeaderWorksheet(workbook);

  // For custom schemas or when a daily tab has more columns than an outdated template sheet (e.g. Status added mid-month),
  // prefer the richest daily sheet so new tabs inherit all current columns, widths, and data validations
  if (primaryDailyWs && primaryDailyWs !== tplWs) {
    if (activeSchemaConfig && !activeSchemaConfig.isStandardSchema) {
      return primaryDailyWs;
    }
    if (tplWs) {
      const tplCols = extractDetectedRow1HeadersFromSheet(tplWs).columns.length;
      const dailyCols = extractDetectedRow1HeadersFromSheet(primaryDailyWs).columns.length;
      if (dailyCols > tplCols) {
        return primaryDailyWs;
      }
    }
  }

  if (tplWs) return tplWs;
  if (primaryDailyWs) return primaryDailyWs;
  if (dateSheets.length > 0) {
    return workbook.getWorksheet(dateSheets[0]);
  }
  return null;
}

/**
 * Orders all MM-DD-YYYY daily worksheet tabs chronologically from left to right
 * (oldest date on the left -> newest date on the right) while keeping all non-date
 * sheets (Scratch, Master Accounts, validation lists, template) to their right.
 */
function orderWorkbookSheetsChronologically(wb = workbook) {
  if (!wb) return;
  try {
    const dateTabs = [];
    const otherTabs = [];
    wb.eachSheet((ws) => {
      const raw = ws.name.trim();
      if (DATE_TAB_REGEX.test(raw)) {
        dateTabs.push(ws);
      } else {
        otherTabs.push(ws);
      }
    });

    dateTabs.sort((a, b) => parseDateTab(a.name.trim()) - parseDateTab(b.name.trim()));
    const ordered = [...dateTabs, ...otherTabs];
    ordered.forEach((ws, idx) => {
      ws.orderNo = idx + 1;
    });
  } catch (e) {
    console.warn('Could not reorder worksheet tabs chronologically:', e);
  }
}

function placeWorksheetFirstInWorkbook(wb, _targetSheet) {
  orderWorkbookSheetsChronologically(wb);
}

function placeWorksheetFirst(_targetSheet) {
  if (workbook) orderWorkbookSheetsChronologically(workbook);
}

function cloneTemplateStructure(templateSheet, newSheet) {
  if (Array.isArray(templateSheet.views) && templateSheet.views.length > 0) {
    newSheet.views = JSON.parse(JSON.stringify(templateSheet.views));
  }
  if (templateSheet.pageSetup) {
    newSheet.pageSetup = JSON.parse(JSON.stringify(templateSheet.pageSetup));
  }

  if (Array.isArray(templateSheet.columns)) {
    templateSheet.columns.forEach((col, idx) => {
      if (!col) return;
      const targetCol = newSheet.getColumn(idx + 1);
      targetCol.width = col.width || 15;
      targetCol.hidden = col.hidden || false;
      if (col.style) {
        targetCol.style = JSON.parse(JSON.stringify(col.style));
      }
    });
  }

  const headerRow = templateSheet.getRow(1);
  const newHeader = newSheet.getRow(1);
  if (headerRow.height) newHeader.height = headerRow.height;

  headerRow.eachCell({ includeEmpty: true }, (cell, colNumber) => {
    const targetCell = newHeader.getCell(colNumber);
    targetCell.value = cell.value;
    if (cell.style) {
      targetCell.style = JSON.parse(JSON.stringify(cell.style));
    }
  });
  newHeader.commit();

  // Copy ExcelJS dataValidations.model so newly created daily tabs inherit dropdown lists
  if (templateSheet.dataValidations && templateSheet.dataValidations.model && newSheet.dataValidations) {
    newSheet.dataValidations.model = expandDataValidationModelRanges(templateSheet.dataValidations.model);
  }

  const colMap = getWorksheetColumnMap(newSheet);
  if (colMap.isCustomSchema && Array.isArray(colMap.columns)) {
    colMap.columns.forEach(c => {
      newSheet.getColumn(c.colIndex).hidden = false;
      if (!cellText(newHeader, c.colIndex)) {
        newHeader.getCell(c.colIndex).value = c.excelHeader || c.header;
      }
    });
    if (colMap.trackingCol && !cellText(newHeader, colMap.trackingCol)) {
      newHeader.getCell(colMap.trackingCol).value = 'Tracking ID';
    }
    newHeader.commit();
  }
  newSheet.getColumn(colMap.trackingCol).hidden = true;
  if (colMap.emailSubjCol) {
    newSheet.getColumn(colMap.emailSubjCol).hidden = false;
  }

  // If cloning from the full 74-row Tracker Template, preserve rows 2..74 cell styles and Column C XLOOKUP formulas
  if (colMap.isTemplateLayout) {
    const maxTemplateRow = Math.max(templateSheet.rowCount || 74, 74);
    for (let r = 2; r <= maxTemplateRow; r++) {
      const srcRow = templateSheet.getRow(r);
      const dstRow = newSheet.getRow(r);
      if (srcRow.height) dstRow.height = srcRow.height;
      srcRow.eachCell({ includeEmpty: true }, (cell, colNumber) => {
        if (colNumber <= 12 && cell.style) {
          dstRow.getCell(colNumber).style = JSON.parse(JSON.stringify(cell.style));
        }
      });
      setBrokerCellWithFormula(dstRow, r, '', '', colMap);
      dstRow.commit();
    }
  }
}

function writeItemToWorksheetRow(row, rowNumber, item, colMap) {
  if (colMap && colMap.isCustomSchema) {
    const customMap = (item && item.customValues && typeof item.customValues === 'object')
      ? item.customValues
      : {};
    const cols = Array.isArray(colMap.columns) ? colMap.columns : [];
    const schemaActionCol = (activeSchemaConfig && activeSchemaConfig.actionCol) ? activeSchemaConfig.actionCol : colMap.actionCol;
    cols.forEach(col => {
      const idx = col.colIndex;
      const key = `col_${idx}`;
      const hasExplicitKey = Object.prototype.hasOwnProperty.call(customMap, key);
      let hasFallbackVal = false;
      let fallbackVal = '';

      if (idx === colMap.primaryCol && item.subject !== undefined) {
        fallbackVal = item.subject;
        hasFallbackVal = item.subject !== '';
      } else if (idx === colMap.ticketCol && item.ticket !== undefined) {
        fallbackVal = item.ticket;
        hasFallbackVal = item.ticket !== '';
      } else if (idx === colMap.secondaryCol && item.broker !== undefined) {
        fallbackVal = item.broker;
        hasFallbackVal = item.broker !== '';
      } else if (idx === schemaActionCol && item.action !== undefined) {
        fallbackVal = item.action;
        hasFallbackVal = item.action !== '';
      } else if (idx === colMap.notesCol && item.notes !== undefined) {
        fallbackVal = item.notes;
        hasFallbackVal = item.notes !== '';
      } else if (idx === colMap.statusCol && item.status !== undefined && !UUID_REGEX.test(String(item.status).trim())) {
        fallbackVal = item.status;
        hasFallbackVal = item.status !== '';
      }

      if (!hasExplicitKey && !hasFallbackVal) {
        return;
      }

      let val = hasExplicitKey ? customMap[key] : fallbackVal;
      if (!val && hasFallbackVal) {
        val = fallbackVal;
      }
      if (val && UUID_REGEX.test(String(val).trim())) {
        val = '';
      }
      if (idx === colMap.ticketCol && val) {
        val = String(val).toUpperCase();
      } else if (col.dataType && col.dataType !== 'auto' && val) {
        val = formatValueForColumnDataType(val, col.dataType);
      }
      row.getCell(idx).value = val !== undefined && val !== null ? String(val) : '';
    });
    if (colMap.notesCol && item.notes !== undefined && !Object.prototype.hasOwnProperty.call(customMap, `col_${colMap.notesCol}`)) {
      row.getCell(colMap.notesCol).value = item.notes || '';
    }
    if (colMap.statusCol && item.status !== undefined && !Object.prototype.hasOwnProperty.call(customMap, `col_${colMap.statusCol}`)) {
      const cleanSt = UUID_REGEX.test(String(item.status || '').trim()) ? getDefaultStatus() : (item.status || '');
      row.getCell(colMap.statusCol).value = cleanSt;
    }
    row.getCell(colMap.trackingCol).value = item.key;
    row.commit();
    return;
  }

  const stdSettings = (activeSchemaConfig && activeSchemaConfig.colSettings) || {};
  const fmtStdCell = (colIdx, rawVal, defaultUpper = false) => {
    const cfg = stdSettings[colIdx];
    const str = String(rawVal !== undefined && rawVal !== null ? rawVal : '');
    if (!str) return '';
    if (cfg && cfg.dataType && cfg.dataType !== 'auto') {
      return formatValueForColumnDataType(str, cfg.dataType);
    }
    if (cfg && cfg.dataType === 'auto') {
      return str;
    }
    return defaultUpper ? str.toUpperCase() : str;
  };

  const masterUpper = fmtStdCell(4, item.master, true);
  row.getCell(1).value = fmtStdCell(1, item.subject, false);
  row.getCell(2).value = fmtStdCell(2, item.ticket, true);
  setBrokerCellWithFormula(row, rowNumber, fmtStdCell(3, item.broker, false), masterUpper, colMap);
  row.getCell(4).value = masterUpper;
  row.getCell(5).value = fmtStdCell(5, item.bidder, true);
  row.getCell(6).value = fmtStdCell(6, item.action, false);
  row.getCell(7).value = fmtStdCell(7, item.yard, true);
  row.getCell(8).value = fmtStdCell(8, item.lots, false);
  row.getCell(colMap.notesCol).value = item.notes;
  row.getCell(colMap.statusCol).value = item.status;

  if (item.customValues && typeof item.customValues === 'object' && activeSchemaConfig && Array.isArray(activeSchemaConfig.columns)) {
    const coreStdSet = new Set([1, 2, 3, 4, 5, 6, 7, 8, colMap.notesCol, colMap.statusCol, colMap.trackingCol]);
    activeSchemaConfig.columns.forEach(c => {
      if (coreStdSet.has(c.colIndex)) return;
      const cKey = `col_${c.colIndex}`;
      if (!Object.prototype.hasOwnProperty.call(item.customValues, cKey)) return;
      let v = item.customValues[cKey];
      if (v && UUID_REGEX.test(String(v).trim())) v = '';
      if (c.dataType && c.dataType !== 'auto' && v) {
        v = formatValueForColumnDataType(v, c.dataType);
      }
      row.getCell(c.colIndex).value = v !== undefined && v !== null ? String(v) : '';
    });
  }

  row.getCell(colMap.trackingCol).value = item.key;
  row.commit();
}

function prepareWorkbookFormulasBeforeSave(wb) {
  if (!wb) return;
  orderWorkbookSheetsChronologically(wb);
  if (wb === workbook) {
    syncWorkbookSheetsWithActiveSchema(wb);
    if (typeof syncTrackerConfigSheetBeforeSave === 'function') {
      syncTrackerConfigSheetBeforeSave(wb);
    }
  }
  wb.eachSheet((ws) => {
    const rawName = ws.name.trim();
    const lower = rawName.toLowerCase();
    const isDailyOrTemplate =
      lower === 'template' ||
      isTemplatePlaceholderTab(rawName) ||
      DATE_TAB_REGEX.test(rawName);
    if (!isDailyOrTemplate) return;

    const colMap = getWorksheetColumnMap(ws);
    if (colMap.isCustomSchema && Array.isArray(colMap.columns)) {
      colMap.columns.forEach(c => {
        ws.getColumn(c.colIndex).hidden = false;
      });
    }
    ws.getColumn(colMap.trackingCol).hidden = true;
    if (colMap.emailSubjCol) {
      ws.getColumn(colMap.emailSubjCol).hidden = false;
    }

    if (!colMap.isTemplateLayout) return;

    const maxR = Math.max(ws.rowCount || 74, 74);
    for (let r = 2; r <= maxR; r++) {
      const row = ws.getRow(r);
      const masterVal = cellText(row, 4).toUpperCase();
      const brokerVal = cellText(row, 3);
      setBrokerCellWithFormula(row, r, brokerVal, masterVal, colMap);
    }
  });
}

async function serializeWorkbookBuffer() {
  prepareWorkbookFormulasBeforeSave(workbook);
  const rawBuffer = await workbook.xlsx.writeBuffer();
  return await repairSavedXlsxArchive(rawBuffer, originalArchiveState);
}

// --- 8. DUAL-WRITE MIRRORING, PRIMARY FAIL-SAFE CACHE & RETRY ---
function showPrimarySaveRetryUI() {
  if (btnRetryPrimarySave) {
    btnRetryPrimarySave.style.display = 'inline-block';
    btnRetryPrimarySave.textContent = '💾 Retry Primary Save';
  }
  setStatus('⚠️ Staged in Cache (Excel Locked — Close & Retry)', 'locked');
}

function clearPrimarySaveRetryUI() {
  pendingPrimarySaveState = null;
  if (btnRetryPrimarySave) {
    btnRetryPrimarySave.style.display = 'none';
  }
}

async function retryStagedPrimarySaveNow() {
  const runRetry = async () => {
    if (!workingFileHandle) return;
    if (typeof isLockedByOtherTab !== 'undefined' && isLockedByOtherTab) {
      if (typeof ensureActiveTabLockBeforeWrite === 'function') {
        await ensureActiveTabLockBeforeWrite('retry primary save');
      }
      return;
    }
    if (typeof commitActiveScratchInlineEdit === 'function') {
      commitActiveScratchInlineEdit();
    }
    if (btnRetryPrimarySave) {
      btnRetryPrimarySave.textContent = '⏳ Saving...';
    }

    let bufferToWrite = null;
    try {
      if (workbook) {
        bufferToWrite = await serializeWorkbookBuffer();
      } else if (pendingPrimarySaveState && pendingPrimarySaveState.buffer) {
        bufferToWrite = pendingPrimarySaveState.buffer;
      }
    } catch (err) {
      console.error('Failed to serialize workbook during primary retry:', err);
      showPrimarySaveRetryUI();
      return;
    }

    if (!bufferToWrite) {
      clearPrimarySaveRetryUI();
      return;
    }

    if (typeof window !== 'undefined') {
      window.__trackerDiskWriteInFlight = true;
      window.__lastTrackerWorkbookWriteAt = Date.now();
    }
    try {
      const writable = await workingFileHandle.createWritable();
      await writable.write(bufferToWrite);
      await writable.close();
      if (typeof window !== 'undefined') {
        window.__lastTrackerWorkbookWriteAt = Date.now();
      }

      const stagedKey = getStagedPrimarySaveIDBKey(workingFileHandle.name, activeProfileId);
      await deleteHandleFromIDB(stagedKey);
      clearPrimarySaveRetryUI();
      if (typeof scratchPendingEdits !== 'undefined') scratchPendingEdits.clear();
      if (typeof scratchPendingFills !== 'undefined') scratchPendingFills.clear();
      if (typeof scratchPendingColWidths !== 'undefined') scratchPendingColWidths.clear();

      const mirrorOk = await attemptMirrorWrite(bufferToWrite, false);
      await loadWorkbookFromDisk(sheetSelect ? sheetSelect.value : null, {
        skipFlushPendingScratch: true,
        skipStagedRecoveryCheck: true,
        preserveStatus: !mirrorOk
      });
      showToast(`✅ Saved "${workingFileHandle.name}" & cleared staged fail-safe cache!`, 'success');
    } catch (err) {
      console.warn('Primary file is still locked during retry:', err);
      const stagedRecord = {
        profileId: activeProfileId,
        workbookName: workingFileHandle.name,
        savedAt: Date.now(),
        buffer: bufferToWrite
      };
      pendingPrimarySaveState = stagedRecord;
      await saveHandleToIDB(getStagedPrimarySaveIDBKey(workingFileHandle.name, activeProfileId), stagedRecord);
      showPrimarySaveRetryUI();
      showToast('⚠️ Working file is still open in Desktop Excel. Close Excel and click Retry Primary Save.', 'warning');
    } finally {
      if (typeof window !== 'undefined') {
        window.__trackerDiskWriteInFlight = false;
        window.__lastTrackerWorkbookWriteAt = Date.now();
      }
    }
  };

  if (typeof saveWorkbookMutexPromise === 'undefined') {
    return runRetry();
  }
  const nextPromise = saveWorkbookMutexPromise.then(runRetry, runRetry);
  saveWorkbookMutexPromise = nextPromise.catch(() => {});
  return nextPromise;
}

if (btnRetryPrimarySave) {
  btnRetryPrimarySave.addEventListener('click', () => {
    retryStagedPrimarySaveNow();
  });
}

function clearMirrorRetryState() {
  pendingMirrorBuffer = null;
  mirrorRetryCount = 0;
  mirrorCountdownSec = 0;
  if (mirrorCountdownInterval) {
    clearInterval(mirrorCountdownInterval);
    mirrorCountdownInterval = null;
  }
  if (btnRetryMirror) {
    btnRetryMirror.style.display = 'none';
  }
}

function scheduleMirrorAutoRetry() {
  if (mirrorCountdownInterval) {
    clearInterval(mirrorCountdownInterval);
  }
  btnRetryMirror.style.display = 'inline-block';

  if (mirrorRetryCount >= MIRROR_MAX_AUTO_RETRIES) {
    btnRetryMirror.textContent = '🔄 Retry Mirror Sync';
    setStatus('⚠️ Saved Working File (Mirror locked — click Retry when free)', 'warning');
    return;
  }

  mirrorCountdownSec = MIRROR_RETRY_INTERVAL_SEC;
  btnRetryMirror.textContent = `🔄 Retry Mirror (${mirrorCountdownSec}s)`;

  mirrorCountdownInterval = setInterval(async () => {
    mirrorCountdownSec--;
    if (mirrorCountdownSec > 0) {
      btnRetryMirror.textContent = `🔄 Retry Mirror (${mirrorCountdownSec}s)`;
    } else {
      clearInterval(mirrorCountdownInterval);
      mirrorCountdownInterval = null;
      mirrorRetryCount++;
      await retryMirrorSyncNow(true);
    }
  }, 1000);
}

async function attemptMirrorWrite(buffer, isRetry = false) {
  if (!isActiveProfileMirrorEnabled()) {
    clearMirrorRetryState();
    if (workingFileHandle) {
      setStatus(`Saved: ${workingFileHandle.name} (Mirror Off)`, 'ready');
    }
    updateFilePathsBarUI();
    return true;
  }

  const targetMirrorDir = supervisorDirHandle || parentDirHandle;
  if (!targetMirrorDir || !workingFileHandle) return true;

  const mirrorFileName = workingFileHandle.name.replace(/\.xlsx$/i, '') + ' (VIEW ONLY).xlsx';
  if (typeof window !== 'undefined') {
    window.__trackerDiskWriteInFlight = true;
    window.__lastTrackerWorkbookWriteAt = Date.now();
  }
  try {
    const mirrorHandle = await targetMirrorDir.getFileHandle(mirrorFileName, { create: true });
    const mirrorWritable = await mirrorHandle.createWritable();
    await mirrorWritable.write(buffer);
    await mirrorWritable.close();
    if (typeof window !== 'undefined') {
      window.__lastTrackerWorkbookWriteAt = Date.now();
    }

    const wasRetrying = Boolean(pendingMirrorBuffer) || isRetry;
    clearMirrorRetryState();

    const mirrorLocationNote = supervisorDirHandle ? ` (Mirrored to ${supervisorDirHandle.name})` : '';
    setStatus(`Saved & Mirrored: ${workingFileHandle.name}${mirrorLocationNote}`, 'ready');
    updateFilePathsBarUI();
    if (wasRetrying) {
      showToast(`✅ Supervisor mirror "${mirrorFileName}" synced!`, 'success');
    }
    return true;
  } catch (mirrorErr) {
    console.warn(`Supervisor mirror file "${mirrorFileName}" is locked or busy:`, mirrorErr);
    pendingMirrorBuffer = buffer;
    setStatus('⚠️ Saved Working File (Mirror in use by Supervisor)', 'warning');
    scheduleMirrorAutoRetry();
    if (!isRetry) {
      showToast('⚠️ Saved Working File (Mirror in use by Supervisor — auto-retrying every 15s)', 'warning');
    }
    return false;
  } finally {
    if (typeof window !== 'undefined') {
      window.__trackerDiskWriteInFlight = false;
      window.__lastTrackerWorkbookWriteAt = Date.now();
    }
  }
}

async function retryMirrorSyncNow(isAuto = false) {
  if (!workingFileHandle || !workbook) return;
  btnRetryMirror.textContent = '⏳ Retrying Mirror...';

  let bufferToWrite = pendingMirrorBuffer;
  if (!bufferToWrite) {
    try {
      bufferToWrite = await serializeWorkbookBuffer();
    } catch (e) {
      console.error('Could not serialize buffer for mirror retry:', e);
      return;
    }
  }

  const ok = await attemptMirrorWrite(bufferToWrite, true);
  if (!ok && !isAuto) {
    showToast('⚠️ Supervisor (VIEW ONLY) file is still locked in Excel. Will keep retrying.', 'warning');
  }
}

btnRetryMirror.addEventListener('click', () => {
  mirrorRetryCount = 0; // Reset auto-retry counter on manual click
  retryMirrorSyncNow(false);
});

async function saveWorkbookToDiskInternal({ silentLockAlert = false } = {}) {
  if (!workingFileHandle) return false;

  if (typeof isLockedByOtherTab !== 'undefined' && isLockedByOtherTab) {
    if (typeof ensureActiveTabLockBeforeWrite === 'function') {
      await ensureActiveTabLockBeforeWrite('save changes');
    }
    return false;
  }

  // External Disk Modification Guard: detect if another tab or Desktop Excel updated the file after this tab loaded it
  try {
    const diskFileBeforeWrite = await workingFileHandle.getFile();
    if (
      typeof lastLoadedDiskModifiedMs === 'number' &&
      lastLoadedDiskModifiedMs > 0 &&
      diskFileBeforeWrite.lastModified > lastLoadedDiskModifiedMs + 1000
    ) {
      const diskTimeStr = new Date(diskFileBeforeWrite.lastModified).toLocaleTimeString();
      const loadedTimeStr = new Date(lastLoadedDiskModifiedMs).toLocaleTimeString();
      const reloadInstead = await showModalConfirm({
        title: '⚠️ Workbook Modified Externally on Disk',
        badge: workingFileHandle.name,
        message:
          `"${workingFileHandle.name}" was updated on disk (at ${diskTimeStr}) after this tab loaded it (at ${loadedTimeStr}) — possibly from another TrackerUI tab or Desktop Excel.\n\n` +
          `Reload the latest disk version safely (recommended), or overwrite disk with this tab's changes?`,
        confirmText: '🔄 Reload Latest from Disk (Safe)',
        cancelText: '⚠️ Overwrite Disk File',
        variant: 'danger'
      });
      if (reloadInstead) {
        if (typeof scratchPendingEdits !== 'undefined') scratchPendingEdits.clear();
        if (typeof scratchPendingFills !== 'undefined') scratchPendingFills.clear();
        if (typeof scratchPendingColWidths !== 'undefined') scratchPendingColWidths.clear();
        await loadWorkbookFromDisk(sheetSelect ? sheetSelect.value : null, {
          skipFlushPendingScratch: true,
          skipStagedRecoveryCheck: true
        });
        showToast('Reloaded latest workbook from disk without overwriting external edits.', 'info');
        return false;
      }
    }
  } catch (statErr) {
    console.warn('Could not verify disk modification timestamp before write:', statErr);
  }

  setStatus('Saving to Excel...', '');
  let buffer;
  try {
    buffer = await serializeWorkbookBuffer();
  } catch (err) {
    console.error('Failed to serialize workbook buffer:', err);
    setStatus('Serialization Error', 'locked');
    await showModalAlert({
      title: 'Excel Serialization Error',
      message: 'Failed to generate Excel buffer: ' + err.message,
      variant: 'danger'
    });
    return false;
  }

  // 1. Primary Working File Write (with Pre-Version-Upgrade Backup Guard & IndexedDB Fail-Safe Staging)
  if (typeof maybeCapturePreVersionUpgradeBackup === 'function') {
    await maybeCapturePreVersionUpgradeBackup(workingFileHandle);
  }
  if (typeof window !== 'undefined') {
    window.__trackerDiskWriteInFlight = true;
    window.__lastTrackerWorkbookWriteAt = Date.now();
  }
  try {
    const writable = await workingFileHandle.createWritable();
    await writable.write(buffer);
    await writable.close();
    if (typeof window !== 'undefined') {
      window.__lastTrackerWorkbookWriteAt = Date.now();
    }

    if (typeof markWorkbookRecordedVersion === 'function') {
      markWorkbookRecordedVersion(workingFileHandle.name, APP_VERSION);
    }
    if (typeof ensureDailyWorkbookBackup === 'function') {
      ensureDailyWorkbookBackup({ fileName: workingFileHandle.name, sourceBuffer: buffer }).catch(() => {});
    }

    try {
      const postSaveFile = await workingFileHandle.getFile();
      if (typeof lastLoadedDiskModifiedMs !== 'undefined') {
        lastLoadedDiskModifiedMs = postSaveFile.lastModified || Date.now();
      }
    } catch (_) {
      if (typeof lastLoadedDiskModifiedMs !== 'undefined') {
        lastLoadedDiskModifiedMs = Date.now();
      }
    }

    if (typeof broadcastInstanceMessage === 'function') {
      broadcastInstanceMessage({
        type: 'WORKBOOK_SAVED',
        fileName: workingFileHandle.name,
        lastModified: typeof lastLoadedDiskModifiedMs !== 'undefined' ? lastLoadedDiskModifiedMs : Date.now()
      });
    }

    const stagedKey = getStagedPrimarySaveIDBKey(workingFileHandle.name, activeProfileId);
    await deleteHandleFromIDB(stagedKey);
    clearPrimarySaveRetryUI();
  } catch (err) {
    console.error('Primary file write error:', err);
    const wasAlreadyStaged = Boolean(
      pendingPrimarySaveState &&
      pendingPrimarySaveState.workbookName === workingFileHandle.name
    );
    const stagedRecord = {
      profileId: activeProfileId,
      workbookName: workingFileHandle.name,
      savedAt: Date.now(),
      buffer
    };
    pendingPrimarySaveState = stagedRecord;
    await saveHandleToIDB(getStagedPrimarySaveIDBKey(workingFileHandle.name, activeProfileId), stagedRecord);
    showPrimarySaveRetryUI();

    if (silentLockAlert || wasAlreadyStaged) {
      if (!wasAlreadyStaged) {
        showToast(
          `🔒 "${workingFileHandle.name}" is open in Excel — edits safely staged in fail-safe cache. Close Excel & click Retry Primary Save.`,
          'warning'
        );
      }
      return 'staged-primary';
    }

    await showModalAlert({
      title: '🔒 File Locked in Excel — Edits Safely Staged!',
      badge: workingFileHandle.name,
      message:
        `The working workbook ("${workingFileHandle.name}") is currently open and locked in Desktop Excel.\n\n` +
        `✅ No work was lost: your changes are kept in memory and safely staged in TrackerUI's local fail-safe cache.\n` +
        `Close the file in Desktop Excel and click "💾 Retry Primary Save" in the bottom status bar.`,
      variant: 'danger'
    });
    return false;
  } finally {
    if (typeof window !== 'undefined') {
      window.__trackerDiskWriteInFlight = false;
      window.__lastTrackerWorkbookWriteAt = Date.now();
    }
  }

  // 2. Lock-Free JSON Mirror (_ViewOnly_JSON/) + State Snapshot (_State/) + Legacy (VIEW ONLY).xlsx Mirror
  if (typeof writeJsonViewOnlyMirror === 'function' && isActiveProfileJsonMirrorEnabled()) {
    writeJsonViewOnlyMirror().catch((jErr) => {
      console.warn('Could not write _ViewOnly_JSON mirror:', jErr);
    });
  }
  if (typeof scheduleAgentPrivateStateSnapshot === 'function') {
    scheduleAgentPrivateStateSnapshot();
  }
  if (typeof window !== 'undefined') {
    window.__trackerDiskWriteInFlight = true;
    window.__lastTrackerWorkbookWriteAt = Date.now();
  }
  try {
    const mirrorOk = await attemptMirrorWrite(buffer, false);
    return mirrorOk ? true : 'mirror-locked';
  } finally {
    if (typeof window !== 'undefined') {
      window.__trackerDiskWriteInFlight = false;
      window.__lastTrackerWorkbookWriteAt = Date.now();
    }
  }
}

function saveWorkbookToDisk(options = {}) {
  const run = async () => await saveWorkbookToDiskInternal(options);
  if (typeof saveWorkbookMutexPromise === 'undefined') {
    return run();
  }
  const nextPromise = saveWorkbookMutexPromise.then(run, run);
  saveWorkbookMutexPromise = nextPromise.catch(() => false);
  return nextPromise;
}
