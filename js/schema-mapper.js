// ============================================================================
// schema-mapper.js — Standard & Custom Department Schema Discovery, Reference
//                    Sheet Parsing (Master Accounts, Yard List, Validation),
//                    Bidirectional Auto-Fill & #schemaMapperModal UI
// ============================================================================

let validationSheetMeta = null;

function getMasterAccountsWorksheet(wb = workbook) {
  if (!wb || typeof wb.eachSheet !== 'function') return null;
  let found = null;
  wb.eachSheet((ws) => {
    const lower = String(ws.name || '').trim().toLowerCase();
    if (lower === 'master accounts' || lower === 'master account') {
      found = ws;
    }
  });
  return found;
}

function getYardListWorksheet(wb = workbook) {
  if (!wb || typeof wb.eachSheet !== 'function') return null;
  let found = null;
  wb.eachSheet((ws) => {
    const lower = String(ws.name || '').trim().toLowerCase();
    if (
      lower === 'yard list' ||
      lower === 'yard lists' ||
      lower === 'yards' ||
      lower === 'yard locations'
    ) {
      found = ws;
    }
  });
  return found;
}

function getMockMasterAccountsList() {
  if (typeof window !== 'undefined' && Array.isArray(window.MOCK_MASTER_ACCOUNTS)) {
    return window.MOCK_MASTER_ACCOUNTS.map(item => ({
      broker: String(item.broker || '').trim(),
      master: String(item.master || '').trim().toUpperCase()
    })).filter(m => m.broker || m.master);
  }
  return [];
}

function getMockYardList() {
  if (typeof window !== 'undefined' && Array.isArray(window.MOCK_YARD_LIST)) {
    return window.MOCK_YARD_LIST.map(item => {
      const value = String(item.value || item.yard || '').trim().toUpperCase();
      const name = String(item.name || '').trim();
      const label = value && name ? `${value} — ${name}` : (value || name);
      return { value: value || name, name, label };
    }).filter(y => y.value);
  }
  return [];
}

function updateDevMockAccountsUI() {
  if (chkDevMockAccounts) {
    chkDevMockAccounts.checked = Boolean(useDevMockAccounts);
  }
  if (devMockStateBadge) {
    devMockStateBadge.style.display = useDevMockAccounts ? 'inline-block' : 'none';
    devMockStateBadge.textContent = isLocalhostDevEnvironment() ? 'LOCALHOST MOCK' : 'DEV MOCK';
  }
}

function getWorkbookSeriesKey(fileName) {
  return String(fileName || '')
    .replace(/\.xlsx$/i, '')
    .replace(/\s*\(view only\)\s*$/i, '')
    .replace(/[\s\-_]+(january|february|march|april|may|june|july|august|september|october|november|december|jan|feb|mar|apr|jun|jul|aug|sep|sept|oct|nov|dec)[\s\-_]+20\d{2}\b/ig, '')
    .replace(/(?:^|[\s\-_]+)20\d{2}[\s\-_]+(?:0?[1-9]|1[0-2])(?=$|[\s\-_])/g, '')
    .replace(/(?:^|[\s\-_]+)(?:0?[1-9]|1[0-2])[\s\-_]+20\d{2}(?=$|[\s\-_])/g, '')
    .trim()
    .toLowerCase();
}

function getSavedSchemaOverrideForWorkbook(fileName, profileId = activeProfileId) {
  if (!fileName || !schemaOverridesStore) return null;
  const exactKey = `${profileId}::file::${String(fileName).trim().toLowerCase()}`;
  if (schemaOverridesStore[exactKey]) return schemaOverridesStore[exactKey];
  const series = getWorkbookSeriesKey(fileName);
  if (series) {
    const seriesKey = `${profileId}::series::${series}`;
    if (schemaOverridesStore[seriesKey]) return schemaOverridesStore[seriesKey];
  }
  return null;
}

function saveSchemaOverrideForWorkbook(fileName, overrideObj, profileId = activeProfileId) {
  if (!fileName) return;
  const exactKey = `${profileId}::file::${String(fileName).trim().toLowerCase()}`;
  const series = getWorkbookSeriesKey(fileName);
  const seriesKey = series ? `${profileId}::series::${series}` : null;

  if (!overrideObj) {
    delete schemaOverridesStore[exactKey];
    if (seriesKey) delete schemaOverridesStore[seriesKey];
  } else {
    schemaOverridesStore[exactKey] = overrideObj;
    if (seriesKey) schemaOverridesStore[seriesKey] = overrideObj;
  }
  try {
    localStorage.setItem(SCHEMA_OVERRIDES_STORAGE_KEY, JSON.stringify(schemaOverridesStore));
  } catch (e) {
    console.warn('Could not persist schema overrides:', e);
  }
}

function extractDetectedRow1HeadersFromSheet(ws) {
  if (!ws) return { columns: [], existingTrackingCol: null, maxCol: 0 };
  const row1 = ws.getRow(1);
  const scanLimit = Math.min(Math.max(row1.cellCount || 0, ws.columnCount || 0, 20), 100);
  const maxScanDataRows = Math.min(ws.rowCount || 1, 25);
  let maxNonEmptyCol = 0;
  for (let c = 1; c <= scanLimit; c++) {
    if (cellText(row1, c) !== '') {
      maxNonEmptyCol = c;
      continue;
    }
    for (let r = 2; r <= maxScanDataRows; r++) {
      const val = cellText(ws.getRow(r), c);
      if (val !== '' && !UUID_REGEX.test(val)) {
        maxNonEmptyCol = c;
        break;
      }
    }
  }
  if (maxNonEmptyCol === 0) {
    return { columns: [], existingTrackingCol: null, maxCol: 0 };
  }

  const maxRowScan = Math.min(ws.rowCount || 1, 18);
  const colHasShiftedUuidNextToIt = (colIdx) => {
    let nextHasUuid = false;
    let curHasNonUuid = false;
    for (let r = 2; r <= maxRowScan; r++) {
      const row = ws.getRow(r);
      const curVal = cellText(row, colIdx);
      const nextVal = cellText(row, colIdx + 1);
      if (nextVal && UUID_REGEX.test(nextVal)) nextHasUuid = true;
      if (curVal && !UUID_REGEX.test(curVal)) curHasNonUuid = true;
    }
    return nextHasUuid && curHasNonUuid;
  };

  let existingTrackingCol = null;
  const rawCols = [];
  for (let c = 1; c <= maxNonEmptyCol; c++) {
    const header = cellText(row1, c);
    const lower = header.toLowerCase();
    if (/^(tracking\s*id|tracking_id|uuid|guid|row\s*guid)$/i.test(lower)) {
      // Handle mid-month Status column added where Tracking ID used to be (while UUIDs moved to c + 1)
      if (c === maxNonEmptyCol && colHasShiftedUuidNextToIt(c)) {
        existingTrackingCol = c + 1;
        const colLetter = colNumberToExcelLetters(c);
        const inferredLabel = 'Status';
        const dropdownOpts = findValidationOptionsForHeader(inferredLabel);
        rawCols.push({
          colIndex: c,
          fieldKey: `col_${c}`,
          colLetter,
          excelHeader: inferredLabel,
          header: inferredLabel,
          dropdownOptions: dropdownOpts
        });
      } else {
        existingTrackingCol = c;
      }
      continue;
    }
    const colLetter = colNumberToExcelLetters(c);
    const label = header || `Column ${colLetter}`;
    const dropdownOpts = findValidationOptionsForHeader(label);
    rawCols.push({
      colIndex: c,
      fieldKey: `col_${c}`,
      colLetter,
      excelHeader: label,
      header: label,
      dropdownOptions: dropdownOpts
    });
  }

  return {
    columns: rawCols,
    existingTrackingCol,
    maxCol: maxNonEmptyCol
  };
}

function findValidationOptionsForHeader(headerLabel) {
  if (!headerLabel || !validationListsByHeader || validationListsByHeader.size === 0) return [];
  const norm = String(headerLabel).replace(/\s+/g, ' ').trim().toLowerCase();
  if (!norm) return [];
  if (validationListsByHeader.has(norm)) {
    return (validationListsByHeader.get(norm) || []).filter(v => !UUID_REGEX.test(String(v).trim()));
  }
  const stripHeaderQualifiers = (s) =>
    String(s || '')
      .replace(/\b(requested|request|department|dept|options?|lists?|values?|choices?|types?)\b/g, ' ')
      .replace(/s\b/g, '')
      .replace(/\s+/g, ' ')
      .trim();
  const normCore = stripHeaderQualifiers(norm);

  // Singular/plural, prefix & core-keyword match (e.g. "Request Status" <-> "Status Options", "Department Action" <-> "Requested Actions")
  for (const [vHeader, opts] of validationListsByHeader.entries()) {
    const vCore = stripHeaderQualifiers(vHeader);
    if (
      vHeader === `${norm}s` ||
      `${vHeader}s` === norm ||
      (norm.length >= 4 && vHeader.startsWith(norm)) ||
      (vHeader.length >= 4 && norm.startsWith(vHeader)) ||
      (normCore.length >= 3 && vCore.length >= 3 && normCore === vCore)
    ) {
      return (opts || []).filter(v => !UUID_REGEX.test(String(v).trim()));
    }
  }
  return [];
}

function excelLettersToColNumber(letters) {
  const clean = String(letters || '').trim().toUpperCase();
  if (!clean) return 0;
  let num = 0;
  for (let i = 0; i < clean.length; i++) {
    const code = clean.charCodeAt(i);
    if (code < 65 || code > 90) return 0;
    num = num * 26 + (code - 64);
  }
  return num;
}

function resolveFormulaListValuesFromWorkbook(wb, rawFormula) {
  if (!wb || !rawFormula) return [];
  const formula = String(rawFormula).trim().replace(/^=/, '').trim();
  if (!formula) return [];

  // 1. Inline quoted list: "Pending,In Progress,Complete"
  if (formula.startsWith('"') && formula.endsWith('"') && formula.length >= 2) {
    return formula
      .slice(1, -1)
      .split(',')
      .map(s => s.trim())
      .filter(s => s && !UUID_REGEX.test(s));
  }

  // 2. Worksheet range reference: 'Validation List'!$A$2:$A$50 or validation lists!$B$2:$B$20
  const rangeMatch = formula.match(/^(?:'([^']+)'|([^!]+))!\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?$/);
  if (!rangeMatch) return [];

  const targetSheetName = (rangeMatch[1] || rangeMatch[2] || '').replace(/''/g, "'").trim().toLowerCase();
  const colStart = excelLettersToColNumber(rangeMatch[3]);
  const rowStart = Math.max(1, parseInt(rangeMatch[4] || '2', 10) || 2);
  const rowEnd = Math.min(500, Math.max(rowStart, parseInt(rangeMatch[6] || String(rowStart + 100), 10) || (rowStart + 100)));
  if (!colStart) return [];

  let refSheet = null;
  wb.eachSheet((ws) => {
    if (ws.name.trim().toLowerCase() === targetSheetName) {
      refSheet = ws;
    }
  });
  if (!refSheet) return [];

  const values = [];
  const seen = new Set();
  const maxScan = Math.min(Math.max(refSheet.rowCount || 0, rowEnd), 500);
  for (let r = rowStart; r <= maxScan; r++) {
    const val = cellText(refSheet.getRow(r), colStart);
    if (!val || UUID_REGEX.test(val)) continue;
    // Skip Row 1 if the range was $A$1:$A$50 and Row 1 is a column header like "Status Options"
    if (r === 1 && /\b(options?|list|actions?|status(?:es)?)\b/i.test(val) && !KNOWN_STATUS_VALUES.has(val.toLowerCase())) {
      continue;
    }
    const key = val.toLowerCase();
    if (!seen.has(key)) {
      seen.add(key);
      values.push(val);
    }
  }
  return values;
}

function extractDataValidationOptionsByCol(wb, archiveState) {
  const byCol = new Map();
  if (!wb) return byCol;

  const recordOptions = (colNum, opts) => {
    if (!colNum || !Array.isArray(opts) || opts.length === 0) return;
    const existing = byCol.get(colNum) || [];
    if (opts.length > existing.length) {
      byCol.set(colNum, opts);
    }
  };

  // 1. Inspect ExcelJS in-memory worksheet dataValidations.model across sheets
  wb.eachSheet((ws) => {
    const raw = ws.name.trim();
    const isDailyOrTpl =
      raw.toLowerCase() === 'template' ||
      isTemplatePlaceholderTab(raw) ||
      DATE_TAB_REGEX.test(raw);
    if (!isDailyOrTpl) return;
    const model = ws.dataValidations && ws.dataValidations.model;
    if (!model || typeof model !== 'object') return;
    Object.entries(model).forEach(([addr, rule]) => {
      if (!rule || rule.type !== 'list' || !Array.isArray(rule.formulae) || !rule.formulae[0]) return;
      const colMatch = String(addr).match(/^\$?([A-Za-z]{1,3})\$?\d+/);
      if (!colMatch) return;
      const colNum = excelLettersToColNumber(colMatch[1]);
      const opts = resolveFormulaListValuesFromWorkbook(wb, rule.formulae[0]);
      recordOptions(colNum, opts);
    });
  });

  // 2. Inspect captured OpenXML <extLst> (<x14:dataValidations>) and <dataValidations>
  const extXml = archiveState && archiveState.capturedExtLstXml ? archiveState.capturedExtLstXml : '';
  if (extXml) {
    const x14Blocks = extXml.match(/<x14:dataValidation\b[\s\S]*?<\/x14:dataValidation>/g) || [];
    x14Blocks.forEach(block => {
      if (!/\btype="list"/i.test(block)) return;
      const fMatch = block.match(/<x14:formula1>\s*<xm:f>([\s\S]*?)<\/xm:f>\s*<\/x14:formula1>/);
      const sqMatch = block.match(/<xm:sqref>([^<]+)<\/xm:sqref>/);
      if (!fMatch || !sqMatch) return;
      const opts = resolveFormulaListValuesFromWorkbook(wb, fMatch[1]);
      if (opts.length === 0) return;
      String(sqMatch[1]).trim().split(/\s+/).forEach(tok => {
        const colMatch = tok.match(/^\$?([A-Za-z]{1,3})\$?\d+/);
        if (colMatch) recordOptions(excelLettersToColNumber(colMatch[1]), opts);
      });
    });
  }

  const stdXml = archiveState && archiveState.capturedStdDataValidationsXml ? archiveState.capturedStdDataValidationsXml : '';
  if (stdXml) {
    const dvBlocks = stdXml.match(/<dataValidation\b[\s\S]*?<\/dataValidation>/g) || [];
    dvBlocks.forEach(block => {
      if (!/\btype="list"/i.test(block)) return;
      const sqMatch = block.match(/\bsqref="([^"]+)"/i);
      const fMatch = block.match(/<formula1>([\s\S]*?)<\/formula1>/i);
      if (!sqMatch || !fMatch) return;
      const rawFormula = fMatch[1].replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
      const opts = resolveFormulaListValuesFromWorkbook(wb, rawFormula);
      if (opts.length === 0) return;
      String(sqMatch[1]).trim().split(/\s+/).forEach(tok => {
        const colMatch = tok.match(/^\$?([A-Za-z]{1,3})\$?\d+/);
        if (colMatch) recordOptions(excelLettersToColNumber(colMatch[1]), opts);
      });
    });
  }

  return byCol;
}

function isBrokerStandardHeaderRow(ws) {
  if (!ws) return true;
  const row1 = ws.getRow(1);
  let anyHeader = false;
  for (let c = 1; c <= 12; c++) {
    if (cellText(row1, c) !== '') {
      anyHeader = true;
      break;
    }
  }
  if (!anyHeader) return true;

  let maxCol = 0;
  for (let c = 1; c <= 40; c++) {
    if (cellText(row1, c) !== '') maxCol = c;
  }
  if (maxCol > 12) return false;

  const h1 = cellText(row1, 1).toLowerCase();
  const h2 = cellText(row1, 2).toLowerCase();
  const h3 = cellText(row1, 3).toLowerCase();
  const h4 = cellText(row1, 4).toLowerCase();
  const h5 = cellText(row1, 5).toLowerCase();
  const h6 = cellText(row1, 6).toLowerCase();
  const h7 = cellText(row1, 7).toLowerCase();
  const h8 = cellText(row1, 8).toLowerCase();

  const standardMatches = [
    h2.includes('ticket'),
    h3.includes('broker') || h3.includes('account'),
    h4.includes('master'),
    h5.includes('bidder'),
    h6.includes('action'),
    h7.includes('yard'),
    h8.includes('lot')
  ].filter(Boolean).length;

  return h1.includes('subject') && standardMatches >= 2;
}

function findPrimarySchemaHeaderWorksheet(wb) {
  if (!wb) return null;
  let tplWs = null;
  let placeholderWs = null;
  const dateTabList = [];
  let firstCustomWs = null;

  wb.eachSheet((ws) => {
    const raw = ws.name.trim();
    const lower = raw.toLowerCase();
    if (lower === 'template') tplWs = ws;
    else if (isTemplatePlaceholderTab(raw)) placeholderWs = ws;
    else if (DATE_TAB_REGEX.test(raw)) dateTabList.push(ws);
    else if (!isProtectedReferenceSheetName(raw) && !firstCustomWs) firstCustomWs = ws;
  });

  if (dateTabList.length > 0) {
    // Sort newest first, then pick the sheet with the most visible non-tracking columns
    // so mid-month added columns (e.g. Status in Col J) are never lost to an older or template-cloned tab
    dateTabList.sort((a, b) => parseDateTab(b.name.trim()) - parseDateTab(a.name.trim()));
    let bestDaily = null;
    let bestColCount = 0;
    for (const ws of dateTabList) {
      const det = extractDetectedRow1HeadersFromSheet(ws);
      if (det.columns.length > bestColCount) {
        bestColCount = det.columns.length;
        bestDaily = ws;
      }
    }
    if (bestDaily) return bestDaily;
  }
  if (placeholderWs) return placeholderWs;
  if (tplWs) return tplWs;
  return firstCustomWs;
}

function inferDefaultCopyableForCustomColumn(col, roles = {}) {
  if (!col) return false;
  const idx = col.colIndex;
  const header = String(col.header || '').trim();
  const {
    statusCol = null,
    notesCol = null,
    trackingCol = null,
    ticketCol = null,
    secondaryCol = null,
    primaryCol = null
  } = roles;
  if (idx === statusCol || idx === notesCol || idx === trackingCol) return false;
  if (/\b(request\s*type|requested\s*action|action\s*type|status|state|stage|disposition|uuid|tracking\s*id|guid|notes?|comments?|remarks?|updates?|timeline|action\s*taken)\b/i.test(header)) {
    return false;
  }
  if (idx === ticketCol || idx === secondaryCol || idx === primaryCol) {
    return true;
  }
  return /\b(subject|ticket|case|incident|ref|master|account|member|bidder|buyer|dealer|yard|lot|vin|invoice|po|check|wire|phone|email|id|#)\b/i.test(header);
}

function inferDefaultDataTypeForColumn(col, roles = {}, isStandard = false) {
  if (!col) return 'auto';
  const idx = col.colIndex;
  const header = String(col.header || '').trim();
  if (isStandard) {
    if (idx === 2 || idx === 4 || idx === 5 || idx === 7) return 'uppercase';
    if (idx === (roles.notesCol || 9)) return 'notes';
    return 'auto';
  }
  if (idx === roles.notesCol) return 'notes';
  if (idx === roles.ticketCol) return 'uppercase';
  if (idx === roles.statusCol || idx === roles.primaryCol) return 'auto';
  if (/\b(notes?|comments?|remarks?|action\s*taken|description)\b/i.test(header)) return 'notes';
  if (/\b(date|due|created|submitted|received|sent|timestamp)\b/i.test(header)) return 'date';
  if (/\b(amount|price|cost|fee|total|balance|payment|charge|usd|\$)\b/i.test(header)) return 'currency';
  if (/\b(qty|quantity|count|days|age|miles|mileage|year)\b/i.test(header)) return 'number';
  if (/\b(ticket|master|bidder|yard|vin|state|code|po\s*#?|check\s*#?|wire\s*#?)\b/i.test(header)) return 'uppercase';
  return 'auto';
}

function inferDefaultValidationSourceForColumn(col, roles = {}, isStandard = false) {
  if (!col) return 'auto';
  const idx = col.colIndex;
  const header = String(col.header || '').trim();
  if (isStandard) {
    if (idx === 3) return 'broker_list';
    if (idx === 6) return 'action_list';
    if (idx === 7) return 'yard_list';
    if (idx === (roles.statusCol || 10)) return 'status_list';
    return 'none';
  }
  if (idx === roles.statusCol) return 'status_list';
  if (idx === roles.notesCol) return 'none';
  if (/\b(yard|yards|yard\s*#|yard\s*name|branch)\b/i.test(header)) return 'yard_list';
  if (/\b(broker\s*name|broker)\b/i.test(header)) return 'broker_list';
  if (/\b(requested\s*action|action\s*type|department\s*action)\b/i.test(header)) return 'action_list';
  return 'auto';
}

function resolveDropdownOptionsForSource(sourceKey, col, customListStr = '', dvOptsByCol = null) {
  const src = String(sourceKey || 'auto').trim();
  if (src === 'none') return [];
  if (src === 'custom') {
    return String(customListStr || '')
      .split(',')
      .map(s => s.replace(/\s+/g, ' ').trim())
      .filter(s => s && !UUID_REGEX.test(s));
  }
  if (src === 'yard_list') {
    return (Array.isArray(validationYards) ? validationYards : []).map(y => y.value);
  }
  if (src === 'broker_list') {
    const seen = new Set();
    const out = [];
    (Array.isArray(masterAccountsMap) ? masterAccountsMap : []).forEach(m => {
      const b = String((m && m.broker) || '').trim();
      if (b && !seen.has(b.toLowerCase())) {
        seen.add(b.toLowerCase());
        out.push(b);
      }
    });
    return out;
  }
  if (src === 'action_list') {
    return (validationActions.length > 0 ? validationActions : DEFAULT_ACTIONS)
      .filter(s => s && !UUID_REGEX.test(String(s).trim()));
  }
  if (src === 'status_list') {
    const base = validationStatuses.length > 0 ? validationStatuses : DEFAULT_STATUSES;
    return (typeof mergeRequiredOperationalStatuses === 'function' ? mergeRequiredOperationalStatuses(base) : base)
      .filter(s => s && !UUID_REGEX.test(String(s).trim()));
  }
  if (src.startsWith('hdr::')) {
    const hdrKey = src.slice(5).trim().toLowerCase();
    if (validationListsByHeader && validationListsByHeader.has(hdrKey)) {
      return (validationListsByHeader.get(hdrKey) || []).filter(s => s && !UUID_REGEX.test(String(s).trim()));
    }
    return [];
  }
  // 'auto': check header match in validationListsByHeader, then Yard header match, then worksheet dataValidations
  if (col) {
    const headerOpts = findValidationOptionsForHeader(col.header);
    if (headerOpts.length > 0) return headerOpts;
    if (/\b(yard|yards|yard\s*#|yard\s*name)\b/i.test(String(col.header || '')) && Array.isArray(validationYards) && validationYards.length > 0) {
      return validationYards.map(y => y.value);
    }
    if (dvOptsByCol && dvOptsByCol.has(col.colIndex)) {
      return dvOptsByCol.get(col.colIndex);
    }
    if (Array.isArray(col.dropdownOptions) && col.dropdownOptions.length > 0) {
      return col.dropdownOptions;
    }
  }
  return [];
}

function formatValueForColumnDataType(rawVal, dataType) {
  const str = String(rawVal !== undefined && rawVal !== null ? rawVal : '').trim();
  if (!str) return '';
  if (dataType === 'uppercase') {
    return str.toUpperCase();
  }
  if (dataType === 'currency') {
    const cleaned = str.replace(/[$,\s]/g, '');
    const num = Number(cleaned);
    if (cleaned !== '' && Number.isFinite(num)) {
      return `$${num.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
    }
    return str;
  }
  if (dataType === 'number') {
    const cleaned = str.replace(/,/g, '');
    const num = Number(cleaned);
    if (cleaned !== '' && Number.isFinite(num)) {
      return String(num);
    }
    return str;
  }
  return str;
}

function normalizeColSettingEntry(rawCfg, colObj, defaults = {}) {
  const cfg = (rawCfg && typeof rawCfg === 'object') ? rawCfg : {};
  const excelHdr = String((colObj && (colObj.excelHeader || colObj.header)) || '').trim();
  const rawLabel = typeof cfg.label === 'string' ? cfg.label.replace(/\s+/g, ' ').trim() : '';
  const label = (rawLabel && rawLabel !== excelHdr) ? rawLabel : '';
  const showInTable = typeof cfg.showInTable === 'boolean'
    ? cfg.showInTable
    : (defaults.showInTable !== undefined ? Boolean(defaults.showInTable) : true);
  const showInEditor = typeof cfg.showInEditor === 'boolean'
    ? cfg.showInEditor
    : (defaults.showInEditor !== undefined ? Boolean(defaults.showInEditor) : true);
  const dataType = ['auto', 'uppercase', 'number', 'currency', 'date', 'notes'].includes(cfg.dataType)
    ? cfg.dataType
    : (defaults.dataType || 'auto');
  const validationSource = (typeof cfg.validationSource === 'string' && cfg.validationSource.trim())
    ? cfg.validationSource.trim()
    : (defaults.validationSource || 'auto');
  const customList = typeof cfg.customList === 'string' ? cfg.customList : '';
  const controlMode = ['datalist', 'select'].includes(cfg.controlMode)
    ? cfg.controlMode
    : (defaults.controlMode || 'datalist');
  return {
    label,
    showInTable,
    showInEditor,
    dataType,
    validationSource,
    customList,
    controlMode
  };
}

function resolveWorkbookSchemaConfig(wb = workbook, fileName = '') {
  const refWs = findPrimarySchemaHeaderWorksheet(wb);
  const detected = extractDetectedRow1HeadersFromSheet(refWs);
  const autoIsStandard = isBrokerStandardHeaderRow(refWs);
  const savedOverride = getSavedSchemaOverrideForWorkbook(fileName, activeProfileId);
  const mode = (savedOverride && ['auto', 'custom', 'standard'].includes(savedOverride.mode))
    ? savedOverride.mode
    : 'auto';

  let useStandard = mode === 'standard'
    ? true
    : (mode === 'custom' ? false : autoIsStandard);

  // Cannot use custom mode if Row 1 / data has zero columns at all
  if (!useStandard && detected.columns.length === 0) {
    useStandard = true;
  }

  const savedColSettings = (savedOverride && savedOverride.colSettings && typeof savedOverride.colSettings === 'object')
    ? savedOverride.colSettings
    : {};
  const dvOptsByCol = extractDataValidationOptionsByCol(wb, originalArchiveState);

  if (useStandard) {
    const stdMap = refWs ? getStandardWorksheetColumnMapOnly(refWs) : {
      isTemplateLayout: false,
      statusCol: 10,
      notesCol: 9,
      emailSubjCol: null,
      trackingCol: 11
    };
    const stdDefaultCols = STANDARD_HEADERS.slice(0, 10).map((h, i) => ({
      colIndex: i + 1,
      fieldKey: `col_${i + 1}`,
      colLetter: colNumberToExcelLetters(i + 1),
      excelHeader: h,
      header: h,
      dropdownOptions: []
    }));
    const detNonTracking = detected.columns.filter(c => c.colIndex !== stdMap.trackingCol);
    const stdColByIdx = new Map();
    detNonTracking.forEach(c => {
      stdColByIdx.set(c.colIndex, {
        ...c,
        excelHeader: c.excelHeader || c.header
      });
    });
    if (stdColByIdx.size === 0) {
      stdDefaultCols.forEach(c => stdColByIdx.set(c.colIndex, c));
    } else {
      stdDefaultCols.forEach(dc => {
        if (!stdColByIdx.has(dc.colIndex)) {
          stdColByIdx.set(dc.colIndex, dc);
        }
      });
    }
    const stdCols = Array.from(stdColByIdx.values()).sort((a, b) => a.colIndex - b.colIndex);
    const stdRoles = {
      primaryCol: 1,
      ticketCol: 2,
      secondaryCol: 3,
      actionCol: 6,
      statusCol: stdMap.statusCol,
      notesCol: stdMap.notesCol,
      trackingCol: stdMap.trackingCol
    };
    const hasExplicitStdCopyCols = Boolean(savedOverride && Array.isArray(savedOverride.copyCols));
    const stdCopyCols = hasExplicitStdCopyCols
      ? Array.from(new Set(
          savedOverride.copyCols
            .map(Number)
            .filter(n => n >= 1 && n !== stdMap.statusCol && n !== stdMap.notesCol && n !== stdMap.trackingCol)
        )).sort((a, b) => a - b)
      : [1, 2, 4, 5, 7, 8];

    const resolvedStdColSettings = {};
    stdCols.forEach(c => {
      const cfg = savedColSettings[c.colIndex] || savedColSettings[`col_${c.colIndex}`] || {};
      const isExtraStdEmail = Boolean(stdMap.emailSubjCol && c.colIndex === stdMap.emailSubjCol);
      const normCfg = normalizeColSettingEntry(cfg, c, {
        showInTable: !isExtraStdEmail,
        showInEditor: true,
        dataType: inferDefaultDataTypeForColumn(c, stdRoles, true),
        validationSource: inferDefaultValidationSourceForColumn(c, stdRoles, true),
        controlMode: c.colIndex === stdMap.statusCol ? 'select' : 'datalist'
      });
      c.excelHeader = c.excelHeader || c.header;
      c.label = normCfg.label;
      c.header = normCfg.label || c.excelHeader;
      c.showInTable = normCfg.showInTable;
      c.showInEditor = normCfg.showInEditor;
      c.dataType = normCfg.dataType;
      c.validationSource = normCfg.validationSource;
      c.customList = normCfg.customList;
      c.controlMode = normCfg.controlMode;
      c.dropdownOptions = resolveDropdownOptionsForSource(
        normCfg.validationSource,
        { ...c, header: c.excelHeader },
        normCfg.customList,
        dvOptsByCol
      );
      c.isCopyable = stdCopyCols.includes(c.colIndex);
      resolvedStdColSettings[c.colIndex] = normCfg;
    });

    activeSchemaConfig = {
      isStandardSchema: true,
      mode,
      autoDetectedStandard: autoIsStandard,
      columns: stdCols,
      primaryCol: 1,
      ticketCol: 2,
      secondaryCol: 3,
      actionCol: 6,
      statusCol: stdMap.statusCol,
      notesCol: stdMap.notesCol,
      emailSubjCol: stdMap.emailSubjCol || null,
      trackingCol: stdMap.trackingCol,
      copyCols: stdCopyCols,
      colSettings: resolvedStdColSettings
    };
    return activeSchemaConfig;
  }

  const cols = detected.columns.map(c => ({
    ...c,
    excelHeader: c.excelHeader || c.header
  }));
  cols.forEach(col => {
    if ((!col.dropdownOptions || col.dropdownOptions.length === 0) && dvOptsByCol.has(col.colIndex)) {
      col.dropdownOptions = dvOptsByCol.get(col.colIndex);
    }
  });

  const validColSet = new Set(cols.map(c => c.colIndex));
  const pickValidOverride = (val) => {
    if (val === 0 || val === '0' || val === 'none') return null;
    const n = Number(val);
    return Number.isFinite(n) && validColSet.has(n) ? n : undefined;
  };

  // Auto-infer semantic roles from column headers with tiered priority
  const findColByRegex = (regex, excludeSet = new Set(), filterFn = null) => {
    const hit = cols.find(c => !excludeSet.has(c.colIndex) && regex.test(c.excelHeader) && (!filterFn || filterFn(c.excelHeader)));
    return hit ? hit.colIndex : null;
  };

  const isNonGeographicStateHeader = (hdr) => !/\b(title|yard|buyer|dealer|account|lot|vehicle|member)\s+state\b/i.test(String(hdr || ''));
  const isPrimaryTitleCandidate = (hdr) => !/\btitle\s*(status|state|type|#|no|number|received|sent|date|issue|problem)\b/i.test(String(hdr || ''));

  const inferredStatusCol =
    findColByRegex(/\b(status|statuses|stage|disposition|outcome)\b/i) ||
    findColByRegex(/\bstate\b/i, new Set(), isNonGeographicStateHeader) ||
    findColByRegex(/status/i);
  const statusCol = savedOverride && pickValidOverride(savedOverride.statusCol) !== undefined
    ? pickValidOverride(savedOverride.statusCol)
    : inferredStatusCol;

  const usedSet = new Set(statusCol ? [statusCol] : []);

  const inferredNotesCol =
    findColByRegex(/\b(notes?|comments?|remarks?|updates?|timeline|action\s*taken)\b/i, usedSet) ||
    findColByRegex(/note|comment|detail/i, usedSet);
  const notesCol = savedOverride && pickValidOverride(savedOverride.notesCol) !== undefined
    ? pickValidOverride(savedOverride.notesCol)
    : inferredNotesCol;
  if (notesCol) usedSet.add(notesCol);

  const inferredTicketCol = findColByRegex(/\b(tickets?|case\s*#?|incident|ref\s*#?|reference)\b/i, usedSet);
  const ticketCol = savedOverride && pickValidOverride(savedOverride.ticketCol) !== undefined
    ? pickValidOverride(savedOverride.ticketCol)
    : inferredTicketCol;
  if (ticketCol) usedSet.add(ticketCol);

  const inferredPrimaryCol =
    findColByRegex(/\b(subject|summary|issue|request|description|topic)\b/i, usedSet) ||
    findColByRegex(/\b(lot|vin|item)\b/i, usedSet) ||
    findColByRegex(/\b(title|account|customer|name)\b/i, usedSet, isPrimaryTitleCandidate) ||
    (cols.find(c => !usedSet.has(c.colIndex)) || cols[0]).colIndex;
  const primaryCol = (savedOverride && pickValidOverride(savedOverride.primaryCol)) || inferredPrimaryCol;
  if (primaryCol) usedSet.add(primaryCol);

  const inferredExplicitSecondary =
    findColByRegex(/\b(account|broker|dealer|customer|buyer|assigned|owner|specialist|agent|dept|department|master)\b/i, usedSet) ||
    findColByRegex(/\bstate\b/i, usedSet);
  const hasSecondaryOverride = savedOverride && pickValidOverride(savedOverride.secondaryCol) !== undefined;
  let secondaryCol = hasSecondaryOverride
    ? pickValidOverride(savedOverride.secondaryCol)
    : inferredExplicitSecondary;
  if (secondaryCol) usedSet.add(secondaryCol);

  const inferredActionCol = findColByRegex(
    /\b(requested\s*action|action\s*type|action|subtype|request\s*type|category|reason|issue)\b/i,
    usedSet
  );
  const actionCol = savedOverride && pickValidOverride(savedOverride.actionCol) !== undefined
    ? pickValidOverride(savedOverride.actionCol)
    : inferredActionCol;
  if (actionCol) usedSet.add(actionCol);

  if (!hasSecondaryOverride && !secondaryCol) {
    const remainingCol = cols.find(c => !usedSet.has(c.colIndex));
    if (remainingCol) {
      secondaryCol = remainingCol.colIndex;
      usedSet.add(secondaryCol);
    }
  }

  const maxVisibleCol = cols.reduce((m, c) => Math.max(m, c.colIndex), 0);
  // Keep detected existing Tracking ID column unless it collides with a visible data column
  const trackingCol = (detected.existingTrackingCol && !validColSet.has(detected.existingTrackingCol))
    ? detected.existingTrackingCol
    : (maxVisibleCol + 1);

  // Sync Status column dropdown options with validationStatuses
  if (statusCol) {
    const stColObj = cols.find(c => c.colIndex === statusCol);
    if (stColObj) {
      if (stColObj.dropdownOptions && stColObj.dropdownOptions.length > 0 && validationStatuses.length === 0) {
        validationStatuses = stColObj.dropdownOptions.filter(s => s && !UUID_REGEX.test(String(s).trim()));
      } else if ((!stColObj.dropdownOptions || stColObj.dropdownOptions.length === 0) && validationStatuses.length > 0) {
        stColObj.dropdownOptions = validationStatuses.filter(s => s && !UUID_REGEX.test(String(s).trim()));
      }
    }
  }

  const hasExplicitCopyCols = Boolean(savedOverride && Array.isArray(savedOverride.copyCols));
  const copyCols = hasExplicitCopyCols
    ? Array.from(new Set(
        savedOverride.copyCols
          .map(Number)
          .filter(n => validColSet.has(n) && n !== statusCol && n !== notesCol && n !== trackingCol)
      )).sort((a, b) => a - b)
    : cols
        .filter(c => inferDefaultCopyableForCustomColumn(c, { statusCol, notesCol, trackingCol, ticketCol, secondaryCol, primaryCol, actionCol }))
        .map(c => c.colIndex)
        .sort((a, b) => a - b);

  const customRoles = { statusCol, notesCol, trackingCol, ticketCol, secondaryCol, primaryCol, actionCol };
  const resolvedCustomColSettings = {};
  cols.forEach(c => {
    const cfg = savedColSettings[c.colIndex] || savedColSettings[`col_${c.colIndex}`] || {};
    const normCfg = normalizeColSettingEntry(cfg, c, {
      showInTable: true,
      showInEditor: true,
      dataType: inferDefaultDataTypeForColumn(c, customRoles, false),
      validationSource: inferDefaultValidationSourceForColumn(c, customRoles, false),
      controlMode: c.colIndex === statusCol ? 'select' : 'datalist'
    });
    c.excelHeader = c.excelHeader || c.header;
    c.label = normCfg.label;
    c.header = normCfg.label || c.excelHeader;
    c.showInTable = normCfg.showInTable;
    c.showInEditor = normCfg.showInEditor;
    c.dataType = normCfg.dataType;
    c.validationSource = normCfg.validationSource;
    c.customList = normCfg.customList;
    c.controlMode = normCfg.controlMode;
    const resolvedOpts = resolveDropdownOptionsForSource(
      normCfg.validationSource,
      { ...c, header: c.excelHeader },
      normCfg.customList,
      dvOptsByCol
    );
    c.dropdownOptions = resolvedOpts;
    c.isCopyable = copyCols.includes(c.colIndex);
    resolvedCustomColSettings[c.colIndex] = normCfg;
  });

  activeSchemaConfig = {
    isStandardSchema: false,
    mode,
    autoDetectedStandard: autoIsStandard,
    columns: cols,
    primaryCol,
    ticketCol: ticketCol || null,
    secondaryCol: secondaryCol || null,
    actionCol: actionCol || null,
    statusCol: statusCol || null,
    notesCol: notesCol || null,
    emailSubjCol: null,
    trackingCol,
    copyCols,
    colSettings: resolvedCustomColSettings
  };
  return activeSchemaConfig;
}

function expandDataValidationModelRanges(modelObj) {
  if (!modelObj || typeof modelObj !== 'object') return {};
  const expanded = {};
  Object.entries(modelObj).forEach(([addr, rule]) => {
    if (!rule) return;
    const rangeMatch = String(addr).match(/^(\$?[A-Za-z]{1,3}\$?2):(\$?[A-Za-z]{1,3}\$?)(\d+)$/);
    if (rangeMatch && rangeMatch[1].replace(/\$/g, '').toUpperCase().replace(/\d+/g, '') === rangeMatch[2].replace(/\$/g, '').toUpperCase()) {
      const endRow = Math.max(parseInt(rangeMatch[3], 10) || 2, 500);
      expanded[`${rangeMatch[1]}:${rangeMatch[2]}${endRow}`] = JSON.parse(JSON.stringify(rule));
    } else {
      expanded[addr] = JSON.parse(JSON.stringify(rule));
    }
  });
  return expanded;
}

function syncWorkbookSheetsWithActiveSchema(wb = workbook) {
  if (!wb || !activeSchemaConfig || activeSchemaConfig.isStandardSchema || !Array.isArray(activeSchemaConfig.columns) || activeSchemaConfig.columns.length === 0) {
    return;
  }
  const donorWs = findPrimarySchemaHeaderWorksheet(wb);
  const donorRow1 = donorWs ? donorWs.getRow(1) : null;
  let bestDvModel = null;
  let bestDvCount = 0;

  wb.eachSheet((ws) => {
    const raw = ws.name.trim();
    if (raw.toLowerCase() !== 'template' && !DATE_TAB_REGEX.test(raw)) return;
    const m = ws.dataValidations && ws.dataValidations.model;
    const count = m && typeof m === 'object' ? Object.keys(m).length : 0;
    if (count > bestDvCount) {
      bestDvCount = count;
      bestDvModel = m;
    }
  });

  // If no ExcelJS dataValidations.model exists yet for statusCol, synthesize one from validationSheetMeta
  const statusColIdx = activeSchemaConfig.statusCol;
  const synthesizedDvModel = bestDvModel ? expandDataValidationModelRanges(bestDvModel) : {};
  if (statusColIdx && validationSheetMeta && validationSheetMeta.statusRangeFormula) {
    const colLet = colNumberToExcelLetters(statusColIdx);
    const hasStatusRule = Object.keys(synthesizedDvModel).some(k =>
      k.replace(/\$/g, '').toUpperCase().startsWith(`${colLet}2`)
    );
    if (!hasStatusRule) {
      synthesizedDvModel[`${colLet}2:${colLet}500`] = {
        type: 'list',
        allowBlank: true,
        showInputMessage: true,
        showErrorMessage: true,
        formulae: [validationSheetMeta.statusRangeFormula]
      };
    }
  }
  const hasAnyDvRules = Object.keys(synthesizedDvModel).length > 0;

  wb.eachSheet((ws) => {
    const raw = ws.name.trim();
    const isDailyOrTpl =
      raw.toLowerCase() === 'template' ||
      isTemplatePlaceholderTab(raw) ||
      DATE_TAB_REGEX.test(raw);
    if (!isDailyOrTpl) return;

    const row1 = ws.getRow(1);
    let modifiedHeader = false;
    activeSchemaConfig.columns.forEach((col) => {
      const idx = col.colIndex;
      ws.getColumn(idx).hidden = false;
      const curHdr = cellText(row1, idx);
      if (!curHdr || /^(tracking\s*id|tracking_id|uuid|guid|row\s*guid)$/i.test(curHdr)) {
        const cell = row1.getCell(idx);
        cell.value = col.excelHeader || col.header;
        const styleDonorCell = (donorRow1 && donorRow1.getCell(idx).style)
          ? donorRow1.getCell(idx)
          : (idx > 1 ? row1.getCell(idx - 1) : null);
        if (styleDonorCell && styleDonorCell.style) {
          cell.style = JSON.parse(JSON.stringify(styleDonorCell.style));
        }
        if (donorWs && donorWs.getColumn(idx) && donorWs.getColumn(idx).width) {
          ws.getColumn(idx).width = donorWs.getColumn(idx).width;
        } else if (!ws.getColumn(idx).width || ws.getColumn(idx).width < 12) {
          ws.getColumn(idx).width = 18;
        }
        modifiedHeader = true;
      }
    });

    const trkCol = activeSchemaConfig.trackingCol;
    if (trkCol) {
      const trkHdr = cellText(row1, trkCol);
      if (!trkHdr) {
        row1.getCell(trkCol).value = 'Tracking ID';
        modifiedHeader = true;
      }
      ws.getColumn(trkCol).hidden = true;
    }
    if (modifiedHeader) {
      row1.commit();
    }

    if (hasAnyDvRules && ws.dataValidations) {
      const curModel = (ws.dataValidations.model && typeof ws.dataValidations.model === 'object')
        ? ws.dataValidations.model
        : {};
      ws.dataValidations.model = {
        ...expandDataValidationModelRanges(curModel),
        ...JSON.parse(JSON.stringify(synthesizedDvModel))
      };
    }
  });
}

function addYardListEntry(rawCodeOrCombined, rawName = '') {
  let code = String(rawCodeOrCombined || '').replace(/\s+/g, ' ').trim();
  let name = String(rawName || '').replace(/\s+/g, ' ').trim();
  if (!code && !name) return;
  if (UUID_REGEX.test(code) || UUID_REGEX.test(name)) return;

  // If a single combined cell like "110 - Atlanta East" or "110 — Atlanta East" was provided without a second column,
  // extract code and name so both Yard # and Yard Name are searchable while preserving the user's format
  if (code && !name) {
    const splitMatch = code.match(/^([A-Za-z0-9#]{1,8})\s*[-–—:]\s*(.+)$/);
    if (splitMatch) {
      code = splitMatch[1].trim().toUpperCase();
      name = splitMatch[2].trim();
    }
  } else if (code) {
    code = code.toUpperCase();
  }

  const value = code || name;
  const label = (code && name && code.toLowerCase() !== name.toLowerCase())
    ? `${code} — ${name}`
    : value;
  const dedupeKey = `${value.toLowerCase()}::${name.toLowerCase()}`;
  if (!Array.isArray(validationYards)) {
    validationYards = [];
  }
  const exists = validationYards.some(
    y => `${String(y.value || '').toLowerCase()}::${String(y.name || '').toLowerCase()}` === dedupeKey
  );
  if (!exists) {
    validationYards.push({ value, name, label });
  }
}

function parseYardListSheet(worksheet) {
  if (!worksheet) return;
  const row1 = worksheet.getRow(1);
  const h1 = cellText(row1, 1).toLowerCase();
  const h2 = cellText(row1, 2).toLowerCase();

  const isNameFirst =
    (h1.includes('name') || h1.includes('location') || h1.includes('city')) &&
    !h1.includes('#') &&
    !h1.includes('num') &&
    (h2.includes('#') || h2.includes('num') || h2.includes('code') || h2.includes('id') || h2.includes('yard'));

  const row1LooksLikeHeader =
    /\b(yard|branch|location|name|number|code|id|#)\b/i.test(h1) ||
    /\b(yard|branch|location|name|number|code|id|#)\b/i.test(h2);

  worksheet.eachRow({ includeEmpty: false }, (row, rowNumber) => {
    if (rowNumber === 1 && row1LooksLikeHeader) return;
    const c1 = cellText(row, 1);
    const c2 = cellText(row, 2);
    if (!c1 && !c2) return;
    if (isNameFirst && c2) {
      addYardListEntry(c2, c1);
    } else {
      addYardListEntry(c1, c2);
    }
  });
}


function parseValidationSheet(worksheet) {
  const actionsList = [];
  const actionsSeen = new Set();
  const statusesColB = [];
  const statusesColBSeen = new Set();
  const statusesColE = [];
  const statusesColESeen = new Set();
  let statusHeaderMatchedCol = null;

  const row1 = worksheet.getRow(1);
  const headerByCol = new Map();
  const listByCol = new Map();
  const seenByCol = new Map();
  const maxRowByCol = new Map();
  let categoryColIndex = null;

  const addUniqueCaseInsensitive = (arr, seenSet, rawVal) => {
    const clean = String(rawVal || '').replace(/\s+/g, ' ').trim();
    if (!clean || UUID_REGEX.test(clean)) return;
    const low = clean.toLowerCase();
    if (!seenSet.has(low)) {
      seenSet.add(low);
      arr.push(clean);
    }
  };

  const maxHeaderScan = Math.min(Math.max(worksheet.columnCount || 12, 12), 30);
  let row1LooksLikeDataValues = false;
  for (let c = 1; c <= maxHeaderScan; c++) {
    const rawHeader = cellText(row1, c);
    if (!rawHeader || UUID_REGEX.test(rawHeader)) continue;
    const lowerHeader = rawHeader.replace(/\s+/g, ' ').trim().toLowerCase();
    // Detect if Row 1 is actually a status option value (e.g. "Pending", "In Progress") rather than a column header
    if (KNOWN_STATUS_VALUES.has(lowerHeader) && !/\b(options?|list|status(?:es)?)\b/i.test(lowerHeader)) {
      row1LooksLikeDataValues = true;
    }
    headerByCol.set(c, lowerHeader);
    listByCol.set(c, []);
    seenByCol.set(c, new Set());
    maxRowByCol.set(c, 1);
    if (!statusHeaderMatchedCol && /\b(status|statuses|state|stage|disposition|outcome)\b/i.test(rawHeader)) {
      statusHeaderMatchedCol = c;
    }
    if (
      c >= 2 &&
      c !== 5 &&
      /\b(category|parent|group|bucket|pipeline|department|domain)\b/i.test(rawHeader) &&
      !categoryColIndex
    ) {
      categoryColIndex = c;
    }
  }

  worksheet.eachRow({ includeEmpty: false }, (row, rowNumber) => {
    if (rowNumber === 1 && !row1LooksLikeDataValues) return;
    const actionVal = cellText(row, 1);
    const statusValB = cellText(row, 2);
    const statusValE = cellText(row, 5);

    if (actionVal && !UUID_REGEX.test(actionVal)) addUniqueCaseInsensitive(actionsList, actionsSeen, actionVal);
    if (statusValB && !UUID_REGEX.test(statusValB)) addUniqueCaseInsensitive(statusesColB, statusesColBSeen, statusValB);
    if (statusValE && !UUID_REGEX.test(statusValE)) addUniqueCaseInsensitive(statusesColE, statusesColESeen, statusValE);

    if (actionVal && !UUID_REGEX.test(actionVal) && categoryColIndex) {
      const catVal = cellText(row, categoryColIndex).replace(/\s+/g, ' ').trim();
      if (catVal && !UUID_REGEX.test(catVal)) {
        actionCategoryMap.set(actionVal.replace(/\s+/g, ' ').trim().toLowerCase(), catVal);
      }
    }

    for (let colIdx = 1; colIdx <= maxHeaderScan; colIdx++) {
      const cellVal = cellText(row, colIdx);
      if (cellVal && !UUID_REGEX.test(cellVal)) {
        if (!listByCol.has(colIdx)) {
          listByCol.set(colIdx, []);
          seenByCol.set(colIdx, new Set());
        }
        addUniqueCaseInsensitive(listByCol.get(colIdx), seenByCol.get(colIdx), cellVal);
        maxRowByCol.set(colIdx, Math.max(maxRowByCol.get(colIdx) || 1, rowNumber));
      }
    }
  });

  headerByCol.forEach((lowerHeader, colIdx) => {
    const vals = listByCol.get(colIdx) || [];
    if (vals.length > 0) {
      validationListsByHeader.set(lowerHeader, vals);
    }
  });

  // Auto-detect Yard # / Yard Name columns on the 'validation lists' sheet if present
  if (!useDevMockAccounts) {
    let yardCodeCol = null;
    let yardNameCol = null;
    headerByCol.forEach((lowerHeader, colIdx) => {
      if (/\b(yard|yards)\b/i.test(lowerHeader)) {
        if (/\b(name|location|city|branch)\b/i.test(lowerHeader) && !/\b(#|num|number|id|code)\b/i.test(lowerHeader)) {
          if (!yardNameCol) yardNameCol = colIdx;
        } else if (!yardCodeCol) {
          yardCodeCol = colIdx;
        } else if (!yardNameCol) {
          yardNameCol = colIdx;
        }
      }
    });
    if (yardCodeCol || yardNameCol) {
      worksheet.eachRow({ includeEmpty: false }, (row, rowNumber) => {
        if (rowNumber === 1 && !row1LooksLikeDataValues) return;
        const codeVal = yardCodeCol ? cellText(row, yardCodeCol) : '';
        const nameVal = yardNameCol ? cellText(row, yardNameCol) : '';
        if (codeVal || nameVal) {
          addYardListEntry(codeVal || nameVal, yardCodeCol ? nameVal : '');
        }
      });
    }
  }

  validationActions = actionsList;

  let chosenStatusColIdx = null;
  let chosenStatuses = [];

  if (statusHeaderMatchedCol && (listByCol.get(statusHeaderMatchedCol) || []).length > 0) {
    chosenStatusColIdx = statusHeaderMatchedCol;
    chosenStatuses = listByCol.get(statusHeaderMatchedCol);
  } else if (statusesColE.length > 0) {
    chosenStatusColIdx = 5;
    chosenStatuses = statusesColE;
  } else if (statusesColB.length > 0) {
    chosenStatusColIdx = 2;
    chosenStatuses = statusesColB;
  } else {
    // Check if any column on the validation sheet contains known status values (e.g. Col A on a single-list validation tab)
    for (const [colIdx, arr] of listByCol.entries()) {
      const knownHits = arr.filter(v => KNOWN_STATUS_VALUES.has(v.toLowerCase())).length;
      if (knownHits >= 1 && arr.length > 0) {
        chosenStatusColIdx = colIdx;
        chosenStatuses = arr;
        break;
      }
    }
  }

  validationStatuses = chosenStatuses.filter(s => s && !UUID_REGEX.test(String(s).trim()));

  const startRow = row1LooksLikeDataValues ? 1 : 2;
  const escapedSheetName = worksheet.name.replace(/'/g, "''");
  let statusRangeFormula = null;
  if (chosenStatusColIdx) {
    const colLet = colNumberToExcelLetters(chosenStatusColIdx);
    const endRow = Math.max(maxRowByCol.get(chosenStatusColIdx) || 10, chosenStatuses.length + startRow + 2, 50);
    statusRangeFormula = `'${escapedSheetName}'!$${colLet}$${startRow}:$${colLet}$${endRow}`;
  }
  let actionRangeFormula = null;
  if (validationActions.length > 0 && chosenStatusColIdx !== 1) {
    const actEndRow = Math.max(maxRowByCol.get(1) || 10, validationActions.length + startRow + 2, 50);
    actionRangeFormula = `'${escapedSheetName}'!$A$${startRow}:$$A$${actEndRow}`.replace('$$A$', '$A$');
  }

  validationSheetMeta = {
    sheetName: worksheet.name,
    startRow,
    statusColIdx: chosenStatusColIdx,
    statusRangeFormula,
    actionRangeFormula
  };
}

function buildStandardSchemaDataValidationsExtLst() {
  if (!activeSchemaConfig || !activeSchemaConfig.isStandardSchema || !validationSheetMeta) {
    return null;
  }
  const escapeXml = (s) => String(s || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');

  const rules = [];
  const statusColLet = colNumberToExcelLetters(activeSchemaConfig.statusCol || 10);
  if (validationSheetMeta.statusRangeFormula) {
    rules.push(
      `<x14:dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1">` +
      `<x14:formula1><xm:f>${escapeXml(validationSheetMeta.statusRangeFormula)}</xm:f></x14:formula1>` +
      `<xm:sqref>${statusColLet}2:${statusColLet}500</xm:sqref>` +
      `</x14:dataValidation>`
    );
  }
  if (validationSheetMeta.actionRangeFormula) {
    rules.push(
      `<x14:dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1">` +
      `<x14:formula1><xm:f>${escapeXml(validationSheetMeta.actionRangeFormula)}</xm:f></x14:formula1>` +
      `<xm:sqref>F2:F500</xm:sqref>` +
      `</x14:dataValidation>`
    );
  }
  if (rules.length === 0) return null;
  return (
    `<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">` +
    `<x14:dataValidations count="${rules.length}" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">` +
    `${rules.join('')}` +
    `</x14:dataValidations></ext></extLst>`
  );
}

function buildCustomSchemaDataValidationsExtLst() {
  if (!activeSchemaConfig || activeSchemaConfig.isStandardSchema || !activeSchemaConfig.statusCol) {
    return null;
  }
  const statusColLet = colNumberToExcelLetters(activeSchemaConfig.statusCol);
  let formulaInner = '';
  if (validationSheetMeta && validationSheetMeta.statusRangeFormula) {
    formulaInner = validationSheetMeta.statusRangeFormula;
  } else {
    const stColObj = activeSchemaConfig.columns.find(c => c.colIndex === activeSchemaConfig.statusCol);
    const opts = (stColObj && Array.isArray(stColObj.dropdownOptions) && stColObj.dropdownOptions.length > 0)
      ? stColObj.dropdownOptions
      : validationStatuses;
    const cleanOpts = (opts || []).filter(s => s && !UUID_REGEX.test(String(s).trim()));
    if (cleanOpts.length === 0) return null;
    const joined = cleanOpts.join(',');
    if (joined.length > 250) return null;
    formulaInner = `"${joined.replace(/"/g, '""')}"`;
  }

  const escapedFormula = formulaInner
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');

  return `<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:dataValidations count="1" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1"><x14:formula1><xm:f>${escapedFormula}</xm:f></x14:formula1><xm:sqref>${statusColLet}2:${statusColLet}500</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>`;
}

function parseMasterAccountsSheet(worksheet) {
  const seen = new Set();
  const row1 = worksheet.getRow(1);
  const h1 = cellText(row1, 1).toLowerCase();
  const h2 = cellText(row1, 2).toLowerCase();

  // In "Tracker Template - Make a Copy.xlsx", Col A is "Master Account" and Col B is "Account Name"
  const isMasterFirst =
    h1.includes('master') ||
    h2.includes('account name') ||
    (h2.includes('broker') && !h1.includes('broker'));

  worksheet.eachRow({ includeEmpty: false }, (row, rowNumber) => {
    if (rowNumber === 1) return;
    let broker = '';
    let master = '';

    if (isMasterFirst) {
      master = cellText(row, 1).toUpperCase();
      broker = cellText(row, 2);
    } else {
      broker = cellText(row, 1);
      master = cellText(row, 2).toUpperCase();
    }

    if (!broker && !master) return;
    const dedupeKey = `${broker.toLowerCase()}::${master.toLowerCase()}`;
    if (seen.has(dedupeKey)) return;
    seen.add(dedupeKey);

    masterAccountsMap.push({ broker, master });
  });
}

function populateSelectWithStatuses(selectEl) {
  if (!selectEl) return;
  const baseStatuses = validationStatuses.length > 0 ? validationStatuses : DEFAULT_STATUSES;
  const statusesToUse = typeof mergeRequiredOperationalStatuses === 'function'
    ? mergeRequiredOperationalStatuses(baseStatuses)
    : baseStatuses;
  const currentSelected = String(selectEl.value || '').trim();
  const currentLower = currentSelected.toLowerCase();
  selectEl.innerHTML = '';
  statusesToUse.forEach(st => {
    const opt = document.createElement('option');
    opt.value = st;
    opt.textContent = st;
    selectEl.appendChild(opt);
  });
  if (currentSelected) {
    const matched = statusesToUse.find(s => String(s || '').trim().toLowerCase() === currentLower);
    if (matched) {
      selectEl.value = matched;
    }
  }
}

function updateAutoFillFieldHints() {
  const hasAutoFillData = Array.isArray(masterAccountsMap) && masterAccountsMap.length > 0;
  const modeHint = useDevMockAccounts
    ? `Mock Auto-Fill active (${masterAccountsMap.length} test accounts)`
    : hasAutoFillData
      ? `Auto-fills from ${hasMasterAccountsSheet ? 'Master Accounts' : 'workbook history'} (or reverse)`
      : 'Enter manually (Master Accounts sheet not present)';

  if (fMaster) {
    fMaster.placeholder = hasAutoFillData ? 'Auto-fills from Broker (or reverse)' : 'Enter Master # manually';
    fMaster.title = modeHint;
  }
  if (dockMaster) {
    dockMaster.placeholder = hasAutoFillData ? 'Master # (Auto-fills)' : 'Master #';
    dockMaster.title = modeHint;
  }
  if (fBroker) {
    fBroker.placeholder = hasAutoFillData ? 'Select or type broker...' : 'Type broker name...';
    fBroker.title = modeHint;
  }
  if (dockBroker) {
    dockBroker.placeholder = hasAutoFillData ? 'Select or type broker...' : 'Type broker name...';
    dockBroker.title = modeHint;
  }
}

function populateReferenceControls() {
  const actionsToUse = validationActions.length > 0 ? validationActions : DEFAULT_ACTIONS;
  actionListEl.innerHTML = '';
  actionsToUse.forEach(action => {
    const opt = document.createElement('option');
    opt.value = action;
    actionListEl.appendChild(opt);
  });

  populateSelectWithStatuses(fStatus);
  populateSelectWithStatuses(dockStatus);
  populateSelectWithStatuses(batchStatusSelect);

  brokerListEl.innerHTML = '';
  const safeAccounts = Array.isArray(masterAccountsMap) ? masterAccountsMap : [];
  const seenBrokers = new Set();
  const uniqueBrokers = [];
  safeAccounts.forEach(m => {
    const clean = String((m && m.broker) || '').trim();
    if (!clean) return;
    const low = clean.toLowerCase();
    if (!seenBrokers.has(low)) {
      seenBrokers.add(low);
      uniqueBrokers.push(clean);
    }
  });
  uniqueBrokers.forEach(broker => {
    const opt = document.createElement('option');
    opt.value = broker;
    brokerListEl.appendChild(opt);
  });

  if (yardListEl) {
    yardListEl.innerHTML = '';
    const safeYards = Array.isArray(validationYards) ? validationYards : [];
    safeYards.forEach(y => {
      if (!y || !y.value) return;
      const opt = document.createElement('option');
      opt.value = y.value;
      if (y.label && y.label !== y.value) {
        opt.label = y.label;
        opt.textContent = y.label;
      }
      yardListEl.appendChild(opt);
    });
  }

  const hasYardList = Array.isArray(validationYards) && validationYards.length > 0;
  [fYard, dockYard].forEach(el => {
    if (!el) return;
    el.placeholder = hasYardList ? 'Select or type Yard # / Name...' : 'Yard #';
    el.title = hasYardList
      ? `Dropdown populated with ${validationYards.length} yard(s) — type Yard # or Yard Name`
      : 'Enter Yard # (link a Yard List tab or validation lists column for dropdown)';
  });

  updateAutoFillFieldHints();
  if (typeof syncStandardEditorFieldsFromSchema === 'function' && activeSchemaConfig && activeSchemaConfig.isStandardSchema) {
    syncStandardEditorFieldsFromSchema();
  }
}

function resolveYardValueFromTypedInput(rawInput) {
  const clean = String(rawInput || '').replace(/\s+/g, ' ').trim();
  if (!clean || !Array.isArray(validationYards) || validationYards.length === 0) return clean;
  const low = clean.toLowerCase();
  const match = validationYards.find(y =>
    String(y.value || '').toLowerCase() === low ||
    (y.name && String(y.name).toLowerCase() === low) ||
    (y.label && String(y.label).toLowerCase() === low) ||
    (y.name && `${String(y.value).toLowerCase()} - ${String(y.name).toLowerCase()}` === low)
  );
  return match ? match.value : clean;
}

function refreshAccountAutoFillSource() {
  masterAccountsMap = [];
  if (useDevMockAccounts) {
    masterAccountsMap = getMockMasterAccountsList();
    validationYards = getMockYardList();
  } else if (workbook) {
    validationYards = [];
    const masterWs = getMasterAccountsWorksheet(workbook);
    const yardWs = getYardListWorksheet(workbook);
    hasMasterAccountsSheet = Boolean(masterWs);
    if (masterWs) {
      parseMasterAccountsSheet(masterWs);
    }
    if (yardWs) {
      parseYardListSheet(yardWs);
    }
    workbook.eachSheet(ws => {
      const low = ws.name.trim().toLowerCase();
      if (low === 'validation lists' || low === 'validation list') {
        parseValidationSheet(ws);
      }
    });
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
  populateReferenceControls();
  updateDevMockAccountsUI();
}

if (chkDevMockAccounts) {
  chkDevMockAccounts.checked = Boolean(useDevMockAccounts);
  chkDevMockAccounts.addEventListener('change', (e) => {
    useDevMockAccounts = Boolean(e.target.checked);
    localStorage.setItem(DEV_MOCK_STORAGE_KEY, useDevMockAccounts ? 'true' : 'false');
    refreshAccountAutoFillSource();
    showToast(
      useDevMockAccounts
        ? `Dev Mock Master Accounts & Yard List enabled (${masterAccountsMap.length} accounts, ${validationYards.length} yards).`
        : (hasMasterAccountsSheet
            ? 'Switched auto-fill back to workbook Master Accounts sheet.'
            : 'Mock data disabled — graceful manual entry / workbook history mode active.'),
      'info'
    );
  });
}

// Initialize Dev Mock Master Accounts & Yard List immediately on startup when enabled (e.g., localhost testing)
if (useDevMockAccounts) {
  masterAccountsMap = getMockMasterAccountsList();
  validationYards = getMockYardList();
}
populateReferenceControls();
updateDevMockAccountsUI();

function applyBrokerAutoFillToPair(brokerInputEl, masterInputEl) {
  if (!brokerInputEl || !Array.isArray(masterAccountsMap) || masterAccountsMap.length === 0) return;
  const typedBroker = brokerInputEl.value.trim().toLowerCase();
  if (!typedBroker) return;

  const match = masterAccountsMap.find(m => m.broker && m.broker.trim().toLowerCase() === typedBroker);
  if (match && masterInputEl) {
    const currentMasterNorm = masterInputEl.value.trim().toLowerCase();
    const prevAccount = currentMasterNorm
      ? masterAccountsMap.find(m => m.master && m.master.trim().toLowerCase() === currentMasterNorm)
      : null;
    if (match.master) {
      masterInputEl.value = String(match.master).trim().toUpperCase();
    } else if (prevAccount && prevAccount.master && currentMasterNorm === prevAccount.master.trim().toLowerCase()) {
      masterInputEl.value = '';
    }
    if (typeof syncStandardMirrorSelects === 'function') {
      syncStandardMirrorSelects(masterInputEl.closest('.dock-form-grid, .form-grid'));
    }
  }
}

function applyMasterReverseAutoFillToPair(masterInputEl, brokerInputEl) {
  if (!masterInputEl || !Array.isArray(masterAccountsMap) || masterAccountsMap.length === 0) return;
  const typedMaster = masterInputEl.value.trim().toLowerCase();
  if (!typedMaster) return;

  const match = masterAccountsMap.find(m => m.master && m.master.trim().toLowerCase() === typedMaster);
  if (match && brokerInputEl) {
    const currentBrokerNorm = brokerInputEl.value.trim().toLowerCase();
    const prevAccount = currentBrokerNorm
      ? masterAccountsMap.find(m => m.broker && m.broker.trim().toLowerCase() === currentBrokerNorm)
      : null;
    if (match.broker) {
      brokerInputEl.value = String(match.broker).trim();
    } else if (prevAccount && prevAccount.broker && currentBrokerNorm === prevAccount.broker.trim().toLowerCase()) {
      brokerInputEl.value = '';
    }
    if (typeof syncStandardMirrorSelects === 'function') {
      syncStandardMirrorSelects(brokerInputEl.closest('.dock-form-grid, .form-grid'));
    }
  }
}

fBroker.addEventListener('input', () => applyBrokerAutoFillToPair(fBroker, fMaster));
fBroker.addEventListener('change', () => applyBrokerAutoFillToPair(fBroker, fMaster));
fMaster.addEventListener('input', () => applyMasterReverseAutoFillToPair(fMaster, fBroker));
fMaster.addEventListener('change', () => applyMasterReverseAutoFillToPair(fMaster, fBroker));

if (dockBroker && dockMaster) {
  dockBroker.addEventListener('input', () => applyBrokerAutoFillToPair(dockBroker, dockMaster));
  dockBroker.addEventListener('change', () => applyBrokerAutoFillToPair(dockBroker, dockMaster));
  dockMaster.addEventListener('input', () => applyMasterReverseAutoFillToPair(dockMaster, dockBroker));
  dockMaster.addEventListener('change', () => applyMasterReverseAutoFillToPair(dockMaster, dockBroker));
}

[fYard, dockYard].forEach(yardEl => {
  if (!yardEl) return;
  yardEl.addEventListener('change', () => {
    const resolved = resolveYardValueFromTypedInput(yardEl.value);
    if (resolved && resolved !== yardEl.value) {
      yardEl.value = resolved;
      if (typeof syncStandardMirrorSelects === 'function') {
        syncStandardMirrorSelects(yardEl.closest('.dock-form-grid, .form-grid'));
      }
    }
  });
});

// ============================================================================
// 10. COMPREHENSIVE FULL-COLUMN SCHEMA MANAGER MODAL (#schemaMapperModal)
// ============================================================================
let schemaMapperDetectedState = null;

function getAssignedRoleForSchemaColumn(colIdx, effectiveStandard) {
  if (!schemaMapperDetectedState) return 'none';
  if (effectiveStandard) {
    const stdMap = schemaMapperDetectedState.stdMap || { statusCol: 10, notesCol: 9 };
    if (colIdx === 1) return 'primary';
    if (colIdx === 2) return 'ticket';
    if (colIdx === 3) return 'secondary';
    if (colIdx === 6) return 'action';
    if (colIdx === (stdMap.notesCol || 9)) return 'notes';
    if (colIdx === (stdMap.statusCol || 10)) return 'status';
    return 'none';
  }
  const r = schemaMapperDetectedState.roles || {};
  if (colIdx === r.primaryCol) return 'primary';
  if (colIdx === r.statusCol) return 'status';
  if (colIdx === r.notesCol) return 'notes';
  if (colIdx === r.ticketCol) return 'ticket';
  if (colIdx === r.secondaryCol) return 'secondary';
  if (colIdx === r.actionCol) return 'action';
  return 'none';
}

function getFilteredSchemaMapperColumns() {
  if (!schemaMapperDetectedState || !Array.isArray(schemaMapperDetectedState.columns)) return [];
  const q = String(schemaMapperDetectedState.searchFilter || '').trim().toLowerCase();
  if (!q) return schemaMapperDetectedState.columns;
  const colSettings = schemaMapperDetectedState.colSettings || {};
  return schemaMapperDetectedState.columns.filter(c => {
    const letter = colNumberToExcelLetters(c.colIndex).toLowerCase();
    const cfg = colSettings[c.colIndex] || {};
    const hay = `${letter} col ${letter} ${c.colIndex} ${c.excelHeader || ''} ${c.header || ''} ${cfg.label || ''}`.toLowerCase();
    return hay.includes(q);
  });
}

function updateSchemaMapperSummaryAndHeaders(effectiveStandard) {
  if (!schemaMapperDetectedState) return;
  const modeVal = schemaModeSelect ? schemaModeSelect.value : 'auto';
  if (schemaMapperModeBadge) {
    if (effectiveStandard) {
      schemaMapperModeBadge.textContent = modeVal === 'auto' ? 'Auto: Standard Broker Layout' : 'Standard Broker Layout';
      schemaMapperModeBadge.className = 'badge badge-complete';
    } else {
      schemaMapperModeBadge.textContent = modeVal === 'auto' ? 'Auto: Custom Dept Schema' : 'Custom Dept Schema';
      schemaMapperModeBadge.className = 'badge badge-progress';
    }
  }
  if (schemaTrackingColInfo) {
    const trkIdx = effectiveStandard
      ? ((schemaMapperDetectedState.stdMap && schemaMapperDetectedState.stdMap.trackingCol) || activeSchemaConfig.trackingCol || 11)
      : schemaMapperDetectedState.trackingCol;
    schemaTrackingColInfo.textContent = `Col ${colNumberToExcelLetters(trkIdx)} (${trkIdx}) — Hidden UUIDv4 Tracking ID`;
  }

  const allCols = schemaMapperDetectedState.columns || [];
  const filteredCols = getFilteredSchemaMapperColumns();
  const colSettings = schemaMapperDetectedState.colSettings || {};
  const visibleTableCount = allCols.filter(c => (colSettings[c.colIndex]?.showInTable) !== false).length;
  const visibleEditorCount = allCols.filter(c => (colSettings[c.colIndex]?.showInEditor) !== false).length;

  const filteredTableChecked = filteredCols.filter(c => (colSettings[c.colIndex]?.showInTable) !== false).length;
  const filteredEditorChecked = filteredCols.filter(c => (colSettings[c.colIndex]?.showInEditor) !== false).length;
  if (chkSchemaAllTable) {
    chkSchemaAllTable.checked = filteredCols.length > 0 && filteredTableChecked === filteredCols.length;
    chkSchemaAllTable.indeterminate = filteredTableChecked > 0 && filteredTableChecked < filteredCols.length;
  }
  if (chkSchemaAllEditor) {
    chkSchemaAllEditor.checked = filteredCols.length > 0 && filteredEditorChecked === filteredCols.length;
    chkSchemaAllEditor.indeterminate = filteredEditorChecked > 0 && filteredEditorChecked < filteredCols.length;
  }

  if (schemaRolesSummaryBar) {
    const fmtRoleCol = (colIdx) => {
      if (!colIdx) return null;
      const found = allCols.find(c => c.colIndex === colIdx);
      const letStr = colNumberToExcelLetters(colIdx);
      const disp = found ? (colSettings[colIdx]?.label || found.excelHeader || found.header) : `Col ${letStr}`;
      return `${letStr}: ${disp}`;
    };
    const r = effectiveStandard
      ? {
          primaryCol: 1,
          ticketCol: 2,
          secondaryCol: 3,
          actionCol: 6,
          notesCol: (schemaMapperDetectedState.stdMap && schemaMapperDetectedState.stdMap.notesCol) || 9,
          statusCol: (schemaMapperDetectedState.stdMap && schemaMapperDetectedState.stdMap.statusCol) || 10
        }
      : (schemaMapperDetectedState.roles || {});

    const pills = [
      `<span class="schema-role-summary-pill accent">${allCols.length} Columns Total</span>`,
      `<span class="schema-role-summary-pill">Table: ${visibleTableCount}/${allCols.length}</span>`,
      `<span class="schema-role-summary-pill">Editor: ${visibleEditorCount}/${allCols.length}</span>`
    ];
    [
      ['Primary', r.primaryCol],
      ['Status', r.statusCol],
      ['Notes', r.notesCol],
      ['Ticket #', r.ticketCol],
      ['Secondary', r.secondaryCol],
      ['Action', r.actionCol]
    ].forEach(([lbl, cIdx]) => {
      const txt = fmtRoleCol(cIdx);
      if (txt) {
        pills.push(`<span class="schema-role-summary-pill" title="${escapeHtml(lbl)} → ${escapeHtml(txt)}"><strong>${escapeHtml(lbl)}:</strong> ${escapeHtml(txt)}</span>`);
      }
    });
    schemaRolesSummaryBar.innerHTML = pills.join('');
  }
}

function buildValidationSourceOptionsHtml(selectedSource) {
  const baseOptions = [
    { value: 'auto', label: 'Auto-Detect from Sheet / Header' },
    { value: 'none', label: 'None (Free Text)' },
    { value: 'yard_list', label: `Yard # / Name List (${Array.isArray(validationYards) ? validationYards.length : 0})` },
    { value: 'broker_list', label: `Master Accounts: Brokers (${Array.isArray(masterAccountsMap) ? masterAccountsMap.length : 0})` },
    { value: 'action_list', label: `Validation Lists: Actions (${validationActions.length || DEFAULT_ACTIONS.length})` },
    { value: 'status_list', label: `Validation Lists: Statuses (${validationStatuses.length || DEFAULT_STATUSES.length})` }
  ];
  const seenHdrs = new Set();
  if (validationListsByHeader && validationListsByHeader.size > 0) {
    validationListsByHeader.forEach((opts, lowerHdr) => {
      if (!lowerHdr || seenHdrs.has(lowerHdr)) return;
      seenHdrs.add(lowerHdr);
      baseOptions.push({
        value: `hdr::${lowerHdr}`,
        label: `Validation Column: "${lowerHdr}" (${opts.length})`
      });
    });
  }
  baseOptions.push({ value: 'custom', label: 'Custom Comma-Separated List...' });

  return baseOptions.map(o => {
    const sel = o.value === selectedSource ? ' selected' : '';
    return `<option value="${escapeHtml(o.value)}"${sel}>${escapeHtml(o.label)}</option>`;
  }).join('');
}

function renderSchemaMapperAllColumnsUI() {
  if (!schemaMapperDetectedState || !schemaAllColumnsTableBody) return;
  const modeVal = schemaModeSelect ? schemaModeSelect.value : 'auto';
  const effectiveStandard =
    modeVal === 'standard' ||
    (modeVal === 'auto' && schemaMapperDetectedState.autoIsStandard);

  updateSchemaMapperSummaryAndHeaders(effectiveStandard);

  const cols = schemaMapperDetectedState.columns || [];
  if (cols.length === 0) {
    schemaAllColumnsTableBody.innerHTML = '<tr><td colspan="9" class="empty-table-cell">No columns detected on active sheets.</td></tr>';
    return;
  }

  const copySet = schemaMapperDetectedState.copyColsSet instanceof Set
    ? schemaMapperDetectedState.copyColsSet
    : new Set();
  const colSettingsMap = schemaMapperDetectedState.colSettings || {};
  const q = String(schemaMapperDetectedState.searchFilter || '').trim().toLowerCase();

  schemaAllColumnsTableBody.innerHTML = cols.map(c => {
    const idx = c.colIndex;
    const letter = colNumberToExcelLetters(idx);
    const excelHdr = c.excelHeader || c.header;
    const roleVal = getAssignedRoleForSchemaColumn(idx, effectiveStandard);
    const cfg = colSettingsMap[idx] || {
      label: '',
      showInTable: true,
      showInEditor: true,
      dataType: 'auto',
      validationSource: 'auto',
      customList: '',
      controlMode: roleVal === 'status' ? 'select' : 'datalist'
    };

    const matchesFilter = !q || `${letter} col ${letter} ${idx} ${excelHdr} ${cfg.label || ''} ${roleVal}`.toLowerCase().includes(q);
    const showTable = cfg.showInTable !== false;
    const showEditor = cfg.showInEditor !== false;
    const isRowFullyHidden = !showTable && !showEditor;

    const effectiveStCol = effectiveStandard
      ? ((schemaMapperDetectedState.stdMap && schemaMapperDetectedState.stdMap.statusCol) || 10)
      : (schemaMapperDetectedState.roles && schemaMapperDetectedState.roles.statusCol);
    const effectiveNCol = effectiveStandard
      ? ((schemaMapperDetectedState.stdMap && schemaMapperDetectedState.stdMap.notesCol) || 9)
      : (schemaMapperDetectedState.roles && schemaMapperDetectedState.roles.notesCol);
    const isExcludedCopy = idx === effectiveStCol || idx === effectiveNCol;
    const isCopyChecked = !isExcludedCopy && copySet.has(idx);

    const roleOptionsHtml = [
      { value: 'none', label: '— Standard Field —' },
      { value: 'primary', label: '★ Primary Subject' },
      { value: 'status', label: '🏷️ Status (Badges/Rollover)' },
      { value: 'notes', label: '📝 Notes / Timeline' },
      { value: 'ticket', label: '🎟️ Ticket # (Grab/Merge)' },
      { value: 'secondary', label: '👤 Secondary / Account' },
      { value: 'action', label: '⚡ Requested Action' }
    ].map(o => `<option value="${o.value}"${roleVal === o.value ? ' selected' : ''}>${escapeHtml(o.label)}</option>`).join('');

    const typeOptionsHtml = [
      { value: 'auto', label: 'Text (Auto)' },
      { value: 'uppercase', label: 'Uppercase Code / ID' },
      { value: 'number', label: 'Number (123)' },
      { value: 'currency', label: 'Currency ($)' },
      { value: 'date', label: 'Date (MM/DD/YYYY)' },
      { value: 'notes', label: 'Multi-line Notes' }
    ].map(o => `<option value="${o.value}"${cfg.dataType === o.value ? ' selected' : ''}>${escapeHtml(o.label)}</option>`).join('');

    const valSourceOptionsHtml = buildValidationSourceOptionsHtml(cfg.validationSource || 'auto');
    const showCustomInput = cfg.validationSource === 'custom';
    const disableControlSelect = cfg.validationSource === 'none';
    const valOpts = resolveDropdownOptionsForSource(cfg.validationSource || 'auto', { ...c, header: excelHdr }, cfg.customList || '');
    const excelHintText = (cfg.label && cfg.label !== excelHdr) ? `Excel: ${excelHdr} (${valOpts.length} opts)` : (valOpts.length > 0 ? `${valOpts.length} dropdown opt(s)` : '');

    return `
      <tr data-schema-col-row="${idx}" class="${isRowFullyHidden ? 'schema-row-hidden' : ''}" style="${matchesFilter ? '' : 'display:none;'}">
        <td style="white-space:nowrap;"><strong>Col ${letter}</strong> <span class="control-label">(${idx})</span></td>
        <td class="schema-check-cell">
          <input type="checkbox" class="chk-schema-show-table" data-col-index="${idx}" ${showTable ? 'checked' : ''} title="Show Col ${letter} in Daily Requests Table">
        </td>
        <td class="schema-check-cell">
          <input type="checkbox" class="chk-schema-show-editor" data-col-index="${idx}" ${showEditor ? 'checked' : ''} title="Show Col ${letter} in Bottom Dock & Popup Editor">
        </td>
        <td>
          <div class="schema-col-label-wrap">
            <input type="text" class="schema-col-label-input" data-col-index="${idx}" value="${escapeHtml(cfg.label || excelHdr)}" placeholder="${escapeHtml(excelHdr)}" title="Display label in Table & Editor (Excel Row-1 stays '${escapeHtml(excelHdr)}')">
            <span class="schema-col-excel-hint" style="display:${excelHintText ? 'block' : 'none'};">${escapeHtml(excelHintText)}</span>
          </div>
        </td>
        <td>
          <select class="schema-col-role-select" data-col-index="${idx}" ${effectiveStandard ? 'disabled title="Switch Layout Mode to Custom to reassign standard roles"' : ''}>
            ${roleOptionsHtml}
          </select>
        </td>
        <td>
          <select class="schema-adv-type-select" data-col-index="${idx}">
            ${typeOptionsHtml}
          </select>
        </td>
        <td>
          <select class="schema-adv-list-select" data-col-index="${idx}">
            ${valSourceOptionsHtml}
          </select>
          <input
            type="text"
            class="schema-adv-custom-input"
            data-col-index="${idx}"
            value="${escapeHtml(cfg.customList || '')}"
            placeholder="Option 1, Option 2, Option 3..."
            style="display:${showCustomInput ? 'block' : 'none'};"
          >
        </td>
        <td>
          <select class="schema-adv-control-select" data-col-index="${idx}" ${disableControlSelect ? 'disabled' : ''}>
            <option value="datalist"${cfg.controlMode !== 'select' ? ' selected' : ''}>Input + Dropdown</option>
            <option value="select"${cfg.controlMode === 'select' ? ' selected' : ''}>Strict &lt;select&gt;</option>
          </select>
        </td>
        <td class="schema-check-cell">
          <label class="schema-col-copy-toggle ${isExcludedCopy ? 'disabled' : ''}" title="${isExcludedCopy ? 'Status & Notes do not use inline copy' : `Toggle 📋 Copy split-pill on Col ${letter}`}">
            <input type="checkbox" class="chk-schema-copy-col" data-col-index="${idx}" ${isCopyChecked ? 'checked' : ''} ${isExcludedCopy ? 'disabled' : ''}>
            <span>📋</span>
          </label>
        </td>
      </tr>
    `;
  }).join('');
}

function openSchemaMapperModal() {
  closeToolsMenu();
  if (!workbook || !workingFileHandle || !schemaMapperModal) return;

  const headerWs = findPrimarySchemaHeaderWorksheet(workbook);
  const detected = headerWs ? extractDetectedRow1HeadersFromSheet(headerWs) : { columns: [], maxCol: 0, existingTrackingCol: null };
  const autoIsStandard = headerWs ? isBrokerStandardHeaderRow(headerWs) : true;
  const stdMap = headerWs ? getStandardWorksheetColumnMapOnly(headerWs) : {
    statusCol: 10,
    notesCol: 9,
    emailSubjCol: null,
    trackingCol: 11
  };
  let cols = detected.columns.length > 0
    ? detected.columns.map(c => ({ ...c, excelHeader: c.excelHeader || c.header }))
    : STANDARD_HEADERS.slice(0, 10).map((h, i) => ({ colIndex: i + 1, excelHeader: h, header: h }));

  if (autoIsStandard) {
    cols = cols.filter(c => c.colIndex !== stdMap.trackingCol);
    const haveSet = new Set(cols.map(c => c.colIndex));
    STANDARD_HEADERS.slice(0, 10).forEach((h, i) => {
      if (!haveSet.has(i + 1)) {
        cols.push({ colIndex: i + 1, excelHeader: h, header: h });
      }
    });
    cols.sort((a, b) => a.colIndex - b.colIndex);
  }

  const savedOverride = getSavedSchemaOverrideForWorkbook(workingFileHandle.name, activeProfileId);
  const currentMode = (savedOverride && savedOverride.mode) ? savedOverride.mode : (activeSchemaConfig.mode || 'auto');

  const validColSet = new Set(cols.map(c => c.colIndex));
  const trackingColEstimate = (detected.existingTrackingCol && !validColSet.has(detected.existingTrackingCol))
    ? detected.existingTrackingCol
    : (Math.max(...cols.map(c => c.colIndex), 0) + 1);
  const inferUsedSet = new Set();
  const findInfer = (reOrList, markUsed = false) => {
    const patterns = Array.isArray(reOrList) ? reOrList : [reOrList];
    for (const re of patterns) {
      const hit = cols.find(c => !inferUsedSet.has(c.colIndex) && re.test(c.excelHeader || c.header));
      if (hit) {
        if (markUsed) inferUsedSet.add(hit.colIndex);
        return hit.colIndex;
      }
    }
    return null;
  };

  const inferredSt = findInfer([
    /^(request\s*status|status|title\s*status|current\s*status|stage|disposition)$/i,
    /\b(status|stage|disposition)\b/i,
    /^(state)$/i
  ], true);
  const inferredNotes = findInfer([
    /^(action\s*notes?|notes?|comments?|remarks?|action\s*taken)$/i,
    /\b(notes?|comments?|remarks?|action\s*taken|updates?|details?)\b/i
  ], true);
  const inferredTkt = findInfer([
    /^(ticket\s*(#|num|number|id)?|case\s*(#|num|number|id)?|incident\s*(#|id)?|ref\s*(#|id)?)$/i,
    /\b(ticket|case|incident|reference)\b/i
  ], true);
  const inferredPrimary = findInfer([
    /^(email\s*subject|subject|request\s*subject|summary|issue\s*summary)$/i,
    /\b(subject|summary)\b/i,
    /^(vin|lot\s*(#|num|number|numbers)?|lot|title\s*(#|num|number)?|item|request)$/i,
    /\b(vin|lot|request|item|title)\b/i
  ], true) || cols[0].colIndex;
  const inferredSec = findInfer([
    /^(broker\s*name|broker|account\s*name|account|buyer|dealer|customer)$/i,
    /\b(broker|account|dealer|customer|buyer|owner|assigned|agent|rep|dept|department)\b/i
  ], true);
  const inferredAction = findInfer([
    /^(requested\s*action|action\s*type|action|subtype|request\s*type)$/i,
    /\b(action|subtype|category|reason|issue)\b/i
  ], true);

  const pickSavedRole = (field) => {
    if (!savedOverride || savedOverride[field] === undefined) return undefined;
    if (savedOverride[field] === null || savedOverride[field] === 0 || savedOverride[field] === 'none') return null;
    const n = Number(savedOverride[field]);
    return validColSet.has(n) ? n : undefined;
  };

  const roles = {
    primaryCol: pickSavedRole('primaryCol') || (!activeSchemaConfig.isStandardSchema && activeSchemaConfig.primaryCol) || inferredPrimary,
    statusCol: pickSavedRole('statusCol') !== undefined ? pickSavedRole('statusCol') : (!activeSchemaConfig.isStandardSchema ? (activeSchemaConfig.statusCol ?? null) : inferredSt),
    notesCol: pickSavedRole('notesCol') !== undefined ? pickSavedRole('notesCol') : (!activeSchemaConfig.isStandardSchema ? (activeSchemaConfig.notesCol ?? null) : inferredNotes),
    ticketCol: pickSavedRole('ticketCol') !== undefined ? pickSavedRole('ticketCol') : (!activeSchemaConfig.isStandardSchema ? (activeSchemaConfig.ticketCol ?? null) : inferredTkt),
    secondaryCol: pickSavedRole('secondaryCol') !== undefined ? pickSavedRole('secondaryCol') : (!activeSchemaConfig.isStandardSchema ? (activeSchemaConfig.secondaryCol ?? null) : inferredSec),
    actionCol: pickSavedRole('actionCol') !== undefined ? pickSavedRole('actionCol') : (!activeSchemaConfig.isStandardSchema ? (activeSchemaConfig.actionCol ?? null) : inferredAction),
    trackingCol: trackingColEstimate
  };

  let initialCopyCols;
  if (savedOverride && Array.isArray(savedOverride.copyCols)) {
    initialCopyCols = savedOverride.copyCols.map(Number);
  } else if (Array.isArray(activeSchemaConfig.copyCols) && activeSchemaConfig.copyCols.length > 0) {
    initialCopyCols = activeSchemaConfig.copyCols;
  } else if (autoIsStandard) {
    initialCopyCols = [1, 2, 4, 5, 7, 8];
  } else {
    initialCopyCols = cols
      .filter(c => inferDefaultCopyableForCustomColumn(c, roles))
      .map(c => c.colIndex);
  }

  const savedColSettings = (savedOverride && savedOverride.colSettings && typeof savedOverride.colSettings === 'object')
    ? savedOverride.colSettings
    : (activeSchemaConfig.colSettings || {});
  const isStdForDefaults = currentMode === 'standard' || (currentMode === 'auto' && autoIsStandard);
  const defaultsRoles = isStdForDefaults
    ? { primaryCol: 1, ticketCol: 2, secondaryCol: 3, actionCol: 6, statusCol: stdMap.statusCol, notesCol: stdMap.notesCol }
    : roles;

  const initialColSettings = {};
  cols.forEach(c => {
    const existing = savedColSettings[c.colIndex] || savedColSettings[`col_${c.colIndex}`] || {};
    const isExtraStdEmail = Boolean(isStdForDefaults && stdMap.emailSubjCol && c.colIndex === stdMap.emailSubjCol);
    initialColSettings[c.colIndex] = normalizeColSettingEntry(existing, c, {
      showInTable: existing.showInTable !== undefined ? existing.showInTable : (typeof c.showInTable === 'boolean' ? c.showInTable : !isExtraStdEmail),
      showInEditor: existing.showInEditor !== undefined ? existing.showInEditor : (typeof c.showInEditor === 'boolean' ? c.showInEditor : true),
      dataType: inferDefaultDataTypeForColumn({ ...c, header: c.excelHeader || c.header }, defaultsRoles, isStdForDefaults),
      validationSource: inferDefaultValidationSourceForColumn({ ...c, header: c.excelHeader || c.header }, defaultsRoles, isStdForDefaults),
      controlMode: c.colIndex === (defaultsRoles.statusCol) ? 'select' : 'datalist'
    });
  });

  schemaMapperDetectedState = {
    columns: cols,
    autoIsStandard,
    stdMap,
    trackingCol: trackingColEstimate,
    roles,
    copyColsSet: new Set(initialCopyCols),
    colSettings: initialColSettings,
    searchFilter: ''
  };

  if (schemaMapperSubtitle) {
    schemaMapperSubtitle.textContent = `Workbook: ${workingFileHandle.name} • Source Sheet: ${headerWs ? headerWs.name : 'Default'} • ${cols.length} column(s)`;
  }
  if (schemaModeSelect) {
    schemaModeSelect.value = ['auto', 'custom', 'standard'].includes(currentMode) ? currentMode : 'auto';
  }
  if (schemaColSearchInput) {
    schemaColSearchInput.value = '';
  }

  renderSchemaMapperAllColumnsUI();
  schemaMapperModal.classList.add('open');
}

if (btnOpenSchemaMapper) {
  btnOpenSchemaMapper.addEventListener('click', openSchemaMapperModal);
}
if (schemaModeSelect) {
  schemaModeSelect.addEventListener('change', renderSchemaMapperAllColumnsUI);
}
if (schemaColSearchInput) {
  schemaColSearchInput.addEventListener('input', () => {
    if (!schemaMapperDetectedState || !schemaAllColumnsTableBody) return;
    schemaMapperDetectedState.searchFilter = schemaColSearchInput.value;
    const q = String(schemaMapperDetectedState.searchFilter || '').trim().toLowerCase();
    const colSettings = schemaMapperDetectedState.colSettings || {};
    schemaMapperDetectedState.columns.forEach(c => {
      const tr = schemaAllColumnsTableBody.querySelector(`tr[data-schema-col-row="${c.colIndex}"]`);
      if (!tr) return;
      const letter = colNumberToExcelLetters(c.colIndex);
      const excelHdr = c.excelHeader || c.header;
      const cfg = colSettings[c.colIndex] || {};
      const match = !q || `${letter} col ${letter} ${c.colIndex} ${excelHdr} ${cfg.label || ''}`.toLowerCase().includes(q);
      tr.style.display = match ? '' : 'none';
    });
    const modeVal = schemaModeSelect ? schemaModeSelect.value : 'auto';
    const effStd = modeVal === 'standard' || (modeVal === 'auto' && schemaMapperDetectedState.autoIsStandard);
    updateSchemaMapperSummaryAndHeaders(effStd);
  });
}

if (btnSchemaShowAllCols) {
  btnSchemaShowAllCols.addEventListener('click', () => {
    if (!schemaMapperDetectedState) return;
    schemaMapperDetectedState.columns.forEach(c => {
      if (!schemaMapperDetectedState.colSettings[c.colIndex]) {
        schemaMapperDetectedState.colSettings[c.colIndex] = normalizeColSettingEntry({}, c);
      }
      schemaMapperDetectedState.colSettings[c.colIndex].showInTable = true;
      schemaMapperDetectedState.colSettings[c.colIndex].showInEditor = true;
    });
    renderSchemaMapperAllColumnsUI();
  });
}

[
  { chk: chkSchemaAllTable, key: 'showInTable' },
  { chk: chkSchemaAllEditor, key: 'showInEditor' }
].forEach(({ chk, key }) => {
  if (!chk) return;
  chk.addEventListener('change', () => {
    if (!schemaMapperDetectedState) return;
    const checked = Boolean(chk.checked);
    const filteredCols = getFilteredSchemaMapperColumns();
    filteredCols.forEach(c => {
      if (!schemaMapperDetectedState.colSettings[c.colIndex]) {
        schemaMapperDetectedState.colSettings[c.colIndex] = normalizeColSettingEntry({}, c);
      }
      schemaMapperDetectedState.colSettings[c.colIndex][key] = checked;
    });
    renderSchemaMapperAllColumnsUI();
  });
});

if (btnCancelSchemaMapper) {
  btnCancelSchemaMapper.addEventListener('click', () => {
    schemaMapperModal.classList.remove('open');
  });
}
if (schemaMapperModal) {
  schemaMapperModal.addEventListener('click', (e) => {
    if (e.target === schemaMapperModal) schemaMapperModal.classList.remove('open');
  });
}

if (btnResetSchemaMapper) {
  btnResetSchemaMapper.addEventListener('click', async () => {
    if (!workingFileHandle) return;
    saveSchemaOverrideForWorkbook(workingFileHandle.name, null, activeProfileId);
    schemaMapperModal.classList.remove('open');
    await loadWorkbookFromDisk(sheetSelect ? sheetSelect.value : null, { skipStagedRecoveryCheck: true });
    showToast('Reset column mapping, visibility, and field settings to Auto-Detect.', 'info');
  });
}

if (schemaAllColumnsTableBody) {
  schemaAllColumnsTableBody.addEventListener('input', (e) => {
    if (!schemaMapperDetectedState) return;
    const target = e.target;
    const colIdx = parseInt(target.dataset.colIndex, 10);
    if (!Number.isFinite(colIdx)) return;
    const colObj = schemaMapperDetectedState.columns.find(c => c.colIndex === colIdx);
    if (!colObj) return;
    if (!schemaMapperDetectedState.colSettings[colIdx]) {
      schemaMapperDetectedState.colSettings[colIdx] = normalizeColSettingEntry({}, colObj);
    }
    const cfg = schemaMapperDetectedState.colSettings[colIdx];

    if (target.classList.contains('schema-col-label-input')) {
      const excelHdr = String(colObj.excelHeader || colObj.header || '').trim();
      const rawVal = String(target.value || '').replace(/\s+/g, ' ').trim();
      cfg.label = (rawVal && rawVal !== excelHdr) ? rawVal : '';
      const hintEl = target.parentElement ? target.parentElement.querySelector('.schema-col-excel-hint') : null;
      if (hintEl) {
        const valOpts = resolveDropdownOptionsForSource(cfg.validationSource || 'auto', { ...colObj, header: excelHdr }, cfg.customList || '');
        const txt = cfg.label ? `Excel: ${excelHdr} (${valOpts.length} opts)` : (valOpts.length > 0 ? `${valOpts.length} dropdown opt(s)` : '');
        hintEl.textContent = txt;
        hintEl.style.display = txt ? 'block' : 'none';
      }
      const modeVal = schemaModeSelect ? schemaModeSelect.value : 'auto';
      const effStd = modeVal === 'standard' || (modeVal === 'auto' && schemaMapperDetectedState.autoIsStandard);
      updateSchemaMapperSummaryAndHeaders(effStd);
    } else if (target.classList.contains('schema-adv-custom-input')) {
      cfg.customList = target.value;
    }
  });

  schemaAllColumnsTableBody.addEventListener('change', (e) => {
    if (!schemaMapperDetectedState) return;
    const target = e.target;
    const colIdx = parseInt(target.dataset.colIndex, 10);
    if (!Number.isFinite(colIdx)) return;
    const colObj = schemaMapperDetectedState.columns.find(c => c.colIndex === colIdx);
    if (!colObj) return;
    if (!schemaMapperDetectedState.colSettings[colIdx]) {
      schemaMapperDetectedState.colSettings[colIdx] = normalizeColSettingEntry({}, colObj);
    }
    const cfg = schemaMapperDetectedState.colSettings[colIdx];
    const modeVal = schemaModeSelect ? schemaModeSelect.value : 'auto';
    const effectiveStandard = modeVal === 'standard' || (modeVal === 'auto' && schemaMapperDetectedState.autoIsStandard);

    if (target.classList.contains('chk-schema-copy-col')) {
      if (target.checked) {
        schemaMapperDetectedState.copyColsSet.add(colIdx);
      } else {
        schemaMapperDetectedState.copyColsSet.delete(colIdx);
      }
      return;
    }

    if (target.classList.contains('chk-schema-show-table')) {
      cfg.showInTable = Boolean(target.checked);
      const tr = target.closest('tr');
      if (tr) tr.classList.toggle('schema-row-hidden', !cfg.showInTable && !cfg.showInEditor);
      updateSchemaMapperSummaryAndHeaders(effectiveStandard);
      return;
    }

    if (target.classList.contains('chk-schema-show-editor')) {
      cfg.showInEditor = Boolean(target.checked);
      const tr = target.closest('tr');
      if (tr) tr.classList.toggle('schema-row-hidden', !cfg.showInTable && !cfg.showInEditor);
      updateSchemaMapperSummaryAndHeaders(effectiveStandard);
      return;
    }

    if (target.classList.contains('schema-col-role-select') && !effectiveStandard) {
      const newRole = target.value;
      const r = schemaMapperDetectedState.roles;
      const roleKeyMap = {
        primary: 'primaryCol',
        status: 'statusCol',
        notes: 'notesCol',
        ticket: 'ticketCol',
        secondary: 'secondaryCol',
        action: 'actionCol'
      };
      // Clear previous role held by this column
      Object.values(roleKeyMap).forEach(rk => {
        if (r[rk] === colIdx) r[rk] = null;
      });
      // Assign new unique role
      if (newRole && roleKeyMap[newRole]) {
        r[roleKeyMap[newRole]] = colIdx;
      }
      // Guarantee a Primary Subject column always exists
      if (!r.primaryCol) {
        const fallback = schemaMapperDetectedState.columns.find(c =>
          c.colIndex !== r.statusCol && c.colIndex !== r.notesCol && c.colIndex !== colIdx
        ) || schemaMapperDetectedState.columns[0];
        if (fallback) r.primaryCol = fallback.colIndex;
      }
      if (newRole === 'status') {
        schemaMapperDetectedState.copyColsSet.delete(colIdx);
        cfg.controlMode = 'select';
        if (cfg.validationSource === 'auto' || cfg.validationSource === 'none') {
          cfg.validationSource = 'status_list';
        }
      } else if (newRole === 'notes') {
        schemaMapperDetectedState.copyColsSet.delete(colIdx);
        cfg.dataType = 'notes';
      }
      renderSchemaMapperAllColumnsUI();
      return;
    }

    if (target.classList.contains('schema-col-label-input')) {
      const excelHdr = String(colObj.excelHeader || colObj.header || '').trim();
      const cleaned = String(target.value || '').replace(/\s+/g, ' ').trim();
      if (!cleaned) target.value = excelHdr;
      cfg.label = (cleaned && cleaned !== excelHdr) ? cleaned : '';
      updateSchemaMapperSummaryAndHeaders(effectiveStandard);
      return;
    }

    if (target.classList.contains('schema-adv-type-select')) {
      cfg.dataType = target.value;
    } else if (target.classList.contains('schema-adv-list-select')) {
      cfg.validationSource = target.value;
      const rowEl = target.closest('tr');
      if (rowEl) {
        const custInp = rowEl.querySelector('.schema-adv-custom-input');
        const ctrlSel = rowEl.querySelector('.schema-adv-control-select');
        const hintEl = rowEl.querySelector('.schema-col-excel-hint');
        if (custInp) custInp.style.display = cfg.validationSource === 'custom' ? 'block' : 'none';
        if (ctrlSel) ctrlSel.disabled = cfg.validationSource === 'none';
        if (hintEl) {
          const excelHdr = String(colObj.excelHeader || colObj.header || '').trim();
          const valOpts = resolveDropdownOptionsForSource(cfg.validationSource || 'auto', { ...colObj, header: excelHdr }, cfg.customList || '');
          const txt = cfg.label ? `Excel: ${excelHdr} (${valOpts.length} opts)` : (valOpts.length > 0 ? `${valOpts.length} dropdown opt(s)` : '');
          hintEl.textContent = txt;
          hintEl.style.display = txt ? 'block' : 'none';
        }
      }
    } else if (target.classList.contains('schema-adv-control-select')) {
      cfg.controlMode = target.value;
    } else if (target.classList.contains('schema-adv-custom-input')) {
      cfg.customList = target.value;
    }
  });
}

if (schemaMapperForm) {
  schemaMapperForm.addEventListener('submit', async (e) => {
    e.preventDefault();
    if (!workingFileHandle || !schemaMapperDetectedState) return;
    const mode = schemaModeSelect ? schemaModeSelect.value : 'auto';
    const effectiveStandard =
      mode === 'standard' ||
      (mode === 'auto' && schemaMapperDetectedState.autoIsStandard);

    const cols = schemaMapperDetectedState.columns || [];
    const colSettings = JSON.parse(JSON.stringify(schemaMapperDetectedState.colSettings || {}));
    const tableVisibleCount = cols.filter(c => (colSettings[c.colIndex]?.showInTable) !== false).length;
    const editorVisibleCount = cols.filter(c => (colSettings[c.colIndex]?.showInEditor) !== false).length;
    if (tableVisibleCount === 0) {
      showToast('Keep at least 1 column visible in the Daily Table.', 'warning');
      return;
    }
    if (editorVisibleCount === 0) {
      showToast('Keep at least 1 column visible in the Editor Form.', 'warning');
      return;
    }

    const r = schemaMapperDetectedState.roles || {};
    const statusColVal = effectiveStandard
      ? ((schemaMapperDetectedState.stdMap && schemaMapperDetectedState.stdMap.statusCol) || 10)
      : (r.statusCol || null);
    const notesColVal = effectiveStandard
      ? ((schemaMapperDetectedState.stdMap && schemaMapperDetectedState.stdMap.notesCol) || 9)
      : (r.notesCol || null);
    const trackingColVal = schemaMapperDetectedState.trackingCol || null;
    const copyCols = (schemaMapperDetectedState && schemaMapperDetectedState.copyColsSet)
      ? Array.from(schemaMapperDetectedState.copyColsSet)
          .filter(cIdx => cIdx !== statusColVal && cIdx !== notesColVal && cIdx !== trackingColVal)
          .sort((a, b) => a - b)
      : undefined;

    const override = {
      mode,
      primaryCol: effectiveStandard ? 1 : (r.primaryCol || cols[0].colIndex),
      statusCol: effectiveStandard ? null : (r.statusCol || null),
      notesCol: effectiveStandard ? null : (r.notesCol || null),
      ticketCol: effectiveStandard ? 2 : (r.ticketCol || null),
      secondaryCol: effectiveStandard ? 3 : (r.secondaryCol || null),
      actionCol: effectiveStandard ? 6 : (r.actionCol || null),
      ...(Array.isArray(copyCols) ? { copyCols } : {}),
      colSettings
    };
    saveSchemaOverrideForWorkbook(workingFileHandle.name, override, activeProfileId);
    schemaMapperModal.classList.remove('open');
    await loadWorkbookFromDisk(sheetSelect ? sheetSelect.value : null, { skipStagedRecoveryCheck: true });
    showToast(`Saved column configuration (${tableVisibleCount} in Table, ${editorVisibleCount} in Editor).`, 'success');
  });
}
