// ============================================================================
// rollover.js — Unique Request Identity Matching, Chronological Notes Merging,
//               Smart Multi-Sheet / Previous-Sheet Rollover & Startup Init
// ============================================================================

// --- UNIQUE REQUEST IDENTITY & CHRONOLOGICAL ACTION NOTES MERGING ---
const IGNORED_TICKET_PLACEHOLDERS = new Set([
  'n/a', 'na', 'none', 'null', 'tbd', 'pending', '-', '—', '--', '0', 'unknown'
]);

function normalizeTicketId(ticket) {
  const clean = String(ticket || '').trim().toLowerCase().replace(/^#+\s*/, '');
  if (!clean || IGNORED_TICKET_PLACEHOLDERS.has(clean)) return '';
  return clean;
}

function normalizeMatchText(str) {
  return String(str || '').trim().toLowerCase().replace(/\s+/g, ' ');
}

function normalizeLotsSignature(lots) {
  if (!lots) return '';
  const tokens = String(lots)
    .split(/[,;/|\s]+/)
    .map(s => s.trim().toLowerCase())
    .filter(s => s.length > 0 && s !== '—')
    .sort();
  return tokens.join(',');
}

function normalizeDateTabString(tabName) {
  const parts = String(tabName || '').trim().split('-').map(s => s.trim());
  if (parts.length !== 3) return String(tabName || '').trim();
  let [m, d, y] = parts;
  if (y.length === 2) y = '20' + y;
  return `${m.padStart(2, '0')}-${d.padStart(2, '0')}-${y}`;
}

/**
 * Determines whether two rows across daily sheets represent the same unique
 * support request—even if an older sheet had no Column K Tracking ID or received
 * a separate backfilled UUID before rollover.
 */
function areRowsSameUniqueRequest(rowA, rowB) {
  if (!rowA || !rowB) return false;

  const keyA = String(rowA.key || '').trim().toLowerCase();
  const keyB = String(rowB.key || '').trim().toLowerCase();
  if (keyA && keyB && keyA === keyB) return true;

  const tokensA = typeof splitNormalizedTicketTokens === 'function'
    ? splitNormalizedTicketTokens(rowA.ticket)
    : (normalizeTicketId(rowA.ticket) ? [normalizeTicketId(rowA.ticket).toUpperCase()] : []);
  const tokensB = typeof splitNormalizedTicketTokens === 'function'
    ? splitNormalizedTicketTokens(rowB.ticket)
    : (normalizeTicketId(rowB.ticket) ? [normalizeTicketId(rowB.ticket).toUpperCase()] : []);
  const hasSharedTicket = tokensA.length > 0 && tokensB.length > 0 && tokensA.some(t => tokensB.includes(t));

  // Explicit, non-overlapping Ticket Numbers indicate distinct requests
  if (tokensA.length > 0 && tokensB.length > 0 && !hasSharedTicket) {
    return false;
  }

  // Custom Department Schema identity matching
  if (rowA.isCustomSchema || rowB.isCustomSchema || (activeSchemaConfig && !activeSchemaConfig.isStandardSchema)) {
    if (hasSharedTicket) return true;
    const cols = (activeSchemaConfig && Array.isArray(activeSchemaConfig.columns)) ? activeSchemaConfig.columns : [];
    const cvA = rowA.customValues || {};
    const cvB = rowB.customValues || {};
    const pCol = activeSchemaConfig ? activeSchemaConfig.primaryCol : 1;
    const pA = normalizeMatchText(cvA[`col_${pCol}`] || rowA.subject);
    const pB = normalizeMatchText(cvB[`col_${pCol}`] || rowB.subject);
    if ((pA || pB) && pA !== pB) return false;

    let populatedMatches = 0;
    for (const c of cols) {
      if (c.colIndex === activeSchemaConfig.statusCol || c.colIndex === activeSchemaConfig.notesCol || c.colIndex === activeSchemaConfig.ticketCol) {
        continue;
      }
      const rawA = String(cvA[`col_${c.colIndex}`] || '').trim();
      const rawB = String(cvB[`col_${c.colIndex}`] || '').trim();
      const vA = UUID_REGEX.test(rawA) ? '' : normalizeMatchText(rawA);
      const vB = UUID_REGEX.test(rawB) ? '' : normalizeMatchText(rawB);
      if (vA && vB && vA !== vB) return false;
      if (vA && vB && vA === vB) populatedMatches++;
    }
    return populatedMatches >= 2 || (populatedMatches >= 1 && cols.length <= 3);
  }

  const subjA = normalizeMatchText(rowA.subject);
  const subjB = normalizeMatchText(rowB.subject);
  const masterA = normalizeMatchText(rowA.master);
  const masterB = normalizeMatchText(rowB.master);
  const brokerA = normalizeMatchText(rowA.broker);
  const brokerB = normalizeMatchText(rowB.broker);
  const acctA = masterA || brokerA;
  const acctB = masterB || brokerB;
  const bidderA = normalizeMatchText(rowA.bidder);
  const bidderB = normalizeMatchText(rowB.bidder);
  const actionA = normalizeMatchText(rowA.action);
  const actionB = normalizeMatchText(rowB.action);
  const yardA = normalizeMatchText(rowA.yard);
  const yardB = normalizeMatchText(rowB.yard);
  const lotsA = normalizeLotsSignature(rowA.lots);
  const lotsB = normalizeLotsSignature(rowB.lots);

  const accountsMatch =
    (masterA && masterB && masterA === masterB) ||
    (brokerA && brokerB && brokerA === brokerB) ||
    (!acctA && !acctB);

  // Case A: Shared valid Ticket Number + compatible Lot Numbers & Account
  if (hasSharedTicket) {
    const lotsCompatible = (lotsA === lotsB) || !lotsA || !lotsB;
    if (lotsCompatible && (accountsMatch || !acctA || !acctB)) {
      return true;
    }
  }

  // Case B: Exact core field match (Subject + Account + Bidder + Action + Yard + Lots)
  const populatedCount = [subjA, acctA, bidderA, actionA, lotsA].filter(Boolean).length;
  if (
    populatedCount >= 2 &&
    subjA === subjB &&
    accountsMatch &&
    bidderA === bidderB &&
    actionA === actionB &&
    yardA === yardB &&
    lotsA === lotsB
  ) {
    return true;
  }

  // Case C: Same Subject + same Account + same non-empty Lot Numbers
  if (
    subjA && subjA === subjB &&
    acctA && acctB && accountsMatch &&
    lotsA && lotsA === lotsB &&
    (!bidderA || !bidderB || bidderA === bidderB)
  ) {
    return true;
  }

  return false;
}

function parseTimestampTaggedNoteLine(rawLine) {
  if (typeof parseUniformNoteLine === 'function') {
    const u = parseUniformNoteLine(rawLine);
    if (!u) return null;
    return {
      hasExplicitStamp: u.hasExplicitStamp,
      rawStamp: u.canonicalStamp || null,
      normDate: u.normDate,
      hasTime: u.hasTime,
      coreText: u.coreText,
      normCore: u.normCore
    };
  }
  const trimmed = String(rawLine || '').trim();
  if (!trimmed || trimmed === '—') return null;

  const match = trimmed.match(/^\[(\d{1,2}[/-]\d{1,2}[/-]\d{2,4}(?:\s+[^\]]*)?)\]\s*(.*)$/);
  if (match) {
    const rawStamp = match[1].trim();
    const coreText = match[2].trim();
    if (!coreText) return null;
    const datePartMatch = rawStamp.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})(.*)$/);
    let normDate = rawStamp.toLowerCase();
    let hasTime = false;
    if (datePartMatch) {
      let [, m, d, y, rest] = datePartMatch;
      if (y.length === 2) y = '20' + y;
      normDate = `${m.padStart(2, '0')}-${d.padStart(2, '0')}-${y}`;
      hasTime = Boolean(rest && rest.trim().length > 0);
    }
    return {
      hasExplicitStamp: true,
      rawStamp,
      normDate,
      hasTime,
      coreText,
      normCore: normalizeMatchText(coreText)
    };
  }

  return {
    hasExplicitStamp: false,
    rawStamp: null,
    normDate: null,
    hasTime: false,
    coreText: trimmed,
    normCore: normalizeMatchText(trimmed)
  };
}

/**
 * Chronologically appends and deduplicates Action Notes across all daily entries
 * for a unique request so rolling over carries forward every day's notes without
 * duplicating lines already carried over on intermediate days.
 */
function mergeChronologicalActionNotes(entries) {
  if (!Array.isArray(entries) || entries.length === 0) return '';

  const sortedEntries = [...entries].sort((a, b) => {
    const diff = parseDateTab(a.sheetName) - parseDateTab(b.sheetName);
    return diff !== 0 ? diff : (a.rowNumber || 0) - (b.rowNumber || 0);
  });

  const collected = []; // [{ normDate, hasTime, normCore, formatted }]
  const stripAuthorForMatch = (nc) => String(nc || '').replace(/^\([^)]{1,60}\)\s+/, '').trim();

  sortedEntries.forEach(entry => {
    const rawNotes = String(entry.notes || '').trim();
    if (!rawNotes || rawNotes === '—') return;

    const entryNormDate = normalizeDateTabString(entry.sheetName);
    const lines = rawNotes.split(/\r?\n/);

    lines.forEach(line => {
      const parsed = parseTimestampTaggedNoteLine(line);
      if (!parsed) return;

      const effectiveDate = parsed.normDate || entryNormDate;
      const formattedLine = parsed.hasExplicitStamp
        ? `[${parsed.rawStamp}] ${parsed.coreText}`
        : (effectiveDate ? `[${effectiveDate}] ${parsed.coreText}` : parsed.coreText);

      const candBase = stripAuthorForMatch(parsed.normCore);
      const existingIdx = collected.findIndex(item => {
        if (item.normCore === parsed.normCore) {
          if (!parsed.hasExplicitStamp) return true;
          if (item.normDate === effectiveDate) return true;
          return false;
        }
        if (candBase && stripAuthorForMatch(item.normCore) === candBase && item.normDate === effectiveDate) {
          return true;
        }
        return false;
      });

      if (existingIdx !== -1) {
        if (parsed.hasTime && !collected[existingIdx].hasTime) {
          collected[existingIdx].hasTime = true;
          collected[existingIdx].formatted = formattedLine;
        }
        return;
      }

      collected.push({
        normDate: effectiveDate,
        hasTime: parsed.hasTime,
        normCore: parsed.normCore,
        formatted: formattedLine
      });
    });
  });

  return collected.map(c => c.formatted).join('\n');
}

function extractNoteCoresSet(rawNotes) {
  const set = new Set();
  const trimmed = String(rawNotes || '').trim();
  if (!trimmed || trimmed === '—') return set;
  trimmed.split(/\r?\n/).forEach(line => {
    const parsed = parseTimestampTaggedNoteLine(line);
    if (parsed && parsed.normCore) {
      set.add(parsed.normCore);
    }
  });
  return set;
}

// --- 7. SMART MULTI-SHEET & IDEMPOTENT ROLLOVER ENGINE WITH FUTURE DATE HANDLING ---
let rolloverPriorWorkbookName = '';
let rolloverPriorWbUserTouched = false;
let rolloverPriorWbPinnedByCaller = false;
let cachedPriorWorkbookRolloverSnapshot = null;
let priorWorkbookLoadingName = '';
let priorWorkbookLoadError = '';
let priorWorkbookLoadToken = 0;

function getOtherCandidateWorkbooksForRollover(currentFileName = '') {
  const curName = String(currentFileName || (typeof workingFileHandle !== 'undefined' && workingFileHandle ? workingFileHandle.name : '') || '').trim();
  const curLower = curName.toLowerCase();
  const list = (typeof availableWorkbooks !== 'undefined' && Array.isArray(availableWorkbooks)) ? availableWorkbooks : [];
  const filtered = list.filter(wb => {
    if (!wb || !wb.name || !wb.handle) return false;
    if (curLower && wb.name.toLowerCase() === curLower) return false;
    if (/\b(template|make a copy)\b/i.test(wb.name)) return false;
    return true;
  });
  if (filtered.length <= 1) return filtered;

  const seriesFn = typeof getWorkbookSeriesKey === 'function' ? getWorkbookSeriesKey : (n => String(n || '').toLowerCase());
  const weightFn = typeof extractMonthYearWeight === 'function' ? extractMonthYearWeight : ((_, fb) => fb || 0);
  const curSeries = curName ? seriesFn(curName) : '';
  const curEntry = curLower ? list.find(w => w && w.name && w.name.toLowerCase() === curLower) : null;
  const curWeight = curEntry && typeof curEntry.sortWeight === 'number'
    ? curEntry.sortWeight
    : (curName ? weightFn(curName, Date.now()) : Date.now());

  const bucketFor = (wb) => {
    const candSeries = seriesFn(wb.name);
    const candWeight = typeof wb.sortWeight === 'number' ? wb.sortWeight : weightFn(wb.name, wb.lastModified || 0);
    const sameSeries = Boolean(curSeries && candSeries && candSeries === curSeries);
    if (sameSeries) {
      if (candWeight > 0 && curWeight > 0 && candWeight < curWeight) return 0;
      if (candWeight > 0 && curWeight > 0 && candWeight === curWeight) return 1;
      return 2;
    }
    if (candWeight > 0 && curWeight > 0 && candWeight < curWeight) return 3;
    return 4;
  };

  return [...filtered].sort((a, b) => {
    const ba = bucketFor(a);
    const bb = bucketFor(b);
    if (ba !== bb) return ba - bb;
    const wa = typeof a.sortWeight === 'number' ? a.sortWeight : 0;
    const wb = typeof b.sortWeight === 'number' ? b.sortWeight : 0;
    if (wb !== wa) return wb - wa;
    return (b.lastModified || 0) - (a.lastModified || 0);
  });
}

function findDefaultPriorWorkbookEntry(currentFileName = '') {
  const candidates = getOtherCandidateWorkbooksForRollover(currentFileName);
  return candidates.length > 0 ? candidates[0] : null;
}

function inferExternalWorkbookCustomRoles(cols, existingTrackingCol, savedOverride = null) {
  const validColSet = new Set(cols.map(c => c.colIndex));
  const pickValidOverride = (val) => {
    if (val === 0 || val === '0' || val === 'none') return null;
    const n = Number(val);
    return Number.isFinite(n) && validColSet.has(n) ? n : undefined;
  };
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
    (cols[0] ? cols[0].colIndex : 1);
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
  const trackingCol = (existingTrackingCol && !validColSet.has(existingTrackingCol))
    ? existingTrackingCol
    : (maxVisibleCol + 1);

  return {
    columns: cols,
    primaryCol,
    ticketCol,
    secondaryCol,
    actionCol,
    statusCol,
    notesCol,
    trackingCol
  };
}

/**
 * Pure read-only extraction of daily rows from an external prior-month workbook.
 * Never mutates global workbook state, schema state, or the external file.
 */
function extractExternalWorkbookRolloverSnapshot(extWb, extFileName, lastModified = 0) {
  if (!extWb || typeof extWb.eachSheet !== 'function') {
    return { fileName: extFileName || '', lastModified, dateSheets: [], rows: [], isCustomSchema: false };
  }

  const localMasterAccounts = [];
  const masterWs = typeof getMasterAccountsWorksheet === 'function' ? getMasterAccountsWorksheet(extWb) : null;
  if (masterWs) {
    masterWs.eachRow({ includeEmpty: false }, (row, rowNumber) => {
      if (rowNumber === 1) return;
      const b = cellText(row, 1);
      const m = cellText(row, 2).toUpperCase();
      if (b || m) localMasterAccounts.push({ broker: b, master: m });
    });
  }
  const masterLookupList = localMasterAccounts.length > 0
    ? localMasterAccounts
    : (typeof masterAccountsMap !== 'undefined' && Array.isArray(masterAccountsMap) ? masterAccountsMap : []);
  const resolveExtBroker = (masterVal, rawBrokerVal) => {
    const cleanBroker = String(rawBrokerVal || '').trim();
    if (cleanBroker) return cleanBroker;
    const cleanMaster = String(masterVal || '').trim().toLowerCase();
    if (!cleanMaster) return '';
    const hit = masterLookupList.find(m => String((m && m.master) || '').trim().toLowerCase() === cleanMaster);
    return hit ? hit.broker : '';
  };

  const extOverride = typeof getSavedSchemaOverrideForWorkbook === 'function'
    ? getSavedSchemaOverrideForWorkbook(extFileName, activeProfileId)
    : null;
  const refWs = typeof findPrimarySchemaHeaderWorksheet === 'function'
    ? findPrimarySchemaHeaderWorksheet(extWb)
    : null;
  const detectedRef = (refWs && typeof extractDetectedRow1HeadersFromSheet === 'function')
    ? extractDetectedRow1HeadersFromSheet(refWs)
    : { columns: [], existingTrackingCol: null, maxCol: 0 };
  const autoIsStd = refWs && typeof isBrokerStandardHeaderRow === 'function'
    ? isBrokerStandardHeaderRow(refWs)
    : true;
  const overrideMode = (extOverride && ['auto', 'custom', 'standard'].includes(extOverride.mode))
    ? extOverride.mode
    : 'auto';
  let extIsStandard = overrideMode === 'standard'
    ? true
    : (overrideMode === 'custom' ? false : autoIsStd);
  if (!extIsStandard && detectedRef.columns.length === 0) {
    extIsStandard = true;
  }

  const extDailyWorksheets = [];
  extWb.eachSheet((ws) => {
    const name = String(ws.name || '').trim();
    if (DATE_TAB_REGEX.test(name)) {
      extDailyWorksheets.push({ name, ws });
    }
  });
  extDailyWorksheets.sort((a, b) => parseDateTab(a.name) - parseDateTab(b.name));

  const extRows = [];
  const defaultStatusVal = getDefaultStatus();
  const targetIsCustom = Boolean(activeSchemaConfig && !activeSchemaConfig.isStandardSchema && Array.isArray(activeSchemaConfig.columns));
  const targetColsByNormHeader = new Map();
  if (targetIsCustom) {
    activeSchemaConfig.columns.forEach(tc => {
      const nh = normalizeMatchText(tc.excelHeader || tc.header);
      if (nh && !targetColsByNormHeader.has(nh)) {
        targetColsByNormHeader.set(nh, tc);
      }
    });
  }

  const extRoles = !extIsStandard
    ? inferExternalWorkbookCustomRoles(detectedRef.columns, detectedRef.existingTrackingCol, extOverride)
    : null;

  extDailyWorksheets.forEach(({ name: sheetName, ws }) => {
    const usedKeysOnSheet = new Set();

    if (!extIsStandard && extRoles) {
      const sheetDet = typeof extractDetectedRow1HeadersFromSheet === 'function'
        ? extractDetectedRow1HeadersFromSheet(ws)
        : detectedRef;
      const customCols = (sheetDet && Array.isArray(sheetDet.columns) && sheetDet.columns.length > 0)
        ? sheetDet.columns
        : extRoles.columns;
      const trackingCol = (sheetDet && sheetDet.existingTrackingCol && !customCols.some(c => c.colIndex === sheetDet.existingTrackingCol))
        ? sheetDet.existingTrackingCol
        : extRoles.trackingCol;

      ws.eachRow({ includeEmpty: false }, (row, rowNumber) => {
        if (rowNumber === 1) return;
        const tVal = cellText(row, trackingCol).toLowerCase();
        if (tVal && UUID_REGEX.test(tVal)) {
          usedKeysOnSheet.add(tVal);
        } else if (extRoles.statusCol) {
          const stVal = cellText(row, extRoles.statusCol);
          if (UUID_REGEX.test(stVal)) usedKeysOnSheet.add(stVal.toLowerCase());
        }
      });

      ws.eachRow({ includeEmpty: false }, (row, rowNumber) => {
        if (rowNumber === 1) return;
        const rawCustomValues = {};
        let hasAnyVisibleValue = false;
        let legacyUuidFromVisible = '';

        customCols.forEach(c => {
          let v = cellText(row, c.colIndex);
          if (v && UUID_REGEX.test(v)) {
            if (!legacyUuidFromVisible) legacyUuidFromVisible = v.toLowerCase();
            v = '';
          } else if (c.colIndex === extRoles.ticketCol && v) {
            v = v.toUpperCase();
          }
          rawCustomValues[`col_${c.colIndex}`] = v;
          if (v !== '') hasAnyVisibleValue = true;
        });

        let statusRaw = extRoles.statusCol ? (rawCustomValues[`col_${extRoles.statusCol}`] || cellText(row, extRoles.statusCol)) : '';
        if (statusRaw && UUID_REGEX.test(statusRaw)) {
          if (!legacyUuidFromVisible) legacyUuidFromVisible = statusRaw.toLowerCase();
          statusRaw = '';
          if (extRoles.statusCol) rawCustomValues[`col_${extRoles.statusCol}`] = '';
        }

        let notesRaw = extRoles.notesCol ? (rawCustomValues[`col_${extRoles.notesCol}`] || cellText(row, extRoles.notesCol)) : '';
        if (notesRaw && UUID_REGEX.test(notesRaw)) {
          if (!legacyUuidFromVisible) legacyUuidFromVisible = notesRaw.toLowerCase();
          notesRaw = '';
          if (extRoles.notesCol) rawCustomValues[`col_${extRoles.notesCol}`] = '';
        }

        if (statusRaw !== '' || notesRaw !== '') hasAnyVisibleValue = true;
        if (!hasAnyVisibleValue) return;

        let alignedCustomValues = rawCustomValues;
        if (targetIsCustom) {
          alignedCustomValues = {};
          let anyHeaderMapped = false;
          customCols.forEach(ec => {
            const nh = normalizeMatchText(ec.excelHeader || ec.header);
            const targetCol = nh ? targetColsByNormHeader.get(nh) : null;
            if (targetCol) {
              alignedCustomValues[`col_${targetCol.colIndex}`] = rawCustomValues[`col_${ec.colIndex}`] || '';
              anyHeaderMapped = true;
            }
          });
          if (!anyHeaderMapped) {
            alignedCustomValues = rawCustomValues;
          }
        }

        const subject = extRoles.primaryCol ? (rawCustomValues[`col_${extRoles.primaryCol}`] || '') : '';
        const ticket = extRoles.ticketCol ? (rawCustomValues[`col_${extRoles.ticketCol}`] || '').toUpperCase() : '';
        const broker = extRoles.secondaryCol ? (rawCustomValues[`col_${extRoles.secondaryCol}`] || '') : '';
        const action = extRoles.actionCol ? (rawCustomValues[`col_${extRoles.actionCol}`] || '') : '';

        let key = cellText(row, trackingCol).toLowerCase();
        if (!key || !UUID_REGEX.test(key)) {
          const cacheKey = `${extFileName || 'ext_wb'}::${sheetName}::${rowNumber}`;
          const candidateRow = {
            subject, ticket, broker, master: '', bidder: '', action, yard: '', lots: '',
            customValues: alignedCustomValues,
            isCustomSchema: true,
            key: legacyUuidFromVisible || ''
          };
          let inheritedKey = '';
          for (let i = extRows.length - 1; i >= 0; i--) {
            const prior = extRows[i];
            if (prior.sheetName === sheetName) continue;
            if (usedKeysOnSheet.has(prior.key)) continue;
            if (areRowsSameUniqueRequest(prior, candidateRow)) {
              inheritedKey = prior.key;
              break;
            }
          }
          if (inheritedKey) {
            key = inheritedKey;
          } else if (legacyUuidFromVisible) {
            key = legacyUuidFromVisible;
          } else if (typeof legacyBackfillMap !== 'undefined' && legacyBackfillMap.has(cacheKey) && !usedKeysOnSheet.has(legacyBackfillMap.get(cacheKey))) {
            key = legacyBackfillMap.get(cacheKey);
          } else {
            key = generateTrackingGuid();
            if (typeof legacyBackfillMap !== 'undefined') legacyBackfillMap.set(cacheKey, key);
          }
          usedKeysOnSheet.add(key);
        } else {
          usedKeysOnSheet.add(key);
        }

        let resolvedStatus = statusRaw;
        if (!resolvedStatus && extRoles.statusCol) {
          for (let i = extRows.length - 1; i >= 0; i--) {
            const prior = extRows[i];
            if (prior.key === key && prior.status && !UUID_REGEX.test(prior.status)) {
              resolvedStatus = prior.status;
              break;
            }
          }
        }
        const finalStatus = extRoles.statusCol ? (resolvedStatus || defaultStatusVal) : (resolvedStatus || 'Open');
        if (extRoles.statusCol && alignedCustomValues === rawCustomValues) {
          alignedCustomValues[`col_${extRoles.statusCol}`] = finalStatus;
        } else if (targetIsCustom && activeSchemaConfig.statusCol) {
          alignedCustomValues[`col_${activeSchemaConfig.statusCol}`] = finalStatus;
        }

        extRows.push({
          sheetName,
          rowNumber,
          subject,
          ticket,
          broker,
          master: '',
          bidder: '',
          action,
          yard: '',
          lots: '',
          notes: notesRaw,
          status: finalStatus,
          key,
          customValues: alignedCustomValues,
          isCustomSchema: true,
          _fromExternalWorkbook: true,
          _sourceWorkbookName: extFileName
        });
      });
      return;
    }

    // Standard 11-col or Template 12-col daily tab extraction
    const colMap = typeof getStandardWorksheetColumnMapOnly === 'function'
      ? getStandardWorksheetColumnMapOnly(ws)
      : { isTemplateLayout: false, statusCol: 10, notesCol: 9, emailSubjCol: null, trackingCol: 11 };

    ws.eachRow({ includeEmpty: false }, (row, rowNumber) => {
      if (rowNumber === 1) return;
      const existingKey = cellText(row, colMap.trackingCol).toLowerCase();
      if (existingKey && UUID_REGEX.test(existingKey)) {
        usedKeysOnSheet.add(existingKey);
      } else if (colMap.isTemplateLayout) {
        const col11Text = cellText(row, 11);
        if (UUID_REGEX.test(col11Text)) usedKeysOnSheet.add(col11Text.toLowerCase());
      }
    });

    ws.eachRow({ includeEmpty: false }, (row, rowNumber) => {
      if (rowNumber === 1) return;
      const subject = cellText(row, 1);
      const ticket = cellText(row, 2).toUpperCase();
      const master = cellText(row, 4).toUpperCase();
      const rawBroker = cellText(row, 3);
      const broker = resolveExtBroker(master, rawBroker);
      const bidder = cellText(row, 5).toUpperCase();
      const action = cellText(row, 6);
      const yard = cellText(row, 7).toUpperCase();
      const lots = cellText(row, 8);

      let status = cellText(row, colMap.statusCol);
      let notes = cellText(row, colMap.notesCol);
      if (
        colMap.isTemplateLayout &&
        notes &&
        typeof KNOWN_STATUS_VALUES !== 'undefined' &&
        KNOWN_STATUS_VALUES.has(notes.toLowerCase()) &&
        (!status || !KNOWN_STATUS_VALUES.has(status.toLowerCase()))
      ) {
        const tmp = status;
        status = notes;
        notes = tmp;
      }

      const emailSubj = colMap.emailSubjCol ? cellText(row, colMap.emailSubjCol) : '';
      const hasData = [subject, ticket, broker, master, bidder, action, yard, lots, notes, status, emailSubj].some(v => v !== '');
      if (!hasData) return;

      let key = cellText(row, colMap.trackingCol).toLowerCase();
      if ((!key || !UUID_REGEX.test(key)) && colMap.isTemplateLayout) {
        const col11Text = cellText(row, 11);
        if (UUID_REGEX.test(col11Text)) {
          key = col11Text.toLowerCase();
        }
      }
      if (!key || !UUID_REGEX.test(key)) {
        const cacheKey = `${extFileName || 'ext_wb'}::${sheetName}::${rowNumber}`;
        const candidateRow = { subject, ticket, broker, master, bidder, action, yard, lots, key: '' };
        let inheritedKey = '';
        for (let i = extRows.length - 1; i >= 0; i--) {
          const prior = extRows[i];
          if (prior.sheetName === sheetName) continue;
          if (usedKeysOnSheet.has(prior.key)) continue;
          if (areRowsSameUniqueRequest(prior, candidateRow)) {
            inheritedKey = prior.key;
            break;
          }
        }
        if (inheritedKey) {
          key = inheritedKey;
        } else if (typeof legacyBackfillMap !== 'undefined' && legacyBackfillMap.has(cacheKey) && !usedKeysOnSheet.has(legacyBackfillMap.get(cacheKey))) {
          key = legacyBackfillMap.get(cacheKey);
        } else {
          key = generateTrackingGuid();
          if (typeof legacyBackfillMap !== 'undefined') legacyBackfillMap.set(cacheKey, key);
        }
        usedKeysOnSheet.add(key);
      } else {
        usedKeysOnSheet.add(key);
      }

      extRows.push({
        sheetName,
        rowNumber,
        subject,
        ticket,
        broker,
        master,
        bidder,
        action,
        yard,
        lots,
        notes,
        status: status || defaultStatusVal,
        key,
        ...(colMap.emailSubjCol && emailSubj ? { customValues: { [`col_${colMap.emailSubjCol}`]: emailSubj } } : {}),
        _fromExternalWorkbook: true,
        _sourceWorkbookName: extFileName
      });
    });
  });

  return {
    fileName: extFileName || '',
    lastModified,
    dateSheets: extDailyWorksheets.map(d => d.name).reverse(),
    rows: extRows,
    isCustomSchema: !extIsStandard
  };
}

async function loadPriorWorkbookRolloverSnapshot(fileName, { forceReload = false } = {}) {
  if (!fileName) return null;
  const list = (typeof availableWorkbooks !== 'undefined' && Array.isArray(availableWorkbooks)) ? availableWorkbooks : [];
  const entry = list.find(w => w && w.name === fileName) ||
    list.find(w => w && w.name && w.name.toLowerCase() === String(fileName).toLowerCase());
  if (!entry || !entry.handle) {
    throw new Error(`Workbook "${fileName}" was not found in the Agent Folder.`);
  }

  const file = await entry.handle.getFile();
  if (
    !forceReload &&
    cachedPriorWorkbookRolloverSnapshot &&
    cachedPriorWorkbookRolloverSnapshot.fileName === entry.name &&
    cachedPriorWorkbookRolloverSnapshot.lastModified === file.lastModified
  ) {
    return cachedPriorWorkbookRolloverSnapshot;
  }

  const buf = await file.arrayBuffer();
  const sanitized = typeof sanitizeXlsxBufferForExcelJS === 'function'
    ? sanitizeXlsxBufferForExcelJS(buf)
    : buf;
  const extWb = new ExcelJS.Workbook();
  await extWb.xlsx.load(sanitized);

  const snapshot = extractExternalWorkbookRolloverSnapshot(extWb, entry.name, file.lastModified);
  cachedPriorWorkbookRolloverSnapshot = snapshot;
  return snapshot;
}

function getActivePriorWorkbookSnapshotForPreview() {
  if (!rolloverPriorWorkbookName) return null;
  if (
    cachedPriorWorkbookRolloverSnapshot &&
    cachedPriorWorkbookRolloverSnapshot.fileName === rolloverPriorWorkbookName
  ) {
    return cachedPriorWorkbookRolloverSnapshot;
  }
  return null;
}

function triggerPriorWorkbookSnapshotLoad(fileName) {
  if (!fileName) {
    priorWorkbookLoadingName = '';
    priorWorkbookLoadError = '';
    priorWorkbookLoadToken++;
    updateRolloverModalPreview();
    return;
  }

  if (
    cachedPriorWorkbookRolloverSnapshot &&
    cachedPriorWorkbookRolloverSnapshot.fileName === fileName
  ) {
    priorWorkbookLoadingName = '';
    priorWorkbookLoadError = '';
    updateRolloverModalPreview();
    return;
  }

  const myToken = ++priorWorkbookLoadToken;
  priorWorkbookLoadingName = fileName;
  priorWorkbookLoadError = '';
  updateRolloverModalPreview();

  loadPriorWorkbookRolloverSnapshot(fileName, { forceReload: false })
    .then(() => {
      if (myToken !== priorWorkbookLoadToken) return;
      priorWorkbookLoadingName = '';
      priorWorkbookLoadError = '';
      if (rolloverModal.classList.contains('open')) {
        updateRolloverModalPreview();
      }
    })
    .catch(err => {
      if (myToken !== priorWorkbookLoadToken) return;
      priorWorkbookLoadingName = '';
      priorWorkbookLoadError = err && err.message ? err.message : 'Could not load prior workbook.';
      if (rolloverModal.classList.contains('open')) {
        updateRolloverModalPreview();
      }
    });
}

btnRollover.addEventListener('click', async () => {
  if (!workbook) return;
  try {
    await loadWorkbookFromDisk(sheetSelect.value);
    openRolloverModal();
  } catch (err) {
    console.error('Error preparing rollover modal:', err);
    await showModalAlert({
      title: 'Rollover Read Error',
      message: 'Could not read workbook for rollover: ' + err.message,
      variant: 'danger'
    });
  }
});

btnCancelRollover.addEventListener('click', () => {
  rolloverModal.classList.remove('open');
});

function populateRolloverPriorWorkbookOptions() {
  if (!rolloverPriorWbWrap || !rolloverPriorWorkbookSelect) return [];
  const candidates = getOtherCandidateWorkbooksForRollover();
  if (candidates.length === 0) {
    rolloverPriorWbWrap.style.display = 'none';
    rolloverPriorWorkbookSelect.innerHTML = '';
    rolloverPriorWorkbookName = '';
    return [];
  }

  rolloverPriorWbWrap.style.display = 'flex';
  rolloverPriorWorkbookSelect.innerHTML = '';

  const curName = (typeof workingFileHandle !== 'undefined' && workingFileHandle) ? workingFileHandle.name : 'Current Workbook';
  const noneOpt = document.createElement('option');
  noneOpt.value = '';
  noneOpt.textContent = `Current Workbook Only (${curName})`;
  rolloverPriorWorkbookSelect.appendChild(noneOpt);

  candidates.forEach((cand, idx) => {
    const opt = document.createElement('option');
    opt.value = cand.name;
    opt.textContent = idx === 0
      ? `📂 Previous Tracker: ${cand.name}`
      : `📂 Also include: ${cand.name}`;
    rolloverPriorWorkbookSelect.appendChild(opt);
  });

  return candidates;
}

function openRolloverModal(options = {}) {
  const {
    preferredSourceMode = null,
    preferredTargetDate = null,
    preferredPriorWorkbookName = null
  } = options || {};
  rolloverSourceMode = preferredSourceMode === 'all' ? 'all' : (preferredSourceMode === 'previous' ? 'previous' : 'previous');

  const todayStr = getTodayFormatted();
  const todayTime = parseDateTab(todayStr);
  rolloverTodayBadge.textContent = `Today: ${todayStr}`;

  const latestSheet = dateSheets.length > 0 ? dateSheets[0] : null;
  const latestTime = latestSheet ? parseDateTab(latestSheet) : 0;
  const hasFutureSheet = latestSheet && latestTime > todayTime;

  rolloverPresetBtns.innerHTML = '';
  const presets = [];

  if (hasFutureSheet) {
    const latestCount = allRows.filter(r => r.sheetName === latestSheet).length;
    const nextAfterLatest = addDaysToDateTab(latestSheet, 1);

    rolloverFutureBanner.style.display = 'block';
    rolloverFutureBanner.innerHTML = `
      <strong>Future-Dated Tab Detected:</strong> Your workbook's latest sheet is
      <code>${escapeHtml(latestSheet)}</code> (${latestCount} entry${latestCount === 1 ? '' : 'ies'}),
      which is ahead of today's date (<code>${escapeHtml(todayStr)}</code>).
      Select whether to sync into <strong>${escapeHtml(latestSheet)}</strong>, roll forward to
      <strong>${escapeHtml(nextAfterLatest)}</strong>, or sync into <strong>${escapeHtml(todayStr)}</strong>.
    `;

    presets.push({ label: `Latest Tab (${latestSheet})`, date: latestSheet });
    presets.push({ label: `Next Day (${nextAfterLatest})`, date: nextAfterLatest });
    presets.push({ label: `Today (${todayStr})`, date: todayStr });

    rolloverTargetDate.value = preferredTargetDate || latestSheet;
  } else {
    rolloverFutureBanner.style.display = 'none';
    presets.push({ label: `Today (${todayStr})`, date: todayStr });
    const nextDay = addDaysToDateTab(latestSheet || todayStr, 1);
    if (nextDay !== todayStr) {
      presets.push({ label: `Tomorrow (${nextDay})`, date: nextDay });
    }
    if (latestSheet && latestSheet !== todayStr) {
      presets.push({ label: `Latest Tab (${latestSheet})`, date: latestSheet });
    }
    rolloverTargetDate.value = preferredTargetDate || todayStr;
  }

  if (preferredTargetDate && !presets.some(p => p.date === preferredTargetDate)) {
    presets.unshift({ label: `Selected Tab (${preferredTargetDate})`, date: preferredTargetDate });
  }

  presets.forEach(p => {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'btn-preset';
    btn.textContent = p.label;
    btn.dataset.date = p.date;
    btn.addEventListener('click', () => {
      rolloverTargetDate.value = p.date;
      syncDefaultPriorWorkbookForTargetDate();
      updateRolloverModalPreview();
    });
    rolloverPresetBtns.appendChild(btn);
  });

  const candidates = populateRolloverPriorWorkbookOptions();
  rolloverPriorWbUserTouched = false;
  rolloverPriorWbPinnedByCaller = Boolean(preferredPriorWorkbookName);
  priorWorkbookLoadingName = '';
  priorWorkbookLoadError = '';

  const targetVal = rolloverTargetDate.value.trim();
  const targetTime = DATE_TAB_REGEX.test(targetVal) ? parseDateTab(targetVal) : 0;
  const hasCurPrior = targetTime ? dateSheets.some(name => parseDateTab(name) < targetTime) : dateSheets.length > 0;

  if (preferredPriorWorkbookName && candidates.some(c => c.name === preferredPriorWorkbookName)) {
    rolloverPriorWorkbookName = preferredPriorWorkbookName;
  } else if (!hasCurPrior && candidates.length > 0) {
    rolloverPriorWorkbookName = candidates[0].name;
  } else {
    rolloverPriorWorkbookName = '';
  }

  if (rolloverPriorWorkbookSelect) {
    rolloverPriorWorkbookSelect.value = rolloverPriorWorkbookName;
  }

  rolloverModal.classList.add('open');
  if (rolloverPriorWorkbookName) {
    triggerPriorWorkbookSnapshotLoad(rolloverPriorWorkbookName);
  } else {
    updateRolloverModalPreview();
  }
}

function syncDefaultPriorWorkbookForTargetDate() {
  if (!rolloverPriorWorkbookSelect || rolloverPriorWbUserTouched || rolloverPriorWbPinnedByCaller) return;
  const candidates = getOtherCandidateWorkbooksForRollover();
  if (candidates.length === 0) return;
  const targetVal = rolloverTargetDate.value.trim();
  if (!DATE_TAB_REGEX.test(targetVal)) return;
  const targetTime = parseDateTab(targetVal);
  const hasCurPrior = dateSheets.some(name => parseDateTab(name) < targetTime);
  const nextDefault = hasCurPrior ? '' : candidates[0].name;
  if (nextDefault !== rolloverPriorWorkbookName) {
    rolloverPriorWorkbookName = nextDefault;
    rolloverPriorWorkbookSelect.value = nextDefault;
    if (nextDefault) {
      triggerPriorWorkbookSnapshotLoad(nextDefault);
    }
  }
}

rolloverTargetDate.addEventListener('input', () => {
  syncDefaultPriorWorkbookForTargetDate();
  updateRolloverModalPreview();
});
if (rolloverPriorWorkbookSelect) {
  rolloverPriorWorkbookSelect.addEventListener('change', () => {
    rolloverPriorWbUserTouched = true;
    rolloverPriorWorkbookName = rolloverPriorWorkbookSelect.value;
    if (rolloverPriorWorkbookName) {
      triggerPriorWorkbookSnapshotLoad(rolloverPriorWorkbookName);
    } else {
      priorWorkbookLoadingName = '';
      priorWorkbookLoadError = '';
      priorWorkbookLoadToken++;
      updateRolloverModalPreview();
    }
  });
}
chkIncludeFutureTabs.addEventListener('change', updateRolloverModalPreview);
if (rolloverSourceGroup) {
  rolloverSourceGroup.addEventListener('click', (e) => {
    const btn = e.target.closest('[data-rollover-source]');
    if (!btn || btn.disabled) return;
    const nextMode = btn.dataset.rolloverSource;
    if (nextMode === 'previous' || nextMode === 'all') {
      rolloverSourceMode = nextMode;
      updateRolloverModalPreview();
    }
  });
}
if (rolloverPreviewBox) {
  rolloverPreviewBox.addEventListener('change', (e) => {
    const cb = e.target.closest('.chk-rollover-keep-open');
    if (!cb || !cb.dataset.key) return;
    if (typeof setRowKeepOpenState === 'function') {
      setRowKeepOpenState(cb.dataset.key, Boolean(cb.checked), {
        keepOpenBy: (typeof agentIdentity !== 'undefined' && agentIdentity && agentIdentity.agentName) || 'Agent',
        persist: true
      });
    }
    if (typeof renderList === 'function') renderList();
    if (typeof syncDockKeepOpenButtonUI === 'function') syncDockKeepOpenButtonUI();
    updateRolloverModalPreview();
  });
}

function appendOverdueAutoCloseNote(existingNotes, overdueDays) {
  const base = String(existingNotes || '').trim();
  const stamp = typeof formatCurrentTimestampPrefix === 'function'
    ? formatCurrentTimestampPrefix()
    : `[${getTodayFormatted()}]`;
  const daysNum = Math.max(11, Number(overdueDays || 0));
  const line = `${stamp} Auto-closed after ${daysNum} days Overdue (>${SMART_OVERDUE_AUTO_CLOSE_DAYS}d)`;
  if (!base) return line;
  if (/auto-closed after \d+ days overdue/i.test(base)) return base;
  return `${base}\n${line}`;
}

function buildConsolidatedRolloverItem(entries, baseRow, targetTabName = '') {
  const mergedNotes = mergeChronologicalActionNotes(entries);
  const canonicalRow = entries[entries.length - 1] || baseRow;
  const pickLatestIfUnkeyedMerge = (primaryVal, fieldName) => {
    if (primaryVal && String(primaryVal).trim() !== '') return primaryVal;
    for (let i = entries.length - 1; i >= 0; i--) {
      const candidate = entries[i][fieldName];
      if (candidate && String(candidate).trim() !== '') return candidate;
    }
    return primaryVal;
  };

  let resolvedCustomStatus = baseRow.status && !UUID_REGEX.test(String(baseRow.status).trim())
    ? baseRow.status
    : '';
  if (!resolvedCustomStatus) {
    for (let i = entries.length - 1; i >= 0; i--) {
      const candSt = entries[i].status;
      if (candSt && String(candSt).trim() !== '' && !UUID_REGEX.test(String(candSt).trim())) {
        resolvedCustomStatus = candSt;
        break;
      }
    }
  }
  if (!resolvedCustomStatus) {
    resolvedCustomStatus = getDefaultStatus();
  }

  const itemKey = canonicalRow.key || baseRow.key || '';
  const fallbackRefTab = (entries[entries.length - 1] && entries[entries.length - 1].sheetName) || baseRow.sheetName;
  const overdueMetrics = typeof evaluateRequestOverdueMetrics === 'function'
    ? evaluateRequestOverdueMetrics(entries, targetTabName || fallbackRefTab, resolvedCustomStatus, itemKey)
    : { ageDays: 0, carryCount: entries.length, firstSheet: fallbackRefTab, isWaitingOrHold: false, qualifiesForAutoOverdue: false, overdueDays: 0, keepOpen: false, wouldAutoCloseWithoutKeepOpen: false, qualifiesForAutoClose: false };
  const isActive = typeof isRolloverActiveStatus === 'function'
    ? isRolloverActiveStatus(resolvedCustomStatus)
    : !isCompletedStatus(resolvedCustomStatus);
  const isWaitingOrHold = typeof isWaitingOrHoldStatus === 'function' && isWaitingOrHoldStatus(resolvedCustomStatus);
  const qualifiesOverdue = Boolean(isActive && !isWaitingOrHold && overdueMetrics.qualifiesForAutoOverdue);
  const autoClosedOverdue = Boolean(isActive && overdueMetrics.qualifiesForAutoClose);
  const wouldAutoCloseOverdue = Boolean(isActive && overdueMetrics.wouldAutoCloseWithoutKeepOpen);
  const keptOpenOverdue = Boolean(wouldAutoCloseOverdue && overdueMetrics.keepOpen);
  const autoMutatedToOverdue = Boolean(
    qualifiesOverdue &&
    !autoClosedOverdue &&
    typeof isOverdueStatus === 'function' &&
    !isOverdueStatus(resolvedCustomStatus)
  );
  const targetTime = targetTabName ? parseDateTab(targetTabName) : 0;
  const baseTime = baseRow && baseRow.sheetName ? parseDateTab(baseRow.sheetName) : 0;
  const isCarryingForwardToLaterTab = Boolean(
    targetTabName &&
    (!baseRow.sheetName || baseRow.sheetName !== targetTabName) &&
    (!targetTime || !baseTime || targetTime > baseTime)
  );
  const autoProgressedFromNew = Boolean(
    isActive &&
    !qualifiesOverdue &&
    !autoClosedOverdue &&
    !isWaitingOrHold &&
    typeof isNewStatus === 'function' &&
    isNewStatus(resolvedCustomStatus) &&
    isCarryingForwardToLaterTab
  );
  const nextInProgressLabel = typeof resolveInProgressStatusLabel === 'function'
    ? resolveInProgressStatusLabel()
    : 'In Progress';
  const autoClosedStatusLabel = typeof resolveAutoClosedStatusLabel === 'function'
    ? resolveAutoClosedStatusLabel()
    : 'Closed';
  const effectiveStatus = autoClosedOverdue
    ? autoClosedStatusLabel
    : (qualifiesOverdue
        ? 'Overdue'
        : (autoProgressedFromNew ? nextInProgressLabel : resolvedCustomStatus));
  const finalNotes = autoClosedOverdue
    ? appendOverdueAutoCloseNote(mergedNotes, overdueMetrics.overdueDays)
    : mergedNotes;
  const isOverdueFlag = Boolean(
    isActive && !isWaitingOrHold && !autoClosedOverdue && (
      (typeof isOverdueStatus === 'function' && isOverdueStatus(effectiveStatus)) ||
      qualifiesOverdue
    )
  );

  // Merge ticket tokens comma-delimited across daily entries without duplicates
  const mergedTicket = typeof mergeCommaDelimitedTickets === 'function'
    ? mergeCommaDelimitedTickets(
        baseRow.ticket || '',
        entries.map(e => e.ticket || '')
      ).merged
    : pickLatestIfUnkeyedMerge(baseRow.ticket, 'ticket');

  let consolidatedCustomValues = undefined;

  if (baseRow.customValues || (activeSchemaConfig && !activeSchemaConfig.isStandardSchema)) {
    consolidatedCustomValues = { ...(baseRow.customValues || {}) };
    const cols = (activeSchemaConfig && Array.isArray(activeSchemaConfig.columns)) ? activeSchemaConfig.columns : [];
    cols.forEach(c => {
      const k = `col_${c.colIndex}`;
      if (consolidatedCustomValues[k] && UUID_REGEX.test(String(consolidatedCustomValues[k]).trim())) {
        consolidatedCustomValues[k] = '';
      }
      if (c.colIndex === activeSchemaConfig.notesCol) {
        consolidatedCustomValues[k] = finalNotes;
        return;
      }
      if (c.colIndex === activeSchemaConfig.ticketCol) {
        consolidatedCustomValues[k] = mergedTicket;
        return;
      }
      if (c.colIndex === activeSchemaConfig.statusCol) {
        consolidatedCustomValues[k] = effectiveStatus;
        return;
      }
      if (!consolidatedCustomValues[k] || String(consolidatedCustomValues[k]).trim() === '') {
        for (let i = entries.length - 1; i >= 0; i--) {
          const cand = entries[i].customValues && entries[i].customValues[k];
          if (cand && String(cand).trim() !== '' && !UUID_REGEX.test(String(cand).trim())) {
            consolidatedCustomValues[k] = cand;
            break;
          }
        }
      }
    });
  }

  return {
    ...baseRow,
    key: canonicalRow.key || baseRow.key,
    subject: pickLatestIfUnkeyedMerge(baseRow.subject, 'subject'),
    ticket: mergedTicket,
    broker: pickLatestIfUnkeyedMerge(baseRow.broker, 'broker'),
    master: pickLatestIfUnkeyedMerge(baseRow.master, 'master'),
    bidder: pickLatestIfUnkeyedMerge(baseRow.bidder, 'bidder'),
    action: pickLatestIfUnkeyedMerge(baseRow.action, 'action'),
    yard: pickLatestIfUnkeyedMerge(baseRow.yard, 'yard'),
    lots: pickLatestIfUnkeyedMerge(baseRow.lots, 'lots'),
    notes: finalNotes,
    status: effectiveStatus,
    ...(consolidatedCustomValues ? { customValues: consolidatedCustomValues } : {}),
    _entries: entries,
    _sourceTabCount: entries.length,
    _firstSheet: overdueMetrics.firstSheet || (entries[0] ? entries[0].sheetName : baseRow.sheetName),
    _ageDays: overdueMetrics.ageDays,
    _carryCount: overdueMetrics.carryCount,
    _overdueDays: overdueMetrics.overdueDays || 0,
    _autoOverdue: autoMutatedToOverdue,
    _autoClosedOverdue: autoClosedOverdue,
    _wouldAutoCloseOverdue: wouldAutoCloseOverdue,
    _keptOpenOverdue: keptOpenOverdue,
    _autoProgressedFromNew: autoProgressedFromNew,
    _previousStatus: resolvedCustomStatus,
    _isOverdue: isOverdueFlag,
    _fromExternalWorkbook: entries.some(e => Boolean(e && e._fromExternalWorkbook)),
    _sourceWorkbookName: (entries.find(e => e && e._sourceWorkbookName) || {})._sourceWorkbookName || ''
  };
}

function getRolloverItemDisplayTitle(item) {
  if (!item) return '(Untitled Request)';
  if (item.subject && String(item.subject).trim()) return String(item.subject).trim();
  if (item.ticket && String(item.ticket).trim()) return `Ticket #${String(item.ticket).trim()}`;
  if (item.customValues && activeSchemaConfig && Array.isArray(activeSchemaConfig.columns)) {
    for (const c of activeSchemaConfig.columns) {
      if (c.colIndex === activeSchemaConfig.statusCol || c.colIndex === activeSchemaConfig.notesCol) continue;
      const v = String(item.customValues[`col_${c.colIndex}`] || '').trim();
      if (v && !UUID_REGEX.test(v)) return `${c.header}: ${v}`;
    }
  }
  return `Row ${item.rowNumber || '?'} (${item.sheetName || ''})`;
}

function unifyHistoricalGroupTrackingIds(entries, canonicalKey) {
  if (!Array.isArray(entries) || !canonicalKey || !workbook) return;
  const normCanonical = canonicalKey.trim().toLowerCase();

  entries.forEach(histRow => {
    if (!histRow || histRow._fromExternalWorkbook || !histRow.sheetName || !histRow.rowNumber) return;

    const ws = workbook.getWorksheet(histRow.sheetName);
    if (!ws) return;
    const colMap = getWorksheetColumnMap(ws);
    const excelRow = ws.getRow(histRow.rowNumber);
    let mutated = false;

    // Auto-heal any earlier sheet where Status column held the retroactive UUIDv4
    if (colMap.isCustomSchema && colMap.statusCol) {
      const curStCell = cellText(excelRow, colMap.statusCol);
      if (curStCell && UUID_REGEX.test(curStCell)) {
        const cleanHistSt = (histRow.status && !UUID_REGEX.test(String(histRow.status).trim()))
          ? histRow.status
          : getDefaultStatus();
        excelRow.getCell(colMap.statusCol).value = cleanHistSt;
        mutated = true;
      }
    }

    if (!histRow.key || histRow.key.trim().toLowerCase() !== normCanonical || cellText(excelRow, colMap.trackingCol).trim().toLowerCase() !== normCanonical) {
      // Ensure no other distinct row on the same sheet already holds canonicalKey
      let collision = false;
      ws.eachRow({ includeEmpty: false }, (r, rNum) => {
        if (rNum === 1 || rNum === histRow.rowNumber) return;
        if (cellText(r, colMap.trackingCol).trim().toLowerCase() === normCanonical) {
          collision = true;
        }
      });
      if (!collision) {
        excelRow.getCell(colMap.trackingCol).value = canonicalKey;
        mutated = true;
      }
    }

    if (mutated) {
      excelRow.commit();
    }
  });
}

function computeRolloverAnalysis(targetTabName, includeFutureTabs, sourceMode = rolloverSourceMode, externalSnapshot = null) {
  if (!DATE_TAB_REGEX.test(targetTabName)) {
    return { valid: false };
  }

  const effectiveSourceMode = sourceMode === 'all' ? 'all' : 'previous';
  const targetTime = parseDateTab(targetTabName);
  const targetExists = Boolean(workbook && workbook.getWorksheet(targetTabName));
  const curWorkbookName = (typeof workingFileHandle !== 'undefined' && workingFileHandle) ? workingFileHandle.name : '';

  const curPriorDescriptors = dateSheets
    .filter(name => parseDateTab(name) < targetTime)
    .sort((a, b) => parseDateTab(a) - parseDateTab(b))
    .map(name => ({
      id: `cur::${name}`,
      sheetName: name,
      isExternal: false,
      workbookName: curWorkbookName,
      time: parseDateTab(name),
      rows: allRows.filter(r => r.sheetName === name).sort((a, b) => a.rowNumber - b.rowNumber)
    }));

  const curFutureDescriptors = dateSheets
    .filter(name => parseDateTab(name) > targetTime)
    .sort((a, b) => parseDateTab(a) - parseDateTab(b))
    .map(name => ({
      id: `cur::${name}`,
      sheetName: name,
      isExternal: false,
      workbookName: curWorkbookName,
      time: parseDateTab(name),
      rows: allRows.filter(r => r.sheetName === name).sort((a, b) => a.rowNumber - b.rowNumber)
    }));

  const extPriorDescriptors = (externalSnapshot && Array.isArray(externalSnapshot.dateSheets))
    ? externalSnapshot.dateSheets
        .filter(name => parseDateTab(name) <= targetTime)
        .sort((a, b) => parseDateTab(a) - parseDateTab(b))
        .map(name => ({
          id: `ext::${name}`,
          sheetName: name,
          isExternal: true,
          workbookName: externalSnapshot.fileName || '',
          time: parseDateTab(name),
          rows: (externalSnapshot.rows || []).filter(r => r.sheetName === name).sort((a, b) => a.rowNumber - b.rowNumber)
        }))
    : [];

  const extFutureDescriptors = (externalSnapshot && Array.isArray(externalSnapshot.dateSheets))
    ? externalSnapshot.dateSheets
        .filter(name => parseDateTab(name) > targetTime)
        .sort((a, b) => parseDateTab(a) - parseDateTab(b))
        .map(name => ({
          id: `ext::${name}`,
          sheetName: name,
          isExternal: true,
          workbookName: externalSnapshot.fileName || '',
          time: parseDateTab(name),
          rows: (externalSnapshot.rows || []).filter(r => r.sheetName === name).sort((a, b) => a.rowNumber - b.rowNumber)
        }))
    : [];

  const priorDescriptors = [...extPriorDescriptors, ...curPriorDescriptors]
    .sort((a, b) => (a.time - b.time) || ((a.isExternal ? 0 : 1) - (b.isExternal ? 0 : 1)));
  const futureDescriptors = [...extFutureDescriptors, ...curFutureDescriptors]
    .sort((a, b) => (a.time - b.time) || ((a.isExternal ? 0 : 1) - (b.isExternal ? 0 : 1)));

  const curImmediatePrev = curPriorDescriptors.length > 0 ? curPriorDescriptors[curPriorDescriptors.length - 1] : null;
  const extImmediatePrev = extPriorDescriptors.length > 0 ? extPriorDescriptors[extPriorDescriptors.length - 1] : null;
  const immediateSourceIds = new Set([
    ...(curImmediatePrev ? [curImmediatePrev.id] : []),
    ...(extImmediatePrev ? [extImmediatePrev.id] : [])
  ]);

  const sourceDescriptors = includeFutureTabs
    ? [...priorDescriptors, ...futureDescriptors]
    : priorDescriptors;

  const allowedActiveSourceSheetIds = effectiveSourceMode === 'previous'
    ? new Set([
        ...immediateSourceIds,
        ...(includeFutureTabs ? futureDescriptors.map(d => d.id) : [])
      ])
    : null;

  // Consolidate each unique request across all source daily tabs chronologically
  // so only ONE consolidated item per unique request rolls forward with all prior notes appended.
  const requestGroups = [];
  let nextGroupId = 1;

  sourceDescriptors.forEach(descriptor => {
    const matchedGroupIdsOnSheet = new Set();

    descriptor.rows.forEach(row => {
      const normKey = row.key.trim().toLowerCase();

      // 1. Exact Tracking ID match across sheets
      let matchedGroup = requestGroups.find(g =>
        g.entries.some(e => e.key.trim().toLowerCase() === normKey)
      );

      // 2. Fallback unique-request identity match across different days (1-to-1 per sheet)
      if (!matchedGroup) {
        for (let i = requestGroups.length - 1; i >= 0; i--) {
          const candidate = requestGroups[i];
          if (matchedGroupIdsOnSheet.has(candidate.id)) continue;
          if (
            areRowsSameUniqueRequest(candidate.latestRow, row) ||
            areRowsSameUniqueRequest(candidate.entries[0], row)
          ) {
            matchedGroup = candidate;
            break;
          }
        }
      }

      const rowIsActive = typeof isRolloverActiveStatus === 'function'
        ? isRolloverActiveStatus(row.status)
        : !isCompletedStatus(row.status);

      if (matchedGroup) {
        matchedGroupIdsOnSheet.add(matchedGroup.id);
        matchedGroup.entries.push(row);
        matchedGroup.entryDescriptors.push(descriptor.id);
        matchedGroup.latestRow = row;
        if (rowIsActive) {
          matchedGroup.lastOpenRow = row;
        }
      } else {
        const newGroup = {
          id: nextGroupId++,
          entries: [row],
          entryDescriptors: [descriptor.id],
          latestRow: row,
          lastOpenRow: rowIsActive ? row : null
        };
        matchedGroupIdsOnSheet.add(newGroup.id);
        requestGroups.push(newGroup);
      }
    });
  });

  const existingTargetRows = allRows
    .filter(r => r.sheetName === targetTabName)
    .sort((a, b) => a.rowNumber - b.rowNumber);

  const matchedTargetRowNums = new Set();

  const toRollOver = [];
  const alreadyOnTarget = [];
  const supersededByComplete = [];

  requestGroups.forEach(group => {
    const latestRow = group.latestRow;
    const isLatestActive = typeof isRolloverActiveStatus === 'function'
      ? isRolloverActiveStatus(latestRow.status)
      : !isCompletedStatus(latestRow.status);
    const isLatestComplete = !isLatestActive;
    const consolidatedLatest = buildConsolidatedRolloverItem(group.entries, latestRow, targetTabName);
    const inSelectedSourceScope = !allowedActiveSourceSheetIds ||
      group.entryDescriptors.some(descId => allowedActiveSourceSheetIds.has(descId));

    // Check whether this unique request is already present on targetTabName
    let targetRow = existingTargetRows.find(t =>
      group.entries.some(e => e.key.trim().toLowerCase() === t.key.trim().toLowerCase())
    );
    if (!targetRow) {
      targetRow = existingTargetRows.find(t =>
        !matchedTargetRowNums.has(t.rowNumber) &&
        (areRowsSameUniqueRequest(latestRow, t) || areRowsSameUniqueRequest(group.entries[0], t))
      );
    }

    if (targetRow) {
      matchedTargetRowNums.add(targetRow.rowNumber);
      const targetIsActive = typeof isRolloverActiveStatus === 'function'
        ? isRolloverActiveStatus(targetRow.status)
        : !isCompletedStatus(targetRow.status);
      const isTargetComplete = !targetIsActive;
      const targetOverdueMetrics = typeof evaluateRequestOverdueMetrics === 'function'
        ? evaluateRequestOverdueMetrics([...group.entries, targetRow], targetTabName, targetRow.status, targetRow.key)
        : { qualifiesForAutoOverdue: false, ageDays: 0, carryCount: group.entries.length + 1, isWaitingOrHold: false, overdueDays: 0, keepOpen: false, wouldAutoCloseWithoutKeepOpen: false, qualifiesForAutoClose: false };
      const targetIsWaiting = typeof isWaitingOrHoldStatus === 'function' && isWaitingOrHoldStatus(targetRow.status);
      const autoCloseOnTarget = Boolean(
        inSelectedSourceScope &&
        targetIsActive &&
        !targetIsWaiting &&
        targetOverdueMetrics.qualifiesForAutoClose
      );
      const wouldAutoCloseOnTarget = Boolean(
        inSelectedSourceScope &&
        targetIsActive &&
        !targetIsWaiting &&
        targetOverdueMetrics.wouldAutoCloseWithoutKeepOpen
      );
      const keptOpenOnTarget = Boolean(wouldAutoCloseOnTarget && targetOverdueMetrics.keepOpen);
      const autoOverdueOnTarget = Boolean(
        inSelectedSourceScope &&
        targetIsActive &&
        !targetIsWaiting &&
        !autoCloseOnTarget &&
        targetOverdueMetrics.qualifiesForAutoOverdue &&
        typeof isOverdueStatus === 'function' &&
        !isOverdueStatus(targetRow.status)
      );
      const autoProgressedOnTarget = Boolean(
        inSelectedSourceScope &&
        targetIsActive &&
        !targetIsWaiting &&
        !autoCloseOnTarget &&
        !autoOverdueOnTarget &&
        group.entries.length > 0 &&
        typeof isNewStatus === 'function' &&
        isNewStatus(targetRow.status)
      );
      const priorCores = extractNoteCoresSet(consolidatedLatest.notes);
      const targetCores = extractNoteCoresSet(targetRow.notes);
      let hasMissingPriorNotes = false;
      for (const core of priorCores) {
        if (!targetCores.has(core)) {
          hasMissingPriorNotes = true;
          break;
        }
      }
      const mergedTargetNotes = hasMissingPriorNotes
        ? mergeChronologicalActionNotes([...group.entries, targetRow])
        : targetRow.notes;

      alreadyOnTarget.push({
        latestRow: consolidatedLatest,
        targetRow,
        reopenedOnSource: inSelectedSourceScope && isTargetComplete && !isLatestComplete,
        autoCloseOnTarget,
        wouldAutoCloseOnTarget,
        keptOpenOnTarget,
        targetOverdueDays: targetOverdueMetrics.overdueDays || 0,
        autoOverdueOnTarget,
        autoProgressedOnTarget,
        hasMissingPriorNotes: inSelectedSourceScope && hasMissingPriorNotes,
        mergedTargetNotes: inSelectedSourceScope ? mergedTargetNotes : targetRow.notes,
        groupEntries: group.entries
      });
    } else if (!inSelectedSourceScope) {
      // Excluded when Source Sheet Scope is "Previous Sheet Only" and request is not on immediate source sheet(s)
      return;
    } else if (!isLatestComplete) {
      toRollOver.push(consolidatedLatest);
    } else if (group.lastOpenRow) {
      const canOfferReopen = effectiveSourceMode === 'all' || (
        immediateSourceIds.size > 0 &&
        group.entries.some((e, idx) => {
          if (!immediateSourceIds.has(group.entryDescriptors[idx])) return false;
          return typeof isRolloverActiveStatus === 'function'
            ? isRolloverActiveStatus(e.status)
            : !isCompletedStatus(e.status);
        })
      );
      if (canOfferReopen) {
        const consolidatedOpen = buildConsolidatedRolloverItem(group.entries, group.lastOpenRow, targetTabName);
        supersededByComplete.push({
          openRow: consolidatedOpen,
          completedRow: latestRow,
          groupEntries: group.entries
        });
      }
    }
  });

  existingTargetRows.forEach(targetRow => {
    if (!matchedTargetRowNums.has(targetRow.rowNumber)) {
      alreadyOnTarget.push({
        latestRow: targetRow,
        targetRow,
        reopenedOnSource: false,
        autoCloseOnTarget: false,
        wouldAutoCloseOnTarget: false,
        keptOpenOnTarget: false,
        targetOverdueDays: 0,
        autoOverdueOnTarget: false,
        autoProgressedOnTarget: false,
        hasMissingPriorNotes: false,
        mergedTargetNotes: targetRow.notes,
        groupEntries: []
      });
    }
  });

  return {
    valid: true,
    targetTabName,
    targetExists,
    priorSheets: curPriorDescriptors.map(d => d.sheetName),
    immediatePrevSheet: curImmediatePrev ? curImmediatePrev.sheetName : (extImmediatePrev ? extImmediatePrev.sheetName : null),
    curImmediatePrevSheet: curImmediatePrev ? curImmediatePrev.sheetName : null,
    extImmediatePrevSheet: extImmediatePrev ? extImmediatePrev.sheetName : null,
    priorWorkbookName: (externalSnapshot && externalSnapshot.fileName) ? externalSnapshot.fileName : '',
    extPriorCount: extPriorDescriptors.length,
    curPriorCount: curPriorDescriptors.length,
    totalSourceSheetCount: priorDescriptors.length,
    sourceMode: effectiveSourceMode,
    futureSheets: Array.from(new Set(futureDescriptors.map(d => d.sheetName))),
    toRollOver,
    alreadyOnTarget,
    supersededByComplete
  };
}

function updateRolloverModalPreview() {
  const targetVal = rolloverTargetDate.value.trim();
  const confirmBtn = document.getElementById('btnConfirmRollover');

  Array.from(rolloverPresetBtns.children).forEach(btn => {
    btn.classList.toggle('active', btn.dataset.date === targetVal);
  });

  if (rolloverPriorWbWrap) {
    rolloverPriorWbWrap.classList.toggle('has-prior-active', Boolean(rolloverPriorWorkbookName));
  }

  const extSnap = getActivePriorWorkbookSnapshotForPreview();
  if (rolloverPriorWbBadge && rolloverPriorWbDesc) {
    if (!rolloverPriorWorkbookName) {
      rolloverPriorWbBadge.style.display = 'none';
      rolloverPriorWbDesc.textContent = 'Pulling only from daily tabs inside the current workbook. Select another tracker above to carry over unfinished requests from a previous month.';
    } else if (priorWorkbookLoadingName) {
      rolloverPriorWbBadge.style.display = 'inline-flex';
      rolloverPriorWbBadge.textContent = 'Loading...';
      rolloverPriorWbDesc.textContent = `Reading daily tabs from "${priorWorkbookLoadingName}" (read-only)...`;
    } else if (priorWorkbookLoadError) {
      rolloverPriorWbBadge.style.display = 'inline-flex';
      rolloverPriorWbBadge.textContent = 'Read Error';
      rolloverPriorWbDesc.textContent = `Could not read "${rolloverPriorWorkbookName}": ${priorWorkbookLoadError}`;
    } else if (extSnap) {
      rolloverPriorWbBadge.style.display = 'inline-flex';
      rolloverPriorWbBadge.textContent = `${extSnap.rows.length} row(s) • ${extSnap.dateSheets.length} tab(s)`;
      rolloverPriorWbDesc.textContent = `Including unfinished items from "${extSnap.fileName}" alongside current workbook tabs (chronological notes & Tracking IDs preserved).`;
    } else {
      rolloverPriorWbBadge.style.display = 'none';
      rolloverPriorWbDesc.textContent = '';
    }
  }

  if (!DATE_TAB_REGEX.test(targetVal)) {
    rolloverFutureOptionWrap.style.display = 'none';
    if (rolloverSourceWrap) rolloverSourceWrap.style.display = 'none';
    if (confirmBtn) confirmBtn.disabled = false;
    rolloverPreviewBox.innerHTML = `<div style="color:var(--warning-text);">Please enter a valid target date in exact <code>MM-DD-YYYY</code> format.</div>`;
    return;
  }

  if (rolloverPriorWorkbookName && priorWorkbookLoadingName === rolloverPriorWorkbookName) {
    if (confirmBtn) confirmBtn.disabled = true;
    rolloverPreviewBox.innerHTML = `<div style="color:var(--text-muted); padding: 12px 4px;">Loading prior workbook <code>${escapeHtml(priorWorkbookLoadingName)}</code>...</div>`;
    return;
  }
  if (confirmBtn) confirmBtn.disabled = false;

  const targetTime = parseDateTab(targetVal);
  const curPriorTabs = dateSheets
    .filter(name => parseDateTab(name) < targetTime)
    .sort((a, b) => parseDateTab(a) - parseDateTab(b));
  const extPriorTabs = (extSnap && Array.isArray(extSnap.dateSheets))
    ? extSnap.dateSheets
        .filter(name => parseDateTab(name) <= targetTime)
        .sort((a, b) => parseDateTab(a) - parseDateTab(b))
    : [];

  const curImmediatePrev = curPriorTabs.length > 0 ? curPriorTabs[curPriorTabs.length - 1] : null;
  const extImmediatePrev = extPriorTabs.length > 0 ? extPriorTabs[extPriorTabs.length - 1] : null;
  const immediateLabels = [];
  if (extImmediatePrev && extSnap) immediateLabels.push(`${extImmediatePrev} (${extSnap.fileName})`);
  if (curImmediatePrev) immediateLabels.push(curImmediatePrev);
  const totalPriorCount = curPriorTabs.length + extPriorTabs.length;

  if (rolloverSourceWrap) {
    rolloverSourceWrap.style.display = 'flex';
  }
  if (btnRolloverSourcePrev) {
    let prevBtnLabel = 'Previous Sheet Only (None)';
    if (curImmediatePrev && extImmediatePrev) {
      prevBtnLabel = `Latest Prior (${extImmediatePrev} + ${curImmediatePrev})`;
    } else if (curImmediatePrev) {
      prevBtnLabel = `Previous Sheet Only (${curImmediatePrev})`;
    } else if (extImmediatePrev) {
      prevBtnLabel = `Latest Prior Sheet (${extImmediatePrev})`;
    }
    btnRolloverSourcePrev.textContent = prevBtnLabel;
    btnRolloverSourcePrev.classList.toggle('active', rolloverSourceMode === 'previous');
    btnRolloverSourcePrev.setAttribute('aria-pressed', String(rolloverSourceMode === 'previous'));
  }
  if (btnRolloverSourceAll) {
    btnRolloverSourceAll.textContent = `All Prior Sheets (${totalPriorCount})`;
    btnRolloverSourceAll.classList.toggle('active', rolloverSourceMode === 'all');
    btnRolloverSourceAll.setAttribute('aria-pressed', String(rolloverSourceMode === 'all'));
  }
  if (rolloverSourceDesc) {
    if (rolloverSourceMode === 'previous') {
      rolloverSourceDesc.textContent = immediateLabels.length > 0
        ? `Carries forward unfinished requests from ${immediateLabels.join(' & ')} only (Complete / Closed excluded). "New" moves to "In Progress", Waiting / On Hold stay preserved, items > 5d old or carried 7+ times turn Overdue, and items Overdue > 10 days auto-close unless "Keep Open" is checked.`
        : `No daily sheet exists prior to ${targetVal}. Create or select a later date, choose a prior tracker workbook above, or include future-dated tabs below.`;
    } else {
      rolloverSourceDesc.textContent = `Scans all ${totalPriorCount} daily tab(s) prior to ${targetVal} chronologically${extSnap ? ` (including "${extSnap.fileName}")` : ''} (Complete / Closed excluded). "New" moves to "In Progress", Waiting / On Hold stay preserved, items > 5d old or carried 7+ times turn Overdue, and items Overdue > 10 days auto-close unless "Keep Open" is checked.`;
    }
  }

  const futureTabs = Array.from(new Set([
    ...dateSheets.filter(name => parseDateTab(name) > targetTime),
    ...((extSnap && Array.isArray(extSnap.dateSheets)) ? extSnap.dateSheets.filter(name => parseDateTab(name) > targetTime) : [])
  ]));
  if (futureTabs.length > 0) {
    rolloverFutureOptionWrap.style.display = 'block';
    chkIncludeFutureText.textContent = `Also include unfinished requests from future-dated tab(s): ${futureTabs.join(', ')}`;
  } else {
    rolloverFutureOptionWrap.style.display = 'none';
  }

  const includeFuture = futureTabs.length > 0 && chkIncludeFutureTabs.checked;
  const plan = computeRolloverAnalysis(targetVal, includeFuture, rolloverSourceMode, extSnap);

  const tabStateBadge = plan.targetExists
    ? `<span class="badge badge-complete">Existing Tab (${plan.alreadyOnTarget.length} request${plan.alreadyOnTarget.length === 1 ? '' : 's'} currently on sheet)</span>`
    : `<span class="badge badge-pending">New Tab (Will be created &amp; cloned from template)</span>`;

  const sourceSummaryLabel = plan.sourceMode === 'previous'
    ? (immediateLabels.length > 0 ? `Source: <code>${escapeHtml(immediateLabels.join(' + '))}</code>` : 'Source: None prior')
    : `Source: All ${plan.totalSourceSheetCount} prior sheet(s)${plan.priorWorkbookName ? ` (incl. <code>${escapeHtml(plan.priorWorkbookName)}</code>)` : ''}`;

  let html = `
    <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:8px; padding-bottom:8px; border-bottom:1px solid var(--border);">
      <div><strong>Target:</strong> <code>${escapeHtml(targetVal)}</code> <span style="color:var(--text-muted); font-size:0.75rem; margin-left:6px;">• ${sourceSummaryLabel}</span></div>
      ${tabStateBadge}
    </div>
  `;

  const activeRollOverItems = plan.toRollOver.filter(it => !it._autoClosedOverdue);
  const autoClosingRollOverItems = plan.toRollOver.filter(it => it._autoClosedOverdue);
  const autoClosingTargetItems = plan.alreadyOnTarget.filter(e => e.autoCloseOnTarget);

  html += `<div>
    <div class="preview-section-title">Unfinished Unique Requests to Roll Over (${activeRollOverItems.length})</div>`;
  if (activeRollOverItems.length === 0) {
    const emptyMsg = plan.sourceMode === 'previous' && immediateLabels.length > 0
      ? `No active unfinished requests found on ${escapeHtml(immediateLabels.join(' / '))} that aren't already on ${escapeHtml(targetVal)}.`
      : 'No new active unfinished requests found across source sheets.';
    html += `<div style="color:var(--text-muted); font-size:0.78125rem;">${emptyMsg}</div>`;
  } else {
    html += `<div class="preview-list">`;
    activeRollOverItems.forEach(item => {
      const wbOriginTag = item._sourceWorkbookName ? ` (${escapeHtml(item._sourceWorkbookName)})` : '';
      const spanInfo = item._sourceTabCount > 1
        ? `From ${escapeHtml(item._firstSheet)} → ${escapeHtml(item.sheetName)}${wbOriginTag} (${item._sourceTabCount} days consolidated${item._ageDays > 0 ? ` • ${item._ageDays}d old` : ''})`
        : `From ${escapeHtml(item.sheetName)}${wbOriginTag}${item._ageDays > 0 ? ` (${item._ageDays}d old)` : ''}`;
      const noteLineCount = item.notes ? item.notes.split(/\r?\n/).filter(Boolean).length : 0;
      const notesMeta = noteLineCount > 0 ? ` • ${noteLineCount} note line${noteLineCount === 1 ? '' : 's'} appended` : '';
      const statusHighlightClass = item._isOverdue
        ? ' overdue-outline-red'
        : ((typeof isWaitingOrHoldStatus === 'function' && isWaitingOrHoldStatus(item.status)) ? ' waiting-outline-purple' : '');
      const badgeClass = typeof getStatusBadgeClass === 'function'
        ? getStatusBadgeClass(item.status)
        : 'badge-pending';
      const badgeLabel = item._keptOpenOverdue
        ? `🔓 Kept Open (${item._overdueDays}d Overdue)`
        : (item._autoOverdue
            ? `⚠️ ${escapeHtml(item._previousStatus)} → Overdue (${item._ageDays}d / ${item._carryCount}x)`
            : (item._autoProgressedFromNew
                ? `${escapeHtml(item._previousStatus)} → ${escapeHtml(item.status)}`
                : escapeHtml(item.status)));
      const keepOpenCheckboxHtml = item._wouldAutoCloseOverdue
        ? `<label style="display:inline-flex; align-items:center; gap:5px; font-size:0.72rem; font-weight:600; color:var(--warning-text); cursor:pointer; white-space:nowrap;" title="Uncheck to allow auto-closing this >10d overdue request"><input type="checkbox" class="chk-rollover-keep-open" data-key="${escapeHtml(item.key)}" checked> Keep Open</label>`
        : '';
      html += `
        <div class="preview-item${statusHighlightClass}">
          <div class="preview-item-main">
            <strong>${escapeHtml(getRolloverItemDisplayTitle(item))}</strong>
            <span class="preview-item-sub">${escapeHtml(item.broker || 'No Broker')} • ${spanInfo}${notesMeta} • ID: ${escapeHtml(item.key.slice(0, 8))}...</span>
          </div>
          <div style="display:flex; align-items:center; gap:8px; flex-shrink:0;">
            ${keepOpenCheckboxHtml}
            <span class="badge ${badgeClass}">${badgeLabel}</span>
          </div>
        </div>
      `;
    });
    html += `</div>`;
  }
  html += `</div>`;

  const totalAutoClosingCount = autoClosingRollOverItems.length + autoClosingTargetItems.length;
  if (totalAutoClosingCount > 0) {
    const autoClosedLbl = typeof resolveAutoClosedStatusLabel === 'function' ? resolveAutoClosedStatusLabel() : 'Closed';
    html += `<div>
      <div class="preview-section-title warning-title">
        Auto-Closing (&gt;10 Days Overdue — Check "Keep Open" to Retain) (${totalAutoClosingCount})
      </div>
      <div style="font-size:0.75rem; color:var(--text-muted); margin-bottom:6px;">
        These requests have been <strong>Overdue for more than 10 days</strong> and will automatically be marked <strong>${escapeHtml(autoClosedLbl)}</strong> unless you check <strong>Keep Open</strong> below:
      </div>
      <div class="preview-list">`;
    autoClosingRollOverItems.forEach(item => {
      const wbOriginTag = item._sourceWorkbookName ? ` (${escapeHtml(item._sourceWorkbookName)})` : '';
      html += `
        <div class="preview-item completed-outline-green">
          <label style="display:inline-flex; align-items:center; gap:6px; font-size:0.75rem; font-weight:600; cursor:pointer; flex-shrink:0;">
            <input type="checkbox" class="chk-rollover-keep-open" data-key="${escapeHtml(item.key)}" style="width:15px; height:15px;">
            <span>Keep Open</span>
          </label>
          <div class="preview-item-main" style="flex:1;">
            <strong>${escapeHtml(getRolloverItemDisplayTitle(item))}</strong>
            <span class="preview-item-sub">${escapeHtml(item.broker || 'No Broker')} • ${escapeHtml(item._firstSheet)} → ${escapeHtml(item.sheetName)}${wbOriginTag} • Overdue ${item._overdueDays}d • ID: ${escapeHtml(item.key.slice(0, 8))}...</span>
          </div>
          <span class="badge badge-complete">Overdue (${item._overdueDays}d) → ${escapeHtml(autoClosedLbl)}</span>
        </div>
      `;
    });
    autoClosingTargetItems.forEach(({ targetRow, targetOverdueDays }) => {
      html += `
        <div class="preview-item completed-outline-green">
          <label style="display:inline-flex; align-items:center; gap:6px; font-size:0.75rem; font-weight:600; cursor:pointer; flex-shrink:0;">
            <input type="checkbox" class="chk-rollover-keep-open" data-key="${escapeHtml(targetRow.key)}" style="width:15px; height:15px;">
            <span>Keep Open</span>
          </label>
          <div class="preview-item-main" style="flex:1;">
            <strong>${escapeHtml(getRolloverItemDisplayTitle(targetRow))}</strong>
            <span class="preview-item-sub">${escapeHtml(targetRow.broker || 'No Broker')} • Row ${targetRow.rowNumber} already on ${escapeHtml(targetVal)} • Overdue ${targetOverdueDays}d</span>
          </div>
          <span class="badge badge-complete">Overdue (${targetOverdueDays}d) → ${escapeHtml(autoClosedLbl)}</span>
        </div>
      `;
    });
    html += `</div></div>`;
  }

  if (plan.alreadyOnTarget.length > 0) {
    html += `<div>
      <div class="preview-section-title">Already Present on ${escapeHtml(targetVal)} (${plan.alreadyOnTarget.length})</div>
      <div class="preview-list">`;
    const nextInProgressLbl = typeof resolveInProgressStatusLabel === 'function'
      ? resolveInProgressStatusLabel()
      : 'In Progress';
    const autoClosedLbl = typeof resolveAutoClosedStatusLabel === 'function'
      ? resolveAutoClosedStatusLabel()
      : 'Closed';
    plan.alreadyOnTarget.forEach(({ targetRow, latestRow, reopenedOnSource, autoCloseOnTarget, wouldAutoCloseOnTarget, keptOpenOnTarget, targetOverdueDays, autoOverdueOnTarget, autoProgressedOnTarget, hasMissingPriorNotes }) => {
      const syncNoteLabel = hasMissingPriorNotes ? ' • +Append missing prior notes' : '';
      const effectiveTargetStatus = autoCloseOnTarget
        ? autoClosedLbl
        : (autoOverdueOnTarget
            ? 'Overdue'
            : (reopenedOnSource ? latestRow.status : (autoProgressedOnTarget ? nextInProgressLbl : targetRow.status)));
      const targetBadgeClass = typeof getStatusBadgeClass === 'function'
        ? getStatusBadgeClass(effectiveTargetStatus)
        : (isCompletedStatus(targetRow.status) ? 'badge-complete' : 'badge-pending');
      const isTargetCompleted = isCompletedStatus(effectiveTargetStatus);
      const isTargetOverdue = !isTargetCompleted &&
        typeof isOverdueStatus === 'function' && isOverdueStatus(effectiveTargetStatus);
      const isTargetWaiting = !isTargetOverdue && !isTargetCompleted &&
        typeof isWaitingOrHoldStatus === 'function' && isWaitingOrHoldStatus(effectiveTargetStatus);
      const targetHighlightClass = isTargetCompleted
        ? ' completed-outline-green'
        : (isTargetOverdue ? ' overdue-outline-red' : (isTargetWaiting ? ' waiting-outline-purple' : ''));
      const statusArrowText = autoCloseOnTarget
        ? ` → ${escapeHtml(autoClosedLbl)} (${targetOverdueDays}d Overdue)`
        : (reopenedOnSource
            ? ` → Reopen (${escapeHtml(latestRow.status)})`
            : (autoOverdueOnTarget ? ' → Overdue' : (autoProgressedOnTarget ? ` → ${escapeHtml(nextInProgressLbl)}` : '')));
      const targetKeepOpenCb = wouldAutoCloseOnTarget
        ? `<label style="display:inline-flex; align-items:center; gap:5px; font-size:0.72rem; font-weight:600; color:var(--warning-text); cursor:pointer; white-space:nowrap;" title="Keep Open past >10d Overdue"><input type="checkbox" class="chk-rollover-keep-open" data-key="${escapeHtml(targetRow.key)}" ${keptOpenOnTarget ? 'checked' : ''}> Keep Open</label>`
        : '';
      html += `
        <div class="preview-item${targetHighlightClass}">
          <div class="preview-item-main">
            <strong>${escapeHtml(getRolloverItemDisplayTitle(targetRow))}</strong>
            <span class="preview-item-sub">${escapeHtml(targetRow.broker || 'No Broker')} • Row ${targetRow.rowNumber} on ${escapeHtml(targetVal)}${syncNoteLabel}</span>
          </div>
          <div style="display:flex; align-items:center; gap:8px; flex-shrink:0;">
            ${targetKeepOpenCb}
            <span class="badge ${targetBadgeClass}">
              ${escapeHtml(targetRow.status)}${statusArrowText}
            </span>
          </div>
        </div>
      `;
    });
    html += `</div></div>`;
  }

  if (plan.supersededByComplete.length > 0) {
    html += `<div>
      <div class="preview-section-title warning-title">
        Open on Older Tab, Marked Closed / Complete on Later Tab (${plan.supersededByComplete.length})
      </div>
      <div style="font-size:0.75rem; color:var(--text-muted); margin-bottom:6px;">
        These requests had an open status on an earlier sheet, but were marked <strong>${escapeHtml(plan.supersededByComplete[0].completedRow.status)}</strong> on a newer sheet. Check any item below to reopen and carry it over into <code>${escapeHtml(targetVal)}</code>:
      </div>
      <div class="preview-list">`;
    plan.supersededByComplete.forEach(({ openRow, completedRow }) => {
      const reopenBadgeClass = typeof getStatusBadgeClass === 'function'
        ? getStatusBadgeClass(openRow.status)
        : 'badge-pending';
      const isReopenWaiting = !openRow._isOverdue &&
        typeof isWaitingOrHoldStatus === 'function' && isWaitingOrHoldStatus(openRow.status);
      const reopenHighlightClass = openRow._isOverdue
        ? ' overdue-outline-red'
        : (isReopenWaiting ? ' waiting-outline-purple' : '');
      const openOriginTag = openRow._sourceWorkbookName ? ` (${escapeHtml(openRow._sourceWorkbookName)})` : '';
      const compOriginTag = completedRow._sourceWorkbookName ? ` (${escapeHtml(completedRow._sourceWorkbookName)})` : '';
      html += `
        <label class="preview-item${reopenHighlightClass}" style="cursor:pointer;">
          <div style="display:flex; align-items:center; gap:10px;">
            <input type="checkbox" class="chk-force-rollover" data-key="${escapeHtml(openRow.key)}" style="width:16px; height:16px;">
            <div class="preview-item-main">
              <strong>${escapeHtml(getRolloverItemDisplayTitle(openRow))}</strong>
              <span class="preview-item-sub">
                ${escapeHtml(openRow.broker || 'No Broker')} • Was <strong>${escapeHtml(openRow._previousStatus || openRow.status)}</strong> on ${escapeHtml(openRow.sheetName)}${openOriginTag}, marked <strong>${escapeHtml(completedRow.status)}</strong> on ${escapeHtml(completedRow.sheetName)}${compOriginTag}
              </span>
            </div>
          </div>
          <span class="badge ${reopenBadgeClass}">Reopen as ${escapeHtml(openRow.status)}</span>
        </label>
      `;
    });
    html += `</div></div>`;
  }

  rolloverPreviewBox.innerHTML = html;
}

rolloverForm.addEventListener('submit', async (e) => {
  e.preventDefault();
  const targetTabName = rolloverTargetDate.value.trim();
  if (!DATE_TAB_REGEX.test(targetTabName)) {
    return showModalAlert({
      title: 'Invalid Date Format',
      message: 'Please use exact MM-DD-YYYY format (e.g., 10-25-2026).'
    });
  }

  const forcedKeys = new Set(
    Array.from(rolloverPreviewBox.querySelectorAll('.chk-force-rollover:checked'))
      .map(cb => cb.dataset.key.toLowerCase())
  );

  const targetTime = parseDateTab(targetTabName);
  const selectedSourceMode = rolloverSourceMode;
  const selectedPriorWbName = rolloverPriorWorkbookName || '';

  try {
    await loadWorkbookFromDisk(sheetSelect.value);

    let extSnap = null;
    if (selectedPriorWbName) {
      extSnap = await loadPriorWorkbookRolloverSnapshot(selectedPriorWbName, { forceReload: true });
    }

    const hasFuture = dateSheets.some(name => parseDateTab(name) > targetTime) ||
      Boolean(extSnap && Array.isArray(extSnap.dateSheets) && extSnap.dateSheets.some(name => parseDateTab(name) > targetTime));
    const includeFuture = hasFuture && chkIncludeFutureTabs.checked;

    if (typeof createWorkbookBackupSnapshot === 'function' && workingFileHandle) {
      await createWorkbookBackupSnapshot('pre-rollover', { fileName: workingFileHandle.name, silent: true });
    }

    const plan = computeRolloverAnalysis(targetTabName, includeFuture, selectedSourceMode, extSnap);
    if (!plan.valid) return;

    const itemsToCarry = [...plan.toRollOver];
    plan.supersededByComplete.forEach(({ openRow }) => {
      if (forcedKeys.has(openRow.key.toLowerCase())) {
        itemsToCarry.push(openRow);
      }
    });

    let targetSheet = workbook.getWorksheet(targetTabName);
    let createdNewSheet = false;

    if (!targetSheet) {
      createdNewSheet = true;
      let placeholderWs = null;
      workbook.eachSheet(ws => {
        if (isTemplatePlaceholderTab(ws.name)) placeholderWs = ws;
      });

      if (placeholderWs && dateSheets.length === 0) {
        placeholderWs.name = targetTabName;
        targetSheet = placeholderWs;
      } else {
        const templateSheet = findTemplateSheet();
        targetSheet = workbook.addWorksheet(targetTabName);
        placeWorksheetFirst(targetSheet);

        if (templateSheet) {
          cloneTemplateStructure(templateSheet, targetSheet);
        } else if (!activeSchemaConfig.isStandardSchema && activeSchemaConfig.columns.length > 0) {
          applyCustomHeadersSheetFormatting(targetSheet, activeSchemaConfig.columns.map(c => c.excelHeader || c.header));
        } else {
          applyStandardSheetFormatting(targetSheet);
        }
      }
    }

    const targetColMap = getWorksheetColumnMap(targetSheet);
    targetSheet.getColumn(targetColMap.trackingCol).hidden = true;
    if (targetColMap.emailSubjCol) {
      targetSheet.getColumn(targetColMap.emailSubjCol).hidden = false;
    }

    const existingTargetList = [...allRows.filter(r => r.sheetName === targetTabName)];

    let writeRowIdx = getNextEmptyRow(targetSheet);
    let addedCount = 0;
    let alreadyPresentCount = existingTargetList.length;
    let reopenedCount = 0;
    let autoOverdueCount = 0;
    let autoClosedCount = 0;
    let autoProgressedCount = 0;
    let notesSyncedCount = 0;
    const autoClosedTargetLabel = typeof resolveAutoClosedStatusLabel === 'function'
      ? resolveAutoClosedStatusLabel()
      : 'Closed';

    for (const item of itemsToCarry) {
      const normKey = item.key.toLowerCase();
      const duplicateOnTarget = existingTargetList.some(
        t => t.key.toLowerCase() === normKey || areRowsSameUniqueRequest(t, item)
      );
      if (!duplicateOnTarget) {
        const rNum = writeRowIdx++;
        const r = targetSheet.getRow(rNum);
        writeItemToWorksheetRow(r, rNum, item, targetColMap);
        existingTargetList.push(item);
        unifyHistoricalGroupTrackingIds(item._entries, item.key);
        addedCount++;
        if (item._autoClosedOverdue) {
          autoClosedCount++;
          if (typeof ensureStatusOptionExists === 'function') {
            ensureStatusOptionExists(item.status || autoClosedTargetLabel);
          }
        }
        if (item._autoOverdue) {
          autoOverdueCount++;
        }
        if (item._autoProgressedFromNew) {
          autoProgressedCount++;
          if (typeof ensureStatusOptionExists === 'function') {
            ensureStatusOptionExists(item.status);
          }
        }
        if (typeof isOverdueStatus === 'function' && isOverdueStatus(item.status) && typeof ensureStatusOptionExists === 'function') {
          ensureStatusOptionExists('Overdue');
        }
      }
    }

    const nextInProgressOnTarget = typeof resolveInProgressStatusLabel === 'function'
      ? resolveInProgressStatusLabel()
      : 'In Progress';
    for (const entry of plan.alreadyOnTarget) {
      if (entry.groupEntries && entry.groupEntries.length > 0) {
        unifyHistoricalGroupTrackingIds(entry.groupEntries, entry.targetRow.key);
      }

      if (entry.reopenedOnSource || entry.autoCloseOnTarget || entry.autoOverdueOnTarget || entry.autoProgressedOnTarget || entry.hasMissingPriorNotes) {
        const excelRow = targetSheet.getRow(entry.targetRow.rowNumber);
        if ((entry.reopenedOnSource || entry.autoCloseOnTarget || entry.autoOverdueOnTarget || entry.autoProgressedOnTarget) && targetColMap.statusCol) {
          const nextStatus = entry.autoCloseOnTarget
            ? autoClosedTargetLabel
            : (entry.autoOverdueOnTarget
                ? 'Overdue'
                : (entry.reopenedOnSource ? entry.latestRow.status : nextInProgressOnTarget));
          excelRow.getCell(targetColMap.statusCol).value = nextStatus;
          if (entry.autoCloseOnTarget) {
            autoClosedCount++;
            if (typeof ensureStatusOptionExists === 'function') {
              ensureStatusOptionExists(nextStatus);
            }
          } else if (entry.autoOverdueOnTarget) {
            autoOverdueCount++;
            if (typeof ensureStatusOptionExists === 'function') {
              ensureStatusOptionExists('Overdue');
            }
          } else if (entry.autoProgressedOnTarget) {
            autoProgressedCount++;
            if (typeof ensureStatusOptionExists === 'function') {
              ensureStatusOptionExists(nextStatus);
            }
          } else {
            reopenedCount++;
          }
        }
        let updatedTargetNotes = entry.hasMissingPriorNotes ? entry.mergedTargetNotes : entry.targetRow.notes;
        if (entry.autoCloseOnTarget) {
          updatedTargetNotes = appendOverdueAutoCloseNote(updatedTargetNotes, entry.targetOverdueDays);
        }
        if ((entry.hasMissingPriorNotes || entry.autoCloseOnTarget) && updatedTargetNotes && targetColMap.notesCol) {
          excelRow.getCell(targetColMap.notesCol).value = updatedTargetNotes;
          if (entry.hasMissingPriorNotes) notesSyncedCount++;
        }
        excelRow.commit();
      }
    }

    const saveResult = await saveWorkbookToDisk();
    if (saveResult) {
      rolloverModal.classList.remove('open');
      activeWorkspaceTab = DAILY_TRACKER_WS_TAB;
      clearTransientFiltersOnNavigation({ resetScopeToCurrent: true });
      await loadWorkbookFromDisk(targetTabName, {
        preserveStatus: saveResult === 'mirror-locked'
      });
      const detailsParts = [`${alreadyPresentCount} already present`];
      if (notesSyncedCount > 0) detailsParts.push(`${notesSyncedCount} enriched with prior notes`);
      if (reopenedCount > 0) detailsParts.push(`${reopenedCount} reopened`);
      if (autoProgressedCount > 0) detailsParts.push(`${autoProgressedCount} New → In Progress`);
      if (autoOverdueCount > 0) detailsParts.push(`${autoOverdueCount} marked Overdue`);
      if (autoClosedCount > 0) detailsParts.push(`${autoClosedCount} auto-closed (>10d Overdue)`);
      const actionLabel = createdNewSheet ? `Created & synced ${targetTabName}` : `Synced ${targetTabName}`;
      const priorWbSuffix = (extSnap && extSnap.fileName) ? ` from "${extSnap.fileName}"` : '';
      const msg = `${actionLabel}: Rolled over ${addedCount} unique request(s)${priorWbSuffix} (${detailsParts.join(', ')}).`;
      showToast(msg, 'success');
    }
  } catch (err) {
    console.error('Error running rollover:', err);
    await showModalAlert({
      title: 'Rollover Error',
      message: 'Failed to execute rollover: ' + err.message,
      variant: 'danger'
    });
  }
});


// --- STARTUP INITIALIZATION (Runs once all TrackerUI script modules are loaded) ---
initCachedDirectoryHandles();
