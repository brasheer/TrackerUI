// ============================================================================
// shared-queue.js — Explicit ledgerId Manifest Binding, _ViewOnly_JSON/
//                   Mirror Emission, Conflict-Free _SharedQueue/ Modal &
//                   Claiming, and UTF-8 BOM CSV Export
// ============================================================================

let sharedQueueModalEntries = [];
let sharedQueueScanningInFlight = false;
let sharedQueueResolvedSourceInfo = { sourceType: '', folderName: '' };
let sharedQueueDiscoveredMismatchLedger = null;
let sharedQueueLastBackgroundRefreshMs = 0;
let sharedQueueSelectedAgentKey = 'all';
let peerRequestActivityMap = new Map();
const dismissedPeerClosePrompts = new Set();

function getEffectiveActiveLedgerId() {
  const prof = typeof getActiveTrackerProfile === 'function' ? getActiveTrackerProfile() : null;
  if (prof && prof.ledgerId && UUID_REGEX.test(prof.ledgerId)) {
    return prof.ledgerId.toLowerCase();
  }
  if (activeLedgerManifest && activeLedgerManifest.ledgerId && UUID_REGEX.test(activeLedgerManifest.ledgerId)) {
    return activeLedgerManifest.ledgerId.toLowerCase();
  }
  if (activeWorkbookTrackerConfig && activeWorkbookTrackerConfig.ledgerId && UUID_REGEX.test(activeWorkbookTrackerConfig.ledgerId)) {
    return activeWorkbookTrackerConfig.ledgerId.trim().toLowerCase();
  }
  return '';
}

function getEffectiveActiveLedgerName() {
  const prof = typeof getActiveTrackerProfile === 'function' ? getActiveTrackerProfile() : null;
  if (prof && prof.ledgerName) return prof.ledgerName;
  if (activeLedgerManifest && activeLedgerManifest.ledgerName) return activeLedgerManifest.ledgerName;
  if (activeWorkbookTrackerConfig && activeWorkbookTrackerConfig.ledgerName) return activeWorkbookTrackerConfig.ledgerName;
  return '';
}

function bindActiveProfileToLedger(ledgerId, ledgerName = '') {
  const cleanId = String(ledgerId || '').trim().toLowerCase();
  if (!UUID_REGEX.test(cleanId)) return;
  const cleanName = String(ledgerName || '').trim();
  activeLedgerManifest = { ledgerId: cleanId, ledgerName: cleanName };
  const prof = typeof getActiveTrackerProfile === 'function' ? getActiveTrackerProfile() : null;
  if (prof) {
    prof.ledgerId = cleanId;
    if (cleanName) prof.ledgerName = cleanName;
    persistTrackerProfiles();
  }
}

async function ensureOrReadLedgerManifest(baseHandle, { createIfMissing = false } = {}) {
  if (!baseHandle) return null;
  let cfgDir = null;
  try {
    cfgDir = await baseHandle.getDirectoryHandle('_Config', { create: createIfMissing });
  } catch (_) {
    return null;
  }

  try {
    const fh = await cfgDir.getFileHandle('ledger-manifest.json', { create: false });
    const file = await fh.getFile();
    const parsed = JSON.parse(await file.text());
    if (parsed && UUID_REGEX.test(String(parsed.ledgerId || '').trim())) {
      bindActiveProfileToLedger(parsed.ledgerId, parsed.ledgerName || '');
      return parsed;
    }
  } catch (_) { /* missing or unreadable */ }

  if (!createIfMissing) return null;

  const existingId = getEffectiveActiveLedgerId();
  const nextLedgerId = UUID_REGEX.test(existingId) ? existingId : generateTrackingGuid();
  const nextLedgerName =
    getEffectiveActiveLedgerName() ||
    `${String(baseHandle.name || 'Team').trim()} Ledger`;
  const nowIso = new Date().toISOString();
  const manifestPayload = {
    schemaVersion: 'trackerui.ledger.v1',
    ledgerId: nextLedgerId,
    ledgerName: nextLedgerName,
    createdAt: nowIso,
    updatedAt: nowIso,
    createdBy: {
      actorUuid: agentIdentity.agentUuid || generateTrackingGuid(),
      actorName: agentIdentity.agentName || 'Agent'
    },
    paths: {
      mirrorsDir: '_ViewOnly_JSON',
      sharedQueueDir: '_SharedQueue',
      ledgerDir: '_Ledger',
      templatesDir: '_Templates',
      agentsDir: 'Agents'
    }
  };
  try {
    const fh = await cfgDir.getFileHandle('ledger-manifest.json', { create: true });
    const writable = await fh.createWritable();
    await writable.write(JSON.stringify(manifestPayload, null, 2));
    await writable.close();
    bindActiveProfileToLedger(nextLedgerId, nextLedgerName);
    return manifestPayload;
  } catch (err) {
    console.warn('Could not write _Config/ledger-manifest.json:', err);
    return null;
  }
}

function syncQueue4ActionStates() {
  const hasDir = Boolean(teamRootDirHandle || cachedTeamRootDirHandle || parentDirHandle);
  const hasRows = Array.isArray(allRows) && allRows.length > 0;
  if (typeof menuOpenSharedQueue !== 'undefined' && menuOpenSharedQueue) {
    menuOpenSharedQueue.disabled = !hasDir;
  }
  if (typeof btnOpenSharedQueue !== 'undefined' && btnOpenSharedQueue) {
    btnOpenSharedQueue.style.display = 'inline-flex';
  }
  if (typeof btnDockSendToQueue !== 'undefined' && btnDockSendToQueue) {
    btnDockSendToQueue.style.display = (hasDir && typeof dockEditingTarget !== 'undefined' && dockEditingTarget)
      ? 'inline-block'
      : 'none';
  }
  if (typeof btnTicketSendToQueue !== 'undefined' && btnTicketSendToQueue) {
    btnTicketSendToQueue.disabled = !hasDir;
  }
  if (typeof btnExportCurrentViewCsv !== 'undefined' && btnExportCurrentViewCsv) {
    btnExportCurrentViewCsv.disabled = !workbook || !hasRows;
  }
  if (typeof btnRestoreBrowserState !== 'undefined' && btnRestoreBrowserState) {
    btnRestoreBrowserState.disabled = !hasDir;
  }
}

function buildWorkbookSlug(fileName) {
  const base = String(fileName || 'workbook')
    .replace(/\.xlsx$/i, '')
    .replace(/\s*\(view only\)\s*$/i, '')
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, '-')
    .replace(/^-+|-+$/g, '');
  return (base || 'workbook').slice(0, 64);
}

async function resolveJsonMirrorsDirHandle({ create = false } = {}) {
  // 1. Prefer existing _ViewOnly_JSON folder across linked roots without creating orphans
  const readCandidates = [
    teamRootDirHandle,
    parentDirHandle
  ].filter(Boolean);
  for (const dir of readCandidates) {
    try {
      return await dir.getDirectoryHandle('_ViewOnly_JSON', { create: false });
    } catch (_) { /* try next */ }
  }
  if (!create) return null;

  // 2. When creating, write to Team Root (never create inside supervisorDirHandle)
  if (teamRootDirHandle) {
    try {
      return await teamRootDirHandle.getDirectoryHandle('_ViewOnly_JSON', { create: true });
    } catch (_) { /* ignore */ }
  }
  if (parentDirHandle && !cachedTeamRootDirHandle) {
    try {
      return await parentDirHandle.getDirectoryHandle('_ViewOnly_JSON', { create: true });
    } catch (_) { /* ignore */ }
  }
  return null;
}

function extractMirrorRecordsFromWorkbook(wb) {
  if (!wb || typeof wb.eachSheet !== 'function') return { sheetCount: 0, latestSheetName: '', records: [] };
  const dailyTabs = [];
  wb.eachSheet((ws) => {
    const raw = String(ws.name || '').trim();
    if (DATE_TAB_REGEX.test(raw)) {
      dailyTabs.push({ ws, name: raw, time: parseDateTab(raw) });
    }
  });
  dailyTabs.sort((a, b) => a.time - b.time);

  const grouped = new Map();
  dailyTabs.forEach(({ ws, name }) => {
    const colMap = getWorksheetColumnMap(ws);
    ws.eachRow({ includeEmpty: false }, (row, rowNumber) => {
      if (rowNumber === 1) return;
      let hasVisible = false;
      const customValues = {};
      if (colMap.isCustomSchema && Array.isArray(colMap.columns)) {
        colMap.columns.forEach((col) => {
          const val = cellText(row, col.colIndex);
          if (val) hasVisible = true;
          customValues[`col_${col.colIndex}`] = val;
        });
      } else {
        for (let c = 1; c <= 10; c++) {
          if (cellText(row, c)) {
            hasVisible = true;
            break;
          }
        }
      }
      if (!hasVisible) return;

      let key = cellText(row, colMap.trackingCol).toLowerCase();
      if (!UUID_REGEX.test(key)) {
        key = getOrAssignLegacyBackfillGuid(
          workingFileHandle ? workingFileHandle.name : 'workbook.xlsx',
          name,
          rowNumber
        );
      }

      const entry = colMap.isCustomSchema
        ? {
            key,
            sheetName: name,
            rowNumber,
            subject: colMap.primaryCol ? cellText(row, colMap.primaryCol) : '',
            ticket: colMap.ticketCol ? cellText(row, colMap.ticketCol) : '',
            broker: colMap.secondaryCol ? cellText(row, colMap.secondaryCol) : '',
            master: '',
            bidder: '',
            action: colMap.actionCol ? cellText(row, colMap.actionCol) : '',
            yard: '',
            lots: '',
            notes: colMap.notesCol ? cellText(row, colMap.notesCol) : '',
            status: colMap.statusCol ? cellText(row, colMap.statusCol) : '',
            customValues
          }
        : {
            key,
            sheetName: name,
            rowNumber,
            subject: cellText(row, 1),
            ticket: cellText(row, 2),
            broker: cellText(row, 3),
            master: cellText(row, 4),
            bidder: cellText(row, 5),
            action: cellText(row, 6),
            yard: cellText(row, 7),
            lots: cellText(row, 8),
            notes: cellText(row, 9),
            status: cellText(row, 10),
            customValues: null
          };

      if (!grouped.has(key)) grouped.set(key, []);
      grouped.get(key).push(entry);
    });
  });

  const records = [];
  grouped.forEach((entries, trackingUuid) => {
    const latest = entries[entries.length - 1];
    const first = entries[0];
    const uniqueSheets = new Set(entries.map(e => e.sheetName));
    const timeline = entries.map(e => {
      const normalizedEntryNotes = typeof normalizeNotesBlockUniform === 'function'
        ? normalizeNotesBlockUniform(e.notes || '', e.sheetName)
        : (e.notes || '');
      let entryOverdue = false;
      if (typeof evaluateRequestOverdueMetrics === 'function') {
        const entryEv = evaluateRequestOverdueMetrics(
          entries.filter(x => parseDateTab(x.sheetName) <= parseDateTab(e.sheetName)),
          e.sheetName,
          e.status,
          trackingUuid
        );
        entryOverdue = Boolean(
          (typeof isCompletedStatus !== 'function' || !isCompletedStatus(e.status)) &&
          ((typeof isOverdueStatus === 'function' && isOverdueStatus(e.status)) || (entryEv && entryEv.qualifiesForAutoOverdue))
        );
      } else {
        entryOverdue = /overdue/i.test(e.status || '');
      }
      return {
        date: e.sheetName,
        sheetName: e.sheetName,
        rowNumber: e.rowNumber,
        status: e.status || '',
        isOverdue: entryOverdue,
        notes: normalizedEntryNotes
      };
    });

    const aggregatedNotes = typeof mergeChronologicalActionNotes === 'function'
      ? mergeChronologicalActionNotes(entries)
      : (typeof mergeNotesChronologically === 'function'
          ? mergeNotesChronologically(entries.map(e => e.notes).filter(Boolean), latest.sheetName)
          : entries
              .filter(e => e.notes && e.notes.trim() !== '')
              .map(e => `[${e.sheetName}] ${e.notes.trim()}`)
              .join('\n'));

    let overdueInfo = { isOverdue: false, reason: '' };
    const latestCompleted = typeof isCompletedStatus === 'function' && isCompletedStatus(latest.status);
    if (!latestCompleted && typeof evaluateRequestOverdueMetrics === 'function') {
      const ev = evaluateRequestOverdueMetrics(entries, latest.sheetName, latest.status, trackingUuid);
      const isStatusOvd = typeof isOverdueStatus === 'function' && isOverdueStatus(latest.status);
      const isOvd = Boolean(isStatusOvd || (ev && ev.qualifiesForAutoOverdue));
      let reason = '';
      if (isStatusOvd) reason = 'Marked Overdue';
      else if (ev && ev.qualifiesForAutoOverdue) {
        reason = ev.ageDays > SMART_OVERDUE_MAX_AGE_DAYS
          ? `Open ${ev.ageDays}d (>${SMART_OVERDUE_MAX_AGE_DAYS}d)`
          : `Carried ${ev.carryCount}x (>=${SMART_OVERDUE_MIN_CARRIES}x)`;
      }
      overdueInfo = { isOverdue: isOvd, reason };
    }

    const accessedMs = typeof getRowLastAccessedMs === 'function' ? getRowLastAccessedMs(trackingUuid) : 0;
    const actionCat = typeof resolveActionParentCategory === 'function'
      ? resolveActionParentCategory(latest.action || '')
      : '';
    const effectiveFlag = typeof resolveEffectiveRowFlag === 'function'
      ? resolveEffectiveRowFlag(trackingUuid)
      : (typeof getRowFlagState === 'function'
        ? getRowFlagState(trackingUuid)
        : { flagged: false, flagUpdatedAt: '', flaggedBy: '' });

    records.push({
      trackingUuid,
      parentTrackingUuid: null,
      subject: latest.subject || '',
      ticketNumber: latest.ticket || '',
      masterTicketNumber: '',
      subTicketNumbers: [],
      brokerName: latest.broker || '',
      masterNumber: latest.master || '',
      bidderNumber: latest.bidder || '',
      requestedAction: latest.action || '',
      actionCategory: actionCat || '',
      yardNumber: latest.yard || '',
      lotNumbers: latest.lots || '',
      notes: aggregatedNotes || (typeof normalizeNotesBlockUniform === 'function' ? normalizeNotesBlockUniform(latest.notes || '', latest.sheetName) : (latest.notes || '')),
      status: latest.status || '',
      flagged: Boolean(effectiveFlag.flagged),
      flagUpdatedAt: effectiveFlag.flagUpdatedAt || '',
      flaggedBy: effectiveFlag.flaggedBy || '',
      customValues: latest.customValues || {},
      firstSeenDate: first.sheetName,
      lastSeenDate: latest.sheetName,
      latestSheetName: latest.sheetName,
      latestRowNumber: latest.rowNumber,
      carryCount: uniqueSheets.size,
      isOverdue: overdueInfo.isOverdue,
      overdueReason: overdueInfo.reason,
      lastAccessedAt: accessedMs > 0 ? new Date(accessedMs).toISOString() : '',
      timeline
    });
  });

  const latestSheetName = dailyTabs.length > 0 ? dailyTabs[dailyTabs.length - 1].name : '';
  return { sheetCount: dailyTabs.length, latestSheetName, records };
}

async function writeJsonViewOnlyMirror() {
  if (!workbook || !workingFileHandle) return false;
  if (!isActiveProfileJsonMirrorEnabled()) return false;
  const mirrorsDir = await resolveJsonMirrorsDirHandle({ create: true });
  if (!mirrorsDir) return false;

  const wbOwner = (typeof resolveActiveWorkbookOwnerIdentity === 'function')
    ? resolveActiveWorkbookOwnerIdentity(workbook, workingFileHandle.name)
    : {
        agentUuid: (agentIdentity && UUID_REGEX.test(agentIdentity.agentUuid || ''))
          ? agentIdentity.agentUuid.toLowerCase()
          : generateTrackingGuid(),
        agentName: (agentIdentity && agentIdentity.agentName) || '',
        role: (agentIdentity && agentIdentity.role) || 'agent',
        isForeignWorkbook: false
      };

  const agentUuid = (wbOwner.agentUuid && UUID_REGEX.test(wbOwner.agentUuid))
    ? wbOwner.agentUuid.toLowerCase()
    : generateTrackingGuid();
  const workbookSlug = buildWorkbookSlug(workingFileHandle.name);
  const fileName = `mirror_${agentUuid}__${workbookSlug}.json`;
  const activeProf = getActiveTrackerProfile();
  const { sheetCount, latestSheetName, records } = extractMirrorRecordsFromWorkbook(workbook);

  const columnsMeta = (activeSchemaConfig && Array.isArray(activeSchemaConfig.columns) && activeSchemaConfig.columns.length > 0)
    ? activeSchemaConfig.columns.map(c => ({
        col: c.colIndex,
        header: c.header,
        label: c.label || c.header,
        role: c.role || 'extra'
      }))
    : [];

  const payload = {
    schemaVersion: 'trackerui.mirror.v1',
    ledgerId: getEffectiveActiveLedgerId(),
    ledgerName: getEffectiveActiveLedgerName(),
    exportedAt: new Date().toISOString(),
    appVersion: APP_VERSION,
    agent: {
      agentUuid,
      agentName: wbOwner.agentName || '',
      role: wbOwner.role || 'agent'
    },
    workbook: {
      workbookSlug,
      fileName: workingFileHandle.name,
      profileId: activeProfileId || DEFAULT_TRACKER_PROFILE_ID,
      profileName: activeProf ? activeProf.name : 'Daily Tracker',
      schemaMode: (activeSchemaConfig && !activeSchemaConfig.isStandardSchema) ? 'custom' : 'standard',
      sheetCount,
      latestSheetName,
      columns: columnsMeta
    },
    records
  };

  if (typeof window !== 'undefined') {
    window.__lastTrackerWorkbookWriteAt = Date.now();
  }
  const fh = await mirrorsDir.getFileHandle(fileName, { create: true });
  const writable = await fh.createWritable();
  await writable.write(JSON.stringify(payload, null, 2));
  await writable.close();

  // Self-heal any previously polluted mirror written under the viewer's UUID for a foreign workbook
  const myUuid = (agentIdentity && UUID_REGEX.test(agentIdentity.agentUuid || ''))
    ? agentIdentity.agentUuid.toLowerCase()
    : '';
  if (wbOwner.isForeignWorkbook && myUuid && myUuid !== agentUuid && typeof mirrorsDir.removeEntry === 'function') {
    const pollutedName = `mirror_${myUuid}__${workbookSlug}.json`;
    try {
      const oldFh = await mirrorsDir.getFileHandle(pollutedName, { create: false });
      const oldParsed = JSON.parse(await (await oldFh.getFile()).text());
      const oldWbName = oldParsed && oldParsed.workbook && oldParsed.workbook.fileName;
      const oldWbSlug = oldParsed && oldParsed.workbook && oldParsed.workbook.workbookSlug;
      if (oldWbName === workingFileHandle.name || oldWbSlug === workbookSlug) {
        await mirrorsDir.removeEntry(pollutedName);
      }
    } catch (_) { /* no polluted mirror to clean up */ }
  }

  if (typeof window !== 'undefined') {
    window.__lastTrackerWorkbookWriteAt = Date.now();
  }
  return true;
}

// --- Conflict-Free Shared Request Queue (_SharedQueue/) ---
function getLocalCalendarDates(dt = new Date()) {
  const yyyy = dt.getFullYear();
  const mm = String(dt.getMonth() + 1).padStart(2, '0');
  const dd = String(dt.getDate()).padStart(2, '0');
  return {
    mmDdYyyy: `${mm}-${dd}-${yyyy}`,
    yyyyMmDd: `${yyyy}-${mm}-${dd}`
  };
}

function doesTimestampMatchToday(rawVal) {
  const str = String(rawVal || '').trim();
  if (!str) return false;
  const { mmDdYyyy, yyyyMmDd } = getLocalCalendarDates();
  if (str === mmDdYyyy || str === yyyyMmDd) return true;

  // Handle MM/DD/YYYY or M/D/YYYY
  const usMatch = str.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})$/);
  if (usMatch) {
    const mm = String(parseInt(usMatch[1], 10)).padStart(2, '0');
    const dd = String(parseInt(usMatch[2], 10)).padStart(2, '0');
    let yyyy = parseInt(usMatch[3], 10);
    if (yyyy < 100) yyyy += 2000;
    return `${mm}-${dd}-${yyyy}` === mmDdYyyy;
  }

  // Handle ISO-8601 date-time strings in local calendar timezone
  const ms = Date.parse(str);
  if (!Number.isFinite(ms)) return false;
  return getLocalCalendarDates(new Date(ms)).yyyyMmDd === yyyyMmDd;
}

function isClaimOwnerActiveToday(claim, item = null) {
  if (!claim) return false;
  if (doesTimestampMatchToday(claim.claimedAt)) return true;

  const claimAgent = String(claim.agentUuid || '').trim().toLowerCase();
  const checkActivity = (act) => {
    if (!act || typeof act !== 'object') return false;
    return (
      doesTimestampMatchToday(act.agentLatestSeenDate) ||
      doesTimestampMatchToday(act.lastSeenDate) ||
      doesTimestampMatchToday(act.lastAccessedAt)
    );
  };

  if (checkActivity(claim.ownerActivity)) return true;
  if (item && item.ownerActivity && typeof item.ownerActivity === 'object') {
    const itemOwnerUuid = String(item.ownerActivity.agentUuid || '').trim().toLowerCase();
    if (!itemOwnerUuid || !claimAgent || itemOwnerUuid === claimAgent) {
      if (checkActivity(item.ownerActivity)) return true;
    }
  }
  return false;
}

async function resolveSharedQueueDirHandle({ create = false, allowPromptCachedTeamRoot = false } = {}) {
  if (allowPromptCachedTeamRoot && !teamRootDirHandle && cachedTeamRootDirHandle && typeof verifyDirectoryHandleAccess === 'function') {
    const check = await verifyDirectoryHandleAccess(cachedTeamRootDirHandle, 'readwrite', { allowPrompt: true });
    if (check.ok) {
      teamRootDirHandle = cachedTeamRootDirHandle;
      if (typeof updateTeamRootDirUI === 'function') updateTeamRootDirUI();
    }
  }

  const readCandidates = [
    { handle: teamRootDirHandle, sourceType: 'teamRoot' },
    { handle: parentDirHandle, sourceType: 'agent' }
  ].filter(c => Boolean(c.handle));

  for (const cand of readCandidates) {
    try {
      const sqDir = await cand.handle.getDirectoryHandle('_SharedQueue', { create: false });
      sharedQueueResolvedSourceInfo = { sourceType: cand.sourceType, folderName: cand.handle.name || '' };
      return sqDir;
    } catch (_) { /* try next */ }
  }

  if (!create) {
    sharedQueueResolvedSourceInfo = { sourceType: '', folderName: '' };
    return null;
  }

  if (teamRootDirHandle) {
    try {
      const sqDir = await teamRootDirHandle.getDirectoryHandle('_SharedQueue', { create: true });
      sharedQueueResolvedSourceInfo = { sourceType: 'teamRoot', folderName: teamRootDirHandle.name || '' };
      return sqDir;
    } catch (_) { /* ignore */ }
  }

  // Never create orphan _SharedQueue inside supervisorDirHandle or when Team Root is cached/pending
  if (parentDirHandle && !cachedTeamRootDirHandle) {
    try {
      const sqDir = await parentDirHandle.getDirectoryHandle('_SharedQueue', { create: true });
      sharedQueueResolvedSourceInfo = { sourceType: 'agent', folderName: parentDirHandle.name || '' };
      return sqDir;
    } catch (_) { /* ignore */ }
  }

  sharedQueueResolvedSourceInfo = { sourceType: '', folderName: '' };
  return null;
}

function getAgentAvatarInitials(name) {
  const parts = String(name || '').trim().split(/\s+/).filter(Boolean);
  if (parts.length === 0) return '??';
  if (parts.length === 1) return parts[0].slice(0, 2).toUpperCase();
  return (parts[0][0] + parts[parts.length - 1][0]).toUpperCase();
}

function getAgentHueIndex(label) {
  const str = String(label || '').trim().toLowerCase();
  let h = 0;
  for (let i = 0; i < str.length; i++) {
    h = ((h << 5) - h + str.charCodeAt(i)) | 0;
  }
  return Math.abs(h) % 8;
}

function resolveQueueItemSourceAgent(item, myIdentity = null) {
  const myUuid = String((myIdentity && myIdentity.agentUuid) || (typeof agentIdentity !== 'undefined' && agentIdentity && agentIdentity.agentUuid) || '').trim().toLowerCase();
  const myName = String((myIdentity && myIdentity.agentName) || (typeof agentIdentity !== 'undefined' && agentIdentity && agentIdentity.agentName) || '').trim().toLowerCase();

  const ownerAct = (item && item.ownerActivity && typeof item.ownerActivity === 'object') ? item.ownerActivity : null;
  const createdBy = (item && item.createdBy && typeof item.createdBy === 'object') ? item.createdBy : null;
  const p = (item && item.payload && typeof item.payload === 'object') ? item.payload : {};

  let rawName = ownerAct && ownerAct.agentName ? String(ownerAct.agentName).trim() : '';
  let rawUuid = ownerAct && ownerAct.agentUuid ? String(ownerAct.agentUuid).trim().toLowerCase() : '';

  const wbFileName = (ownerAct && ownerAct.workbookFileName) ? String(ownerAct.workbookFileName).trim() : '';
  const explicitWbOwner = (wbFileName && typeof inferExplicitAgentFromWorkbookFileName === 'function')
    ? inferExplicitAgentFromWorkbookFileName(wbFileName)
    : '';
  if (
    explicitWbOwner &&
    (!rawName || (typeof normalizeAgentNameKey === 'function' && normalizeAgentNameKey(explicitWbOwner) !== normalizeAgentNameKey(rawName)))
  ) {
    rawName = explicitWbOwner;
    rawUuid = typeof deterministicAgentUuidFromName === 'function'
      ? deterministicAgentUuidFromName(explicitWbOwner)
      : '';
  }

  if (!rawName && p.agentName) {
    rawName = String(p.agentName).trim();
  }
  if (!rawName && createdBy && createdBy.actorName) {
    const actorName = String(createdBy.actorName).trim();
    const isManualCoordinator =
      item &&
      item.sourceKind === 'manual-queue' &&
      createdBy.sourceApp === 'LedgerUI';
    if (!isManualCoordinator && !/^(coordinator|team|supervisor|ledgerui|unnamed)$/i.test(actorName)) {
      rawName = actorName;
      if (!rawUuid && createdBy.actorUuid) {
        rawUuid = String(createdBy.actorUuid).trim().toLowerCase();
      }
    }
  }

  const cleanName = (rawName && !/^unnamed(?:\s+agent)?$/i.test(rawName)) ? rawName : '';
  const isUnassigned = !cleanName && !rawUuid;
  const displayName = isUnassigned ? 'Unassigned Team Queue' : (cleanName || `Agent ${rawUuid.slice(0, 8)}`);
  const firstName = isUnassigned ? 'Unassigned' : (displayName.split(/\s+/)[0] || displayName);
  const agentKey = isUnassigned
    ? '__unassigned__'
    : (rawUuid ? `uuid:${rawUuid}` : `name:${displayName.toLowerCase()}`);

  const isFromMyQueue = !isUnassigned && (
    (myUuid && rawUuid && rawUuid === myUuid) ||
    (myName && cleanName && cleanName.toLowerCase() === myName)
  );

  const lastSeenDate = (ownerAct && (ownerAct.agentLatestSeenDate || ownerAct.lastSeenDate)) || p.lastSeenDate || '';
  const isSourceAgentActiveToday = !isUnassigned && Boolean(
    (ownerAct && (
      doesTimestampMatchToday(ownerAct.agentLatestSeenDate) ||
      doesTimestampMatchToday(ownerAct.lastSeenDate) ||
      doesTimestampMatchToday(ownerAct.lastAccessedAt)
    )) ||
    (!ownerAct && item && item.sourceKind !== 'manual-queue' && doesTimestampMatchToday(item.updatedAt || item.createdAt))
  );

  return {
    agentKey,
    agentName: displayName,
    firstName,
    initials: isUnassigned ? '📥' : getAgentAvatarInitials(displayName),
    agentUuid: rawUuid,
    hueIndex: isUnassigned ? 0 : getAgentHueIndex(displayName),
    isUnassigned,
    isFromMyQueue,
    isSourceAgentActiveToday,
    lastSeenDate: String(lastSeenDate || '').trim(),
    carryCount: Number((ownerAct && ownerAct.carryCount) || 0),
    isOverdue: Boolean(ownerAct && ownerAct.isOverdue),
    workbookFileName: (ownerAct && ownerAct.workbookFileName) ? String(ownerAct.workbookFileName).trim() : ''
  };
}

function mergeSharedQueueSources(snapshotItems, individualItems, liveClaimsList) {
  const itemsByTracking = new Map();
  const embeddedClaims = [];

  const upsertItem = (raw, preferOnTie = false) => {
    if (!raw || raw.schemaVersion !== 'trackerui.queue.item.v1') return;
    const tid = String(raw.trackingUuid || '').trim().toLowerCase();
    if (!tid) return;
    const normalized = { ...raw, trackingUuid: tid };

    if (raw.winningClaim && typeof raw.winningClaim === 'object' && raw.winningClaim.agentUuid) {
      embeddedClaims.push({
        schemaVersion: 'trackerui.queue.claim.v1',
        ledgerId: raw.ledgerId || '',
        ...raw.winningClaim,
        trackingUuid: tid,
        claimState: raw.winningClaim.claimState || 'claimed'
      });
    }

    const existing = itemsByTracking.get(tid);
    if (!existing) {
      itemsByTracking.set(tid, normalized);
      return;
    }
    const tNew = Date.parse(normalized.updatedAt || normalized.createdAt || '') || 0;
    const tOld = Date.parse(existing.updatedAt || existing.createdAt || '') || 0;
    if (tNew > tOld || (tNew === tOld && preferOnTie)) {
      itemsByTracking.set(tid, {
        ...existing,
        ...normalized,
        ownerActivity: normalized.ownerActivity || existing.ownerActivity,
        overlay: normalized.overlay || existing.overlay
      });
    }
  };

  (Array.isArray(snapshotItems) ? snapshotItems : []).forEach(it => upsertItem(it, false));
  (Array.isArray(individualItems) ? individualItems : []).forEach(it => upsertItem(it, true));

  // Combine live _SharedQueue/claims/*.json with snapshot embedded claims, letting newer live files win
  const claimsByPair = new Map();
  const upsertClaim = (c, isLiveFile) => {
    if (!c || !c.agentUuid || !c.trackingUuid) return;
    const tid = String(c.trackingUuid).trim().toLowerCase();
    const aid = String(c.agentUuid).trim().toLowerCase();
    const pairKey = `${tid}::${aid}`;
    const existing = claimsByPair.get(pairKey);
    if (!existing) {
      claimsByPair.set(pairKey, { ...c, trackingUuid: tid, _isLiveFile: isLiveFile });
      return;
    }
    const tNew = Date.parse(c.claimedAt || '') || 0;
    const tOld = Date.parse(existing.claimedAt || '') || 0;
    if (tNew > tOld || (tNew === tOld && isLiveFile && !existing._isLiveFile)) {
      claimsByPair.set(pairKey, { ...c, trackingUuid: tid, _isLiveFile: isLiveFile });
    }
  };

  embeddedClaims.forEach(c => upsertClaim(c, false));
  (Array.isArray(liveClaimsList) ? liveClaimsList : []).forEach(c => upsertClaim(c, true));

  return {
    mergedItems: Array.from(itemsByTracking.values()),
    mergedClaims: Array.from(claimsByPair.values())
  };
}

function resolveWinningClaimForQueueItem(claimsList, item = null) {
  const activeClaims = (Array.isArray(claimsList) ? claimsList : [])
    .filter(c => c && String(c.claimState || '').trim().toLowerCase() === 'claimed' && c.agentUuid);
  if (activeClaims.length === 0) return null;

  // CONTRACT.md Section 3.4: Active-Today Priority (stale prior-day claims yield to today's claims)
  const activeTodayClaims = activeClaims.filter(c => isClaimOwnerActiveToday(c, item));
  const pool = activeTodayClaims.length > 0 ? activeTodayClaims : activeClaims;

  // Explicit takeover: true supersedes non-takeover claims by latest claimedAt
  const takeoverClaims = pool.filter(c => c.takeover === true);
  if (takeoverClaims.length > 0) {
    takeoverClaims.sort((a, b) => {
      const tA = Date.parse(a.claimedAt || '') || 0;
      const tB = Date.parse(b.claimedAt || '') || 0;
      if (tB !== tA) return tB - tA;
      return String(a.agentUuid).localeCompare(String(b.agentUuid));
    });
    return takeoverClaims[0];
  }

  // Simultaneous non-takeover tiebreaker: earliest claimedAt + lexicographically smallest agentUuid
  pool.sort((a, b) => {
    const tA = Date.parse(a.claimedAt || '') || Number.MAX_SAFE_INTEGER;
    const tB = Date.parse(b.claimedAt || '') || Number.MAX_SAFE_INTEGER;
    if (tA !== tB) return tA - tB;
    return String(a.agentUuid).localeCompare(String(b.agentUuid));
  });
  return pool[0];
}

async function scanSharedQueueState() {
  let manifestFromDisk = null;
  if (typeof ensureOrReadLedgerManifest === 'function' && (teamRootDirHandle || parentDirHandle)) {
    manifestFromDisk = await ensureOrReadLedgerManifest(teamRootDirHandle || parentDirHandle, { createIfMissing: false });
  }

  const sqDir = await resolveSharedQueueDirHandle({ create: false });
  if (!sqDir) {
    sharedQueueModalEntries = [];
    sharedQueueDiscoveredMismatchLedger = null;
    updateSharedQueueCountBadge(0);
    renderSharedQueueFolderAndMismatchBanners();
    return [];
  }

  let itemsDir = null;
  let claimsDir = null;
  try {
    itemsDir = await sqDir.getDirectoryHandle('items', { create: false });
  } catch (_) { /* no items yet */ }
  try {
    claimsDir = await sqDir.getDirectoryHandle('claims', { create: false });
  } catch (_) { /* no claims yet */ }

  let activeLedgerId = getEffectiveActiveLedgerId();
  const parsedClaims = [];
  if (claimsDir) {
    for await (const entry of claimsDir.values()) {
      if (entry.kind !== 'file' || !entry.name.toLowerCase().endsWith('.json')) continue;
      try {
        const parsed = JSON.parse(await (await entry.getFile()).text());
        if (!parsed || parsed.schemaVersion !== 'trackerui.queue.claim.v1') continue;
        const tid = String(parsed.trackingUuid || '').trim().toLowerCase();
        if (!tid) continue;
        parsedClaims.push({ ...parsed, trackingUuid: tid });
      } catch (_) { /* skip malformed claim */ }
    }
  }

  const snapshotRawItems = [];
  try {
    const snapFh = await sqDir.getFileHandle('shared-queue.json', { create: false });
    const snapParsed = JSON.parse(await (await snapFh.getFile()).text());
    if (snapParsed && typeof snapParsed === 'object') {
      const rawList = Array.isArray(snapParsed.items)
        ? snapParsed.items
        : (Array.isArray(snapParsed.records) ? snapParsed.records : []);
      rawList.forEach((it) => {
        if (it && it.schemaVersion === 'trackerui.queue.item.v1') {
          snapshotRawItems.push(it);
        }
      });
    }
  } catch (_) { /* no consolidated shared-queue.json snapshot yet */ }

  const individualRawItems = [];
  if (itemsDir) {
    for await (const entry of itemsDir.values()) {
      if (entry.kind !== 'file' || !entry.name.toLowerCase().endsWith('.json')) continue;
      try {
        const parsed = JSON.parse(await (await entry.getFile()).text());
        if (!parsed || parsed.schemaVersion !== 'trackerui.queue.item.v1') continue;
        individualRawItems.push(parsed);
      } catch (_) { /* skip malformed item */ }
    }
  }

  const { mergedItems: parsedItems, mergedClaims } = mergeSharedQueueSources(
    snapshotRawItems,
    individualRawItems,
    parsedClaims
  );

  const matchingLedgerItems = activeLedgerId
    ? parsedItems.filter(it => !it.ledgerId || String(it.ledgerId).trim().toLowerCase() === activeLedgerId)
    : parsedItems;
  const mismatchedLedgerItems = activeLedgerId
    ? parsedItems.filter(it => it.ledgerId && String(it.ledgerId).trim().toLowerCase() !== activeLedgerId)
    : [];

  sharedQueueDiscoveredMismatchLedger = null;
  if (matchingLedgerItems.length === 0 && mismatchedLedgerItems.length > 0) {
    const discoveredId = String(mismatchedLedgerItems[0].ledgerId || '').trim().toLowerCase();
    if (!manifestFromDisk && UUID_REGEX.test(discoveredId)) {
      // No local manifest file locks us to the stale cached ID; auto-sync to the live SharedQueue ledgerId
      bindActiveProfileToLedger(discoveredId, '');
      activeLedgerId = discoveredId;
    } else if (UUID_REGEX.test(discoveredId)) {
      sharedQueueDiscoveredMismatchLedger = {
        ledgerId: discoveredId,
        count: mismatchedLedgerItems.length
      };
    }
  }

  const claimsByTracking = new Map();
  mergedClaims.forEach((c) => {
    const cLid = String(c.ledgerId || '').trim().toLowerCase();
    if (activeLedgerId && cLid && cLid !== activeLedgerId) return;
    if (!claimsByTracking.has(c.trackingUuid)) claimsByTracking.set(c.trackingUuid, []);
    claimsByTracking.get(c.trackingUuid).push(c);
  });

  const myUuid = (agentIdentity && agentIdentity.agentUuid ? agentIdentity.agentUuid : '').toLowerCase();
  const activeWbOpenKeys = new Set(
    (typeof allRows !== 'undefined' && Array.isArray(allRows) ? allRows : [])
      .filter(r => r && r.key && (typeof isCompletedStatus !== 'function' || !isCompletedStatus(r.status)))
      .map(r => String(r.key).trim().toLowerCase())
  );
  const activeWbOwner = (typeof workbook !== 'undefined' && workbook && typeof workingFileHandle !== 'undefined' && workingFileHandle && typeof resolveActiveWorkbookOwnerIdentity === 'function')
    ? resolveActiveWorkbookOwnerIdentity()
    : null;
  const items = [];
  parsedItems.forEach((parsed) => {
    const iLid = String(parsed.ledgerId || '').trim().toLowerCase();
    if (activeLedgerId && iLid && iLid !== activeLedgerId) return;
    const claims = claimsByTracking.get(parsed.trackingUuid) || [];
    const winningClaim = resolveWinningClaimForQueueItem(claims, parsed);
    const sourceAgent = resolveQueueItemSourceAgent(parsed);
    const qStatus = String(parsed.queueStatus || 'open').trim().toLowerCase();
    const isClosedQueueItem = ['closed', 'completed', 'cancelled', 'archived'].includes(qStatus);
    const winningClaimActiveToday = winningClaim ? isClaimOwnerActiveToday(winningClaim, parsed) : false;
    const isMine = Boolean(winningClaim && myUuid && String(winningClaim.agentUuid || '').toLowerCase() === myUuid);
    const isPresentInActiveWorkbook = activeWbOpenKeys.has(parsed.trackingUuid);
    const isOwnWorkbookEcho = Boolean(parsed.sourceKind === 'ledger-auto' && !winningClaim && isPresentInActiveWorkbook);
    const isAvailableToClaim = !isClosedQueueItem && !isOwnWorkbookEcho && (!winningClaim || (!isMine && !winningClaimActiveToday));

    items.push({
      ...parsed,
      sourceAgent,
      winningClaim,
      winningClaimActiveToday,
      isClosedQueueItem,
      isOwnWorkbookEcho,
      isAvailableToClaim,
      activeWbOwnerName: (activeWbOwner && activeWbOwner.isForeignWorkbook) ? activeWbOwner.agentName : '',
      allClaims: claims
    });
  });

  const priorityRank = { Urgent: 0, High: 1, Normal: 2 };
  items.sort((a, b) => {
    const aClosed = a.isClosedQueueItem ? 1 : 0;
    const bClosed = b.isClosedQueueItem ? 1 : 0;
    if (aClosed !== bClosed) return aClosed - bClosed;
    const aAvail = a.isAvailableToClaim ? 0 : 1;
    const bAvail = b.isAvailableToClaim ? 0 : 1;
    if (aAvail !== bAvail) return aAvail - bAvail;
    const aInactiveOwner = (a.sourceAgent && !a.sourceAgent.isUnassigned && !a.sourceAgent.isSourceAgentActiveToday) ? 0 : 1;
    const bInactiveOwner = (b.sourceAgent && !b.sourceAgent.isUnassigned && !b.sourceAgent.isSourceAgentActiveToday) ? 0 : 1;
    if (aInactiveOwner !== bInactiveOwner) return aInactiveOwner - bInactiveOwner;
    const pA = priorityRank[a.priority] ?? 2;
    const pB = priorityRank[b.priority] ?? 2;
    if (pA !== pB) return pA - pB;
    return (Date.parse(b.createdAt || '') || 0) - (Date.parse(a.createdAt || '') || 0);
  });

  sharedQueueModalEntries = items;
  const availableCount = items.filter(i => i.isAvailableToClaim).length;
  updateSharedQueueCountBadge(availableCount);
  renderSharedQueueFolderAndMismatchBanners();
  await syncLedgerOverlaysAndBidirectionalNotes({
    queueItems: items,
    applyWorkbookNotes: true
  }).catch((err) => {
    console.warn('Could not sync LedgerUI overlays / bidirectional notes:', err);
  });
  return items;
}

// --- BIDIRECTIONAL LEDGER OVERLAYS, FLAGS & NOTES SYNC (_Ledger/ & shared-queue.json) ---
let overlayNoteSyncInFlight = false;

function serializePeerActivitySnapshot(mapObj) {
  if (!(mapObj instanceof Map)) return '';
  const pairs = [];
  Array.from(mapObj.keys()).sort().forEach(k => {
    const v = mapObj.get(k);
    pairs.push([k, v && v.claimedBy ? v.claimedBy.agentUuid : '', v && v.latestPeer ? `${v.latestPeer.agentUuid}:${v.latestPeer.status}:${v.latestPeer.lastSeenDate}` : '', v && v.closedPeer ? `${v.closedPeer.agentUuid}:${v.closedPeer.status}:${v.closedPeer.lastSeenDate}` : '']);
  });
  return JSON.stringify(pairs);
}

async function readPeerRequestActivityFromTeamRoot(queueItems = null) {
  const prevSig = serializePeerActivitySnapshot(peerRequestActivityMap);
  const nextMap = new Map();
  const activeLedgerId = getEffectiveActiveLedgerId();
  const wbOwner = (typeof workbook !== 'undefined' && workbook && typeof workingFileHandle !== 'undefined' && workingFileHandle && typeof resolveActiveWorkbookOwnerIdentity === 'function')
    ? resolveActiveWorkbookOwnerIdentity()
    : null;
  const currentOwnerUuid = String((wbOwner && wbOwner.agentUuid) || (agentIdentity && agentIdentity.agentUuid) || '').trim().toLowerCase();
  const currentWorkbookSlug = (typeof workingFileHandle !== 'undefined' && workingFileHandle && workingFileHandle.name)
    ? buildWorkbookSlug(workingFileHandle.name)
    : '';

  const ensureBucket = (tid) => {
    let bucket = nextMap.get(tid);
    if (!bucket) {
      bucket = {
        trackingUuid: tid,
        claimedBy: null,
        peers: [],
        latestPeer: null,
        closedPeer: null
      };
      nextMap.set(tid, bucket);
    }
    return bucket;
  };

  // 1. Scan peer _ViewOnly_JSON/mirror_*.json snapshots
  const mirrorsDir = await resolveJsonMirrorsDirHandle({ create: false });
  if (mirrorsDir) {
    try {
      for await (const entry of mirrorsDir.values()) {
        if (entry.kind !== 'file' || !/^mirror_.*\.json$/i.test(entry.name)) continue;
        try {
          const parsed = JSON.parse(await (await entry.getFile()).text());
          if (!parsed || parsed.schemaVersion !== 'trackerui.mirror.v1') continue;
          const docLedgerId = String(parsed.ledgerId || '').trim().toLowerCase();
          if (activeLedgerId && docLedgerId && docLedgerId !== activeLedgerId) continue;

          const docAgent = parsed.agent && typeof parsed.agent === 'object' ? parsed.agent : {};
          const docWb = parsed.workbook && typeof parsed.workbook === 'object' ? parsed.workbook : {};
          const docOwnerUuid = String(docAgent.agentUuid || '').trim().toLowerCase();
          const docWbSlug = String(docWb.workbookSlug || buildWorkbookSlug(docWb.fileName || '')).trim().toLowerCase();

          // Skip active workbook's own mirror
          if (currentOwnerUuid && currentWorkbookSlug && docOwnerUuid === currentOwnerUuid && docWbSlug === currentWorkbookSlug) {
            continue;
          }

          const peerAgentName = String(docAgent.agentName || '').trim() || 'Teammate';
          const peerWbName = String(docWb.fileName || '').trim();
          const peerProfileName = String(docWb.profileName || '').trim();
          const exportedAt = String(parsed.exportedAt || '').trim();
          const recs = Array.isArray(parsed.records) ? parsed.records : [];

          recs.forEach(rec => {
            const tid = String((rec && rec.trackingUuid) || '').trim().toLowerCase();
            if (!tid) return;
            const st = String(rec.status || '').trim();
            if (!st) return;
            const lastSeenDate = String(rec.lastSeenDate || rec.latestSheetName || '').trim();
            const isComp = typeof isCompletedStatus === 'function'
              ? isCompletedStatus(st)
              : /^(complete|completed|closed|resolved|done|cancel)/i.test(st);
            const bucket = ensureBucket(tid);
            bucket.peers.push({
              agentUuid: docOwnerUuid,
              agentName: peerAgentName,
              workbookFileName: peerWbName,
              profileName: peerProfileName,
              status: st,
              isCompleted: isComp,
              lastSeenDate,
              exportedAt: String(rec.lastAccessedAt || exportedAt || '')
            });
          });
        } catch (_) { /* skip malformed mirror */ }
      }
    } catch (_) { /* ignore unreadable mirrors dir */ }
  }

  // 2. Gather active winning claims from supplied queueItems, cached modal entries, or lightweight _SharedQueue scan
  const sqEntries = (Array.isArray(queueItems) && queueItems.length > 0)
    ? queueItems
    : (Array.isArray(sharedQueueModalEntries) && sharedQueueModalEntries.length > 0 ? sharedQueueModalEntries : null);

  if (sqEntries) {
    sqEntries.forEach(it => {
      if (!it || !it.trackingUuid || !it.winningClaim || it.winningClaim.claimState !== 'claimed') return;
      const tid = String(it.trackingUuid).trim().toLowerCase();
      const bucket = ensureBucket(tid);
      bucket.claimedBy = {
        agentUuid: String(it.winningClaim.agentUuid || '').trim().toLowerCase(),
        agentName: String(it.winningClaim.agentName || '').trim() || 'Teammate',
        claimedAt: String(it.winningClaim.claimedAt || '')
      };
    });
  } else {
    const sqDir = await resolveSharedQueueDirHandle({ create: false });
    if (sqDir) {
      try {
        const claimsByTid = new Map();
        try {
          const snapFh = await sqDir.getFileHandle('shared-queue.json', { create: false });
          const snapParsed = JSON.parse(await (await snapFh.getFile()).text());
          const rawList = Array.isArray(snapParsed && snapParsed.items) ? snapParsed.items : [];
          rawList.forEach(it => {
            if (it && it.trackingUuid && it.winningClaim && it.winningClaim.claimState === 'claimed' && it.winningClaim.agentUuid) {
              const tid = String(it.trackingUuid).trim().toLowerCase();
              const itLid = String(it.ledgerId || '').trim().toLowerCase();
              if (activeLedgerId && itLid && itLid !== activeLedgerId) return;
              claimsByTid.set(tid, { ...it.winningClaim, trackingUuid: tid });
            }
          });
        } catch (_) { /* no snapshot */ }

        try {
          const claimsDir = await sqDir.getDirectoryHandle('claims', { create: false });
          for await (const entry of claimsDir.values()) {
            if (entry.kind !== 'file' || !entry.name.toLowerCase().endsWith('.json')) continue;
            try {
              const c = JSON.parse(await (await entry.getFile()).text());
              if (!c || c.schemaVersion !== 'trackerui.queue.claim.v1' || !c.trackingUuid) continue;
              const cLid = String(c.ledgerId || '').trim().toLowerCase();
              if (activeLedgerId && cLid && cLid !== activeLedgerId) continue;
              const tid = String(c.trackingUuid).trim().toLowerCase();
              const prev = claimsByTid.get(tid);
              const tNew = Date.parse(c.claimedAt || '') || 0;
              const tOld = Date.parse((prev && prev.claimedAt) || '') || 0;
              if (!prev || tNew >= tOld) {
                claimsByTid.set(tid, c);
              }
            } catch (_) { /* skip malformed claim */ }
          }
        } catch (_) { /* no claims dir */ }

        claimsByTid.forEach((c, tid) => {
          if (c && String(c.claimState || '').toLowerCase() === 'claimed' && c.agentUuid) {
            const bucket = ensureBucket(tid);
            bucket.claimedBy = {
              agentUuid: String(c.agentUuid || '').trim().toLowerCase(),
              agentName: String(c.agentName || '').trim() || 'Teammate',
              claimedAt: String(c.claimedAt || '')
            };
          }
        });
      } catch (_) { /* ignore unreadable _SharedQueue */ }
    }
  }

  // Sort peer records newest-first so latestPeer & closedPeer resolve deterministically
  const sortByPeerRecency = (a, b) => {
    const dA = a.lastSeenDate ? (parseDateTab(a.lastSeenDate) || 0) : 0;
    const dB = b.lastSeenDate ? (parseDateTab(b.lastSeenDate) || 0) : 0;
    if (dB !== dA) return dB - dA;
    return (Date.parse(b.exportedAt || '') || 0) - (Date.parse(a.exportedAt || '') || 0);
  };

  nextMap.forEach(bucket => {
    bucket.peers.sort(sortByPeerRecency);
    bucket.latestPeer = bucket.peers[0] || null;
    bucket.closedPeer = bucket.peers.find(p => p.isCompleted) || null;
  });

  peerRequestActivityMap = nextMap;
  const nextSig = serializePeerActivitySnapshot(peerRequestActivityMap);
  return {
    changed: nextSig !== prevSig,
    count: peerRequestActivityMap.size
  };
}

function getPeerActivityForItem(item) {
  if (!item || !item.key || !(peerRequestActivityMap instanceof Map)) return null;
  const normKey = String(item.key).trim().toLowerCase();
  const entry = peerRequestActivityMap.get(normKey);
  if (!entry) return null;

  const wbOwner = (typeof workbook !== 'undefined' && workbook && typeof workingFileHandle !== 'undefined' && workingFileHandle && typeof resolveActiveWorkbookOwnerIdentity === 'function')
    ? resolveActiveWorkbookOwnerIdentity()
    : null;
  const currentOwnerUuid = String((wbOwner && wbOwner.agentUuid) || (agentIdentity && agentIdentity.agentUuid) || '').trim().toLowerCase();

  const claimedByOther = (entry.claimedBy && entry.claimedBy.agentUuid && entry.claimedBy.agentUuid !== currentOwnerUuid)
    ? entry.claimedBy
    : null;

  const localStatus = (typeof getEffectiveItemStatus === 'function' ? getEffectiveItemStatus(item) : item.status) || '';
  const localCompleted = typeof isCompletedStatus === 'function' ? isCompletedStatus(localStatus) : false;

  // Find latest local tab date for this key so reopened newer tabs aren't nagged by older peer closures
  let latestLocalTabTime = item.sheetName ? (parseDateTab(item.sheetName) || 0) : 0;
  if (typeof allRows !== 'undefined' && Array.isArray(allRows)) {
    allRows.forEach(r => {
      if (r && r.key && r.key.trim().toLowerCase() === normKey && r.sheetName) {
        const t = parseDateTab(r.sheetName) || 0;
        if (t > latestLocalTabTime) latestLocalTabTime = t;
      }
    });
  }

  let closedByPeer = null;
  if (!localCompleted && entry.closedPeer) {
    const peerClosedTime = entry.closedPeer.lastSeenDate ? (parseDateTab(entry.closedPeer.lastSeenDate) || 0) : 0;
    if (!peerClosedTime || !latestLocalTabTime || peerClosedTime >= latestLocalTabTime) {
      closedByPeer = entry.closedPeer;
    }
  }

  const peerStatusEntry = entry.latestPeer || null;
  if (!claimedByOther && !peerStatusEntry && !closedByPeer) return null;
  return {
    claimedByOther,
    peerStatusEntry,
    closedByPeer,
    peers: entry.peers || []
  };
}

function normalizeOverlayNoteEntry(rawNote, fallbackActorName = 'Coordinator', fallbackActorUuid = '', fallbackTs = '') {
  if (!rawNote) return null;
  if (typeof rawNote === 'string') {
    const parsed = typeof parseUniformNoteLine === 'function' ? parseUniformNoteLine(rawNote) : null;
    const core = parsed ? parsed.coreText : rawNote.trim();
    if (!core) return null;
    const ts = fallbackTs || new Date().toISOString();
    const formattedStamp = (parsed && parsed.canonicalStamp) ||
      (typeof formatUniformTimestamp === 'function' ? formatUniformTimestamp(ts) : getTodayFormatted());
    return {
      noteId: `legacy_${core.toLowerCase().replace(/[^a-z0-9]+/g, '_').slice(0, 40)}`,
      timestamp: ts,
      formattedStamp,
      authorUuid: fallbackActorUuid || '',
      authorName: fallbackActorName || 'Coordinator',
      text: core
    };
  }
  const text = String(rawNote.text || '').trim();
  if (!text) return null;
  const ts = String(rawNote.timestamp || fallbackTs || '').trim();
  const formattedStamp = String(rawNote.formattedStamp || '').trim() ||
    (typeof formatUniformTimestamp === 'function' && ts ? formatUniformTimestamp(ts) : (typeof formatUniformTimestamp === 'function' ? formatUniformTimestamp(new Date()) : getTodayFormatted()));
  const noteId = String(rawNote.noteId || '').trim() ||
    `note_${text.toLowerCase().replace(/[^a-z0-9]+/g, '_').slice(0, 32)}_${formattedStamp.replace(/[^0-9]/g, '')}`;
  return {
    noteId,
    timestamp: ts,
    formattedStamp,
    authorUuid: String(rawNote.authorUuid || fallbackActorUuid || '').trim().toLowerCase(),
    authorName: String(rawNote.authorName || fallbackActorName || 'Coordinator').trim() || 'Coordinator',
    text
  };
}

function formatOverlayNoteAsTrackerLine(noteObj) {
  if (!noteObj || !noteObj.text) return '';
  const stamp = noteObj.formattedStamp || (typeof formatUniformTimestamp === 'function' ? formatUniformTimestamp(noteObj.timestamp || Date.now()) : getTodayFormatted());
  const cleanText = String(noteObj.text || '').trim();
  const author = String(noteObj.authorName || '').trim();
  if (!author || cleanText.startsWith(`(${author})`)) {
    return `[${stamp}] ${cleanText}`;
  }
  return `[${stamp}] (${author}) ${cleanText}`;
}

function stripOptionalAuthorPrefix(normCoreText) {
  return String(normCoreText || '').replace(/^\([^)]{1,60}\)\s+/, '').trim();
}

async function resolveLedgerDirHandle() {
  const candidates = [teamRootDirHandle, parentDirHandle].filter(Boolean);
  for (const dir of candidates) {
    try {
      return await dir.getDirectoryHandle('_Ledger', { create: false });
    } catch (_) { /* try next */ }
  }
  return null;
}

async function readLedgerOverlaysFromTeamRoot(queueItems = null) {
  const mergedByUuid = new Map();
  const activeLedgerId = getEffectiveActiveLedgerId();

  const ingestOverlayDoc = (tid, ov, actorUuid = '', actorName = '', docUpdatedAt = '') => {
    const cleanTid = String(tid || '').trim().toLowerCase();
    if (!cleanTid || !ov || typeof ov !== 'object') return;
    let bucket = mergedByUuid.get(cleanTid);
    if (!bucket) {
      bucket = {
        trackingUuid: cleanTid,
        tags: new Set(),
        flagActors: [],
        statusActors: [],
        notesMap: new Map(),
        updatedAt: ''
      };
      mergedByUuid.set(cleanTid, bucket);
    }

    (Array.isArray(ov.tags) ? ov.tags : []).forEach(t => {
      const cleanT = String(t || '').trim();
      if (cleanT) bucket.tags.add(cleanT);
    });

    if (ov.flagged !== undefined || ov.flagUpdatedAt) {
      bucket.flagActors.push({
        flagged: Boolean(ov.flagged),
        flagUpdatedAt: String(ov.flagUpdatedAt || ''),
        flaggedBy: String(ov.flaggedBy || actorName || '')
      });
    }

    if (ov.statusOverride || ov.statusUpdatedAt) {
      bucket.statusActors.push({
        statusOverride: String(ov.statusOverride || '').trim(),
        statusBase: String(ov.statusBase || '').trim(),
        statusUpdatedAt: String(ov.statusUpdatedAt || ''),
        statusUpdatedBy: String(ov.statusUpdatedBy || actorName || '')
      });
    }

    const rawNotesArr = Array.isArray(ov.ledgerNotes) ? ov.ledgerNotes : [];
    rawNotesArr.forEach(n => {
      const norm = normalizeOverlayNoteEntry(n, actorName || 'Coordinator', actorUuid, ov.noteUpdatedAt || ov.updatedAt || docUpdatedAt);
      if (norm && !bucket.notesMap.has(norm.noteId)) {
        bucket.notesMap.set(norm.noteId, norm);
      }
    });
    if (rawNotesArr.length === 0 && ov.ledgerNote && String(ov.ledgerNote).trim()) {
      String(ov.ledgerNote).split(/\r?\n/).forEach(line => {
        const norm = normalizeOverlayNoteEntry(line, actorName || 'Coordinator', actorUuid, ov.noteUpdatedAt || ov.updatedAt || docUpdatedAt);
        if (norm && !bucket.notesMap.has(norm.noteId)) {
          bucket.notesMap.set(norm.noteId, norm);
        }
      });
    }

    const upd = String(ov.updatedAt || docUpdatedAt || '');
    if (upd && (!bucket.updatedAt || Date.parse(upd) > Date.parse(bucket.updatedAt))) {
      bucket.updatedAt = upd;
    }
  };

  // 1. Direct _Ledger/overlays_*.json files (most immediate source of truth)
  const ledgerDir = await resolveLedgerDirHandle();
  if (ledgerDir) {
    try {
      for await (const entry of ledgerDir.values()) {
        if (entry.kind !== 'file' || !/^overlays_.*\.json$/i.test(entry.name)) continue;
        try {
          const parsed = JSON.parse(await (await entry.getFile()).text());
          if (!parsed || parsed.schemaVersion !== 'ledgerui.overlay.v1') continue;
          const ovLedger = String(parsed.ledgerId || '').trim().toLowerCase();
          if (activeLedgerId && ovLedger && ovLedger !== activeLedgerId) continue;
          const actorUuid = String(parsed.actorUuid || '').trim().toLowerCase();
          const actorName = String(parsed.actorName || 'Coordinator').trim();
          const docUpd = String(parsed.updatedAt || '');
          const overlaysObj = parsed.overlays && typeof parsed.overlays === 'object' ? parsed.overlays : {};
          Object.entries(overlaysObj).forEach(([tid, ov]) => {
            ingestOverlayDoc(tid, ov, actorUuid, actorName, docUpd);
          });
        } catch (_) { /* skip malformed overlay file */ }
      }
    } catch (_) { /* ignore unreadable _Ledger */ }
  }

  // 2. Fallback / supplement from consolidated _SharedQueue/shared-queue.json items[].overlay
  const qList = Array.isArray(queueItems) ? queueItems : sharedQueueModalEntries;
  (qList || []).forEach(item => {
    if (item && item.trackingUuid && item.overlay && typeof item.overlay === 'object') {
      ingestOverlayDoc(
        item.trackingUuid,
        item.overlay,
        '',
        item.overlay.flaggedBy || item.overlay.statusUpdatedBy || 'Coordinator',
        item.overlay.updatedAt || item.updatedAt || ''
      );
    }
  });

  const outMap = new Map();
  mergedByUuid.forEach((bucket, tid) => {
    bucket.flagActors.sort((a, b) => (Date.parse(b.flagUpdatedAt || '') || 0) - (Date.parse(a.flagUpdatedAt || '') || 0));
    const topFlag = bucket.flagActors[0] || null;
    bucket.statusActors.sort((a, b) => (Date.parse(b.statusUpdatedAt || '') || 0) - (Date.parse(a.statusUpdatedAt || '') || 0));
    const topStatus = bucket.statusActors[0] || null;

    const ledgerNotes = Array.from(bucket.notesMap.values()).sort((a, b) => {
      const tA = Date.parse(a.timestamp || '') || 0;
      const tB = Date.parse(b.timestamp || '') || 0;
      return tA - tB;
    });
    const noteUpdatedAt = ledgerNotes.reduce((latest, n) => {
      return (!latest || (Date.parse(n.timestamp || '') || 0) > (Date.parse(latest) || 0)) ? n.timestamp : latest;
    }, '');

    outMap.set(tid, {
      trackingUuid: tid,
      tags: Array.from(bucket.tags),
      flagged: topFlag ? Boolean(topFlag.flagged) : false,
      flagUpdatedAt: topFlag ? topFlag.flagUpdatedAt : '',
      flaggedBy: topFlag ? topFlag.flaggedBy : '',
      statusOverride: topStatus ? topStatus.statusOverride : '',
      statusBase: topStatus ? topStatus.statusBase : '',
      statusUpdatedAt: topStatus ? topStatus.statusUpdatedAt : '',
      statusUpdatedBy: topStatus ? topStatus.statusUpdatedBy : '',
      ledgerNotes,
      ledgerNote: ledgerNotes.map(formatOverlayNoteAsTrackerLine).filter(Boolean).join('\n'),
      noteUpdatedAt,
      updatedAt: bucket.updatedAt
    });
  });
  return outMap;
}

async function syncLedgerOverlaysAndBidirectionalNotes({ queueItems = null, applyWorkbookNotes = true } = {}) {
  if (overlayNoteSyncInFlight) return { updatedFlags: 0, mergedNotesCount: 0 };
  overlayNoteSyncInFlight = true;
  try {
    const incomingMap = await readLedgerOverlaysFromTeamRoot(queueItems);
    if (!ledgerOverlaysStore || typeof ledgerOverlaysStore !== 'object') {
      ledgerOverlaysStore = {};
    }

    let overlayCacheChanged = false;
    let updatedFlags = 0;

    incomingMap.forEach((ov, tid) => {
      const prevJson = JSON.stringify(ledgerOverlaysStore[tid] || null);
      const nextJson = JSON.stringify(ov);
      if (prevJson !== nextJson) {
        ledgerOverlaysStore[tid] = ov;
        overlayCacheChanged = true;
      }
      if (ov.flagUpdatedAt && typeof getRowFlagState === 'function' && typeof setRowFlagState === 'function') {
        const localFlag = getRowFlagState(tid);
        const ovMs = Date.parse(ov.flagUpdatedAt) || 0;
        const locMs = Date.parse(localFlag.flagUpdatedAt || '') || 0;
        if (ovMs > locMs && (Boolean(ov.flagged) !== Boolean(localFlag.flagged) || !localFlag.flagUpdatedAt)) {
          setRowFlagState(tid, Boolean(ov.flagged), {
            updatedAt: ov.flagUpdatedAt,
            flaggedBy: ov.flaggedBy || 'Coordinator',
            persist: true
          });
          updatedFlags++;
        }
      }
    });

    if (overlayCacheChanged && typeof saveLedgerOverlaysStore === 'function') {
      saveLedgerOverlaysStore();
    }

    let mergedNotesCount = 0;
    const wbOwner = (typeof workbook !== 'undefined' && workbook && typeof workingFileHandle !== 'undefined' && workingFileHandle && typeof resolveActiveWorkbookOwnerIdentity === 'function')
      ? resolveActiveWorkbookOwnerIdentity()
      : null;
    const canWriteWorkbookNotes = Boolean(
      applyWorkbookNotes &&
      typeof workbook !== 'undefined' && workbook &&
      typeof workingFileHandle !== 'undefined' && workingFileHandle &&
      !(typeof isLockedByOtherTab !== 'undefined' && isLockedByOtherTab) &&
      !(typeof pendingPrimarySaveState !== 'undefined' && pendingPrimarySaveState) &&
      (!wbOwner || !wbOwner.isForeignWorkbook) &&
      typeof allRows !== 'undefined' && Array.isArray(allRows) && allRows.length > 0
    );

    if (canWriteWorkbookNotes && incomingMap.size > 0) {
      const rowsByTid = new Map();
      allRows.forEach(r => {
        const tid = String(r.key || '').trim().toLowerCase();
        if (!tid) return;
        if (!rowsByTid.has(tid)) rowsByTid.set(tid, []);
        rowsByTid.get(tid).push(r);
      });

      const mutatedTabs = new Set();
      rowsByTid.forEach((entries, tid) => {
        const ov = incomingMap.get(tid);
        if (!ov || !Array.isArray(ov.ledgerNotes) || ov.ledgerNotes.length === 0) return;

        entries.sort((a, b) => {
          const d = parseDateTab(a.sheetName) - parseDateTab(b.sheetName);
          return d !== 0 ? d : (a.rowNumber || 0) - (b.rowNumber || 0);
        });
        const latestRow = entries[entries.length - 1];
        const ws = workbook.getWorksheet(latestRow.sheetName);
        if (!ws) return;
        const colMap = getWorksheetColumnMap(ws);
        if (!colMap.notesCol) return;

        // Gather normalized core text already present anywhere in this request's daily tabs
        const existingCores = new Set();
        entries.forEach(e => {
          String(e.notes || '').split(/\r?\n/).forEach(line => {
            const p = typeof parseUniformNoteLine === 'function' ? parseUniformNoteLine(line) : null;
            if (p && p.normCore) {
              existingCores.add(p.normCore);
              existingCores.add(stripOptionalAuthorPrefix(p.normCore));
            }
          });
        });

        const newFormattedLines = [];
        ov.ledgerNotes.forEach(n => {
          if (!n || !n.text) return;
          if (typeof isOverlayNoteSynced === 'function' && isOverlayNoteSynced(tid, n.noteId)) {
            return;
          }
          const normTxt = n.text.toLowerCase().replace(/\s+/g, ' ').trim();
          const formatted = formatOverlayNoteAsTrackerLine(n);
          const parsedFmt = typeof parseUniformNoteLine === 'function' ? parseUniformNoteLine(formatted) : null;
          const alreadyInNotes =
            existingCores.has(normTxt) ||
            existingCores.has(stripOptionalAuthorPrefix(normTxt)) ||
            (parsedFmt && (existingCores.has(parsedFmt.normCore) || existingCores.has(stripOptionalAuthorPrefix(parsedFmt.normCore))));

          if (alreadyInNotes) {
            if (typeof markOverlayNoteSynced === 'function') markOverlayNoteSynced(tid, n.noteId);
            return;
          }
          newFormattedLines.push({ noteId: n.noteId, line: formatted });
        });

        if (newFormattedLines.length === 0) return;

        const mergedNotes = typeof mergeNotesChronologically === 'function'
          ? mergeNotesChronologically([latestRow.notes || '', ...newFormattedLines.map(x => x.line)], latestRow.sheetName)
          : [latestRow.notes || '', ...newFormattedLines.map(x => x.line)].filter(Boolean).join('\n');

        const excelRow = ws.getRow(latestRow.rowNumber);
        const nextCustom = latestRow.customValues ? { ...latestRow.customValues } : null;
        if (nextCustom && colMap.notesCol) {
          nextCustom[`col_${colMap.notesCol}`] = mergedNotes;
        }
        writeItemToWorksheetRow(excelRow, latestRow.rowNumber, {
          ...latestRow,
          notes: mergedNotes,
          customValues: nextCustom
        }, colMap);

        latestRow.notes = mergedNotes;
        if (latestRow.customValues && colMap.notesCol) {
          latestRow.customValues[`col_${colMap.notesCol}`] = mergedNotes;
        }
        newFormattedLines.forEach(x => {
          if (typeof markOverlayNoteSynced === 'function') markOverlayNoteSynced(tid, x.noteId);
        });
        mergedNotesCount += newFormattedLines.length;
        mutatedTabs.add(latestRow.sheetName);
      });

      if (mergedNotesCount > 0) {
        const savedOk = await saveWorkbookToDisk({ silentLockAlert: true });
        if (savedOk) {
          // Refresh dock/details if they currently show one of the updated rows without disrupting new-request typing
          if (typeof dockEditingTarget !== 'undefined' && dockEditingTarget && typeof loadRowIntoBottomDock === 'function') {
            loadRowIntoBottomDock(dockEditingTarget.sheetName, dockEditingTarget.rowNumber, false, { expandIfCollapsed: false, recordAccess: false });
          }
          if (typeof ticketDetailsModal !== 'undefined' && ticketDetailsModal && ticketDetailsModal.classList.contains('open') && typeof activeTicketDetailsTarget !== 'undefined' && activeTicketDetailsTarget) {
            const refreshed = allRows.find(r => r.sheetName === activeTicketDetailsTarget.sheetName && r.rowNumber === activeTicketDetailsTarget.rowNumber) ||
              allRows.find(r => r.key === activeTicketDetailsTarget.key);
            if (refreshed && typeof renderTicketDetailsModal === 'function') {
              renderTicketDetailsModal(refreshed);
            }
          }
          showToast(`💬 Synced ${mergedNotesCount} coordinator note${mergedNotesCount === 1 ? '' : 's'} from LedgerUI.`, 'info');
        }
      }
    }

    const peerSyncRes = await readPeerRequestActivityFromTeamRoot(queueItems).catch(() => ({ changed: false }));

    if ((overlayCacheChanged || updatedFlags > 0 || mergedNotesCount > 0 || (peerSyncRes && peerSyncRes.changed)) && typeof renderList === 'function' && typeof workbook !== 'undefined' && workbook) {
      renderList();
      if (typeof syncDockFlagButtonUI === 'function') syncDockFlagButtonUI();
    }
    return { updatedFlags, mergedNotesCount, peerActivityChanged: Boolean(peerSyncRes && peerSyncRes.changed) };
  } finally {
    overlayNoteSyncInFlight = false;
  }
}

function renderSharedQueueFolderAndMismatchBanners() {
  const folderBar = document.getElementById('sharedQueueFolderBar');
  const mismatchBar = document.getElementById('sharedQueueLedgerMismatchBar');
  const ledgerBadge = document.getElementById('sharedQueueLedgerBadge');

  if (ledgerBadge) {
    const lid = getEffectiveActiveLedgerId();
    const lname = getEffectiveActiveLedgerName();
    ledgerBadge.textContent = lid ? `${lname || 'Ledger'} (${lid.slice(0, 8)}...)` : 'Folder Scope (No Ledger ID)';
  }

  if (folderBar) {
    const src = sharedQueueResolvedSourceInfo || {};
    if (teamRootDirHandle) {
      folderBar.className = 'sq-folder-bar sq-folder-synced';
      folderBar.innerHTML = `
        <span>📂 Synced with Team Root: <strong>${escapeHtml(teamRootDirHandle.name)}</strong><code>/_SharedQueue/</code></span>
        <button type="button" id="btnSqConnectTeamRoot" class="btn-dock-secondary btn-sm">Change Team Root...</button>
      `;
    } else if (cachedTeamRootDirHandle) {
      folderBar.className = 'sq-folder-bar sq-folder-warn';
      folderBar.innerHTML = `
        <span>🔒 Saved Team Root <strong>${escapeHtml(cachedTeamRootDirHandle.name)}</strong> needs 1-click reconnect for LedgerUI sync.</span>
        <button type="button" id="btnSqConnectTeamRoot" class="btn-primary btn-sm">⚡ Reconnect Team Root</button>
      `;
    } else if (src.sourceType === 'agent' || src.sourceType === 'supervisor') {
      folderBar.className = 'sq-folder-bar sq-folder-warn';
      folderBar.innerHTML = `
        <span>⚠️ Reading local <strong>${escapeHtml(src.folderName)}</strong><code>/_SharedQueue/</code>. Connect your shared Team Root folder to sync with <code>ledgerui.aarontrent.us</code>.</span>
        <button type="button" id="btnSqConnectTeamRoot" class="btn-primary btn-sm">🔗 Connect Team Root...</button>
      `;
    } else {
      folderBar.className = 'sq-folder-bar sq-folder-warn';
      folderBar.innerHTML = `
        <span>📂 No <code>_SharedQueue/</code> folder connected yet. Link your shared Team Root folder to see live LedgerUI tickets.</span>
        <button type="button" id="btnSqConnectTeamRoot" class="btn-primary btn-sm">🔗 Connect Team Root...</button>
      `;
    }
  }

  if (mismatchBar) {
    if (sharedQueueDiscoveredMismatchLedger && sharedQueueDiscoveredMismatchLedger.ledgerId) {
      const mId = sharedQueueDiscoveredMismatchLedger.ledgerId;
      mismatchBar.style.display = 'flex';
      mismatchBar.innerHTML = `
        <span>⚠️ Found <strong>${sharedQueueDiscoveredMismatchLedger.count}</strong> queue item(s) belonging to Ledger <code>${escapeHtml(mId.slice(0, 8))}...</code> while this profile is bound to <code>${escapeHtml(getEffectiveActiveLedgerId().slice(0, 8) || 'none')}...</code>.</span>
        <button type="button" id="btnSqAdoptLedger" class="btn-primary btn-sm" data-ledger-id="${escapeHtml(mId)}">🔗 Switch to Queue Ledger</button>
      `;
    } else {
      mismatchBar.style.display = 'none';
      mismatchBar.innerHTML = '';
    }
  }
}

function updateSharedQueueCountBadge(openCount) {
  if (typeof sharedQueueCountBadge === 'undefined' || !sharedQueueCountBadge) return;
  if (openCount > 0) {
    sharedQueueCountBadge.textContent = String(openCount);
    sharedQueueCountBadge.style.display = 'inline-flex';
  } else {
    sharedQueueCountBadge.style.display = 'none';
  }
}

async function refreshSharedQueueBadgeCount() {
  sharedQueueLastBackgroundRefreshMs = Date.now();
  await scanSharedQueueState();
}

function formatSharedQueueTimestamp(rawIso) {
  const ms = Date.parse(rawIso || '');
  if (!Number.isFinite(ms)) return '';
  return new Date(ms).toLocaleString([], { month: 'short', day: 'numeric', hour: 'numeric', minute: '2-digit' });
}

function buildSharedQueueAgentGroups(filterMode = 'open') {
  const groupsMap = new Map();
  const baseItems = sharedQueueModalEntries.filter((item) => {
    if (filterMode === 'mine') {
      const myUuid = (agentIdentity && agentIdentity.agentUuid ? agentIdentity.agentUuid : '').toLowerCase();
      return !item.isClosedQueueItem && item.winningClaim && item.winningClaim.agentUuid.toLowerCase() === myUuid;
    }
    if (filterMode === 'claimed_today') {
      return !item.isClosedQueueItem && item.winningClaim && item.winningClaimActiveToday;
    }
    if (filterMode === 'all') return true;
    return item.isAvailableToClaim || item.isOwnWorkbookEcho;
  });

  baseItems.forEach((item) => {
    const sa = item.sourceAgent || resolveQueueItemSourceAgent(item);
    if (!groupsMap.has(sa.agentKey)) {
      groupsMap.set(sa.agentKey, {
        agentKey: sa.agentKey,
        agentName: sa.agentName,
        firstName: sa.firstName,
        initials: sa.initials,
        hueIndex: sa.hueIndex,
        isUnassigned: sa.isUnassigned,
        isFromMyQueue: sa.isFromMyQueue,
        isSourceAgentActiveToday: sa.isSourceAgentActiveToday,
        lastSeenDate: sa.lastSeenDate,
        totalCount: 0,
        availableCount: 0
      });
    }
    const g = groupsMap.get(sa.agentKey);
    g.totalCount += 1;
    if (item.isAvailableToClaim) g.availableCount += 1;
    if (sa.isSourceAgentActiveToday) g.isSourceAgentActiveToday = true;
    if (!g.lastSeenDate && sa.lastSeenDate) g.lastSeenDate = sa.lastSeenDate;
  });

  const groups = Array.from(groupsMap.values());
  groups.sort((a, b) => {
    if (a.isFromMyQueue !== b.isFromMyQueue) return a.isFromMyQueue ? 1 : -1;
    if (a.isUnassigned !== b.isUnassigned) return a.isUnassigned ? -1 : 1;
    if (a.isSourceAgentActiveToday !== b.isSourceAgentActiveToday) return a.isSourceAgentActiveToday ? 1 : -1;
    if (b.availableCount !== a.availableCount) return b.availableCount - a.availableCount;
    return a.agentName.localeCompare(b.agentName);
  });
  return groups;
}

function renderSharedQueueAgentFilterControls(filterMode = 'open') {
  const agentSel = document.getElementById('sqAgentFilterSelect');
  const chipsBar = document.getElementById('sqAgentChipsBar');
  const groups = buildSharedQueueAgentGroups(filterMode);

  if (sharedQueueSelectedAgentKey !== 'all' && !groups.some(g => g.agentKey === sharedQueueSelectedAgentKey)) {
    sharedQueueSelectedAgentKey = 'all';
  }

  const allMatchingCount = groups.reduce((acc, g) => acc + (g.isFromMyQueue && filterMode === 'open' ? 0 : g.totalCount), 0);

  if (agentSel) {
    const optsHtml = [`<option value="all">Whose Queue: All Team Queues (${allMatchingCount})</option>`];
    groups.forEach((g) => {
      const statusDot = g.isUnassigned
        ? '📥 '
        : (g.isFromMyQueue ? '👤 ' : (g.isSourceAgentActiveToday ? '🟢 ' : '🟠 '));
      const suffix = g.isFromMyQueue
        ? `My Queue: ${g.agentName} (${g.totalCount})`
        : (g.isUnassigned
            ? `Unassigned Queue (${g.totalCount})`
            : `${g.agentName}'s Queue (${g.totalCount})`);
      optsHtml.push(`<option value="${escapeHtml(g.agentKey)}">${statusDot}${escapeHtml(suffix)}</option>`);
    });
    agentSel.innerHTML = optsHtml.join('');
    agentSel.value = sharedQueueSelectedAgentKey;
  }

  if (chipsBar) {
    if (groups.length === 0) {
      chipsBar.style.display = 'none';
      chipsBar.innerHTML = '';
      return;
    }
    chipsBar.style.display = 'flex';
    const chipsHtml = [
      `<button type="button" class="sq-agent-chip${sharedQueueSelectedAgentKey === 'all' ? ' active' : ''}" data-sq-agent-key="all">All Queues <span class="sq-chip-count">${allMatchingCount}</span></button>`
    ];
    groups.forEach((g) => {
      const isActive = sharedQueueSelectedAgentKey === g.agentKey;
      let dotHtml = '';
      if (g.isUnassigned) {
        dotHtml = '<span aria-hidden="true">📥</span>';
      } else if (g.isFromMyQueue) {
        dotHtml = '<span aria-hidden="true">👤</span>';
      } else {
        dotHtml = `<span class="sq-chip-dot ${g.isSourceAgentActiveToday ? 'active-dot' : 'inactive-dot'}" title="${g.isSourceAgentActiveToday ? 'Active Today' : 'Inactive Today'}"></span>`;
      }
      const chipLabel = g.isUnassigned
        ? 'Unassigned'
        : (g.isFromMyQueue ? `My Queue (${g.firstName})` : `${g.agentName}`);
      const chipTitle = g.isUnassigned
        ? 'Unassigned team queue items'
        : `${g.agentName}'s Queue — ${g.isSourceAgentActiveToday ? 'Active Today' : 'Inactive Today'}${g.lastSeenDate ? ` (Last seen ${g.lastSeenDate})` : ''}`;
      chipsHtml.push(
        `<button type="button" class="sq-agent-chip${isActive ? ' active' : ''}" data-sq-agent-key="${escapeHtml(g.agentKey)}" title="${escapeHtml(chipTitle)}">${dotHtml}<span>${escapeHtml(chipLabel)}</span><span class="sq-chip-count">${g.totalCount}</span></button>`
      );
    });
    chipsBar.innerHTML = chipsHtml.join('');
  }
}

function renderSharedQueueModalList() {
  renderSharedQueueFolderAndMismatchBanners();
  const container = document.getElementById('sharedQueueListContainer');
  const filterSel = document.getElementById('sqFilterSelect');
  const searchEl = document.getElementById('sqSearchInput');
  const statsEl = document.getElementById('sharedQueueStatsText');
  if (!container) return;

  const filterMode = filterSel ? filterSel.value : 'open';
  renderSharedQueueAgentFilterControls(filterMode);

  const q = searchEl ? searchEl.value.trim().toLowerCase() : '';
  const myUuid = (agentIdentity && agentIdentity.agentUuid ? agentIdentity.agentUuid : '').toLowerCase();

  const activeEntries = sharedQueueModalEntries.filter(i => !i.isClosedQueueItem && !i.isOwnWorkbookEcho);
  const availTotal = activeEntries.filter(i => i.isAvailableToClaim).length;
  const activeClaimedTotal = activeEntries.length - availTotal;
  if (statsEl) {
    statsEl.textContent = `${availTotal} available to pull • ${activeClaimedTotal} active today`;
  }

  const filtered = sharedQueueModalEntries.filter((item) => {
    const sa = item.sourceAgent || resolveQueueItemSourceAgent(item);
    if (sharedQueueSelectedAgentKey !== 'all' && sa.agentKey !== sharedQueueSelectedAgentKey) {
      return false;
    }

    const viewingMyOwnQueueExplicitly = sharedQueueSelectedAgentKey !== 'all' && sa.isFromMyQueue;
    if (filterMode === 'open') {
      if (viewingMyOwnQueueExplicitly) {
        if (item.isClosedQueueItem) return false;
      } else if (!item.isAvailableToClaim) {
        return false;
      }
    } else if (filterMode === 'mine') {
      if (item.isClosedQueueItem || !item.winningClaim || item.winningClaim.agentUuid.toLowerCase() !== myUuid) {
        return false;
      }
    } else if (filterMode === 'claimed_today') {
      if (item.isClosedQueueItem || !item.winningClaim || !item.winningClaimActiveToday) {
        return false;
      }
    }

    if (q) {
      const p = item.payload || {};
      const hay = [
        p.subject, p.ticketNumber, p.brokerName, p.masterNumber,
        p.bidderNumber, p.requestedAction, p.yardNumber, p.lotNumbers,
        p.notes, item.trackingUuid,
        sa.agentName,
        item.winningClaim ? item.winningClaim.agentName : '',
        item.overlay && item.overlay.ledgerNote ? item.overlay.ledgerNote : '',
        item.overlay && Array.isArray(item.overlay.tags) ? item.overlay.tags.join(' ') : ''
      ].join(' ').toLowerCase();
      if (!hay.includes(q)) return false;
    }
    return true;
  });

  if (filtered.length === 0) {
    container.innerHTML = `<div class="empty-table-cell">No shared queue tickets match the current filter.</div>`;
    return;
  }

  container.innerHTML = filtered.map((item) => {
    const p = item.payload || {};
    const sa = item.sourceAgent || resolveQueueItemSourceAgent(item);
    const claim = item.winningClaim;
    const isMine = Boolean(claim && myUuid && claim.agentUuid.toLowerCase() === myUuid);
    const prio = item.priority || 'Normal';
    const prioClass = prio === 'Urgent' ? 'badge-overdue' : (prio === 'High' ? 'badge-pending' : 'badge-progress');

    let claimBadge = '<span class="badge badge-new">Open</span>';
    let actionBtn = '';

    if (item.isClosedQueueItem) {
      claimBadge = `<span class="badge badge-complete">${escapeHtml(item.queueStatus || 'Closed')}</span>`;
    } else if (item.isOwnWorkbookEcho) {
      if (item.activeWbOwnerName) {
        claimBadge = `<span class="badge badge-complete">In ${escapeHtml(item.activeWbOwnerName)}'s Workbook</span>`;
        actionBtn = '<span class="sq-in-tracker-pill">✓ Active in Open Workbook</span>';
      } else {
        claimBadge = '<span class="badge badge-complete">In Your Tracker</span>';
        actionBtn = '<span class="sq-in-tracker-pill">✓ Active in Your Workbook</span>';
      }
    } else if (!claim) {
      if (sa.isUnassigned) {
        actionBtn = `<button type="button" class="btn-primary btn-sm sq-claim-btn" data-sq-claim="${escapeHtml(item.trackingUuid)}">⚡ Claim to Active Tab</button>`;
      } else if (sa.isFromMyQueue) {
        actionBtn = `<button type="button" class="btn-primary btn-sm sq-claim-btn" data-sq-claim="${escapeHtml(item.trackingUuid)}">⚡ Re-Pull to Active Tab</button>`;
      } else if (!sa.isSourceAgentActiveToday) {
        actionBtn = `<button type="button" class="btn-primary btn-sm sq-claim-btn" data-sq-claim="${escapeHtml(item.trackingUuid)}">⚡ Pull from ${escapeHtml(sa.firstName)}'s Queue</button>`;
      } else {
        actionBtn = `<button type="button" class="btn-dock-secondary btn-sm sq-claim-btn" data-sq-claim="${escapeHtml(item.trackingUuid)}" title="${escapeHtml(sa.agentName)} is active today — confirm before pulling from their queue">⚡ Pull from ${escapeHtml(sa.firstName)} (Active)</button>`;
      }
    } else if (isMine) {
      claimBadge = '<span class="badge badge-complete">Claimed by You</span>';
      actionBtn = `<button type="button" class="btn-dock-secondary btn-sm sq-release-btn" data-sq-release="${escapeHtml(item.trackingUuid)}">↩️ Release Claim</button>`;
    } else if (!item.winningClaimActiveToday) {
      const claimDateLbl = formatSharedQueueTimestamp(claim.claimedAt) || 'prior day';
      claimBadge = `<span class="badge badge-pending" title="Claimed ${escapeHtml(claimDateLbl)} — owner not active today">Claimed by ${escapeHtml(claim.agentName || claim.agentUuid.slice(0, 8))} (Inactive Today)</span>`;
      const pullName = sa.isUnassigned ? (claim.agentName || 'Teammate').split(/\s+/)[0] : sa.firstName;
      actionBtn = `<button type="button" class="btn-primary btn-sm sq-claim-btn" data-sq-claim="${escapeHtml(item.trackingUuid)}">⚡ Pull from ${escapeHtml(pullName)}'s Queue</button>`;
    } else {
      const claimerFirst = (claim.agentName || claim.agentUuid.slice(0, 8)).split(/\s+/)[0];
      claimBadge = `<span class="badge badge-waiting">Claimed Today by ${escapeHtml(claim.agentName || claim.agentUuid.slice(0, 8))}</span>`;
      actionBtn = `<button type="button" class="btn-dock-secondary btn-sm sq-claim-btn sq-takeover-btn" data-sq-claim="${escapeHtml(item.trackingUuid)}" data-sq-takeover="true" title="Take over this ticket from ${escapeHtml(claim.agentName || claim.agentUuid)}">⚡ Pull Anyway (from ${escapeHtml(claimerFirst)})</button>`;
    }

    const queueTitleHtml = sa.isUnassigned
      ? `<strong>Unassigned Team Queue</strong>`
      : (sa.isFromMyQueue
          ? `<strong>Your Queue</strong> <span class="sq-agent-subname">(${escapeHtml(sa.agentName)})</span>`
          : `<strong>${escapeHtml(sa.agentName)}'s Queue</strong>`);

    const ownerStateBadge = sa.isUnassigned
      ? `<span class="badge badge-new">Team Pool</span>`
      : (sa.isSourceAgentActiveToday
          ? `<span class="badge badge-complete">Active Today</span>`
          : `<span class="badge badge-pending">Inactive Today</span>`);

    const carryBadge = sa.carryCount > 1
      ? `<span class="badge ${sa.isOverdue ? 'badge-overdue' : 'badge-progress'}">Carry ${sa.carryCount}d${sa.isOverdue ? ' • Overdue' : ''}</span>`
      : (sa.isOverdue ? '<span class="badge badge-overdue">Overdue</span>' : '');

    const lastSeenPill = sa.lastSeenDate
      ? `<span class="sq-agent-lastseen">Last tab: <strong>${escapeHtml(sa.lastSeenDate)}</strong></span>`
      : '';

    const metaParts = [
      p.ticketNumber ? `Ticket: <strong>${escapeHtml(p.ticketNumber)}</strong>` : '',
      p.brokerName ? `Broker: <strong>${escapeHtml(p.brokerName)}</strong>` : '',
      p.masterNumber ? `Master: <strong>${escapeHtml(p.masterNumber)}</strong>` : '',
      p.bidderNumber ? `Bidder: <strong>${escapeHtml(p.bidderNumber)}</strong>` : '',
      p.requestedAction ? `Action: <strong>${escapeHtml(p.requestedAction)}</strong>` : '',
      p.yardNumber ? `Yard: <strong>${escapeHtml(p.yardNumber)}</strong>` : '',
      p.lotNumbers ? `Lot(s): <strong>${escapeHtml(p.lotNumbers)}</strong>` : '',
      sa.workbookFileName ? `Workbook: <code>${escapeHtml(sa.workbookFileName)}</code>` : ''
    ].filter(Boolean).join(' &bull; ');

    const ov = item.overlay && typeof item.overlay === 'object' ? item.overlay : null;
    const ovTags = ov && Array.isArray(ov.tags) ? ov.tags.filter(Boolean) : [];
    const hasOverlay = Boolean(ov && (ov.flagged || ovTags.length > 0 || (ov.ledgerNote && ov.ledgerNote.trim())));
    const overlayHtml = hasOverlay
      ? `
        <div class="sq-overlay-row">
          ${ov.flagged ? '<span class="badge badge-overdue">🚩 Flagged</span>' : ''}
          ${ovTags.map(t => `<span class="badge badge-progress">${escapeHtml(t)}</span>`).join('')}
          ${ov.ledgerNote && ov.ledgerNote.trim() ? `<span class="sq-overlay-note">📌 <strong>Coordinator:</strong> ${escapeHtml(ov.ledgerNote.trim())}</span>` : ''}
        </div>
      `
      : '';

    const createdStr = formatSharedQueueTimestamp(item.createdAt);

    return `
      <div class="sq-item-card${item.isClosedQueueItem ? ' sq-item-closed' : ''}${sa.isUnassigned ? ' sq-card-unassigned' : ''}">
        <div class="sq-card-agent-banner sq-hue-${sa.hueIndex}${sa.isUnassigned ? ' is-unassigned' : ''}${sa.isSourceAgentActiveToday ? ' is-active-today' : ' is-inactive-today'}">
          <div class="sq-card-agent-left">
            <span class="sq-agent-avatar sq-hue-${sa.hueIndex}" aria-hidden="true">${escapeHtml(sa.initials)}</span>
            <div class="sq-agent-banner-text">
              <div class="sq-agent-queue-title">${queueTitleHtml} ${ownerStateBadge} ${carryBadge}</div>
              ${lastSeenPill ? `<div class="sq-agent-queue-meta">${lastSeenPill}</div>` : ''}
            </div>
          </div>
          <div class="sq-item-actions">${actionBtn}</div>
        </div>
        <div class="sq-item-top">
          <div class="sq-item-title-row">
            <span class="badge ${prioClass}">${escapeHtml(prio)}</span>
            ${claimBadge}
            <strong class="sq-item-subject">${escapeHtml(p.subject || '(No Subject)')}</strong>
          </div>
        </div>
        ${overlayHtml}
        ${metaParts ? `<div class="sq-item-meta">${metaParts}</div>` : ''}
        ${p.notes ? `<div class="sq-item-notes">${escapeHtml(p.notes)}</div>` : ''}
        <div class="sq-item-footer">
          <span>ID: <code>${escapeHtml(item.trackingUuid.slice(0, 8))}...</code></span>
          <span>Source: ${escapeHtml((item.createdBy && item.createdBy.actorName) || sa.agentName)} (${escapeHtml((item.createdBy && item.createdBy.sourceApp) || 'TrackerUI')})${createdStr ? ` • ${escapeHtml(createdStr)}` : ''}</span>
        </div>
      </div>
    `;
  }).join('');
}

async function openSharedQueueModal() {
  closeToolsMenu();
  const modal = document.getElementById('sharedQueueModal');
  if (!modal) return;
  modal.classList.add('open');
  renderSharedQueueFolderAndMismatchBanners();
  const container = document.getElementById('sharedQueueListContainer');
  if (container) {
    container.innerHTML = `<div class="empty-table-cell">Scanning _SharedQueue/...</div>`;
  }
  await scanSharedQueueState();
  renderSharedQueueModalList();
}

async function claimSharedQueueItemToActiveTab(trackingUuid, { takeover = false } = {}) {
  if (!workbook || !workingFileHandle) {
    return showModalAlert({
      title: 'Open a Workbook First',
      message: 'Please select an active monthly workbook and daily tab before claiming a queue ticket.'
    });
  }
  const targetSheetName = sheetSelect && sheetSelect.value && DATE_TAB_REGEX.test(sheetSelect.value)
    ? sheetSelect.value
    : (dateSheets[0] || '');
  if (!targetSheetName) {
    return showModalAlert({
      title: 'No Daily Tab Available',
      message: 'Create or select an MM-DD-YYYY daily tab first before claiming a ticket.'
    });
  }

  const item = sharedQueueModalEntries.find(i => i.trackingUuid === trackingUuid);
  if (!item) return;

  const myUuid = (agentIdentity && UUID_REGEX.test(agentIdentity.agentUuid || ''))
    ? agentIdentity.agentUuid.toLowerCase()
    : generateTrackingGuid();
  const myName = (agentIdentity && agentIdentity.agentName) || 'Agent';
  const wbOwner = (typeof resolveActiveWorkbookOwnerIdentity === 'function')
    ? resolveActiveWorkbookOwnerIdentity()
    : { agentUuid: myUuid, agentName: myName, isForeignWorkbook: false };

  let claimActorUuid = myUuid;
  let claimActorName = myName;
  if (wbOwner.isForeignWorkbook && wbOwner.agentName) {
    const okForeignImport = await showModalConfirm({
      title: `👤 Viewing ${wbOwner.agentName}'s Workbook`,
      badge: workingFileHandle.name,
      message:
        `You are signed in as ${myName}, but "${workingFileHandle.name}" belongs to ${wbOwner.agentName}.\n\n` +
        `Import this ticket into ${wbOwner.agentName}'s "${targetSheetName}" tab (attributed to ${wbOwner.agentName}), or cancel so you can switch to your own workbook first?`,
      confirmText: `Import for ${wbOwner.agentName}`,
      cancelText: 'Cancel'
    });
    if (!okForeignImport) return;
    claimActorUuid = wbOwner.agentUuid || myUuid;
    claimActorName = wbOwner.agentName;
  }

  if (takeover && item.winningClaim) {
    const ownerName = item.winningClaim.agentName || item.winningClaim.agentUuid.slice(0, 8);
    const okTakeover = await showModalConfirm({
      title: '⚡ Take Over Active Ticket?',
      badge: ownerName,
      message:
        `"${(item.payload && item.payload.subject) || trackingUuid.slice(0, 8)}" was claimed today by ${ownerName}.\n\n` +
        `Claiming anyway will transfer active ownership to ${claimActorName} and import the ticket into "${targetSheetName}".`,
      confirmText: '⚡ Claim Anyway'
    });
    if (!okTakeover) return;
  } else if (
    !takeover &&
    !item.winningClaim &&
    item.sourceAgent &&
    !item.sourceAgent.isUnassigned &&
    !item.sourceAgent.isFromMyQueue &&
    item.sourceAgent.isSourceAgentActiveToday
  ) {
    const srcName = item.sourceAgent.agentName;
    const okPullActive = await showModalConfirm({
      title: `⚡ Pull from ${srcName}'s Active Queue?`,
      badge: 'Active Today',
      message:
        `"${(item.payload && item.payload.subject) || trackingUuid.slice(0, 8)}" is from ${srcName}'s queue, and ${srcName} is active today.\n\n` +
        `Pull this ticket into your "${targetSheetName}" tab anyway?`,
      confirmText: `⚡ Pull from ${item.sourceAgent.firstName}`,
      cancelText: 'Cancel'
    });
    if (!okPullActive) return;
  }

  const sqDir = await resolveSharedQueueDirHandle({ create: true, allowPromptCachedTeamRoot: true });
  if (!sqDir) {
    return showModalAlert({
      title: 'Team Root Folder Required',
      message: 'Please connect your Team Root folder first so your claim receipt writes to the shared _SharedQueue/ directory.'
    });
  }
  const claimsDir = await sqDir.getDirectoryHandle('claims', { create: true });

  // Live pre-claim scan of _SharedQueue/claims/ to prevent collisions during the 3-minute LedgerUI sync window
  const activeLedgerForClaim = getEffectiveActiveLedgerId() || item.ledgerId || '';
  const liveClaimsForTicket = [];
  try {
    for await (const entry of claimsDir.values()) {
      if (entry.kind !== 'file' || !entry.name.toLowerCase().endsWith('.json')) continue;
      if (!entry.name.toLowerCase().startsWith(trackingUuid)) continue;
      try {
        const parsedClaim = JSON.parse(await (await entry.getFile()).text());
        if (!parsedClaim || parsedClaim.schemaVersion !== 'trackerui.queue.claim.v1') continue;
        const cTid = String(parsedClaim.trackingUuid || '').trim().toLowerCase();
        if (cTid !== trackingUuid) continue;
        const cLid = String(parsedClaim.ledgerId || '').trim().toLowerCase();
        if (activeLedgerForClaim && cLid && cLid !== activeLedgerForClaim) continue;
        liveClaimsForTicket.push({ ...parsedClaim, trackingUuid: cTid });
      } catch (_) { /* skip malformed claim */ }
    }
  } catch (_) { /* ignore unreadable claimsDir */ }

  let effectiveTakeover = Boolean(takeover);
  if (!effectiveTakeover && liveClaimsForTicket.length > 0) {
    const liveWinner = resolveWinningClaimForQueueItem(liveClaimsForTicket, item);
    if (
      liveWinner &&
      String(liveWinner.agentUuid || '').toLowerCase() !== claimActorUuid &&
      isClaimOwnerActiveToday(liveWinner, item)
    ) {
      await scanSharedQueueState();
      renderSharedQueueModalList();
      const liveWinnerName = liveWinner.agentName || liveWinner.agentUuid.slice(0, 8);
      const liveWhen = formatSharedQueueTimestamp(liveWinner.claimedAt) || 'moments ago';
      const takeOverLive = await showModalConfirm({
        title: '⚠️ Ticket Already Claimed Just Now',
        badge: liveWinnerName,
        message:
          `${liveWinnerName} claimed "${(item.payload && item.payload.subject) || trackingUuid.slice(0, 8)}" (${liveWhen}) before the last LedgerUI sync.\n\n` +
          `Leave it with ${liveWinnerName}, or take it over anyway?`,
        confirmText: '⚡ Claim Anyway (Take Over)',
        cancelText: 'Leave with Teammate'
      });
      if (!takeOverLive) return;
      effectiveTakeover = true;
    }
  }

  const nowIso = new Date().toISOString();

  const claimPayload = {
    schemaVersion: 'trackerui.queue.claim.v1',
    ledgerId: activeLedgerForClaim,
    trackingUuid,
    agentUuid: claimActorUuid,
    agentName: claimActorName,
    claimedAt: nowIso,
    claimState: 'claimed',
    takeover: effectiveTakeover,
    fromAgentName: (item.sourceAgent && !item.sourceAgent.isUnassigned) ? item.sourceAgent.agentName : '',
    targetWorkbook: workingFileHandle.name,
    targetSheet: targetSheetName,
    ownerActivity: {
      agentUuid: claimActorUuid,
      agentName: claimActorName,
      agentLatestSeenDate: targetSheetName,
      lastAccessedAt: nowIso
    }
  };

  const fh = await claimsDir.getFileHandle(`${trackingUuid}__${claimActorUuid}.json`, { create: true });
  const writable = await fh.createWritable();
  await writable.write(JSON.stringify(claimPayload, null, 2));
  await writable.close();

  // Re-verify winner across any concurrent claims; offer 1-click takeover on simultaneous same-day race
  await scanSharedQueueState();
  const refreshed = sharedQueueModalEntries.find(i => i.trackingUuid === trackingUuid);
  if (refreshed && refreshed.winningClaim && refreshed.winningClaim.agentUuid.toLowerCase() !== claimActorUuid) {
    renderSharedQueueModalList();
    if (!effectiveTakeover) {
      const winnerName = refreshed.winningClaim.agentName || refreshed.winningClaim.agentUuid.slice(0, 8);
      const forceClaim = await showModalConfirm({
        title: 'Ticket Claimed Simultaneously',
        badge: winnerName,
        message:
          `${winnerName} claimed this ticket slightly earlier.\n\n` +
          `Would you like to leave it with ${winnerName}, or take it over anyway?`,
        confirmText: '⚡ Claim Anyway (Take Over)',
        cancelText: 'Leave with Teammate'
      });
      if (forceClaim) {
        return await claimSharedQueueItemToActiveTab(trackingUuid, { takeover: true });
      }
    }
    return;
  }

  await loadWorkbookFromDisk(targetSheetName, { skipStagedRecoveryCheck: true });
  const ws = workbook.getWorksheet(targetSheetName);
  if (!ws) return;
  const colMap = getWorksheetColumnMap(ws);
  ws.getColumn(colMap.trackingCol).hidden = true;

  const p = item.payload || {};
  const inProgressLabel = typeof resolveInProgressStatusLabel === 'function'
    ? resolveInProgressStatusLabel()
    : 'In Progress';

  const priorNotesList = allRows
    .filter(r => r.key && r.key.toLowerCase() === trackingUuid && r.notes && r.notes.trim())
    .map(r => r.notes.trim());
  const incomingNote = String(p.notes || '').trim();
  const overlayNotesLines = [];
  if (item.overlay && Array.isArray(item.overlay.ledgerNotes) && item.overlay.ledgerNotes.length > 0) {
    item.overlay.ledgerNotes.forEach(n => {
      const formatted = formatOverlayNoteAsTrackerLine(n);
      if (formatted) overlayNotesLines.push(formatted);
    });
  } else if (item.overlay && item.overlay.ledgerNote && String(item.overlay.ledgerNote).trim()) {
    overlayNotesLines.push(String(item.overlay.ledgerNote).trim());
  }
  const claimTsPrefix = typeof formatCurrentTimestampPrefix === 'function'
    ? formatCurrentTimestampPrefix()
    : `[${getTodayFormatted()} ${new Date().toLocaleTimeString([], { hour: 'numeric', minute: '2-digit' })}]`;
  const claimSourceLabel = (item.sourceAgent && !item.sourceAgent.isUnassigned && item.sourceAgent.agentName)
    ? `from ${item.sourceAgent.agentName}`
    : 'from Shared Queue';
  const claimAuditLine = `${claimTsPrefix} Claimed ${claimSourceLabel} by ${claimActorName}`;
  const mergedQueueNotes = typeof mergeNotesChronologically === 'function'
    ? mergeNotesChronologically([...priorNotesList, incomingNote, ...overlayNotesLines, claimAuditLine].filter(Boolean), targetSheetName)
    : [priorNotesList[priorNotesList.length - 1], incomingNote, ...overlayNotesLines, claimAuditLine].filter(Boolean).join('\n');

  const existingRowMatch = allRows.find(
    r => r.sheetName === targetSheetName && r.key && r.key.toLowerCase() === trackingUuid
  );

  if (existingRowMatch) {
    const excelRow = ws.getRow(existingRowMatch.rowNumber);
    writeItemToWorksheetRow(excelRow, existingRowMatch.rowNumber, {
      subject: existingRowMatch.subject || p.subject || '',
      ticket: (existingRowMatch.ticket || p.ticketNumber || '').toUpperCase(),
      broker: existingRowMatch.broker || p.brokerName || '',
      master: (existingRowMatch.master || p.masterNumber || '').toUpperCase(),
      bidder: (existingRowMatch.bidder || p.bidderNumber || '').toUpperCase(),
      action: existingRowMatch.action || p.requestedAction || '',
      yard: (existingRowMatch.yard || p.yardNumber || '').toUpperCase(),
      lots: existingRowMatch.lots || p.lotNumbers || '',
      notes: mergedQueueNotes || existingRowMatch.notes || '',
      status: (existingRowMatch.status && !isCompletedStatus(existingRowMatch.status) && existingRowMatch.status.toLowerCase() !== 'new')
        ? existingRowMatch.status
        : (p.status && p.status.toLowerCase() !== 'new' ? p.status : inProgressLabel),
      key: trackingUuid,
      customValues: { ...(p.customValues || {}), ...(existingRowMatch.customValues || {}) }
    }, colMap);
  } else {
    const nextRowNum = getNextEmptyRow(ws);
    const excelRow = ws.getRow(nextRowNum);
    writeItemToWorksheetRow(excelRow, nextRowNum, {
      subject: p.subject || '',
      ticket: (p.ticketNumber || '').toUpperCase(),
      broker: p.brokerName || '',
      master: (p.masterNumber || '').toUpperCase(),
      bidder: (p.bidderNumber || '').toUpperCase(),
      action: p.requestedAction || '',
      yard: (p.yardNumber || '').toUpperCase(),
      lots: p.lotNumbers || '',
      notes: mergedQueueNotes || incomingNote,
      status: p.status && p.status.toLowerCase() !== 'new' ? p.status : inProgressLabel,
      key: trackingUuid,
      customValues: p.customValues || null
    }, colMap);
  }

  if (typeof recordRowLastAccessed === 'function') {
    recordRowLastAccessed(trackingUuid);
  }

  const saveResult = await saveWorkbookToDisk();
  if (saveResult) {
    await loadWorkbookFromDisk(targetSheetName, {
      skipStagedRecoveryCheck: true,
      preserveStatus: saveResult === 'mirror-locked'
    });
  }
  await scanSharedQueueState();
  renderSharedQueueModalList();
  showToast(`⚡ Claimed "${p.subject || trackingUuid.slice(0, 8)}" into ${targetSheetName}!`, 'success');
}

async function releaseSharedQueueItemClaim(trackingUuid) {
  const sqDir = await resolveSharedQueueDirHandle({ create: false, allowPromptCachedTeamRoot: true });
  if (!sqDir) return;
  try {
    const claimsDir = await sqDir.getDirectoryHandle('claims', { create: false });
    const myUuid = (agentIdentity && agentIdentity.agentUuid ? agentIdentity.agentUuid : '').toLowerCase();
    const fh = await claimsDir.getFileHandle(`${trackingUuid}__${myUuid}.json`, { create: true });
    const releasePayload = {
      schemaVersion: 'trackerui.queue.claim.v1',
      ledgerId: getEffectiveActiveLedgerId(),
      trackingUuid,
      agentUuid: myUuid,
      agentName: (agentIdentity && agentIdentity.agentName) || 'Agent',
      claimedAt: new Date().toISOString(),
      claimState: 'released'
    };
    const writable = await fh.createWritable();
    await writable.write(JSON.stringify(releasePayload, null, 2));
    await writable.close();
    await scanSharedQueueState();
    renderSharedQueueModalList();
    showToast('Returned ticket back to the Open Shared Queue.', 'info');
  } catch (err) {
    showToast('Could not release claim: ' + err.message, 'danger');
  }
}

async function publishExistingRequestToSharedQueue(seedItem) {
  if (!seedItem || !seedItem.key) return false;
  const sqDir = await resolveSharedQueueDirHandle({ create: true, allowPromptCachedTeamRoot: true });
  if (!sqDir) {
    await showModalAlert({
      title: 'Team Root Folder Required',
      message: 'Please connect your Team Root or Agent folder before sending a request to _SharedQueue/.'
    });
    return false;
  }

  const history = typeof findTicketHistoryEntries === 'function' ? findTicketHistoryEntries(seedItem) : [seedItem];
  const latest = history[history.length - 1] || seedItem;
  const trackingUuid = String(latest.key || seedItem.key).trim().toLowerCase();

  const promptRes = await showModalPrompt({
    title: '📤 Send Request to Shared Queue',
    badge: latest.ticket ? `Ticket #${latest.ticket}` : `${trackingUuid.slice(0, 8)}...`,
    message:
      `Publish "${latest.subject || 'Untitled Request'}" to _SharedQueue/ so teammates or LedgerUI can reassign or claim it.\n\n` +
      `Your immutable Tracking ID (${trackingUuid.slice(0, 8)}...) will be preserved across tabs.`,
    selectLabel: 'Queue Priority',
    selectOptions: [
      { value: 'Normal', label: 'Normal Priority' },
      { value: 'High', label: 'High Priority' },
      { value: 'Urgent', label: 'Urgent Priority' }
    ],
    defaultSelectValue: 'Normal',
    inputLabel: 'Optional Handoff Note (appended to queue copy)',
    defaultValue: '',
    placeholder: 'e.g., Out today — please follow up with yard',
    confirmText: '📤 Send to Shared Queue',
    allowEmpty: true
  });
  if (promptRes === null) return false;

  const handoffNote = String(typeof promptRes === 'object' ? promptRes.value : promptRes || '').trim();
  const priority = (typeof promptRes === 'object' && promptRes.selectValue) ? promptRes.selectValue : 'Normal';

  const allHistoryNotes = history
    .filter(h => h.notes && h.notes.trim())
    .map(h => h.notes.trim());
  if (handoffNote) {
    const stamped = typeof formatCurrentTimestampPrefix === 'function'
      ? `${formatCurrentTimestampPrefix()} [Handoff] ${handoffNote}`
      : `[Handoff] ${handoffNote}`;
    allHistoryNotes.push(stamped);
  }
  const mergedNotes = typeof mergeNotesChronologically === 'function'
    ? mergeNotesChronologically(allHistoryNotes)
    : allHistoryNotes.join('\n');

  const myUuid = (agentIdentity && UUID_REGEX.test(agentIdentity.agentUuid || ''))
    ? agentIdentity.agentUuid.toLowerCase()
    : generateTrackingGuid();
  const myName = (agentIdentity && agentIdentity.agentName) || 'Agent';
  const wbOwner = (typeof resolveActiveWorkbookOwnerIdentity === 'function')
    ? resolveActiveWorkbookOwnerIdentity()
    : { agentUuid: myUuid, agentName: myName, isForeignWorkbook: false };
  const ownerUuid = (wbOwner && wbOwner.agentUuid) || myUuid;
  const ownerName = (wbOwner && wbOwner.agentName) || myName;
  const nowIso = new Date().toISOString();
  const accessedMs = typeof getRowLastAccessedMs === 'function' ? getRowLastAccessedMs(trackingUuid) : 0;

  const itemPayload = {
    schemaVersion: 'trackerui.queue.item.v1',
    ledgerId: getEffectiveActiveLedgerId(),
    trackingUuid,
    createdAt: nowIso,
    createdBy: {
      actorUuid: myUuid,
      actorName: myName,
      sourceApp: 'TrackerUI'
    },
    priority,
    queueStatus: 'Open',
    ownerActivity: {
      agentUuid: ownerUuid,
      agentName: ownerName,
      workbookFileName: (typeof workingFileHandle !== 'undefined' && workingFileHandle) ? workingFileHandle.name : '',
      agentLatestSeenDate: latest.sheetName || '',
      lastAccessedAt: accessedMs > 0 ? new Date(accessedMs).toISOString() : nowIso
    },
    payload: {
      parentTrackingUuid: null,
      subject: latest.subject || '',
      ticketNumber: (latest.ticket || '').toUpperCase(),
      masterTicketNumber: '',
      subTicketNumbers: [],
      brokerName: latest.broker || '',
      masterNumber: (latest.master || '').toUpperCase(),
      bidderNumber: (latest.bidder || '').toUpperCase(),
      requestedAction: latest.action || '',
      yardNumber: (latest.yard || '').toUpperCase(),
      lotNumbers: latest.lots || '',
      notes: mergedNotes || latest.notes || '',
      status: latest.status || 'In Progress',
      customValues: latest.customValues || {}
    }
  };

  try {
    const itemsDir = await sqDir.getDirectoryHandle('items', { create: true });
    const fh = await itemsDir.getFileHandle(`${trackingUuid}.json`, { create: true });
    const writable = await fh.createWritable();
    await writable.write(JSON.stringify(itemPayload, null, 2));
    await writable.close();

    // Release any existing claim held by this agent so the ticket immediately shows as Open
    try {
      const claimsDir = await sqDir.getDirectoryHandle('claims', { create: false });
      const claimName = `${trackingUuid}__${myUuid}.json`;
      await claimsDir.getFileHandle(claimName, { create: false });
      const claimFh = await claimsDir.getFileHandle(claimName, { create: true });
      const claimWritable = await claimFh.createWritable();
      await claimWritable.write(JSON.stringify({
        schemaVersion: 'trackerui.queue.claim.v1',
        ledgerId: getEffectiveActiveLedgerId(),
        trackingUuid,
        agentUuid: myUuid,
        agentName: myName,
        claimedAt: nowIso,
        claimState: 'released'
      }, null, 2));
      await claimWritable.close();
    } catch (_) { /* no prior local claim */ }

    await scanSharedQueueState();
    if (document.getElementById('sharedQueueModal')?.classList.contains('open')) {
      renderSharedQueueModalList();
    }
    showToast(`📤 Sent "${latest.subject || trackingUuid.slice(0, 8)}" to _SharedQueue/.`, 'success');
    return true;
  } catch (err) {
    await showModalAlert({
      title: 'Could Not Send to Shared Queue',
      message: err.message,
      variant: 'danger'
    });
    return false;
  }
}

function wireSharedQueueModalEvents() {
  const modal = document.getElementById('sharedQueueModal');
  if (!modal) return;
  const closeBtn = document.getElementById('btnCloseSharedQueue');
  const refreshBtn = document.getElementById('btnRefreshSharedQueue');
  const togglePostBtn = document.getElementById('btnToggleSqPostForm');
  const cancelPostBtn = document.getElementById('btnCancelSqPost');
  const postForm = document.getElementById('sharedQueuePostForm');
  const filterSel = document.getElementById('sqFilterSelect');
  const agentFilterSel = document.getElementById('sqAgentFilterSelect');
  const agentChipsBar = document.getElementById('sqAgentChipsBar');
  const searchEl = document.getElementById('sqSearchInput');
  const listContainer = document.getElementById('sharedQueueListContainer');

  if (typeof btnOpenSharedQueue !== 'undefined' && btnOpenSharedQueue) {
    btnOpenSharedQueue.addEventListener('click', openSharedQueueModal);
  }
  if (typeof menuOpenSharedQueue !== 'undefined' && menuOpenSharedQueue) {
    menuOpenSharedQueue.addEventListener('click', openSharedQueueModal);
  }
  if (closeBtn) closeBtn.addEventListener('click', () => modal.classList.remove('open'));
  modal.addEventListener('click', (e) => {
    if (e.target === modal) modal.classList.remove('open');
  });

  // Banner action delegation (Connect Team Root & Switch Ledger ID)
  modal.addEventListener('click', async (e) => {
    if (e.target.closest('#btnSqConnectTeamRoot')) {
      if (typeof connectExistingTeamRootFolderInteractive === 'function') {
        await connectExistingTeamRootFolderInteractive({ fromQueueModal: true });
      }
      return;
    }
    const adoptBtn = e.target.closest('#btnSqAdoptLedger');
    if (adoptBtn && adoptBtn.dataset.ledgerId) {
      bindActiveProfileToLedger(adoptBtn.dataset.ledgerId, '');
      await scanSharedQueueState();
      renderSharedQueueModalList();
      showToast(`Linked profile to Ledger ${adoptBtn.dataset.ledgerId.slice(0, 8)}...`, 'success');
    }
  });

  if (refreshBtn) {
    refreshBtn.addEventListener('click', async () => {
      if (sharedQueueScanningInFlight) return;
      sharedQueueScanningInFlight = true;
      try {
        await scanSharedQueueState();
        renderSharedQueueModalList();
      } finally {
        sharedQueueScanningInFlight = false;
      }
    });
  }
  if (togglePostBtn && postForm) {
    togglePostBtn.addEventListener('click', () => {
      const isHidden = postForm.style.display === 'none';
      postForm.style.display = isHidden ? 'block' : 'none';
      if (isHidden) {
        const subjEl = document.getElementById('sqSubject');
        if (subjEl) setTimeout(() => subjEl.focus(), 30);
      }
    });
  }
  if (cancelPostBtn && postForm) {
    cancelPostBtn.addEventListener('click', () => {
      postForm.reset();
      postForm.style.display = 'none';
    });
  }
  if (filterSel) filterSel.addEventListener('change', renderSharedQueueModalList);
  if (agentFilterSel) {
    agentFilterSel.addEventListener('change', () => {
      sharedQueueSelectedAgentKey = agentFilterSel.value || 'all';
      renderSharedQueueModalList();
    });
  }
  if (agentChipsBar) {
    agentChipsBar.addEventListener('click', (e) => {
      const chip = e.target.closest('.sq-agent-chip[data-sq-agent-key]');
      if (!chip) return;
      sharedQueueSelectedAgentKey = chip.dataset.sqAgentKey || 'all';
      if (agentFilterSel) agentFilterSel.value = sharedQueueSelectedAgentKey;
      renderSharedQueueModalList();
    });
  }
  if (searchEl) searchEl.addEventListener('input', renderSharedQueueModalList);

  const sqBrokerEl = document.getElementById('sqBroker');
  const sqMasterEl = document.getElementById('sqMaster');
  const sqYardEl = document.getElementById('sqYard');
  if (sqBrokerEl && sqMasterEl) {
    const syncSqBroker = () => {
      if (typeof applyBrokerAutoFillToPair === 'function') {
        applyBrokerAutoFillToPair(sqBrokerEl, sqMasterEl);
      }
    };
    const syncSqMaster = () => {
      if (typeof applyMasterReverseAutoFillToPair === 'function') {
        applyMasterReverseAutoFillToPair(sqMasterEl, sqBrokerEl);
      }
    };
    sqBrokerEl.addEventListener('change', syncSqBroker);
    sqBrokerEl.addEventListener('blur', syncSqBroker);
    sqMasterEl.addEventListener('change', syncSqMaster);
    sqMasterEl.addEventListener('blur', syncSqMaster);
  }
  if (sqYardEl) {
    sqYardEl.addEventListener('change', () => {
      if (typeof resolveYardValueFromTypedInput === 'function') {
        const resolved = resolveYardValueFromTypedInput(sqYardEl.value);
        if (resolved && resolved !== sqYardEl.value) sqYardEl.value = resolved;
      }
    });
  }

  if (postForm) {
    postForm.addEventListener('submit', async (e) => {
      e.preventDefault();
      const sqDir = await resolveSharedQueueDirHandle({ create: true, allowPromptCachedTeamRoot: true });
      if (!sqDir) {
        return showModalAlert({
          title: 'Folder Not Connected',
          message: 'Please connect your Team Root or Agent folder before posting to _SharedQueue/.'
        });
      }
      const itemsDir = await sqDir.getDirectoryHandle('items', { create: true });
      const trackingUuid = generateTrackingGuid();
      const subject = String(document.getElementById('sqSubject')?.value || '').trim();
      if (!subject) return;

      let ticketNum = String(document.getElementById('sqTicket')?.value || '').trim().toUpperCase();
      if (!ticketNum && typeof extractTicketsFromSubject === 'function') {
        const extracted = extractTicketsFromSubject(subject);
        if (extracted && extracted.length > 0) {
          ticketNum = extracted.join(', ').toUpperCase();
        }
      }
      let yardVal = String(document.getElementById('sqYard')?.value || '').trim().toUpperCase();
      if (yardVal && typeof resolveYardValueFromTypedInput === 'function') {
        yardVal = String(resolveYardValueFromTypedInput(yardVal) || yardVal).toUpperCase();
      }

  const sqNoteRaw = String(document.getElementById('sqNotes')?.value || '').trim();
  const sqNoteNormalized = (sqNoteRaw && typeof normalizeNotesBlockUniform === 'function')
    ? normalizeNotesBlockUniform(sqNoteRaw, getTodayFormatted(), { stampUntimestampedWithNow: true })
    : sqNoteRaw;

  const payload = {
        schemaVersion: 'trackerui.queue.item.v1',
        ledgerId: getEffectiveActiveLedgerId(),
        trackingUuid,
        createdAt: new Date().toISOString(),
        createdBy: {
          actorUuid: (agentIdentity && agentIdentity.agentUuid) || generateTrackingGuid(),
          actorName: (agentIdentity && agentIdentity.agentName) || 'Agent',
          sourceApp: 'TrackerUI'
        },
        priority: document.getElementById('sqPriority')?.value || 'Normal',
        queueStatus: 'Open',
        payload: {
          parentTrackingUuid: null,
          subject,
          ticketNumber: ticketNum,
          masterTicketNumber: '',
          subTicketNumbers: [],
          brokerName: String(document.getElementById('sqBroker')?.value || '').trim(),
          masterNumber: String(document.getElementById('sqMaster')?.value || '').trim().toUpperCase(),
          bidderNumber: String(document.getElementById('sqBidder')?.value || '').trim().toUpperCase(),
          requestedAction: String(document.getElementById('sqAction')?.value || '').trim(),
          yardNumber: yardVal,
          lotNumbers: String(document.getElementById('sqLots')?.value || '').trim(),
          notes: sqNoteNormalized,
          status: 'New',
          customValues: {}
        }
      };

      const fh = await itemsDir.getFileHandle(`${trackingUuid}.json`, { create: true });
      const writable = await fh.createWritable();
      await writable.write(JSON.stringify(payload, null, 2));
      await writable.close();

      postForm.reset();
      postForm.style.display = 'none';
      await scanSharedQueueState();
      renderSharedQueueModalList();
      showToast(`📤 Published "${subject}" to _SharedQueue/.`, 'success');
    });
  }

  if (listContainer) {
    listContainer.addEventListener('click', async (e) => {
      const claimBtn = e.target.closest('.sq-claim-btn');
      if (claimBtn && claimBtn.dataset.sqClaim) {
        const isTakeover = claimBtn.dataset.sqTakeover === 'true';
        await claimSharedQueueItemToActiveTab(claimBtn.dataset.sqClaim, { takeover: isTakeover });
        return;
      }
      const releaseBtn = e.target.closest('.sq-release-btn');
      if (releaseBtn && releaseBtn.dataset.sqRelease) {
        await releaseSharedQueueItemClaim(releaseBtn.dataset.sqRelease);
      }
    });
  }

  // Lightweight background refresh of the queue badge when returning to the window
  const triggerThrottledQueueRefresh = () => {
    if (typeof document !== 'undefined' && document.hidden) return;
    if (!teamRootDirHandle && !parentDirHandle) return;
    if (Date.now() - sharedQueueLastBackgroundRefreshMs < 15000) return;
    if (sharedQueueScanningInFlight) return;
    refreshSharedQueueBadgeCount().catch(() => {});
  };
  if (typeof document !== 'undefined') {
    document.addEventListener('visibilitychange', triggerThrottledQueueRefresh);
  }
  if (typeof window !== 'undefined') {
    window.addEventListener('focus', triggerThrottledQueueRefresh);
  }
}
wireSharedQueueModalEvents();

// --- Quick Export Current View (.csv) (UTF-8 BOM, RFC-4180) ---
function escapeCsvCellValue(val) {
  const str = String(val === null || val === undefined ? '' : val);
  if (/[",\r\n]/.test(str)) {
    return `"${str.replace(/"/g, '""')}"`;
  }
  return str;
}

function exportCurrentTrackerViewToCsv() {
  closeToolsMenu();
  const rowsToExport = (Array.isArray(currentlyVisibleRows) && currentlyVisibleRows.length > 0)
    ? currentlyVisibleRows
    : (Array.isArray(allRows) ? allRows : []);

  if (rowsToExport.length === 0) {
    return showModalAlert({
      title: 'Nothing to Export',
      message: 'There are no request rows in the current view to export to CSV.'
    });
  }

  const isCustomSchema = Boolean(activeSchemaConfig && !activeSchemaConfig.isStandardSchema && activeSchemaConfig.columns.length > 0);
  let headers = [];
  let rowMapper = null;

  if (isCustomSchema) {
    const visibleCols = activeSchemaConfig.columns.filter(c => c.visibleInTable !== false);
    headers = ['Sheet Date', ...visibleCols.map(c => c.label || c.header), 'Tracking ID'];
    rowMapper = (item) => {
      const vals = visibleCols.map((col) => {
        if (item.customValues && Object.prototype.hasOwnProperty.call(item.customValues, `col_${col.colIndex}`)) {
          return item.customValues[`col_${col.colIndex}`];
        }
        return '';
      });
      return [item.sheetName || '', ...vals, item.key || ''];
    };
  } else {
    headers = [
      'Sheet Date', 'Subject', 'Ticket Number', 'Broker Name', 'Master #', 'Bidder #',
      'Requested Action', 'Yard #', 'Lot Numbers', 'Action Notes', 'Request Status', 'Tracking ID'
    ];
    rowMapper = (item) => [
      item.sheetName || '',
      item.subject || '',
      item.ticket || '',
      item.broker || '',
      item.master || '',
      item.bidder || '',
      item.action || '',
      item.yard || '',
      item.lots || '',
      item.notes || '',
      typeof getEffectiveItemStatus === 'function' ? getEffectiveItemStatus(item) : (item.status || ''),
      item.key || ''
    ];
  }

  const csvLines = [
    headers.map(escapeCsvCellValue).join(','),
    ...rowsToExport.map(item => rowMapper(item).map(escapeCsvCellValue).join(','))
  ];
  const csvContent = '\uFEFF' + csvLines.join('\r\n');
  const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  const baseSlug = workingFileHandle ? buildWorkbookSlug(workingFileHandle.name) : 'tracker-export';
  a.href = url;
  a.download = `${baseSlug}-${getTodayFormatted()}.csv`;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 5000);
  showToast(`📊 Exported ${rowsToExport.length} row(s) to CSV.`, 'success');
}

if (typeof btnExportCurrentViewCsv !== 'undefined' && btnExportCurrentViewCsv) {
  btnExportCurrentViewCsv.addEventListener('click', exportCurrentTrackerViewToCsv);
}
