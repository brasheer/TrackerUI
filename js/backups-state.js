// ============================================================================
// backups-state.js — Portable .json Workspace Config, Agent Identity Modal,
//                    Hidden TrackerConfig Sheet, Rolling _Backups/ Ring
//                    Buffer & _State/ Chrome-Wipe Recovery
// ============================================================================

// ============================================================================
// 11. BACKGROUND PARSER & MASTER ROLLUP DEPRECATED IN v1.22.0 (MOVED TO LEDGERUI)
// ============================================================================
let masterRollupState = null;

// ============================================================================
// 12. PORTABLE WORKSPACE CONFIG (.JSON) EXPORT & IMPORT
// ============================================================================
function buildWorkspaceDirectoryDescriptors() {
  const safeAgentFolder = (agentIdentity && agentIdentity.agentName)
    ? agentIdentity.agentName.replace(/[<>:"/\\|?*]+/g, '_').replace(/\s+/g, ' ').trim()
    : '';
  return {
    teamRootName: teamRootDirHandle ? teamRootDirHandle.name : (cachedTeamRootDirHandle ? cachedTeamRootDirHandle.name : ''),
    agentSubPath: safeAgentFolder ? `Agents/${safeAgentFolder}` : (parentDirHandle ? parentDirHandle.name : ''),
    templatesSubPath: templatesDirHandle ? templatesDirHandle.name : (teamRootDirHandle ? '_Templates' : ''),
    backupsSubPath: backupsDirHandle ? backupsDirHandle.name : '_Backups',
    lastWorkbookName: workingFileHandle ? workingFileHandle.name : (lastSavedWorkbookName || '')
  };
}

function buildWorkspaceConfigPayload({ includeDirectoryDescriptors = true, includePersonalIdentity = true } = {}) {
  const payload = {
    schema: 'TrackerUI_WorkspaceConfig_v2',
    appVersion: APP_VERSION,
    exportedAt: new Date().toISOString(),
    ...(includePersonalIdentity
      ? {
          agentIdentity: {
            agentUuid: agentIdentity.agentUuid,
            agentName: agentIdentity.agentName,
            role: agentIdentity.role,
            defaultView: agentIdentity.defaultView
          }
        }
      : {}),
    ledgerManifest: {
      ledgerId: typeof getEffectiveActiveLedgerId === 'function' ? getEffectiveActiveLedgerId() : '',
      ledgerName: typeof getEffectiveActiveLedgerName === 'function' ? getEffectiveActiveLedgerName() : ''
    },
    preferences: {
      themePreference,
      surfaceTheme: typeof surfaceTheme !== 'undefined' ? surfaceTheme : 'slate',
      accentPalette: typeof accentPalette !== 'undefined' ? accentPalette : 'sky',
      customAccentHex: typeof customAccentHex !== 'undefined' ? customAccentHex : '#38bdf8',
      fontScalePercent,
      autoReconnectEnabled,
      hideCompletedRequests: Boolean(typeof hideCompletedRequests !== 'undefined' && hideCompletedRequests),
      hideUuidKey: Boolean(typeof hideUuidKey !== 'undefined' && hideUuidKey),
      inverseListOrder: Boolean(typeof inverseListOrder !== 'undefined' && inverseListOrder),
      keepNewRequestOnEnter: Boolean(typeof keepNewRequestOnEnter !== 'undefined' && keepNewRequestOnEnter)
    },
    trackerProfiles,
    schemaOverrides: schemaOverridesStore,
    formLayouts: formLayoutsStore,
    tableColWidths: typeof tableColWidthsStore === 'object' && tableColWidthsStore ? tableColWidthsStore : {},
    rowFlags: typeof rowFlagsStore === 'object' && rowFlagsStore ? rowFlagsStore : {},
    actionCategoryOverrides: actionCategoryOverridesStore,
    referenceDefaults: {
      statuses: validationStatuses.length > 0 ? validationStatuses : DEFAULT_STATUSES,
      actions: validationActions.length > 0 ? validationActions : DEFAULT_ACTIONS
    }
  };
  if (includeDirectoryDescriptors) {
    const descs = buildWorkspaceDirectoryDescriptors();
    payload.directoryDescriptors = includePersonalIdentity
      ? descs
      : { ...descs, agentSubPath: '', lastWorkbookName: '' };
  }
  return payload;
}

function exportWorkspaceConfigJson() {
  closeToolsMenu();
  const payload = buildWorkspaceConfigPayload({ includeDirectoryDescriptors: true });

  const jsonStr = JSON.stringify(payload, null, 2);
  const blob = new Blob([jsonStr], { type: 'application/json' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `trackerui-config-${getTodayFormatted()}.json`;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 5000);
  showToast('Exported portable workspace configuration (.json).', 'success');
}

function mergeIncomingRowFlagsMap(incomingMap) {
  if (!incomingMap || typeof incomingMap !== 'object' || Array.isArray(incomingMap)) return false;
  if (!rowFlagsStore || typeof rowFlagsStore !== 'object') rowFlagsStore = {};
  let changed = false;
  Object.entries(incomingMap).forEach(([rawTid, fObj]) => {
    const tid = String(rawTid || '').trim().toLowerCase();
    if (!tid || !fObj || typeof fObj !== 'object') return;
    const existing = typeof getRowFlagState === 'function'
      ? getRowFlagState(tid)
      : { flagged: false, flagUpdatedAt: '', flaggedBy: '', keepOpen: false, keepOpenUpdatedAt: '', keepOpenBy: '' };
    const merged = { ...existing };
    let entryChanged = false;

    const incFlagMs = Date.parse(fObj.flagUpdatedAt || '') || 0;
    const curFlagMs = Date.parse(existing.flagUpdatedAt || '') || 0;
    if (!rowFlagsStore[tid] || incFlagMs > curFlagMs) {
      merged.flagged = Boolean(fObj.flagged);
      merged.flagUpdatedAt = String(fObj.flagUpdatedAt || '');
      merged.flaggedBy = String(fObj.flaggedBy || '');
      entryChanged = true;
    }

    const incKeepMs = Date.parse(fObj.keepOpenUpdatedAt || '') || 0;
    const curKeepMs = Date.parse(existing.keepOpenUpdatedAt || '') || 0;
    if (incKeepMs > curKeepMs || (!existing.keepOpenUpdatedAt && fObj.keepOpen !== undefined && !rowFlagsStore[tid])) {
      merged.keepOpen = Boolean(fObj.keepOpen);
      merged.keepOpenUpdatedAt = String(fObj.keepOpenUpdatedAt || '');
      merged.keepOpenBy = String(fObj.keepOpenBy || '');
      entryChanged = true;
    }

    if (entryChanged) {
      rowFlagsStore[tid] = merged;
      changed = true;
    }
  });
  if (changed && typeof saveRowFlagsStore === 'function') {
    saveRowFlagsStore();
  }
  return changed;
}

async function applyImportedWorkspaceConfigPayload(parsed, { isStartupAutoCheck = false, reloadWorkbook = true, ignoreIncomingAgentIdentity = false } = {}) {
  if (!parsed || typeof parsed !== 'object') {
    throw new Error('Invalid JSON configuration object.');
  }

  if (!ignoreIncomingAgentIdentity && parsed.agentIdentity && typeof parsed.agentIdentity === 'object' && typeof saveAgentIdentity === 'function') {
    const incId = parsed.agentIdentity;
    if (isStartupAutoCheck) {
      // Non-destructive merge on startup: only hydrate fields not yet customized locally
      const updates = {};
      if (!agentIdentity.agentName && typeof incId.agentName === 'string' && incId.agentName.trim()) {
        updates.agentName = incId.agentName;
        if (typeof incId.agentUuid === 'string' && UUID_REGEX.test(incId.agentUuid.trim())) {
          updates.agentUuid = incId.agentUuid;
        }
        if (typeof incId.role === 'string' && VALID_AGENT_ROLES.includes(incId.role.trim().toLowerCase())) {
          updates.role = incId.role;
        }
        if (typeof incId.defaultView === 'string' && VALID_DEFAULT_VIEWS.includes(incId.defaultView.trim().toLowerCase())) {
          updates.defaultView = incId.defaultView;
        }
      }
      if (Object.keys(updates).length > 0) {
        saveAgentIdentity(updates);
      }
    } else {
      const updates = {};
      if (typeof incId.agentUuid === 'string' && UUID_REGEX.test(incId.agentUuid.trim())) {
        updates.agentUuid = incId.agentUuid;
      }
      if (typeof incId.agentName === 'string') {
        updates.agentName = incId.agentName;
      }
      if (typeof incId.role === 'string' && VALID_AGENT_ROLES.includes(incId.role.trim().toLowerCase())) {
        updates.role = incId.role;
      }
      if (typeof incId.defaultView === 'string' && VALID_DEFAULT_VIEWS.includes(incId.defaultView.trim().toLowerCase())) {
        updates.defaultView = incId.defaultView;
      }
      if (Object.keys(updates).length > 0) {
        saveAgentIdentity(updates);
      }
    }
  }

  if (!isStartupAutoCheck && parsed.preferences && typeof parsed.preferences === 'object') {
    if (['auto', 'light', 'dark'].includes(parsed.preferences.themePreference)) {
      setThemePreference(parsed.preferences.themePreference, { persist: true, announce: false });
    }
    if (typeof parsed.preferences.surfaceTheme === 'string' && typeof setSurfaceTheme === 'function') {
      setSurfaceTheme(parsed.preferences.surfaceTheme, { persist: true, announce: false });
    }
    if (typeof parsed.preferences.customAccentHex === 'string' && typeof setCustomAccentHex === 'function' && parsed.preferences.accentPalette === 'custom') {
      setCustomAccentHex(parsed.preferences.customAccentHex, { persist: true });
    } else if (typeof parsed.preferences.accentPalette === 'string' && typeof setAccentPalette === 'function') {
      setAccentPalette(parsed.preferences.accentPalette, { persist: true, announce: false });
    }
    if (Number.isFinite(Number(parsed.preferences.fontScalePercent))) {
      applyFontScaleToDOM(Number(parsed.preferences.fontScalePercent), { persist: true });
    }
    if (typeof parsed.preferences.autoReconnectEnabled === 'boolean') {
      setAutoReconnectPreference(parsed.preferences.autoReconnectEnabled);
    }
    if (typeof parsed.preferences.hideCompletedRequests === 'boolean' && typeof setHideCompletedPreference === 'function') {
      setHideCompletedPreference(parsed.preferences.hideCompletedRequests);
    }
    if (typeof parsed.preferences.hideUuidKey === 'boolean' && typeof setHideUuidKeyPreference === 'function') {
      setHideUuidKeyPreference(parsed.preferences.hideUuidKey);
    }
    if (typeof parsed.preferences.inverseListOrder === 'boolean' && typeof setInverseListOrderPreference === 'function') {
      setInverseListOrderPreference(parsed.preferences.inverseListOrder);
    }
    if (typeof parsed.preferences.keepNewRequestOnEnter === 'boolean' && typeof setKeepNewRequestOnEnterPreference === 'function') {
      setKeepNewRequestOnEnterPreference(parsed.preferences.keepNewRequestOnEnter);
    }
  }

  if (parsed.ledgerManifest && typeof parsed.ledgerManifest === 'object') {
    const incLedgerId = String(parsed.ledgerManifest.ledgerId || '').trim().toLowerCase();
    const incLedgerName = String(parsed.ledgerManifest.ledgerName || '').trim();
    if (UUID_REGEX.test(incLedgerId)) {
      if (!activeLedgerManifest || !activeLedgerManifest.ledgerId || !isStartupAutoCheck) {
        activeLedgerManifest = { ledgerId: incLedgerId, ledgerName: incLedgerName };
      }
      const activeProf = getActiveTrackerProfile();
      if (activeProf && (!activeProf.ledgerId || !isStartupAutoCheck)) {
        activeProf.ledgerId = incLedgerId;
        activeProf.ledgerName = incLedgerName || activeProf.ledgerName || '';
        persistTrackerProfiles();
      }
    }
  }

  if (Array.isArray(parsed.trackerProfiles) && parsed.trackerProfiles.length > 0) {
    const mergedProfiles = [...trackerProfiles];
    parsed.trackerProfiles.forEach(inc => {
      if (!inc || typeof inc.id !== 'string' || !inc.id.trim()) return;
      const cleanId = inc.id.trim();
      const cleanName = String(inc.name || 'Tracker').trim() || 'Tracker';
      const cleanLedgerId = typeof inc.ledgerId === 'string' && UUID_REGEX.test(inc.ledgerId.trim())
        ? inc.ledgerId.trim().toLowerCase()
        : '';
      const cleanLedgerName = typeof inc.ledgerName === 'string' ? inc.ledgerName.trim() : '';
      const existing = mergedProfiles.find(p => p.id === cleanId);
      if (existing) {
        if (!isStartupAutoCheck) {
          existing.name = cleanName;
          existing.mirrorEnabled = inc.mirrorEnabled !== false;
          existing.jsonMirrorEnabled = inc.jsonMirrorEnabled !== false;
          if (cleanLedgerId) existing.ledgerId = cleanLedgerId;
          if (cleanLedgerName) existing.ledgerName = cleanLedgerName;
        } else if (!existing.ledgerId && cleanLedgerId) {
          existing.ledgerId = cleanLedgerId;
          existing.ledgerName = cleanLedgerName;
        }
      } else {
        mergedProfiles.push({
          id: cleanId,
          name: cleanName,
          mirrorEnabled: inc.mirrorEnabled !== false,
          jsonMirrorEnabled: inc.jsonMirrorEnabled !== false,
          ledgerId: cleanLedgerId,
          ledgerName: cleanLedgerName
        });
      }
    });
    trackerProfiles = mergedProfiles;
    persistTrackerProfiles();
  }

  if (parsed.schemaOverrides && typeof parsed.schemaOverrides === 'object' && !Array.isArray(parsed.schemaOverrides)) {
    schemaOverridesStore = isStartupAutoCheck
      ? { ...parsed.schemaOverrides, ...schemaOverridesStore }
      : { ...schemaOverridesStore, ...parsed.schemaOverrides };
    localStorage.setItem(SCHEMA_OVERRIDES_STORAGE_KEY, JSON.stringify(schemaOverridesStore));
  }

  if (parsed.formLayouts && typeof parsed.formLayouts === 'object' && !Array.isArray(parsed.formLayouts)) {
    formLayoutsStore = isStartupAutoCheck
      ? { ...parsed.formLayouts, ...formLayoutsStore }
      : { ...formLayoutsStore, ...parsed.formLayouts };
    saveFormLayoutsStore();
  }

  if (parsed.tableColWidths && typeof parsed.tableColWidths === 'object' && !Array.isArray(parsed.tableColWidths)) {
    const validImportedWidths = {};
    Object.entries(parsed.tableColWidths).forEach(([k, v]) => {
      if (v && typeof v === 'object' && !Array.isArray(v) && v._schemaV2 === 2) {
        validImportedWidths[k] = v;
      }
    });
    tableColWidthsStore = isStartupAutoCheck
      ? { ...validImportedWidths, ...(tableColWidthsStore || {}) }
      : { ...(tableColWidthsStore || {}), ...validImportedWidths };
    if (typeof saveTableColWidthsStore === 'function') saveTableColWidthsStore();
    if (typeof applySavedTrackerTableColumnWidths === 'function') applySavedTrackerTableColumnWidths();
  }

  if (parsed.rowFlags && typeof parsed.rowFlags === 'object' && !Array.isArray(parsed.rowFlags)) {
    mergeIncomingRowFlagsMap(parsed.rowFlags);
  }

  if (parsed.actionCategoryOverrides && typeof parsed.actionCategoryOverrides === 'object' && !Array.isArray(parsed.actionCategoryOverrides)) {
    const mergedOverrides = isStartupAutoCheck
      ? { ...parsed.actionCategoryOverrides, ...actionCategoryOverridesStore }
      : { ...actionCategoryOverridesStore, ...parsed.actionCategoryOverrides };
    actionCategoryOverridesStore = typeof normalizeActionCategoryOverridesMap === 'function'
      ? normalizeActionCategoryOverridesMap(mergedOverrides)
      : mergedOverrides;
    localStorage.setItem(ACTION_CATEGORY_OVERRIDES_STORAGE_KEY, JSON.stringify(actionCategoryOverridesStore));
  }

  if (parsed.directoryDescriptors && typeof parsed.directoryDescriptors === 'object') {
    const descWbName = String(parsed.directoryDescriptors.lastWorkbookName || '').trim();
    if (descWbName && !lastSavedWorkbookName) {
      lastSavedWorkbookName = descWbName;
    }
  }

  if (reloadWorkbook) {
    syncMirrorCopyCheckboxUI();
    if (workbook && workingFileHandle) {
      await loadWorkbookFromDisk(sheetSelect ? sheetSelect.value : null, { skipStagedRecoveryCheck: true });
    } else if (typeof syncWorkspaceTabsUI === 'function') {
      syncWorkspaceTabsUI();
    }
  }
}

async function importWorkspaceConfigJsonFile(file) {
  if (!file) return;
  try {
    const rawText = await file.text();
    const parsed = JSON.parse(rawText);
    await applyImportedWorkspaceConfigPayload(parsed, { isStartupAutoCheck: false, reloadWorkbook: true });
    showToast(`Imported workspace configuration from "${file.name}".`, 'success');
  } catch (err) {
    console.error('Config JSON import error:', err);
    await showModalAlert({
      title: 'Could Not Import Config (.json)',
      message: err.message,
      variant: 'danger'
    });
  }
}

if (btnExportConfigJson) {
  btnExportConfigJson.addEventListener('click', exportWorkspaceConfigJson);
}
if (btnImportConfigJson && configJsonFileInput) {
  btnImportConfigJson.addEventListener('click', () => {
    closeToolsMenu();
    configJsonFileInput.value = '';
    configJsonFileInput.click();
  });
  configJsonFileInput.addEventListener('change', (e) => {
    const file = e.target.files && e.target.files[0];
    if (file) importWorkspaceConfigJsonFile(file);
  });
}

// ============================================================================
// 13. AGENT IDENTITY, HIDDEN TRACKERCONFIG, ROLLING BACKUPS & TEAM SCAFFOLDING
// ============================================================================

// --- A. Agent Identity Modal & Default View Routing (Queue #2) ---
function openAgentIdentityModal() {
  closeToolsMenu();
  if (!agentIdentityModal) return;
  if (agentIdentityNameInput) agentIdentityNameInput.value = agentIdentity.agentName || '';
  if (agentIdentityUuidInput) agentIdentityUuidInput.value = agentIdentity.agentUuid || generateTrackingGuid();
  if (agentIdentityRoleSelect) agentIdentityRoleSelect.value = agentIdentity.role || 'agent';
  if (agentIdentityDefaultViewSelect) agentIdentityDefaultViewSelect.value = agentIdentity.defaultView || 'daily-tracker';
  if (agentIdentityRoleBadge) {
    agentIdentityRoleBadge.textContent = getAgentRoleDisplayLabel(agentIdentity.role);
  }
  agentIdentityModal.classList.add('open');
  if (agentIdentityNameInput) {
    setTimeout(() => agentIdentityNameInput.focus(), 30);
  }
}

function applyAgentDefaultViewOnStartup() {
  if (startupDefaultViewApplied) return;
  startupDefaultViewApplied = true;
  const targetView = (agentIdentity && agentIdentity.defaultView) || 'daily-tracker';
  if (targetView === 'daily-tracker') return;
  if (document.querySelector('.modal-backdrop.open')) return;

  if (
    targetView === 'first-scratch' &&
    Array.isArray(scratchSheets) &&
    scratchSheets.length > 0 &&
    typeof openScratchSheetInAppTab === 'function'
  ) {
    openScratchSheetInAppTab(scratchSheets[0].name);
  }
}

if (btnOpenAgentIdentity) {
  btnOpenAgentIdentity.addEventListener('click', openAgentIdentityModal);
}
if (btnCloseAgentIdentity) {
  btnCloseAgentIdentity.addEventListener('click', () => {
    if (agentIdentityModal) agentIdentityModal.classList.remove('open');
  });
}
if (agentIdentityModal) {
  agentIdentityModal.addEventListener('click', (e) => {
    if (e.target === agentIdentityModal) agentIdentityModal.classList.remove('open');
  });
}
if (agentIdentityRoleSelect) {
  agentIdentityRoleSelect.addEventListener('change', () => {
    const nextRole = agentIdentityRoleSelect.value;
    if (agentIdentityRoleBadge) {
      agentIdentityRoleBadge.textContent = getAgentRoleDisplayLabel(nextRole);
    }
  });
}
if (btnCopyAgentUuid && agentIdentityUuidInput) {
  btnCopyAgentUuid.addEventListener('click', () => {
    copyTextToClipboard(agentIdentityUuidInput.value, 'Agent UUIDv4', btnCopyAgentUuid);
  });
}
if (btnRegenerateAgentUuid && agentIdentityUuidInput) {
  btnRegenerateAgentUuid.addEventListener('click', async () => {
    const ok = await showModalConfirm({
      title: 'Generate New Agent UUIDv4?',
      badge: 'Identity',
      message:
        'Generating a new Agent UUIDv4 will change your immutable owner ID for future saves and exports.\n\nContinue?',
      confirmText: 'Generate New UUID'
    });
    if (ok) {
      agentIdentityUuidInput.value = generateTrackingGuid();
    }
  });
}
if (agentIdentityForm) {
  agentIdentityForm.addEventListener('submit', async (e) => {
    e.preventDefault();
    const nextIdentity = saveAgentIdentity({
      agentName: agentIdentityNameInput ? agentIdentityNameInput.value : '',
      agentUuid: agentIdentityUuidInput ? agentIdentityUuidInput.value : agentIdentity.agentUuid,
      role: agentIdentityRoleSelect ? agentIdentityRoleSelect.value : 'agent',
      defaultView: agentIdentityDefaultViewSelect ? agentIdentityDefaultViewSelect.value : 'daily-tracker'
    });
    if (agentIdentityModal) agentIdentityModal.classList.remove('open');
    if (teamRootDirHandle) {
      await writeStartupWorkspaceConfigJson().catch(() => {});
    }
    const roleLbl = getAgentRoleDisplayLabel(nextIdentity.role);
    showToast(
      `Saved Agent Identity: ${nextIdentity.agentName || 'Unnamed'} (${roleLbl} • ${nextIdentity.defaultView}).`,
      'success'
    );
  });
}

// --- B. Hidden TrackerConfig Workbook Worksheet Read / Write (Queue #2) ---
function findTrackerConfigWorksheet(wb = workbook) {
  if (!wb || typeof wb.eachSheet !== 'function') return null;
  let found = null;
  wb.eachSheet((ws) => {
    const lower = String(ws.name || '').trim().toLowerCase();
    if (lower === 'trackerconfig' || lower === 'tracker config') {
      found = ws;
    }
  });
  return found;
}

function readTrackerConfigSheetFromWorkbook(wb, fileName) {
  activeWorkbookTrackerConfig = {};
  const ws = findTrackerConfigWorksheet(wb);
  if (!ws) return activeWorkbookTrackerConfig;

  ws.state = 'hidden';
  const cfg = {};
  ws.eachRow({ includeEmpty: false }, (row, rowNumber) => {
    if (rowNumber === 1) return;
    const key = cellText(row, 1);
    const val = cellText(row, 2);
    if (key) {
      cfg[key] = val;
    }
  });
  activeWorkbookTrackerConfig = cfg;

  // Non-destructive hydration when local profile settings are blank / unconfigured (TrackerConfig-first per Contract v1.2+)
  const cleanCfgAgent = typeof isValidConfiguredOwnerName === 'function' && isValidConfiguredOwnerName(cfg.agentName)
    ? String(cfg.agentName).replace(/\s+/g, ' ').trim()
    : '';
  const dirOwner = typeof inferExplicitAgentFromFolderName === 'function' && parentDirHandle
    ? inferExplicitAgentFromFolderName(parentDirHandle.name)
    : '';
  const canHydrateIdentityFromCfg =
    Boolean(cleanCfgAgent) &&
    (!dirOwner || (typeof normalizeAgentNameKey === 'function' && normalizeAgentNameKey(dirOwner) === normalizeAgentNameKey(cleanCfgAgent)));

  if (!agentIdentity.agentName && cleanCfgAgent && canHydrateIdentityFromCfg) {
    const updates = { agentName: cleanCfgAgent };
    if (cfg.agentUuid && UUID_REGEX.test(cfg.agentUuid.trim())) {
      updates.agentUuid = cfg.agentUuid;
    }
    if (cfg.agentRole && VALID_AGENT_ROLES.includes(cfg.agentRole.trim().toLowerCase())) {
      updates.role = cfg.agentRole;
    }
    if (cfg.defaultView && VALID_DEFAULT_VIEWS.includes(cfg.defaultView.trim().toLowerCase())) {
      updates.defaultView = cfg.defaultView;
    }
    saveAgentIdentity(updates);
  }

  if (fileName && cfg.schemaOverrideJson && !getSavedSchemaOverrideForWorkbook(fileName, activeProfileId)) {
    try {
      const parsedSchema = JSON.parse(cfg.schemaOverrideJson);
      if (parsedSchema && typeof parsedSchema === 'object' && !Array.isArray(parsedSchema)) {
        saveSchemaOverrideForWorkbook(fileName, parsedSchema, activeProfileId);
      }
    } catch (_) { /* ignore malformed JSON */ }
  }

  if (cfg.formLayoutKey && cfg.formLayoutJson) {
    try {
      const parsedLayout = JSON.parse(cfg.formLayoutJson);
      if (parsedLayout && typeof parsedLayout === 'object' && (!formLayoutsStore || !formLayoutsStore[cfg.formLayoutKey])) {
        if (!formLayoutsStore || typeof formLayoutsStore !== 'object') formLayoutsStore = {};
        formLayoutsStore[cfg.formLayoutKey] = parsedLayout;
        saveFormLayoutsStore();
      }
    } catch (_) { /* ignore */ }
  }

  if (cfg.tableColWidthsKey && cfg.tableColWidthsJson) {
    try {
      const parsedWidths = JSON.parse(cfg.tableColWidthsJson);
      if (
        parsedWidths &&
        typeof parsedWidths === 'object' &&
        !Array.isArray(parsedWidths) &&
        parsedWidths._schemaV2 === 2 &&
        (!tableColWidthsStore || !tableColWidthsStore[cfg.tableColWidthsKey])
      ) {
        if (!tableColWidthsStore || typeof tableColWidthsStore !== 'object') tableColWidthsStore = {};
        tableColWidthsStore[cfg.tableColWidthsKey] = parsedWidths;
        if (typeof saveTableColWidthsStore === 'function') saveTableColWidthsStore();
      }
    } catch (_) { /* ignore */ }
  }

  if (cfg.rowFlagsJson) {
    try {
      const parsedFlags = JSON.parse(cfg.rowFlagsJson);
      mergeIncomingRowFlagsMap(parsedFlags);
    } catch (_) { /* ignore */ }
  }

  // Hydrate explicit Ledger ID binding if present in TrackerConfig and not yet bound locally
  if (cfg.ledgerId && UUID_REGEX.test(cfg.ledgerId.trim())) {
    const cleanLid = cfg.ledgerId.trim().toLowerCase();
    const cleanLname = String(cfg.ledgerName || '').trim();
    const prof = getActiveTrackerProfile();
    if (prof && !prof.ledgerId) {
      prof.ledgerId = cleanLid;
      prof.ledgerName = cleanLname;
      persistTrackerProfiles();
    }
    if (!activeLedgerManifest || !activeLedgerManifest.ledgerId) {
      activeLedgerManifest = { ledgerId: cleanLid, ledgerName: cleanLname };
    }
  }

  if (typeof updateStatusBarTelemetry === 'function') {
    updateStatusBarTelemetry();
  }
  return cfg;
}

function syncTrackerConfigSheetBeforeSave(wb = workbook) {
  if (!wb || !workingFileHandle) return;
  let ws = findTrackerConfigWorksheet(wb);
  if (!ws) {
    ws = wb.addWorksheet('TrackerConfig', { state: 'hidden' });
  }
  ws.state = 'hidden';
  ws.getColumn(1).width = 28;
  ws.getColumn(2).width = 68;
  ws.getColumn(3).width = 24;

  const headerRow = ws.getRow(1);
  headerRow.height = 20;
  ['Setting Key', 'Setting Value', 'Updated At'].forEach((hdr, i) => {
    const cell = headerRow.getCell(i + 1);
    cell.value = hdr;
    cell.font = { bold: true, color: { argb: 'FFF8FAFC' }, size: 10 };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E293B' } };
  });
  headerRow.commit();

  const wbName = workingFileHandle.name;
  const activeProf = getActiveTrackerProfile();
  const wbOwner = typeof resolveActiveWorkbookOwnerIdentity === 'function'
    ? resolveActiveWorkbookOwnerIdentity(wb, wbName)
    : {
        agentUuid: agentIdentity.agentUuid || '',
        agentName: agentIdentity.agentName || '',
        role: agentIdentity.role || 'agent',
        isForeignWorkbook: false
      };
  const ownerDefaultView = wbOwner.isForeignWorkbook
    ? ((activeWorkbookTrackerConfig && activeWorkbookTrackerConfig.defaultView) || 'daily-tracker')
    : (agentIdentity.defaultView || 'daily-tracker');
  const savedSchemaOverride = getSavedSchemaOverrideForWorkbook(wbName, activeProfileId);
  const layoutKey = typeof getActiveFormLayoutSchemaKey === 'function' ? getActiveFormLayoutSchemaKey() : '';
  const layoutVal = (layoutKey && formLayoutsStore && formLayoutsStore[layoutKey]) ? formLayoutsStore[layoutKey] : null;
  const widthKey = typeof getActiveTrackerTableColWidthsKey === 'function' ? getActiveTrackerTableColWidthsKey() : '';
  const widthVal = (widthKey && tableColWidthsStore && tableColWidthsStore[widthKey]) ? tableColWidthsStore[widthKey] : null;
  const wbFlagPayload = {};
  if (typeof allRows !== 'undefined' && Array.isArray(allRows) && typeof rowFlagsStore === 'object' && rowFlagsStore) {
    const wbKeys = new Set(allRows.map(r => String(r.key || '').trim().toLowerCase()).filter(Boolean));
    wbKeys.forEach(k => {
      if (rowFlagsStore[k]) wbFlagPayload[k] = rowFlagsStore[k];
    });
  }
  const nowIso = new Date().toISOString();

  const kvPairs = [
    ['schemaVersion', 'TrackerUI_WorkbookConfig_v1'],
    ['appVersion', APP_VERSION],
    ['agentUuid', wbOwner.agentUuid || ''],
    ['agentName', wbOwner.agentName || ''],
    ['agentRole', wbOwner.role || 'agent'],
    ['defaultView', ownerDefaultView],
    ['profileId', activeProfileId || DEFAULT_TRACKER_PROFILE_ID],
    ['profileName', activeProf ? activeProf.name : 'Daily Tracker'],
    ['ledgerId', typeof getEffectiveActiveLedgerId === 'function' ? getEffectiveActiveLedgerId() : ''],
    ['ledgerName', typeof getEffectiveActiveLedgerName === 'function' ? getEffectiveActiveLedgerName() : ''],
    ['workbookName', wbName],
    ['jsonMirrorEnabled', String(isActiveProfileJsonMirrorEnabled())],
    ['schemaOverrideJson', savedSchemaOverride ? JSON.stringify(savedSchemaOverride) : ''],
    ['formLayoutKey', layoutKey],
    ['formLayoutJson', layoutVal ? JSON.stringify(layoutVal) : ''],
    ['tableColWidthsKey', widthKey],
    ['tableColWidthsJson', widthVal ? JSON.stringify(widthVal) : ''],
    ['rowFlagsJson', Object.keys(wbFlagPayload).length > 0 ? JSON.stringify(wbFlagPayload) : '']
  ];

  kvPairs.forEach(([k, v], idx) => {
    const r = ws.getRow(idx + 2);
    r.getCell(1).value = k;
    r.getCell(2).value = v;
    r.getCell(3).value = nowIso;
    r.commit();
  });

  const maxExisting = ws.rowCount || 0;
  for (let rIdx = kvPairs.length + 2; rIdx <= maxExisting; rIdx++) {
    const r = ws.getRow(rIdx);
    r.getCell(1).value = null;
    r.getCell(2).value = null;
    r.getCell(3).value = null;
    r.commit();
  }
  activeWorkbookTrackerConfig = Object.fromEntries(kvPairs);
}

// --- C. Rolling Daily, Pre-Version & Pre-Action Backups (_Backups/) (Queue #1) ---
const BACKUP_DAILY_RETENTION = 7;
const BACKUP_PRE_VERSION_RETENTION = 3;
const BACKUP_PRE_ACTION_RETENTION = 3;
const BACKUP_MANUAL_RETENTION = 5;

function sanitizeBackupBaseName(fileName) {
  return String(fileName || 'Tracker')
    .replace(/\.xlsx$/i, '')
    .replace(/\s*\(view only\)\s*$/i, '')
    .replace(/[<>:"/\\|?*]+/g, '_')
    .trim() || 'Tracker';
}

function getLocalDateStamp(dt = new Date()) {
  const y = dt.getFullYear();
  const m = String(dt.getMonth() + 1).padStart(2, '0');
  const d = String(dt.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

function getLocalDateTimeStamp(dt = new Date()) {
  const hh = String(dt.getHours()).padStart(2, '0');
  const mm = String(dt.getMinutes()).padStart(2, '0');
  const ss = String(dt.getSeconds()).padStart(2, '0');
  return `${getLocalDateStamp(dt)}_${hh}${mm}${ss}`;
}

async function computeBufferSha256Hex(arrayBuffer) {
  try {
    if (typeof crypto !== 'undefined' && crypto.subtle && typeof crypto.subtle.digest === 'function') {
      const digest = await crypto.subtle.digest('SHA-256', arrayBuffer);
      return Array.from(new Uint8Array(digest))
        .map(b => b.toString(16).padStart(2, '0'))
        .join('');
    }
  } catch (_) { /* fallback below */ }
  const u8 = new Uint8Array(arrayBuffer);
  return `crc32_${crc32Bytes(u8).toString(16)}_${u8.length}`;
}

function loadBackupHashesMap() {
  return loadSavedJsonMapFromStorage(BACKUP_HASHES_STORAGE_KEY);
}

function saveBackupHashesMap(mapObj) {
  try {
    localStorage.setItem(BACKUP_HASHES_STORAGE_KEY, JSON.stringify(mapObj || {}));
  } catch (_) { /* ignore */ }
}

function loadWorkbookLastVersionMap() {
  return loadSavedJsonMapFromStorage(WORKBOOK_LAST_VERSION_STORAGE_KEY);
}

function saveWorkbookLastVersionMap(mapObj) {
  try {
    localStorage.setItem(WORKBOOK_LAST_VERSION_STORAGE_KEY, JSON.stringify(mapObj || {}));
  } catch (_) { /* ignore */ }
}

function markWorkbookRecordedVersion(fileName, versionStr = APP_VERSION) {
  if (!fileName) return;
  const map = loadWorkbookLastVersionMap();
  const key = `${activeProfileId || DEFAULT_TRACKER_PROFILE_ID}::${String(fileName).trim().toLowerCase()}`;
  map[key] = versionStr;
  saveWorkbookLastVersionMap(map);
}

async function resolveBackupsDirectoryHandle({ create = true } = {}) {
  if (backupsDirHandle) return backupsDirHandle;
  if (!parentDirHandle) return null;
  try {
    return await parentDirHandle.getDirectoryHandle('_Backups', { create });
  } catch (_) {
    return null;
  }
}

async function pruneBackupDirectoryFiles(dirHandle, wbBaseName, categoryPrefix, keepCount) {
  if (!dirHandle || !wbBaseName || !categoryPrefix || keepCount < 1) return;
  try {
    const expectedPrefix = `${wbBaseName}__backup__${categoryPrefix}`.toLowerCase();
    const matches = [];
    for await (const entry of dirHandle.values()) {
      if (entry.kind !== 'file') continue;
      const lower = entry.name.toLowerCase();
      if (lower.startsWith(expectedPrefix) && lower.endsWith('.xlsx')) {
        let lastModified = 0;
        try {
          const f = await entry.getFile();
          lastModified = f.lastModified || 0;
        } catch (_) { /* ignore */ }
        matches.push({ name: entry.name, lastModified });
      }
    }
    if (matches.length <= keepCount) return;
    matches.sort((a, b) => (b.lastModified - a.lastModified) || b.name.localeCompare(a.name));
    const toRemove = matches.slice(keepCount);
    for (const oldFile of toRemove) {
      try {
        await dirHandle.removeEntry(oldFile.name);
      } catch (_) { /* ignore */ }
    }
  } catch (err) {
    console.warn('Could not prune backup ring buffer:', err);
  }
}

async function createWorkbookBackupSnapshot(category = 'manual', { customTag = '', sourceBuffer = null, fileName = null, silent = true } = {}) {
  const targetName = fileName || (workingFileHandle ? workingFileHandle.name : '');
  if (!targetName) return null;

  const dirHandle = await resolveBackupsDirectoryHandle({ create: true });
  if (!dirHandle) return null;

  let buf = sourceBuffer;
  if (!buf && workingFileHandle) {
    try {
      const f = await workingFileHandle.getFile();
      buf = await f.arrayBuffer();
    } catch (_) {
      if (workbook) {
        buf = await serializeWorkbookBuffer();
      }
    }
  }
  if (!buf) return null;

  const wbBase = sanitizeBackupBaseName(targetName);
  const hashHex = await computeBufferSha256Hex(buf);
  const hashesMap = loadBackupHashesMap();
  const hashScopeKey = `${activeProfileId || DEFAULT_TRACKER_PROFILE_ID}::${wbBase.toLowerCase()}`;

  let backupFileName = '';
  let prunePrefix = '';
  let keepCount = BACKUP_PRE_ACTION_RETENTION;

  if (category === 'daily') {
    const dateStamp = getLocalDateStamp();
    backupFileName = `${wbBase}__backup__daily_${dateStamp}.xlsx`;
    prunePrefix = 'daily_';
    keepCount = BACKUP_DAILY_RETENTION;

    const prevDaily = hashesMap[hashScopeKey];
    if (prevDaily && prevDaily.hash === hashHex) {
      let existingFilePresent = false;
      try {
        await dirHandle.getFileHandle(prevDaily.fileName || backupFileName, { create: false });
        existingFilePresent = true;
      } catch (_) {
        existingFilePresent = false;
      }
      if (existingFilePresent) {
        return { skipped: true, reason: 'unchanged', fileName: prevDaily.fileName || backupFileName };
      }
    }
  } else if (category === 'pre-version') {
    const tag = String(customTag || 'pre-version').replace(/[^a-zA-Z0-9._-]+/g, '_');
    backupFileName = `${wbBase}__backup__${tag}_${getLocalDateTimeStamp()}.xlsx`;
    prunePrefix = 'pre-version';
    keepCount = BACKUP_PRE_VERSION_RETENTION;
  } else if (category === 'manual') {
    backupFileName = `${wbBase}__backup__manual_${getLocalDateTimeStamp()}.xlsx`;
    prunePrefix = 'manual_';
    keepCount = BACKUP_MANUAL_RETENTION;
  } else {
    const safeCat = String(category || 'pre-action').replace(/[^a-zA-Z0-9._-]+/g, '-');
    backupFileName = `${wbBase}__backup__${safeCat}_${getLocalDateTimeStamp()}.xlsx`;
    prunePrefix = `${safeCat}_`;
    keepCount = BACKUP_PRE_ACTION_RETENTION;
  }

  if (typeof window !== 'undefined') {
    window.__lastTrackerWorkbookWriteAt = Date.now();
  }
  try {
    const outHandle = await dirHandle.getFileHandle(backupFileName, { create: true });
    const writable = await outHandle.createWritable();
    await writable.write(buf);
    await writable.close();
    if (typeof window !== 'undefined') {
      window.__lastTrackerWorkbookWriteAt = Date.now();
    }

    if (category === 'daily') {
      hashesMap[hashScopeKey] = {
        date: getLocalDateStamp(),
        hash: hashHex,
        fileName: backupFileName
      };
      saveBackupHashesMap(hashesMap);
    }

    await pruneBackupDirectoryFiles(dirHandle, wbBase, prunePrefix, keepCount);
    return { skipped: false, fileName: backupFileName, hash: hashHex, size: buf.byteLength || 0 };
  } catch (err) {
    console.warn(`Backup snapshot (${category}) failed:`, err);
    if (!silent) {
      await showModalAlert({
        title: 'Backup Snapshot Error',
        message: 'Could not write backup snapshot: ' + err.message,
        variant: 'danger'
      });
    }
    return null;
  }
}

async function ensureDailyWorkbookBackup({ fileName = null, sourceBuffer = null } = {}) {
  return await createWorkbookBackupSnapshot('daily', { fileName, sourceBuffer, silent: true });
}

async function maybeCapturePreVersionUpgradeBackup(fileHandle) {
  if (!fileHandle) return null;
  const verMap = loadWorkbookLastVersionMap();
  const verKey = `${activeProfileId || DEFAULT_TRACKER_PROFILE_ID}::${String(fileHandle.name).trim().toLowerCase()}`;
  const sheetPrevVer = (activeWorkbookTrackerConfig && activeWorkbookTrackerConfig.appVersion)
    ? String(activeWorkbookTrackerConfig.appVersion).trim()
    : '';
  const recordedVer = verMap[verKey] || sheetPrevVer;
  const effectivePrevVer = recordedVer || 'pre-v1.20.0';
  if (effectivePrevVer === APP_VERSION) return null;

  try {
    const diskFile = await fileHandle.getFile();
    const diskBuf = await diskFile.arrayBuffer();
    const res = await createWorkbookBackupSnapshot('pre-version', {
      customTag: `pre-version_${effectivePrevVer}_to_${APP_VERSION}`,
      sourceBuffer: diskBuf,
      fileName: fileHandle.name,
      silent: true
    });
    verMap[verKey] = APP_VERSION;
    saveWorkbookLastVersionMap(verMap);
    return res;
  } catch (err) {
    console.warn('Pre-version upgrade backup skipped:', err);
    return null;
  }
}

function parseBackupEntryMetadata(fileName) {
  const m = String(fileName || '').match(/^(.*?)__backup__([a-z0-9._-]+)_(\d{4}-\d{2}-\d{2}(?:_\d{6})?)\.xlsx$/i);
  if (!m) {
    return {
      wbBase: sanitizeBackupBaseName(fileName),
      rawTag: 'snapshot',
      typeLabel: 'Snapshot',
      badgeClass: 'backup-manual',
      stampLabel: ''
    };
  }
  const wbBase = m[1];
  const rawTag = m[2].toLowerCase();
  const stampLabel = m[3].replace('_', ' ');
  let typeLabel = 'Snapshot';
  let badgeClass = 'backup-manual';
  if (rawTag === 'daily') {
    typeLabel = 'Daily';
    badgeClass = 'backup-daily';
  } else if (rawTag.startsWith('pre-version')) {
    typeLabel = 'Version Guard';
    badgeClass = 'backup-version';
  } else if (rawTag === 'pre-rollover') {
    typeLabel = 'Pre-Rollover';
    badgeClass = 'backup-action';
  } else if (rawTag === 'pre-delete') {
    typeLabel = 'Pre-Delete';
    badgeClass = 'backup-action';
  } else if (rawTag === 'pre-tab-delete') {
    typeLabel = 'Pre-Tab Delete';
    badgeClass = 'backup-action';
  } else if (rawTag === 'pre-restore') {
    typeLabel = 'Pre-Restore';
    badgeClass = 'backup-action';
  } else if (rawTag === 'manual') {
    typeLabel = 'Manual';
    badgeClass = 'backup-manual';
  }
  return { wbBase, rawTag, typeLabel, badgeClass, stampLabel };
}

function formatBackupFileSize(bytes) {
  const num = Number(bytes) || 0;
  if (num < 1024) return `${num} B`;
  if (num < 1024 * 1024) return `${(num / 1024).toFixed(1)} KB`;
  return `${(num / (1024 * 1024)).toFixed(2)} MB`;
}

let currentBackupEntriesCache = [];

async function scanBackupSnapshotsList() {
  const dirHandle = await resolveBackupsDirectoryHandle({ create: false });
  if (!dirHandle) {
    currentBackupEntriesCache = [];
    return [];
  }
  const list = [];
  for await (const entry of dirHandle.values()) {
    if (entry.kind !== 'file') continue;
    if (!entry.name.toLowerCase().endsWith('.xlsx') || entry.name.startsWith('~$')) continue;
    try {
      const f = await entry.getFile();
      const meta = parseBackupEntryMetadata(entry.name);
      list.push({
        name: entry.name,
        handle: entry,
        size: f.size || 0,
        lastModified: f.lastModified || 0,
        ...meta
      });
    } catch (_) { /* ignore unreadable */ }
  }
  list.sort((a, b) => (b.lastModified - a.lastModified) || b.name.localeCompare(a.name));
  currentBackupEntriesCache = list;
  return list;
}

function renderBackupRestoreTable() {
  if (!backupRestoreTableBody) return;
  const showAll = Boolean(chkBackupShowAllWorkbooks && chkBackupShowAllWorkbooks.checked);
  const activeBase = workingFileHandle ? sanitizeBackupBaseName(workingFileHandle.name).toLowerCase() : '';
  const visible = currentBackupEntriesCache.filter(item => {
    if (showAll || !activeBase) return true;
    return item.wbBase.toLowerCase() === activeBase;
  });

  if (backupListStatsText) {
    backupListStatsText.textContent = `${visible.length} of ${currentBackupEntriesCache.length} backup(s)`;
  }

  if (visible.length === 0) {
    backupRestoreTableBody.innerHTML =
      '<tr><td colspan="5" class="empty-table-cell">No backup snapshots found yet in <code>_Backups/</code>. Click <strong>📸 Snapshot Now</strong> or save changes to generate one automatically.</td></tr>';
    return;
  }

  backupRestoreTableBody.innerHTML = visible.map((item) => {
    const dtStr = item.lastModified
      ? new Date(item.lastModified).toLocaleString()
      : (item.stampLabel || 'Unknown');
    return `
      <tr>
        <td><span class="backup-type-badge ${item.badgeClass}">${escapeHtml(item.typeLabel)}</span></td>
        <td><code>${escapeHtml(item.name)}</code></td>
        <td style="white-space:nowrap;">${escapeHtml(dtStr)}</td>
        <td style="white-space:nowrap;">${escapeHtml(formatBackupFileSize(item.size))}</td>
        <td class="backup-actions-cell">
          <button type="button" class="btn-primary btn-sm btn-restore-backup" data-backup-name="${escapeHtml(item.name)}" title="Restore this snapshot over the active workbook (captures a Pre-Restore backup first)">⏪ Restore</button>
          <button type="button" class="btn-dock-secondary btn-sm btn-download-backup" data-backup-name="${escapeHtml(item.name)}" title="Download a copy of this backup .xlsx file">⬇️</button>
        </td>
      </tr>
    `;
  }).join('');
}

async function openBackupRestoreModal() {
  closeToolsMenu();
  if (!backupRestoreModal) return;
  if (!parentDirHandle && !backupsDirHandle) {
    return showModalAlert({
      title: 'Select Agent Folder First',
      message: 'Please connect your Agent Folder before viewing or restoring backups.'
    });
  }
  if (backupFolderBadge) {
    const bkpFolderLabel = backupsDirHandle
      ? `${backupsDirHandle.name}/`
      : `${parentDirHandle ? parentDirHandle.name : ''}/_Backups/`;
    backupFolderBadge.textContent = bkpFolderLabel;
  }
  if (backupRestoreSubtitle) {
    backupRestoreSubtitle.textContent = workingFileHandle
      ? `Snapshots for "${workingFileHandle.name}" (and folder history)`
      : 'Snapshots stored in _Backups/';
  }
  if (btnCaptureManualBackup) {
    btnCaptureManualBackup.disabled = !workingFileHandle;
  }
  backupRestoreModal.classList.add('open');
  if (backupRestoreTableBody) {
    backupRestoreTableBody.innerHTML = '<tr><td colspan="5" class="empty-table-cell">Scanning _Backups/...</td></tr>';
  }
  await scanBackupSnapshotsList();
  renderBackupRestoreTable();
}

async function restoreWorkbookFromBackupEntry(entry) {
  if (!entry || !entry.handle) return;
  if (typeof isLockedByOtherTab !== 'undefined' && isLockedByOtherTab) {
    if (typeof ensureActiveTabLockBeforeWrite === 'function') {
      await ensureActiveTabLockBeforeWrite('restore a workbook backup');
    }
    return;
  }

  const targetFileName = workingFileHandle
    ? workingFileHandle.name
    : `${entry.wbBase}.xlsx`;
  const confirmed = await showModalConfirm({
    title: '⏪ Restore Workbook from Backup?',
    badge: targetFileName,
    message:
      `Restore "${entry.name}" into "${targetFileName}"?\n\n` +
      `TrackerUI will capture a Pre-Restore safety snapshot of your current file first, then overwrite "${targetFileName}" and sync the (VIEW ONLY) mirror.`,
    confirmText: '⏪ Restore Backup Now',
    variant: 'danger'
  });
  if (!confirmed) return;

  const runRestore = async () => {
    try {
      const backupFile = await entry.handle.getFile();
      const backupBuf = await backupFile.arrayBuffer();

      let targetHandle = workingFileHandle;
      if (!targetHandle && parentDirHandle) {
        targetHandle = await parentDirHandle.getFileHandle(targetFileName, { create: true });
        workingFileHandle = targetHandle;
      }
      if (!targetHandle) {
        throw new Error('No target working file or Agent Folder available.');
      }

      // Safety snapshot before overwriting
      await createWorkbookBackupSnapshot('pre-restore', { fileName: targetHandle.name, silent: true });

      if (typeof window !== 'undefined') {
        window.__trackerDiskWriteInFlight = true;
        window.__lastTrackerWorkbookWriteAt = Date.now();
      }
      try {
        const writable = await targetHandle.createWritable();
        await writable.write(backupBuf);
        await writable.close();
        if (typeof window !== 'undefined') {
          window.__lastTrackerWorkbookWriteAt = Date.now();
        }
      } finally {
        if (typeof window !== 'undefined') {
          window.__trackerDiskWriteInFlight = false;
          window.__lastTrackerWorkbookWriteAt = Date.now();
        }
      }

      if (typeof scratchPendingEdits !== 'undefined') scratchPendingEdits.clear();
      if (typeof scratchPendingFills !== 'undefined') scratchPendingFills.clear();
      if (typeof scratchPendingColWidths !== 'undefined') scratchPendingColWidths.clear();
      const stagedKey = getStagedPrimarySaveIDBKey(targetHandle.name, activeProfileId);
      await deleteHandleFromIDB(stagedKey);
      clearPrimarySaveRetryUI();

      if (backupRestoreModal) backupRestoreModal.classList.remove('open');
      await scanDirectoryAndLoadWorkbooks(targetHandle.name);
      if (typeof writeJsonViewOnlyMirror === 'function' && isActiveProfileJsonMirrorEnabled()) {
        await writeJsonViewOnlyMirror().catch(() => {});
      }
      showToast(`✅ Restored "${targetHandle.name}" from "${entry.name}".`, 'success');
    } catch (err) {
      console.error('Restore backup error:', err);
      await showModalAlert({
        title: 'Backup Restore Error',
        message: 'Could not restore backup: ' + err.message,
        variant: 'danger'
      });
    }
  };

  if (typeof saveWorkbookMutexPromise === 'undefined') {
    return runRestore();
  }
  const nextPromise = saveWorkbookMutexPromise.then(runRestore, runRestore);
  saveWorkbookMutexPromise = nextPromise.catch(() => {});
  return nextPromise;
}

if (btnOpenBackupRestore) {
  btnOpenBackupRestore.addEventListener('click', openBackupRestoreModal);
}
if (btnCloseBackupRestore) {
  btnCloseBackupRestore.addEventListener('click', () => {
    if (backupRestoreModal) backupRestoreModal.classList.remove('open');
  });
}
if (backupRestoreModal) {
  backupRestoreModal.addEventListener('click', (e) => {
    if (e.target === backupRestoreModal) backupRestoreModal.classList.remove('open');
  });
}
if (btnRefreshBackupList) {
  btnRefreshBackupList.addEventListener('click', async () => {
    await scanBackupSnapshotsList();
    renderBackupRestoreTable();
  });
}
if (chkBackupShowAllWorkbooks) {
  chkBackupShowAllWorkbooks.addEventListener('change', renderBackupRestoreTable);
}
if (btnCaptureManualBackup) {
  btnCaptureManualBackup.addEventListener('click', async () => {
    if (!workingFileHandle) return;
    btnCaptureManualBackup.disabled = true;
    try {
      const buf = workbook ? await serializeWorkbookBuffer() : null;
      const res = await createWorkbookBackupSnapshot('manual', {
        fileName: workingFileHandle.name,
        sourceBuffer: buf,
        silent: false
      });
      if (res && res.fileName) {
        await scanBackupSnapshotsList();
        renderBackupRestoreTable();
        showToast(`📸 Captured snapshot "${res.fileName}".`, 'success');
      }
    } finally {
      btnCaptureManualBackup.disabled = !workingFileHandle;
    }
  });
}
if (backupRestoreTableBody) {
  backupRestoreTableBody.addEventListener('click', async (e) => {
    const restoreBtn = e.target.closest('.btn-restore-backup');
    if (restoreBtn && restoreBtn.dataset.backupName) {
      const found = currentBackupEntriesCache.find(x => x.name === restoreBtn.dataset.backupName);
      if (found) await restoreWorkbookFromBackupEntry(found);
      return;
    }
    const dlBtn = e.target.closest('.btn-download-backup');
    if (dlBtn && dlBtn.dataset.backupName) {
      const found = currentBackupEntriesCache.find(x => x.name === dlBtn.dataset.backupName);
      if (found && found.handle) {
        try {
          const f = await found.handle.getFile();
          const url = URL.createObjectURL(f);
          const a = document.createElement('a');
          a.href = url;
          a.download = found.name;
          document.body.appendChild(a);
          a.click();
          a.remove();
          setTimeout(() => URL.revokeObjectURL(url), 5000);
        } catch (err) {
          showToast('Could not download backup: ' + err.message, 'danger');
        }
      }
    }
  });
}

const STATE_SNAPSHOT_EXCLUDED_KEYS = new Set([
  'trackerui_instance_heartbeat_v1',
  'trackerui_instance_takeover_v1'
]);

let agentStateSnapshotTimer = null;
let wipedStatePromptShownInSession = false;

// --- Automated Chrome-Wipe _State/ Snapshot & Plain-English Recovery ---
function collectTrackerUiLocalStorageSnapshot() {
  const snap = {};
  try {
    for (let i = 0; i < localStorage.length; i++) {
      const k = localStorage.key(i);
      if (k && k.startsWith('trackerui_') && !STATE_SNAPSHOT_EXCLUDED_KEYS.has(k)) {
        snap[k] = localStorage.getItem(k);
      }
    }
  } catch (_) { /* ignore */ }
  return snap;
}

async function resolveAgentStateDirHandle({ create = false } = {}) {
  const wbOwner = (workbook && workingFileHandle && typeof resolveActiveWorkbookOwnerIdentity === 'function')
    ? resolveActiveWorkbookOwnerIdentity()
    : null;
  const dirOwner = (parentDirHandle && typeof inferExplicitAgentFromFolderName === 'function')
    ? inferExplicitAgentFromFolderName(parentDirHandle.name)
    : '';
  const isForeignDir = Boolean(
    (wbOwner && wbOwner.isForeignWorkbook) ||
    (dirOwner && agentIdentity && agentIdentity.agentName && typeof normalizeAgentNameKey === 'function' && normalizeAgentNameKey(dirOwner) !== normalizeAgentNameKey(agentIdentity.agentName))
  );

  if (parentDirHandle && !isForeignDir) {
    try {
      return await parentDirHandle.getDirectoryHandle('_State', { create });
    } catch (_) { /* ignore */ }
  }
  if (teamRootDirHandle) {
    try {
      const safeAgentFolder = ((agentIdentity && agentIdentity.agentName) || 'DefaultAgent')
        .replace(/[<>:"/\\|?*]+/g, '_')
        .trim() || 'DefaultAgent';
      const agentsDir = await teamRootDirHandle.getDirectoryHandle('Agents', { create });
      const agentDir = await agentsDir.getDirectoryHandle(safeAgentFolder, { create });
      return await agentDir.getDirectoryHandle('_State', { create });
    } catch (_) { /* ignore */ }
  }
  return null;
}

async function writeAgentPrivateStateSnapshot({ silent = true } = {}) {
  const stateDir = await resolveAgentStateDirHandle({ create: true });
  if (!stateDir) return false;
  const agentUuid = (agentIdentity && UUID_REGEX.test(agentIdentity.agentUuid || ''))
    ? agentIdentity.agentUuid.toLowerCase()
    : generateTrackingGuid();
  const payload = {
    schemaVersion: 'trackerui.state.v1',
    ledgerId: getEffectiveActiveLedgerId(),
    exportedAt: new Date().toISOString(),
    appVersion: APP_VERSION,
    agentIdentity: {
      agentUuid,
      agentName: (agentIdentity && agentIdentity.agentName) || '',
      role: (agentIdentity && agentIdentity.role) || 'agent',
      defaultView: (agentIdentity && agentIdentity.defaultView) || 'daily-tracker'
    },
    localStorageSnapshot: collectTrackerUiLocalStorageSnapshot(),
    directoryDescriptors: buildWorkspaceDirectoryDescriptors()
  };

  try {
    if (typeof window !== 'undefined') {
      window.__lastTrackerWorkbookWriteAt = Date.now();
    }
    const fh = await stateDir.getFileHandle(`state_${agentUuid}.json`, { create: true });
    const writable = await fh.createWritable();
    await writable.write(JSON.stringify(payload, null, 2));
    await writable.close();
    if (typeof window !== 'undefined') {
      window.__lastTrackerWorkbookWriteAt = Date.now();
    }
    if (!silent) {
      showToast('Saved personal settings snapshot to _State/.', 'success');
    }
    return true;
  } catch (err) {
    if (!silent) {
      showToast('Could not write _State/ snapshot: ' + err.message, 'warning');
    }
    return false;
  }
}

function scheduleAgentPrivateStateSnapshot() {
  if (agentStateSnapshotTimer) clearTimeout(agentStateSnapshotTimer);
  agentStateSnapshotTimer = setTimeout(() => {
    agentStateSnapshotTimer = null;
    writeAgentPrivateStateSnapshot({ silent: true }).catch(() => {});
  }, 1200);
}

async function findNewestStateSnapshotInDirectory(baseDirHandle) {
  if (!baseDirHandle) return null;
  const candidates = [];

  const scanStateDir = async (dir) => {
    try {
      for await (const entry of dir.values()) {
        if (entry.kind === 'file' && /^state_.*\.json$/i.test(entry.name)) {
          const file = await entry.getFile();
          const parsed = JSON.parse(await file.text());
          if (parsed && parsed.schemaVersion === 'trackerui.state.v1' && parsed.localStorageSnapshot) {
            candidates.push({
              name: entry.name,
              lastModified: file.lastModified || Date.parse(parsed.exportedAt || '') || 0,
              payload: parsed
            });
          }
        }
      }
    } catch (_) { /* ignore */ }
  };

  try {
    const directState = await baseDirHandle.getDirectoryHandle('_State', { create: false });
    await scanStateDir(directState);
  } catch (_) { /* no direct _State */ }

  if (candidates.length === 0) {
    try {
      const agentsDir = await baseDirHandle.getDirectoryHandle('Agents', { create: false });
      for await (const agentEntry of agentsDir.values()) {
        if (agentEntry.kind === 'directory') {
          try {
            const subState = await agentEntry.getDirectoryHandle('_State', { create: false });
            await scanStateDir(subState);
          } catch (_) { /* ignore */ }
        }
      }
    } catch (_) { /* no Agents dir */ }
  }

  candidates.sort((a, b) => b.lastModified - a.lastModified);
  return candidates[0] || null;
}

function applyRestoredStateSnapshotPayload(payload) {
  if (!payload || typeof payload !== 'object') return false;
  const snapMap = payload.localStorageSnapshot;
  if (snapMap && typeof snapMap === 'object') {
    Object.entries(snapMap).forEach(([k, v]) => {
      if (k && k.startsWith('trackerui_') && !STATE_SNAPSHOT_EXCLUDED_KEYS.has(k) && typeof v === 'string') {
        try {
          localStorage.setItem(k, v);
        } catch (_) { /* ignore */ }
      }
    });
  }

  if (payload.agentIdentity && typeof saveAgentIdentity === 'function') {
    saveAgentIdentity(payload.agentIdentity);
  }
  if (typeof loadSavedTrackerProfiles === 'function') {
    trackerProfiles = loadSavedTrackerProfiles();
  }
  schemaOverridesStore = loadSavedJsonMapFromStorage(SCHEMA_OVERRIDES_STORAGE_KEY);
  actionCategoryOverridesStore = normalizeActionCategoryOverridesMap(
    loadSavedJsonMapFromStorage(ACTION_CATEGORY_OVERRIDES_STORAGE_KEY)
  );
  formLayoutsStore = loadSavedJsonMapFromStorage(FORM_LAYOUTS_STORAGE_KEY);
  tableColWidthsStore = loadSavedJsonMapFromStorage(TABLE_COL_WIDTHS_STORAGE_KEY);
  rowFlagsStore = loadSavedJsonMapFromStorage(ROW_FLAGS_STORAGE_KEY);
  rowLastAccessedStore = loadSavedJsonMapFromStorage(ROW_LAST_ACCESSED_STORAGE_KEY);

  const savedSurfaceTheme = localStorage.getItem(SURFACE_THEME_STORAGE_KEY);
  if (savedSurfaceTheme && typeof setSurfaceTheme === 'function') {
    setSurfaceTheme(savedSurfaceTheme, { persist: false, announce: false });
  }
  const savedAccentHex = localStorage.getItem(CUSTOM_ACCENT_HEX_STORAGE_KEY);
  const savedAccentPalette = localStorage.getItem(ACCENT_PALETTE_STORAGE_KEY);
  if (savedAccentPalette === 'custom' && savedAccentHex && typeof setCustomAccentHex === 'function') {
    setCustomAccentHex(savedAccentHex, { persist: false });
  } else if (savedAccentPalette && typeof setAccentPalette === 'function') {
    setAccentPalette(savedAccentPalette, { persist: false, announce: false });
  }
  const savedTheme = localStorage.getItem(THEME_STORAGE_KEY);
  if (savedTheme && typeof setThemePreference === 'function') {
    setThemePreference(savedTheme, { persist: false, announce: false });
  }
  const savedFont = parseInt(localStorage.getItem(FONT_SCALE_STORAGE_KEY) || '100', 10);
  if (Number.isFinite(savedFont) && typeof applyFontScaleToDOM === 'function') {
    applyFontScaleToDOM(savedFont, { persist: false });
  }
  setAutoReconnectPreference(localStorage.getItem(AUTO_RECONNECT_STORAGE_KEY) !== 'false');
  if (typeof setHideCompletedPreference === 'function') {
    setHideCompletedPreference(localStorage.getItem(HIDE_COMPLETED_STORAGE_KEY) === 'true', { persist: false });
  }
  if (typeof setHideUuidKeyPreference === 'function') {
    setHideUuidKeyPreference(localStorage.getItem(HIDE_UUID_KEY_STORAGE_KEY) === 'true', { persist: false });
  }
  if (typeof setInverseListOrderPreference === 'function') {
    setInverseListOrderPreference(localStorage.getItem(INVERSE_LIST_STORAGE_KEY) === 'true', { persist: false });
  }
  if (typeof setKeepNewRequestOnEnterPreference === 'function') {
    setKeepNewRequestOnEnterPreference(localStorage.getItem(KEEP_NEW_REQUEST_ON_ENTER_STORAGE_KEY) === 'true', { persist: false });
  }
  syncMirrorCopyCheckboxUI();
  if (typeof syncWorkspaceTabsUI === 'function') syncWorkspaceTabsUI();
  if (typeof applySavedTrackerTableColumnWidths === 'function') applySavedTrackerTableColumnWidths();
  return true;
}

async function checkAndOfferBrowserWipeStateRestore(baseDirHandle, { forcePrompt = false } = {}) {
  if (!baseDirHandle) return false;
  if (!forcePrompt) {
    if (wipedStatePromptShownInSession) return false;
    const hasLocalIdentity = Boolean(localStorage.getItem(AGENT_IDENTITY_STORAGE_KEY));
    const hasAgentName = Boolean(agentIdentity && agentIdentity.agentName);
    if (hasLocalIdentity && hasAgentName) return false;
  }

  const newest = await findNewestStateSnapshotInDirectory(baseDirHandle);
  if (!newest || !newest.payload) {
    if (forcePrompt) {
      await showModalAlert({
        title: 'No Saved Settings Backup Found',
        message: 'No settings backup file (state_*.json) was found inside _State/ for this folder yet.'
      });
    }
    return false;
  }

  wipedStatePromptShownInSession = true;
  const savedAgentName = (newest.payload.agentIdentity && newest.payload.agentIdentity.agentName) || 'Your Profile';
  const savedAtLabel = newest.payload.exportedAt
    ? new Date(newest.payload.exportedAt).toLocaleString()
    : new Date(newest.lastModified).toLocaleString();

  const confirmed = await showModalConfirm({
    title: '🔄 Restore Your Saved TrackerUI Settings?',
    badge: 'Settings Backup Found',
    message:
      `It looks like your browser data was recently cleared or you're signing in on a new computer.\n\n` +
      `Don't worry — your Excel workbooks are completely safe. We found a backup of your personal TrackerUI settings:\n\n` +
      `• Profile: ${savedAgentName}\n` +
      `• Saved: ${savedAtLabel}\n\n` +
      `Restore your Agent Name, column layout, and preferences now?`,
    confirmText: '✅ Restore My Settings',
    cancelText: 'Skip for Now'
  });
  if (!confirmed) return false;

  applyRestoredStateSnapshotPayload(newest.payload);
  if (workbook && workingFileHandle) {
    await loadWorkbookFromDisk(sheetSelect ? sheetSelect.value : null, { skipStagedRecoveryCheck: true });
  }
  showToast(`✅ Restored personal settings for ${savedAgentName}.`, 'success');
  return true;
}

if (typeof btnRestoreBrowserState !== 'undefined' && btnRestoreBrowserState) {
  btnRestoreBrowserState.addEventListener('click', async () => {
    closeToolsMenu();
    const targetDir = parentDirHandle || teamRootDirHandle;
    if (!targetDir) return;
    await checkAndOfferBrowserWipeStateRestore(targetDir, { forcePrompt: true });
  });
}
