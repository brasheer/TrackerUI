// ============================================================================
// workbook-io.js — Folder Handles (IndexedDB), Workbook Discovery, OpenXML
//                  Archive Repair, ExcelJS Load/Save, Mirror Auto-Retry,
//                  Schema Bootstrapping, Daily Tab CRUD & Account Auto-Fill
// ============================================================================

// --- INDEXEDDB DIRECTORY HANDLE & SETTINGS PERSISTENCE ---
function openHandleDB() {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open(IDB_NAME, 1);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(IDB_STORE)) {
        db.createObjectStore(IDB_STORE);
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

async function saveHandleToIDB(key, value) {
  try {
    const db = await openHandleDB();
    await new Promise((resolve, reject) => {
      const tx = db.transaction(IDB_STORE, 'readwrite');
      tx.objectStore(IDB_STORE).put(value, key);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
  } catch (err) {
    console.warn(`Could not persist (${key}) in IndexedDB:`, err);
  }
}

async function getHandleFromIDB(key) {
  try {
    const db = await openHandleDB();
    return await new Promise((resolve, reject) => {
      const tx = db.transaction(IDB_STORE, 'readonly');
      const req = tx.objectStore(IDB_STORE).get(key);
      req.onsuccess = () => resolve(req.result || null);
      req.onerror = () => reject(req.error);
    });
  } catch (err) {
    console.warn(`Could not read (${key}) from IndexedDB:`, err);
    return null;
  }
}

async function deleteHandleFromIDB(key) {
  try {
    const db = await openHandleDB();
    await new Promise((resolve, reject) => {
      const tx = db.transaction(IDB_STORE, 'readwrite');
      tx.objectStore(IDB_STORE).delete(key);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
  } catch (err) {
    console.warn(`Could not delete (${key}) from IndexedDB:`, err);
  }
}

function getProfileIDBKeys(profileId = activeProfileId) {
  if (!profileId || profileId === DEFAULT_TRACKER_PROFILE_ID) {
    return {
      agentKey: IDB_AGENT_KEY,
      supervisorKey: IDB_SUPERVISOR_KEY,
      templatesKey: IDB_TEMPLATES_KEY,
      backupsKey: IDB_BACKUPS_KEY,
      teamRootKey: IDB_TEAM_ROOT_KEY,
      lastWbKey: IDB_LAST_WORKBOOK_KEY
    };
  }
  const prefix = `profile::${profileId}::`;
  return {
    agentKey: `${prefix}agentFolderHandle`,
    supervisorKey: `${prefix}supervisorFolderHandle`,
    templatesKey: `${prefix}templatesFolderHandle`,
    backupsKey: `${prefix}backupsFolderHandle`,
    teamRootKey: `${prefix}teamRootFolderHandle`,
    lastWbKey: `${prefix}lastActiveWorkbookName`
  };
}

function getStagedPrimarySaveIDBKey(workbookName, profileId = activeProfileId) {
  return `stagedPrimarySave::${profileId || DEFAULT_TRACKER_PROFILE_ID}::${String(workbookName || '').trim()}`;
}

function getActiveTrackerProfile() {
  let found = trackerProfiles.find(p => p.id === activeProfileId);
  if (!found) {
    found = trackerProfiles[0] || {
      id: DEFAULT_TRACKER_PROFILE_ID,
      name: 'Daily Tracker',
      mirrorEnabled: true,
      jsonMirrorEnabled: true,
      ledgerId: '',
      ledgerName: ''
    };
    activeProfileId = found.id;
  }
  return found;
}

function isActiveProfileMirrorEnabled() {
  const prof = getActiveTrackerProfile();
  return prof ? prof.mirrorEnabled !== false : true;
}

function isActiveProfileJsonMirrorEnabled() {
  const prof = getActiveTrackerProfile();
  return prof ? prof.jsonMirrorEnabled !== false : true;
}

function persistTrackerProfiles() {
  try {
    localStorage.setItem(TRACKER_PROFILES_STORAGE_KEY, JSON.stringify(trackerProfiles));
    localStorage.setItem(ACTIVE_PROFILE_STORAGE_KEY, activeProfileId);
  } catch (err) {
    console.warn('Could not persist tracker profiles:', err);
  }
}

function syncMirrorCopyCheckboxUI() {
  if (chkEnableMirrorCopy) {
    chkEnableMirrorCopy.checked = isActiveProfileMirrorEnabled();
  }
  if (typeof chkEnableJsonMirrorCopy !== 'undefined' && chkEnableJsonMirrorCopy) {
    chkEnableJsonMirrorCopy.checked = isActiveProfileJsonMirrorEnabled();
  }
}

if (chkEnableMirrorCopy) {
  syncMirrorCopyCheckboxUI();
  chkEnableMirrorCopy.addEventListener('change', async (e) => {
    const prof = getActiveTrackerProfile();
    if (!prof) return;
    prof.mirrorEnabled = Boolean(e.target.checked);
    persistTrackerProfiles();
    if (!prof.mirrorEnabled) {
      clearMirrorRetryState();
    }
    updateFilePathsBarUI();
    updateStatusBarTelemetry();
    if (prof.mirrorEnabled && workbook && workingFileHandle) {
      try {
        const buf = await serializeWorkbookBuffer();
        await attemptMirrorWrite(buf, false);
      } catch (_) { /* ignore */ }
    } else {
      showToast(
        prof.mirrorEnabled
          ? `Enabled legacy (VIEW ONLY).xlsx mirroring for "${prof.name}".`
          : `Disabled legacy (VIEW ONLY).xlsx mirroring for "${prof.name}" (JSON mirror & working file still save).`,
        'info'
      );
    }
  });
}

if (typeof chkEnableJsonMirrorCopy !== 'undefined' && chkEnableJsonMirrorCopy) {
  syncMirrorCopyCheckboxUI();
  chkEnableJsonMirrorCopy.addEventListener('change', async (e) => {
    const prof = getActiveTrackerProfile();
    if (!prof) return;
    prof.jsonMirrorEnabled = Boolean(e.target.checked);
    persistTrackerProfiles();
    updateFilePathsBarUI();
    updateStatusBarTelemetry();
    if (prof.jsonMirrorEnabled && workbook && workingFileHandle && typeof writeJsonViewOnlyMirror === 'function') {
      await writeJsonViewOnlyMirror().catch(() => {});
    }
    showToast(
      prof.jsonMirrorEnabled
        ? `Enabled lock-free JSON mirroring (_ViewOnly_JSON/) for "${prof.name}".`
        : `Disabled JSON mirroring (_ViewOnly_JSON/) for "${prof.name}".`,
      'info'
    );
  });
}

function setAutoReconnectPreference(enabled) {
  autoReconnectEnabled = Boolean(enabled);
  localStorage.setItem(AUTO_RECONNECT_STORAGE_KEY, autoReconnectEnabled ? 'true' : 'false');
  if (chkAutoReconnect) chkAutoReconnect.checked = autoReconnectEnabled;
}

if (chkAutoReconnect) {
  chkAutoReconnect.checked = autoReconnectEnabled;
  chkAutoReconnect.addEventListener('change', (e) => {
    setAutoReconnectPreference(e.target.checked);
    showToast(
      autoReconnectEnabled
        ? '⚡ Auto-Reconnect on Startup enabled.'
        : 'Auto-Reconnect on Startup disabled.',
      'info'
    );
  });
}

function setReconnectButtonText(text) {
  if (reconnectBtnLabel) {
    reconnectBtnLabel.textContent = text;
  } else if (btnReconnect) {
    btnReconnect.textContent = text;
  }
}

function updateAgentDirUI() {
  const setLabel = (txt) => {
    if (agentDirLabel) agentDirLabel.textContent = txt;
    else menuSelectAgentFolder.textContent = txt;
  };
  if (parentDirHandle) {
    setLabel(`Tracker Folder: ${parentDirHandle.name}`);
    menuSelectAgentFolder.classList.add('custom-active');
    if (btnResetAgentDir) btnResetAgentDir.style.display = 'inline-block';
  } else if (cachedDirHandle) {
    setLabel(`Reconnect Tracker: ${cachedDirHandle.name}`);
    menuSelectAgentFolder.classList.add('custom-active');
    if (btnResetAgentDir) btnResetAgentDir.style.display = 'inline-block';
  } else {
    setLabel('Tracker Workbooks Folder...');
    menuSelectAgentFolder.classList.remove('custom-active');
    if (btnResetAgentDir) btnResetAgentDir.style.display = 'none';
  }
  updateFilePathsBarUI();
  updateStatusBarTelemetry();
  if (typeof syncQueue4ActionStates === 'function') syncQueue4ActionStates();
}

function updateSupervisorDirUI() {
  const setLabel = (txt) => {
    if (supervisorDirLabel) supervisorDirLabel.textContent = txt;
    else btnSupervisorDir.textContent = txt;
  };
  if (supervisorDirHandle) {
    setLabel(`Supervisor Folder: ${supervisorDirHandle.name}`);
    btnSupervisorDir.title = `Saving (VIEW ONLY).xlsx copies to "${supervisorDirHandle.name}". Click to change folder.`;
    btnSupervisorDir.classList.add('custom-active');
    btnResetSupervisorDir.style.display = 'inline-block';
  } else if (cachedSupervisorDirHandle) {
    setLabel(`Reconnect Supervisor: ${cachedSupervisorDirHandle.name}`);
    btnSupervisorDir.title = `Click to reconnect saved Supervisor folder "${cachedSupervisorDirHandle.name}"`;
    btnSupervisorDir.classList.add('custom-active');
    btnResetSupervisorDir.style.display = 'inline-block';
  } else {
    setLabel('Supervisor Folder: Same as Agent');
    btnSupervisorDir.title = 'Select a custom folder where (VIEW ONLY).xlsx copies are saved';
    btnSupervisorDir.classList.remove('custom-active');
    btnResetSupervisorDir.style.display = 'none';
  }
  updateFilePathsBarUI();
  updateStatusBarTelemetry();
  if (typeof syncQueue4ActionStates === 'function') syncQueue4ActionStates();
}

function updateTemplatesDirUI() {
  const setLabel = (txt) => {
    if (templatesDirLabel) templatesDirLabel.textContent = txt;
    else btnTemplatesDir.textContent = txt;
  };
  if (templatesDirHandle) {
    const countSuffix = availableTemplates.length > 0 ? ` (${availableTemplates.length})` : '';
    setLabel(`Templates Folder: ${templatesDirHandle.name}${countSuffix}`);
    btnTemplatesDir.title = `Using templates from "${templatesDirHandle.name}". Click to change folder.`;
    btnTemplatesDir.classList.add('custom-active');
    btnResetTemplatesDir.style.display = 'inline-block';
  } else if (cachedTemplatesDirHandle) {
    setLabel(`Reconnect Templates: ${cachedTemplatesDirHandle.name}`);
    btnTemplatesDir.title = `Click to reconnect saved Templates folder "${cachedTemplatesDirHandle.name}"`;
    btnTemplatesDir.classList.add('custom-active');
    btnResetTemplatesDir.style.display = 'inline-block';
  } else {
    setLabel('Templates Folder: Built-in Default');
    btnTemplatesDir.title = 'Select folder containing master .xlsx templates for new monthly workbooks';
    btnTemplatesDir.classList.remove('custom-active');
    btnResetTemplatesDir.style.display = 'none';
  }
  updateFilePathsBarUI();
  updateStatusBarTelemetry();
  if (typeof syncQueue4ActionStates === 'function') syncQueue4ActionStates();
}

function updateFilePathsBarUI() {
  const agentFolderName = parentDirHandle
    ? parentDirHandle.name
    : (cachedDirHandle ? `${cachedDirHandle.name} (cached)` : null);

  const supFolderName = supervisorDirHandle
    ? supervisorDirHandle.name
    : (cachedSupervisorDirHandle
        ? `${cachedSupervisorDirHandle.name} (cached)`
        : (parentDirHandle ? parentDirHandle.name : (cachedDirHandle ? `${cachedDirHandle.name} (cached)` : null)));

  const wbName = workingFileHandle
    ? workingFileHandle.name
    : (lastSavedWorkbookName || null);

  const mirrorEnabled = isActiveProfileMirrorEnabled();

  if (menuSelectAgentFolder) {
    if (parentDirHandle && workingFileHandle) {
      menuSelectAgentFolder.title = `Active Tracker: ${parentDirHandle.name}\\${workingFileHandle.name}`;
    } else if (agentFolderName && wbName) {
      menuSelectAgentFolder.title = `Tracker: ${agentFolderName}\\${wbName}`;
    } else {
      menuSelectAgentFolder.title = 'Select folder containing current monthly tracker workbooks';
    }
  }

  if (btnSupervisorDir) {
    if (!mirrorEnabled) {
      btnSupervisorDir.title = 'View-Only mirror disabled for this tracker tab';
    } else if ((supervisorDirHandle || parentDirHandle) && workingFileHandle) {
      const mirrorDir = supervisorDirHandle ? supervisorDirHandle.name : parentDirHandle.name;
      const mirrorFile = workingFileHandle.name.replace(/\.xlsx$/i, '') + ' (VIEW ONLY).xlsx';
      btnSupervisorDir.title = `View-Only Mirror: ${mirrorDir}\\${mirrorFile}`;
    } else if (supFolderName && wbName) {
      const mirrorFile = wbName.replace(/\.xlsx$/i, '') + ' (VIEW ONLY).xlsx';
      btnSupervisorDir.title = `View-Only Mirror: ${supFolderName}\\${mirrorFile}`;
    } else {
      btnSupervisorDir.title = 'Select folder where (VIEW ONLY).xlsx copies are saved';
    }
  }

  const canOpenViewOnly = Boolean(mirrorEnabled && (parentDirHandle || supervisorDirHandle) && workingFileHandle);
  if (btnOpenViewOnly) {
    btnOpenViewOnly.style.display = canOpenViewOnly ? 'inline-block' : 'none';
  }
  if (menuOpenViewOnly) {
    menuOpenViewOnly.disabled = !canOpenViewOnly;
  }
  syncMirrorCopyCheckboxUI();
}

async function scanTemplatesDirectory() {
  availableTemplates = [];
  if (!templatesDirHandle) {
    updateTemplatesDirUI();
    return;
  }
  try {
    for await (const entry of templatesDirHandle.values()) {
      if (entry.kind !== 'file') continue;
      const name = entry.name;
      const lower = name.toLowerCase();
      if (lower.endsWith('.xlsx') && !name.startsWith('~$') && !lower.endsWith('(view only).xlsx') && !/__backup__/i.test(name)) {
        const f = await entry.getFile();
        availableTemplates.push({
          name,
          handle: entry,
          lastModified: f.lastModified
        });
      }
    }
    availableTemplates.sort((a, b) => a.name.localeCompare(b.name));
  } catch (err) {
    console.warn('Could not scan templates directory:', err);
  }
  updateTemplatesDirUI();
}

async function attemptReconnectFolders({ requestPermissionIfNeeded = true, silent = false } = {}) {
  if (!cachedDirHandle) return false;
  try {
    let perm = await cachedDirHandle.queryPermission({ mode: 'readwrite' });
    if (perm !== 'granted' && requestPermissionIfNeeded) {
      perm = await cachedDirHandle.requestPermission({ mode: 'readwrite' });
    }
    if (perm !== 'granted') {
      return false;
    }

    parentDirHandle = cachedDirHandle;
    autoReconnectGesturePending = false;
    btnReconnect.style.display = 'none';
    btnLinkFile.style.display = 'none';
    btnNewWorkbook.disabled = false;
    if (btnOpenBackupRestore) btnOpenBackupRestore.disabled = false;

    if (cachedSupervisorDirHandle && !supervisorDirHandle) {
      try {
        let supPerm = await cachedSupervisorDirHandle.queryPermission({ mode: 'readwrite' });
        if (supPerm !== 'granted' && requestPermissionIfNeeded) {
          supPerm = await cachedSupervisorDirHandle.requestPermission({ mode: 'readwrite' });
        }
        if (supPerm === 'granted') {
          supervisorDirHandle = cachedSupervisorDirHandle;
        }
      } catch (supErr) {
        console.warn('Could not reconnect supervisor folder:', supErr);
      }
    }

    if (cachedTemplatesDirHandle && !templatesDirHandle) {
      try {
        let tplPerm = await cachedTemplatesDirHandle.queryPermission({ mode: 'read' });
        if (tplPerm !== 'granted' && requestPermissionIfNeeded) {
          tplPerm = await cachedTemplatesDirHandle.requestPermission({ mode: 'read' });
        }
        if (tplPerm === 'granted') {
          templatesDirHandle = cachedTemplatesDirHandle;
          await scanTemplatesDirectory();
        }
      } catch (tplErr) {
        console.warn('Could not reconnect templates folder:', tplErr);
      }
    }

    if (cachedBackupsDirHandle && !backupsDirHandle) {
      try {
        let bkpPerm = await cachedBackupsDirHandle.queryPermission({ mode: 'readwrite' });
        if (bkpPerm !== 'granted' && requestPermissionIfNeeded) {
          bkpPerm = await cachedBackupsDirHandle.requestPermission({ mode: 'readwrite' });
        }
        if (bkpPerm === 'granted') {
          backupsDirHandle = cachedBackupsDirHandle;
        }
      } catch (bkpErr) {
        console.warn('Could not reconnect backups folder:', bkpErr);
      }
    }

    if (cachedTeamRootDirHandle && !teamRootDirHandle) {
      try {
        let trPerm = await cachedTeamRootDirHandle.queryPermission({ mode: 'readwrite' });
        if (trPerm !== 'granted' && requestPermissionIfNeeded) {
          trPerm = await cachedTeamRootDirHandle.requestPermission({ mode: 'readwrite' });
        }
        if (trPerm === 'granted') {
          teamRootDirHandle = cachedTeamRootDirHandle;
        }
      } catch (trErr) {
        console.warn('Could not reconnect team root folder:', trErr);
      }
    }

    if (typeof checkAndLoadStartupWorkspaceConfigJson === 'function') {
      await checkAndLoadStartupWorkspaceConfigJson({ fromHandle: parentDirHandle });
    }
    if (typeof ensureOrReadLedgerManifest === 'function' && teamRootDirHandle) {
      await ensureOrReadLedgerManifest(teamRootDirHandle, { createIfMissing: false });
    }
    if (typeof checkAndOfferBrowserWipeStateRestore === 'function') {
      await checkAndOfferBrowserWipeStateRestore(parentDirHandle || teamRootDirHandle);
    }

    updateAgentDirUI();
    updateSupervisorDirUI();
    updateTemplatesDirUI();

    await scanDirectoryAndLoadWorkbooks(lastSavedWorkbookName);
    if (typeof refreshSharedQueueBadgeCount === 'function') {
      refreshSharedQueueBadgeCount().catch(() => {});
    }
    if (typeof applyAgentDefaultViewOnStartup === 'function') {
      applyAgentDefaultViewOnStartup();
    }
    return true;
  } catch (err) {
    if (!silent) {
      console.error('Reconnect folder error:', err);
      await showModalAlert({
        title: 'Could Not Reconnect Folder',
        message: err.message
      });
    }
    return false;
  }
}

async function initCachedDirectoryHandles() {
  syncMirrorCopyCheckboxUI();
  if (typeof syncWorkspaceTabsUI === 'function') {
    syncWorkspaceTabsUI();
  }
  if (!('indexedDB' in window)) return;
  const idbKeys = getProfileIDBKeys(activeProfileId);
  const [savedAgentHandle, savedSupHandle, savedTplHandle, savedBackupsHandle, savedTeamRootHandle, savedWbName] = await Promise.all([
    getHandleFromIDB(idbKeys.agentKey),
    getHandleFromIDB(idbKeys.supervisorKey),
    getHandleFromIDB(idbKeys.templatesKey),
    getHandleFromIDB(idbKeys.backupsKey),
    getHandleFromIDB(idbKeys.teamRootKey),
    getHandleFromIDB(idbKeys.lastWbKey)
  ]);

  if (savedWbName && typeof savedWbName === 'string') {
    lastSavedWorkbookName = savedWbName;
  }
  if (savedSupHandle) {
    cachedSupervisorDirHandle = savedSupHandle;
  }
  if (savedTplHandle) {
    cachedTemplatesDirHandle = savedTplHandle;
  }
  if (savedBackupsHandle) {
    cachedBackupsDirHandle = savedBackupsHandle;
  }
  if (savedTeamRootHandle) {
    cachedTeamRootDirHandle = savedTeamRootHandle;
  }
  if (savedAgentHandle) {
    cachedDirHandle = savedAgentHandle;
    setReconnectButtonText(`Reconnect (${savedAgentHandle.name})`);
    btnReconnect.style.display = 'inline-flex';
  }

  updateAgentDirUI();
  updateSupervisorDirUI();
  updateTemplatesDirUI();

  if (savedAgentHandle && autoReconnectEnabled) {
    const connectedImmediately = await attemptReconnectFolders({
      requestPermissionIfNeeded: false,
      silent: true
    });
    if (!connectedImmediately) {
      // Browser requires a user gesture after full restart before requestPermission() can fire.
      autoReconnectGesturePending = true;
      setReconnectButtonText(`Auto-Reconnect (${savedAgentHandle.name})`);
      setStatus('Click anywhere to auto-reconnect folder', 'warning');

      const onFirstUserGesture = async (evt) => {
        if (!autoReconnectGesturePending || !autoReconnectEnabled || parentDirHandle) {
          document.removeEventListener('click', onFirstUserGesture);
          return;
        }
        // Ignore if user is explicitly unchecking the auto-reconnect toggle, changing theme/font, or picking a new folder
        if (
          evt.target.closest('#chkAutoReconnect') ||
          evt.target.closest('#btnLinkFile') ||
          evt.target.closest('#menuSelectAgentFolder') ||
          evt.target.closest('#btnResetAgentDir') ||
          evt.target.closest('#headerThemeGroup') ||
          evt.target.closest('#menuThemeGroup') ||
          evt.target.closest('.menu-fontsize-control') ||
          evt.target.closest('#trackerProfilesBar') ||
          evt.target.closest('#workspaceTabsBar')
        ) {
          return;
        }
        document.removeEventListener('click', onFirstUserGesture);
        autoReconnectGesturePending = false;
        await attemptReconnectFolders({ requestPermissionIfNeeded: true, silent: true });
      };
      document.addEventListener('click', onFirstUserGesture);
    }
  }
}

// --- 1. DIRECTORY SELECTION, SUPERVISOR EXPORT FOLDER, TEMPLATES FOLDER & WORKBOOK DISCOVERY ---
async function promptSelectAgentFolder() {
  closeToolsMenu();
  try {
    if (typeof window.showDirectoryPicker !== 'function') {
      return showModalAlert({
        title: 'Browser Not Supported',
        message: 'Your browser does not support showDirectoryPicker. Please use Chrome or Edge over localhost or HTTPS.'
      });
    }
    const dirHandle = await window.showDirectoryPicker({ mode: 'readwrite' });
    parentDirHandle = dirHandle;
    cachedDirHandle = dirHandle;
    backupsDirHandle = null;
    cachedBackupsDirHandle = null;
    autoReconnectGesturePending = false;
    const idbKeys = getProfileIDBKeys(activeProfileId);
    await saveHandleToIDB(idbKeys.agentKey, dirHandle);
    await deleteHandleFromIDB(idbKeys.backupsKey);
    btnReconnect.style.display = 'none';
    btnLinkFile.style.display = 'none';
    btnNewWorkbook.disabled = false;
    if (btnOpenBackupRestore) btnOpenBackupRestore.disabled = false;
    if (typeof checkAndLoadStartupWorkspaceConfigJson === 'function') {
      await checkAndLoadStartupWorkspaceConfigJson({ fromHandle: dirHandle });
    }
    if (typeof ensureOrReadLedgerManifest === 'function') {
      await ensureOrReadLedgerManifest(teamRootDirHandle || dirHandle, { createIfMissing: false });
    }
    if (typeof checkAndOfferBrowserWipeStateRestore === 'function') {
      await checkAndOfferBrowserWipeStateRestore(dirHandle);
    }
    updateAgentDirUI();
    await scanDirectoryAndLoadWorkbooks(lastSavedWorkbookName);
    if (typeof refreshSharedQueueBadgeCount === 'function') {
      refreshSharedQueueBadgeCount().catch(() => {});
    }
    if (typeof applyAgentDefaultViewOnStartup === 'function') {
      applyAgentDefaultViewOnStartup();
    }
  } catch (err) {
    if (err.name !== 'AbortError') {
      await showModalAlert({
        title: 'Could Not Open Agent Folder',
        message: err.message
      });
    }
  }
}

btnLinkFile.addEventListener('click', promptSelectAgentFolder);
menuSelectAgentFolder.addEventListener('click', promptSelectAgentFolder);

function resetActiveTrackerUIDisconnectedState() {
  workbookPickerWrap.style.display = 'none';
  btnReconnect.style.display = cachedDirHandle ? 'inline-flex' : 'none';
  btnLinkFile.style.display = 'inline-flex';
  btnNewEntry.style.display = 'none';
  btnRollover.style.display = 'none';
  btnNewWorkbook.disabled = !parentDirHandle;
  btnRepairSchema.disabled = true;
  if (btnOpenBackupRestore) btnOpenBackupRestore.disabled = !(parentDirHandle || backupsDirHandle);
  if (btnOpenSchemaMapper) btnOpenSchemaMapper.disabled = true;
  if (menuNewScratchSheet) menuNewScratchSheet.disabled = true;
  btnAddBlankTab.disabled = true;
  if (btnRolloverPrevSheet) btnRolloverPrevSheet.disabled = true;
  btnRenameTab.disabled = true;
  btnDeleteTab.disabled = true;
  btnDeleteMode.disabled = true;
  if (typeof btnToggleHideCompleted !== 'undefined' && btnToggleHideCompleted) {
    btnToggleHideCompleted.disabled = true;
    if (typeof syncHideCompletedButtonUI === 'function') syncHideCompletedButtonUI(0);
  }
  if (typeof btnToggleHideUuid !== 'undefined' && btnToggleHideUuid) {
    btnToggleHideUuid.disabled = true;
    if (typeof syncHideUuidButtonUI === 'function') syncHideUuidButtonUI();
  }
  if (typeof syncQueue4ActionStates === 'function') syncQueue4ActionStates();
  selectedForDelete.clear();
  if (batchActionDock) batchActionDock.style.display = 'none';
  if (bottomEditorDock) bottomEditorDock.style.display = 'none';
  sheetTabsBar.style.display = 'none';
  schemaBanner.style.display = 'none';
  activeSchemaConfig = {
    isStandardSchema: true,
    mode: 'auto',
    columns: [],
    primaryCol: 1,
    ticketCol: 2,
    secondaryCol: 3,
    statusCol: 10,
    notesCol: 9,
    trackingCol: 11
  };
  if (typeof renderTableHeader === 'function') renderTableHeader();
  if (typeof syncDynamicEditorFormsUI === 'function') syncDynamicEditorFormsUI();
  setStatus('No Folder Linked', '');
  updateAgentDirUI();
  updateSupervisorDirUI();
  updateTemplatesDirUI();
  const prof = getActiveTrackerProfile();
  const label = prof ? escapeHtml(prof.name) : 'Tracker';
  const colSpan = typeof getActiveTableColSpan === 'function' ? getActiveTableColSpan() : 12;
  listBody.innerHTML = `<tr><td colspan="${colSpan}" class="empty-table-cell">Click <strong>Select Agent Folder</strong> to connect the workbook directory for <strong>${label}</strong>.</td></tr>`;
  if (typeof syncWorkspaceTabsUI === 'function') syncWorkspaceTabsUI();
}

if (btnResetAgentDir) {
  btnResetAgentDir.addEventListener('click', async () => {
    closeToolsMenu();
    parentDirHandle = null;
    cachedDirHandle = null;
    backupsDirHandle = null;
    cachedBackupsDirHandle = null;
    teamRootDirHandle = null;
    cachedTeamRootDirHandle = null;
    workingFileHandle = null;
    workbook = null;
    availableWorkbooks = [];
    lastSavedWorkbookName = null;
    autoReconnectGesturePending = false;
    const idbKeys = getProfileIDBKeys(activeProfileId);
    await deleteHandleFromIDB(idbKeys.agentKey);
    await deleteHandleFromIDB(idbKeys.backupsKey);
    await deleteHandleFromIDB(idbKeys.teamRootKey);
    await deleteHandleFromIDB(idbKeys.lastWbKey);
    trackerProfileRuntimeCache.delete(activeProfileId);
    resetActiveTrackerUIDisconnectedState();
    showToast('Cleared saved Tracker Workbooks folder.', 'info');
  });
}

btnReconnect.addEventListener('click', async () => {
  if (!cachedDirHandle) return;
  const ok = await attemptReconnectFolders({ requestPermissionIfNeeded: true, silent: false });
  if (!ok) {
    await showModalAlert({
      title: 'Permission Required',
      message: 'Read/Write permission was not granted for the folder.'
    });
  }
});

btnSupervisorDir.addEventListener('click', async () => {
  closeToolsMenu();
  try {
    if (typeof window.showDirectoryPicker !== 'function') {
      return showModalAlert({
        title: 'Browser Not Supported',
        message: 'Your browser does not support showDirectoryPicker. Please use Chrome or Edge over localhost or HTTPS.'
      });
    }

    if (cachedSupervisorDirHandle && !supervisorDirHandle) {
      let perm = await cachedSupervisorDirHandle.queryPermission({ mode: 'readwrite' });
      if (perm !== 'granted') {
        perm = await cachedSupervisorDirHandle.requestPermission({ mode: 'readwrite' });
      }
      if (perm === 'granted') {
        supervisorDirHandle = cachedSupervisorDirHandle;
        updateSupervisorDirUI();
        showToast(`Reconnected Supervisor export folder: "${supervisorDirHandle.name}"`, 'success');
        if (workbook && workingFileHandle) {
          const buf = await serializeWorkbookBuffer();
          await attemptMirrorWrite(buf, false);
        }
        return;
      }
    }

    const supDir = await window.showDirectoryPicker({ mode: 'readwrite' });
    supervisorDirHandle = supDir;
    cachedSupervisorDirHandle = supDir;
    await saveHandleToIDB(getProfileIDBKeys(activeProfileId).supervisorKey, supDir);
    updateSupervisorDirUI();
    showToast(`Supervisor (VIEW ONLY) export folder set to "${supDir.name}"`, 'success');

    if (workbook && workingFileHandle) {
      const buf = await serializeWorkbookBuffer();
      await attemptMirrorWrite(buf, false);
    }
  } catch (err) {
    if (err.name !== 'AbortError') {
      await showModalAlert({
        title: 'Supervisor Folder Error',
        message: 'Could not select Supervisor export folder: ' + err.message
      });
    }
  }
});

btnResetSupervisorDir.addEventListener('click', async () => {
  closeToolsMenu();
  supervisorDirHandle = null;
  cachedSupervisorDirHandle = null;
  await deleteHandleFromIDB(getProfileIDBKeys(activeProfileId).supervisorKey);
  updateSupervisorDirUI();
  showToast('Supervisor (VIEW ONLY) export reset to Agent workbook folder.', 'info');
});

if (btnTemplatesDir) {
  btnTemplatesDir.addEventListener('click', async () => {
    closeToolsMenu();
    try {
      if (typeof window.showDirectoryPicker !== 'function') {
        return showModalAlert({
          title: 'Browser Not Supported',
          message: 'Your browser does not support showDirectoryPicker. Please use Chrome or Edge over localhost or HTTPS.'
        });
      }

      if (cachedTemplatesDirHandle && !templatesDirHandle) {
        let perm = await cachedTemplatesDirHandle.queryPermission({ mode: 'read' });
        if (perm !== 'granted') {
          perm = await cachedTemplatesDirHandle.requestPermission({ mode: 'read' });
        }
        if (perm === 'granted') {
          templatesDirHandle = cachedTemplatesDirHandle;
          await scanTemplatesDirectory();
          showToast(`Reconnected Templates folder: "${templatesDirHandle.name}" (${availableTemplates.length} template(s))`, 'success');
          return;
        }
      }

      const tplDir = await window.showDirectoryPicker({ mode: 'read' });
      templatesDirHandle = tplDir;
      cachedTemplatesDirHandle = tplDir;
      await saveHandleToIDB(getProfileIDBKeys(activeProfileId).templatesKey, tplDir);
      await scanTemplatesDirectory();
      showToast(`Templates folder set to "${tplDir.name}" (${availableTemplates.length} .xlsx template(s) found)`, 'success');
    } catch (err) {
      if (err.name !== 'AbortError') {
        await showModalAlert({
          title: 'Templates Folder Error',
          message: 'Could not select Templates folder: ' + err.message
        });
      }
    }
  });
}

if (btnResetTemplatesDir) {
  btnResetTemplatesDir.addEventListener('click', async () => {
    closeToolsMenu();
    templatesDirHandle = null;
    cachedTemplatesDirHandle = null;
    availableTemplates = [];
    await deleteHandleFromIDB(getProfileIDBKeys(activeProfileId).templatesKey);
    updateTemplatesDirUI();
    showToast('Templates folder reset to built-in default schema.', 'info');
  });
}

function extractMonthYearWeight(fileName, fallbackLastModified) {
  if (/\b(template|make a copy)\b/i.test(String(fileName || ''))) {
    return 0;
  }
  const months = {
    january: 0, jan: 0,
    february: 1, feb: 1,
    march: 2, mar: 2,
    april: 3, apr: 3,
    may: 4,
    june: 5, jun: 5,
    july: 6, jul: 6,
    august: 7, aug: 7,
    september: 8, sep: 8, sept: 8,
    october: 9, oct: 9,
    november: 10, nov: 10,
    december: 11, dec: 11
  };
  const regex = /\b(january|february|march|april|may|june|july|august|september|october|november|december|jan|feb|mar|apr|jun|jul|aug|sep|sept|oct|nov|dec)[\s\-_]+(20\d{2})\b/i;
  const match = fileName.match(regex);
  if (match) {
    const mIdx = months[match[1].toLowerCase()];
    const year = parseInt(match[2], 10);
    if (mIdx !== undefined && !isNaN(year)) {
      return new Date(year, mIdx, 28).getTime();
    }
  }
  return fallbackLastModified;
}

async function scanDirectoryAndLoadWorkbooks(preserveFileName = null) {
  if (!parentDirHandle) return;
  setStatus(`Scanning ${parentDirHandle.name}...`, '');
  btnNewWorkbook.disabled = false;

  availableWorkbooks = [];
  for await (const entry of parentDirHandle.values()) {
    if (entry.kind !== 'file') continue;
    const name = entry.name;
    const lower = name.toLowerCase();

    if (
      lower.endsWith('.xlsx') &&
      !lower.endsWith('(view only).xlsx') &&
      !name.startsWith('~$') &&
      !/__backup__/i.test(name)
    ) {
      try {
        const fileObj = await entry.getFile();
        const sortWeight = extractMonthYearWeight(name, fileObj.lastModified);
        availableWorkbooks.push({
          name,
          handle: entry,
          lastModified: fileObj.lastModified,
          sortWeight
        });
      } catch (e) {
        console.warn('Skipping unreadable file:', name, e);
      }
    }
  }

  if (availableWorkbooks.length === 0) {
    workbookPickerWrap.style.display = 'none';
    workingFileHandle = null;
    workbook = null;
    sheetTabsBar.style.display = 'none';
    schemaBanner.style.display = 'none';
    setStatus(`No working .xlsx in ${parentDirHandle.name}`, 'warning');
    const colSpan = typeof getActiveTableColSpan === 'function' ? getActiveTableColSpan() : 12;
    listBody.innerHTML = `
      <tr>
        <td colspan="${colSpan}" style="text-align:center; color:var(--text-muted); padding: 36px;">
          <div style="margin-bottom:12px;">
            No working <code>.xlsx</code> files found in folder <strong>${escapeHtml(parentDirHandle.name)}</strong>.
          </div>
          <button type="button" id="btnEmptyStateBootstrap" class="btn-primary">
            ✨ Bootstrap New Tracker Workbook (.xlsx)
          </button>
        </td>
      </tr>
    `;
    const emptyBtn = document.getElementById('btnEmptyStateBootstrap');
    if (emptyBtn) {
      emptyBtn.addEventListener('click', promptCreateNewWorkbook);
    }
    return;
  }

  availableWorkbooks.sort((a, b) => {
    if (b.sortWeight !== a.sortWeight) return b.sortWeight - a.sortWeight;
    return b.lastModified - a.lastModified;
  });

  workbookSelect.innerHTML = '';
  availableWorkbooks.forEach((wb, idx) => {
    const opt = document.createElement('option');
    opt.value = String(idx);
    opt.textContent = wb.name;
    workbookSelect.appendChild(opt);
  });

  workbookPickerWrap.style.display = availableWorkbooks.length >= 1 ? 'flex' : 'none';

  let selectedIdx = 0;
  if (preserveFileName) {
    const foundIdx = availableWorkbooks.findIndex(w => w.name === preserveFileName);
    if (foundIdx !== -1) selectedIdx = foundIdx;
  }

  workbookSelect.value = String(selectedIdx);
  workingFileHandle = availableWorkbooks[selectedIdx].handle;
  lastSavedWorkbookName = workingFileHandle.name;
  await saveHandleToIDB(getProfileIDBKeys(activeProfileId).lastWbKey, workingFileHandle.name);
  updateFilePathsBarUI();

  await loadWorkbookFromDisk();
}

workbookSelect.addEventListener('change', async () => {
  const idx = Number(workbookSelect.value);
  if (availableWorkbooks[idx]) {
    commitActiveScratchInlineEdit();
    if (hasAnyPendingScratchMutations()) {
      await flushPendingScratchEditsToDisk({ reloadAfter: false, silentToast: true });
    }
    resetScratchWorkbookRuntimeState();
    activeWorkspaceTab = DAILY_TRACKER_WS_TAB;
    workingFileHandle = availableWorkbooks[idx].handle;
    lastSavedWorkbookName = workingFileHandle.name;
    await saveHandleToIDB(getProfileIDBKeys(activeProfileId).lastWbKey, workingFileHandle.name);
    clearTransientFiltersOnNavigation({ resetScopeToCurrent: true });
    dockEditingTarget = null;
    clearMirrorRetryState();
    setDeleteMode(false);
    updateFilePathsBarUI();
    try {
      await loadWorkbookFromDisk();
    } catch (err) {
      console.error('Error loading selected workbook:', err);
      await showModalAlert({
        title: 'Could Not Load Workbook',
        message: err.message
      });
    }
  }
});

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
let validationSheetMeta = null;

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

// ============================================================================
// 9. MULTI-DEPARTMENT TRACKER WORKSPACE PROFILES (TABS, FOLDERS & SNAPSHOTS)
// ============================================================================
function captureActiveProfileSnapshot() {
  return {
    parentDirHandle,
    cachedDirHandle,
    supervisorDirHandle,
    cachedSupervisorDirHandle,
    templatesDirHandle,
    cachedTemplatesDirHandle,
    backupsDirHandle,
    cachedBackupsDirHandle,
    teamRootDirHandle,
    cachedTeamRootDirHandle,
    availableTemplates: [...availableTemplates],
    lastSavedWorkbookName,
    availableWorkbooks: [...availableWorkbooks],
    workingFileHandle,
    workbook,
    originalArchiveState,
    allRows: [...allRows],
    dateSheets: [...dateSheets],
    scratchSheets: [...scratchSheets],
    openScratchTabs: [...openScratchTabs],
    activeWorkspaceTab,
    selectedSheetValue: sheetSelect ? sheetSelect.value : '',
    scopeValue: scopeSelect ? scopeSelect.value : 'current',
    searchQuery: searchInput ? searchInput.value : '',
    activeSchemaConfig: JSON.parse(JSON.stringify(activeSchemaConfig)),
    masterAccountsMap: [...masterAccountsMap],
    hasMasterAccountsSheet,
    validationActions: [...validationActions],
    validationStatuses: [...validationStatuses],
    validationYards: [...validationYards],
    validationListsByHeader: new Map(validationListsByHeader),
    actionCategoryMap: new Map(actionCategoryMap),
    pendingMirrorBuffer,
    pendingPrimarySaveState,
    dockEditingTarget: dockEditingTarget ? { ...dockEditingTarget } : null,
    scratchRuntimeState: typeof captureScratchRuntimeSnapshot === 'function'
      ? captureScratchRuntimeSnapshot()
      : null
  };
}

function applyProfileSnapshotToGlobals(snap) {
  if (typeof restoreScratchRuntimeSnapshot === 'function') {
    restoreScratchRuntimeSnapshot(snap.scratchRuntimeState || null);
  }
  parentDirHandle = snap.parentDirHandle || null;
  cachedDirHandle = snap.cachedDirHandle || null;
  supervisorDirHandle = snap.supervisorDirHandle || null;
  cachedSupervisorDirHandle = snap.cachedSupervisorDirHandle || null;
  templatesDirHandle = snap.templatesDirHandle || null;
  cachedTemplatesDirHandle = snap.cachedTemplatesDirHandle || null;
  backupsDirHandle = snap.backupsDirHandle || null;
  cachedBackupsDirHandle = snap.cachedBackupsDirHandle || null;
  teamRootDirHandle = snap.teamRootDirHandle || null;
  cachedTeamRootDirHandle = snap.cachedTeamRootDirHandle || null;
  availableTemplates = Array.isArray(snap.availableTemplates) ? [...snap.availableTemplates] : [];
  lastSavedWorkbookName = snap.lastSavedWorkbookName || null;
  availableWorkbooks = Array.isArray(snap.availableWorkbooks) ? [...snap.availableWorkbooks] : [];
  workingFileHandle = snap.workingFileHandle || null;
  workbook = snap.workbook || null;
  originalArchiveState = snap.originalArchiveState || null;
  allRows = Array.isArray(snap.allRows) ? [...snap.allRows] : [];
  dateSheets = Array.isArray(snap.dateSheets) ? [...snap.dateSheets] : [];
  scratchSheets = Array.isArray(snap.scratchSheets) ? [...snap.scratchSheets] : [];
  openScratchTabs = Array.isArray(snap.openScratchTabs) ? [...snap.openScratchTabs] : [];
  const restoredWsTab =
    snap.activeWorkspaceTab &&
    snap.activeWorkspaceTab !== DAILY_TRACKER_WS_TAB &&
    openScratchTabs.includes(snap.activeWorkspaceTab)
      ? snap.activeWorkspaceTab
      : DAILY_TRACKER_WS_TAB;
  activeWorkspaceTab = restoredWsTab;
  activeSchemaConfig = snap.activeSchemaConfig
    ? JSON.parse(JSON.stringify(snap.activeSchemaConfig))
    : {
        isStandardSchema: true,
        mode: 'auto',
        columns: [],
        primaryCol: 1,
        ticketCol: 2,
        secondaryCol: 3,
        statusCol: 10,
        notesCol: 9,
        trackingCol: 11
      };
  masterAccountsMap = Array.isArray(snap.masterAccountsMap) ? [...snap.masterAccountsMap] : [];
  hasMasterAccountsSheet = Boolean(snap.hasMasterAccountsSheet);
  validationActions = Array.isArray(snap.validationActions) ? [...snap.validationActions] : [];
  validationStatuses = Array.isArray(snap.validationStatuses) ? [...snap.validationStatuses] : [];
  validationYards = Array.isArray(snap.validationYards) ? [...snap.validationYards] : [];
  validationListsByHeader = snap.validationListsByHeader instanceof Map
    ? new Map(snap.validationListsByHeader)
    : new Map();
  actionCategoryMap = snap.actionCategoryMap instanceof Map
    ? new Map(snap.actionCategoryMap)
    : new Map();
  pendingMirrorBuffer = snap.pendingMirrorBuffer || null;
  pendingPrimarySaveState = snap.pendingPrimarySaveState || null;
  dockEditingTarget = snap.dockEditingTarget ? { ...snap.dockEditingTarget } : null;

  // Rebuild workbookSelect UI
  if (workbookSelect) {
    workbookSelect.innerHTML = '';
    availableWorkbooks.forEach((wbItem, idx) => {
      const opt = document.createElement('option');
      opt.value = String(idx);
      opt.textContent = wbItem.name;
      if (workingFileHandle && wbItem.name === workingFileHandle.name) {
        opt.selected = true;
      }
      workbookSelect.appendChild(opt);
    });
    workbookPickerWrap.style.display = availableWorkbooks.length > 0 ? 'flex' : 'none';
  }

  btnReconnect.style.display = (!parentDirHandle && cachedDirHandle) ? 'inline-flex' : 'none';
  btnLinkFile.style.display = parentDirHandle ? 'none' : 'inline-flex';
  btnNewWorkbook.disabled = !parentDirHandle;
  if (btnOpenBackupRestore) btnOpenBackupRestore.disabled = !(parentDirHandle || backupsDirHandle);

  updateAgentDirUI();
  updateSupervisorDirUI();
  updateTemplatesDirUI();

  if (workbook && workingFileHandle) {
    if (typeof renderTableHeader === 'function') renderTableHeader();
    populateReferenceControls();
    if (typeof syncDynamicEditorFormsUI === 'function') syncDynamicEditorFormsUI();
    populateSheetDropdown(snap.selectedSheetValue || null);
    if (scopeSelect) scopeSelect.value = snap.scopeValue || 'current';
    if (searchInput) {
      searchInput.value = snap.searchQuery || '';
      searchInput.disabled = dateSheets.length === 0;
      if (!activeSchemaConfig.isStandardSchema && activeSchemaConfig.columns.length > 0) {
        const sampleHeaders = activeSchemaConfig.columns.slice(0, 5).map(c => c.header).join(', ');
        searchInput.placeholder = `Search across ALL daily tabs (${sampleHeaders}, or Tracking ID)...`;
      } else {
        searchInput.placeholder = 'Search across ALL daily tabs (Subject, Ticket #, Broker, Master #, Bidder #, Lot #, or Tracking ID)...';
      }
    }
    sheetSelect.disabled = dateSheets.length === 0;
    scopeSelect.disabled = dateSheets.length === 0;
    if (typeof btnToggleHideCompleted !== 'undefined' && btnToggleHideCompleted) {
      btnToggleHideCompleted.disabled = dateSheets.length === 0;
    }
    if (typeof btnToggleHideUuid !== 'undefined' && btnToggleHideUuid) {
      btnToggleHideUuid.disabled = dateSheets.length === 0;
    }
    btnNewEntry.style.display = 'inline-flex';
    btnRollover.style.display = 'inline-flex';
    btnRepairSchema.disabled = false;
    if (btnOpenSchemaMapper) btnOpenSchemaMapper.disabled = false;
    if (menuNewScratchSheet) menuNewScratchSheet.disabled = false;
    btnAddBlankTab.disabled = false;
    if (btnRolloverPrevSheet) btnRolloverPrevSheet.disabled = dateSheets.length === 0;
    btnRenameTab.disabled = dateSheets.length === 0;
    btnDeleteTab.disabled = dateSheets.length === 0;
    btnDeleteMode.disabled = allRows.length === 0;
    schemaBanner.style.display = 'none';

    renderSheetTabsBar();
    updateSheetStepperState();
    if (bottomEditorDock) {
      bottomEditorDock.style.display = 'block';
      syncBottomDockStateAfterLoad();
    }
    if (pendingPrimarySaveState) {
      showPrimarySaveRetryUI();
    } else if (pendingMirrorBuffer) {
      scheduleMirrorAutoRetry();
    } else {
      clearPrimarySaveRetryUI();
      clearMirrorRetryState();
      setStatus(`Synced: ${workingFileHandle.name}`, 'ready');
    }
    renderList();
    if (typeof setActiveWorkspaceTab === 'function') {
      setActiveWorkspaceTab(restoredWsTab);
    }
  } else {
    resetActiveTrackerUIDisconnectedState();
  }
}

async function switchTrackerProfile(targetProfileId) {
  const targetProf = trackerProfiles.find(p => p.id === targetProfileId);
  if (!targetProf) return;

  if (targetProfileId === activeProfileId) {
    if (activeWorkspaceTab !== DAILY_TRACKER_WS_TAB && typeof setActiveWorkspaceTab === 'function') {
      setActiveWorkspaceTab(DAILY_TRACKER_WS_TAB);
    }
    return;
  }

  commitActiveScratchInlineEdit();
  if (hasAnyPendingScratchMutations() && workbook) {
    await flushPendingScratchEditsToDisk({ reloadAfter: false, silentToast: true });
  }

  trackerProfileRuntimeCache.set(activeProfileId, captureActiveProfileSnapshot());

  if (mirrorCountdownInterval) {
    clearInterval(mirrorCountdownInterval);
    mirrorCountdownInterval = null;
  }
  if (typeof syncQueue4ActionStates === 'function') syncQueue4ActionStates();
  selectedForDelete.clear();
  activeKeyFilter = null;
  activeFieldFilter = null;
  editingTarget = null;
  dockEditingTarget = null;

  activeProfileId = targetProfileId;
  persistTrackerProfiles();
  syncMirrorCopyCheckboxUI();

  if (trackerProfileRuntimeCache.has(targetProfileId)) {
    const cachedSnap = trackerProfileRuntimeCache.get(targetProfileId);
    applyProfileSnapshotToGlobals(cachedSnap);
    if (typeof syncWorkspaceTabsUI === 'function') syncWorkspaceTabsUI();
    return;
  }

  // Fresh profile activation in this session: clear runtime globals and load IDB handles
  if (typeof resetScratchWorkbookRuntimeState === 'function') {
    resetScratchWorkbookRuntimeState();
  }
  parentDirHandle = null;
  cachedDirHandle = null;
  supervisorDirHandle = null;
  cachedSupervisorDirHandle = null;
  templatesDirHandle = null;
  cachedTemplatesDirHandle = null;
  backupsDirHandle = null;
  cachedBackupsDirHandle = null;
  teamRootDirHandle = null;
  cachedTeamRootDirHandle = null;
  availableTemplates = [];
  lastSavedWorkbookName = null;
  availableWorkbooks = [];
  workingFileHandle = null;
  workbook = null;
  originalArchiveState = null;
  allRows = [];
  dateSheets = [];
  scratchSheets = [];
  openScratchTabs = [];
  activeWorkspaceTab = DAILY_TRACKER_WS_TAB;
  pendingMirrorBuffer = null;
  pendingPrimarySaveState = null;
  clearPrimarySaveRetryUI();
  clearMirrorRetryState();

  if (typeof setActiveWorkspaceTab === 'function') {
    setActiveWorkspaceTab(DAILY_TRACKER_WS_TAB);
  }
  resetActiveTrackerUIDisconnectedState();

  if ('indexedDB' in window) {
    const idbKeys = getProfileIDBKeys(activeProfileId);
    const [savedAgent, savedSup, savedTpl, savedBkp, savedTeamRoot, savedWb] = await Promise.all([
      getHandleFromIDB(idbKeys.agentKey),
      getHandleFromIDB(idbKeys.supervisorKey),
      getHandleFromIDB(idbKeys.templatesKey),
      getHandleFromIDB(idbKeys.backupsKey),
      getHandleFromIDB(idbKeys.teamRootKey),
      getHandleFromIDB(idbKeys.lastWbKey)
    ]);
    if (savedWb && typeof savedWb === 'string') lastSavedWorkbookName = savedWb;
    if (savedSup) cachedSupervisorDirHandle = savedSup;
    if (savedTpl) cachedTemplatesDirHandle = savedTpl;
    if (savedBkp) cachedBackupsDirHandle = savedBkp;
    if (savedTeamRoot) cachedTeamRootDirHandle = savedTeamRoot;
    if (savedAgent) {
      cachedDirHandle = savedAgent;
      setReconnectButtonText(`Reconnect (${savedAgent.name})`);
      btnReconnect.style.display = 'inline-flex';
      updateAgentDirUI();
      updateSupervisorDirUI();
      updateTemplatesDirUI();
      if (autoReconnectEnabled) {
        await attemptReconnectFolders({ requestPermissionIfNeeded: true, silent: true });
      }
    }
  }
  if (typeof syncWorkspaceTabsUI === 'function') syncWorkspaceTabsUI();
}

async function createTrackerProfileInteractive() {
  closeToolsMenu();
  const suggestedNum = trackerProfiles.length + 1;
  const rawInput = await showModalPrompt({
    title: '＋ Add Department Tracker Tab',
    badge: 'Multi-Tracker',
    message:
      'Create an independent Tracker Workspace tab for another department or workflow. ' +
      'Each Tracker Tab links to its own folder and automatically adapts to standard or custom Row-1 Excel headers.',
    selectLabel: 'Supervisor (VIEW ONLY) Mirroring',
    selectOptions: [
      { value: 'mirror_on', label: '✅ Enable (VIEW ONLY).xlsx Mirror Copy (Default)' },
      { value: 'mirror_off', label: '📄 Working File Only (Disable Mirror Copy)' }
    ],
    defaultSelectValue: 'mirror_on',
    inputLabel: 'Department / Tracker Tab Name',
    defaultValue: `Dept ${suggestedNum} Tracker`,
    placeholder: 'e.g., Titles Dept Tracker, Escalations, Arbitration',
    confirmText: '＋ Add Tracker Tab',
    validate: (val) => {
      if (val.length > 40) return 'Please keep the tab name under 40 characters.';
      if (trackerProfiles.some(p => p.name.toLowerCase() === val.toLowerCase())) {
        return `A tracker tab named "${val}" already exists.`;
      }
      return null;
    }
  });
  if (!rawInput) return;

  const tabName = (typeof rawInput === 'object' ? rawInput.value : rawInput).trim();
  const mirrorChoice = (typeof rawInput === 'object' && rawInput.selectValue) ? rawInput.selectValue : 'mirror_on';
  const newId = `dept_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 6)}`;

  trackerProfiles.push({
    id: newId,
    name: tabName,
    mirrorEnabled: mirrorChoice !== 'mirror_off',
    jsonMirrorEnabled: true,
    ledgerId: '',
    ledgerName: ''
  });
  persistTrackerProfiles();

  await switchTrackerProfile(newId);
  showToast(`Added "${tabName}" workspace tab. Select its Agent Folder to load workbooks.`, 'success');
}

async function renameActiveTrackerProfileInteractive(targetProfileId = activeProfileId) {
  closeToolsMenu();
  const prof = trackerProfiles.find(p => p.id === targetProfileId);
  if (!prof) return;

  const rawNewName = await showModalPrompt({
    title: '✏️ Rename Tracker Tab',
    badge: prof.name,
    message: `Enter a display name for the "${prof.name}" workspace tab:`,
    inputLabel: 'Tracker Tab Name',
    defaultValue: prof.name,
    placeholder: 'e.g., Broker Support, Titles Dept',
    confirmText: 'Save Name',
    validate: (val) => {
      if (val.length > 40) return 'Please keep the tab name under 40 characters.';
      if (trackerProfiles.some(p => p.id !== prof.id && p.name.toLowerCase() === val.toLowerCase())) {
        return `Another tracker tab is already named "${val}".`;
      }
      return null;
    }
  });
  if (!rawNewName) return;
  const cleanName = (typeof rawNewName === 'object' ? rawNewName.value : rawNewName).trim();
  if (!cleanName || cleanName === prof.name) return;

  prof.name = cleanName;
  persistTrackerProfiles();
  if (typeof syncWorkspaceTabsUI === 'function') syncWorkspaceTabsUI();
  updateStatusBarTelemetry();
  showToast(`Renamed tracker tab to "${cleanName}".`, 'success');
}

async function removeTrackerProfileInteractive(targetProfileId) {
  if (!targetProfileId || targetProfileId === DEFAULT_TRACKER_PROFILE_ID) {
    return showModalAlert({
      title: 'Primary Tracker Tab Protected',
      message: 'The primary Daily Tracker tab cannot be removed (you can rename it or change its folder anytime).'
    });
  }
  const prof = trackerProfiles.find(p => p.id === targetProfileId);
  if (!prof) return;

  const confirmed = await showModalConfirm({
    title: `Remove "${prof.name}" Tab?`,
    badge: 'Workspace Tab Only',
    message:
      `Remove the "${prof.name}" workspace tab from TrackerUI?\n\n` +
      `Your Excel (.xlsx) files on disk will NOT be deleted or modified.`,
    confirmText: 'Remove Tab',
    variant: 'danger'
  });
  if (!confirmed) return;

  if (activeProfileId === targetProfileId) {
    await switchTrackerProfile(DEFAULT_TRACKER_PROFILE_ID);
  }

  const idbKeys = getProfileIDBKeys(targetProfileId);
  await Promise.all([
    deleteHandleFromIDB(idbKeys.agentKey),
    deleteHandleFromIDB(idbKeys.supervisorKey),
    deleteHandleFromIDB(idbKeys.templatesKey),
    deleteHandleFromIDB(idbKeys.backupsKey),
    deleteHandleFromIDB(idbKeys.teamRootKey),
    deleteHandleFromIDB(idbKeys.lastWbKey)
  ]);

  trackerProfiles = trackerProfiles.filter(p => p.id !== targetProfileId);
  trackerProfileRuntimeCache.delete(targetProfileId);
  persistTrackerProfiles();
  if (typeof syncWorkspaceTabsUI === 'function') syncWorkspaceTabsUI();
  updateStatusBarTelemetry();
  showToast(`Removed "${prof.name}" workspace tab.`, 'info');
}

if (btnAddTrackerProfile) {
  btnAddTrackerProfile.addEventListener('click', createTrackerProfileInteractive);
}
if (menuAddTrackerProfile) {
  menuAddTrackerProfile.addEventListener('click', createTrackerProfileInteractive);
}
if (menuRenameTrackerProfile) {
  menuRenameTrackerProfile.addEventListener('click', () => renameActiveTrackerProfileInteractive(activeProfileId));
}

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

// ============================================================================
// 11. BACKGROUND WEB WORKER PARSER & SUPERVISOR MULTI-WORKBOOK MASTER ROLLUP
// ============================================================================
let rollupWorkerInstance = null;
let rollupWorkerFailed = false;
let rollupWorkerReqSeq = 0;
const rollupWorkerPendingMap = new Map();

function discoverExcelJsScriptUrl() {
  if (typeof document !== 'undefined' && document.scripts) {
    for (const s of Array.from(document.scripts)) {
      if (s.src && /exceljs/i.test(s.src)) {
        return s.src;
      }
    }
  }
  return 'https://cdnjs.cloudflare.com/ajax/libs/exceljs/4.4.0/exceljs.min.js';
}

function getOrCreateRollupWorker() {
  if (rollupWorkerFailed || typeof Worker === 'undefined' || typeof Blob === 'undefined') {
    return null;
  }
  if (rollupWorkerInstance) return rollupWorkerInstance;

  const excelJsUrl = discoverExcelJsScriptUrl();
  const workerSource = `
    let excelReady = false;
    try {
      importScripts(${JSON.stringify(excelJsUrl)});
      excelReady = Boolean(self.ExcelJS);
    } catch (err) {
      excelReady = false;
    }

    const DATE_RE = /^\\d{1,2}-\\d{1,2}-\\d{2,4}$/;
    function parseDateMs(name) {
      const p = String(name || '').trim().split('-').map(Number);
      if (p.length !== 3) return 0;
      let [m, d, y] = p;
      if (y < 100) y += 2000;
      return new Date(y, m - 1, d).getTime();
    }
    function cellStr(row, c) {
      const v = row.getCell(c).value;
      if (v === null || v === undefined) return '';
      if (typeof v === 'object') {
        if (v instanceof Date) return v.toISOString().split('T')[0];
        if (Array.isArray(v.richText)) return v.richText.map(t => t.text || '').join('').trim();
        if (v.text !== undefined && v.text !== null && typeof v.text !== 'object') return String(v.text).trim();
        if (v.result !== undefined && v.result !== null && typeof v.result !== 'object') return String(v.result).trim();
        return '';
      }
      return String(v).trim();
    }

    self.onmessage = async (evt) => {
      const { id, fileName, buffer } = evt.data || {};
      if (!excelReady || !self.ExcelJS) {
        self.postMessage({ id, ok: false, error: 'ExcelJS unavailable in Worker' });
        return;
      }
      try {
        const wb = new self.ExcelJS.Workbook();
        await wb.xlsx.load(buffer);
        const categoryPairs = [];
        const dailySheets = [];
        let templateWs = null;

        wb.eachSheet((ws) => {
          const raw = ws.name.trim();
          const low = raw.toLowerCase();
          if (DATE_RE.test(raw)) {
            dailySheets.push({ ws, name: raw, ms: parseDateMs(raw) });
          } else if (low === 'template') {
            templateWs = ws;
          } else if (low === 'validation lists' || low === 'validation list') {
            const r1 = ws.getRow(1);
            let catCol = null;
            for (let c = 2; c <= 16; c++) {
              const h = cellStr(r1, c);
              if (c !== 5 && /\\b(category|parent|group|bucket|pipeline|department|domain)\\b/i.test(h)) {
                catCol = c;
                break;
              }
            }
            if (catCol) {
              ws.eachRow({ includeEmpty: false }, (r, rn) => {
                if (rn === 1) return;
                const act = cellStr(r, 1);
                const cat = cellStr(r, catCol);
                if (act && cat) categoryPairs.push([act.toLowerCase(), cat]);
              });
            }
          }
        });

        dailySheets.sort((a, b) => a.ms - b.ms);
        const headerWs = dailySheets.length > 0 ? dailySheets[dailySheets.length - 1].ws : templateWs;
        let isStandard = true;
        let pCol = 1, tCol = 2, secCol = 3, actCol = 6, nCol = 9, stCol = 10, trkCol = 11;
        let maxScanCol = 11;

        if (headerWs) {
          const r1 = headerWs.getRow(1);
          const h1 = cellStr(r1, 1).toLowerCase();
          const h3 = cellStr(r1, 3).toLowerCase();
          const h4 = cellStr(r1, 4).toLowerCase();
          const h6 = cellStr(r1, 6).toLowerCase();
          let stdHits = 0;
          if (h1.includes('subject')) stdHits++;
          if (h3.includes('broker') || h3.includes('account')) stdHits++;
          if (h4.includes('master')) stdHits++;
          if (h6.includes('action')) stdHits++;
          isStandard = stdHits >= 3;

          if (isStandard) {
            const h9 = cellStr(r1, 9).toLowerCase();
            const h10 = cellStr(r1, 10).toLowerCase();
            const h11 = cellStr(r1, 11).toLowerCase();
            if (h9.includes('status') || h10.includes('action taken') || h11.includes('sent email')) {
              stCol = 9; nCol = 10; trkCol = 12; maxScanCol = 12;
            }
          } else {
            const cols = [];
            let foundTrk = null;
            for (let c = 1; c <= 40; c++) {
              const h = cellStr(r1, c);
              if (!h) continue;
              if (/^(tracking\\s*id|tracking_id|uuid|guid)$/i.test(h)) {
                foundTrk = c;
                continue;
              }
              cols.push({ c, h });
            }
            if (cols.length > 0) {
              const used = new Set();
              const pick = (reList) => {
                const list = Array.isArray(reList) ? reList : [reList];
                for (const re of list) {
                  const f = cols.find(x => !used.has(x.c) && re.test(x.h));
                  if (f) { used.add(f.c); return f.c; }
                }
                return null;
              };
              stCol = pick([/^(request\\s*status|status|title\\s*status|current\\s*status|stage|disposition)$/i, /\\b(status|stage|disposition)\\b/i, /^(state)$/i]);
              nCol = pick([/^(action\\s*notes?|notes?|comments?|remarks?|action\\s*taken)$/i, /\\b(notes?|comments?|remarks?|action\\s*taken|updates?)\\b/i]);
              tCol = pick([/^(ticket\\s*(#|num|number|id)?|case\\s*(#|num|number|id)?|incident\\s*(#|id)?|ref\\s*(#|id)?)$/i, /\\b(ticket|case|incident|reference)\\b/i]);
              actCol = pick([/^(requested\\s*action|action|request\\s*type|action\\s*type|category|reason|issue|subtype)$/i, /\\b(action|category|reason|issue|subtype|type)\\b/i]);
              pCol = pick([/^(email\\s*subject|subject|request\\s*subject|summary|issue\\s*summary)$/i, /\\b(subject|summary)\\b/i, /^(vin|lot\\s*(#|num|number|numbers)?|lot|title\\s*(#|num|number)?|item|request)$/i, /\\b(vin|lot|request|item|title)\\b/i]) || cols[0].c;
              used.add(pCol);
              secCol = pick([/^(broker\\s*name|broker|account\\s*name|account|buyer|dealer|customer)$/i, /\\b(broker|account|dealer|customer|buyer|owner|assigned|dept)\\b/i]) || (cols.find(x => !used.has(x.c))?.c || null);
              maxScanCol = Math.max(...cols.map(x => x.c));
              trkCol = foundTrk || (maxScanCol + 1);
            }
          }
        }

        const WORKER_UUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[1-5][0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i;
        const rows = [];
        for (const { ws, name, ms } of dailySheets) {
          ws.eachRow({ includeEmpty: false }, (r, rn) => {
            if (rn === 1) return;
            let hasAny = false;
            for (let c = 1; c <= maxScanCol; c++) {
              if (c !== trkCol) {
                const cv = cellStr(r, c);
                if (cv !== '' && !WORKER_UUID_RE.test(cv)) { hasAny = true; break; }
              }
            }
            if (!hasAny) return;

            let key = (trkCol ? cellStr(r, trkCol).toLowerCase() : '') || '';
            const cleanField = (val) => {
              if (!val) return '';
              if (WORKER_UUID_RE.test(val)) {
                if (!key) key = val.toLowerCase();
                return '';
              }
              return val;
            };

            const subj = cleanField(pCol ? cellStr(r, pCol) : '');
            const tkt = cleanField(tCol ? cellStr(r, tCol) : '').toUpperCase();
            let acct = '';
            if (isStandard) {
              const brk = cleanField(cellStr(r, 3));
              const mst = cleanField(cellStr(r, 4)).toUpperCase();
              acct = brk && mst ? (brk + ' (' + mst + ')') : (brk || mst);
            } else if (secCol) {
              acct = cleanField(cellStr(r, secCol));
            }
            const act = cleanField(actCol ? cellStr(r, actCol) : '');
            const nts = cleanField(nCol ? cellStr(r, nCol) : '');
            const st = cleanField(stCol ? cellStr(r, stCol) : '') || 'Pending';

            rows.push({
              workbookName: fileName,
              sheetName: name,
              sheetMs: ms,
              rowNumber: rn,
              subject: subj || '(Untitled)',
              ticket: tkt,
              account: acct,
              action: act || (isStandard ? '' : 'Custom Dept Entry'),
              notes: nts,
              status: st,
              key,
              isStandard
            });
          });
        }

        self.postMessage({ id, ok: true, rows, categoryPairs });
      } catch (e) {
        self.postMessage({ id, ok: false, error: e && e.message ? e.message : String(e) });
      }
    };
  `;

  try {
    const blob = new Blob([workerSource], { type: 'application/javascript' });
    const url = URL.createObjectURL(blob);
    const worker = new Worker(url);
    worker.onmessage = (evt) => {
      const data = evt.data || {};
      const pending = rollupWorkerPendingMap.get(data.id);
      if (!pending) return;
      rollupWorkerPendingMap.delete(data.id);
      if (data.ok) {
        pending.resolve({ rows: data.rows || [], categoryPairs: data.categoryPairs || [], usedWorker: true });
      } else {
        pending.reject(new Error(data.error || 'Worker parse error'));
      }
    };
    worker.onerror = (err) => {
      rollupWorkerFailed = true;
      rollupWorkerPendingMap.forEach(p => p.reject(err));
      rollupWorkerPendingMap.clear();
      try { worker.terminate(); } catch (_) { /* ignore */ }
      rollupWorkerInstance = null;
    };
    rollupWorkerInstance = worker;
    return worker;
  } catch (err) {
    rollupWorkerFailed = true;
    return null;
  }
}

async function parseWorkbookBufferMainThreadFallback(sanitizedBuffer, fileName) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(sanitizedBuffer);
  const categoryPairs = [];
  const dailySheets = [];
  let templateWs = null;

  wb.eachSheet((ws) => {
    const raw = ws.name.trim();
    const low = raw.toLowerCase();
    if (DATE_TAB_REGEX.test(raw)) {
      dailySheets.push({ ws, name: raw, ms: parseDateTab(raw) });
    } else if (low === 'template') {
      templateWs = ws;
    } else if (low === 'validation lists' || low === 'validation list') {
      const r1 = ws.getRow(1);
      let catCol = null;
      for (let c = 2; c <= 16; c++) {
        const h = cellText(r1, c);
        if (c !== 5 && /\b(category|parent|group|bucket|pipeline|department|domain)\b/i.test(h)) {
          catCol = c;
          break;
        }
      }
      if (catCol) {
        ws.eachRow({ includeEmpty: false }, (r, rn) => {
          if (rn === 1) return;
          const act = cellText(r, 1);
          const cat = cellText(r, catCol);
          if (act && cat) categoryPairs.push([act.toLowerCase(), cat]);
        });
      }
    }
  });

  dailySheets.sort((a, b) => a.ms - b.ms);
  const headerWs = dailySheets.length > 0 ? dailySheets[dailySheets.length - 1].ws : templateWs;
  const isStandard = headerWs ? isBrokerStandardHeaderRow(headerWs) : true;

  let pCol = 1, tCol = 2, secCol = 3, actCol = 6, nCol = 9, stCol = 10, trkCol = 11, maxScanCol = 11;
  if (headerWs && isStandard) {
    const stdMap = getStandardWorksheetColumnMapOnly(headerWs);
    stCol = stdMap.statusCol;
    nCol = stdMap.notesCol;
    trkCol = stdMap.trackingCol;
    maxScanCol = trkCol;
  } else if (headerWs) {
    const det = extractDetectedRow1HeadersFromSheet(headerWs);
    if (det.columns.length > 0) {
      const used = new Set();
      const pick = (reList) => {
        const list = Array.isArray(reList) ? reList : [reList];
        for (const re of list) {
          const f = det.columns.find(x => !used.has(x.colIndex) && re.test(x.header));
          if (f) { used.add(f.colIndex); return f.colIndex; }
        }
        return null;
      };
      stCol = pick([/^(request\s*status|status|title\s*status|current\s*status|stage|disposition)$/i, /\b(status|stage|disposition)\b/i, /^(state)$/i]);
      nCol = pick([/^(action\s*notes?|notes?|comments?|remarks?|action\s*taken)$/i, /\b(notes?|comments?|remarks?|action\s*taken|updates?)\b/i]);
      tCol = pick([/^(ticket\s*(#|num|number|id)?|case\s*(#|num|number|id)?|incident\s*(#|id)?|ref\s*(#|id)?)$/i, /\b(ticket|case|incident|reference)\b/i]);
      actCol = pick([/^(requested\s*action|action|request\s*type|action\s*type|category|reason|issue|subtype)$/i, /\b(action|category|reason|issue|subtype|type)\b/i]);
      pCol = pick([/^(email\s*subject|subject|request\s*subject|summary|issue\s*summary)$/i, /\b(subject|summary)\b/i, /^(vin|lot\s*(#|num|number|numbers)?|lot|title\s*(#|num|number)?|item|request)$/i, /\b(vin|lot|request|item|title)\b/i]) || det.columns[0].colIndex;
      used.add(pCol);
      secCol = pick([/^(broker\s*name|broker|account\s*name|account|buyer|dealer|customer)$/i, /\b(broker|account|dealer|customer|buyer|owner|assigned|dept)\b/i]) || (det.columns.find(x => !used.has(x.colIndex))?.colIndex || null);
      maxScanCol = det.maxCol;
      trkCol = det.existingTrackingCol || (det.maxCol + 1);
    }
  }

  const rows = [];
  for (const { ws, name, ms } of dailySheets) {
    ws.eachRow({ includeEmpty: false }, (r, rn) => {
      if (rn === 1) return;
      let hasAny = false;
      for (let c = 1; c <= maxScanCol; c++) {
        if (c !== trkCol) {
          const cv = cellText(r, c);
          if (cv !== '' && !UUID_REGEX.test(cv)) { hasAny = true; break; }
        }
      }
      if (!hasAny) return;
      let key = trkCol ? cellText(r, trkCol).toLowerCase() : '';
      const cleanField = (val) => {
        if (!val) return '';
        if (UUID_REGEX.test(val)) {
          if (!key) key = val.toLowerCase();
          return '';
        }
        return val;
      };
      const subj = cleanField(pCol ? cellText(r, pCol) : '');
      const tkt = cleanField(tCol ? cellText(r, tCol) : '').toUpperCase();
      let acct = '';
      if (isStandard) {
        const brk = cleanField(cellText(r, 3));
        const mst = cleanField(cellText(r, 4)).toUpperCase();
        acct = brk && mst ? `${brk} (${mst})` : (brk || mst);
      } else if (secCol) {
        acct = cleanField(cellText(r, secCol));
      }
      const act = cleanField(actCol ? cellText(r, actCol) : '');
      const nts = cleanField(nCol ? cellText(r, nCol) : '');
      const st = cleanField(stCol ? cellText(r, stCol) : '') || 'Pending';
      rows.push({
        workbookName: fileName,
        sheetName: name,
        sheetMs: ms,
        rowNumber: rn,
        subject: subj || '(Untitled)',
        ticket: tkt,
        account: acct,
        action: act || (isStandard ? '' : 'Custom Dept Entry'),
        notes: nts,
        status: st,
        key,
        isStandard
      });
    });
  }

  return { rows, categoryPairs, usedWorker: false };
}

async function parseWorkbookBufferInBackground(rawBuffer, fileName) {
  const sanitized = sanitizeXlsxBufferForExcelJS(rawBuffer);
  const worker = getOrCreateRollupWorker();
  if (worker) {
    try {
      const reqId = ++rollupWorkerReqSeq;
      const workerCopy = sanitized.slice(0);
      return await new Promise((resolve, reject) => {
        rollupWorkerPendingMap.set(reqId, { resolve, reject });
        worker.postMessage({ id: reqId, fileName, buffer: workerCopy }, [workerCopy]);
      });
    } catch (workerErr) {
      rollupWorkerFailed = true;
      console.warn('Web Worker parse fallback to main thread:', workerErr);
    }
  }
  return await parseWorkbookBufferMainThreadFallback(sanitized, fileName);
}

// --- Supervisor Master Rollup State & Controller ---
let rollupCustomDirHandle = null;
let masterRollupState = {
  folderName: '',
  filesScanned: [],
  rawRows: [],
  dedupedRows: [],
  localCategoryMap: new Map(),
  usedWorker: false
};

function consolidateRollupRowsPerWorkbook(rawRows) {
  const groups = [];
  rawRows.forEach(row => {
    let matched = null;
    if (row.key) {
      matched = groups.find(g => g.workbookName === row.workbookName && g.key && g.key === row.key);
    }
    if (!matched && row.ticket) {
      const tokens = splitNormalizedTicketTokens(row.ticket);
      if (tokens.length > 0) {
        matched = groups.find(g =>
          g.workbookName === row.workbookName &&
          g.ticketTokens.some(t => tokens.includes(t))
        );
      }
    }
    if (!matched) {
      const normSubj = row.subject.trim().toLowerCase();
      if (normSubj && normSubj !== '(untitled)') {
        matched = groups.find(g =>
          g.workbookName === row.workbookName &&
          !g.key &&
          !row.key &&
          g.normSubj === normSubj &&
          g.account.toLowerCase() === row.account.toLowerCase()
        );
      }
    }

    if (matched) {
      const ticketMerge = mergeCommaDelimitedTickets(matched.latest.ticket, row.ticket);
      matched.ticketTokens = ticketMerge.allTokens;
      if (row.sheetMs >= matched.latest.sheetMs) {
        matched.latest = {
          ...row,
          ticket: ticketMerge.merged,
          action: row.action || matched.latest.action,
          account: row.account || matched.latest.account,
          notes: row.notes || matched.latest.notes
        };
      } else {
        matched.latest.ticket = ticketMerge.merged;
      }
      if (row.key && !matched.key) matched.key = row.key;
      matched.occurrences++;
    } else {
      const tTokens = splitNormalizedTicketTokens(row.ticket);
      groups.push({
        workbookName: row.workbookName,
        key: row.key || '',
        normSubj: row.subject.trim().toLowerCase(),
        account: row.account || '',
        ticketTokens: tTokens,
        occurrences: 1,
        latest: { ...row, ticket: tTokens.join(', ') || row.ticket }
      });
    }
  });

  return groups.map(g => ({
    ...g.latest,
    occurrences: g.occurrences
  }));
}

function resolveRollupRowParentCategory(row) {
  const clean = String(row.action || '').replace(/\s+/g, ' ').trim();
  if (clean) {
    const low = clean.toLowerCase();
    if (masterRollupState.localCategoryMap.has(low)) {
      return masterRollupState.localCategoryMap.get(low);
    }
  }
  return resolveActionParentCategory(clean);
}

async function scanAndAggregateRollupFolder() {
  const targetDir = rollupCustomDirHandle || supervisorDirHandle || parentDirHandle;
  if (!targetDir) {
    if (masterRollupSubtitle) {
      masterRollupSubtitle.textContent = 'No folder connected yet — click "Select Folder..." to choose a Supervisor or Team folder.';
    }
    if (masterRollupSummaryGrid) masterRollupSummaryGrid.innerHTML = '';
    if (masterRollupCategoryBar) masterRollupCategoryBar.innerHTML = '';
    if (masterRollupBody) {
      masterRollupBody.innerHTML = '<tr><td colspan="9" class="empty-table-cell">Click <strong>Select Folder...</strong> in the top-right to scan team tracker workbooks.</td></tr>';
    }
    if (btnExportMasterRollupXlsx) btnExportMasterRollupXlsx.disabled = true;
    return;
  }

  const mode = masterRollupSourceMode ? masterRollupSourceMode.value : 'auto';
  if (masterRollupSubtitle) {
    masterRollupSubtitle.textContent = `Scanning "${targetDir.name}"...`;
  }
  if (masterRollupBody) {
    masterRollupBody.innerHTML = '<tr><td colspan="9" class="empty-table-cell">⏳ Parsing workbooks in background...</td></tr>';
  }

  try {
    const candidates = [];
    for await (const entry of targetDir.values()) {
      if (entry.kind !== 'file') continue;
      const name = entry.name;
      const lower = name.toLowerCase();
      if (!lower.endsWith('.xlsx')) continue;
      if (name.startsWith('~$')) continue;
      if (/__backup__/i.test(name)) continue;
      if (/^master_tracker_rollup_/i.test(name)) continue;
      const isMirror = lower.endsWith('(view only).xlsx');
      const baseKey = lower.replace(/\s*\(view only\)\.xlsx$/i, '.xlsx');
      candidates.push({ name, handle: entry, isMirror, baseKey });
    }

    let selectedEntries = [];
    if (mode === 'mirrors') {
      selectedEntries = candidates.filter(c => c.isMirror);
    } else if (mode === 'working') {
      selectedEntries = candidates.filter(c => !c.isMirror);
    } else {
      // Auto: prefer (VIEW ONLY).xlsx mirror per base workbook when present, else working file
      const byBase = new Map();
      candidates.forEach(c => {
        const existing = byBase.get(c.baseKey);
        if (!existing || (c.isMirror && !existing.isMirror)) {
          byBase.set(c.baseKey, c);
        }
      });
      selectedEntries = Array.from(byBase.values());
    }

    selectedEntries.sort((a, b) => a.name.localeCompare(b.name));

    const allParsedRows = [];
    const localCatMap = new Map();
    const canonicalCategoryLabelMap = new Map();
    const canonicalizeCategoryLabel = (rawCat) => {
      const cleanCat = String(rawCat || '').replace(/\s+/g, ' ').trim();
      if (!cleanCat) return 'Uncategorized / General';
      const lowCat = cleanCat.toLowerCase();
      if (canonicalCategoryLabelMap.has(lowCat)) {
        return canonicalCategoryLabelMap.get(lowCat);
      }
      canonicalCategoryLabelMap.set(lowCat, cleanCat);
      return cleanCat;
    };
    let anyWorkerUsed = false;

    for (const item of selectedEntries) {
      try {
        const file = await item.handle.getFile();
        const buf = await file.arrayBuffer();
        const displayWbName = item.name.replace(/\s*\(VIEW ONLY\)\.xlsx$/i, '.xlsx');
        const res = await parseWorkbookBufferInBackground(buf, displayWbName);
        if (res.usedWorker) anyWorkerUsed = true;
        (res.categoryPairs || []).forEach(([actLow, cat]) => {
          const normAct = String(actLow || '').replace(/\s+/g, ' ').trim().toLowerCase();
          if (normAct && cat) {
            localCatMap.set(normAct, canonicalizeCategoryLabel(cat));
          }
        });
        (res.rows || []).forEach(r => allParsedRows.push(r));
      } catch (fileErr) {
        console.warn(`Skipped unreadable workbook "${item.name}" in Master Rollup:`, fileErr);
      }
    }

    masterRollupState = {
      folderName: targetDir.name,
      filesScanned: selectedEntries.map(e => e.name.replace(/\s*\(VIEW ONLY\)\.xlsx$/i, '.xlsx')),
      rawRows: allParsedRows.map(r => ({ ...r, parentCategory: '' })),
      dedupedRows: [],
      localCategoryMap: localCatMap,
      usedWorker: anyWorkerUsed
    };

    masterRollupState.rawRows.forEach(r => {
      r.parentCategory = canonicalizeCategoryLabel(resolveRollupRowParentCategory(r));
    });
    masterRollupState.dedupedRows = consolidateRollupRowsPerWorkbook(masterRollupState.rawRows).map(r => ({
      ...r,
      parentCategory: canonicalizeCategoryLabel(resolveRollupRowParentCategory(r))
    }));

    if (masterRollupWorkerBadge) {
      masterRollupWorkerBadge.textContent = anyWorkerUsed ? '⚡ Web Worker Parser' : 'Local Async Parser';
    }
    if (masterRollupSubtitle) {
      masterRollupSubtitle.textContent = `Folder: ${targetDir.name} • Scanned ${selectedEntries.length} workbook(s)`;
    }

    populateMasterRollupFilterDropdowns();
    renderMasterRollupUI();
  } catch (err) {
    console.error('Master Rollup scan error:', err);
    if (masterRollupBody) {
      masterRollupBody.innerHTML = `<tr><td colspan="9" class="empty-table-cell">Could not scan folder: ${escapeHtml(err.message)}</td></tr>`;
    }
  }
}

function populateMasterRollupFilterDropdowns() {
  const uniqueWbs = Array.from(new Set(masterRollupState.filesScanned)).sort((a, b) => a.localeCompare(b));
  if (masterRollupWorkbookFilter) {
    const prev = masterRollupWorkbookFilter.value;
    masterRollupWorkbookFilter.innerHTML = '<option value="__ALL__">All Workbooks</option>' +
      uniqueWbs.map(w => `<option value="${escapeHtml(w)}">${escapeHtml(w)}</option>`).join('');
    if (uniqueWbs.includes(prev)) masterRollupWorkbookFilter.value = prev;
  }

  const baseList = (masterRollupDedupCheck && masterRollupDedupCheck.checked)
    ? masterRollupState.dedupedRows
    : masterRollupState.rawRows;
  const uniqueCats = Array.from(new Set(baseList.map(r => r.parentCategory))).sort((a, b) => a.localeCompare(b));
  if (masterRollupCategoryFilter) {
    const prevCat = masterRollupCategoryFilter.value;
    masterRollupCategoryFilter.innerHTML = '<option value="__ALL__">All Parent Categories</option>' +
      uniqueCats.map(c => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join('');
    if (uniqueCats.includes(prevCat)) masterRollupCategoryFilter.value = prevCat;
  }
}

function getFilteredMasterRollupRows() {
  const sourceRows = (masterRollupDedupCheck && masterRollupDedupCheck.checked)
    ? masterRollupState.dedupedRows
    : masterRollupState.rawRows;

  const wbFilter = masterRollupWorkbookFilter ? masterRollupWorkbookFilter.value : '__ALL__';
  const catFilter = masterRollupCategoryFilter ? masterRollupCategoryFilter.value : '__ALL__';
  const stFilter = masterRollupStatusFilter ? masterRollupStatusFilter.value : '__ALL__';
  const q = (masterRollupSearchInput ? masterRollupSearchInput.value : '').trim().toLowerCase();

  return sourceRows
    .filter(r => {
      if (wbFilter !== '__ALL__' && r.workbookName !== wbFilter) return false;
      if (catFilter !== '__ALL__' && r.parentCategory !== catFilter) return false;
      if (stFilter === '__OPEN__' && isCompletedStatus(r.status)) return false;
      if (stFilter === '__COMPLETE__' && !isCompletedStatus(r.status)) return false;
      if (q) {
        const hay = `${r.workbookName} ${r.sheetName} ${r.subject} ${r.ticket} ${r.account} ${r.action} ${r.parentCategory} ${r.notes} ${r.status}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    })
    .sort((a, b) => b.sheetMs - a.sheetMs || a.workbookName.localeCompare(b.workbookName));
}

function renderMasterRollupUI() {
  const baseRows = (masterRollupDedupCheck && masterRollupDedupCheck.checked)
    ? masterRollupState.dedupedRows
    : masterRollupState.rawRows;
  const filtered = getFilteredMasterRollupRows();

  const totalCount = baseRows.length;
  const completedCount = baseRows.filter(r => isCompletedStatus(r.status)).length;
  const openCount = totalCount - completedCount;
  const escalatedCount = baseRows.filter(r => /escalat|overdue|waiting/i.test(r.status || '')).length;
  const pct = totalCount > 0 ? Math.round((completedCount / totalCount) * 100) : 0;

  if (masterRollupSummaryGrid) {
    masterRollupSummaryGrid.innerHTML = `
      <div class="rollup-kpi-card">
        <span class="rollup-kpi-label">Workbooks Scanned</span>
        <span class="rollup-kpi-value">${masterRollupState.filesScanned.length}</span>
      </div>
      <div class="rollup-kpi-card">
        <span class="rollup-kpi-label">${masterRollupDedupCheck?.checked ? 'Unique Requests' : 'Total Daily Rows'}</span>
        <span class="rollup-kpi-value">${totalCount}</span>
      </div>
      <div class="rollup-kpi-card">
        <span class="rollup-kpi-label">Open / Unfinished</span>
        <span class="rollup-kpi-value kpi-warn">${openCount}</span>
      </div>
      <div class="rollup-kpi-card">
        <span class="rollup-kpi-label">Escalated / Waiting</span>
        <span class="rollup-kpi-value">${escalatedCount}</span>
      </div>
      <div class="rollup-kpi-card">
        <span class="rollup-kpi-label">Completed (${pct}%)</span>
        <span class="rollup-kpi-value kpi-good">${completedCount}</span>
      </div>
    `;
  }

  // Category Breakdown Pills
  if (masterRollupCategoryBar) {
    const countsByCat = new Map();
    baseRows.forEach(r => {
      countsByCat.set(r.parentCategory, (countsByCat.get(r.parentCategory) || 0) + 1);
    });
    const activeCat = masterRollupCategoryFilter ? masterRollupCategoryFilter.value : '__ALL__';
    const sortedCats = Array.from(countsByCat.entries()).sort((a, b) => b[1] - a[1]);
    masterRollupCategoryBar.innerHTML = sortedCats.length === 0
      ? ''
      : [
          `<button type="button" class="rollup-cat-pill ${activeCat === '__ALL__' ? 'active' : ''}" data-cat="__ALL__">All Categories <strong>(${totalCount})</strong></button>`,
          ...sortedCats.map(([cat, cnt]) => `
            <button type="button" class="rollup-cat-pill ${activeCat === cat ? 'active' : ''}" data-cat="${escapeHtml(cat)}">
              ${escapeHtml(cat)} <strong>(${cnt})</strong>
            </button>
          `)
        ].join('');
  }

  if (masterRollupStatsText) {
    masterRollupStatsText.textContent = `${filtered.length} of ${totalCount} shown`;
  }
  if (btnExportMasterRollupXlsx) {
    btnExportMasterRollupXlsx.disabled = filtered.length === 0;
  }

  if (!masterRollupBody) return;
  if (filtered.length === 0) {
    masterRollupBody.innerHTML = '<tr><td colspan="9" class="empty-table-cell">No aggregated requests match the current filter.</td></tr>';
    return;
  }

  const maxRender = 500;
  const slice = filtered.slice(0, maxRender);
  masterRollupBody.innerHTML = slice.map(r => {
    const statusBadgeClass = isCompletedStatus(r.status)
      ? 'badge-complete'
      : (/escalat|overdue/i.test(r.status) ? 'badge-escalated' : (/progress|waiting/i.test(r.status) ? 'badge-progress' : 'badge-pending'));
    const occNote = r.occurrences && r.occurrences > 1 ? ` <span class="control-label" title="Rolled across ${r.occurrences} daily tabs">(${r.occurrences}d)</span>` : '';
    return `
      <tr>
        <td><strong>${escapeHtml(r.workbookName.replace(/\.xlsx$/i, ''))}</strong></td>
        <td><span class="key-chip" style="cursor:default;">${escapeHtml(r.sheetName)}</span>${occNote}</td>
        <td>${escapeHtml(r.subject)}</td>
        <td>${r.ticket ? `<code>${escapeHtml(r.ticket)}</code>` : '—'}</td>
        <td>${escapeHtml(r.account || '—')}</td>
        <td>${escapeHtml(r.action || '—')}</td>
        <td><span class="badge badge-progress">${escapeHtml(r.parentCategory)}</span></td>
        <td class="notes-cell" title="${escapeHtml(r.notes)}">${escapeHtml(r.notes ? r.notes.slice(0, 140) : '—')}</td>
        <td><span class="badge ${statusBadgeClass}">${escapeHtml(r.status)}</span></td>
      </tr>
    `;
  }).join('');
}

async function exportMasterRollupToXlsx() {
  const rows = getFilteredMasterRollupRows();
  if (rows.length === 0) return;

  try {
    const outWb = new ExcelJS.Workbook();
    const ws = outWb.addWorksheet('Master Rollup');
    const headers = [
      'Workbook',
      'Latest Daily Tab',
      'Days Tracked',
      'Subject / Primary',
      'Ticket Number',
      'Account / Subtitle',
      'Requested Action / Subtype',
      'Parent Category',
      'Action Notes',
      'Status',
      'Tracking ID'
    ];
    const widths = [26, 16, 14, 34, 20, 24, 24, 24, 42, 16, 38];
    const r1 = ws.getRow(1);
    r1.height = 22;
    headers.forEach((h, i) => {
      ws.getColumn(i + 1).width = widths[i];
      const cell = r1.getCell(i + 1);
      cell.value = h;
      cell.font = { bold: true, color: { argb: 'FFF8FAFC' }, size: 11 };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E293B' } };
    });
    r1.commit();

    rows.forEach((r, idx) => {
      const row = ws.getRow(idx + 2);
      row.getCell(1).value = r.workbookName;
      row.getCell(2).value = r.sheetName;
      row.getCell(3).value = r.occurrences || 1;
      row.getCell(4).value = r.subject;
      row.getCell(5).value = r.ticket;
      row.getCell(6).value = r.account;
      row.getCell(7).value = r.action;
      row.getCell(8).value = r.parentCategory;
      row.getCell(9).value = r.notes;
      row.getCell(10).value = r.status;
      row.getCell(11).value = r.key;
      row.commit();
    });

    // Sheet 2: Category & Status Summary
    const sumWs = outWb.addWorksheet('Category Summary');
    sumWs.getColumn(1).width = 28;
    sumWs.getColumn(2).width = 16;
    sumWs.getColumn(3).width = 16;
    sumWs.getColumn(4).width = 16;
    const sr1 = sumWs.getRow(1);
    ['Parent Category', 'Total Requests', 'Open', 'Completed'].forEach((h, i) => {
      const c = sr1.getCell(i + 1);
      c.value = h;
      c.font = { bold: true, color: { argb: 'FFF8FAFC' }, size: 11 };
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E293B' } };
    });
    sr1.commit();

    const byCat = new Map();
    rows.forEach(r => {
      const entry = byCat.get(r.parentCategory) || { total: 0, open: 0, done: 0 };
      entry.total++;
      if (isCompletedStatus(r.status)) entry.done++;
      else entry.open++;
      byCat.set(r.parentCategory, entry);
    });
    Array.from(byCat.entries())
      .sort((a, b) => b[1].total - a[1].total)
      .forEach(([cat, stats], idx) => {
        const sr = sumWs.getRow(idx + 2);
        sr.getCell(1).value = cat;
        sr.getCell(2).value = stats.total;
        sr.getCell(3).value = stats.open;
        sr.getCell(4).value = stats.done;
        sr.commit();
      });

    const buf = await outWb.xlsx.writeBuffer();
    const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `Master_Tracker_Rollup_${getTodayFormatted()}.xlsx`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 5000);
    showToast(`Exported ${rows.length} aggregated rows to Master_Tracker_Rollup_${getTodayFormatted()}.xlsx`, 'success');
  } catch (err) {
    console.error('Export Master Rollup error:', err);
    showModalAlert({ title: 'Export Error', message: err.message, variant: 'danger' });
  }
}

async function openMasterRollupModal() {
  closeToolsMenu();
  if (!masterRollupModal) return;
  masterRollupModal.classList.add('open');
  await scanAndAggregateRollupFolder();
}

if (menuOpenMasterRollup) {
  menuOpenMasterRollup.addEventListener('click', openMasterRollupModal);
}
if (btnPickMasterRollupFolder) {
  btnPickMasterRollupFolder.addEventListener('click', async () => {
    try {
      if (typeof window.showDirectoryPicker !== 'function') return;
      rollupCustomDirHandle = await window.showDirectoryPicker({ mode: 'read' });
      await scanAndAggregateRollupFolder();
    } catch (err) {
      if (err.name !== 'AbortError') {
        showModalAlert({ title: 'Folder Selection Error', message: err.message });
      }
    }
  });
}
if (btnRefreshMasterRollup) {
  btnRefreshMasterRollup.addEventListener('click', scanAndAggregateRollupFolder);
}
if (btnExportMasterRollupXlsx) {
  btnExportMasterRollupXlsx.addEventListener('click', exportMasterRollupToXlsx);
}
if (btnCloseMasterRollup) {
  btnCloseMasterRollup.addEventListener('click', () => masterRollupModal.classList.remove('open'));
}
if (masterRollupModal) {
  masterRollupModal.addEventListener('click', (e) => {
    if (e.target === masterRollupModal) masterRollupModal.classList.remove('open');
  });
}
if (masterRollupSourceMode) {
  masterRollupSourceMode.addEventListener('change', scanAndAggregateRollupFolder);
}
if (masterRollupDedupCheck) {
  masterRollupDedupCheck.addEventListener('change', () => {
    populateMasterRollupFilterDropdowns();
    renderMasterRollupUI();
  });
}
[masterRollupWorkbookFilter, masterRollupCategoryFilter, masterRollupStatusFilter].forEach(el => {
  if (el) el.addEventListener('change', renderMasterRollupUI);
});
if (masterRollupSearchInput) {
  masterRollupSearchInput.addEventListener('input', renderMasterRollupUI);
}
if (masterRollupCategoryBar) {
  masterRollupCategoryBar.addEventListener('click', (e) => {
    const pill = e.target.closest('.rollup-cat-pill');
    if (!pill || !masterRollupCategoryFilter) return;
    masterRollupCategoryFilter.value = pill.dataset.cat || '__ALL__';
    renderMasterRollupUI();
  });
}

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
    supervisorSubPath: supervisorDirHandle ? supervisorDirHandle.name : '',
    templatesSubPath: templatesDirHandle ? templatesDirHandle.name : (teamRootDirHandle ? '_Templates' : ''),
    backupsSubPath: backupsDirHandle ? backupsDirHandle.name : '_Backups',
    lastWorkbookName: workingFileHandle ? workingFileHandle.name : (lastSavedWorkbookName || '')
  };
}

function buildWorkspaceConfigPayload({ includeDirectoryDescriptors = true } = {}) {
  const payload = {
    schema: 'TrackerUI_WorkspaceConfig_v2',
    appVersion: APP_VERSION,
    exportedAt: new Date().toISOString(),
    agentIdentity: {
      agentUuid: agentIdentity.agentUuid,
      agentName: agentIdentity.agentName,
      role: agentIdentity.role,
      defaultView: agentIdentity.defaultView
    },
    ledgerManifest: {
      ledgerId: typeof getEffectiveActiveLedgerId === 'function' ? getEffectiveActiveLedgerId() : '',
      ledgerName: typeof getEffectiveActiveLedgerName === 'function' ? getEffectiveActiveLedgerName() : ''
    },
    preferences: {
      themePreference,
      fontScalePercent,
      autoReconnectEnabled,
      hideCompletedRequests: Boolean(typeof hideCompletedRequests !== 'undefined' && hideCompletedRequests),
      hideUuidKey: Boolean(typeof hideUuidKey !== 'undefined' && hideUuidKey)
    },
    trackerProfiles,
    schemaOverrides: schemaOverridesStore,
    formLayouts: formLayoutsStore,
    tableColWidths: typeof tableColWidthsStore === 'object' && tableColWidthsStore ? tableColWidthsStore : {},
    actionCategoryOverrides: actionCategoryOverridesStore,
    referenceDefaults: {
      statuses: validationStatuses.length > 0 ? validationStatuses : DEFAULT_STATUSES,
      actions: validationActions.length > 0 ? validationActions : DEFAULT_ACTIONS
    }
  };
  if (includeDirectoryDescriptors) {
    payload.directoryDescriptors = buildWorkspaceDirectoryDescriptors();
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

async function applyImportedWorkspaceConfigPayload(parsed, { isStartupAutoCheck = false, reloadWorkbook = true } = {}) {
  if (!parsed || typeof parsed !== 'object') {
    throw new Error('Invalid JSON configuration object.');
  }

  if (parsed.agentIdentity && typeof parsed.agentIdentity === 'object' && typeof saveAgentIdentity === 'function') {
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
    tableColWidthsStore = isStartupAutoCheck
      ? { ...parsed.tableColWidths, ...(tableColWidthsStore || {}) }
      : { ...(tableColWidthsStore || {}), ...parsed.tableColWidths };
    if (typeof saveTableColWidthsStore === 'function') saveTableColWidthsStore();
    if (typeof applySavedTrackerTableColumnWidths === 'function') applySavedTrackerTableColumnWidths();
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

  if (targetView === 'master-rollup' && typeof openMasterRollupModal === 'function') {
    openMasterRollupModal();
  } else if (
    targetView === 'view-only-inspector' &&
    typeof openViewOnlyTrackerModal === 'function' &&
    workingFileHandle &&
    isActiveProfileMirrorEnabled()
  ) {
    openViewOnlyTrackerModal();
  } else if (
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
    if (agentIdentityDefaultViewSelect) {
      const curView = agentIdentityDefaultViewSelect.value;
      if (nextRole === 'supervisor' && curView === 'daily-tracker') {
        agentIdentityDefaultViewSelect.value = 'master-rollup';
      } else if (nextRole === 'agent' && curView === 'master-rollup') {
        agentIdentityDefaultViewSelect.value = 'daily-tracker';
      }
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

  // Non-destructive hydration when local profile settings are blank / unconfigured
  if (!agentIdentity.agentName && cfg.agentName) {
    const updates = { agentName: cfg.agentName };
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
      if (parsedWidths && typeof parsedWidths === 'object' && (!tableColWidthsStore || !tableColWidthsStore[cfg.tableColWidthsKey])) {
        if (!tableColWidthsStore || typeof tableColWidthsStore !== 'object') tableColWidthsStore = {};
        tableColWidthsStore[cfg.tableColWidthsKey] = parsedWidths;
        if (typeof saveTableColWidthsStore === 'function') saveTableColWidthsStore();
      }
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
  const savedSchemaOverride = getSavedSchemaOverrideForWorkbook(wbName, activeProfileId);
  const layoutKey = typeof getActiveFormLayoutSchemaKey === 'function' ? getActiveFormLayoutSchemaKey() : '';
  const layoutVal = (layoutKey && formLayoutsStore && formLayoutsStore[layoutKey]) ? formLayoutsStore[layoutKey] : null;
  const widthKey = typeof getActiveTrackerTableColWidthsKey === 'function' ? getActiveTrackerTableColWidthsKey() : '';
  const widthVal = (widthKey && tableColWidthsStore && tableColWidthsStore[widthKey]) ? tableColWidthsStore[widthKey] : null;
  const nowIso = new Date().toISOString();

  const kvPairs = [
    ['schemaVersion', 'TrackerUI_WorkbookConfig_v1'],
    ['appVersion', APP_VERSION],
    ['agentUuid', agentIdentity.agentUuid || ''],
    ['agentName', agentIdentity.agentName || ''],
    ['agentRole', agentIdentity.role || 'agent'],
    ['defaultView', agentIdentity.defaultView || 'daily-tracker'],
    ['profileId', activeProfileId || DEFAULT_TRACKER_PROFILE_ID],
    ['profileName', activeProf ? activeProf.name : 'Daily Tracker'],
    ['ledgerId', typeof getEffectiveActiveLedgerId === 'function' ? getEffectiveActiveLedgerId() : ''],
    ['ledgerName', typeof getEffectiveActiveLedgerName === 'function' ? getEffectiveActiveLedgerName() : ''],
    ['workbookName', wbName],
    ['mirrorEnabled', String(isActiveProfileMirrorEnabled())],
    ['jsonMirrorEnabled', String(isActiveProfileJsonMirrorEnabled())],
    ['schemaOverrideJson', savedSchemaOverride ? JSON.stringify(savedSchemaOverride) : ''],
    ['formLayoutKey', layoutKey],
    ['formLayoutJson', layoutVal ? JSON.stringify(layoutVal) : ''],
    ['tableColWidthsKey', widthKey],
    ['tableColWidthsJson', widthVal ? JSON.stringify(widthVal) : '']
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

      await attemptMirrorWrite(backupBuf, false);
      if (backupRestoreModal) backupRestoreModal.classList.remove('open');
      await scanDirectoryAndLoadWorkbooks(targetHandle.name);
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

// --- D. Team Root Directory Auto-Scaffolding & Startup .json Config (Queue #3) ---
async function writeStartupWorkspaceConfigJson() {
  const payloadJson = JSON.stringify(buildWorkspaceConfigPayload({ includeDirectoryDescriptors: true }), null, 2);
  let wrote = false;
  if (typeof window !== 'undefined') {
    window.__lastTrackerWorkbookWriteAt = Date.now();
  }
  if (teamRootDirHandle) {
    try {
      const cfgDir = await teamRootDirHandle.getDirectoryHandle('_Config', { create: true });
      const cfgFile = await cfgDir.getFileHandle('trackerui-config.json', { create: true });
      const writable = await cfgFile.createWritable();
      await writable.write(payloadJson);
      await writable.close();
      wrote = true;
    } catch (err) {
      console.warn('Could not write _Config/trackerui-config.json:', err);
    }
  }
  if (parentDirHandle) {
    try {
      const stateDir = await parentDirHandle.getDirectoryHandle('_State', { create: true });
      const stateCfg = await stateDir.getFileHandle('trackerui-config.json', { create: true });
      const writable = await stateCfg.createWritable();
      await writable.write(payloadJson);
      await writable.close();
      wrote = true;
    } catch (err) {
      console.warn('Could not write _State/trackerui-config.json:', err);
    }
  }
  if (typeof window !== 'undefined') {
    window.__lastTrackerWorkbookWriteAt = Date.now();
  }
  return wrote;
}

async function checkAndLoadStartupWorkspaceConfigJson({ fromHandle = null } = {}) {
  const tryReadConfigFromDir = async (dirHandle, subDirName, fileName) => {
    if (!dirHandle) return null;
    try {
      const targetDir = subDirName
        ? await dirHandle.getDirectoryHandle(subDirName, { create: false })
        : dirHandle;
      const fh = await targetDir.getFileHandle(fileName, { create: false });
      const file = await fh.getFile();
      return JSON.parse(await file.text());
    } catch (_) {
      return null;
    }
  };

  let parsed = null;
  if (teamRootDirHandle) {
    parsed = await tryReadConfigFromDir(teamRootDirHandle, '_Config', 'trackerui-config.json');
  }
  if (!parsed && (fromHandle || parentDirHandle)) {
    const baseDir = fromHandle || parentDirHandle;
    parsed =
      (await tryReadConfigFromDir(baseDir, '_State', 'trackerui-config.json')) ||
      (await tryReadConfigFromDir(baseDir, '_Config', 'trackerui-config.json')) ||
      (await tryReadConfigFromDir(baseDir, null, 'trackerui-config.json'));
  }
  if (!parsed) return false;

  try {
    await applyImportedWorkspaceConfigPayload(parsed, { isStartupAutoCheck: true, reloadWorkbook: false });
    return true;
  } catch (err) {
    console.warn('Startup trackerui-config.json skipped:', err);
    return false;
  }
}

async function scaffoldTeamRootDirectoryInteractive() {
  closeToolsMenu();
  if (typeof window.showDirectoryPicker !== 'function') {
    return showModalAlert({
      title: 'Browser Not Supported',
      message: 'Your browser does not support showDirectoryPicker. Please use Google Chrome in Desktop Mode.'
    });
  }

  let agentFolderLabel = agentIdentity.agentName;
  if (!agentFolderLabel) {
    const enteredName = await showModalPrompt({
      title: '🆔 Enter Your Agent Name First',
      badge: 'Team Root Setup',
      message:
        'Enter your Agent Name so TrackerUI can create your personal workspace folder under Agents/<AgentName>/ and store your identity in _Config/trackerui-config.json:',
      inputLabel: 'Agent Name',
      placeholder: 'e.g., Jane Doe',
      confirmText: 'Continue & Pick Team Root Folder'
    });
    if (!enteredName) return;
    agentFolderLabel = String(enteredName).replace(/\s+/g, ' ').trim();
    saveAgentIdentity({ agentName: agentFolderLabel });
  }

  const safeAgentFolder = agentFolderLabel.replace(/[<>:"/\\|?*]+/g, '_').trim() || 'DefaultAgent';

  let rootHandle = null;
  try {
    rootHandle = await window.showDirectoryPicker({ mode: 'readwrite' });
  } catch (err) {
    if (err.name !== 'AbortError') {
      await showModalAlert({
        title: 'Team Root Selection Error',
        message: err.message,
        variant: 'danger'
      });
    }
    return;
  }

  try {
    // Pre-flight read-only inspection to prevent nesting inside Agents/, an individual agent folder, or a reserved subfolder
    const rootNameTrimmed = String(rootHandle.name || '').trim();
    const rootNameLower = rootNameTrimmed.toLowerCase();
    const reservedSubfolderRegex = /^_(config|templates|viewonly_json|sharedqueue|ledger|backups|state|inbox)$/i;

    if (rootNameLower === 'agents' || reservedSubfolderRegex.test(rootNameTrimmed)) {
      await showModalAlert({
        title: '⚠️ Wrong Folder Level Selected',
        badge: rootNameTrimmed,
        message:
          `You selected the "${rootNameTrimmed}" subfolder instead of the parent Team Root folder.\n\n` +
          `Running Auto-Scaffold here would create nested folders like "${rootNameTrimmed}/Agents/..." and "${rootNameTrimmed}/_Config/".\n\n` +
          `Please run Auto-Scaffold again and select the parent folder one level ABOVE "${rootNameTrimmed}" (for example, "Trackers").`,
        variant: 'danger'
      });
      return;
    }

    const existingSubDirs = new Map(); // lowerName -> originalName
    let directXlsxCount = 0;
    for await (const entry of rootHandle.values()) {
      if (entry.kind === 'directory') {
        existingSubDirs.set(entry.name.toLowerCase(), entry.name);
      } else if (entry.kind === 'file' && entry.name.toLowerCase().endsWith('.xlsx') && !entry.name.startsWith('~$')) {
        directXlsxCount++;
      }
    }

    if (directXlsxCount > 0 || existingSubDirs.has('_backups') || existingSubDirs.has('_state')) {
      const clues = [];
      if (directXlsxCount > 0) clues.push(`${directXlsxCount} .xlsx workbook(s)`);
      if (existingSubDirs.has('_backups')) clues.push('_Backups/');
      if (existingSubDirs.has('_state')) clues.push('_State/');
      await showModalAlert({
        title: '⚠️ Individual Agent Folder Detected',
        badge: rootNameTrimmed,
        message:
          `"${rootNameTrimmed}" looks like an individual agent's workbook folder (found ${clues.join(', ')}) rather than the shared Team Root folder.\n\n` +
          `No folders were created. Please run Auto-Scaffold again and select the top-level Team Root folder (e.g., "Trackers" above "Agents/").`,
        variant: 'danger'
      });
      return;
    }

    const canonicalFolders = ['_Config', '_Templates', '_ViewOnly_JSON', '_SharedQueue', '_Ledger', 'Agents'];
    const presentFolders = canonicalFolders.filter(f => existingSubDirs.has(f.toLowerCase()));
    const missingFolders = canonicalFolders.filter(f => !existingSubDirs.has(f.toLowerCase()));

    let existingAgentFolderFound = false;
    if (existingSubDirs.has('agents')) {
      try {
        const agentsCheckDir = await rootHandle.getDirectoryHandle('Agents', { create: false });
        await agentsCheckDir.getDirectoryHandle(safeAgentFolder, { create: false });
        existingAgentFolderFound = true;
      } catch (_) { /* agent folder not yet created */ }
    }

    const summaryLines = [
      `Selected Team Root: "${rootNameTrimmed}"`,
      `Your Agent Folder: Agents/${safeAgentFolder} ${existingAgentFolderFound ? '(existing — will adopt)' : '(will create)'}`
    ];
    if (presentFolders.length > 0) {
      summaryLines.push(`Already Present (will adopt): ${presentFolders.join(', ')}`);
    }
    if (missingFolders.length > 0) {
      summaryLines.push(`Will Create: ${missingFolders.join(', ')}`);
    } else {
      summaryLines.push('All canonical Team Root folders already exist — will connect without overwriting.');
    }

    const proceedScaffold = await showModalConfirm({
      title: presentFolders.length > 0 ? '📂 Connect & Complete Team Root Folder?' : '📂 Scaffold New Team Root Folder?',
      badge: rootNameTrimmed,
      message: summaryLines.join('\n\n'),
      confirmText: presentFolders.length > 0 ? '✅ Confirm & Connect' : '✅ Create Folders & Connect',
      cancelText: 'Cancel'
    });
    if (!proceedScaffold) return;

    await rootHandle.getDirectoryHandle('_Config', { create: true });
    const tplDir = await rootHandle.getDirectoryHandle('_Templates', { create: true });
    await rootHandle.getDirectoryHandle('_ViewOnly_JSON', { create: true });
    const sqDir = await rootHandle.getDirectoryHandle('_SharedQueue', { create: true });
    await sqDir.getDirectoryHandle('items', { create: true });
    await sqDir.getDirectoryHandle('claims', { create: true });
    await rootHandle.getDirectoryHandle('_Ledger', { create: true });
    const agentsParent = await rootHandle.getDirectoryHandle('Agents', { create: true });
    const agentDir = await agentsParent.getDirectoryHandle(safeAgentFolder, { create: true });
    const bkpDir = await agentDir.getDirectoryHandle('_Backups', { create: true });
    await agentDir.getDirectoryHandle('_State', { create: true });

    teamRootDirHandle = rootHandle;
    cachedTeamRootDirHandle = rootHandle;
    parentDirHandle = agentDir;
    cachedDirHandle = agentDir;
    templatesDirHandle = tplDir;
    cachedTemplatesDirHandle = tplDir;
    backupsDirHandle = bkpDir;
    cachedBackupsDirHandle = bkpDir;
    autoReconnectGesturePending = false;

    const idbKeys = getProfileIDBKeys(activeProfileId);
    await Promise.all([
      saveHandleToIDB(idbKeys.teamRootKey, rootHandle),
      saveHandleToIDB(idbKeys.agentKey, agentDir),
      saveHandleToIDB(idbKeys.templatesKey, tplDir),
      saveHandleToIDB(idbKeys.backupsKey, bkpDir)
    ]);

    await checkAndLoadStartupWorkspaceConfigJson({ fromHandle: rootHandle });
    if (typeof ensureOrReadLedgerManifest === 'function') {
      await ensureOrReadLedgerManifest(rootHandle, { createIfMissing: true });
    }
    if (typeof checkAndOfferBrowserWipeStateRestore === 'function') {
      await checkAndOfferBrowserWipeStateRestore(agentDir);
    }
    await writeStartupWorkspaceConfigJson();
    if (typeof writeAgentPrivateStateSnapshot === 'function') {
      await writeAgentPrivateStateSnapshot({ silent: true }).catch(() => {});
    }

    btnReconnect.style.display = 'none';
    btnLinkFile.style.display = 'none';
    btnNewWorkbook.disabled = false;
    if (btnOpenBackupRestore) btnOpenBackupRestore.disabled = false;

    await scanTemplatesDirectory();
    updateAgentDirUI();
    updateSupervisorDirUI();
    updateTemplatesDirUI();
    await scanDirectoryAndLoadWorkbooks(lastSavedWorkbookName);
    if (typeof refreshSharedQueueBadgeCount === 'function') {
      refreshSharedQueueBadgeCount().catch(() => {});
    }

    const lidHint = (typeof getEffectiveActiveLedgerId === 'function' && getEffectiveActiveLedgerId())
      ? ` • Ledger ${getEffectiveActiveLedgerId().slice(0, 8)}...`
      : '';
    showToast(
      `📂 Scaffolded Team Root "${rootHandle.name}" → Agents/${safeAgentFolder}${lidHint}`,
      'success'
    );
  } catch (err) {
    console.error('Team Root scaffold error:', err);
    await showModalAlert({
      title: 'Team Root Scaffolding Failed',
      message: 'Could not scaffold Team Root folder structure: ' + err.message,
      variant: 'danger'
    });
  }
}

if (btnScaffoldTeamRoot) {
  btnScaffoldTeamRoot.addEventListener('click', scaffoldTeamRootDirectoryInteractive);
}

// ============================================================================
// 14. QUEUE #4: LEDGER BINDING, JSON MIRRORS, _STATE/ RECOVERY, _SHAREDQUEUE & CSV EXPORT
// ============================================================================
const STATE_SNAPSHOT_EXCLUDED_KEYS = new Set([
  'trackerui_instance_heartbeat_v1',
  'trackerui_instance_takeover_v1'
]);

let agentStateSnapshotTimer = null;
let wipedStatePromptShownInSession = false;
let sharedQueueModalEntries = [];
let sharedQueueScanningInFlight = false;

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
  const hasDir = Boolean(teamRootDirHandle || supervisorDirHandle || parentDirHandle);
  const hasRows = Array.isArray(allRows) && allRows.length > 0;
  if (typeof menuOpenSharedQueue !== 'undefined' && menuOpenSharedQueue) {
    menuOpenSharedQueue.disabled = !hasDir;
  }
  if (typeof btnOpenSharedQueue !== 'undefined' && btnOpenSharedQueue) {
    btnOpenSharedQueue.style.display = hasDir ? 'inline-flex' : 'none';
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
  const candidates = [teamRootDirHandle, supervisorDirHandle, parentDirHandle].filter(Boolean);
  for (const dir of candidates) {
    try {
      return await dir.getDirectoryHandle('_ViewOnly_JSON', { create });
    } catch (_) { /* try next */ }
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
    const timeline = entries.map(e => ({
      date: e.sheetName,
      sheetName: e.sheetName,
      rowNumber: e.rowNumber,
      status: e.status || '',
      notes: e.notes || ''
    }));
    const aggregatedNotes = entries
      .filter(e => e.notes && e.notes.trim() !== '')
      .map(e => `[${e.sheetName}] ${e.notes.trim()}`)
      .join('\n');

    let overdueInfo = { isOverdue: false, reason: '' };
    if (typeof evaluateRequestOverdueMetrics === 'function') {
      const ev = evaluateRequestOverdueMetrics({
        status: latest.status,
        firstSeenDate: first.sheetName,
        carryCount: uniqueSheets.size,
        targetDateStr: latest.sheetName
      });
      overdueInfo = {
        isOverdue: Boolean(ev && (ev.isOverdue || ev.alreadyOverdue)),
        reason: (ev && ev.reason) || ''
      };
    }

    const accessedMs = typeof getRowLastAccessedMs === 'function' ? getRowLastAccessedMs(trackingUuid) : 0;
    const actionCat = typeof resolveActionParentCategory === 'function'
      ? resolveActionParentCategory(latest.action || '')
      : '';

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
      notes: aggregatedNotes || latest.notes || '',
      status: latest.status || '',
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

  const agentUuid = (agentIdentity && UUID_REGEX.test(agentIdentity.agentUuid || ''))
    ? agentIdentity.agentUuid.toLowerCase()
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
      agentName: (agentIdentity && agentIdentity.agentName) || '',
      role: (agentIdentity && agentIdentity.role) || 'agent'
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
  if (typeof window !== 'undefined') {
    window.__lastTrackerWorkbookWriteAt = Date.now();
  }
  return true;
}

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
  if (parentDirHandle) {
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
  rowLastAccessedStore = loadSavedJsonMapFromStorage(ROW_LAST_ACCESSED_STORAGE_KEY);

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

// --- Conflict-Free Shared Request Queue (_SharedQueue/) ---
async function resolveSharedQueueDirHandle({ create = false } = {}) {
  const candidates = [teamRootDirHandle, supervisorDirHandle, parentDirHandle].filter(Boolean);
  for (const dir of candidates) {
    try {
      return await dir.getDirectoryHandle('_SharedQueue', { create });
    } catch (_) { /* try next */ }
  }
  return null;
}

function resolveWinningClaimForQueueItem(claimsList) {
  const activeClaims = (Array.isArray(claimsList) ? claimsList : [])
    .filter(c => c && c.claimState === 'claimed' && c.agentUuid);
  if (activeClaims.length === 0) return null;
  activeClaims.sort((a, b) => {
    const tA = Date.parse(a.claimedAt || '') || Number.MAX_SAFE_INTEGER;
    const tB = Date.parse(b.claimedAt || '') || Number.MAX_SAFE_INTEGER;
    if (tA !== tB) return tA - tB;
    return String(a.agentUuid).localeCompare(String(b.agentUuid));
  });
  return activeClaims[0];
}

async function scanSharedQueueState() {
  const sqDir = await resolveSharedQueueDirHandle({ create: false });
  if (!sqDir) {
    sharedQueueModalEntries = [];
    updateSharedQueueCountBadge(0);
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

  const activeLedgerId = getEffectiveActiveLedgerId();
  const claimsByTracking = new Map();
  if (claimsDir) {
    for await (const entry of claimsDir.values()) {
      if (entry.kind !== 'file' || !entry.name.toLowerCase().endsWith('.json')) continue;
      try {
        const parsed = JSON.parse(await (await entry.getFile()).text());
        if (!parsed || parsed.schemaVersion !== 'trackerui.queue.claim.v1') continue;
        if (activeLedgerId && parsed.ledgerId && parsed.ledgerId.toLowerCase() !== activeLedgerId) continue;
        const tid = String(parsed.trackingUuid || '').trim().toLowerCase();
        if (!tid) continue;
        if (!claimsByTracking.has(tid)) claimsByTracking.set(tid, []);
        claimsByTracking.get(tid).push(parsed);
      } catch (_) { /* skip malformed claim */ }
    }
  }

  const items = [];
  if (itemsDir) {
    for await (const entry of itemsDir.values()) {
      if (entry.kind !== 'file' || !entry.name.toLowerCase().endsWith('.json')) continue;
      try {
        const parsed = JSON.parse(await (await entry.getFile()).text());
        if (!parsed || parsed.schemaVersion !== 'trackerui.queue.item.v1') continue;
        if (activeLedgerId && parsed.ledgerId && parsed.ledgerId.toLowerCase() !== activeLedgerId) continue;
        const tid = String(parsed.trackingUuid || '').trim().toLowerCase();
        if (!tid) continue;
        const claims = claimsByTracking.get(tid) || [];
        const winningClaim = resolveWinningClaimForQueueItem(claims);
        items.push({
          ...parsed,
          trackingUuid: tid,
          winningClaim,
          allClaims: claims
        });
      } catch (_) { /* skip malformed item */ }
    }
  }

  const priorityRank = { Urgent: 0, High: 1, Normal: 2 };
  items.sort((a, b) => {
    const aOpen = a.winningClaim ? 1 : 0;
    const bOpen = b.winningClaim ? 1 : 0;
    if (aOpen !== bOpen) return aOpen - bOpen;
    const pA = priorityRank[a.priority] ?? 2;
    const pB = priorityRank[b.priority] ?? 2;
    if (pA !== pB) return pA - pB;
    return (Date.parse(b.createdAt || '') || 0) - (Date.parse(a.createdAt || '') || 0);
  });

  sharedQueueModalEntries = items;
  const openCount = items.filter(i => !i.winningClaim).length;
  updateSharedQueueCountBadge(openCount);
  return items;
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
  await scanSharedQueueState();
}

function renderSharedQueueModalList() {
  const container = document.getElementById('sharedQueueListContainer');
  const filterSel = document.getElementById('sqFilterSelect');
  const searchEl = document.getElementById('sqSearchInput');
  const statsEl = document.getElementById('sharedQueueStatsText');
  if (!container) return;

  const filterMode = filterSel ? filterSel.value : 'open';
  const q = searchEl ? searchEl.value.trim().toLowerCase() : '';
  const myUuid = (agentIdentity && agentIdentity.agentUuid ? agentIdentity.agentUuid : '').toLowerCase();

  const openTotal = sharedQueueModalEntries.filter(i => !i.winningClaim).length;
  const claimedTotal = sharedQueueModalEntries.length - openTotal;
  if (statsEl) {
    statsEl.textContent = `${openTotal} open • ${claimedTotal} claimed`;
  }

  const filtered = sharedQueueModalEntries.filter((item) => {
    if (filterMode === 'open' && item.winningClaim) return false;
    if (filterMode === 'mine' && (!item.winningClaim || item.winningClaim.agentUuid.toLowerCase() !== myUuid)) {
      return false;
    }
    if (q) {
      const p = item.payload || {};
      const hay = [
        p.subject, p.ticketNumber, p.brokerName, p.masterNumber,
        p.bidderNumber, p.requestedAction, p.yardNumber, p.lotNumbers,
        p.notes, item.trackingUuid, item.winningClaim ? item.winningClaim.agentName : ''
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
    const claim = item.winningClaim;
    const isMine = Boolean(claim && claim.agentUuid.toLowerCase() === myUuid);
    const prio = item.priority || 'Normal';
    const prioClass = prio === 'Urgent' ? 'badge-overdue' : (prio === 'High' ? 'badge-pending' : 'badge-progress');
    const claimBadge = claim
      ? `<span class="badge ${isMine ? 'badge-complete' : 'badge-waiting'}">${isMine ? 'Claimed by You' : `Claimed by ${escapeHtml(claim.agentName || claim.agentUuid.slice(0, 8))}`}</span>`
      : `<span class="badge badge-new">Open</span>`;
    const metaParts = [
      p.ticketNumber ? `Ticket: <strong>${escapeHtml(p.ticketNumber)}</strong>` : '',
      p.brokerName ? `Broker: <strong>${escapeHtml(p.brokerName)}</strong>` : '',
      p.masterNumber ? `Master: <strong>${escapeHtml(p.masterNumber)}</strong>` : '',
      p.yardNumber ? `Yard: <strong>${escapeHtml(p.yardNumber)}</strong>` : '',
      p.lotNumbers ? `Lot(s): <strong>${escapeHtml(p.lotNumbers)}</strong>` : ''
    ].filter(Boolean).join(' &bull; ');

    const actionBtn = !claim
      ? `<button type="button" class="btn-primary btn-sm sq-claim-btn" data-sq-claim="${escapeHtml(item.trackingUuid)}">⚡ Claim to Active Tab</button>`
      : (isMine
          ? `<button type="button" class="btn-dock-secondary btn-sm sq-release-btn" data-sq-release="${escapeHtml(item.trackingUuid)}">↩️ Release Claim</button>`
          : '');

    return `
      <div class="sq-item-card">
        <div class="sq-item-top">
          <div class="sq-item-title-row">
            <span class="badge ${prioClass}">${escapeHtml(prio)}</span>
            ${claimBadge}
            <strong class="sq-item-subject">${escapeHtml(p.subject || '(No Subject)')}</strong>
          </div>
          <div class="sq-item-actions">${actionBtn}</div>
        </div>
        ${metaParts ? `<div class="sq-item-meta">${metaParts}</div>` : ''}
        ${p.notes ? `<div class="sq-item-notes">${escapeHtml(p.notes)}</div>` : ''}
        <div class="sq-item-footer">
          <span>ID: <code>${escapeHtml(item.trackingUuid.slice(0, 8))}...</code></span>
          <span>Posted by ${escapeHtml((item.createdBy && item.createdBy.actorName) || 'Team')} (${escapeHtml((item.createdBy && item.createdBy.sourceApp) || 'TrackerUI')})</span>
        </div>
      </div>
    `;
  }).join('');
}

async function openSharedQueueModal() {
  closeToolsMenu();
  const modal = document.getElementById('sharedQueueModal');
  if (!modal) return;
  const ledgerBadge = document.getElementById('sharedQueueLedgerBadge');
  const lid = getEffectiveActiveLedgerId();
  const lname = getEffectiveActiveLedgerName();
  if (ledgerBadge) {
    ledgerBadge.textContent = lid ? `${lname || 'Ledger'} (${lid.slice(0, 8)}...)` : 'Folder Scope (No Ledger ID)';
  }
  modal.classList.add('open');
  const container = document.getElementById('sharedQueueListContainer');
  if (container) {
    container.innerHTML = `<div class="empty-table-cell">Scanning _SharedQueue/...</div>`;
  }
  await scanSharedQueueState();
  renderSharedQueueModalList();
}

async function claimSharedQueueItemToActiveTab(trackingUuid) {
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

  const sqDir = await resolveSharedQueueDirHandle({ create: true });
  if (!sqDir) return;
  const claimsDir = await sqDir.getDirectoryHandle('claims', { create: true });

  const myUuid = (agentIdentity && UUID_REGEX.test(agentIdentity.agentUuid || ''))
    ? agentIdentity.agentUuid.toLowerCase()
    : generateTrackingGuid();
  const myName = (agentIdentity && agentIdentity.agentName) || 'Agent';

  const claimPayload = {
    schemaVersion: 'trackerui.queue.claim.v1',
    ledgerId: getEffectiveActiveLedgerId() || item.ledgerId || '',
    trackingUuid,
    agentUuid: myUuid,
    agentName: myName,
    claimedAt: new Date().toISOString(),
    claimState: 'claimed',
    targetWorkbook: workingFileHandle.name,
    targetSheet: targetSheetName
  };

  const fh = await claimsDir.getFileHandle(`${trackingUuid}__${myUuid}.json`, { create: true });
  const writable = await fh.createWritable();
  await writable.write(JSON.stringify(claimPayload, null, 2));
  await writable.close();

  // Re-verify deterministic winner across any concurrent claims
  await scanSharedQueueState();
  const refreshed = sharedQueueModalEntries.find(i => i.trackingUuid === trackingUuid);
  if (refreshed && refreshed.winningClaim && refreshed.winningClaim.agentUuid.toLowerCase() !== myUuid) {
    renderSharedQueueModalList();
    return showModalAlert({
      title: 'Ticket Claimed by Another Agent',
      badge: refreshed.winningClaim.agentName || 'Claim Conflict',
      message: `Another agent (${refreshed.winningClaim.agentName || refreshed.winningClaim.agentUuid.slice(0, 8)}) claimed this ticket slightly earlier. Your workbook was not modified.`
    });
  }

  await loadWorkbookFromDisk(targetSheetName, { skipStagedRecoveryCheck: true });
  const ws = workbook.getWorksheet(targetSheetName);
  if (!ws) return;
  const colMap = getWorksheetColumnMap(ws);
  ws.getColumn(colMap.trackingCol).hidden = true;

  const p = item.payload || {};
  const nextRowNum = getNextEmptyRow(ws);
  const excelRow = ws.getRow(nextRowNum);
  const inProgressLabel = typeof resolveInProgressStatusLabel === 'function'
    ? resolveInProgressStatusLabel()
    : 'In Progress';

  writeItemToWorksheetRow(excelRow, nextRowNum, {
    subject: p.subject || '',
    ticket: (p.ticketNumber || '').toUpperCase(),
    broker: p.brokerName || '',
    master: (p.masterNumber || '').toUpperCase(),
    bidder: (p.bidderNumber || '').toUpperCase(),
    action: p.requestedAction || '',
    yard: (p.yardNumber || '').toUpperCase(),
    lots: p.lotNumbers || '',
    notes: p.notes || '',
    status: p.status && p.status.toLowerCase() !== 'new' ? p.status : inProgressLabel,
    key: trackingUuid,
    customValues: p.customValues || null
  }, colMap);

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
  const sqDir = await resolveSharedQueueDirHandle({ create: false });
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

function wireSharedQueueModalEvents() {
  const modal = document.getElementById('sharedQueueModal');
  if (!modal) return;
  const closeBtn = document.getElementById('btnCloseSharedQueue');
  const refreshBtn = document.getElementById('btnRefreshSharedQueue');
  const togglePostBtn = document.getElementById('btnToggleSqPostForm');
  const cancelPostBtn = document.getElementById('btnCancelSqPost');
  const postForm = document.getElementById('sharedQueuePostForm');
  const filterSel = document.getElementById('sqFilterSelect');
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
  if (searchEl) searchEl.addEventListener('input', renderSharedQueueModalList);

  const sqBrokerEl = document.getElementById('sqBroker');
  const sqMasterEl = document.getElementById('sqMaster');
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

  if (postForm) {
    postForm.addEventListener('submit', async (e) => {
      e.preventDefault();
      const sqDir = await resolveSharedQueueDirHandle({ create: true });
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
          ticketNumber: String(document.getElementById('sqTicket')?.value || '').trim().toUpperCase(),
          masterTicketNumber: '',
          subTicketNumbers: [],
          brokerName: String(document.getElementById('sqBroker')?.value || '').trim(),
          masterNumber: String(document.getElementById('sqMaster')?.value || '').trim().toUpperCase(),
          bidderNumber: String(document.getElementById('sqBidder')?.value || '').trim().toUpperCase(),
          requestedAction: String(document.getElementById('sqAction')?.value || '').trim(),
          yardNumber: String(document.getElementById('sqYard')?.value || '').trim().toUpperCase(),
          lotNumbers: String(document.getElementById('sqLots')?.value || '').trim(),
          notes: String(document.getElementById('sqNotes')?.value || '').trim(),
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
        await claimSharedQueueItemToActiveTab(claimBtn.dataset.sqClaim);
        return;
      }
      const releaseBtn = e.target.closest('.sq-release-btn');
      if (releaseBtn && releaseBtn.dataset.sqRelease) {
        await releaseSharedQueueItemClaim(releaseBtn.dataset.sqRelease);
      }
    });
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


