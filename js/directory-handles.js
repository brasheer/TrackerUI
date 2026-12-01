// ============================================================================
// directory-handles.js — IndexedDB Directory Handles, Folder Pickers,
//                        Auto-Reconnect, Multi-Profile Runtime Switching,
//                        Team Root Scaffolding & First-Connect Agent Prompt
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

function updateTeamRootDirUI() {
  if (typeof btnTeamRootDir === 'undefined' || !btnTeamRootDir) return;
  const setLabel = (txt) => {
    if (typeof teamRootDirLabel !== 'undefined' && teamRootDirLabel) teamRootDirLabel.textContent = txt;
    else btnTeamRootDir.textContent = txt;
  };
  if (teamRootDirHandle) {
    setLabel(`Team Root: ${teamRootDirHandle.name}`);
    btnTeamRootDir.title = `Connected to Team Root "${teamRootDirHandle.name}" (_SharedQueue, _ViewOnly_JSON, _Config). Click to switch.`;
    btnTeamRootDir.classList.add('custom-active');
    if (typeof btnResetTeamRootDir !== 'undefined' && btnResetTeamRootDir) {
      btnResetTeamRootDir.style.display = 'inline-block';
    }
  } else if (cachedTeamRootDirHandle) {
    setLabel(`Reconnect Team Root: ${cachedTeamRootDirHandle.name}`);
    btnTeamRootDir.title = `Click to reconnect saved Team Root folder "${cachedTeamRootDirHandle.name}"`;
    btnTeamRootDir.classList.add('custom-active');
    if (typeof btnResetTeamRootDir !== 'undefined' && btnResetTeamRootDir) {
      btnResetTeamRootDir.style.display = 'inline-block';
    }
  } else {
    setLabel('Team Root Folder: Not Linked');
    btnTeamRootDir.title = 'Connect existing Team Root folder (_SharedQueue, _ViewOnly_JSON, _Config) synced with LedgerUI';
    btnTeamRootDir.classList.remove('custom-active');
    if (typeof btnResetTeamRootDir !== 'undefined' && btnResetTeamRootDir) {
      btnResetTeamRootDir.style.display = 'none';
    }
  }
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

let reconnectInFlightPromise = null;

async function verifyDirectoryHandleAccess(handle, mode = 'readwrite', { allowPrompt = false } = {}) {
  if (!handle) return { ok: false, reason: 'missing' };
  try {
    let perm = await handle.queryPermission({ mode });
    if (perm !== 'granted' && allowPrompt) {
      perm = await handle.requestPermission({ mode });
    }
    if (perm !== 'granted') {
      return { ok: false, reason: 'permission' };
    }
    // Probe disk readability so moved/deleted OneDrive/local folders fail cleanly instead of hanging startup
    const iter = handle.values();
    await iter.next();
    return { ok: true };
  } catch (err) {
    if (err && (err.name === 'NotFoundError' || err.name === 'TypeMismatchError')) {
      return { ok: false, reason: 'stale', error: err };
    }
    if (err && (err.name === 'NotAllowedError' || err.name === 'SecurityError')) {
      return { ok: false, reason: 'permission', error: err };
    }
    return { ok: false, reason: 'error', error: err };
  }
}

async function attemptReconnectFolders({ requestPermissionIfNeeded = true, silent = false } = {}) {
  if (!cachedDirHandle) return false;
  if (reconnectInFlightPromise) {
    return await reconnectInFlightPromise;
  }

  reconnectInFlightPromise = (async () => {
    const idbKeys = getProfileIDBKeys(activeProfileId);
    try {
      let primaryAlreadyGranted = false;
      try {
        primaryAlreadyGranted = (await cachedDirHandle.queryPermission({ mode: 'readwrite' })) === 'granted';
      } catch (_) {
        primaryAlreadyGranted = false;
      }

      const primaryCheck = await verifyDirectoryHandleAccess(cachedDirHandle, 'readwrite', {
        allowPrompt: requestPermissionIfNeeded
      });

      if (!primaryCheck.ok) {
        if (primaryCheck.reason === 'stale') {
          cachedDirHandle = null;
          parentDirHandle = null;
          await deleteHandleFromIDB(idbKeys.agentKey);
          resetActiveTrackerUIDisconnectedState();
          if (!silent) {
            showToast('Saved Agent Folder was moved or deleted — please select it again.', 'warning');
          }
        }
        return false;
      }

      parentDirHandle = cachedDirHandle;
      autoReconnectGesturePending = false;
      btnReconnect.style.display = 'none';
      btnLinkFile.style.display = 'none';
      btnNewWorkbook.disabled = false;
      if (btnOpenBackupRestore) btnOpenBackupRestore.disabled = false;

      // Secondary handles must NEVER block primary folder reconnect or trigger conflicting permission prompts
      if (cachedTeamRootDirHandle && !teamRootDirHandle) {
        const trCheck = await verifyDirectoryHandleAccess(cachedTeamRootDirHandle, 'readwrite', {
          allowPrompt: requestPermissionIfNeeded && primaryAlreadyGranted
        });
        if (trCheck.ok) {
          teamRootDirHandle = cachedTeamRootDirHandle;
        } else if (trCheck.reason === 'stale') {
          cachedTeamRootDirHandle = null;
          await deleteHandleFromIDB(idbKeys.teamRootKey);
        }
      }

      if (cachedSupervisorDirHandle && !supervisorDirHandle) {
        const supCheck = await verifyDirectoryHandleAccess(cachedSupervisorDirHandle, 'readwrite', {
          allowPrompt: false
        });
        if (supCheck.ok) {
          supervisorDirHandle = cachedSupervisorDirHandle;
        } else if (supCheck.reason === 'stale') {
          cachedSupervisorDirHandle = null;
          await deleteHandleFromIDB(idbKeys.supervisorKey);
        }
      }

      if (cachedTemplatesDirHandle && !templatesDirHandle) {
        const tplCheck = await verifyDirectoryHandleAccess(cachedTemplatesDirHandle, 'read', {
          allowPrompt: false
        });
        if (tplCheck.ok) {
          templatesDirHandle = cachedTemplatesDirHandle;
          await scanTemplatesDirectory();
        } else if (tplCheck.reason === 'stale') {
          cachedTemplatesDirHandle = null;
          await deleteHandleFromIDB(idbKeys.templatesKey);
        }
      }

      if (cachedBackupsDirHandle && !backupsDirHandle) {
        const bkpCheck = await verifyDirectoryHandleAccess(cachedBackupsDirHandle, 'readwrite', {
          allowPrompt: false
        });
        if (bkpCheck.ok) {
          backupsDirHandle = cachedBackupsDirHandle;
        } else if (bkpCheck.reason === 'stale') {
          cachedBackupsDirHandle = null;
          await deleteHandleFromIDB(idbKeys.backupsKey);
        }
      }

      if (typeof checkAndLoadStartupWorkspaceConfigJson === 'function') {
        await checkAndLoadStartupWorkspaceConfigJson({ fromHandle: parentDirHandle });
      }
      if (typeof ensureOrReadLedgerManifest === 'function' && (teamRootDirHandle || parentDirHandle)) {
        await ensureOrReadLedgerManifest(teamRootDirHandle || parentDirHandle, { createIfMissing: false });
      }
      if (typeof checkAndOfferBrowserWipeStateRestore === 'function') {
        await checkAndOfferBrowserWipeStateRestore(parentDirHandle || teamRootDirHandle);
      }

      updateAgentDirUI();
      updateSupervisorDirUI();
      updateTemplatesDirUI();
      updateTeamRootDirUI();

      await scanDirectoryAndLoadWorkbooks(lastSavedWorkbookName);
      if (typeof ensureAgentNameConfiguredOnConnect === 'function') {
        await ensureAgentNameConfiguredOnConnect();
      }
      if (typeof refreshSharedQueueBadgeCount === 'function') {
        refreshSharedQueueBadgeCount().catch(() => {});
      }
      if (typeof applyAgentDefaultViewOnStartup === 'function') {
        applyAgentDefaultViewOnStartup();
      }
      return true;
    } catch (err) {
      // Roll back connected UI flags so Reconnect / Select Folder buttons never stay hidden
      parentDirHandle = null;
      resetActiveTrackerUIDisconnectedState();
      if (!silent) {
        console.error('Reconnect folder error:', err);
        await showModalAlert({
          title: 'Could Not Reconnect Folder',
          message: err.message
        });
      } else {
        console.warn('Silent auto-reconnect failed:', err);
      }
      return false;
    }
  })();

  try {
    return await reconnectInFlightPromise;
  } finally {
    reconnectInFlightPromise = null;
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
  updateTeamRootDirUI();

  if (savedAgentHandle && autoReconnectEnabled) {
    const connectedImmediately = await attemptReconnectFolders({
      requestPermissionIfNeeded: false,
      silent: true
    });
    if (!connectedImmediately && cachedDirHandle) {
      // Browser requires a user gesture after full restart before requestPermission() can fire.
      autoReconnectGesturePending = true;
      setReconnectButtonText(`Auto-Reconnect (${cachedDirHandle.name})`);
      setStatus('Click anywhere to auto-reconnect folder', 'warning');

      const onFirstUserGesture = async (evt) => {
        if (!autoReconnectGesturePending || !autoReconnectEnabled || parentDirHandle || !cachedDirHandle) {
          document.removeEventListener('click', onFirstUserGesture);
          return;
        }
        // Ignore clicks on controls that handle folder selection/reconnection or menu controls themselves
        if (
          evt.target.closest('#chkAutoReconnect') ||
          evt.target.closest('#btnReconnect') ||
          evt.target.closest('#btnLinkFile') ||
          evt.target.closest('#menuSelectAgentFolder') ||
          evt.target.closest('#btnResetAgentDir') ||
          evt.target.closest('#setupMenuWrap') ||
          evt.target.closest('#toolsMenuWrap') ||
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
    if (typeof ensureAgentNameConfiguredOnConnect === 'function') {
      await ensureAgentNameConfiguredOnConnect();
    }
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
  updateTeamRootDirUI();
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

async function connectExistingTeamRootFolderInteractive({ fromQueueModal = false } = {}) {
  closeToolsMenu();
  try {
    if (typeof window.showDirectoryPicker !== 'function') {
      return showModalAlert({
        title: 'Browser Not Supported',
        message: 'Your browser does not support showDirectoryPicker. Please use Chrome or Edge over localhost or HTTPS.'
      });
    }

    let rootDir = null;
    if (cachedTeamRootDirHandle && !teamRootDirHandle) {
      const check = await verifyDirectoryHandleAccess(cachedTeamRootDirHandle, 'readwrite', { allowPrompt: true });
      if (check.ok) {
        rootDir = cachedTeamRootDirHandle;
      } else if (check.reason === 'stale') {
        cachedTeamRootDirHandle = null;
        await deleteHandleFromIDB(getProfileIDBKeys(activeProfileId).teamRootKey);
      }
    }

    if (!rootDir) {
      rootDir = await window.showDirectoryPicker({ mode: 'readwrite' });
    }

    const rootNameTrimmed = String(rootDir.name || '').trim();
    const rootNameLower = rootNameTrimmed.toLowerCase();
    const reservedSubfolderRegex = /^_(config|templates|viewonly_json|sharedqueue|ledger|backups|state|inbox)$/i;
    if (rootNameLower === 'agents' || reservedSubfolderRegex.test(rootNameTrimmed)) {
      await showModalAlert({
        title: '⚠️ Wrong Folder Level Selected',
        badge: rootNameTrimmed,
        message:
          `You selected "${rootNameTrimmed}" instead of the parent Team Root folder.\n\n` +
          `Please select the top-level Team Root folder above "_SharedQueue" and "Agents".`,
        variant: 'danger'
      });
      return false;
    }

    teamRootDirHandle = rootDir;
    cachedTeamRootDirHandle = rootDir;
    const idbKeys = getProfileIDBKeys(activeProfileId);
    await saveHandleToIDB(idbKeys.teamRootKey, rootDir);

    // Detect whether this looks like a Team Root and adopt ledger-manifest.json / _Templates / Agents/<Name>
    let hasSharedQueueOrTeamSubdirs = false;
    try {
      await rootDir.getDirectoryHandle('_SharedQueue', { create: false });
      hasSharedQueueOrTeamSubdirs = true;
    } catch (_) { /* ignore */ }
    if (!hasSharedQueueOrTeamSubdirs) {
      try {
        await rootDir.getDirectoryHandle('Agents', { create: false });
        hasSharedQueueOrTeamSubdirs = true;
      } catch (_) { /* ignore */ }
    }

    if (typeof ensureOrReadLedgerManifest === 'function') {
      await ensureOrReadLedgerManifest(rootDir, { createIfMissing: hasSharedQueueOrTeamSubdirs });
    }
    if (typeof checkAndLoadStartupWorkspaceConfigJson === 'function') {
      await checkAndLoadStartupWorkspaceConfigJson({ fromHandle: rootDir });
    }

    if (!templatesDirHandle) {
      try {
        const tplDir = await rootDir.getDirectoryHandle('_Templates', { create: false });
        templatesDirHandle = tplDir;
        cachedTemplatesDirHandle = tplDir;
        await saveHandleToIDB(idbKeys.templatesKey, tplDir);
        await scanTemplatesDirectory();
      } catch (_) { /* no _Templates */ }
    }

    if (!parentDirHandle && agentIdentity && agentIdentity.agentName) {
      const safeAgentFolder = agentIdentity.agentName.replace(/[<>:"/\\|?*]+/g, '_').replace(/\s+/g, ' ').trim();
      if (safeAgentFolder) {
        try {
          const agentsDir = await rootDir.getDirectoryHandle('Agents', { create: false });
          const agentDir = await agentsDir.getDirectoryHandle(safeAgentFolder, { create: false });
          parentDirHandle = agentDir;
          cachedDirHandle = agentDir;
          await saveHandleToIDB(idbKeys.agentKey, agentDir);
          btnReconnect.style.display = 'none';
          btnLinkFile.style.display = 'none';
          btnNewWorkbook.disabled = false;
          if (btnOpenBackupRestore) btnOpenBackupRestore.disabled = false;
          await scanDirectoryAndLoadWorkbooks(lastSavedWorkbookName);
        } catch (_) { /* agent folder not matched automatically */ }
      }
    }

    updateAgentDirUI();
    updateTemplatesDirUI();
    updateTeamRootDirUI();
    if (typeof refreshSharedQueueBadgeCount === 'function') {
      await refreshSharedQueueBadgeCount().catch(() => {});
    }
    if (fromQueueModal && typeof renderSharedQueueModalList === 'function') {
      renderSharedQueueModalList();
    }
    const lidHint = (typeof getEffectiveActiveLedgerId === 'function' && getEffectiveActiveLedgerId())
      ? ` • Ledger ${getEffectiveActiveLedgerId().slice(0, 8)}...`
      : '';
    showToast(`📂 Linked Team Root "${rootDir.name}"${lidHint}.`, 'success');
    return true;
  } catch (err) {
    if (err && err.name !== 'AbortError') {
      await showModalAlert({
        title: 'Team Root Folder Error',
        message: 'Could not connect Team Root folder: ' + err.message,
        variant: 'danger'
      });
    }
    return false;
  }
}

if (typeof btnTeamRootDir !== 'undefined' && btnTeamRootDir) {
  btnTeamRootDir.addEventListener('click', () => connectExistingTeamRootFolderInteractive({ fromQueueModal: false }));
}
if (typeof btnResetTeamRootDir !== 'undefined' && btnResetTeamRootDir) {
  btnResetTeamRootDir.addEventListener('click', async () => {
    closeToolsMenu();
    teamRootDirHandle = null;
    cachedTeamRootDirHandle = null;
    await deleteHandleFromIDB(getProfileIDBKeys(activeProfileId).teamRootKey);
    updateTeamRootDirUI();
    if (typeof refreshSharedQueueBadgeCount === 'function') {
      refreshSharedQueueBadgeCount().catch(() => {});
    }
    showToast('Cleared saved Team Root folder link.', 'info');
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
  updateTeamRootDirUI();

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
      updateTeamRootDirUI();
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
    updateTeamRootDirUI();
    await scanDirectoryAndLoadWorkbooks(lastSavedWorkbookName);
    if (typeof ensureAgentNameConfiguredOnConnect === 'function') {
      await ensureAgentNameConfiguredOnConnect();
    }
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

// --- Auto-Prompt Agent Name on First Folder Connect ---
let missingAgentNamePromptShownInSession = false;

async function ensureAgentNameConfiguredOnConnect() {
  if (missingAgentNamePromptShownInSession) return false;
  if (agentIdentity && agentIdentity.agentName && agentIdentity.agentName.trim()) {
    return false;
  }
  missingAgentNamePromptShownInSession = true;

  const rawFolderName = parentDirHandle && parentDirHandle.name ? parentDirHandle.name.trim() : '';
  const suggestedName =
    rawFolderName &&
    !/^(trackers|agents|defaultagent)$/i.test(rawFolderName) &&
    !rawFolderName.startsWith('_')
      ? rawFolderName
      : '';

  const enteredName = await showModalPrompt({
    title: '👋 Welcome — Set Your Agent Name',
    badge: 'One-Time Setup',
    message:
      'No Agent Name was found for this browser or workbook yet.\n\n' +
      'Enter your name so your tracker saves, backups, and LedgerUI mirrors are labeled automatically (your unique Agent UUIDv4 is already generated):',
    inputLabel: 'Agent Name',
    defaultValue: suggestedName,
    placeholder: 'e.g., Elena Rostova',
    confirmText: 'Save Agent Name',
    validate: (val) => (!val || !val.trim() ? 'Please enter your Agent Name.' : null)
  });

  if (!enteredName || !String(enteredName).trim()) return false;
  const saved = saveAgentIdentity({ agentName: enteredName });
  scheduleAgentPrivateStateSnapshot();
  if (teamRootDirHandle) {
    writeStartupWorkspaceConfigJson().catch(() => {});
  }
  if (workbook && workingFileHandle) {
    await saveWorkbookToDisk({ silentLockAlert: true });
  }
  showToast(`Saved Agent Name "${saved.agentName}" (${saved.agentUuid.slice(0, 8)}...).`, 'success');
  return true;
}
