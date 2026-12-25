// Version: 1.2
// Purpose: Handles the removal of duplicate videos from a specified playlist.

const DEDUPLICATE_DEFAULT_BATCH_CAP = 100;
const DEDUPLICATE_MAX_BATCH_CAP = 190;
const DEDUPLICATE_MAX_EXECUTION_MS = 270000;
const DEDUPLICATE_QUOTA_COST_PER_REMOVAL = 50;

/**
 * Displays the HTML dialog for the user to select a playlist to deduplicate.
 */
function showDeduplicateDialog() {
  const html = HtmlService.createHtmlOutputFromFile('Dialog_Deduplicate')
      .setWidth(450)
      .setHeight(460);
  SpreadsheetApp.getUi().showModalDialog(html, 'Remove Duplicates');
}

/**
 * Called by the HTML dialog to populate the dropdown.
 * Retrieves all playlist names from the Settings tab.
 *
 * @return {Array<string>} Array of playlist names.
 */
function getPlaylistNames() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settingsSheetName = (typeof SHEET_SETTINGS !== 'undefined') ? SHEET_SETTINGS : 'Settings';
  const settingsSheet = ss.getSheetByName(settingsSheetName);
  if (!settingsSheet) return [];

  // Reuse existing function from Library.js with silentUi to avoid blocking alerts during dialog load
  const map = refreshPlaylistConfig(settingsSheet, { silentUi: true });
  return Object.keys(map);
}

/**
 * Normalizes a requested deduplication batch cap to a safe integer between 1 and
 * DEDUPLICATE_MAX_BATCH_CAP, falling back to DEDUPLICATE_DEFAULT_BATCH_CAP for
 * missing, non-finite, non-numeric, or sub-1 values.
 *
 * @param {number} batchCap - Requested maximum number of duplicate removals per run.
 * @return {number} Clamped positive integer batch cap.
 */
function normalizeDeduplicateBatchCap(batchCap) {
  if (typeof batchCap !== 'number' || !Number.isFinite(batchCap)) {
    return DEDUPLICATE_DEFAULT_BATCH_CAP;
  }
  const floored = Math.floor(batchCap);
  if (floored < 1) {
    return DEDUPLICATE_DEFAULT_BATCH_CAP;
  }
  return Math.min(floored, DEDUPLICATE_MAX_BATCH_CAP);
}

/**
 * Scans a YouTube playlist for duplicate videos while preserving each video's
 * first occurrence. Requests only the required fields to reduce payload size.
 *
 * @param {string} playlistId - The YouTube playlist ID to scan.
 * @return {Object} Scan summary with { totalItems, duplicateIds, scanPages }.
 */
function scanPlaylistForDuplicates(playlistId) {
  let pageToken = '';
  let scanPages = 0;
  let totalItems = 0;
  const seenVideoIds = new Set();
  const duplicateIds = [];

  do {
    let response;
    try {
      response = YouTube.PlaylistItems.list('snippet', {
        playlistId: playlistId,
        maxResults: 50,
        pageToken: pageToken,
        fields: 'nextPageToken,items(id,snippet/resourceId/videoId)'
      });
    } catch (e) {
      const errMsg = (e && e.message) ? e.message : String(e);
      console.error(`Failed to list items for deduplication: ${errMsg}`);
      throw new Error(`Error fetching playlist items: ${errMsg}`, { cause: e });
    }
    scanPages++;

    if (response && Array.isArray(response.items)) {
      response.items.forEach(item => {
        const videoId = item && item.snippet && item.snippet.resourceId && item.snippet.resourceId.videoId;
        if (!videoId) return;

        totalItems++;
        if (seenVideoIds.has(videoId)) {
          if (item.id) {
            duplicateIds.push(item.id);
          }
        } else {
          seenVideoIds.add(videoId);
        }
      });
    }
    pageToken = response ? response.nextPageToken : null;
  } while (pageToken);

  return {
    totalItems: totalItems,
    duplicateIds: duplicateIds,
    scanPages: scanPages
  };
}

/**
 * Scans a configured playlist without removing items and returns duplicate
 * counts and quota defaults for the HTML preview dialog. Calls
 * refreshPlaylistConfig, which may fill in missing Playlist IDs in Settings.
 *
 * @param {string} playlistName - The configured playlist name from Settings.
 * @return {Object} Preview summary including duplicate count and cap defaults.
 */
function previewPlaylistDuplicates(playlistName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settingsSheetName = (typeof SHEET_SETTINGS !== 'undefined') ? SHEET_SETTINGS : 'Settings';
  const settingsSheet = ss.getSheetByName(settingsSheetName);

  if (!settingsSheet) {
    throw new Error('Settings sheet not found.');
  }

  const playlistMap = refreshPlaylistConfig(settingsSheet, { silentUi: true });
  const playlistId = Object.prototype.hasOwnProperty.call(playlistMap, playlistName)
    ? playlistMap[playlistName]
    : null;

  if (!playlistId) {
    throw new Error('Playlist ID not found for: ' + playlistName);
  }

  const scan = scanPlaylistForDuplicates(playlistId);
  return {
    playlistName: playlistName,
    totalItems: scan.totalItems,
    duplicateCount: scan.duplicateIds.length,
    defaultBatchCap: DEDUPLICATE_DEFAULT_BATCH_CAP,
    maxBatchCap: DEDUPLICATE_MAX_BATCH_CAP,
    quotaCostPerRemoval: DEDUPLICATE_QUOTA_COST_PER_REMOVAL,
    scanPages: scan.scanPages
  };
}

/**
 * Core logic to remove duplicate videos from a playlist with batch-cap,
 * quota-exceeded, and elapsed-time safeguards.
 * Called from the HTML dialog after a user selects a playlist.
 *
 * @param {string} playlistName - The name of the playlist to deduplicate.
 * @param {number} [batchCap] - Optional maximum number of duplicates to remove in this run.
 * @return {Object} Structured summary of the deduplication run.
 */
function deduplicatePlaylist(playlistName, batchCap) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settingsSheetName = (typeof SHEET_SETTINGS !== 'undefined') ? SHEET_SETTINGS : 'Settings';
  const settingsSheet = ss.getSheetByName(settingsSheetName);

  if (!settingsSheet) {
    throw new Error('Settings sheet not found.');
  }

  const lock = (typeof LockService !== 'undefined') ? LockService.getDocumentLock() : null;
  if (lock && !lock.tryLock(0)) {
    throw new Error('Another YouTube Tools operation is currently running. Please wait for it to complete.');
  }

  try {
    const startTime = Date.now();
    const effectiveCap = normalizeDeduplicateBatchCap(batchCap);
    const playlistMap = refreshPlaylistConfig(settingsSheet, { silentUi: true });
    const playlistId = Object.prototype.hasOwnProperty.call(playlistMap, playlistName)
      ? playlistMap[playlistName]
      : null;

    if (!playlistId) {
      throw new Error('Playlist ID not found for: ' + playlistName);
    }

    ss.toast('Fetching playlist items...', 'Deduplicate');

    // 1. Fetch all items and identify duplicates inside the lock
    const scan = scanPlaylistForDuplicates(playlistId);
    const toDelete = scan.duplicateIds;
    const totalDuplicates = toDelete.length;

    // 2. Report if no duplicates
    if (totalDuplicates === 0) {
      ss.toast('No duplicates found.', 'Complete', 5);
      return {
        success: true,
        removedCount: 0,
        totalDuplicates: 0,
        remainingCount: 0,
        failedCount: 0,
        incomplete: false,
        reason: null,
        batchCap: effectiveCap,
        estimatedQuotaUsed: scan.scanPages,
        message: 'No duplicates found.'
      };
    }

    // 3. Delete duplicates up to the batch cap and execution time limit
    const maxToRemove = Math.min(totalDuplicates, effectiveCap);
    const batchCapHit = totalDuplicates > effectiveCap;
    const initialMsg = batchCapHit
      ? `Removing ${maxToRemove} of ${totalDuplicates} duplicates...`
      : `Removing ${totalDuplicates} ${totalDuplicates === 1 ? 'duplicate' : 'duplicates'}...`;
    ss.toast(initialMsg, 'Processing');

    let removedCount = 0;
    let failedCount = 0;
    let quotaHit = false;
    let timeLimitHit = false;

    for (let i = 0; i < maxToRemove; i++) {
      if (Date.now() - startTime >= DEDUPLICATE_MAX_EXECUTION_MS) {
        timeLimitHit = true;
        break;
      }

      try {
        YouTube.PlaylistItems.remove(toDelete[i]);
        removedCount++;
        // Sleep slightly to avoid exceeding API rate limits on fast successive calls
        if (typeof Utilities !== 'undefined' && Utilities.sleep) {
          Utilities.sleep(200);
        }
      } catch (e) {
        const errMsg = (e && e.message) ? e.message : String(e);
        console.error(`Error removing duplicate item ${toDelete[i]}: ${errMsg}`);
        failedCount++;

        if (isQuotaExceededError(e)) {
          quotaHit = true;
          break;
        }
      }
    }

    const remainingCount = totalDuplicates - removedCount;
    const estimatedQuotaUsed = scan.scanPages + (removedCount * DEDUPLICATE_QUOTA_COST_PER_REMOVAL);

    if (failedCount > 0) {
      const totalWord = totalDuplicates === 1 ? 'duplicate' : 'duplicates';
      let msg = `Removed ${removedCount} of ${totalDuplicates} ${totalWord} (${remainingCount} remaining), but ${failedCount} removal(s) failed.`;
      if (quotaHit) {
        msg += ' YouTube API quota limit reached.';
      } else if (timeLimitHit) {
        msg += ' Stopped early to avoid execution timeout.';
      } else if (batchCapHit) {
        msg += ` Stopped at batch cap of ${effectiveCap}.`;
      }
      ss.toast(msg, 'Incomplete', 10);
      throw new Error(msg);
    }

    if (timeLimitHit || batchCapHit) {
      const reason = timeLimitHit ? 'time_limit_reached' : 'batch_cap_reached';
      const totalWord = totalDuplicates === 1 ? 'duplicate' : 'duplicates';
      const detail = timeLimitHit
        ? 'Stopped early to avoid execution timeout. Run again to continue.'
        : `Batch cap of ${effectiveCap} reached. Run again to continue.`;
      const msg = `Removed ${removedCount} of ${totalDuplicates} ${totalWord} (${remainingCount} remaining). ${detail}`;
      ss.toast(msg, 'Incomplete', 10);
      return {
        success: true,
        removedCount: removedCount,
        totalDuplicates: totalDuplicates,
        remainingCount: remainingCount,
        failedCount: 0,
        incomplete: true,
        reason: reason,
        batchCap: effectiveCap,
        estimatedQuotaUsed: estimatedQuotaUsed,
        message: msg
      };
    }

    const removedWord = removedCount === 1 ? 'duplicate' : 'duplicates';
    const msg = `Removed ${removedCount} ${removedWord} successfully.`;
    ss.toast(msg, 'Complete', 10);
    return {
      success: true,
      removedCount: removedCount,
      totalDuplicates: totalDuplicates,
      remainingCount: 0,
      failedCount: 0,
      incomplete: false,
      reason: null,
      batchCap: effectiveCap,
      estimatedQuotaUsed: estimatedQuotaUsed,
      message: msg
    };
  } finally {
    if (lock) {
      lock.releaseLock();
    }
  }
}

// Export for testing if needed
if (typeof module !== 'undefined') {
  module.exports = {
    DEDUPLICATE_DEFAULT_BATCH_CAP,
    DEDUPLICATE_MAX_BATCH_CAP,
    DEDUPLICATE_MAX_EXECUTION_MS,
    DEDUPLICATE_QUOTA_COST_PER_REMOVAL,
    showDeduplicateDialog,
    getPlaylistNames,
    normalizeDeduplicateBatchCap,
    scanPlaylistForDuplicates,
    previewPlaylistDuplicates,
    deduplicatePlaylist
  };
}
