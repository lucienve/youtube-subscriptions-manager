// Version: 1.3
// Purpose: Reusable helper functions for API calls and configuration.

/**
 * Determines whether an error indicates YouTube API quota exhaustion.
 *
 * @param {any} err - The error or exception object to check.
 * @return {boolean} True if quota exceeded, false otherwise.
 */
function isQuotaExceededError(err) {
  const visited = new Set();
  let current = err;

  while (current) {
    if (typeof current === 'object') {
      if (visited.has(current)) break;
      visited.add(current);
    }

    const rawMsg = typeof current === 'string'
      ? current
      : (current.message != null
        ? String(current.message)
        : (typeof current.toString === 'function' ? String(current) : ''));
    const msg = rawMsg.toLowerCase();

    if (
      msg.includes('quotaexceeded') ||
      msg.includes('dailylimitexceeded') ||
      msg.includes('quota exceeded') ||
      msg.includes('daily limit exceeded') ||
      /\bexceeded\b[\s\S]*\bquota\b/.test(msg)
    ) {
      return true;
    }

    if (typeof current === 'object' && current.details && Array.isArray(current.details.errors)) {
      if (current.details.errors.some(e => e && (e.reason === 'quotaExceeded' || e.reason === 'dailyLimitExceeded'))) {
        return true;
      }
    }

    current = (typeof current === 'object') ? current.cause : null;
  }

  return false;
}

/**
 * Reads Columns A and B from the 'Settings' sheet in a single RPC.
 *
 * @param {Sheet} settingsSheet - The 'Settings' sheet object.
 * @return {Array<Array<any>>} - 2D array of [label, value] rows, or empty array if sheet is empty.
 */
function getSettingsData(settingsSheet) {
  const lastRow = settingsSheet.getLastRow();
  if (lastRow < 1) return [];
  return settingsSheet.getRange(1, 1, lastRow, 2).getValues();
}

/**
 * Reads the 'Settings' sheet to map Playlist Names to IDs.
 * If IDs are missing, it searches YouTube and updates the sheet.
 *
 * @param {Sheet} settingsSheet - The 'Settings' sheet object.
 * @param {Object} [options] - Optional settings, e.g. { silentUi: boolean, settingsData: Array<Array<any>> }.
 * @return {Object} - A map of { 'PlaylistName': 'PlaylistId' }.
 */
function refreshPlaylistConfig(settingsSheet, options) {
  const silentUi = Boolean(options && options.silentUi);
  const data = (options && Array.isArray(options.settingsData))
    ? options.settingsData
    : getSettingsData(settingsSheet);
  if (data.length < 1) return {};

  let headerIndex = -1;
  for (let i = 0; i < data.length; i++) {
    const colA = String(data[i][0]).trim();
    const colB = String(data[i][1]).trim();
    if (colA === 'Playlist Name' && colB === 'Playlist ID') {
      headerIndex = i;
      break;
    }
  }

  if (headerIndex === -1) {
    if (!silentUi) {
      SpreadsheetApp.getUi().alert('Could not find "Playlist Name" and "Playlist ID" headers in Columns A & B of the Settings sheet.');
    }
    return {};
  }

  const map = {};
  const missingIds = [];

  for (let i = headerIndex + 1; i < data.length; i++) {
    const name = String(data[i][0] || '').trim();
    const id = String(data[i][1] || '').trim();
    if (name !== '') {
      if (id !== '') {
        map[name] = id;
      } else {
        missingIds.push({ name: name, rowIndex: i + 1 });
      }
    }
  }

  if (missingIds.length > 0) {
    SpreadsheetApp.getActiveSpreadsheet().toast('Looking up missing IDs...');
    const myPlaylists = {};
    let pageToken = '';
    try {
      do {
        const response = YouTube.Playlists.list('snippet', {
          mine: true,
          maxResults: 50,
          pageToken: pageToken,
          fields: 'nextPageToken,items(id,snippet/title)'
        });
        if (response && response.items) {
          response.items.forEach(pl => {
            if (pl.snippet && pl.snippet.title) {
              myPlaylists[pl.snippet.title.trim()] = pl.id;
            }
          });
        }
        pageToken = response ? response.nextPageToken : null;
      } while (pageToken);
    } catch (e) {
      if (e.message && (e.message.includes('Channel not found') || e.message.includes('channelNotFound'))) {
        console.error('YouTube channel not found. Ensure the Google Account has a linked YouTube channel.');
        if (!silentUi) {
          SpreadsheetApp.getUi().alert('YouTube Channel Required: Your Google Account does not have an active YouTube channel. A channel is required to look up playlists. Please check the "Ensure You Have a YouTube Channel" section in the README for instructions, or enter Playlist IDs manually.');
        }
      } else {
        console.error('Error fetching playlists: ' + e.message);
        if (!silentUi) {
          SpreadsheetApp.getUi().alert('Error fetching playlists: ' + e.message);
        }
      }
    }

    missingIds.forEach(item => {
      const foundId = myPlaylists[item.name];
      if (foundId) {
        map[item.name] = foundId;
        settingsSheet.getRange(item.rowIndex, 2).setValue(foundId);
        data[item.rowIndex - 1][1] = foundId;
      }
    });
  }
  return map;
}

/**
 * Adds a video to a specific YouTube playlist via the API.
 *
 * @param {string} playlistId - The YouTube Playlist ID.
 * @param {string} videoId - The YouTube Video ID.
 * @return {void}
 */
function addToPlaylist(playlistId, videoId) {
  const resource = {
    snippet: {
      playlistId: playlistId,
      resourceId: { kind: 'youtube#video', videoId: videoId }
    }
  };
  try {
    YouTube.PlaylistItems.insert(resource, 'snippet');
  } catch (e) {
    console.error(`Failed to add video ${videoId} to playlist ${playlistId}: ${e.message}`);
    throw new Error(`Playlist insertion failed: ${e.message}`, {cause: e});
  }
}

/**
 * Fetches ALL subscribed channels for the authenticated user.
 * Handles pagination automatically. Returns null on error to prevent partial fetches.
 *
 * @return {Array<string>|null} - Array of Channel IDs or null on failure.
 */
function getAllSubscriptions() {
  const channels = [];
  let pageToken = '';
  try {
    do {
      const response = YouTube.Subscriptions.list('snippet', {
        mine: true,
        maxResults: 50,
        pageToken: pageToken,
        fields: 'nextPageToken,items(snippet/resourceId/channelId)'
      });
      if (response && response.items) {
        response.items.forEach(item => {
          if (item && item.snippet && item.snippet.resourceId && item.snippet.resourceId.channelId) {
            channels.push(item.snippet.resourceId.channelId);
          }
        });
      }
      pageToken = response ? response.nextPageToken : null;
    } while (pageToken);
  } catch (e) {
    if (e.message && (e.message.includes('Channel not found') || e.message.includes('channelNotFound'))) {
      console.error('YouTube channel not found. Cannot fetch subscriptions.');
      SpreadsheetApp.getUi().alert('YouTube Channel Required: Your Google Account does not have an active YouTube channel. A channel is required to fetch your subscriptions. Please check the "Ensure You Have a YouTube Channel" section in the README for instructions.');
    } else {
      console.error('Error fetching subscriptions: ' + e.message);
      SpreadsheetApp.getUi().alert('Error fetching subscriptions: ' + e.message);
    }
    return null;
  }
  return channels;
}

/**
 * Converts ISO 8601 duration (e.g. P1D, PT1H2M10S) to decimal minutes (e.g., 1.50).
 * Handles LIVE/Upcoming events by checking for zero duration.
 *
 * @param {string} isoDuration - The raw duration string from YouTube API.
 * @return {string} - Decimal minutes (e.g. "5.50") or "LIVE/UPCOMING".
 */
function parseDuration(isoDuration) {
  if (!isoDuration || isoDuration === 'P0D') return 'LIVE/UPCOMING';

  const match = isoDuration.match(/^P(?:(\d+)D)?(?:T(?:(\d+)H)?(?:(\d+)M)?(?:(\d+)S)?)?$/);
  if (!match) return 'LIVE/UPCOMING';

  const days = parseInt(match[1] || '0', 10);
  const hours = parseInt(match[2] || '0', 10);
  const mins = parseInt(match[3] || '0', 10);
  const secs = parseInt(match[4] || '0', 10);

  // Calculate total minutes
  const totalMinutes = (days * 1440) + (hours * 60) + mins + (secs / 60);

  if (totalMinutes === 0) return 'LIVE/UPCOMING';

  // Return formatted to 2 decimal places (e.g., "1.25")
  return totalMinutes.toFixed(2);
}

/**
 * Escapes a string to prevent formula injection and preserve literal leading
 * single quotes in Google Sheets.
 * Prefixes values starting with =, +, -, or @ (with optional leading whitespace
 * or invisible characters), as well as values starting with a single quote ('),
 * because Google Sheets strips a single leading apostrophe as a text marker.
 *
 * @param {any} value - The value to escape.
 * @return {any} - The escaped value.
 */
function escapeFormula(value) {
  if (typeof value === 'string' && (value.startsWith("'") || /^[\s\u200B\uFEFF\xA0]*[=+\-@]/.test(value))) {
    return "'" + value;
  }
  return value;
}

/**
 * Retrieves a setting value from Column B by matching its label in Column A.
 *
 * @param {Sheet} settingsSheet - The 'Settings' sheet object.
 * @param {string} label - The setting label to look for.
 * @param {Array<Array<any>>} [cachedData] - Optional pre-fetched Columns A & B data.
 * @return {any} - The setting value, or empty string if not found.
 */
function getSettingValue(settingsSheet, label, cachedData) {
  const data = Array.isArray(cachedData) ? cachedData : getSettingsData(settingsSheet);
  if (data.length < 1) return '';
  const target = String(label).trim().toLowerCase();
  for (let i = 0; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === target) {
      return data[i][1];
    }
  }
  return '';
}

/**
 * Sets multiple setting values in Columns A & B using batched sheet RPCs.
 * Updates existing rows in contiguous column-B batches before inserting any
 * new rows above the playlist table headers (or appending when headers are
 * absent). Mutates cachedData only after each sheet write succeeds.
 *
 * @param {Sheet} settingsSheet - The 'Settings' sheet object.
 * @param {Array<Array<any>>} updates - Array of [label, value] pairs to write.
 * @param {Array<Array<any>>} [cachedData] - Optional pre-fetched Columns A & B data to reuse and keep in sync.
 * @return {void}
 */
function setSettingValues(settingsSheet, updates, cachedData) {
  if (!Array.isArray(updates) || updates.length === 0) return;

  const deduped = new Map();
  for (let i = 0; i < updates.length; i++) {
    const entry = updates[i];
    if (!Array.isArray(entry) || entry.length < 2) continue;
    const key = String(entry[0]).trim().toLowerCase();
    if (key === '') continue;
    deduped.set(key, [entry[0], entry[1]]);
  }
  if (deduped.size === 0) return;

  const data = Array.isArray(cachedData) ? cachedData : getSettingsData(settingsSheet);
  const existingRowMap = new Map();
  let headerRow = -1;

  for (let i = 0; i < data.length; i++) {
    const colA = String(data[i][0]).trim();
    const key = colA.toLowerCase();
    if (key !== '' && !existingRowMap.has(key)) {
      existingRowMap.set(key, i + 1);
    }
    if (headerRow === -1 && colA === 'Playlist Name' && String(data[i][1]).trim() === 'Playlist ID') {
      headerRow = i + 1;
    }
  }

  const existingUpdates = [];
  const newRows = [];

  for (const [key, pair] of deduped.entries()) {
    if (existingRowMap.has(key)) {
      existingUpdates.push({ row: existingRowMap.get(key), value: pair[1] });
    } else {
      newRows.push([pair[0], pair[1]]);
    }
  }

  // Write existing-row updates before insertions so row indices remain valid
  if (existingUpdates.length > 0) {
    existingUpdates.sort((a, b) => a.row - b.row);

    let startRow = existingUpdates[0].row;
    let batchValues = [[existingUpdates[0].value]];

    for (let i = 1; i < existingUpdates.length; i++) {
      const update = existingUpdates[i];
      if (update.row === startRow + batchValues.length) {
        batchValues.push([update.value]);
      } else {
        settingsSheet.getRange(startRow, 2, batchValues.length, 1).setValues(batchValues);
        for (let offset = 0; offset < batchValues.length; offset++) {
          data[startRow - 1 + offset][1] = batchValues[offset][0];
        }
        startRow = update.row;
        batchValues = [[update.value]];
      }
    }

    settingsSheet.getRange(startRow, 2, batchValues.length, 1).setValues(batchValues);
    for (let offset = 0; offset < batchValues.length; offset++) {
      data[startRow - 1 + offset][1] = batchValues[offset][0];
    }
  }

  if (newRows.length > 0) {
    if (headerRow !== -1) {
      settingsSheet.insertRowsBefore(headerRow, newRows.length);
      settingsSheet.getRange(headerRow, 1, newRows.length, 2).setValues(newRows);
      data.splice(headerRow - 1, 0, ...newRows.map(r => [r[0], r[1]]));
    } else {
      // Fallback: If no playlist headers found, append all new rows at the end
      const nextRow = Math.max(1, data.length + 1);
      settingsSheet.getRange(nextRow, 1, newRows.length, 2).setValues(newRows);
      data.push(...newRows.map(r => [r[0], r[1]]));
    }
  }
}

/**
 * Sets a setting value in Column B by matching its label in Column A.
 * If the setting label is not found, it inserts a new row immediately above
 * the playlist table headers and writes the setting there.
 *
 * @param {Sheet} settingsSheet - The 'Settings' sheet object.
 * @param {string} label - The setting label.
 * @param {any} value - The value to store.
 * @param {Array<Array<any>>} [cachedData] - Optional pre-fetched Columns A & B data to reuse and keep in sync.
 * @return {void}
 */
function setSettingValue(settingsSheet, label, value, cachedData) {
  setSettingValues(settingsSheet, [[label, value]], cachedData);
}

/**
 * Groups sorted row numbers into contiguous ranges.
 * Used to optimize row deletion by batching contiguous deletions.
 *
 * @param {Array<number>} rows - Sorted array of row indices to delete.
 * @return {Array<Object>} - Array of {start: number, count: number} ranges.
 */
function getDeleteRanges(rows) {
  if (!rows || rows.length === 0) return [];

  const ranges = [];
  let start = rows[0];
  let count = 1;

  for (let i = 1; i < rows.length; i++) {
    if (rows[i] === start + count) {
      count++;
    } else {
      ranges.push({ start: start, count: count });
      start = rows[i];
      count = 1;
    }
  }
  ranges.push({ start: start, count: count });
  return ranges;
}

if (typeof module !== 'undefined') {
  module.exports = {
    isQuotaExceededError,
    getSettingsData,
    refreshPlaylistConfig,
    addToPlaylist,
    getAllSubscriptions,
    parseDuration,
    escapeFormula,
    getSettingValue,
    setSettingValues,
    setSettingValue,
    getDeleteRanges
  };
}
