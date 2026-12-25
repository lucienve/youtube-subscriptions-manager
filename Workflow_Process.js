// Version: 1.6
// Purpose: Handles user actions (moving videos to playlists or discarding them) and logging history.

/**
 * Reads user selections from the 'Videos' sheet.
 * - If a playlist is selected: Adds video to YouTube playlist, logs to History, deletes row.
 * - If NO playlist is selected: Logs as _DISCARD_ to History, deletes row.
 * - If unknown playlist: Marks cell with error note, increments failure count, leaves row.
 * - VIDEO ID VALIDATION: Normalizes videoId (trims whitespace and strips a leading apostrophe).
 *   Completely blank rows are skipped silently; rows with missing videoId that contain a
 *   playlist selection or video metadata are flagged with an error note without calling the
 *   YouTube API or logging to History.
 * - SAFETY: Stops cleanly before Google Apps Script's 6-minute timeout (MAX_EXECUTION_MS) or
 *   when daily quota is reached, and flushes batched error notes, row deletions, and History
 *   entries in a finally block so partial progress is saved on early exit or mid-loop errors.
 * - MAINTENANCE: Trims History tab if it exceeds 2000 rows.
 *
 * No parameters.
 * No return value.
 */
function processSelectedVideos() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const videoSheet = ss.getSheetByName(SHEET_VIDEOS);
  const settingsSheet = ss.getSheetByName(SHEET_SETTINGS);
  const historySheetName = (typeof SHEET_HISTORY !== 'undefined') ? SHEET_HISTORY : 'History';
  const historySheet = ss.getSheetByName(historySheetName);

  if (!videoSheet || !settingsSheet || !historySheet) {
    SpreadsheetApp.getUi().alert(`Required sheet(s) "${SHEET_VIDEOS}", "${SHEET_SETTINGS}", or "${historySheetName}" not found.`);
    return;
  }

  const lock = (typeof LockService !== 'undefined') ? LockService.getDocumentLock() : null;
  if (lock && !lock.tryLock(0)) {
    SpreadsheetApp.getUi().alert('Another YouTube Tools operation is currently running. Please wait for it to complete.');
    return;
  }

  try {
    const MAX_EXECUTION_MS = 270000;
    const startTime = Date.now();
    const playlistIds = refreshPlaylistConfig(settingsSheet);

    const lastRow = videoSheet.getLastRow();
    if (lastRow < 2) {
      SpreadsheetApp.getUi().alert('No videos to process.');
      return;
    }

    // Read 7 columns: [Dest, Thumb, Duration, Channel, Title, ID, Date]
    const range = videoSheet.getRange(2, 1, lastRow - 1, 7);
    const data = range.getValues();

    let videosAdded = 0;
    let videosDiscarded = 0;
    let videosFailed = 0;
    const historyLog = [];
    const rowsToDelete = [];
    let quotaHit = false;
    let timeLimitHit = false;
    const noteUpdates = new Map();
    let flushError = null;

    ss.toast('Processing videos...', 'Step 1/1');

    try {
      // Loop forwards to safely process in chronological order
      for (let i = 0; i < data.length; i++) {
        // --- QUOTA BRAKE ---
        if (videosAdded >= 190) {
          quotaHit = true;
          break; // Stop immediately to prevent API ban
        }

        // --- TIME LIMIT BRAKE ---
        if (Date.now() - startTime >= MAX_EXECUTION_MS) {
          timeLimitHit = true;
          break;
        }

        const [rawChoice, , duration, channel, title, rawVideoId] = data[i];
        const choice = (rawChoice !== null && rawChoice !== undefined) ? String(rawChoice).trim() : '';
        const videoId = (rawVideoId !== null && rawVideoId !== undefined)
          ? String(rawVideoId).trim().replace(/^'/, '').trim()
          : '';

        // Skip completely blank rows and flag rows missing a video ID when data is present
        if (!videoId) {
          const hasChannel = channel !== null && channel !== undefined && String(channel).trim() !== '';
          const hasTitle = title !== null && title !== undefined && String(title).trim() !== '';
          if (choice || hasChannel || hasTitle) {
            videosFailed++;
            noteUpdates.set(i, 'Error: Missing Video ID.');
          }
          continue;
        }

        // Case 1: Playlist Selected
        if (choice && playlistIds[choice]) {
          try {
            addToPlaylist(playlistIds[choice], videoId);

            historyLog.push([
              new Date(),
              escapeFormula(channel),
              escapeFormula(title),
              escapeFormula(duration),
              escapeFormula(choice)
            ]);

            rowsToDelete.push(i + 2);
            videosAdded++;
          } catch (e) {
            console.error(`Failed to add: ${e.message}`);
            videosFailed++;
            noteUpdates.set(i, `Error: ${e.message}`);

            if (isQuotaExceededError(e)) {
              quotaHit = true;
              break;
            }
          }
        }
        // Case 2: No Selection (Discard)
        else if (!choice || choice === '') {
          historyLog.push([
            new Date(),
            escapeFormula(channel),
            escapeFormula(title),
            escapeFormula(duration),
            '_DISCARD_'
          ]);

          rowsToDelete.push(i + 2);
          videosDiscarded++;
        }
        // Case 3: Unknown / Invalid Selection
        else {
          videosFailed++;
          noteUpdates.set(i, `Error: Playlist "${choice}" not found in Settings.`);
        }

        // --- PROGRESS TOAST ---
        const processedCount = i + 1;
        if (processedCount % 10 === 0) {
          ss.toast(`Processed ${processedCount} of ${data.length} videos...`, 'Progress');
        }
      }
    } finally {
      // 1. Apply batched error notes before row deletion so offsets stay aligned with data
      if (noteUpdates.size > 0) {
        try {
          const notesRange = videoSheet.getRange(2, 1, data.length, 1);
          const existingNotes = notesRange.getNotes();
          noteUpdates.forEach((note, rowOffset) => {
            if (existingNotes[rowOffset]) {
              existingNotes[rowOffset][0] = note;
            }
          });
          notesRange.setNotes(existingNotes);
        } catch (err) {
          console.error(`Failed to write batched error notes: ${err.message}`);
          if (!flushError) {
            flushError = err;
          }
        }
      }

      // 2. Group contiguous rows to delete them in batches, reducing sheet API overhead
      if (rowsToDelete.length > 0) {
        try {
          const deleteRanges = getDeleteRanges(rowsToDelete);

          // Delete ranges in reverse order (bottom to top) to prevent shifting subsequent indices
          for (let i = deleteRanges.length - 1; i >= 0; i--) {
            const delRange = deleteRanges[i];
            const maxRows = videoSheet.getMaxRows();
            const frozenRows = videoSheet.getFrozenRows();

            // Prevent "cannot delete all non-frozen rows" error
            if (maxRows - delRange.count <= frozenRows) {
              const needed = frozenRows + 1 - (maxRows - delRange.count);
              videoSheet.insertRowsAfter(maxRows, needed);
              videoSheet.getRange(maxRows + 1, 1, needed, 7)
                .setBackground(null)
                .clearDataValidations()
                .clearNote();
              videoSheet.setRowHeights(maxRows + 1, needed, 21);
            }
            videoSheet.deleteRows(delRange.start, delRange.count);
          }
        } catch (err) {
          console.error(`Failed to delete processed rows: ${err.message}`);
          if (!flushError) {
            flushError = err;
          }
        }
      }

      // 3. Write History Log
      if (historyLog.length > 0) {
        try {
          const startRow = historySheet.getLastRow() + 1;
          historySheet.getRange(startRow, 1, historyLog.length, 5).setValues(historyLog);
        } catch (err) {
          console.error(`Failed to write history log: ${err.message}`);
          if (!flushError) {
            flushError = err;
          }
        }
      }

      // 4. Commit buffered sheet mutations before releasing the lock
      if (noteUpdates.size > 0 || rowsToDelete.length > 0 || historyLog.length > 0) {
        try {
          SpreadsheetApp.flush();
        } catch (err) {
          console.error(`Failed to flush spreadsheet updates: ${err.message}`);
          if (!flushError) {
            flushError = err;
          }
        }
      }
    }

    if (flushError) {
      throw flushError;
    }

    // --- AUTO-TRIM HISTORY ---
    const MAX_HISTORY_ROWS = 2000;
    const currentHistoryRows = historySheet.getLastRow();

    if (currentHistoryRows > MAX_HISTORY_ROWS) {
      const rowsToTrim = currentHistoryRows - MAX_HISTORY_ROWS;
      // Delete oldest rows (after header)
      historySheet.deleteRows(2, rowsToTrim);
      console.log(`Auto-trimmed ${rowsToTrim} old rows from History.`);
    }

    // Final Feedback
    const header = timeLimitHit ? 'Processing Paused (Time Limit Reached).' : 'Processing Complete.';
    let message = `${header}\n\nAdded: ${videosAdded}\nDiscarded: ${videosDiscarded}`;
    if (videosFailed > 0) {
      message += `\nFailed / Unresolved: ${videosFailed}`;
    }

    if (quotaHit) {
      message += `\n\n⚠️ WARNING: DAILY QUOTA LIMIT REACHED.\nProcessing stopped to prevent a 24-hour API ban.\nPlease wait until tomorrow to process more.`;
      SpreadsheetApp.getUi().alert(message);
    } else if (timeLimitHit) {
      message += `\n\nExecution stopped early to avoid Google Apps Script's 6-minute timeout. Progress so far has been saved. Run "Process Selected" again to process the remaining rows.`;
      SpreadsheetApp.getUi().alert(message);
    } else if (videosFailed > 0) {
      SpreadsheetApp.getUi().alert(message);
    } else {
      ss.toast(message, 'Done', 5);
    }

    // Reset starting cell for keyboard-only navigation
    videoSheet.getRange('A2').activate();
  } finally {
    if (lock) {
      lock.releaseLock();
    }
  }
}

if (typeof module !== 'undefined') {
  module.exports = { processSelectedVideos };
}

