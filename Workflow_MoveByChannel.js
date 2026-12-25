// Version: 1.3
// Purpose: Handles moving videos from a source playlist to a destination playlist (or Trash) filtered by channel.

const DESTINATION_TRASH = '__TRASH__';
const MOVE_MAX_BATCH_CAP = 90;
const MOVE_DEFAULT_BATCH_CAP = 50;
const MOVE_MAX_EXECUTION_MS = 270000;

/**
 * Displays the HTML modal dialog for the user to move videos by channel.
 */
function showMoveByChannelDialog() {
  const html = HtmlService.createHtmlOutputFromFile('Dialog_MoveByChannel')
      .setWidth(520)
      .setHeight(640);
  SpreadsheetApp.getUi().showModalDialog(html, 'Move Videos by Channel');
}

/**
 * Retrieves all YouTube playlists owned by the authenticated user.
 * Paginates through all results.
 *
 * @return {Array<Object>} Array of playlist objects { id: string, title: string }.
 */
function getUserPlaylists() {
  const playlists = [];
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
        response.items.forEach(item => {
          if (item.id && item.snippet && item.snippet.title) {
            playlists.push({
              id: item.id,
              title: item.snippet.title
            });
          }
        });
      }
      pageToken = response ? response.nextPageToken : null;
    } while (pageToken);
  } catch (e) {
    console.error(`Failed to fetch user playlists: ${e.message}`);
    throw new Error(`Failed to fetch playlists: ${e.message}`, { cause: e });
  }

  playlists.sort((a, b) => a.title.localeCompare(b.title, undefined, { sensitivity: 'base' }));
  return playlists;
}

/**
 * Aggregates raw playlist items into channel groups with counts.
 * Pure helper function separated for unit testing.
 *
 * @param {Array<Object>} items - Array of YouTube PlaylistItems.
 * @return {Array<Object>} Array of { channelId, channelTitle, count } sorted descending by count.
 */
function aggregateChannelsFromPlaylistItems(items) {
  if (!items || !Array.isArray(items)) return [];

  const channelsMap = Object.create(null);

  items.forEach(item => {
    const snippet = item && item.snippet;
    const channelId = (snippet && snippet.videoOwnerChannelId) ? String(snippet.videoOwnerChannelId) : 'UNKNOWN_CHANNEL';
    const channelTitle = (snippet && snippet.videoOwnerChannelTitle)
      ? String(snippet.videoOwnerChannelTitle)
      : (channelId === 'UNKNOWN_CHANNEL' ? 'Unknown / Unavailable Channel' : channelId);

    if (!channelsMap[channelId]) {
      channelsMap[channelId] = {
        channelId: channelId,
        channelTitle: channelTitle,
        count: 0
      };
    }
    channelsMap[channelId].count++;
  });

  const result = Object.values(channelsMap);
  result.sort((a, b) => {
    if (b.count !== a.count) {
      return b.count - a.count;
    }
    return a.channelTitle.localeCompare(b.channelTitle, undefined, { sensitivity: 'base' });
  });

  return result;
}

/**
 * Filters playlist items that match target channel IDs and slices them to the batch cap.
 * Pure helper function separated for unit testing.
 *
 * @param {Array<Object>} items - Array of playlist items.
 * @param {Array<string>} targetChannelIds - Array of selected channel IDs.
 * @param {number} batchCap - Maximum number of videos to move in one run.
 * @return {Object} Object with { itemsToMove, totalMatching, remainingCount, batchCap }.
 */
function filterPlaylistItemsToMove(items, targetChannelIds, batchCap) {
  if (!items || !Array.isArray(items)) {
    return { itemsToMove: [], totalMatching: 0, remainingCount: 0, batchCap: MOVE_DEFAULT_BATCH_CAP };
  }

  const effectiveCap = (typeof batchCap === 'number' && !isNaN(batchCap) && batchCap > 0)
    ? Math.min(Math.floor(batchCap), MOVE_MAX_BATCH_CAP)
    : MOVE_DEFAULT_BATCH_CAP;

  const targetSet = new Set((targetChannelIds || []).map(id => String(id)));

  const matching = items.filter(item => {
    const snippet = item && item.snippet;
    const channelId = (snippet && snippet.videoOwnerChannelId) ? String(snippet.videoOwnerChannelId) : 'UNKNOWN_CHANNEL';
    return targetSet.has(channelId);
  });

  const totalMatching = matching.length;
  const itemsToMove = matching.slice(0, effectiveCap);
  const remainingCount = totalMatching - itemsToMove.length;

  return {
    itemsToMove: itemsToMove,
    totalMatching: totalMatching,
    remainingCount: remainingCount,
    batchCap: effectiveCap
  };
}

/**
 * Fetches all items in a playlist and groups them by uploader channel.
 * Returns both channel summaries and compact normalized items for reuse on Move.
 *
 * @param {string} sourcePlaylistId - The YouTube Playlist ID to inspect.
 * @return {Object} Object with { channels: Array<Object>, items: Array<Object> }.
 */
function getSourcePlaylistChannels(sourcePlaylistId) {
  if (!sourcePlaylistId) {
    throw new Error('Source playlist ID is required.');
  }

  const allItems = [];
  let pageToken = '';

  try {
    do {
      const response = YouTube.PlaylistItems.list('snippet', {
        playlistId: sourcePlaylistId,
        maxResults: 50,
        pageToken: pageToken,
        fields: 'nextPageToken,items(id,snippet(videoOwnerChannelId,videoOwnerChannelTitle,resourceId/videoId))'
      });

      if (response && response.items) {
        allItems.push(...response.items);
      }
      pageToken = response ? response.nextPageToken : null;
    } while (pageToken);
  } catch (e) {
    console.error(`Failed to fetch playlist items for ${sourcePlaylistId}: ${e.message}`);
    throw new Error(`Error fetching playlist items: ${e.message}`, { cause: e });
  }

  const channels = aggregateChannelsFromPlaylistItems(allItems);
  const items = allItems.map(item => ({
    id: (item && item.id) || null,
    snippet: {
      videoOwnerChannelId: (item && item.snippet && item.snippet.videoOwnerChannelId)
        ? String(item.snippet.videoOwnerChannelId)
        : 'UNKNOWN_CHANNEL',
      resourceId: {
        videoId: (item && item.snippet && item.snippet.resourceId && item.snippet.resourceId.videoId) || null
      }
    }
  }));

  return { channels: channels, items: items };
}

/**
 * Moves matching videos from the source playlist to the destination playlist.
 * Uses an insert-first order to prevent video loss.
 * Respects batch size cap, elapsed-time limit, and does NOT write to the History sheet.
 *
 * @param {string} sourcePlaylistId - The ID of the playlist to move videos from.
 * @param {string} destinationPlaylistId - The ID of the playlist to receive videos.
 * @param {Array<string>} channelIds - Array of channel IDs whose videos should be moved.
 * @param {number} batchCap - Maximum number of videos to move in this run (defaults to 50 if invalid).
 * @param {Array<Object>} scannedItems - Compact playlist items returned from getSourcePlaylistChannels.
 * @return {Object} Result summary object.
 */
function moveVideosByChannel(sourcePlaylistId, destinationPlaylistId, channelIds, batchCap, scannedItems) {
  if (!sourcePlaylistId || !destinationPlaylistId) {
    throw new Error('Both source and destination playlists must be specified.');
  }
  if (sourcePlaylistId === destinationPlaylistId) {
    throw new Error('Source and destination playlists cannot be the same playlist.');
  }
  if (!Array.isArray(channelIds) || channelIds.length === 0) {
    throw new Error('At least one channel must be selected.');
  }
  if (!Array.isArray(scannedItems)) {
    throw new Error('Scanned playlist items are required. Please scan the source playlist first.');
  }

  const lock = (typeof LockService !== 'undefined') ? LockService.getDocumentLock() : null;
  if (lock && !lock.tryLock(0)) {
    throw new Error('Another YouTube Tools operation is currently running. Please wait for it to complete.');
  }

  try {
    const startTimeMs = Date.now();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const isTrash = (destinationPlaylistId === DESTINATION_TRASH);

    const filtered = filterPlaylistItemsToMove(scannedItems, channelIds, batchCap);
    const itemsToMove = filtered.itemsToMove;
    const totalMatching = filtered.totalMatching;

    if (itemsToMove.length === 0) {
      ss.toast('No matching videos found to move.', 'Move Complete', 5);
      return {
        success: true,
        movedCount: 0,
        totalMatching: 0,
        remainingCount: 0,
        incomplete: false,
        isTrash: isTrash,
        quotaExceeded: false,
        reason: null,
        errors: [],
        partialFailures: [],
        estimatedQuotaUsed: 0
      };
    }

    let insertedCount = 0;
    let removedCount = 0;
    let movedCount = 0;
    let quotaExceeded = false;
    let abortReason = null;
    const errors = [];
    const partialFailures = [];

    const actionVerb = isTrash ? 'Removing' : 'Moving';
    ss.toast(`${actionVerb} ${itemsToMove.length} of ${totalMatching} matching videos...`, 'Processing');

    for (let i = 0; i < itemsToMove.length; i++) {
      if (Date.now() - startTimeMs >= MOVE_MAX_EXECUTION_MS) {
        abortReason = 'time_limit_reached';
        break;
      }

      const item = itemsToMove[i];
      if (!item || !item.id) {
        errors.push(`Item at index ${i} had no valid playlist item ID`);
        continue;
      }

      const videoId = item.snippet && item.snippet.resourceId && item.snippet.resourceId.videoId;
      if (!isTrash && !videoId) {
        errors.push(`Item ${item.id} had no valid videoId`);
        continue;
      }

      let inserted = false;
      if (!isTrash) {
        try {
          // Step 1: Insert into destination playlist
          YouTube.PlaylistItems.insert({
            snippet: {
              playlistId: destinationPlaylistId,
              resourceId: {
                kind: 'youtube#video',
                videoId: videoId
              }
            }
          }, 'snippet');
          inserted = true;
          insertedCount++;
        } catch (err) {
          const errMsg = (err && err.message) ? err.message : String(err);
          console.error(`Error inserting item ${item.id} (${videoId}): ${errMsg}`);
          errors.push(`Insert failed for ${videoId}: ${errMsg}`);

          if (isQuotaExceededError(err)) {
            quotaExceeded = true;
            abortReason = 'quota_exceeded';
            break;
          }
          continue;
        }

        if (typeof Utilities !== 'undefined' && Utilities.sleep) {
          Utilities.sleep(150);
        }
      }

      try {
        // Step 2: Remove from source playlist
        YouTube.PlaylistItems.remove(item.id);
        removedCount++;
        movedCount++;
      } catch (err) {
        const errMsg = (err && err.message) ? err.message : String(err);
        console.error(`Error removing item ${item.id} (${videoId || 'unknown'}): ${errMsg}`);
        if (inserted) {
          partialFailures.push({
            itemId: item.id,
            videoId: videoId,
            error: errMsg
          });
          errors.push(`Video ${videoId} was added to destination but could not be removed from source (${errMsg}). Re-running will create a duplicate.`);
        } else {
          errors.push(`Remove failed for item ${item.id}: ${errMsg}`);
        }

        if (isQuotaExceededError(err)) {
          quotaExceeded = true;
          abortReason = 'quota_exceeded';
          break;
        }
        continue;
      }

      if (typeof Utilities !== 'undefined' && Utilities.sleep) {
        Utilities.sleep(150);
      }

      if ((i + 1) % 5 === 0 || (i + 1) === itemsToMove.length) {
        const actionDoneProgress = isTrash ? 'Removed' : 'Moved';
        ss.toast(`${actionDoneProgress} ${movedCount} of ${itemsToMove.length} videos...`, 'Progress');
      }
    }

    const remainingCount = totalMatching - movedCount;
    const incomplete = remainingCount > 0;

    if (!abortReason && incomplete) {
      if (errors.length > 0 && movedCount < itemsToMove.length) {
        abortReason = 'item_errors';
      } else {
        abortReason = 'batch_cap_reached';
      }
    }

    const estimatedQuotaUsed = (insertedCount * 50) + (removedCount * 50);

    const actionDone = isTrash ? 'Removed' : 'Moved';
    let toastMsg = `${actionDone} ${movedCount} videos.`;
    if (incomplete) {
      toastMsg += ` (Partial: ${remainingCount} remain)`;
    }
    if (partialFailures.length > 0) {
      toastMsg += ` (${partialFailures.length} duplicated: remove failed)`;
    }
    ss.toast(toastMsg, 'Complete', 8);

    return {
      success: true,
      movedCount: movedCount,
      totalMatching: totalMatching,
      remainingCount: remainingCount,
      incomplete: incomplete,
      isTrash: isTrash,
      quotaExceeded: quotaExceeded,
      reason: abortReason,
      errors: errors,
      partialFailures: partialFailures,
      estimatedQuotaUsed: estimatedQuotaUsed
    };
  } finally {
    if (lock) {
      lock.releaseLock();
    }
  }
}

if (typeof module !== 'undefined') {
  module.exports = {
    DESTINATION_TRASH,
    MOVE_MAX_BATCH_CAP,
    MOVE_MAX_EXECUTION_MS,
    showMoveByChannelDialog,
    getUserPlaylists,
    aggregateChannelsFromPlaylistItems,
    filterPlaylistItemsToMove,
    getSourcePlaylistChannels,
    moveVideosByChannel
  };
}
