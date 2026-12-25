const { refreshPlaylistConfig, isQuotaExceededError } = require('../Library');
global.refreshPlaylistConfig = refreshPlaylistConfig;
global.isQuotaExceededError = isQuotaExceededError;

const {
  DEDUPLICATE_DEFAULT_BATCH_CAP,
  DEDUPLICATE_MAX_BATCH_CAP,
  DEDUPLICATE_MAX_EXECUTION_MS,
  DEDUPLICATE_QUOTA_COST_PER_REMOVAL,
  getPlaylistNames,
  normalizeDeduplicateBatchCap,
  previewPlaylistDuplicates,
  deduplicatePlaylist
} = require('../Workflow_Deduplicate');

/**
 * Builds a playlistItems.list response containing one original item per videoId
 * and the requested number of duplicate entries.
 *
 * @param {number} duplicateCount - Number of duplicate items to generate.
 * @return {Object} Mock YouTube.PlaylistItems.list response.
 */
function buildDuplicateListResponse(duplicateCount) {
  const items = [
    { id: 'orig_1', snippet: { resourceId: { videoId: 'v1' } } }
  ];
  for (let i = 1; i <= duplicateCount; i++) {
    items.push({ id: `dup_${i}`, snippet: { resourceId: { videoId: 'v1' } } });
  }
  return { items: items, nextPageToken: null };
}

describe('Workflow_Deduplicate', () => {
  let mockSs;
  let mockSettingsSheet;
  let mockLock;

  beforeEach(() => {
    mockLock = {
      tryLock: jest.fn(() => true),
      releaseLock: jest.fn()
    };
    global.LockService = {
      getDocumentLock: jest.fn(() => mockLock)
    };
    mockSettingsSheet = {
      getLastRow: jest.fn(() => 3),
      getRange: jest.fn(() => ({
        getValues: jest.fn(() => [
          ['Playlist Name', 'Playlist ID'],
          ['Favorites', 'PL_123'],
          ['Watch Next', 'PL_456']
        ])
      }))
    };
    mockSs = {
      getSheetByName: jest.fn(name => {
        if (name === 'Settings') return mockSettingsSheet;
        return null;
      }),
      toast: jest.fn()
    };
    global.SpreadsheetApp = {
      getActiveSpreadsheet: jest.fn(() => mockSs),
      getUi: jest.fn(() => ({ alert: jest.fn() }))
    };
    global.YouTube = {
      PlaylistItems: {
        list: jest.fn(),
        remove: jest.fn()
      }
    };
    global.Utilities = {
      sleep: jest.fn()
    };
  });

  afterEach(() => {
    jest.restoreAllMocks();
  });

  describe('normalizeDeduplicateBatchCap', () => {
    it('returns default batch cap for missing, non-numeric, non-finite, or sub-1 values', () => {
      expect(normalizeDeduplicateBatchCap(undefined)).toBe(DEDUPLICATE_DEFAULT_BATCH_CAP);
      expect(normalizeDeduplicateBatchCap(null)).toBe(DEDUPLICATE_DEFAULT_BATCH_CAP);
      expect(normalizeDeduplicateBatchCap(NaN)).toBe(DEDUPLICATE_DEFAULT_BATCH_CAP);
      expect(normalizeDeduplicateBatchCap(Infinity)).toBe(DEDUPLICATE_DEFAULT_BATCH_CAP);
      expect(normalizeDeduplicateBatchCap('50')).toBe(DEDUPLICATE_DEFAULT_BATCH_CAP);
      expect(normalizeDeduplicateBatchCap(0)).toBe(DEDUPLICATE_DEFAULT_BATCH_CAP);
      expect(normalizeDeduplicateBatchCap(-5)).toBe(DEDUPLICATE_DEFAULT_BATCH_CAP);
      expect(normalizeDeduplicateBatchCap(0.5)).toBe(DEDUPLICATE_DEFAULT_BATCH_CAP);
    });

    it('accepts valid integers and truncates positive fractions', () => {
      expect(normalizeDeduplicateBatchCap(1)).toBe(1);
      expect(normalizeDeduplicateBatchCap(50)).toBe(50);
      expect(normalizeDeduplicateBatchCap(DEDUPLICATE_MAX_BATCH_CAP)).toBe(DEDUPLICATE_MAX_BATCH_CAP);
      expect(normalizeDeduplicateBatchCap(25.9)).toBe(25);
    });

    it('clamps values above DEDUPLICATE_MAX_BATCH_CAP', () => {
      expect(normalizeDeduplicateBatchCap(250)).toBe(DEDUPLICATE_MAX_BATCH_CAP);
      expect(normalizeDeduplicateBatchCap(1000)).toBe(DEDUPLICATE_MAX_BATCH_CAP);
    });
  });

  describe('getPlaylistNames', () => {
    it('returns array of playlist names from Settings sheet', () => {
      const names = getPlaylistNames();
      expect(names).toEqual(['Favorites', 'Watch Next']);
    });

    it('returns empty array if Settings sheet does not exist', () => {
      mockSs.getSheetByName.mockReturnValue(null);
      expect(getPlaylistNames()).toEqual([]);
    });
  });

  describe('previewPlaylistDuplicates', () => {
    it('throws error when Settings sheet is not found', () => {
      mockSs.getSheetByName.mockReturnValue(null);
      expect(() => previewPlaylistDuplicates('Favorites')).toThrow('Settings sheet not found.');
    });

    it('throws error for unknown playlist names including prototype properties', () => {
      expect(() => previewPlaylistDuplicates('Unknown Playlist')).toThrow('Playlist ID not found for: Unknown Playlist');
      expect(() => previewPlaylistDuplicates('toString')).toThrow('Playlist ID not found for: toString');
    });

    it('returns zero duplicates and passes partial-response fields mask', () => {
      global.YouTube.PlaylistItems.list.mockReturnValue({
        items: [
          { id: 'item1', snippet: { resourceId: { videoId: 'v1' } } },
          { id: 'item2', snippet: { resourceId: { videoId: 'v2' } } }
        ],
        nextPageToken: null
      });

      const preview = previewPlaylistDuplicates('Favorites');
      expect(global.YouTube.PlaylistItems.list).toHaveBeenCalledWith('snippet', {
        playlistId: 'PL_123',
        maxResults: 50,
        pageToken: '',
        fields: 'nextPageToken,items(id,snippet/resourceId/videoId)'
      });
      expect(preview).toEqual({
        playlistName: 'Favorites',
        totalItems: 2,
        duplicateCount: 0,
        defaultBatchCap: DEDUPLICATE_DEFAULT_BATCH_CAP,
        maxBatchCap: DEDUPLICATE_MAX_BATCH_CAP,
        quotaCostPerRemoval: DEDUPLICATE_QUOTA_COST_PER_REMOVAL,
        scanPages: 1
      });
    });

    it('counts duplicates across paginated responses and skips malformed items', () => {
      global.YouTube.PlaylistItems.list
        .mockReturnValueOnce({
          items: [
            { id: 'item1', snippet: { resourceId: { videoId: 'v1' } } },
            { id: 'missing_vid', snippet: {} },
            { id: 'item2', snippet: { resourceId: { videoId: 'v2' } } }
          ],
          nextPageToken: 'page2'
        })
        .mockReturnValueOnce({
          items: [
            { id: 'item3', snippet: { resourceId: { videoId: 'v1' } } },
            { snippet: { resourceId: { videoId: 'v1' } } },
            { id: 'item4', snippet: { resourceId: { videoId: 'v2' } } }
          ],
          nextPageToken: null
        });

      const preview = previewPlaylistDuplicates('Favorites');
      expect(preview.totalItems).toBe(5);
      expect(preview.duplicateCount).toBe(2);
      expect(preview.scanPages).toBe(2);
    });

    it('wraps API errors from PlaylistItems.list', () => {
      global.YouTube.PlaylistItems.list.mockImplementation(() => {
        throw new Error('Backend error');
      });
      expect(() => previewPlaylistDuplicates('Favorites')).toThrow('Error fetching playlist items: Backend error');
    });

    it('handles non-array response.items without throwing', () => {
      global.YouTube.PlaylistItems.list.mockReturnValue({
        items: 'unexpected',
        nextPageToken: null
      });

      const preview = previewPlaylistDuplicates('Favorites');
      expect(preview.totalItems).toBe(0);
      expect(preview.duplicateCount).toBe(0);
      expect(preview.scanPages).toBe(1);
    });
  });

  describe('deduplicatePlaylist', () => {
    it('throws error when Settings sheet is not found', () => {
      mockSs.getSheetByName.mockReturnValue(null);
      expect(() => deduplicatePlaylist('Favorites')).toThrow('Settings sheet not found.');
    });

    it('throws error when playlist ID is not found in Settings or is a prototype property', () => {
      expect(() => deduplicatePlaylist('Unknown Playlist')).toThrow('Playlist ID not found for: Unknown Playlist');
      expect(() => deduplicatePlaylist('constructor')).toThrow('Playlist ID not found for: constructor');
      expect(mockLock.releaseLock).toHaveBeenCalledTimes(2);
    });

    it('throws error when lock cannot be acquired', () => {
      mockLock.tryLock.mockReturnValue(false);
      expect(() => deduplicatePlaylist('Favorites')).toThrow('Another YouTube Tools operation is currently running');
    });

    it('throws error if YouTube.PlaylistItems.list fails', () => {
      global.YouTube.PlaylistItems.list.mockImplementation(() => {
        throw new Error('API failure');
      });
      expect(() => deduplicatePlaylist('Favorites')).toThrow('Error fetching playlist items: API failure');
      expect(mockLock.releaseLock).toHaveBeenCalled();
    });

    it('returns structured result and does nothing when no duplicates exist', () => {
      global.YouTube.PlaylistItems.list.mockReturnValue({
        items: [
          { id: 'item1', snippet: { resourceId: { videoId: 'v1' } } },
          { id: 'item2', snippet: { resourceId: { videoId: 'v2' } } }
        ],
        nextPageToken: null
      });

      const result = deduplicatePlaylist('Favorites');
      expect(global.YouTube.PlaylistItems.list).toHaveBeenCalledWith('snippet', {
        playlistId: 'PL_123',
        maxResults: 50,
        pageToken: '',
        fields: 'nextPageToken,items(id,snippet/resourceId/videoId)'
      });
      expect(global.YouTube.PlaylistItems.remove).not.toHaveBeenCalled();
      expect(mockSs.toast).toHaveBeenCalledWith('No duplicates found.', 'Complete', 5);
      expect(result).toEqual({
        success: true,
        removedCount: 0,
        totalDuplicates: 0,
        remainingCount: 0,
        failedCount: 0,
        incomplete: false,
        reason: null,
        batchCap: DEDUPLICATE_DEFAULT_BATCH_CAP,
        estimatedQuotaUsed: 1,
        message: 'No duplicates found.'
      });
      expect(mockLock.releaseLock).toHaveBeenCalled();
    });

    it('removes duplicate occurrences while preserving first occurrence', () => {
      global.YouTube.PlaylistItems.list.mockReturnValue({
        items: [
          { id: 'item1', snippet: { resourceId: { videoId: 'v1' } } },
          { id: 'item2', snippet: { resourceId: { videoId: 'v2' } } },
          { id: 'item3', snippet: { resourceId: { videoId: 'v1' } } },
          { id: 'item4', snippet: { resourceId: { videoId: 'v2' } } }
        ],
        nextPageToken: null
      });

      const result = deduplicatePlaylist('Favorites');
      expect(global.YouTube.PlaylistItems.remove).toHaveBeenCalledWith('item3');
      expect(global.YouTube.PlaylistItems.remove).toHaveBeenCalledWith('item4');
      expect(global.YouTube.PlaylistItems.remove).toHaveBeenCalledTimes(2);
      expect(mockSs.toast).toHaveBeenCalledWith('Removed 2 duplicates successfully.', 'Complete', 10);
      expect(result).toEqual({
        success: true,
        removedCount: 2,
        totalDuplicates: 2,
        remainingCount: 0,
        failedCount: 0,
        incomplete: false,
        reason: null,
        batchCap: DEDUPLICATE_DEFAULT_BATCH_CAP,
        estimatedQuotaUsed: 1 + (2 * DEDUPLICATE_QUOTA_COST_PER_REMOVAL),
        message: 'Removed 2 duplicates successfully.'
      });
      expect(mockLock.releaseLock).toHaveBeenCalled();
    });

    it('enforces custom batchCap and reports removed and remaining counts', () => {
      global.YouTube.PlaylistItems.list.mockReturnValue(buildDuplicateListResponse(5));

      const result = deduplicatePlaylist('Favorites', 2);
      expect(global.YouTube.PlaylistItems.remove).toHaveBeenCalledTimes(2);
      expect(mockSs.toast).toHaveBeenCalledWith('Removing 2 of 5 duplicates...', 'Processing');
      expect(mockSs.toast).toHaveBeenCalledWith(
        'Removed 2 of 5 duplicates (3 remaining). Batch cap of 2 reached. Run again to continue.',
        'Incomplete',
        10
      );
      expect(result).toEqual({
        success: true,
        removedCount: 2,
        totalDuplicates: 5,
        remainingCount: 3,
        failedCount: 0,
        incomplete: true,
        reason: 'batch_cap_reached',
        batchCap: 2,
        estimatedQuotaUsed: 1 + (2 * DEDUPLICATE_QUOTA_COST_PER_REMOVAL),
        message: 'Removed 2 of 5 duplicates (3 remaining). Batch cap of 2 reached. Run again to continue.'
      });
      expect(mockLock.releaseLock).toHaveBeenCalled();
    });

    it('enforces default batch cap when omitted', () => {
      global.YouTube.PlaylistItems.list.mockReturnValue(buildDuplicateListResponse(120));

      const result = deduplicatePlaylist('Favorites');
      expect(global.YouTube.PlaylistItems.remove).toHaveBeenCalledTimes(DEDUPLICATE_DEFAULT_BATCH_CAP);
      expect(result.incomplete).toBe(true);
      expect(result.reason).toBe('batch_cap_reached');
      expect(result.removedCount).toBe(DEDUPLICATE_DEFAULT_BATCH_CAP);
      expect(result.remainingCount).toBe(20);
      expect(mockLock.releaseLock).toHaveBeenCalled();
    });

    it('clamps oversized batchCap to DEDUPLICATE_MAX_BATCH_CAP', () => {
      global.YouTube.PlaylistItems.list.mockReturnValue(buildDuplicateListResponse(210));

      const result = deduplicatePlaylist('Favorites', 500);
      expect(global.YouTube.PlaylistItems.remove).toHaveBeenCalledTimes(DEDUPLICATE_MAX_BATCH_CAP);
      expect(result.batchCap).toBe(DEDUPLICATE_MAX_BATCH_CAP);
      expect(result.removedCount).toBe(DEDUPLICATE_MAX_BATCH_CAP);
      expect(result.remainingCount).toBe(20);
      expect(result.reason).toBe('batch_cap_reached');
      expect(mockLock.releaseLock).toHaveBeenCalled();
    });

    it('stops early before hitting execution timeout and reports remaining count', () => {
      global.YouTube.PlaylistItems.list.mockReturnValue(buildDuplicateListResponse(5));

      let callIndex = 0;
      const baseTime = 1000000;
      jest.spyOn(Date, 'now').mockImplementation(() => {
        callIndex++;
        // Call 1: startTime, Calls 2-3: before removals 1 & 2, Call 4: before removal 3
        if (callIndex >= 4) {
          return baseTime + DEDUPLICATE_MAX_EXECUTION_MS;
        }
        return baseTime;
      });

      const result = deduplicatePlaylist('Favorites', 5);
      expect(global.YouTube.PlaylistItems.remove).toHaveBeenCalledTimes(2);
      expect(mockSs.toast).toHaveBeenCalledWith(
        'Removed 2 of 5 duplicates (3 remaining). Stopped early to avoid execution timeout. Run again to continue.',
        'Incomplete',
        10
      );
      expect(result).toEqual({
        success: true,
        removedCount: 2,
        totalDuplicates: 5,
        remainingCount: 3,
        failedCount: 0,
        incomplete: true,
        reason: 'time_limit_reached',
        batchCap: 5,
        estimatedQuotaUsed: 1 + (2 * DEDUPLICATE_QUOTA_COST_PER_REMOVAL),
        message: 'Removed 2 of 5 duplicates (3 remaining). Stopped early to avoid execution timeout. Run again to continue.'
      });
      expect(mockLock.releaseLock).toHaveBeenCalled();
    });

    it('stops immediately on quotaExceeded and reports removed and remaining counts', () => {
      global.YouTube.PlaylistItems.list.mockReturnValue(buildDuplicateListResponse(3));
      global.YouTube.PlaylistItems.remove
        .mockImplementationOnce(() => {})
        .mockImplementationOnce(() => {
          throw new Error('quotaExceeded');
        });

      const expectedMsg =
        'Removed 1 of 3 duplicates (2 remaining), but 1 removal(s) failed. YouTube API quota limit reached.';
      expect(() => deduplicatePlaylist('Favorites')).toThrow(expectedMsg);
      expect(global.YouTube.PlaylistItems.remove).toHaveBeenCalledTimes(2);
      expect(mockSs.toast).toHaveBeenCalledWith(expectedMsg, 'Incomplete', 10);
      expect(mockLock.releaseLock).toHaveBeenCalled();
    });

    it('continues past non-quota errors and reports removed and remaining counts', () => {
      global.YouTube.PlaylistItems.list.mockReturnValue(buildDuplicateListResponse(3));
      global.YouTube.PlaylistItems.remove
        .mockImplementationOnce(() => {
          throw new Error('playlistItemNotFound');
        })
        .mockImplementationOnce(() => {})
        .mockImplementationOnce(() => {});

      const expectedMsg =
        'Removed 2 of 3 duplicates (1 remaining), but 1 removal(s) failed.';
      expect(() => deduplicatePlaylist('Favorites')).toThrow(expectedMsg);
      expect(global.YouTube.PlaylistItems.remove).toHaveBeenCalledTimes(3);
      expect(mockSs.toast).toHaveBeenCalledWith(expectedMsg, 'Incomplete', 10);
      expect(mockLock.releaseLock).toHaveBeenCalled();
    });

    it('includes batch cap detail when non-quota errors occur on a capped run', () => {
      global.YouTube.PlaylistItems.list.mockReturnValue(buildDuplicateListResponse(5));
      global.YouTube.PlaylistItems.remove
        .mockImplementationOnce(() => {
          throw new Error('playlistItemNotFound');
        })
        .mockImplementationOnce(() => {});

      const expectedMsg =
        'Removed 1 of 5 duplicates (4 remaining), but 1 removal(s) failed. Stopped at batch cap of 2.';
      expect(() => deduplicatePlaylist('Favorites', 2)).toThrow(expectedMsg);
      expect(global.YouTube.PlaylistItems.remove).toHaveBeenCalledTimes(2);
      expect(mockSs.toast).toHaveBeenCalledWith(expectedMsg, 'Incomplete', 10);
      expect(mockLock.releaseLock).toHaveBeenCalled();
    });

    it('includes timeout detail when non-quota errors precede execution timeout', () => {
      global.YouTube.PlaylistItems.list.mockReturnValue(buildDuplicateListResponse(3));
      global.YouTube.PlaylistItems.remove.mockImplementationOnce(() => {
        throw new Error('playlistItemNotFound');
      });

      let callIndex = 0;
      const baseTime = 2000000;
      jest.spyOn(Date, 'now').mockImplementation(() => {
        callIndex++;
        if (callIndex >= 3) {
          return baseTime + DEDUPLICATE_MAX_EXECUTION_MS;
        }
        return baseTime;
      });

      const expectedMsg =
        'Removed 0 of 3 duplicates (3 remaining), but 1 removal(s) failed. Stopped early to avoid execution timeout.';
      expect(() => deduplicatePlaylist('Favorites', 3)).toThrow(expectedMsg);
      expect(global.YouTube.PlaylistItems.remove).toHaveBeenCalledTimes(1);
      expect(mockSs.toast).toHaveBeenCalledWith(expectedMsg, 'Incomplete', 10);
      expect(mockLock.releaseLock).toHaveBeenCalled();
    });

    it('uses singular wording when removing a single duplicate and handles non-Error throws', () => {
      global.YouTube.PlaylistItems.list.mockReturnValue(buildDuplicateListResponse(1));

      const result = deduplicatePlaylist('Favorites');
      expect(mockSs.toast).toHaveBeenCalledWith('Removing 1 duplicate...', 'Processing');
      expect(mockSs.toast).toHaveBeenCalledWith('Removed 1 duplicate successfully.', 'Complete', 10);
      expect(result.message).toBe('Removed 1 duplicate successfully.');

      global.YouTube.PlaylistItems.remove.mockImplementationOnce(() => {
        throw 'raw string failure';
      });
      const expectedMsg =
        'Removed 0 of 1 duplicate (1 remaining), but 1 removal(s) failed.';
      expect(() => deduplicatePlaylist('Favorites')).toThrow(expectedMsg);
      expect(mockLock.releaseLock).toHaveBeenCalledTimes(2);
    });
  });
});
