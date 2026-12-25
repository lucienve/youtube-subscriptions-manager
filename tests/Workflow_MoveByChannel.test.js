const { isQuotaExceededError } = require('../Library');
global.isQuotaExceededError = isQuotaExceededError;

const {
  DESTINATION_TRASH,
  MOVE_MAX_BATCH_CAP,
  MOVE_MAX_EXECUTION_MS,
  getUserPlaylists,
  aggregateChannelsFromPlaylistItems,
  filterPlaylistItemsToMove,
  getSourcePlaylistChannels,
  moveVideosByChannel
} = require('../Workflow_MoveByChannel');

describe('aggregateChannelsFromPlaylistItems', () => {
  it('returns an empty array when items is empty, null, or undefined', () => {
    expect(aggregateChannelsFromPlaylistItems([])).toEqual([]);
    expect(aggregateChannelsFromPlaylistItems(null)).toEqual([]);
    expect(aggregateChannelsFromPlaylistItems(undefined)).toEqual([]);
  });

  it('aggregates channels and counts video occurrences correctly', () => {
    const items = [
      {
        snippet: {
          videoOwnerChannelId: 'UC_A',
          videoOwnerChannelTitle: 'Channel Alpha',
          resourceId: { videoId: 'v1' }
        }
      },
      {
        snippet: {
          videoOwnerChannelId: 'UC_B',
          videoOwnerChannelTitle: 'Channel Beta',
          resourceId: { videoId: 'v2' }
        }
      },
      {
        snippet: {
          videoOwnerChannelId: 'UC_A',
          videoOwnerChannelTitle: 'Channel Alpha',
          resourceId: { videoId: 'v3' }
        }
      }
    ];

    const result = aggregateChannelsFromPlaylistItems(items);
    expect(result).toHaveLength(2);
    expect(result[0]).toEqual({
      channelId: 'UC_A',
      channelTitle: 'Channel Alpha',
      count: 2
    });
    expect(result[1]).toEqual({
      channelId: 'UC_B',
      channelTitle: 'Channel Beta',
      count: 1
    });
  });

  it('handles items with missing channel snippet fields gracefully', () => {
    const items = [
      { snippet: {} },
      { snippet: null },
      {
        snippet: {
          videoOwnerChannelId: 'UC_C'
        }
      }
    ];

    const result = aggregateChannelsFromPlaylistItems(items);
    expect(result).toHaveLength(2);
    const unknown = result.find(c => c.channelId === 'UNKNOWN_CHANNEL');
    expect(unknown).toBeDefined();
    expect(unknown.count).toBe(2);
    expect(unknown.channelTitle).toBe('Unknown / Unavailable Channel');

    const channelC = result.find(c => c.channelId === 'UC_C');
    expect(channelC).toBeDefined();
    expect(channelC.count).toBe(1);
  });

  it('sorts channels with equal counts alphabetically by title', () => {
    const items = [
      { snippet: { videoOwnerChannelId: '1', videoOwnerChannelTitle: 'Zeta' } },
      { snippet: { videoOwnerChannelId: '2', videoOwnerChannelTitle: 'Alpha' } }
    ];

    const result = aggregateChannelsFromPlaylistItems(items);
    expect(result[0].channelTitle).toBe('Alpha');
    expect(result[1].channelTitle).toBe('Zeta');
  });
});

describe('filterPlaylistItemsToMove', () => {
  const sampleItems = [
    { id: 'item1', snippet: { videoOwnerChannelId: 'UC_A', resourceId: { videoId: 'v1' } } },
    { id: 'item2', snippet: { videoOwnerChannelId: 'UC_B', resourceId: { videoId: 'v2' } } },
    { id: 'item3', snippet: { videoOwnerChannelId: 'UC_A', resourceId: { videoId: 'v3' } } },
    { id: 'item4', snippet: { videoOwnerChannelId: 'UC_C', resourceId: { videoId: 'v4' } } },
    { id: 'item5', snippet: { videoOwnerChannelId: 'UC_A', resourceId: { videoId: 'v5' } } }
  ];

  it('returns empty results when items is null or empty', () => {
    const res = filterPlaylistItemsToMove([], ['UC_A'], 50);
    expect(res.itemsToMove).toEqual([]);
    expect(res.totalMatching).toBe(0);
    expect(res.remainingCount).toBe(0);
  });

  it('filters single channel correctly within batch cap', () => {
    const res = filterPlaylistItemsToMove(sampleItems, ['UC_A'], 50);
    expect(res.totalMatching).toBe(3);
    expect(res.itemsToMove).toHaveLength(3);
    expect(res.remainingCount).toBe(0);
  });

  it('filters multiple channels correctly', () => {
    const res = filterPlaylistItemsToMove(sampleItems, ['UC_A', 'UC_C'], 50);
    expect(res.totalMatching).toBe(4);
    expect(res.itemsToMove).toHaveLength(4);
    expect(res.remainingCount).toBe(0);
  });

  it('enforces batchCap when matching items exceed cap', () => {
    const res = filterPlaylistItemsToMove(sampleItems, ['UC_A'], 2);
    expect(res.totalMatching).toBe(3);
    expect(res.itemsToMove).toHaveLength(2);
    expect(res.remainingCount).toBe(1);
    expect(res.batchCap).toBe(2);
  });

  it('clamps batchCap to 90 maximum and defaults to 50 for invalid input', () => {
    const resOver = filterPlaylistItemsToMove(sampleItems, ['UC_A'], 250);
    expect(resOver.batchCap).toBe(MOVE_MAX_BATCH_CAP);
    expect(resOver.batchCap).toBe(90);

    const resInvalid = filterPlaylistItemsToMove(sampleItems, ['UC_A'], -5);
    expect(resInvalid.batchCap).toBe(50);

    const resNaN = filterPlaylistItemsToMove(sampleItems, ['UC_A'], NaN);
    expect(resNaN.batchCap).toBe(50);
  });
});

describe('moveVideosByChannel parameter validation', () => {
  it('throws error when source or destination playlist ID is missing', () => {
    expect(() => moveVideosByChannel('', 'PL_DEST', ['UC_A'], 50, []))
      .toThrow('Both source and destination playlists must be specified.');
    expect(() => moveVideosByChannel('PL_SRC', '', ['UC_A'], 50, []))
      .toThrow('Both source and destination playlists must be specified.');
  });

  it('throws error when source and destination are the same playlist', () => {
    expect(() => moveVideosByChannel('PL_SAME', 'PL_SAME', ['UC_A'], 50, []))
      .toThrow('Source and destination playlists cannot be the same playlist.');
  });

  it('throws error when channelIds is empty or not an array', () => {
    expect(() => moveVideosByChannel('PL_SRC', 'PL_DEST', [], 50, []))
      .toThrow('At least one channel must be selected.');
    expect(() => moveVideosByChannel('PL_SRC', 'PL_DEST', null, 50, []))
      .toThrow('At least one channel must be selected.');
  });

  it('throws error when scannedItems is missing or not an array', () => {
    expect(() => moveVideosByChannel('PL_SRC', 'PL_DEST', ['UC_A'], 50))
      .toThrow('Scanned playlist items are required. Please scan the source playlist first.');
    expect(() => moveVideosByChannel('PL_SRC', 'PL_DEST', ['UC_A'], 50, null))
      .toThrow('Scanned playlist items are required. Please scan the source playlist first.');
  });
});

describe('getUserPlaylists and getSourcePlaylistChannels', () => {
  beforeEach(() => {
    global.YouTube = {
      Playlists: {
        list: jest.fn()
      },
      PlaylistItems: {
        list: jest.fn()
      }
    };
  });

  afterEach(() => {
    jest.restoreAllMocks();
  });

  it('fetches user playlists using partial fields mask and sorts alphabetically', () => {
    global.YouTube.Playlists.list.mockReturnValue({
      items: [
        { id: 'pl_2', snippet: { title: 'Zeta List' } },
        { id: 'pl_1', snippet: { title: 'Alpha List' } }
      ],
      nextPageToken: null
    });

    const result = getUserPlaylists();

    expect(global.YouTube.Playlists.list).toHaveBeenCalledWith('snippet', {
      mine: true,
      maxResults: 50,
      pageToken: '',
      fields: 'nextPageToken,items(id,snippet/title)'
    });
    expect(result).toEqual([
      { id: 'pl_1', title: 'Alpha List' },
      { id: 'pl_2', title: 'Zeta List' }
    ]);
  });

  it('fetches source playlist channels using fields mask and returns normalized compact items', () => {
    global.YouTube.PlaylistItems.list.mockReturnValue({
      items: [
        {
          id: 'item1',
          snippet: {
            videoOwnerChannelId: 'UC_A',
            videoOwnerChannelTitle: 'Channel Alpha',
            resourceId: { videoId: 'v1' },
            description: 'Should be dropped in compact item'
          }
        },
        {
          id: 'item2',
          snippet: {}
        }
      ],
      nextPageToken: null
    });

    const result = getSourcePlaylistChannels('PL_SRC');

    expect(global.YouTube.PlaylistItems.list).toHaveBeenCalledWith('snippet', {
      playlistId: 'PL_SRC',
      maxResults: 50,
      pageToken: '',
      fields: 'nextPageToken,items(id,snippet(videoOwnerChannelId,videoOwnerChannelTitle,resourceId/videoId))'
    });
    expect(result.channels).toEqual([
      { channelId: 'UC_A', channelTitle: 'Channel Alpha', count: 1 },
      { channelId: 'UNKNOWN_CHANNEL', channelTitle: 'Unknown / Unavailable Channel', count: 1 }
    ]);
    expect(result.items).toEqual([
      {
        id: 'item1',
        snippet: {
          videoOwnerChannelId: 'UC_A',
          resourceId: { videoId: 'v1' }
        }
      },
      {
        id: 'item2',
        snippet: {
          videoOwnerChannelId: 'UNKNOWN_CHANNEL',
          resourceId: { videoId: null }
        }
      }
    ]);
  });
});

describe('DESTINATION_TRASH and moveVideosByChannel execution', () => {
  let mockLock;

  beforeEach(() => {
    mockLock = {
      tryLock: jest.fn(() => true),
      releaseLock: jest.fn()
    };
    global.LockService = {
      getDocumentLock: jest.fn(() => mockLock)
    };
    global.SpreadsheetApp = {
      getActiveSpreadsheet: jest.fn(() => ({
        toast: jest.fn()
      }))
    };
    global.YouTube = {
      Playlists: {
        list: jest.fn()
      },
      PlaylistItems: {
        list: jest.fn(),
        insert: jest.fn(),
        remove: jest.fn()
      }
    };
  });

  afterEach(() => {
    jest.restoreAllMocks();
  });

  it('exports DESTINATION_TRASH constant as __TRASH__', () => {
    expect(DESTINATION_TRASH).toBe('__TRASH__');
  });

  it('returns consistent result shape when no items match', () => {
    const res = moveVideosByChannel('PL_SRC', DESTINATION_TRASH, ['UC_NONE'], 50, [
      { id: 'item1', snippet: { videoOwnerChannelId: 'UC_A', resourceId: { videoId: 'v1' } } }
    ]);

    expect(res).toEqual({
      success: true,
      movedCount: 0,
      totalMatching: 0,
      remainingCount: 0,
      incomplete: false,
      isTrash: true,
      quotaExceeded: false,
      reason: null,
      errors: [],
      partialFailures: [],
      estimatedQuotaUsed: 0
    });
    expect(global.YouTube.PlaylistItems.list).not.toHaveBeenCalled();
    expect(mockLock.releaseLock).toHaveBeenCalled();
  });

  it('removes videos without inserting or re-scanning when destination is DESTINATION_TRASH', () => {
    const scannedItems = [
      { id: 'item1', snippet: { videoOwnerChannelId: 'UC_A', resourceId: { videoId: 'v1' } } },
      { id: 'item2', snippet: { videoOwnerChannelId: 'UC_B', resourceId: { videoId: 'v2' } } }
    ];

    const res = moveVideosByChannel('PL_SRC', DESTINATION_TRASH, ['UC_A'], 50, scannedItems);

    expect(res.success).toBe(true);
    expect(res.isTrash).toBe(true);
    expect(res.movedCount).toBe(1);
    expect(res.remainingCount).toBe(0);
    expect(res.partialFailures).toEqual([]);
    expect(global.YouTube.PlaylistItems.list).not.toHaveBeenCalled();
    expect(global.YouTube.PlaylistItems.insert).not.toHaveBeenCalled();
    expect(global.YouTube.PlaylistItems.remove).toHaveBeenCalledWith('item1');
    expect(res.estimatedQuotaUsed).toBe(50);
    expect(mockLock.releaseLock).toHaveBeenCalled();
  });

  it('allows trashing items missing videoId while requiring item.id', () => {
    const scannedItems = [
      { id: 'item_no_vid', snippet: { videoOwnerChannelId: 'UNKNOWN_CHANNEL', resourceId: { videoId: null } } },
      { id: null, snippet: { videoOwnerChannelId: 'UNKNOWN_CHANNEL', resourceId: { videoId: 'v2' } } },
      null
    ];

    const res = moveVideosByChannel('PL_SRC', DESTINATION_TRASH, ['UNKNOWN_CHANNEL'], 50, scannedItems);

    expect(res.movedCount).toBe(1);
    expect(res.remainingCount).toBe(2);
    expect(res.incomplete).toBe(true);
    expect(res.reason).toBe('item_errors');
    expect(res.errors).toHaveLength(2);
    expect(res.estimatedQuotaUsed).toBe(50);
    expect(global.YouTube.PlaylistItems.remove).toHaveBeenCalledTimes(1);
    expect(global.YouTube.PlaylistItems.remove).toHaveBeenCalledWith('item_no_vid');
  });

  it('skips items missing videoId or id when moving to a playlist', () => {
    const scannedItems = [
      { id: 'item_no_vid', snippet: { videoOwnerChannelId: 'UC_A', resourceId: { videoId: null } } },
      { id: null, snippet: { videoOwnerChannelId: 'UC_A', resourceId: { videoId: 'v2' } } }
    ];

    const res = moveVideosByChannel('PL_SRC', 'PL_DEST', ['UC_A'], 50, scannedItems);

    expect(res.movedCount).toBe(0);
    expect(res.remainingCount).toBe(2);
    expect(res.incomplete).toBe(true);
    expect(res.reason).toBe('item_errors');
    expect(res.errors).toHaveLength(2);
    expect(res.estimatedQuotaUsed).toBe(0);
    expect(global.YouTube.PlaylistItems.insert).not.toHaveBeenCalled();
    expect(global.YouTube.PlaylistItems.remove).not.toHaveBeenCalled();
  });

  it('inserts and removes videos without re-scanning when destination is a normal playlist', () => {
    const scannedItems = [
      { id: 'item1', snippet: { videoOwnerChannelId: 'UC_A', resourceId: { videoId: 'v1' } } }
    ];

    const res = moveVideosByChannel('PL_SRC', 'PL_DEST', ['UC_A'], 50, scannedItems);

    expect(res.success).toBe(true);
    expect(res.isTrash).toBe(false);
    expect(res.movedCount).toBe(1);
    expect(res.partialFailures).toEqual([]);
    expect(global.YouTube.PlaylistItems.list).not.toHaveBeenCalled();
    expect(global.YouTube.PlaylistItems.insert).toHaveBeenCalledWith({
      snippet: {
        playlistId: 'PL_DEST',
        resourceId: {
          kind: 'youtube#video',
          videoId: 'v1'
        }
      }
    }, 'snippet');
    expect(global.YouTube.PlaylistItems.remove).toHaveBeenCalledWith('item1');
    expect(res.estimatedQuotaUsed).toBe(100);
    expect(mockLock.releaseLock).toHaveBeenCalled();
  });

  it('sets reason to item_errors when individual insert operations fail', () => {
    const scannedItems = [
      { id: 'item1', snippet: { videoOwnerChannelId: 'UC_A', resourceId: { videoId: 'v1' } } }
    ];
    global.YouTube.PlaylistItems.insert.mockImplementation(() => {
      throw new Error('videoNotFound');
    });

    const res = moveVideosByChannel('PL_SRC', 'PL_DEST', ['UC_A'], 50, scannedItems);

    expect(res.incomplete).toBe(true);
    expect(res.movedCount).toBe(0);
    expect(res.remainingCount).toBe(1);
    expect(res.reason).toBe('item_errors');
    expect(res.errors).toHaveLength(1);
    expect(res.partialFailures).toEqual([]);
    expect(res.estimatedQuotaUsed).toBe(0);
    expect(mockLock.releaseLock).toHaveBeenCalled();
  });

  it('tracks partial failure and spent quota when insert succeeds and remove fails', () => {
    const scannedItems = [
      { id: 'item1', snippet: { videoOwnerChannelId: 'UC_A', resourceId: { videoId: 'v1' } } }
    ];
    global.YouTube.PlaylistItems.remove.mockImplementation(() => {
      throw new Error('playlistItemNotFound');
    });

    const res = moveVideosByChannel('PL_SRC', 'PL_DEST', ['UC_A'], 50, scannedItems);

    expect(res.incomplete).toBe(true);
    expect(res.movedCount).toBe(0);
    expect(res.remainingCount).toBe(1);
    expect(res.reason).toBe('item_errors');
    expect(res.quotaExceeded).toBe(false);
    expect(res.estimatedQuotaUsed).toBe(50);
    expect(res.partialFailures).toEqual([
      { itemId: 'item1', videoId: 'v1', error: 'playlistItemNotFound' }
    ]);
    expect(res.errors).toHaveLength(1);
    expect(res.errors[0]).toContain('Re-running will create a duplicate');
    expect(mockLock.releaseLock).toHaveBeenCalled();
  });

  it('stops immediately and records partial failure when remove fails with quotaExceeded', () => {
    const scannedItems = [
      { id: 'item1', snippet: { videoOwnerChannelId: 'UC_A', resourceId: { videoId: 'v1' } } },
      { id: 'item2', snippet: { videoOwnerChannelId: 'UC_A', resourceId: { videoId: 'v2' } } }
    ];
    global.YouTube.PlaylistItems.remove.mockImplementation(() => {
      throw new Error('quotaExceeded');
    });

    const res = moveVideosByChannel('PL_SRC', 'PL_DEST', ['UC_A'], 50, scannedItems);

    expect(res.incomplete).toBe(true);
    expect(res.movedCount).toBe(0);
    expect(res.remainingCount).toBe(2);
    expect(res.quotaExceeded).toBe(true);
    expect(res.reason).toBe('quota_exceeded');
    expect(res.estimatedQuotaUsed).toBe(50);
    expect(res.partialFailures).toEqual([
      { itemId: 'item1', videoId: 'v1', error: 'quotaExceeded' }
    ]);
    expect(global.YouTube.PlaylistItems.insert).toHaveBeenCalledTimes(1);
    expect(global.YouTube.PlaylistItems.remove).toHaveBeenCalledTimes(1);
  });

  it('stops cleanly when elapsed time reaches MOVE_MAX_EXECUTION_MS', () => {
    const dateSpy = jest.spyOn(Date, 'now')
      .mockReturnValueOnce(0)
      .mockReturnValueOnce(1000)
      .mockReturnValueOnce(MOVE_MAX_EXECUTION_MS + 1);

    const scannedItems = [
      { id: 'item1', snippet: { videoOwnerChannelId: 'UC_A', resourceId: { videoId: 'v1' } } },
      { id: 'item2', snippet: { videoOwnerChannelId: 'UC_A', resourceId: { videoId: 'v2' } } }
    ];

    const res = moveVideosByChannel('PL_SRC', DESTINATION_TRASH, ['UC_A'], 50, scannedItems);

    expect(dateSpy).toHaveBeenCalled();
    expect(res.incomplete).toBe(true);
    expect(res.movedCount).toBe(1);
    expect(res.remainingCount).toBe(1);
    expect(res.reason).toBe('time_limit_reached');
    expect(res.estimatedQuotaUsed).toBe(50);
    expect(global.YouTube.PlaylistItems.remove).toHaveBeenCalledTimes(1);
  });

  it('sets reason to batch_cap_reached when matching exceeds batchCap and items succeed', () => {
    const scannedItems = [
      { id: 'item1', snippet: { videoOwnerChannelId: 'UC_A', resourceId: { videoId: 'v1' } } },
      { id: 'item2', snippet: { videoOwnerChannelId: 'UC_A', resourceId: { videoId: 'v2' } } }
    ];

    const res = moveVideosByChannel('PL_SRC', DESTINATION_TRASH, ['UC_A'], 1, scannedItems);

    expect(res.incomplete).toBe(true);
    expect(res.movedCount).toBe(1);
    expect(res.remainingCount).toBe(1);
    expect(res.reason).toBe('batch_cap_reached');
    expect(res.estimatedQuotaUsed).toBe(50);
  });

  it('throws error if LockService cannot acquire lock', () => {
    mockLock.tryLock.mockReturnValue(false);

    expect(() => moveVideosByChannel('PL_SRC', 'PL_DEST', ['UC_A'], 50, []))
      .toThrow('Another YouTube Tools operation is currently running');
  });
});
