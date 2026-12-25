const { SHEET_VIDEOS, SHEET_SETTINGS, SHEET_HISTORY } = require('../Main');
global.SHEET_VIDEOS = SHEET_VIDEOS;
global.SHEET_SETTINGS = SHEET_SETTINGS;
global.SHEET_HISTORY = SHEET_HISTORY;

const {
  isQuotaExceededError,
  refreshPlaylistConfig,
  addToPlaylist,
  escapeFormula,
  getDeleteRanges
} = require('../Library');

global.isQuotaExceededError = isQuotaExceededError;
global.refreshPlaylistConfig = refreshPlaylistConfig;
global.addToPlaylist = addToPlaylist;
global.escapeFormula = escapeFormula;
global.getDeleteRanges = getDeleteRanges;

const { processSelectedVideos } = require('../Workflow_Process');

describe('Workflow_Process - processSelectedVideos', () => {
  let mockSs;
  let mockVideoSheet;
  let mockSettingsSheet;
  let mockHistorySheet;
  let mockLock;
  let alertMock;
  let setNoteMock;
  let getNotesMock;
  let setNotesMock;
  let historySetValuesMock;
  let videoRows;
  let videoNotes;

  beforeEach(() => {
    mockLock = {
      tryLock: jest.fn(() => true),
      releaseLock: jest.fn()
    };
    global.LockService = {
      getDocumentLock: jest.fn(() => mockLock)
    };

    alertMock = jest.fn();
    global.SpreadsheetApp = {
      getActiveSpreadsheet: jest.fn(() => mockSs),
      getUi: jest.fn(() => ({ alert: alertMock })),
      flush: jest.fn()
    };
    global.YouTube = {
      PlaylistItems: {
        insert: jest.fn()
      }
    };

    videoRows = [
      ['Favorites', '', '5.00', 'ChanA', 'Title 1', 'vid1', new Date()],
      ['', '', '3.00', 'ChanB', 'Title 2', 'vid2', new Date()],
      ['UnknownPlaylist', '', '2.00', 'ChanC', 'Title 3', 'vid3', new Date()]
    ];
    videoNotes = null;

    setNoteMock = jest.fn();
    getNotesMock = jest.fn((numRows) => {
      if (videoNotes) {
        return videoNotes.map(row => [...row]);
      }
      return Array.from({ length: numRows || 1 }, () => ['']);
    });
    setNotesMock = jest.fn();
    historySetValuesMock = jest.fn();

    mockVideoSheet = {
      getLastRow: jest.fn(() => videoRows.length + 1),
      getMaxRows: jest.fn(() => 10),
      getFrozenRows: jest.fn(() => 1),
      getRange: jest.fn((_row, _col, numRows) => ({
        getValues: jest.fn(() => videoRows),
        getNotes: jest.fn(() => getNotesMock(numRows)),
        setNotes: setNotesMock,
        setNote: setNoteMock,
        setBackground: jest.fn(() => ({
          clearDataValidations: jest.fn(() => ({
            clearNote: jest.fn()
          }))
        })),
        activate: jest.fn()
      })),
      deleteRows: jest.fn(),
      insertRowsAfter: jest.fn(),
      setRowHeights: jest.fn()
    };

    mockSettingsSheet = {
      getLastRow: jest.fn(() => 2),
      getRange: jest.fn(() => ({
        getValues: jest.fn(() => [
          ['Playlist Name', 'Playlist ID'],
          ['Favorites', 'PL_FAV_123']
        ])
      }))
    };

    mockHistorySheet = {
      getLastRow: jest.fn(() => 1),
      getRange: jest.fn(() => ({
        setValues: historySetValuesMock
      })),
      deleteRows: jest.fn()
    };

    mockSs = {
      getSheetByName: jest.fn(name => {
        if (name === SHEET_VIDEOS) return mockVideoSheet;
        if (name === SHEET_SETTINGS) return mockSettingsSheet;
        if (name === SHEET_HISTORY) return mockHistorySheet;
        return null;
      }),
      toast: jest.fn()
    };
  });

  afterEach(() => {
    global.escapeFormula = escapeFormula;
    jest.restoreAllMocks();
  });

  it('alerts and exits when a required sheet is missing', () => {
    mockSs.getSheetByName.mockReturnValue(null);
    processSelectedVideos();
    expect(alertMock).toHaveBeenCalledWith(expect.stringContaining('Required sheet(s)'));
  });

  it('alerts and exits when lock cannot be acquired', () => {
    mockLock.tryLock.mockReturnValue(false);
    processSelectedVideos();
    expect(alertMock).toHaveBeenCalledWith(expect.stringContaining('Another YouTube Tools operation is currently running'));
  });

  it('alerts when no videos to process (lastRow < 2)', () => {
    mockVideoSheet.getLastRow.mockReturnValue(1);
    processSelectedVideos();
    expect(alertMock).toHaveBeenCalledWith('No videos to process.');
    expect(mockLock.releaseLock).toHaveBeenCalled();
  });

  it('processes playlist choices, discards, and marks invalid choices with notes', () => {
    processSelectedVideos();

    // Favorites should be added to playlist
    expect(global.YouTube.PlaylistItems.insert).toHaveBeenCalledWith({
      snippet: {
        playlistId: 'PL_FAV_123',
        resourceId: { kind: 'youtube#video', videoId: 'vid1' }
      }
    }, 'snippet');

    // Rows 2 and 3 should be deleted (Favorites and Discard), Row 4 (UnknownPlaylist) kept with note
    expect(mockVideoSheet.deleteRows).toHaveBeenCalled();
    expect(setNotesMock).toHaveBeenCalledTimes(1);
    expect(setNoteMock).not.toHaveBeenCalled();
    expect(global.SpreadsheetApp.flush).toHaveBeenCalledTimes(1);
    expect(alertMock).toHaveBeenCalledWith(expect.stringContaining('Failed / Unresolved: 1'));
    expect(mockLock.releaseLock).toHaveBeenCalled();
  });

  it('breaks early on quotaExceeded error', () => {
    global.YouTube.PlaylistItems.insert.mockImplementation(() => {
      throw new Error('The user has exceeded their dailyLimitExceeded quota.');
    });

    processSelectedVideos();

    expect(alertMock).toHaveBeenCalledWith(expect.stringContaining('WARNING: DAILY QUOTA LIMIT REACHED'));
    expect(setNotesMock).toHaveBeenCalledTimes(1);
    expect(setNoteMock).not.toHaveBeenCalled();
    expect(global.SpreadsheetApp.flush).toHaveBeenCalledTimes(1);
    expect(mockLock.releaseLock).toHaveBeenCalled();
  });

  it('batches error notes via getNotes/setNotes and preserves existing notes on untouched rows', () => {
    videoRows = [
      ['Favorites', '', '5.00', 'ChanA', 'Title 1', 'vid1', new Date()],
      ['', '', '3.00', 'ChanB', 'Title 2', 'vid2', new Date()],
      ['UnknownPlaylist', '', '2.00', 'ChanC', 'Title 3', 'vid3', new Date()]
    ];
    videoNotes = [
      [''],
      ['Existing note on row 3'],
      ['']
    ];
    global.YouTube.PlaylistItems.insert.mockImplementation(() => {
      throw new Error('videoNotFound');
    });

    processSelectedVideos();

    expect(getNotesMock).toHaveBeenCalledTimes(1);
    expect(getNotesMock).toHaveBeenCalledWith(3);
    expect(setNotesMock).toHaveBeenCalledTimes(1);
    expect(setNotesMock).toHaveBeenCalledWith([
      ['Error: Playlist insertion failed: videoNotFound'],
      ['Existing note on row 3'],
      ['Error: Playlist "UnknownPlaylist" not found in Settings.']
    ]);
    expect(setNoteMock).not.toHaveBeenCalled();
    expect(mockVideoSheet.deleteRows).toHaveBeenCalledWith(3, 1);
    expect(historySetValuesMock).toHaveBeenCalledTimes(1);
    expect(global.SpreadsheetApp.flush).toHaveBeenCalledTimes(1);
  });

  it('stops cleanly before timeout, flushes progress, and alerts with resume guidance', () => {
    videoRows = [
      ['Favorites', '', '5.00', 'ChanA', 'Title 1', 'vid1', new Date()],
      ['Favorites', '', '4.00', 'ChanB', 'Title 2', 'vid2', new Date()],
      ['Favorites', '', '3.00', 'ChanC', 'Title 3', 'vid3', new Date()]
    ];
    jest.spyOn(Date, 'now')
      .mockReturnValueOnce(0)
      .mockReturnValueOnce(1000)
      .mockReturnValueOnce(270000);

    processSelectedVideos();

    expect(global.YouTube.PlaylistItems.insert).toHaveBeenCalledTimes(1);
    expect(global.YouTube.PlaylistItems.insert).toHaveBeenCalledWith({
      snippet: {
        playlistId: 'PL_FAV_123',
        resourceId: { kind: 'youtube#video', videoId: 'vid1' }
      }
    }, 'snippet');
    expect(mockVideoSheet.deleteRows).toHaveBeenCalledWith(2, 1);
    expect(historySetValuesMock).toHaveBeenCalledTimes(1);
    expect(historySetValuesMock.mock.calls[0][0]).toHaveLength(1);
    expect(global.SpreadsheetApp.flush).toHaveBeenCalledTimes(1);
    expect(alertMock).toHaveBeenCalledWith(expect.stringContaining('Processing Paused (Time Limit Reached).'));
    expect(alertMock).toHaveBeenCalledWith(expect.stringContaining('Run "Process Selected" again'));
    expect(mockLock.releaseLock).toHaveBeenCalled();
  });

  it('shows both failure count and resume guidance when time limit is hit after a failure', () => {
    videoRows = [
      ['UnknownPlaylist', '', '5.00', 'ChanA', 'Title 1', 'vid1', new Date()],
      ['Favorites', '', '4.00', 'ChanB', 'Title 2', 'vid2', new Date()]
    ];
    jest.spyOn(Date, 'now')
      .mockReturnValueOnce(0)
      .mockReturnValueOnce(1000)
      .mockReturnValueOnce(270000);

    processSelectedVideos();

    expect(global.YouTube.PlaylistItems.insert).not.toHaveBeenCalled();
    expect(setNotesMock).toHaveBeenCalledWith([
      ['Error: Playlist "UnknownPlaylist" not found in Settings.'],
      ['']
    ]);
    expect(alertMock).toHaveBeenCalledWith(expect.stringContaining('Processing Paused (Time Limit Reached).'));
    expect(alertMock).toHaveBeenCalledWith(expect.stringContaining('Failed / Unresolved: 1'));
    expect(alertMock).toHaveBeenCalledWith(expect.stringContaining('Run "Process Selected" again'));
    expect(mockLock.releaseLock).toHaveBeenCalled();
  });

  it('flushes partial progress and propagates the original error on mid-loop crash', () => {
    videoRows = [
      ['Favorites', '', '5.00', 'ChanA', 'Title 1', 'vid1', new Date()],
      ['UnknownPlaylist', '', '3.00', 'ChanB', 'Title 2', 'vid2', new Date()],
      ['', '', '2.00', 'ChanC', 'Title 3', 'vid3', new Date()]
    ];
    let callCount = 0;
    global.escapeFormula = jest.fn(val => {
      callCount++;
      if (val === 'Title 3') {
        throw new Error('Unexpected mid-loop failure');
      }
      return escapeFormula(val);
    });

    expect(() => processSelectedVideos()).toThrow('Unexpected mid-loop failure');

    expect(setNotesMock).toHaveBeenCalledTimes(1);
    expect(setNotesMock).toHaveBeenCalledWith([
      [''],
      ['Error: Playlist "UnknownPlaylist" not found in Settings.'],
      ['']
    ]);
    expect(mockVideoSheet.deleteRows).toHaveBeenCalledWith(2, 1);
    expect(historySetValuesMock).toHaveBeenCalledTimes(1);
    expect(historySetValuesMock.mock.calls[0][0]).toHaveLength(1);
    expect(global.SpreadsheetApp.flush).toHaveBeenCalledTimes(1);
    expect(mockLock.releaseLock).toHaveBeenCalled();
    expect(callCount).toBeGreaterThan(0);
  });

  it('continues remaining flush steps and rethrows flush error on normal completion', () => {
    videoRows = [
      ['Favorites', '', '5.00', 'ChanA', 'Title 1', 'vid1', new Date()],
      ['UnknownPlaylist', '', '2.00', 'ChanC', 'Title 3', 'vid3', new Date()]
    ];
    setNotesMock.mockImplementation(() => {
      throw new Error('Notes write failed');
    });

    expect(() => processSelectedVideos()).toThrow('Notes write failed');

    expect(mockVideoSheet.deleteRows).toHaveBeenCalledWith(2, 1);
    expect(historySetValuesMock).toHaveBeenCalledTimes(1);
    expect(global.SpreadsheetApp.flush).toHaveBeenCalledTimes(1);
    expect(alertMock).not.toHaveBeenCalled();
    expect(mockSs.toast).not.toHaveBeenCalledWith(expect.stringContaining('Processing Complete'), expect.anything(), expect.anything());
    expect(mockLock.releaseLock).toHaveBeenCalled();
  });

  it('skips completely blank rows silently without API calls, history writes, or deletion', () => {
    videoRows = [
      ['', '', '', '', '', '', '']
    ];

    processSelectedVideos();

    expect(global.YouTube.PlaylistItems.insert).not.toHaveBeenCalled();
    expect(historySetValuesMock).not.toHaveBeenCalled();
    expect(mockVideoSheet.deleteRows).not.toHaveBeenCalled();
    expect(setNotesMock).not.toHaveBeenCalled();
    expect(setNoteMock).not.toHaveBeenCalled();
    expect(alertMock).not.toHaveBeenCalled();
    expect(mockSs.toast).toHaveBeenCalledWith(expect.stringContaining('Added: 0\nDiscarded: 0'), 'Done', 5);
  });

  it('flags missing or blank-after-normalization video IDs without calling API or logging History', () => {
    videoRows = [
      ['Favorites', '', '5.00', 'ChanA', 'Title 1', '', new Date()],
      ['Favorites', '', '4.00', 'ChanB', 'Title 2', '   ', new Date()],
      ['Favorites', '', '3.00', 'ChanC', 'Title 3', "'", new Date()],
      ['', '', '2.00', 'ChanD', 'Title 4', '', new Date()]
    ];

    processSelectedVideos();

    expect(global.YouTube.PlaylistItems.insert).not.toHaveBeenCalled();
    expect(historySetValuesMock).not.toHaveBeenCalled();
    expect(mockVideoSheet.deleteRows).not.toHaveBeenCalled();
    expect(setNotesMock).toHaveBeenCalledTimes(1);
    expect(setNotesMock).toHaveBeenCalledWith([
      ['Error: Missing Video ID.'],
      ['Error: Missing Video ID.'],
      ['Error: Missing Video ID.'],
      ['Error: Missing Video ID.']
    ]);
    expect(setNoteMock).not.toHaveBeenCalled();
    expect(alertMock).toHaveBeenCalledWith(expect.stringContaining('Failed / Unresolved: 4'));
  });

  it('normalizes untrimmed and apostrophe-prefixed video IDs before inserting', () => {
    videoRows = [
      ['Favorites', '', '5.00', 'ChanA', 'Title 1', " 'vid123 ", new Date()]
    ];

    processSelectedVideos();

    expect(global.YouTube.PlaylistItems.insert).toHaveBeenCalledWith({
      snippet: {
        playlistId: 'PL_FAV_123',
        resourceId: { kind: 'youtube#video', videoId: 'vid123' }
      }
    }, 'snippet');
    expect(mockVideoSheet.deleteRows).toHaveBeenCalledWith(2, 1);
    expect(historySetValuesMock).toHaveBeenCalledTimes(1);
  });
});
