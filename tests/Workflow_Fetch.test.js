const { SHEET_VIDEOS, SHEET_SETTINGS, SHEET_HISTORY } = require('../Main');
global.SHEET_VIDEOS = SHEET_VIDEOS;
global.SHEET_SETTINGS = SHEET_SETTINGS;
global.SHEET_HISTORY = SHEET_HISTORY;

const { isQuotaExceededError, parseDuration, escapeFormula } = require('../Library');
const {
  formatMaintenanceWindow,
  formatFetchErrorAlert,
  parseLastRunTime,
  isRetryableRssStatus,
  fetchRssBatchWithRetries,
  RSS_LOOKBACK_MS,
  RSS_RETRY_BACKOFF_MS,
  checkNewVideos
} = require('../Workflow_Fetch');

const WINTER_REF = new Date('2026-01-15T12:00:00Z');
const SUMMER_REF = new Date('2026-07-15T12:00:00Z');

/**
 * Creates a minimal mock XmlService response matching a list of video entries.
 *
 * @param {Array<{id: string, title: string, channel: string, published: string, thumb?: string}>} entries
 * @return {Object} Mock response object with getResponseCode and getContentText.
 */
function makeFeedResponse(entries) {
  return {
    getResponseCode: () => 200,
    getContentText: () => JSON.stringify(entries)
  };
}

/**
 * Creates a mock HTTP error response.
 *
 * @param {number} code - HTTP status code.
 * @param {string} [body] - Response body text.
 * @return {Object} Mock response object.
 */
function makeErrorResponse(code, body) {
  return {
    getResponseCode: () => code,
    getContentText: () => body || `HTTP ${code}`
  };
}

/**
 * Builds a mock XmlService that parses JSON-serialized entries from makeFeedResponse.
 *
 * @return {Object} Mock XmlService implementation.
 */
function makeMockXmlService() {
  return {
    getNamespace: jest.fn(() => ({})),
    parse: jest.fn(text => {
      const entries = JSON.parse(text);
      return {
        getRootElement: () => ({
          getChildren: tag => {
            if (tag !== 'entry') return [];
            return entries.map(e => ({
              getChild: name => {
                if (name === 'published') return { getText: () => e.published };
                if (name === 'videoId') return { getText: () => e.id };
                if (name === 'title') return { getText: () => e.title };
                if (name === 'author') {
                  return {
                    getChild: childName => (childName === 'name' ? { getText: () => e.channel } : null)
                  };
                }
                if (name === 'group' && e.thumb) {
                  return {
                    getChild: childName => (
                      childName === 'thumbnail'
                        ? { getAttribute: attr => (attr === 'url' ? { getValue: () => e.thumb } : null) }
                        : null
                    )
                  };
                }
                return null;
              }
            }));
          }
        })
      };
    })
  };
}

describe('Workflow_Fetch - formatMaintenanceWindow', () => {
  it('formats winter (EST) maintenance windows accurately', () => {
    expect(formatMaintenanceWindow('America/New_York', WINTER_REF)).toBe('8 PM to 7 AM EST');
    expect(formatMaintenanceWindow('America/Los_Angeles', WINTER_REF)).toBe('5 PM to 4 AM PST');
    expect(formatMaintenanceWindow('America/Chicago', WINTER_REF)).toBe('7 PM to 6 AM CST');
    expect(formatMaintenanceWindow('UTC', WINTER_REF)).toBe('1 AM to 12 PM UTC');
    expect(formatMaintenanceWindow('America/Phoenix', WINTER_REF)).toBe('6 PM to 5 AM MST');
    expect(formatMaintenanceWindow('Australia/Sydney', WINTER_REF)).toBe('12 PM to 11 PM GMT+11');
  });

  it('formats summer (EDT) maintenance windows accurately', () => {
    expect(formatMaintenanceWindow('America/New_York', SUMMER_REF)).toBe('8 PM to 7 AM EDT');
    expect(formatMaintenanceWindow('America/Los_Angeles', SUMMER_REF)).toBe('5 PM to 4 AM PDT');
    expect(formatMaintenanceWindow('America/Chicago', SUMMER_REF)).toBe('7 PM to 6 AM CDT');
    expect(formatMaintenanceWindow('UTC', SUMMER_REF)).toBe('12 AM to 11 AM UTC');
    expect(formatMaintenanceWindow('America/Phoenix', SUMMER_REF)).toBe('5 PM to 4 AM MST');
    expect(formatMaintenanceWindow('Australia/Sydney', SUMMER_REF)).toBe('10 AM to 9 PM GMT+10');
  });

  it('falls back to default ET label when timezone is missing or invalid', () => {
    expect(formatMaintenanceWindow(null, WINTER_REF)).toBe('8 PM to 7 AM ET');
    expect(formatMaintenanceWindow(undefined, WINTER_REF)).toBe('8 PM to 7 AM ET');
    expect(formatMaintenanceWindow('', WINTER_REF)).toBe('8 PM to 7 AM ET');
    expect(formatMaintenanceWindow('   ', WINTER_REF)).toBe('8 PM to 7 AM ET');
    expect(formatMaintenanceWindow(123, WINTER_REF)).toBe('8 PM to 7 AM ET');
    expect(formatMaintenanceWindow('Invalid/Timezone_String', WINTER_REF)).toBe('8 PM to 7 AM ET');
  });
});

describe('Workflow_Fetch - formatFetchErrorAlert', () => {
  it('returns actionable deleted-channel alert with URL for single-channel 404', () => {
    const alertMsg = formatFetchErrorAlert(
      [{ channelId: 'UC_DEAD_1', statusCode: 404 }],
      'America/New_York',
      WINTER_REF
    );
    expect(alertMsg).toBe(
      'Unable to fetch the RSS feed for channel UC_DEAD_1 (HTTP 404). This channel may have been deleted or terminated (check https://www.youtube.com/channel/UC_DEAD_1 and unsubscribe if it no longer exists), or YouTube servers may be undergoing routine overnight maintenance (typically 8 PM to 7 AM EST). No videos were missed. Please try again later.'
    );
  });

  it('returns maintenance alert with details for multi-channel 404s and truncates past 3', () => {
    const two404s = formatFetchErrorAlert(
      [
        { channelId: 'UC_1', statusCode: 404 },
        { channelId: 'UC_2', statusCode: 404 }
      ],
      'America/New_York',
      SUMMER_REF
    );
    expect(two404s).toBe(
      'YouTube servers appear to be undergoing routine overnight maintenance (typically 8 PM to 7 AM EDT). Details: 2 channels failed: UC_1 (HTTP 404), UC_2 (HTTP 404). No videos were missed. Please try checking again later.'
    );

    const five404s = formatFetchErrorAlert(
      [
        { channelId: 'UC_1', statusCode: 404 },
        { channelId: 'UC_2', statusCode: 404 },
        { channelId: 'UC_3', statusCode: 404 },
        { channelId: 'UC_4', statusCode: 404 },
        { channelId: 'UC_5', statusCode: 404 }
      ],
      'America/New_York',
      WINTER_REF
    );
    expect(five404s).toBe(
      'YouTube servers appear to be undergoing routine overnight maintenance (typically 8 PM to 7 AM EST). Details: 5 channels failed: UC_1 (HTTP 404), UC_2 (HTTP 404), UC_3 (HTTP 404) and 2 more. No videos were missed. Please try checking again later.'
    );
  });

  it('returns maintenance alert for 500 and 503 server errors', () => {
    const alert500 = formatFetchErrorAlert(
      [{ channelId: 'UC_1', statusCode: 500 }],
      'America/New_York',
      WINTER_REF
    );
    expect(alert500).toBe(
      'YouTube servers appear to be undergoing routine overnight maintenance (typically 8 PM to 7 AM EST). Details: HTTP 500 for channel UC_1. No videos were missed. Please try checking again later.'
    );

    const alert503 = formatFetchErrorAlert(
      [{ channelId: 'UC_1', statusCode: 503 }],
      'America/Los_Angeles',
      SUMMER_REF
    );
    expect(alert503).toBe(
      'YouTube servers appear to be undergoing routine overnight maintenance (typically 5 PM to 4 AM PDT). Details: HTTP 503 for channel UC_1. No videos were missed. Please try checking again later.'
    );
  });

  it('returns rate-limit alert for 429 responses', () => {
    const alert429 = formatFetchErrorAlert(
      [{ channelId: 'UC_1', statusCode: 429 }],
      'America/New_York',
      WINTER_REF
    );
    expect(alert429).toBe(
      'YouTube temporarily rate-limited RSS feed requests (HTTP 429 for channel UC_1). No videos were missed. Please wait a few minutes and try again.'
    );
  });

  it('returns generic error alert with diagnostics for 403, 400, mixed 4xx, and empty input', () => {
    expect(
      formatFetchErrorAlert([{ channelId: 'UC_1', statusCode: 403 }], 'America/New_York', WINTER_REF)
    ).toBe(
      'Unable to check for new videos right now (HTTP 403 for channel UC_1). No videos were missed. Please try again later.'
    );

    expect(
      formatFetchErrorAlert([{ channelId: 'UC_1', statusCode: 400 }], 'America/New_York', WINTER_REF)
    ).toBe(
      'Unable to check for new videos right now (HTTP 400 for channel UC_1). No videos were missed. Please try again later.'
    );

    expect(
      formatFetchErrorAlert(
        [
          { channelId: 'UC_1', statusCode: 404 },
          { channelId: 'UC_2', statusCode: 403 }
        ],
        'America/New_York',
        WINTER_REF
      )
    ).toBe(
      'Unable to check for new videos right now (2 channels failed: UC_1 (HTTP 404), UC_2 (HTTP 403)). No videos were missed. Please try again later.'
    );

    expect(formatFetchErrorAlert([], 'America/New_York', WINTER_REF)).toBe(
      'Unable to check for new videos right now. No videos were missed. Please try again later.'
    );
  });
});

describe('Workflow_Fetch - parseLastRunTime', () => {
  it('parses naive T and space-separated ISO strings in the spreadsheet timezone', () => {
    expect(parseLastRunTime('2026-01-15T12:00:00', 'America/Los_Angeles').toISOString())
      .toBe('2026-01-15T20:00:00.000Z');
    expect(parseLastRunTime('2026-01-15 12:00:00', 'Asia/Tokyo').toISOString())
      .toBe('2026-01-15T03:00:00.000Z');
    expect(parseLastRunTime('2026-01-15T12:00:00', 'UTC').toISOString())
      .toBe('2026-01-15T12:00:00.000Z');
    expect(parseLastRunTime('2026-01-15T12:00:00', 'America/New_York').toISOString())
      .toBe('2026-01-15T17:00:00.000Z');
    expect(parseLastRunTime('2026-07-15T12:00:00', 'America/New_York').toISOString())
      .toBe('2026-07-15T16:00:00.000Z');
  });

  it('parses date-only strings and fractional seconds accurately', () => {
    expect(parseLastRunTime('2026-01-15', 'America/New_York').toISOString())
      .toBe('2026-01-15T05:00:00.000Z');
    expect(parseLastRunTime('2026-01-15T12:00:00.5', 'UTC').toISOString())
      .toBe('2026-01-15T12:00:00.500Z');
  });

  it('converges accurately across DST transitions', () => {
    expect(parseLastRunTime('2026-03-08T03:30:00', 'America/New_York').toISOString())
      .toBe('2026-03-08T07:30:00.000Z');
    expect(parseLastRunTime('2026-11-01T01:30:00', 'America/New_York').toISOString())
      .toBe('2026-11-01T05:30:00.000Z');
  });

  it('respects explicit offsets and valid Date instances', () => {
    expect(parseLastRunTime('2026-11-01T12:00:00-05:00', 'Asia/Tokyo').toISOString())
      .toBe('2026-11-01T17:00:00.000Z');
    expect(parseLastRunTime('2026-11-01T12:00:00Z', 'America/New_York').toISOString())
      .toBe('2026-11-01T12:00:00.000Z');

    const d = new Date('2026-05-01T10:00:00Z');
    expect(parseLastRunTime(d, 'America/New_York')).toBe(d);
  });

  it('rejects invalid dates, calendar rollovers, and non-date primitives', () => {
    expect(parseLastRunTime('2026-02-30T12:00:00', 'UTC')).toBeNull();
    expect(parseLastRunTime('2026-02-30T12:00:00Z', 'UTC')).toBeNull();
    expect(parseLastRunTime('2026-01-15T25:00:00', 'UTC')).toBeNull();
    expect(parseLastRunTime('not-a-date', 'UTC')).toBeNull();
    expect(parseLastRunTime('', 'UTC')).toBeNull();
    expect(parseLastRunTime('   ', 'UTC')).toBeNull();
    expect(parseLastRunTime(12345, 'UTC')).toBeNull();
    expect(parseLastRunTime(new Date('invalid'), 'UTC')).toBeNull();
  });

  it('falls back gracefully when timezone is invalid', () => {
    const parsed = parseLastRunTime('2026-01-15T12:00:00', 'Invalid/Timezone');
    expect(parsed).toBeInstanceOf(Date);
    expect(isNaN(parsed.getTime())).toBe(false);
  });
});

describe('Workflow_Fetch - isRetryableRssStatus & fetchRssBatchWithRetries', () => {
  beforeEach(() => {
    global.Utilities = { sleep: jest.fn() };
    global.UrlFetchApp = { fetchAll: jest.fn() };
  });

  it('identifies retryable RSS HTTP status codes', () => {
    expect(isRetryableRssStatus(404)).toBe(true);
    expect(isRetryableRssStatus(429)).toBe(true);
    expect(isRetryableRssStatus(500)).toBe(true);
    expect(isRetryableRssStatus(503)).toBe(true);
    expect(isRetryableRssStatus(400)).toBe(false);
    expect(isRetryableRssStatus(403)).toBe(false);
    expect(isRetryableRssStatus(200)).toBe(false);
  });

  it('retries only failed URLs and shrinks the retry subset across attempts', () => {
    global.UrlFetchApp.fetchAll
      .mockReturnValueOnce([
        makeFeedResponse([]),
        makeErrorResponse(503),
        makeErrorResponse(429)
      ])
      .mockReturnValueOnce([
        makeFeedResponse([]),
        makeErrorResponse(404)
      ])
      .mockReturnValueOnce([
        makeFeedResponse([])
      ]);

    const result = fetchRssBatchWithRetries(['UC_1', 'UC_2', 'UC_3']);

    expect(result.failures).toEqual([]);
    expect(result.responses.map(r => r.getResponseCode())).toEqual([200, 200, 200]);
    expect(global.Utilities.sleep).toHaveBeenNthCalledWith(1, RSS_RETRY_BACKOFF_MS[0]);
    expect(global.Utilities.sleep).toHaveBeenNthCalledWith(2, RSS_RETRY_BACKOFF_MS[1]);
    expect(global.UrlFetchApp.fetchAll).toHaveBeenCalledTimes(3);
    expect(global.UrlFetchApp.fetchAll.mock.calls[1][0]).toHaveLength(2);
    expect(global.UrlFetchApp.fetchAll.mock.calls[2][0]).toHaveLength(1);
    expect(global.UrlFetchApp.fetchAll.mock.calls[2][0][0].url).toContain('UC_3');
  });

  it('returns unresolved failures after exhausting retries', () => {
    global.UrlFetchApp.fetchAll
      .mockReturnValueOnce([makeErrorResponse(404)])
      .mockReturnValueOnce([makeErrorResponse(404)])
      .mockReturnValueOnce([makeErrorResponse(500)]);

    const result = fetchRssBatchWithRetries(['UC_DEAD']);

    expect(global.Utilities.sleep).toHaveBeenCalledTimes(RSS_RETRY_BACKOFF_MS.length);
    expect(result.failures).toEqual([{ channelId: 'UC_DEAD', statusCode: 500 }]);
  });

  it('stops retrying immediately on non-retryable status on attempt 0 or retry attempt', () => {
    global.UrlFetchApp.fetchAll.mockReturnValueOnce([makeErrorResponse(403)]);
    const res0 = fetchRssBatchWithRetries(['UC_FORBIDDEN']);
    expect(global.Utilities.sleep).not.toHaveBeenCalled();
    expect(global.UrlFetchApp.fetchAll).toHaveBeenCalledTimes(1);
    expect(res0.failures).toEqual([{ channelId: 'UC_FORBIDDEN', statusCode: 403 }]);

    global.Utilities.sleep.mockClear();
    global.UrlFetchApp.fetchAll.mockReset();
    global.UrlFetchApp.fetchAll
      .mockReturnValueOnce([makeErrorResponse(500)])
      .mockReturnValueOnce([makeErrorResponse(403)]);

    const res1 = fetchRssBatchWithRetries(['UC_FLIP']);
    expect(global.Utilities.sleep).toHaveBeenCalledTimes(1);
    expect(global.UrlFetchApp.fetchAll).toHaveBeenCalledTimes(2);
    expect(res1.failures).toEqual([{ channelId: 'UC_FLIP', statusCode: 403 }]);
  });
});

describe('Workflow_Fetch - checkNewVideos', () => {
  let mockSs;
  let mockVideoSheet;
  let mockSettingsSheet;
  let mockHistorySheet;
  let mockLock;
  let alertMock;
  let consoleErrorSpy;
  let writtenRows;
  let rangeChain;

  beforeEach(() => {
    jest.useFakeTimers().setSystemTime(new Date('2026-01-15T17:00:00Z'));
    consoleErrorSpy = jest.spyOn(console, 'error').mockImplementation(() => {});
    writtenRows = null;

    mockLock = {
      tryLock: jest.fn(() => true),
      releaseLock: jest.fn()
    };
    global.LockService = {
      getDocumentLock: jest.fn(() => mockLock)
    };

    alertMock = jest.fn();
    const cellImageBuilder = {
      setSourceUrl: jest.fn().mockReturnThis(),
      build: jest.fn(() => 'IMG')
    };
    const validationBuilder = {
      requireValueInList: jest.fn().mockReturnThis(),
      setAllowInvalid: jest.fn().mockReturnThis(),
      build: jest.fn(() => 'RULE')
    };
    global.SpreadsheetApp = {
      getActiveSpreadsheet: jest.fn(() => mockSs),
      getUi: jest.fn(() => ({
        alert: alertMock,
        ButtonSet: { YES_NO: 'YES_NO' },
        Button: { YES: 'YES', NO: 'NO' }
      })),
      newCellImage: jest.fn(() => cellImageBuilder),
      newDataValidation: jest.fn(() => validationBuilder)
    };

    rangeChain = {
      getValues: jest.fn(() => []),
      setNumberFormat: jest.fn().mockReturnThis(),
      setValues: jest.fn(rows => {
        writtenRows = rows;
        return rangeChain;
      }),
      setDataValidation: jest.fn().mockReturnThis(),
      setBackgrounds: jest.fn().mockReturnThis(),
      activate: jest.fn().mockReturnThis()
    };

    mockVideoSheet = {
      getLastRow: jest.fn(() => 1),
      getRange: jest.fn(() => rangeChain),
      setRowHeights: jest.fn()
    };

    mockSettingsSheet = {};
    mockHistorySheet = null;

    mockSs = {
      getSheetByName: jest.fn(name => {
        if (name === SHEET_VIDEOS) return mockVideoSheet;
        if (name === SHEET_SETTINGS) return mockSettingsSheet;
        if (name === SHEET_HISTORY) return mockHistorySheet;
        return null;
      }),
      getSpreadsheetTimeZone: jest.fn(() => 'America/New_York'),
      toast: jest.fn()
    };

    global.refreshPlaylistConfig = jest.fn(() => ({ Favorites: 'PL_123' }));
    global.buildPredictionModel = jest.fn(() => ({}));
    global.predictPlaylist = jest.fn(() => '');
    global.getSettingValue = jest.fn((_sheet, label) => {
      if (label === 'Last Run Time') return '2026-01-15T12:00:00-05:00';
      if (label === 'Last Subscription Count') return 1;
      return '';
    });
    global.getSettingsData = jest.fn(() => [
      ['Last Run Time', '2026-01-15T12:00:00-05:00'],
      ['Last Subscription Count', 1],
      ['Playlist Name', 'Playlist ID'],
      ['Favorites', 'PL_123']
    ]);
    global.setSettingValues = jest.fn();
    global.getAllSubscriptions = jest.fn(() => ['UC_CHAN_1']);
    global.XmlService = makeMockXmlService();
    global.UrlFetchApp = { fetchAll: jest.fn() };
    global.Utilities = {
      sleep: jest.fn(),
      formatDate: jest.fn(d => d.toISOString())
    };
    global.isQuotaExceededError = isQuotaExceededError;
    global.parseDuration = parseDuration;
    global.escapeFormula = escapeFormula;
    global.YouTube = {
      Videos: {
        list: jest.fn(() => ({ items: [] }))
      }
    };
  });

  afterEach(() => {
    consoleErrorSpy.mockRestore();
    jest.useRealTimers();
  });

  it('shows single-channel 404 alert after retries and aborts fail-closed without building model', () => {
    global.UrlFetchApp.fetchAll.mockReturnValue([makeErrorResponse(404)]);

    checkNewVideos();

    expect(global.UrlFetchApp.fetchAll).toHaveBeenCalledTimes(3);
    expect(alertMock).toHaveBeenCalledWith(
      'Unable to fetch the RSS feed for channel UC_CHAN_1 (HTTP 404). This channel may have been deleted or terminated (check https://www.youtube.com/channel/UC_CHAN_1 and unsubscribe if it no longer exists), or YouTube servers may be undergoing routine overnight maintenance (typically 8 PM to 7 AM EST). No videos were missed. Please try again later.'
    );
    expect(consoleErrorSpy).toHaveBeenCalledWith(
      expect.stringContaining('HTTP Error 404 fetching feed for channel UC_CHAN_1. Scan aborted.')
    );
    expect(global.setSettingValues).not.toHaveBeenCalled();
    expect(global.buildPredictionModel).not.toHaveBeenCalled();
    expect(mockLock.releaseLock).toHaveBeenCalled();
  });

  it('shows maintenance alert for multi-channel 404 failures and aborts fail-closed', () => {
    global.getAllSubscriptions.mockReturnValue(['UC_1', 'UC_2']);
    global.getSettingValue.mockImplementation((_sheet, label) => {
      if (label === 'Last Run Time') return '2026-01-15T12:00:00-05:00';
      if (label === 'Last Subscription Count') return 2;
      return '';
    });
    global.UrlFetchApp.fetchAll.mockReturnValue([
      makeErrorResponse(404),
      makeErrorResponse(404)
    ]);

    checkNewVideos();

    expect(alertMock).toHaveBeenCalledWith(
      'YouTube servers appear to be undergoing routine overnight maintenance (typically 8 PM to 7 AM EST). Details: 2 channels failed: UC_1 (HTTP 404), UC_2 (HTTP 404). No videos were missed. Please try checking again later.'
    );
    expect(global.setSettingValues).not.toHaveBeenCalled();
    expect(global.buildPredictionModel).not.toHaveBeenCalled();
  });

  it('aborts immediately without retries on non-retryable 403', () => {
    global.UrlFetchApp.fetchAll.mockReturnValueOnce([makeErrorResponse(403)]);

    checkNewVideos();

    expect(global.UrlFetchApp.fetchAll).toHaveBeenCalledTimes(1);
    expect(global.Utilities.sleep).not.toHaveBeenCalled();
    expect(alertMock).toHaveBeenCalledWith(
      'Unable to check for new videos right now (HTTP 403 for channel UC_CHAN_1). No videos were missed. Please try again later.'
    );
    expect(global.setSettingValues).not.toHaveBeenCalled();
    expect(global.buildPredictionModel).not.toHaveBeenCalled();
  });

  it('recovers from transient 503 on retry and writes the new video', () => {
    const entries = [{
      id: 'vid_new_1',
      title: 'Fresh Video',
      channel: 'Channel One',
      published: '2026-01-15T17:10:00Z'
    }];
    global.UrlFetchApp.fetchAll
      .mockReturnValueOnce([makeErrorResponse(503)])
      .mockReturnValueOnce([makeFeedResponse(entries)]);
    global.YouTube.Videos.list.mockReturnValueOnce({
      items: [{ id: 'vid_new_1', contentDetails: { duration: 'PT2M30S' } }]
    });

    checkNewVideos();

    expect(global.UrlFetchApp.fetchAll).toHaveBeenCalledTimes(2);
    expect(global.Utilities.sleep).toHaveBeenCalledWith(RSS_RETRY_BACKOFF_MS[0]);
    expect(writtenRows).toHaveLength(1);
    expect(writtenRows[0][2]).toBe('2.50');
    expect(writtenRows[0][5]).toBe('vid_new_1');
    expect(global.buildPredictionModel).toHaveBeenCalledTimes(1);
    expect(global.buildPredictionModel).toHaveBeenCalledWith(mockSs, global.getSettingsData.mock.results[0].value);
    expect(global.setSettingValues).toHaveBeenCalledWith(
      mockSettingsSheet,
      [
        ['Last Run Time', '2026-01-15T17:10:00.000Z'],
        ['Last Subscription Count', 1]
      ],
      global.getSettingsData.mock.results[0].value
    );
  });

  it('catches cache-lagged video in the 1-hour lookback window without rewinding Last Run Time', () => {
    const lastRunMs = Date.parse('2026-01-15T17:00:00Z');
    const laggedEntries = [
      {
        id: 'vid_lag_in',
        title: 'Delayed Upload',
        channel: 'Channel One',
        published: new Date(lastRunMs - RSS_LOOKBACK_MS + 1000).toISOString()
      },
      {
        id: 'vid_lag_out',
        title: 'Too Old Upload',
        channel: 'Channel One',
        published: new Date(lastRunMs - RSS_LOOKBACK_MS - 1000).toISOString()
      }
    ];
    global.UrlFetchApp.fetchAll.mockReturnValueOnce([makeFeedResponse(laggedEntries)]);

    checkNewVideos();

    expect(writtenRows).toHaveLength(1);
    expect(writtenRows[0][5]).toBe('vid_lag_in');
    expect(global.setSettingValues).toHaveBeenCalledWith(
      mockSettingsSheet,
      [['Last Subscription Count', 1]],
      global.getSettingsData.mock.results[0].value
    );
  });

  it('deduplicates overlap-window videos against recent History rows but ignores older matches', () => {
    mockHistorySheet = {
      getLastRow: jest.fn(() => 3),
      getRange: jest.fn(() => ({
        getValues: jest.fn(() => [
          [new Date('2026-01-15T16:30:00Z'), 'Channel One', 'Already Processed'],
          [new Date('2026-01-10T10:00:00Z'), 'Channel One', 'Recurring Title']
        ])
      }))
    };

    const entries = [
      {
        id: 'vid_old_dup',
        title: 'Already Processed',
        channel: 'Channel One',
        published: '2026-01-15T16:50:00Z'
      },
      {
        id: 'vid_recurring',
        title: 'Recurring Title',
        channel: 'Channel One',
        published: '2026-01-15T16:55:00Z'
      }
    ];
    global.UrlFetchApp.fetchAll.mockReturnValueOnce([makeFeedResponse(entries)]);

    checkNewVideos();

    expect(writtenRows).toHaveLength(1);
    expect(writtenRows[0][5]).toBe('vid_recurring');
    expect(global.setSettingValues).toHaveBeenCalledWith(
      mockSettingsSheet,
      [['Last Subscription Count', 1]],
      global.getSettingsData.mock.results[0].value
    );
  });

  it('skips buildPredictionModel and Videos.list when History dedup removes all overlap videos', () => {
    mockHistorySheet = {
      getLastRow: jest.fn(() => 2),
      getRange: jest.fn(() => ({
        getValues: jest.fn(() => [
          [new Date('2026-01-15T16:55:00Z'), 'Channel One', "'=Formula Title"]
        ])
      }))
    };

    const entries = [{
      id: 'vid_seen',
      title: '=Formula Title',
      channel: 'Channel One',
      published: '2026-01-15T16:50:00Z'
    }];
    global.UrlFetchApp.fetchAll.mockReturnValueOnce([makeFeedResponse(entries)]);

    checkNewVideos();

    expect(writtenRows).toBeNull();
    expect(global.YouTube.Videos.list).not.toHaveBeenCalled();
    expect(global.buildPredictionModel).not.toHaveBeenCalled();
    expect(global.setSettingValues).toHaveBeenCalledWith(
      mockSettingsSheet,
      [['Last Subscription Count', 1]],
      global.getSettingsData.mock.results[0].value
    );
  });

  it('breaks out of YouTube.Videos.list loop early on quotaExceeded and marks remaining N/A', () => {
    const entries = [];
    for (let i = 1; i <= 55; i++) {
      entries.push({
        id: `vid_${i}`,
        title: `Video ${i}`,
        channel: 'Channel One',
        published: new Date(Date.parse('2026-01-15T17:01:00Z') + i * 1000).toISOString()
      });
    }
    global.UrlFetchApp.fetchAll.mockReturnValueOnce([makeFeedResponse(entries)]);
    global.YouTube.Videos.list.mockImplementationOnce(() => {
      throw new Error('quotaExceeded: daily limit reached');
    });

    checkNewVideos();

    expect(global.YouTube.Videos.list).toHaveBeenCalledTimes(1);
    expect(writtenRows).toHaveLength(55);
    expect(writtenRows.every(r => r[2] === 'N/A')).toBe(true);
    expect(mockSs.toast).toHaveBeenCalledWith(
      expect.stringContaining('quota exceeded'),
      'Quota Exceeded',
      5
    );
  });

  it('does not call buildPredictionModel on invalid Last Run Time or guardrail cancellation', () => {
    global.getSettingValue.mockImplementation((_sheet, label) => {
      if (label === 'Last Run Time') return '2026-02-30T12:00:00';
      return '';
    });
    checkNewVideos();
    expect(global.buildPredictionModel).not.toHaveBeenCalled();
    expect(alertMock).toHaveBeenCalledWith(expect.stringContaining('Invalid date'));

    alertMock.mockClear();
    global.getSettingValue.mockImplementation((_sheet, label) => {
      if (label === 'Last Run Time') return '2026-01-15T12:00:00-05:00';
      if (label === 'Last Subscription Count') return 50;
      return '';
    });
    global.SpreadsheetApp.getUi.mockReturnValue({
      alert: jest.fn(() => 'NO'),
      ButtonSet: { YES_NO: 'YES_NO' },
      Button: { YES: 'YES', NO: 'NO' }
    });
    checkNewVideos();
    expect(global.buildPredictionModel).not.toHaveBeenCalled();
    expect(mockSs.toast).toHaveBeenCalledWith(
      'Run cancelled by user due to subscription count discrepancy.',
      'Cancelled'
    );
  });
});
