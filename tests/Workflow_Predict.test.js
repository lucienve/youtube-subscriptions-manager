const { SHEET_SETTINGS, SHEET_HISTORY } = require('../Main');
global.SHEET_SETTINGS = SHEET_SETTINGS;
global.SHEET_HISTORY = SHEET_HISTORY;

const { getSettingsData, getSettingValue, setSettingValues } = require('../Library');
global.getSettingsData = getSettingsData;
global.getSettingValue = getSettingValue;
global.setSettingValues = setSettingValues;

const { getKeywords, getDurationBucket, predictPlaylist, buildPredictionModel } = require('../Workflow_Predict');

describe('getKeywords', () => {
  it('removes stopwords and special characters', () => {
    const keywords = getKeywords('How to build a New Video App!');
    expect(keywords).toContain('build');
    expect(keywords).toContain('app');
    expect(keywords).not.toContain('how');
    expect(keywords).not.toContain('to');
    expect(keywords).not.toContain('new');
  });

  it('deduplicates repeated words in a title', () => {
    expect(getKeywords('Review: Best Tech Review')).toEqual(['review', 'best', 'tech']);
  });

  it('returns empty array for empty or nullish titles', () => {
    expect(getKeywords('')).toEqual([]);
    expect(getKeywords(null)).toEqual([]);
    expect(getKeywords(undefined)).toEqual([]);
  });

  it('preserves Unicode letters, combining marks, and digits', () => {
    expect(getKeywords('Café Pokémon 2026')).toEqual(['café', 'pokémon', '2026']);
    expect(getKeywords('cafe\u0301')).toEqual(['café']);
    expect(getKeywords('日本語 テスト')).toEqual(['日本語', 'テスト']);
    expect(getKeywords('한국어 영상테스트')).toEqual(['한국어', '영상테스트']);
    expect(getKeywords('Привет мирный')).toEqual(['привет', 'мирный']);
    expect(getKeywords('مرحبا بالعالم')).toEqual(['مرحبا', 'بالعالم']);
  });
});

describe('getDurationBucket', () => {
  it('buckets decimal format with 3m short and 10m medium boundaries', () => {
    expect(getDurationBucket(0)).toBe('short');
    expect(getDurationBucket('0')).toBe('short');
    expect(getDurationBucket(0.5)).toBe('short');
    expect(getDurationBucket(3.0)).toBe('short');
    expect(getDurationBucket(3.01)).toBe('medium');
    expect(getDurationBucket(10.0)).toBe('medium');
    expect(getDurationBucket(10.01)).toBe('long');
    expect(getDurationBucket(10.2)).toBe('long');
  });

  it('buckets colon format strictly', () => {
    expect(getDurationBucket('0:00')).toBe('short');
    expect(getDurationBucket('0:30')).toBe('short');
    expect(getDurationBucket('3:00')).toBe('short');
    expect(getDurationBucket('3:30')).toBe('medium');
    expect(getDurationBucket('10:00')).toBe('medium');
    expect(getDurationBucket('10:01')).toBe('long');
    expect(getDurationBucket('1:05:00')).toBe('long');
  });

  it('handles LIVE/UPCOMING', () => {
    expect(getDurationBucket('LIVE/UPCOMING')).toBe('long');
  });

  it('returns null for unknown, malformed, or invalid values', () => {
    expect(getDurationBucket('N/A')).toBeNull();
    expect(getDurationBucket('n/a')).toBeNull();
    expect(getDurationBucket('')).toBeNull();
    expect(getDurationBucket('   ')).toBeNull();
    expect(getDurationBucket(null)).toBeNull();
    expect(getDurationBucket(undefined)).toBeNull();
    expect(getDurationBucket(-1)).toBeNull();
    expect(getDurationBucket(Infinity)).toBeNull();
    expect(getDurationBucket(true)).toBeNull();
    expect(getDurationBucket(false)).toBeNull();
    expect(getDurationBucket('5.5abc')).toBeNull();
    expect(getDurationBucket('1:Infinity')).toBeNull();
    expect(getDurationBucket('1:2:3:4')).toBeNull();
    expect(getDurationBucket('5: 30')).toBeNull();
    expect(getDurationBucket('+5:30')).toBeNull();
  });

  it('handles Google Sheets Date-coerced legacy durations and rejects invalid Dates', () => {
    expect(getDurationBucket(new Date(1899, 11, 30, 0, 45, 0))).toBe('short');
    expect(getDurationBucket(new Date(1899, 11, 30, 3, 30, 0))).toBe('medium');
    expect(getDurationBucket(new Date(1899, 11, 30, 12, 15, 0))).toBe('long');
    expect(getDurationBucket(new Date(1899, 11, 31, 1, 10, 0))).toBe('long');
    expect(getDurationBucket(new Date(1899, 11, 30, 0, 4, 30))).toBe('medium');
    expect(getDurationBucket(new Date(1899, 11, 30, 1, 5, 30))).toBe('long');
    expect(getDurationBucket(new Date('invalid'))).toBeNull();
    expect(getDurationBucket(new Date(1899, 11, 29, 23, 0, 0))).toBeNull();
    expect(getDurationBucket(new Date(2026, 5, 10, 12, 0, 0))).toBeNull();
  });
});

describe('predictPlaylist', () => {
  it('returns empty string if video or model is missing', () => {
    expect(predictPlaylist({}, null)).toBe('');
    expect(predictPlaylist(null, {})).toBe('');
    expect(predictPlaylist(undefined, {})).toBe('');
  });

  it('does not coerce null or undefined video.channel to literal string keys', () => {
    const model = {
      channelStats: {
        'null': { 'Playlist A': 10 },
        'undefined': { 'Playlist B': 10 }
      },
      channelDurationStats: {},
      channelWordStats: {},
      playlists: new Set(['Playlist A', 'Playlist B'])
    };

    expect(predictPlaylist({ channel: null, title: 'test', duration: 5.0 }, model)).toBe('');
    expect(predictPlaylist({ channel: undefined, title: 'test', duration: 5.0 }, model)).toBe('');
  });

  it('allows recurring keyword matches to override channel default playlist', () => {
    const model = {
      channelStats: {
        'Channel One': {
          'Playlist A': 27,
          'Playlist B': 3
        }
      },
      channelDurationStats: {
        'Channel One': {}
      },
      channelWordStats: {
        'Channel One': {
          'foobar': {
            'Playlist B': 3
          }
        }
      },
      playlists: new Set(['Playlist A', 'Playlist B'])
    };

    const video = {
      channel: 'Channel One',
      title: 'Something with foobar keyword',
      duration: 5.0
    };

    // Playlist A: 0.9 * 1.5 = 1.35; Playlist B: 0.1 * 1.5 + (3 / 4) * 2.0 = 1.65 (share 0.55, margin 0.10)
    expect(predictPlaylist(video, model)).toBe('Playlist B');
  });

  it('does not let a single outlier keyword override strong channel history', () => {
    const model = {
      channelStats: {
        'Channel One': {
          'Playlist A': 49,
          'Playlist B': 1
        }
      },
      channelDurationStats: {},
      channelWordStats: {
        'Channel One': {
          'outlier': { 'Playlist B': 1 },
          'rare': { 'Playlist B': 1 },
          'unique': { 'Playlist B': 1 }
        }
      },
      playlists: new Set(['Playlist A', 'Playlist B'])
    };

    expect(predictPlaylist({
      channel: 'Channel One',
      title: 'One outlier video',
      duration: 5.0
    }, model)).toBe('Playlist A');

    expect(predictPlaylist({
      channel: 'Channel One',
      title: 'outlier rare unique combination',
      duration: 5.0
    }, model)).toBe('Playlist A');
  });

  it('does not double-count duplicate words in the scored title', () => {
    const model = {
      channelStats: {
        'Channel One': {
          'Playlist A': 9,
          'Playlist B': 1
        }
      },
      channelDurationStats: {},
      channelWordStats: {
        'Channel One': {
          'review': { 'Playlist B': 2 }
        }
      },
      playlists: new Set(['Playlist A', 'Playlist B'])
    };

    // Deduplicated 'review': A = 1.35, B = 0.15 + (2/3) * 2.0 = 1.4833 (margin 0.047 < 0.10)
    expect(predictPlaylist({
      channel: 'Channel One',
      title: 'Review: Best Tech Review',
      duration: 5.0
    }, model)).toBe('');
  });

  it('respects weights defined in model.weights', () => {
    const model = {
      channelStats: {
        'Channel One': {
          'Playlist A': 27,
          'Playlist B': 3
        }
      },
      channelDurationStats: {
        'Channel One': {}
      },
      channelWordStats: {
        'Channel One': {
          'foobar': {
            'Playlist B': 3
          }
        }
      },
      playlists: new Set(['Playlist A', 'Playlist B']),
      weights: {
        channel: 3.0,
        keyword: 0.5,
        duration: 1.0
      }
    };

    const video = {
      channel: 'Channel One',
      title: 'Something with foobar keyword',
      duration: 5.0
    };

    expect(predictPlaylist(video, model)).toBe('Playlist A');
  });

  it('uses weight-independent confidence for scaled-down weights', () => {
    const model = {
      channelStats: {
        'Channel One': {
          'Playlist A': 27,
          'Playlist B': 3
        }
      },
      channelDurationStats: {},
      channelWordStats: {
        'Channel One': {
          'foobar': { 'Playlist B': 3 }
        }
      },
      playlists: new Set(['Playlist A', 'Playlist B']),
      weights: {
        channel: 0.3,
        keyword: 0.4,
        duration: 0.1
      }
    };

    // Total score is 0.60 (< 0.8), yet share is 0.55 and margin is 0.10
    expect(predictPlaylist({
      channel: 'Channel One',
      title: 'Something with foobar',
      duration: 5.0
    }, model)).toBe('Playlist B');
  });

  it('returns empty string for near-ties, exact ties, low share, _DISCARD_, and zero weights', () => {
    const nearTieModel = {
      channelStats: {
        'Channel One': { 'Playlist A': 50, 'Playlist B': 50 }
      },
      channelDurationStats: {},
      channelWordStats: {
        'Channel One': {
          'alpha': { 'Playlist A': 51, 'Playlist B': 49 },
          'beta': { 'Playlist A': 51, 'Playlist B': 49 },
          'gamma': { 'Playlist A': 51, 'Playlist B': 49 },
          'delta': { 'Playlist A': 51, 'Playlist B': 49 }
        }
      },
      playlists: new Set(['Playlist A', 'Playlist B'])
    };
    expect(predictPlaylist({
      channel: 'Channel One',
      title: 'alpha beta gamma delta',
      duration: 5.0
    }, nearTieModel)).toBe('');

    const exactTieModel = {
      channelStats: {
        'Channel One': { 'Playlist A': 5, 'Playlist B': 5 }
      },
      channelDurationStats: {},
      channelWordStats: {},
      playlists: new Set(['Playlist A', 'Playlist B'])
    };
    expect(predictPlaylist({
      channel: 'Channel One',
      title: 'neutral title',
      duration: 5.0
    }, exactTieModel)).toBe('');

    const lowShareModel = {
      channelStats: {
        'Channel One': { 'Playlist A': 45, 'Playlist B': 30, 'Playlist C': 25 }
      },
      channelDurationStats: {},
      channelWordStats: {},
      playlists: new Set(['Playlist A', 'Playlist B', 'Playlist C'])
    };
    expect(predictPlaylist({
      channel: 'Channel One',
      title: 'three way split',
      duration: 5.0
    }, lowShareModel)).toBe('');

    const discardModel = {
      channelStats: {
        'Channel One': { '_DISCARD_': 9, 'Playlist A': 1 }
      },
      channelDurationStats: {},
      channelWordStats: {},
      playlists: new Set(['_DISCARD_', 'Playlist A'])
    };
    expect(predictPlaylist({
      channel: 'Channel One',
      title: 'skip this',
      duration: 5.0
    }, discardModel)).toBe('');

    const zeroWeightModel = {
      channelStats: {
        'Channel One': { 'Playlist A': 10 }
      },
      channelDurationStats: {},
      channelWordStats: {},
      playlists: new Set(['Playlist A']),
      weights: { channel: 0, keyword: 0, duration: 0 }
    };
    expect(predictPlaylist({
      channel: 'Channel One',
      title: 'zero weights',
      duration: 5.0
    }, zeroWeightModel)).toBe('');
  });

  it('skips duration scoring for N/A and ignores prototype property names', () => {
    const model = {
      channelStats: {
        'Channel One': { 'Playlist A': 9, 'Playlist B': 1 }
      },
      channelDurationStats: {
        'Channel One': {
          medium: { 'Playlist B': 10 }
        }
      },
      channelWordStats: {
        'Channel One': {}
      },
      playlists: new Set(['Playlist A', 'Playlist B'])
    };

    expect(predictPlaylist({
      channel: 'Channel One',
      title: 'constructor toString valueOf',
      duration: 'N/A'
    }, model)).toBe('Playlist A');
  });
});

describe('buildPredictionModel', () => {
  let mockSs;
  let mockHistorySheet;
  let mockSettingsSheet;

  beforeEach(() => {
    mockHistorySheet = {
      getLastRow: jest.fn(() => 4),
      getRange: jest.fn((_row, _col, _numRows, _numCols) => ({
        getValues: jest.fn(() => [
          ['Channel One', 'foobar video', 5.0, 'Playlist B'],
          ['Channel One', 'regular video', 3.0, 'Playlist A'],
          ['Channel One', 'regular video 2', 4.0, 'Playlist A']
        ])
      }))
    };

    mockSettingsSheet = {
      values: [
        ['Last Run Time', '2026-06-10 12:00:00'],
        ['Playlist Name', 'Playlist ID']
      ],
      getLastRow: jest.fn(function () {
        return this.values.length;
      }),
      getRange: jest.fn(function (row, col, numRows, numCols) {
        const sheet = this;
        return {
          getValue: jest.fn(() => {
            if (row <= sheet.values.length && col <= 2) {
              return sheet.values[row - 1][col - 1];
            }
            return '';
          }),
          setValue: jest.fn((val) => {
            if (row <= sheet.values.length && col <= 2) {
              sheet.values[row - 1][col - 1] = val;
            } else if (row === sheet.values.length + 1 && col <= 2) {
              while (sheet.values.length < row) {
                sheet.values.push(['', '']);
              }
              sheet.values[row - 1][col - 1] = val;
            }
          }),
          setValues: jest.fn((rows) => {
            for (let r = 0; r < rows.length; r++) {
              const targetRowIdx = row - 1 + r;
              while (sheet.values.length <= targetRowIdx) {
                sheet.values.push(['', '']);
              }
              for (let c = 0; c < rows[r].length; c++) {
                sheet.values[targetRowIdx][col - 1 + c] = rows[r][c];
              }
            }
          }),
          getValues: jest.fn(() => {
            return sheet.values.slice(row - 1, row - 1 + numRows).map(r => r.slice(col - 1, col - 1 + numCols));
          })
        };
      }),
      insertRowBefore: jest.fn(function (rowIdx) {
        this.values.splice(rowIdx - 1, 0, ['', '']);
      }),
      insertRowsBefore: jest.fn(function (rowIdx, howMany) {
        const blanks = Array.from({ length: howMany }, () => ['', '']);
        this.values.splice(rowIdx - 1, 0, ...blanks);
      })
    };

    mockSs = {
      getSheetByName: jest.fn((name) => {
        if (name === 'History') return mockHistorySheet;
        if (name === 'Settings') return mockSettingsSheet;
        return null;
      })
    };
  });

  it('returns null if spreadsheet is missing', () => {
    expect(buildPredictionModel(null)).toBeNull();
  });

  it('populates default weights and writes them back in one batch if missing', () => {
    const model = buildPredictionModel(mockSs);
    expect(model.weights).toEqual({
      channel: 1.5,
      keyword: 2.0,
      duration: 0.5
    });
    expect(mockSettingsSheet.getLastRow).toHaveBeenCalledTimes(1);
    expect(mockSettingsSheet.insertRowsBefore).toHaveBeenCalledTimes(1);
    expect(mockSettingsSheet.insertRowsBefore).toHaveBeenCalledWith(2, 3);

    const channelWeightVal = getSettingValue(mockSettingsSheet, 'Weight: Channel');
    const keywordWeightVal = getSettingValue(mockSettingsSheet, 'Weight: Keyword');
    const durationWeightVal = getSettingValue(mockSettingsSheet, 'Weight: Duration');

    expect(channelWeightVal).toBe(1.5);
    expect(keywordWeightVal).toBe(2.0);
    expect(durationWeightVal).toBe(0.5);
  });

  it('reads existing weights in a single Settings scan and preserves weight 0', () => {
    mockSettingsSheet.values = [
      ['Weight: Channel', '3.5'],
      ['Weight: Keyword', 0],
      ['Weight: Duration', '0.8'],
      ['Playlist Name', 'Playlist ID']
    ];

    const model = buildPredictionModel(mockSs);
    expect(model.weights).toEqual({
      channel: 3.5,
      keyword: 0,
      duration: 0.8
    });
    expect(mockSettingsSheet.getLastRow).toHaveBeenCalledTimes(1);
    expect(mockSettingsSheet.insertRowsBefore).not.toHaveBeenCalled();
  });

  it('falls back to defaults on invalid, negative, or Infinity weights without overwriting cells', () => {
    mockSettingsSheet.values = [
      ['Weight: Channel', '2.5abc'],
      ['Weight: Keyword', '-1'],
      ['Weight: Duration', 'Infinity'],
      ['Playlist Name', 'Playlist ID']
    ];

    const model = buildPredictionModel(mockSs);
    expect(model.weights).toEqual({
      channel: 1.5,
      keyword: 2.0,
      duration: 0.5
    });
    expect(mockSettingsSheet.values[0][1]).toBe('2.5abc');
    expect(mockSettingsSheet.values[1][1]).toBe('-1');
    expect(mockSettingsSheet.values[2][1]).toBe('Infinity');
  });

  it('writes back default weights when existing cells are whitespace-only', () => {
    mockSettingsSheet.values = [
      ['Weight: Channel', '   '],
      ['Weight: Keyword', '1.0'],
      ['Weight: Duration', ''],
      ['Playlist Name', 'Playlist ID']
    ];

    const model = buildPredictionModel(mockSs);
    expect(model.weights).toEqual({
      channel: 1.5,
      keyword: 1.0,
      duration: 0.5
    });
    expect(mockSettingsSheet.values[0][1]).toBe(1.5);
    expect(mockSettingsSheet.values[2][1]).toBe(0.5);
  });

  it('deduplicates repeated words, skips N/A durations, and ignores nullish titles and blank rows', () => {
    mockHistorySheet.getLastRow.mockReturnValue(6);
    mockHistorySheet.getRange.mockReturnValue({
      getValues: jest.fn(() => [
        ['Channel One', 'Review: Best Tech Review', 'N/A', 'Playlist A'],
        ['Channel One', null, 2.5, 'Playlist A'],
        ['Channel One', undefined, 5.0, 'Playlist B'],
        ['   ', 'Ignored empty channel', 5.0, 'Playlist A'],
        ['Channel One', 'Ignored empty playlist', 5.0, '']
      ])
    });

    const model = buildPredictionModel(mockSs);
    expect(model.channelStats['Channel One']).toEqual({
      'Playlist A': 2,
      'Playlist B': 1
    });
    expect(model.channelWordStats['Channel One']['review']).toEqual({ 'Playlist A': 1 });
    expect(model.channelWordStats['Channel One']['null']).toBeUndefined();
    expect(model.channelWordStats['Channel One']['undefined']).toBeUndefined();
    expect(model.channelDurationStats['Channel One']).toEqual({
      short: { 'Playlist A': 1 },
      medium: { 'Playlist B': 1 }
    });
  });
});
