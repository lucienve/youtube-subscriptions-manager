const {
  getSettingsData,
  getSettingValue,
  setSettingValues,
  setSettingValue
} = require('../Library');

describe('Settings Parsing Functions', () => {
  let mockSheet;
  let setValueSpy;
  let setValuesCalls;

  beforeEach(() => {
    setValueSpy = jest.fn();
    setValuesCalls = [];
    mockSheet = {
      values: [],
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
          setValue: setValueSpy,
          setValues: jest.fn((rows) => {
            setValuesCalls.push({ row, col, numRows, numCols, rows });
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
  });

  it('getSettingsData reads columns A and B once and returns empty array for empty sheet', () => {
    expect(getSettingsData(mockSheet)).toEqual([]);
    expect(mockSheet.getRange).not.toHaveBeenCalled();

    mockSheet.values = [
      ['Last Run Time', '2026-06-10 12:00:00'],
      ['Playlist Name', 'Playlist ID']
    ];
    expect(getSettingsData(mockSheet)).toEqual(mockSheet.values);
    expect(mockSheet.getRange).toHaveBeenCalledWith(1, 1, 2, 2);
  });

  it('getSettingValue returns correct value if setting exists', () => {
    mockSheet.values = [
      ['Last Run Time', '2026-06-10 12:00:00'],
      ['Playlist Name', 'Playlist ID']
    ];
    expect(getSettingValue(mockSheet, 'Last Run Time')).toBe('2026-06-10 12:00:00');
    expect(getSettingValue(mockSheet, 'last run time')).toBe('2026-06-10 12:00:00');
    expect(getSettingValue(mockSheet, 'Nonexistent')).toBe('');
  });

  it('getSettingValue reuses cachedData without reading the sheet', () => {
    const cachedData = [
      ['Last Run Time', '2026-06-10 12:00:00'],
      ['Last Subscription Count', 42]
    ];
    expect(getSettingValue(mockSheet, 'Last Subscription Count', cachedData)).toBe(42);
    expect(mockSheet.getLastRow).not.toHaveBeenCalled();
    expect(mockSheet.getRange).not.toHaveBeenCalled();
  });

  it('setSettingValue updates existing value via setValues', () => {
    mockSheet.values = [
      ['Last Run Time', '2026-06-10 12:00:00'],
      ['Playlist Name', 'Playlist ID']
    ];
    setSettingValue(mockSheet, 'Last Run Time', '2026-06-10 13:00:00');
    expect(getSettingValue(mockSheet, 'Last Run Time')).toBe('2026-06-10 13:00:00');
    expect(setValueSpy).not.toHaveBeenCalled();
    expect(setValuesCalls).toHaveLength(1);
    expect(setValuesCalls[0]).toEqual({
      row: 1,
      col: 2,
      numRows: 1,
      numCols: 1,
      rows: [['2026-06-10 13:00:00']]
    });
  });

  it('setSettingValue inserts new setting row before playlist headers in one setValues call', () => {
    mockSheet.values = [
      ['Last Run Time', '2026-06-10 12:00:00'],
      ['Playlist Name', 'Playlist ID'],
      ['My Favorites', 'PL123']
    ];

    setSettingValue(mockSheet, 'Last Subscription Count', 290);

    expect(mockSheet.values).toEqual([
      ['Last Run Time', '2026-06-10 12:00:00'],
      ['Last Subscription Count', 290],
      ['Playlist Name', 'Playlist ID'],
      ['My Favorites', 'PL123']
    ]);
    expect(setValueSpy).not.toHaveBeenCalled();
    expect(mockSheet.insertRowsBefore).toHaveBeenCalledWith(2, 1);
    expect(setValuesCalls).toEqual([
      {
        row: 2,
        col: 1,
        numRows: 1,
        numCols: 2,
        rows: [['Last Subscription Count', 290]]
      }
    ]);
  });

  it('setSettingValue appends to end in one setValues call if playlist headers do not exist', () => {
    mockSheet.values = [
      ['Last Run Time', '2026-06-10 12:00:00']
    ];
    setSettingValue(mockSheet, 'Last Subscription Count', 290);
    expect(mockSheet.values).toEqual([
      ['Last Run Time', '2026-06-10 12:00:00'],
      ['Last Subscription Count', 290]
    ]);
    expect(setValueSpy).not.toHaveBeenCalled();
    expect(setValuesCalls).toEqual([
      {
        row: 2,
        col: 1,
        numRows: 1,
        numCols: 2,
        rows: [['Last Subscription Count', 290]]
      }
    ]);
  });

  it('setSettingValues batches multiple new rows and keeps cachedData in sync', () => {
    mockSheet.values = [
      ['Last Run Time', '2026-06-10 12:00:00'],
      ['Playlist Name', 'Playlist ID']
    ];
    const cachedData = getSettingsData(mockSheet);
    mockSheet.getLastRow.mockClear();

    const updates = [
      ['Weight: Channel', 1.5],
      ['Weight: Keyword', 2.0],
      ['Weight: Duration', 0.5]
    ];
    setSettingValues(mockSheet, updates, cachedData);

    expect(mockSheet.getLastRow).not.toHaveBeenCalled();
    expect(mockSheet.insertRowsBefore).toHaveBeenCalledTimes(1);
    expect(mockSheet.insertRowsBefore).toHaveBeenCalledWith(2, 3);
    expect(setValuesCalls).toHaveLength(1);
    expect(setValuesCalls[0].rows).toEqual(updates);
    expect(cachedData).toEqual(mockSheet.values);
  });

  it('setSettingValues coalesces out-of-order contiguous updates and writes before inserts', () => {
    mockSheet.values = [
      ['Setting A', 1],
      ['Setting B', 2],
      ['Playlist Name', 'Playlist ID']
    ];
    const cachedData = getSettingsData(mockSheet);

    setSettingValues(mockSheet, [
      ['Setting B', 20],
      ['Setting C', 30],
      ['Setting A', 10]
    ], cachedData);

    expect(setValuesCalls).toHaveLength(2);
    expect(setValuesCalls[0]).toEqual({
      row: 1,
      col: 2,
      numRows: 2,
      numCols: 1,
      rows: [[10], [20]]
    });
    expect(setValuesCalls[1]).toEqual({
      row: 3,
      col: 1,
      numRows: 1,
      numCols: 2,
      rows: [['Setting C', 30]]
    });
    expect(mockSheet.values).toEqual([
      ['Setting A', 10],
      ['Setting B', 20],
      ['Setting C', 30],
      ['Playlist Name', 'Playlist ID']
    ]);
    expect(cachedData).toEqual(mockSheet.values);
  });

  it('setSettingValues deduplicates labels (last wins) and ignores blank labels', () => {
    mockSheet.values = [
      ['Setting A', 1],
      ['Playlist Name', 'Playlist ID']
    ];

    setSettingValues(mockSheet, [
      ['   ', 'ignored'],
      ['', 'ignored'],
      ['Setting A', 10],
      ['setting a', 99],
      ['New Key', 'first'],
      ['new key', 'second']
    ]);

    expect(mockSheet.values).toEqual([
      ['Setting A', 99],
      ['new key', 'second'],
      ['Playlist Name', 'Playlist ID']
    ]);
  });

  it('setSettingValues updates the first matching row when duplicate labels exist in Settings', () => {
    mockSheet.values = [
      ['Last Run Time', 'old-first'],
      ['Last Run Time', 'old-second'],
      ['Playlist Name', 'Playlist ID']
    ];

    setSettingValues(mockSheet, [['Last Run Time', 'new-value']]);

    expect(mockSheet.values).toEqual([
      ['Last Run Time', 'new-value'],
      ['Last Run Time', 'old-second'],
      ['Playlist Name', 'Playlist ID']
    ]);
  });
});
