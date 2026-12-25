// Version: 1.4
// Purpose: Contains the "AI" logic for analyzing history and making predictions.

const PREDICT_STOP_WORDS = new Set([
  'the', 'a', 'an', 'and', 'or', 'in', 'on', 'at', 'to', 'for', 'of', 'with',
  'is', 'my', 'new', 'video', 'how', 'why'
]);
const PREDICT_DEFAULT_WEIGHTS = {
  channel: 1.5,
  keyword: 2.0,
  duration: 0.5
};
const PREDICT_MIN_KEYWORD_SUPPORT = 2;
const PREDICT_KEYWORD_SMOOTHING = 1;
const PREDICT_MIN_CONFIDENCE_SHARE = 0.5;
const PREDICT_MIN_CONFIDENCE_MARGIN = 0.1;
const PREDICT_CONFIDENCE_EPSILON = 1e-9;
const PREDICT_DURATION_SHORT_MAX_MINS = 3.0;
const PREDICT_DURATION_MEDIUM_MAX_MINS = 10.0;
const PREDICT_SHEETS_EPOCH_UTC_MS = Date.UTC(1899, 11, 30);
const PREDICT_MS_PER_DAY = 86400000;
const PREDICT_MAX_DURATION_DAYS = 365;

/**
 * Parses a weight setting value from the 'Settings' sheet.
 * Distinguishes missing/blank values from invalid or non-finite values so
 * invalid user entries fall back to defaults without overwriting the cell.
 *
 * @param {any} rawValue - Raw cell value from the 'Settings' sheet.
 * @param {number} defaultValue - Fallback weight when missing or invalid.
 * @return {{isMissing: boolean, value: number}} Parsed weight descriptor.
 */
function parseWeightSetting(rawValue, defaultValue) {
  if (rawValue === null || rawValue === undefined || rawValue === '') {
    return { isMissing: true, value: defaultValue };
  }
  if (typeof rawValue === 'string' && rawValue.trim() === '') {
    return { isMissing: true, value: defaultValue };
  }
  if (typeof rawValue === 'number') {
    return {
      isMissing: false,
      value: (Number.isFinite(rawValue) && rawValue >= 0) ? rawValue : defaultValue
    };
  }
  if (typeof rawValue === 'string') {
    const parsed = Number(rawValue.trim());
    return {
      isMissing: false,
      value: (Number.isFinite(parsed) && parsed >= 0) ? parsed : defaultValue
    };
  }
  return { isMissing: false, value: defaultValue };
}

/**
 * Scans the 'History' tab to build a statistical model of user preferences.
 * Calculates frequency of playlist choices based on Channel, Duration, and Title keywords.
 *
 * @param {Spreadsheet} ss - The active Google Spreadsheet object.
 * @param {Array<Array<any>>} [settingsData] - Optional pre-fetched Columns A & B data from 'Settings'.
 * @return {Object|null} model - A complex object containing frequency maps for channels, words, and durations.
 */
function buildPredictionModel(ss, settingsData) {
  if (!ss) return null;

  const historySheetName = (typeof SHEET_HISTORY !== 'undefined') ? SHEET_HISTORY : 'History';
  const settingsSheetName = (typeof SHEET_SETTINGS !== 'undefined') ? SHEET_SETTINGS : 'Settings';

  const sheet = ss.getSheetByName(historySheetName);
  if (!sheet) return null;

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return null; // No history

  // Fetch weights from the 'Settings' sheet if it exists
  const settingsSheet = ss.getSheetByName(settingsSheetName);
  let channelWeight = PREDICT_DEFAULT_WEIGHTS.channel;
  let keywordWeight = PREDICT_DEFAULT_WEIGHTS.keyword;
  let durationWeight = PREDICT_DEFAULT_WEIGHTS.duration;

  if (settingsSheet) {
    const resolvedSettingsData = Array.isArray(settingsData)
      ? settingsData
      : getSettingsData(settingsSheet);
    const cWeightParsed = parseWeightSetting(
      getSettingValue(settingsSheet, 'Weight: Channel', resolvedSettingsData),
      channelWeight
    );
    const kWeightParsed = parseWeightSetting(
      getSettingValue(settingsSheet, 'Weight: Keyword', resolvedSettingsData),
      keywordWeight
    );
    const dWeightParsed = parseWeightSetting(
      getSettingValue(settingsSheet, 'Weight: Duration', resolvedSettingsData),
      durationWeight
    );
    const missingWeights = [];

    if (cWeightParsed.isMissing) {
      missingWeights.push(['Weight: Channel', channelWeight]);
    } else {
      channelWeight = cWeightParsed.value;
    }

    if (kWeightParsed.isMissing) {
      missingWeights.push(['Weight: Keyword', keywordWeight]);
    } else {
      keywordWeight = kWeightParsed.value;
    }

    if (dWeightParsed.isMissing) {
      missingWeights.push(['Weight: Duration', durationWeight]);
    } else {
      durationWeight = dWeightParsed.value;
    }

    if (missingWeights.length > 0) {
      setSettingValues(settingsSheet, missingWeights, resolvedSettingsData);
    }
  }

  // Data: [Date, Channel, Title, Duration, Playlist]
  const data = sheet.getRange(2, 2, lastRow - 1, 4).getValues();

  const model = {
    // Security: Use Object.create(null) to prevent prototype pollution from user input keys
    channelStats: Object.create(null),
    channelWordStats: Object.create(null),
    channelDurationStats: Object.create(null),
    playlists: new Set(),
    weights: {
      channel: channelWeight,
      keyword: keywordWeight,
      duration: durationWeight
    }
  };

  data.forEach(([channelRaw, titleRaw, duration, playlistRaw]) => {
    if (channelRaw === null || channelRaw === undefined || String(channelRaw).trim() === '') {
      return;
    }
    if (playlistRaw === null || playlistRaw === undefined) {
      return;
    }

    const channel = String(channelRaw);
    const title = (titleRaw === null || titleRaw === undefined) ? '' : String(titleRaw);
    const playlist = String(playlistRaw).trim();

    if (!playlist || playlist === 'undefined') return;
    model.playlists.add(playlist);

    // 1. Channel Stats
    if (!model.channelStats[channel]) model.channelStats[channel] = Object.create(null);
    if (!model.channelStats[channel][playlist]) model.channelStats[channel][playlist] = 0;
    model.channelStats[channel][playlist]++;

    // 2. Channel Duration Stats (skip unknown/invalid durations)
    const bucket = getDurationBucket(duration);
    if (bucket) {
      if (!model.channelDurationStats[channel]) model.channelDurationStats[channel] = Object.create(null);
      if (!model.channelDurationStats[channel][bucket]) model.channelDurationStats[channel][bucket] = Object.create(null);
      if (!model.channelDurationStats[channel][bucket][playlist]) model.channelDurationStats[channel][bucket][playlist] = 0;
      model.channelDurationStats[channel][bucket][playlist]++;
    }

    // 3. Channel Word Stats (deduplicated per title)
    const words = getKeywords(title);
    words.forEach(w => {
      const wStr = String(w);
      if (!model.channelWordStats[channel]) model.channelWordStats[channel] = Object.create(null);
      if (!model.channelWordStats[channel][wStr]) model.channelWordStats[channel][wStr] = Object.create(null);
      if (!model.channelWordStats[channel][wStr][playlist]) model.channelWordStats[channel][wStr][playlist] = 0;
      model.channelWordStats[channel][wStr][playlist]++;
    });
  });

  return model;
}

/**
 * Predicts the most likely playlist for a specific video using weighted scores.
 * Weights: Channel (Medium), Title (High), Duration (Low).
 * Uses minimum keyword support with Bayesian smoothing and a weight-independent
 * share/margin confidence check. Returns empty string if confidence is low or
 * if '_DISCARD_' is the winner.
 *
 * @param {Object} video - Object containing {channel, title, duration}.
 * @param {Object} model - The prediction model returned by buildPredictionModel.
 * @return {string} - The name of the suggested playlist, or empty string.
 */
function predictPlaylist(video, model) {
  if (!video || !model) return '';

  const scores = Object.create(null);
  if (model.playlists) {
    model.playlists.forEach(p => {
      scores[p] = 0;
    });
  }

  const rawWeights = model.weights || {};
  const channelWeight = (typeof rawWeights.channel === 'number' && Number.isFinite(rawWeights.channel) && rawWeights.channel >= 0)
    ? rawWeights.channel
    : PREDICT_DEFAULT_WEIGHTS.channel;
  const keywordWeight = (typeof rawWeights.keyword === 'number' && Number.isFinite(rawWeights.keyword) && rawWeights.keyword >= 0)
    ? rawWeights.keyword
    : PREDICT_DEFAULT_WEIGHTS.keyword;
  const durationWeight = (typeof rawWeights.duration === 'number' && Number.isFinite(rawWeights.duration) && rawWeights.duration >= 0)
    ? rawWeights.duration
    : PREDICT_DEFAULT_WEIGHTS.duration;

  const hasOwn = Object.prototype.hasOwnProperty;
  const channelKey = (video.channel === null || video.channel === undefined)
    ? null
    : String(video.channel);

  // 1. Channel Score
  const cStats = (channelKey !== null && model.channelStats && hasOwn.call(model.channelStats, channelKey))
    ? model.channelStats[channelKey]
    : null;
  if (channelWeight > 0 && cStats) {
    const total = Object.values(cStats).reduce((a, b) => a + b, 0);
    if (total > 0) {
      for (const pl in cStats) {
        if (hasOwn.call(cStats, pl)) {
          scores[pl] = (scores[pl] || 0) + (cStats[pl] / total) * channelWeight;
        }
      }
    }
  }

  // 2. Duration Score
  const bucket = (durationWeight > 0) ? getDurationBucket(video.duration) : null;
  const channelDurations = (channelKey !== null && bucket && model.channelDurationStats && hasOwn.call(model.channelDurationStats, channelKey))
    ? model.channelDurationStats[channelKey]
    : null;
  const dStats = (channelDurations && hasOwn.call(channelDurations, bucket))
    ? channelDurations[bucket]
    : null;
  if (dStats) {
    const total = Object.values(dStats).reduce((a, b) => a + b, 0);
    if (total > 0) {
      for (const pl in dStats) {
        if (hasOwn.call(dStats, pl)) {
          scores[pl] = (scores[pl] || 0) + (dStats[pl] / total) * durationWeight;
        }
      }
    }
  }

  // 3. Title Keyword Score (per unique word, with support floor and smoothing)
  const channelWords = (channelKey !== null && keywordWeight > 0 && model.channelWordStats && hasOwn.call(model.channelWordStats, channelKey))
    ? model.channelWordStats[channelKey]
    : null;
  if (channelWords) {
    const words = getKeywords(video.title);
    words.forEach(w => {
      const wStats = hasOwn.call(channelWords, w) ? channelWords[w] : null;
      if (!wStats) return;
      const total = Object.values(wStats).reduce((a, b) => a + b, 0);
      if (total < PREDICT_MIN_KEYWORD_SUPPORT) return;
      const denom = total + PREDICT_KEYWORD_SMOOTHING;
      for (const pl in wStats) {
        if (hasOwn.call(wStats, pl)) {
          scores[pl] = (scores[pl] || 0) + (wStats[pl] / denom) * keywordWeight;
        }
      }
    });
  }

  // Find Winner and Runner-Up for weight-independent confidence check
  let bestPlaylist = '';
  let highestScore = 0;
  let secondHighestScore = 0;
  let totalScore = 0;

  for (const pl in scores) {
    if (!hasOwn.call(scores, pl)) continue;
    const score = scores[pl];
    if (score <= 0) continue;
    totalScore += score;
    if (score > highestScore) {
      secondHighestScore = highestScore;
      highestScore = score;
      bestPlaylist = pl;
    } else if (score > secondHighestScore) {
      secondHighestScore = score;
    }
  }

  if (totalScore <= 0) return '';

  const confidenceShare = highestScore / totalScore;
  const confidenceMargin = (highestScore - secondHighestScore) / totalScore;

  if (
    confidenceShare > PREDICT_MIN_CONFIDENCE_SHARE &&
    confidenceMargin >= PREDICT_MIN_CONFIDENCE_MARGIN - PREDICT_CONFIDENCE_EPSILON
  ) {
    if (bestPlaylist === '_DISCARD_') {
      return '';
    }
    return bestPlaylist;
  }

  return '';
}

/**
 * Buckets duration into 'short' (<=3m), 'medium' (>3m to 10m), or 'long' (>10m).
 * Returns null for unknown or invalid durations (e.g., 'N/A', empty, negative,
 * malformed strings, or non-duration Date objects).
 * Handles:
 * 1. Decimal minutes (e.g., 5.5 or "5.50")
 * 2. Colon strings (e.g., "5:30" or "1:05:00")
 * 3. Legacy "M:S" / "H:M:S" strings coerced to Date serial values by Google Sheets
 *
 * @param {string|number|Date} duration - The duration value from the sheet.
 * @return {string|null} - The bucket name, or null if unknown/invalid.
 */
function getDurationBucket(duration) {
  if (duration === null || duration === undefined) return null;

  let mins;

  if (duration instanceof Date) {
    if (isNaN(duration.getTime())) return null;
    // Use Date.UTC on local calendar parts to avoid 1899 LMT timezone offsets
    const dateUtcMs = Date.UTC(duration.getFullYear(), duration.getMonth(), duration.getDate());
    const days = Math.round((dateUtcMs - PREDICT_SHEETS_EPOCH_UTC_MS) / PREDICT_MS_PER_DAY);
    if (days < 0 || days > PREDICT_MAX_DURATION_DAYS) return null;

    const totalHours = (days * 24) + duration.getHours();
    const minutes = duration.getMinutes();
    const seconds = duration.getSeconds();
    // Sheets stores legacy "M:S" as hours:minutes:00; non-zero seconds indicate "H:M:S"
    mins = (seconds === 0)
      ? totalHours + (minutes / 60)
      : (totalHours * 60) + minutes + (seconds / 60);
  } else if (typeof duration === 'string') {
    const trimmed = duration.trim();
    if (trimmed === '' || trimmed.toUpperCase() === 'N/A') return null;
    if (trimmed === 'LIVE/UPCOMING') return 'long';

    if (trimmed.includes(':')) {
      const rawParts = trimmed.split(':');
      if ((rawParts.length !== 2 && rawParts.length !== 3) || rawParts.some(p => !/^\d+$/.test(p))) {
        return null;
      }
      const parts = rawParts.map(Number);
      const totalSeconds = (parts.length === 3)
        ? (parts[0] * 3600 + parts[1] * 60 + parts[2])
        : (parts[0] * 60 + parts[1]);
      mins = totalSeconds / 60;
    } else {
      mins = Number(trimmed);
    }
  } else if (typeof duration === 'number') {
    mins = duration;
  } else {
    return null;
  }

  if (typeof mins !== 'number' || !Number.isFinite(mins) || mins < 0) return null;

  if (mins <= PREDICT_DURATION_SHORT_MAX_MINS) return 'short';
  if (mins <= PREDICT_DURATION_MEDIUM_MAX_MINS) return 'medium';
  return 'long';
}

/**
 * Tokenizes a title into unique key words, preserving Unicode letters, numbers,
 * and combining marks while removing stop words and punctuation.
 *
 * @param {string} title - The raw video title.
 * @return {Array<string>} - Deduplicated array of clean keywords.
 */
function getKeywords(title) {
  if (title === null || title === undefined || title === '') return [];
  const clean = title.toString().normalize('NFC').toLowerCase().replace(/[^\p{L}\p{N}\p{M}\s]/gu, '');
  const tokens = clean.split(/\s+/);
  return Array.from(new Set(tokens.filter(t => t.length > 2 && !PREDICT_STOP_WORDS.has(t))));
}

if (typeof module !== 'undefined') {
  module.exports = { getKeywords, getDurationBucket, predictPlaylist, buildPredictionModel };
}
