// Version: 1.3
// Purpose: Contains the "AI" logic for analyzing history and making predictions.

/**
 * Scans the 'History' tab to build a statistical model of user preferences.
 * Calculates frequency of playlist choices based on Channel, Duration, and Title keywords.
 *
 * @param {Spreadsheet} ss - The active Google Spreadsheet object.
 * @param {Array<Array<any>>} [settingsData] - Optional pre-fetched Columns A & B data from 'Settings'.
 * @return {Object} model - A complex object containing frequency maps for channels, words, and durations.
 */
function buildPredictionModel(ss, settingsData) {
  const historySheetName = (typeof SHEET_HISTORY !== 'undefined') ? SHEET_HISTORY : 'History';
  const settingsSheetName = (typeof SHEET_SETTINGS !== 'undefined') ? SHEET_SETTINGS : 'Settings';

  const sheet = ss.getSheetByName(historySheetName);
  if (!sheet) return null;

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return null; // No history

  // Fetch weights from the 'Settings' sheet if it exists
  const settingsSheet = ss.getSheetByName(settingsSheetName);
  let channelWeight = 1.5;
  let keywordWeight = 2.0;
  let durationWeight = 0.5;

  if (settingsSheet) {
    const resolvedSettingsData = Array.isArray(settingsData)
      ? settingsData
      : getSettingsData(settingsSheet);
    const cWeightStr = getSettingValue(settingsSheet, 'Weight: Channel', resolvedSettingsData);
    const kWeightStr = getSettingValue(settingsSheet, 'Weight: Keyword', resolvedSettingsData);
    const dWeightStr = getSettingValue(settingsSheet, 'Weight: Duration', resolvedSettingsData);
    const missingWeights = [];

    if (cWeightStr === '') {
      missingWeights.push(['Weight: Channel', channelWeight]);
    } else {
      const parsed = parseFloat(cWeightStr);
      if (!isNaN(parsed)) channelWeight = parsed;
    }

    if (kWeightStr === '') {
      missingWeights.push(['Weight: Keyword', keywordWeight]);
    } else {
      const parsed = parseFloat(kWeightStr);
      if (!isNaN(parsed)) keywordWeight = parsed;
    }

    if (dWeightStr === '') {
      missingWeights.push(['Weight: Duration', durationWeight]);
    } else {
      const parsed = parseFloat(dWeightStr);
      if (!isNaN(parsed)) durationWeight = parsed;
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
    // Cast to string to ensure safe object keys
    const channel = String(channelRaw);
    const title = String(titleRaw);
    const playlist = String(playlistRaw);

    if (!playlist || playlist === "undefined") return;
    model.playlists.add(playlist);

    // 1. Channel Stats
    if (!model.channelStats[channel]) model.channelStats[channel] = Object.create(null);
    if (!model.channelStats[channel][playlist]) model.channelStats[channel][playlist] = 0;
    model.channelStats[channel][playlist]++;

    // 2. Channel Duration Stats
    const bucket = getDurationBucket(duration);
    if (!model.channelDurationStats[channel]) model.channelDurationStats[channel] = Object.create(null);
    if (!model.channelDurationStats[channel][bucket]) model.channelDurationStats[channel][bucket] = Object.create(null);
    if (!model.channelDurationStats[channel][bucket][playlist]) model.channelDurationStats[channel][bucket][playlist] = 0;
    model.channelDurationStats[channel][bucket][playlist]++;

    // 3. Channel Word Stats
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
 * Returns empty string if confidence is low or if '_DISCARD_' is the winner.
 *
 * @param {Object} video - Object containing {channel, title, duration}.
 * @param {Object} model - The prediction model returned by buildPredictionModel.
 * @return {string} - The name of the suggested playlist, or empty string.
 */
function predictPlaylist(video, model) {
  if (!model) return '';

  const playlists = Array.from(model.playlists);
  const scores = Object.create(null);

  // Initialize scores
  playlists.forEach(p => {
    scores[p] = 0;
  });

  const weights = model.weights || { channel: 1.5, keyword: 2.0, duration: 0.5 };

  // 1. Channel Score
  const cStats = model.channelStats[video.channel];
  if (cStats) {
    const total = Object.values(cStats).reduce((a, b) => a + b, 0);
    for (const pl in cStats) {
      scores[pl] += (cStats[pl] / total) * weights.channel;
    }
  }

  // 2. Duration Score
  const bucket = getDurationBucket(video.duration);
  const dStats = model.channelDurationStats[video.channel] ? model.channelDurationStats[video.channel][bucket] : null;
  if (dStats) {
    const total = Object.values(dStats).reduce((a, b) => a + b, 0);
    for (const pl in dStats) {
      scores[pl] += (dStats[pl] / total) * weights.duration;
    }
  }

  // 3. Title Keyword Score (per word)
  // Now tracks keywords internally per-channel.
  const words = getKeywords(video.title);
  words.forEach(w => {
    const wStats = model.channelWordStats[video.channel] ? model.channelWordStats[video.channel][w] : null;
    if (wStats) {
      const total = Object.values(wStats).reduce((a, b) => a + b, 0);
      for (const pl in wStats) {
        scores[pl] += (wStats[pl] / total) * weights.keyword;
      }
    }
  });

  // Find Winner
  let bestPlaylist = '';
  let highestScore = 0;

  for (const pl in scores) {
    if (scores[pl] > highestScore) {
      highestScore = scores[pl];
      bestPlaylist = pl;
    }
  }

  // Threshold: Only suggest if we have some confidence
  if (highestScore > 0.8) {
    // If the winner is the special "Discard" tag, return blank (don't select anything)
    if (bestPlaylist === '_DISCARD_') {
      return '';
    }
    return bestPlaylist;
  }

  return '';
}

/**
 * Buckets duration into 'short' (<1m), 'medium' (1m-5m), or 'long' (>5m).
 * HANDLES BOTH:
 * 1. New Decimal Format (e.g., 5.5)
 * 2. Old History Format (e.g., "5:30" or "1:05:00")
 *
 * @param {string|number} duration - The duration value from the sheet.
 * @return {string} - The bucket name.
 */
function getDurationBucket(duration) {
  // 1. Handle "LIVE" or empty
  if (!duration || duration === 'LIVE/UPCOMING') return 'long';

  let mins;

  // 2. Check for Old Format (String with Colon, e.g., "5:30")
  if (typeof duration === 'string' && duration.includes(':')) {
    const parts = duration.split(':').map(Number);
    let seconds = 0;
    if (parts.length === 3) seconds = parts[0] * 3600 + parts[1] * 60 + parts[2]; // H:M:S
    else if (parts.length === 2) seconds = parts[0] * 60 + parts[1]; // M:S

    mins = seconds / 60;
  }
  // 3. Handle New Format (Decimal Number, e.g., 5.5)
  else {
    mins = parseFloat(duration);
  }

  if (isNaN(mins)) return 'medium'; // Fallback

  // Apply Buckets
  if (mins < 1.0) return 'short';      // Less than 1 minute
  if (mins <= 5.0) return 'medium';    // 1 to 5 minutes
  return 'long';                       // Greater than 5 minutes
}

/**
 * Tokenizes a title into key words, removing stop words and special characters.
 *
 * @param {string} title - The raw video title.
 * @return {Array<string>} - Array of clean keywords.
 */
function getKeywords(title) {
  if (!title) return [];
  // Lowercase, remove special chars, split by space
  const clean = title.toString().toLowerCase().replace(/[^\w\s]/g, '');
  const tokens = clean.split(/\s+/);
  // Basic Stopwords
  const stopWords = new Set(['the', 'a', 'an', 'and', 'or', 'in', 'on', 'at', 'to', 'for', 'of', 'with', 'is', 'my', 'new', 'video', 'how', 'why']);
  return tokens.filter(t => t.length > 2 && !stopWords.has(t));
}

if (typeof module !== 'undefined') {
  module.exports = { getKeywords, getDurationBucket, predictPlaylist, buildPredictionModel };
}
