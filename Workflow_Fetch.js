// Version: 1.5
// Purpose: Main logic for fetching videos via RSS, getting details via API, and running predictions.

const RSS_BATCH_SIZE = 20;
const RSS_RETRY_BACKOFF_MS = [500, 1500];
const RSS_LOOKBACK_MS = 60 * 60 * 1000;
const HISTORY_CLOCK_SKEW_MS = 5 * 60 * 1000;

/**
 * Determines whether an HTTP status code from an RSS feed fetch is retryable.
 *
 * @param {number} statusCode - HTTP response status code.
 * @return {boolean} True for transient 404, 429, or 5xx responses.
 */
function isRetryableRssStatus(statusCode) {
  return typeof statusCode === 'number' &&
    (statusCode === 404 || statusCode === 429 || statusCode >= 500);
}

/**
 * Fetches a batch of YouTube RSS feeds with targeted retries and backoff.
 * Only failed URLs are retried. Stops retrying immediately if any failed
 * response in the current attempt has a non-retryable status code.
 *
 * @param {Array<string>} batch - Channel IDs to fetch.
 * @return {{responses: Array<HTTPResponse>, failures: Array<{channelId: string, statusCode: number}>}}
 *   Merged response list aligned with `batch` and unresolved failures.
 */
function fetchRssBatchWithRetries(batch) {
  const requests = batch.map(id => ({
    url: `https://www.youtube.com/feeds/videos.xml?channel_id=${encodeURIComponent(id)}`,
    muteHttpExceptions: true
  }));

  const responses = UrlFetchApp.fetchAll(requests);
  let failedIndices = [];
  for (let j = 0; j < responses.length; j++) {
    if (responses[j].getResponseCode() !== 200) {
      failedIndices.push(j);
    }
  }

  for (let attempt = 0; attempt < RSS_RETRY_BACKOFF_MS.length && failedIndices.length > 0; attempt++) {
    const hasNonRetryable = failedIndices.some(
      idx => !isRetryableRssStatus(responses[idx].getResponseCode())
    );
    if (hasNonRetryable) {
      break;
    }

    Utilities.sleep(RSS_RETRY_BACKOFF_MS[attempt]);

    const retryRequests = failedIndices.map(idx => ({
      url: `https://www.youtube.com/feeds/videos.xml?channel_id=${encodeURIComponent(batch[idx])}`,
      muteHttpExceptions: true
    }));
    const retryResponses = UrlFetchApp.fetchAll(retryRequests);

    const nextFailedIndices = [];
    for (let k = 0; k < failedIndices.length; k++) {
      const originalIndex = failedIndices[k];
      responses[originalIndex] = retryResponses[k];
      if (retryResponses[k].getResponseCode() !== 200) {
        nextFailedIndices.push(originalIndex);
      }
    }
    failedIndices = nextFailedIndices;
  }

  const failures = failedIndices.map(idx => ({
    channelId: batch[idx],
    statusCode: responses[idx].getResponseCode()
  }));

  return { responses, failures };
}

/**
 * Computes the UTC offset in milliseconds for an instant in a target timezone.
 *
 * @param {Date} date - Instant to evaluate.
 * @param {string} timeZone - IANA timezone identifier.
 * @return {number} Offset in milliseconds (local wall time minus UTC).
 */
function getTimeZoneOffsetMs(date, timeZone) {
  const formatter = new Intl.DateTimeFormat('en-US', {
    timeZone: timeZone,
    year: 'numeric',
    month: '2-digit',
    day: '2-digit',
    hour: '2-digit',
    minute: '2-digit',
    second: '2-digit',
    hourCycle: 'h23'
  });
  const parts = formatter.formatToParts(date);
  const map = {};
  for (let i = 0; i < parts.length; i++) {
    map[parts[i].type] = parts[i].value;
  }
  const hour = parseInt(map.hour, 10) % 24;
  const asUtcMs = Date.UTC(
    parseInt(map.year, 10),
    parseInt(map.month, 10) - 1,
    parseInt(map.day, 10),
    hour,
    parseInt(map.minute, 10),
    parseInt(map.second, 10)
  );
  const truncatedDateMs = Math.floor(date.getTime() / 1000) * 1000;
  return asUtcMs - truncatedDateMs;
}

/**
 * Converts wall-clock date/time components in a given timezone to a UTC Date.
 * Uses a two-pass offset lookup to converge accurately across DST boundaries.
 *
 * @param {number} year - Four-digit year.
 * @param {number} month - Month (1-12).
 * @param {number} day - Day of month (1-31).
 * @param {number} hour - Hour (0-23).
 * @param {number} minute - Minute (0-59).
 * @param {number} second - Second (0-59).
 * @param {number} millisecond - Millisecond (0-999).
 * @param {string} timeZone - IANA timezone identifier.
 * @return {Date} Corresponding UTC Date instance.
 */
function zonedDateTimeToUtc(year, month, day, hour, minute, second, millisecond, timeZone) {
  const utcGuessMs = Date.UTC(year, month - 1, day, hour, minute, second, millisecond);
  const offset1 = getTimeZoneOffsetMs(new Date(utcGuessMs), timeZone);
  const candidate1Ms = utcGuessMs - offset1;
  const offset2 = getTimeZoneOffsetMs(new Date(candidate1Ms), timeZone);
  return new Date(offset2 === offset1 ? candidate1Ms : utcGuessMs - offset2);
}

/**
 * Validates that year/month/day form a real Gregorian calendar date without rollover.
 *
 * @param {number} year - Four-digit year.
 * @param {number} month - Month (1-12).
 * @param {number} day - Day of month (1-31).
 * @return {boolean} True when the date is valid.
 */
function isValidCalendarDate(year, month, day) {
  if (month < 1 || month > 12 || day < 1 || day > 31) {
    return false;
  }
  const calendarCheck = new Date(Date.UTC(year, month - 1, day));
  return (
    calendarCheck.getUTCFullYear() === year &&
    calendarCheck.getUTCMonth() === month - 1 &&
    calendarCheck.getUTCDate() === day
  );
}

/**
 * Parses a 'Last Run Time' value (or History timestamp) into a Date.
 * Naive ISO strings without an offset are interpreted in the provided
 * spreadsheet timezone. Rejects invalid dates and non-date primitives.
 *
 * @param {Date|string} lastRunVal - Raw cell value from Sheets.
 * @param {string} [timeZone] - IANA timezone identifier for naive strings.
 * @return {Date|null} Parsed Date instance, or null if invalid.
 */
function parseLastRunTime(lastRunVal, timeZone) {
  if (lastRunVal instanceof Date) {
    return isNaN(lastRunVal.getTime()) ? null : lastRunVal;
  }
  if (typeof lastRunVal !== 'string') {
    return null;
  }
  const raw = lastRunVal.trim();
  if (!raw) {
    return null;
  }

  const naiveMatch = raw.match(
    /^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2})(?:\.(\d{1,3}))?)?)?$/
  );
  if (naiveMatch) {
    const year = parseInt(naiveMatch[1], 10);
    const month = parseInt(naiveMatch[2], 10);
    const day = parseInt(naiveMatch[3], 10);
    const hour = naiveMatch[4] ? parseInt(naiveMatch[4], 10) : 0;
    const minute = naiveMatch[5] ? parseInt(naiveMatch[5], 10) : 0;
    const second = naiveMatch[6] ? parseInt(naiveMatch[6], 10) : 0;
    const millisecond = naiveMatch[7] ? parseInt(naiveMatch[7].padEnd(3, '0'), 10) : 0;

    if (!isValidCalendarDate(year, month, day) || hour > 23 || minute > 59 || second > 59) {
      return null;
    }

    if (typeof timeZone === 'string' && timeZone.trim()) {
      try {
        return zonedDateTimeToUtc(
          year, month, day, hour, minute, second, millisecond, timeZone.trim()
        );
      } catch {
        return new Date(year, month - 1, day, hour, minute, second, millisecond);
      }
    }
    return new Date(year, month - 1, day, hour, minute, second, millisecond);
  }

  const offsetMatch = raw.match(
    /^(\d{4})-(\d{2})-(\d{2})[T ](\d{2}):(\d{2})(?::(\d{2})(?:\.\d{1,3})?)?(?:Z|[+-]\d{2}:?\d{2})$/i
  );
  if (offsetMatch) {
    const year = parseInt(offsetMatch[1], 10);
    const month = parseInt(offsetMatch[2], 10);
    const day = parseInt(offsetMatch[3], 10);
    const hour = parseInt(offsetMatch[4], 10);
    const minute = parseInt(offsetMatch[5], 10);
    const second = offsetMatch[6] ? parseInt(offsetMatch[6], 10) : 0;
    if (!isValidCalendarDate(year, month, day) || hour > 23 || minute > 59 || second > 59) {
      return null;
    }
  }

  const parsed = new Date(raw);
  return isNaN(parsed.getTime()) ? null : parsed;
}

/**
 * Normalizes a History sheet text cell for deduplication matching by stripping
 * formula-injection leading quotes and trimming whitespace.
 *
 * @param {any} value - Raw cell value.
 * @return {string} Normalized string.
 */
function normalizeHistoryField(value) {
  return String(value ?? '').replace(/^'(?=[\s\u200B\uFEFF\xA0]*[=+\-@])/, '').trim();
}

/**
 * Builds a collision-free lookup key from channel name and video title.
 *
 * @param {any} channel - Channel name.
 * @param {any} title - Video title.
 * @return {string} Serialized composite key.
 */
function makeHistoryKey(channel, title) {
  return JSON.stringify([normalizeHistoryField(channel), normalizeHistoryField(title)]);
}

/**
 * Loads normalized (channel, title) keys for History entries processed at or
 * after `minTimestampMs`. Returns an empty Set if the History sheet is missing
 * or contains no data rows.
 *
 * @param {Spreadsheet} ss - Active spreadsheet.
 * @param {number} minTimestampMs - Lower timestamp bound in epoch milliseconds.
 * @param {string} [timeZone] - Spreadsheet timezone for parsing string dates.
 * @return {Set<string>} Set of normalized composite keys.
 */
function loadRecentHistoryKeys(ss, minTimestampMs, timeZone) {
  const keys = new Set();
  const historySheetName = (typeof SHEET_HISTORY !== 'undefined') ? SHEET_HISTORY : 'History';
  const historySheet = ss.getSheetByName(historySheetName);
  if (!historySheet) {
    return keys;
  }

  const lastRow = historySheet.getLastRow();
  if (lastRow < 2) {
    return keys;
  }

  const rows = historySheet.getRange(2, 1, lastRow - 1, 3).getValues();
  for (let i = 0; i < rows.length; i++) {
    const rowDate = parseLastRunTime(rows[i][0], timeZone);
    if (!rowDate || rowDate.getTime() < minTimestampMs) {
      continue;
    }
    keys.add(makeHistoryKey(rows[i][1], rows[i][2]));
  }
  return keys;
}

/**
 * Main orchestration function.
 * 1. Validates config, Last Run Time, and subscription list.
 * 2. Fetches new video feeds via RSS with retry/backoff and lookback buffer.
 * 3. Deduplicates against Videos and (lazily) recent History entries.
 * 4. Fetches details (duration) via YouTube API, stopping on quota errors.
 * 5. Builds the prediction model on demand and writes results to 'Videos'.
 *
 * No parameters.
 * No return value.
 */
function checkNewVideos() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settingsSheet = ss.getSheetByName(SHEET_SETTINGS);
  const videoSheet = ss.getSheetByName(SHEET_VIDEOS);

  if (!settingsSheet || !videoSheet) {
    SpreadsheetApp.getUi().alert(`Required sheet(s) "${SHEET_SETTINGS}" or "${SHEET_VIDEOS}" not found.`);
    return;
  }

  const lock = (typeof LockService !== 'undefined') ? LockService.getDocumentLock() : null;
  if (lock && !lock.tryLock(0)) {
    SpreadsheetApp.getUi().alert('Another YouTube Tools operation is currently running. Please wait for it to complete.');
    return;
  }

  try {
    const timeZone = ss.getSpreadsheetTimeZone();
    const settingsData = getSettingsData(settingsSheet);

    // 1. Refresh Playlist Config
    const playlistMap = refreshPlaylistConfig(settingsSheet, { settingsData: settingsData });
    const playlistNames = Object.keys(playlistMap);

    if (playlistNames.length === 0) {
      SpreadsheetApp.getUi().alert('No playlists found. Please check Settings.');
      return;
    }

    // 2. Get Last Run Time
    const lastRunVal = getSettingValue(settingsSheet, 'Last Run Time', settingsData);
    const isFirstRun = lastRunVal === null || lastRunVal === undefined || String(lastRunVal).trim() === '';
    let lastRunDate;

    if (isFirstRun) {
      lastRunDate = new Date();
      lastRunDate.setDate(lastRunDate.getDate() - 7);
      ss.toast('\'Last Run Time\' empty. Defaulting to fetching videos from the last 7 days.', 'First Run');
    } else {
      lastRunDate = parseLastRunTime(lastRunVal, timeZone);
      if (!lastRunDate) {
        SpreadsheetApp.getUi().alert('Invalid date in Settings for \'Last Run Time\'. Please use an ISO format like "YYYY-MM-DDTHH:MM:SS" or leave it blank.');
        return;
      }
    }

    const fetchCutoffDate = isFirstRun
      ? lastRunDate
      : new Date(lastRunDate.getTime() - RSS_LOOKBACK_MS);

    // 3. Get All Subscriptions
    ss.toast('Fetching subscription list...', 'Step 1/5');
    const channels = getAllSubscriptions();
    if (!channels) {
      // Error occurred and was already reported by getAllSubscriptions
      return;
    }
    if (channels.length === 0) {
      SpreadsheetApp.getUi().alert('No subscriptions found.');
      return;
    }

    // --- SUBSCRIPTION GUARDRAIL ---
    const lastSubCountVal = getSettingValue(settingsSheet, 'Last Subscription Count', settingsData);
    const lastSubCount = parseInt(lastSubCountVal, 10);
    if (!isNaN(lastSubCount) && lastSubCountVal !== '') {
      const subDiff = Math.abs(channels.length - lastSubCount);
      if (subDiff > 10) {
        const ui = SpreadsheetApp.getUi();
        const response = ui.alert(
          'Warning: Subscription Count Discrepancy',
          `The number of fetched subscriptions (${channels.length}) differs from the last run (${lastSubCount}) by ${subDiff}.\n\nDo you wish to proceed?`,
          ui.ButtonSet.YES_NO
        );
        if (response !== ui.Button.YES) {
          ss.toast('Run cancelled by user due to subscription count discrepancy.', 'Cancelled');
          return;
        }
      }
    }

    // --- EXISTING VIDEO IDS IN INBOX (FOR DEDUPLICATION) ---
    const existingIds = new Set();
    const existingLastRow = videoSheet.getLastRow();
    if (existingLastRow >= 2) {
      const colFData = videoSheet.getRange(2, 6, existingLastRow - 1, 1).getValues();
      for (let k = 0; k < colFData.length; k++) {
        const val = String(colFData[k][0] || '').replace(/^'/, '').trim();
        if (val) existingIds.add(val);
      }
    }

    // --- RSS SCANNING ---
    const potentialVideos = [];
    const seenScanVideoIds = new Set();
    let newestSeenDate = null;

    const ns = XmlService.getNamespace('http://www.w3.org/2005/Atom');
    const ytNs = XmlService.getNamespace('http://www.youtube.com/xml/schemas/2015');
    const mediaNs = XmlService.getNamespace('http://search.yahoo.com/mrss/');

    for (let i = 0; i < channels.length; i += RSS_BATCH_SIZE) {
      const currentEnd = Math.min(i + RSS_BATCH_SIZE, channels.length);
      ss.toast(`Scanning channels ${i + 1} to ${currentEnd}...`, 'Step 2/5: Scanning');

      const batch = channels.slice(i, i + RSS_BATCH_SIZE);

      try {
        const { responses, failures } = fetchRssBatchWithRetries(batch);
        if (failures.length > 0) {
          for (let f = 0; f < failures.length; f++) {
            console.error(
              `HTTP Error ${failures[f].statusCode} fetching feed for channel ${failures[f].channelId}. Scan aborted.`
            );
          }
          SpreadsheetApp.getUi().alert(formatFetchErrorAlert(failures, timeZone));
          return;
        }

        for (let j = 0; j < responses.length; j++) {
          const response = responses[j];

          try {
            const xml = XmlService.parse(response.getContentText());
            const root = xml.getRootElement();
            const entries = root.getChildren('entry', ns);

            for (const entry of entries) {
              const publishedChild = entry.getChild('published', ns);
              if (!publishedChild) {
                throw new Error(`Entry missing <published> tag for channel ${batch[j]}`);
              }
              const publishedDate = new Date(publishedChild.getText());
              if (isNaN(publishedDate.getTime())) {
                throw new Error(`Invalid <published> date format for channel ${batch[j]}`);
              }

              if (publishedDate > fetchCutoffDate) {
                if (!newestSeenDate || publishedDate > newestSeenDate) {
                  newestSeenDate = publishedDate;
                }

                const videoIdChild = entry.getChild('videoId', ytNs);
                const titleChild = entry.getChild('title', ns);
                const authorChild = entry.getChild('author', ns);
                const nameChild = authorChild ? authorChild.getChild('name', ns) : null;

                if (!videoIdChild || !titleChild || !nameChild) {
                  throw new Error(`Entry missing videoId, title, or author name for channel ${batch[j]}`);
                }

                const videoId = videoIdChild.getText();
                const title = titleChild.getText();
                const channelName = nameChild.getText();

                // Skip videos already present in the inbox or duplicate across feeds
                if (!existingIds.has(videoId) && !seenScanVideoIds.has(videoId)) {
                  seenScanVideoIds.add(videoId);

                  let thumbUrl = '';
                  const group = entry.getChild('group', mediaNs);
                  if (group) {
                    const thumb = group.getChild('thumbnail', mediaNs);
                    if (thumb && thumb.getAttribute('url')) {
                      thumbUrl = thumb.getAttribute('url').getValue();
                    }
                  }

                  potentialVideos.push({
                    channel: channelName,
                    title: title,
                    id: videoId,
                    date: publishedDate,
                    thumb: thumbUrl,
                    duration: '',
                    suggestion: ''
                  });
                }
              }
            }
          } catch (e) {
            const errMsg = `XML Error parsing feed for channel ${batch[j]}: ${e.message}. Scan aborted.`;
            console.error(errMsg);
            SpreadsheetApp.getUi().alert('Fetch Error: ' + errMsg);
            return;
          }
        }
      } catch (e) {
        const errMsg = `Network/Batch Error: ${e.message}. Scan aborted.`;
        console.error(errMsg);
        SpreadsheetApp.getUi().alert('Fetch Error: ' + errMsg);
        return;
      }

      if (i + RSS_BATCH_SIZE < channels.length) {
        Utilities.sleep(1000);
      }
    }

    // Lazily deduplicate overlap-window candidates against recent History rows
    if (!isFirstRun && potentialVideos.some(v => v.date <= lastRunDate)) {
      const recentHistoryKeys = loadRecentHistoryKeys(
        ss,
        fetchCutoffDate.getTime() - HISTORY_CLOCK_SKEW_MS,
        timeZone
      );
      if (recentHistoryKeys.size > 0) {
        for (let k = potentialVideos.length - 1; k >= 0; k--) {
          const candidate = potentialVideos[k];
          if (
            candidate.date <= lastRunDate &&
            recentHistoryKeys.has(makeHistoryKey(candidate.channel, candidate.title))
          ) {
            potentialVideos.splice(k, 1);
          }
        }
      }
    }

    if (potentialVideos.length === 0) {
      const settingUpdates = [];
      if (newestSeenDate && (isFirstRun || newestSeenDate > lastRunDate)) {
        const formattedNewest = Utilities.formatDate(newestSeenDate, timeZone, "yyyy-MM-dd'T'HH:mm:ssXXX");
        settingUpdates.push(['Last Run Time', formattedNewest]);
      }
      settingUpdates.push(['Last Subscription Count', channels.length]);
      setSettingValues(settingsSheet, settingUpdates, settingsData);
      ss.toast('No new videos found.', 'Complete', 5);
      return;
    }

    // --- FETCH DURATIONS ---
    ss.toast('Fetching details...', 'Step 3/5');

    const videoIds = potentialVideos.map(v => v.id);
    const durationMap = {};

    for (let i = 0; i < videoIds.length; i += 50) {
      const idBatch = videoIds.slice(i, i + 50).join(',');
      try {
        const response = YouTube.Videos.list('contentDetails', { id: idBatch });
        if (response && response.items) {
          response.items.forEach(item => {
            if (item && item.id && item.contentDetails && item.contentDetails.duration) {
              durationMap[item.id] = parseDuration(item.contentDetails.duration);
            }
          });
        }
      } catch (e) {
        console.error('API Error: ' + e.message);
        if (isQuotaExceededError(e)) {
          ss.toast('YouTube API quota exceeded while fetching video durations. Remaining durations marked N/A.', 'Quota Exceeded', 5);
          break;
        }
        ss.toast('Error fetching video durations. Some details may be missing.', 'API Error', 5);
      }
    }

    // --- BUILD PREDICTION MODEL & APPLY PREDICTIONS ---
    ss.toast('Analyzing history...', 'Step 4/5');
    const model = buildPredictionModel(ss, settingsData);

    potentialVideos.forEach(v => {
      v.duration = durationMap[v.id] || 'N/A';
      const rawSuggestion = predictPlaylist(v, model);
      // Validate suggestion against active configured playlists so retired playlists don't pollute cells
      v.suggestion = (rawSuggestion && playlistMap[rawSuggestion]) ? rawSuggestion : '';
    });

    // 4. Sort and Write
    ss.toast('Sorting and writing...', 'Step 5/5');
    potentialVideos.sort((a, b) => a.date - b.date);

    const rows = potentialVideos.map(v => [
      escapeFormula(v.suggestion),
      v.thumb ? SpreadsheetApp.newCellImage().setSourceUrl(v.thumb).build() : '',
      escapeFormula(v.duration),
      escapeFormula(v.channel),
      escapeFormula(v.title),
      /^[A-Za-z0-9_-]+$/.test(v.id) ? v.id : escapeFormula(v.id),
      v.date
    ]);

    const startRow = videoSheet.getLastRow() + 1;
    // Format Column F as Plain Text before setting values to prevent numeric coercion of IDs
    videoSheet.getRange(startRow, 6, rows.length, 1).setNumberFormat('@');

    const targetRange = videoSheet.getRange(startRow, 1, rows.length, 7);
    targetRange.setValues(rows);

    // Apply Validation
    const rule = SpreadsheetApp.newDataValidation()
      .requireValueInList(playlistNames, true)
      .setAllowInvalid(false)
      .build();
    videoSheet.getRange(startRow, 1, rows.length, 1).setDataValidation(rule);

    // Highlighting Suggestions
    const backgrounds = rows.map(row => {
      const hasSuggestion = (row[0] !== '' && row[0] !== null);
      return hasSuggestion
        ? ['#fff2cc', null, null, null, null, null, null]
        : [null, null, null, null, null, null, null];
    });
    targetRange.setBackgrounds(backgrounds);

    videoSheet.setRowHeights(startRow, rows.length, 95);

    const latestDateToRecord = newestSeenDate || potentialVideos[potentialVideos.length - 1].date;
    const settingUpdates = [];
    if (latestDateToRecord && (isFirstRun || latestDateToRecord > lastRunDate)) {
      const formattedDate = Utilities.formatDate(latestDateToRecord, timeZone, "yyyy-MM-dd'T'HH:mm:ssXXX");
      settingUpdates.push(['Last Run Time', formattedDate]);
    }
    settingUpdates.push(['Last Subscription Count', channels.length]);
    setSettingValues(settingsSheet, settingUpdates, settingsData);

    ss.toast(`Done! Found ${potentialVideos.length} new videos.`, 'Complete', 5);

    // Select cell A2 so you can start typing immediately
    videoSheet.getRange('A2').activate();
  } finally {
    if (lock) {
      lock.releaseLock();
    }
  }
}

/**
 * Formats the widest expected overnight maintenance window (8 PM to 7 AM ET)
 * into the given timezone using the DST state of `referenceDate`.
 *
 * @param {string} [timeZone] - The IANA timezone string (e.g., 'America/New_York').
 * @param {Date} [referenceDate] - Optional reference date for DST evaluation.
 * @return {string} Formatted time window (e.g., '8 PM to 7 AM EST' or '8 PM to 7 AM ET').
 */
function formatMaintenanceWindow(timeZone, referenceDate) {
  if (!timeZone || typeof timeZone !== 'string' || !timeZone.trim()) {
    return '8 PM to 7 AM ET';
  }
  try {
    const ref = (referenceDate instanceof Date && !isNaN(referenceDate.getTime()))
      ? referenceDate
      : new Date();
    const nyDateParts = new Intl.DateTimeFormat('en-US', {
      timeZone: 'America/New_York',
      year: 'numeric',
      month: '2-digit',
      day: '2-digit'
    }).formatToParts(ref);
    const nyMap = {};
    for (let i = 0; i < nyDateParts.length; i++) {
      nyMap[nyDateParts[i].type] = nyDateParts[i].value;
    }
    const year = parseInt(nyMap.year, 10);
    const month = parseInt(nyMap.month, 10);
    const day = parseInt(nyMap.day, 10);

    const dStart = zonedDateTimeToUtc(year, month, day, 20, 0, 0, 0, 'America/New_York');
    const dEnd = zonedDateTimeToUtc(year, month, day, 7, 0, 0, 0, 'America/New_York');

    const tz = timeZone.trim();
    const formatterHour = new Intl.DateTimeFormat('en-US', {
      timeZone: tz,
      hour: 'numeric'
    });
    const formatterTz = new Intl.DateTimeFormat('en-US', {
      timeZone: tz,
      hour: 'numeric',
      timeZoneName: 'short'
    });
    return `${formatterHour.format(dStart)} to ${formatterTz.format(dEnd)}`;
  } catch {
    return '8 PM to 7 AM ET';
  }
}

/**
 * Returns an actionable, user-friendly alert message for RSS fetch failures.
 *
 * @param {Array<{channelId: string, statusCode: number}>} failures - Unresolved fetch failures.
 * @param {string} [timeZone] - The IANA timezone string.
 * @param {Date} [referenceDate] - Optional reference date for DST evaluation.
 * @return {string} User-facing alert message.
 */
function formatFetchErrorAlert(failures, timeZone, referenceDate) {
  const failureList = Array.isArray(failures) ? failures.filter(Boolean) : [];
  if (failureList.length === 0) {
    return 'Unable to check for new videos right now. No videos were missed. Please try again later.';
  }

  const first = failureList[0];
  let detail;
  if (failureList.length === 1) {
    detail = `HTTP ${first.statusCode} for channel ${first.channelId}`;
  } else {
    const shown = failureList
      .slice(0, 3)
      .map(f => `${f.channelId} (HTTP ${f.statusCode})`)
      .join(', ');
    const remaining = failureList.length > 3 ? ` and ${failureList.length - 3} more` : '';
    detail = `${failureList.length} channels failed: ${shown}${remaining}`;
  }

  const all404 = failureList.every(f => f.statusCode === 404);
  const hasServerError = failureList.some(f => typeof f.statusCode === 'number' && f.statusCode >= 500);
  const hasRateLimit = failureList.some(f => f.statusCode === 429);

  if (failureList.length === 1 && first.statusCode === 404) {
    const windowStr = formatMaintenanceWindow(timeZone, referenceDate);
    return `Unable to fetch the RSS feed for channel ${first.channelId} (HTTP 404). This channel may have been deleted or terminated (check https://www.youtube.com/channel/${encodeURIComponent(first.channelId)} and unsubscribe if it no longer exists), or YouTube servers may be undergoing routine overnight maintenance (typically ${windowStr}). No videos were missed. Please try again later.`;
  }

  if (hasServerError || (all404 && failureList.length > 1)) {
    const windowStr = formatMaintenanceWindow(timeZone, referenceDate);
    return `YouTube servers appear to be undergoing routine overnight maintenance (typically ${windowStr}). Details: ${detail}. No videos were missed. Please try checking again later.`;
  }

  if (hasRateLimit) {
    return `YouTube temporarily rate-limited RSS feed requests (${detail}). No videos were missed. Please wait a few minutes and try again.`;
  }

  return `Unable to check for new videos right now (${detail}). No videos were missed. Please try again later.`;
}

if (typeof module !== 'undefined') {
  module.exports = {
    checkNewVideos,
    formatMaintenanceWindow,
    formatFetchErrorAlert,
    parseLastRunTime,
    isRetryableRssStatus,
    fetchRssBatchWithRetries,
    RSS_LOOKBACK_MS,
    RSS_RETRY_BACKOFF_MS
  };
}
