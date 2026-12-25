# Project Context

## Current State

The project is a Google Apps Script-based YouTube Subscriptions Manager. It uses
Google Sheets as a UI and database, fetching new videos from subscriptions via
RSS feeds, fetching duration and details via the YouTube Data API v3, predicting
the appropriate playlist using title keywords, channel history, and duration
bucketing, and allows the user to process them into playlists.

## Completed Features

- Fetching new videos from subscribed channels via RSS feeds.
- Checking API quotas to prevent limits.
- Determining video duration (including day-duration ISO formats >= 24 hours).
- Keyword, duration, and channel-based prediction for playlist sorting.
- UI for users to select videos in Google Sheets and push them to YouTube
  Playlists.
- **Deduplicating Playlists:** Menu item to deduplicate YouTube playlists
  configured in the Settings tab. Uses a two-step HTML dialog
  (`Dialog_Deduplicate.html`) to preview duplicate counts and estimated quota
  cost before deleting, enforce a configurable batch cap (default `100`, max
  `190`), stop safely before Apps Script's timeout, preserve the first
  occurrence of each video, and report removed and remaining counts.
- **Subscription Count Guardrail:** Pre-check to catch subscription size drops
  (e.g., YouTube API failing to list all subscriptions or paging limits).
  Alerts the user with a confirmation dialog if the subscription count differs
  by > 10 from the previous run.
- **Prediction Weights Tuning & Config:** Allows title keywords to override
  general channel default playlists, and stores weight configuration in the
  `Settings` sheet under labels `Weight: Channel`, `Weight: Keyword`, and
  `Weight: Duration`.
- **Move Videos by Channel:** Tool to reorganize videos between playlists by
  uploader channel. Opens a modal dialog (`Dialog_MoveByChannel.html`) allowing
  the user to select any playlist owned by their account, scan and aggregate
  videos grouped by creator channel with video counts, multi-select channels,
  set a destination playlist (or the special 'Trash' destination to remove from
  source without re-adding), configure a batch size cap (default 50), and
  move/remove matching videos with clear quota budgeting and feedback.
- **User-Friendly Overnight Maintenance Alert:** Clear, non-technical alert
  dialog when YouTube's feed servers return 404 or 500 during routine
  maintenance windows, localizing the expected outage timeframe (8 PM to 7 AM
  ET) to the user's spreadsheet timezone while preserving strict abort
  guarantees.

## Architectural Decisions

- **Quota Protection:** Heavy reliance on RSS for initial fetching to save
  YouTube Data API units. Added `isQuotaExceededError` helper (walking the
  error `cause` chain for both YouTube HTML quota wording and structured
  `details.errors`) to halt batch processing immediately if quota is exhausted,
  preventing 24-hour API bans. `Playlists.list` and `Subscriptions.list` in
  `Library.js` use partial-response `fields` masks to reduce payload size.
- **Concurrency Protection (`LockService`):** All mutating workflows
  (`checkNewVideos`, `processSelectedVideos`, `deduplicatePlaylist`, and
  `moveVideosByChannel`) acquire `LockService.getDocumentLock()` to prevent
  simultaneous runs from causing duplicate insertions, corrupting sheets, or
  burning quota.
- **Strict RSS Error Abort:** Per intended design, any unresolved HTTP error
  (after targeted retries for transient failures), malformed XML structure, or
  unparseable timestamp during RSS feed scanning aborts the entire fetch run
  without advancing `Last Run Time`, guaranteeing no videos are permanently
  missed.
- **Nightly RSS Maintenance, Retry/Backoff & Diagnostics:** YouTube's legacy
  Atom/RSS feed infrastructure regularly experiences overnight maintenance and
  server timeouts between roughly 8 PM and 7 AM ET, producing intermittent HTTP
  404, 429, and 5xx responses on origin cache misses. `fetchRssBatchWithRetries`
  retries only failed URLs within each 20-channel batch for retryable statuses
  (`404`, `429`, `>= 500`) with short backoff (`500 ms`, `1500 ms`), stopping
  immediately if a non-retryable status appears. If failures persist, the run
  aborts fail-closed without advancing `Last Run Time`, logs all failures to
  `console.error`, and shows actionable diagnostics via `formatFetchErrorAlert`
  (distinguishing a single-channel 404 with its channel URL from multi-channel
  404s, 5xx outages, 429 rate limits, and other HTTP errors).
  `formatMaintenanceWindow` computes the 8 PM to 7 AM ET window using the
  reference date's DST state in `America/New_York` before localizing to the
  spreadsheet timezone.
- **Timestamp, Lookback & Timezone Safety:** `Last Run Time` is formatted with
  an ISO-8601 offset (`"yyyy-MM-dd'T'HH:mm:ssXXX"`). Naive ISO strings without
  an explicit offset are parsed in the spreadsheet's timezone via
  `parseLastRunTime` and two-pass DST-aware conversion (`zonedDateTimeToUtc`).
  Non-first runs scan with a 1-hour overlap buffer (`RSS_LOOKBACK_MS`) to catch
  CDN-delayed videos, lazily deduplicate overlap-window candidates against
  recent `History` entries (`[Date, Channel, Title]` with a 5-minute clock-skew
  tolerance) before exiting early or calling the API, and enforce monotonic
  `Last Run Time` updates on both exit paths so overlap videos never rewind the
  cursor and empty first runs never format `null`.
- **Duration Quota Brake & Deferred Model Build:** In `checkNewVideos`, the
  `YouTube.Videos.list` duration batch loop checks `isQuotaExceededError(e)` and
  breaks early so remaining batches are not sent after quota exhaustion.
  `buildPredictionModel(ss)` is deferred until after `potentialVideos.length >
  0` is confirmed and duration batches complete, avoiding wasted `History` reads
  on aborted, cancelled, or zero-new-video runs.
- **Inbox Deduplication & Column F Plain Text:** Incoming videos are
  deduplicated against existing IDs in Column F of `Videos`. Column F is
  explicitly formatted as Plain Text (`'@'`) before setting values so leading
  zeros or symbols in base64url IDs are never coerced into numeric values.
- **Resilient Video Processing:** `processSelectedVideos` stops cleanly at a
  4.5-minute elapsed-time cutoff (`MAX_EXECUTION_MS`), flushes batched error
  notes (`getNotes`/`setNotes`), processed row deletions, `History` entries, and
  `SpreadsheetApp.flush()` inside a `finally` block so partial progress is saved
  on early exit or mid-loop errors, and normalizes/validates `videoId` to avoid
  calling the YouTube API or logging blank entries to `History`.
- **Local Development & CI/CD:** Project is managed locally using clasp,
  enforcing ESLint (including inline `<script>` blocks in root `*.html` dialogs
  via `eslint-plugin-html` with `sourceType: "script"`) and Jest for testing
  pure functions. `.claspignore` uses an explicit allowlist (`**/**` followed by
  explicit `!` entries for `appsscript.json`, `.js`, and `.html` source files,
  with no `#` comments); newly added Apps Script files must be added to
  `.claspignore` so `clasp push` includes them. CI is configured on Node 24 LTS
  with explicit least-privilege `permissions: { contents: read }` in both
  `.github/workflows/deploy.yml` and `.github/workflows/lint.yml`, and
  serialized `clasp push` runs via GitHub Actions concurrency groups.
- **Deduplication Dialog & Safeguards:** Uses `HtmlService`
  (`Dialog_Deduplicate.html`) strictly scoped to playlists configured in the
  `Settings` sheet. Scans use a partial-response `fields` mask
  (`nextPageToken,items(id,snippet/resourceId/videoId)`) shared between
  `previewPlaylistDuplicates` and `deduplicatePlaylist` (which re-scans under
  `LockService`). Enforces `DEDUPLICATE_DEFAULT_BATCH_CAP` (`100`),
  `DEDUPLICATE_MAX_BATCH_CAP` (`190` quota brake), and
  `DEDUPLICATE_MAX_EXECUTION_MS` (4.5-minute cutoff), reports removed and
  remaining counts on partial stops, and resets status text color via a
  centralized status helper on retry.
- **Prediction Model Hardening:** `Workflow_Predict.js` deduplicates Unicode
  tokens (`NFC` + `\p{L}\p{N}\p{M}`), requires minimum channel-level keyword
  support (`PREDICT_MIN_KEYWORD_SUPPORT = 2`) with Bayesian smoothing
  (`+1` pseudo-count), replaces the fixed `0.8` score cutoff with
  weight-independent share (`> 0.5`) and margin (`>= 0.1`) checks, buckets
  durations into `short` (`<= 3m`), `medium` (`> 3m` to `10m`), and `long`
  (`> 10m`) while returning `null` for unknown/invalid values and decoding
  legacy Sheets `Date`-coerced strings, and parses `Settings` weights strictly
  as finite non-negative numbers.
- **Subscription Guardrail Pre-check:** Evaluated immediately after fetching
  the subscription list. `getAllSubscriptions` returns `null` on pagination
  failure to avoid proceeding with partial lists or corrupting baseline counts.
- **Subscription Settings & Layout:** Settings sheet parsing is dynamic and
  label-driven. `getSettingsData` reads Columns A and B in a single RPC and is
  reused across `checkNewVideos` and `buildPredictionModel`; `setSettingValues`
  batches updates and inserts directly above the `"Playlist Name"` /
  `"Playlist ID"` headers in minimal `setValues` calls.
- **Move Videos by Channel Guardrails & Reliability:**
  - **Ownership Scope & Partial Fields:** Queries `YouTube.Playlists.list` and
    `YouTube.PlaylistItems.list` with partial-response `fields` masks to list
    all playlists owned by the authenticated account and reduce payload size.
  - **Single-Scan Snapshot:** `getSourcePlaylistChannels` returns compact
    normalized items alongside channel summaries, and `moveVideosByChannel`
    consumes that snapshot instead of re-scanning the source playlist.
    Trade-off: external edits between Scan and Move can cause `remove(item.id)`
    to fail after `insert`, which is caught and surfaced via `partialFailures`,
    and the dialog clears the snapshot on completion to avoid stale retries.
  - **Quota & Timeout Safety:** Enforces `MOVE_MAX_BATCH_CAP` (`90` videos,
    `9,000` units max for moves) and stops cleanly at a 4.5-minute elapsed-time
    guard (`MOVE_MAX_EXECUTION_MS`) before Apps Script's 6-minute hard cutoff.
  - **Insert-First Transactional Pattern & Partial-Failure Tracking:** Inserts
    into the destination playlist before removing from source to prevent video
    loss, and wraps `insert` and `remove` separately so `estimatedQuotaUsed`
    counts spent units accurately (`insertedCount * 50 + removedCount * 50`).
    If `insert` succeeds and `remove` fails, the item is recorded in
    `partialFailures` and surfaced with a duplicate-risk warning.
  - **Trash Destination:** Supports a 'Trash' action that removes matching
    videos from source without adding them anywhere else (50 units/video),
    requiring only `item.id` so unavailable entries missing `videoId` can still
    be removed.
  - **Error Differentiation:** Distinguishes item-level failures
    (`reason = 'item_errors'`), `time_limit_reached`, `quota_exceeded`, and
    `batch_cap_reached` so outcomes are surfaced transparently in the dialog.
  - **History Bypass:** Out-of-band reorganizing bypasses the `History` sheet to
    avoid polluting the inbox prediction model.

## Future Plans

- Continued monitoring of quota usage.
- Refinement of the prediction logic if requested.
