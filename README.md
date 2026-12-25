# 📺 YouTube Smart Inbox & Playlist Sorter

A Google Sheets and Google Apps Script tool that transforms how you manage your
YouTube subscriptions.

Instead of relying on YouTube's default subscription feed, this tool pulls
your new videos into a dedicated "Inbox" spreadsheet using RSS (saving API
quota). It then uses a lightweight, built-in prediction model to
automatically suggest which playlist each video belongs in based on your
past viewing habits.

## ✨ Key Features

* **📬 The "Inbox" Workflow:** Review all new videos from your subscriptions in
  a clean, spreadsheet-based inbox.
* **🧠 Smart AI Suggestions:** The script learns from your history. It analyzes
  the Channel, Video Duration, and Title Keywords to predict your preferred
  playlist (or if you usually skip that type of content).
* **⌨️ Keyboard Optimized:** Designed for rapid processing. Use Sheets'
  built-in autocomplete to assign playlists without ever touching your mouse.
* **🛡️ Quota Protection:** Moving videos via the YouTube API is expensive.
  This script includes a "Quota Brake" that automatically stops processing at
  190 videos to prevent 24-hour API bans.
* **🧹 Self-Cleaning:** Automatically trims your processing history to the most
  recent 2,000 rows to ensure the prediction model stays fast and relevant to
  your current tastes.
* **🆓 100% Free & Private:** Runs entirely inside your personal Google Drive.
  No external servers, no third-party machine learning APIs, and no
  subscription fees.

---

## 🚀 Setup & Installation

Because this tool relies on a specific spreadsheet structure, the easiest way
to install it is to copy the template.

### Step 1: Ensure You Have a YouTube Channel

To use the YouTube Data API to manage playlists and subscriptions, your Google
Account must have an active YouTube channel linked to it. If you only have a
standard Gmail account and have never created a channel, the API will fail to
fetch your data.

1. Go to [YouTube.com](https://www.youtube.com).
2. Click your profile picture in the top right.
3. Click **Create a channel** and follow the prompts. (You do not need to upload
   any videos).

### Step 2: Copy the Spreadsheet

1. Open the [Template Google Sheet](https://docs.google.com/spreadsheets/d/1vViZ_4MIZoRzacQDzLJWmu8a3gmoNdFvmgKgU_jBqwU/copy)
2. Accept the prompts and save it to whatever location you desire on your Google
   Drive.

### Step 3: Update the Code with the Latest Versions from the Repository

1. In your new spreadsheet, click **Extensions > Apps Script**.
2. Open the following files and paste the code from this repository into them:
* `Main.gs`
* `Workflow_Fetch.gs`
* `Workflow_Process.gs`
* `Workflow_Predict.gs`
* `Workflow_Deduplicate.gs`
* `Workflow_MoveByChannel.gs`
* `Library.gs`

*(Note: The source files in this repository end in `.js`, but within the
Google Apps Script web editor, they must be created with `.gs` extensions.
Just copy the contents of the corresponding `.js` files.)*

3. **Important for UI:** You must also create **HTML** files for the dialogs:
   * Click the **+** icon in the Apps Script editor and select **HTML**.
   * Create `Dialog_Deduplicate` and paste the contents of
     `Dialog_Deduplicate.html`.
   * Create `Dialog_MoveByChannel` and paste the contents of
     `Dialog_MoveByChannel.html`.

4. **Important:** Click the **Save** icon (disk) at the top.

### Step 4: Enable the YouTube API

1. Still in the Apps Script editor, look at the left sidebar and click the **+**
   next to **Services**.
2. Scroll down and select **YouTube Data API v3**.
3. Click **Add**.

---

## 📖 How to Use

### 1. Configure Settings

Open the **Settings** tab in your spreadsheet. All settings are dynamically
parsed by looking up their labels in Column A:
* **Playlists:** Located by searching Columns A and B for the table headers
  `"Playlist Name"` and `"Playlist ID"`. Beneath these headers, type the exact
  names of the YouTube playlists you want to use (e.g., "Watch Next",
  "Podcasts"). *The script automatically finds and saves their hidden IDs the
  first time it runs.*
  *(Note: The YouTube Data API v3 does not expose or permit third-party
  modification of the built-in "Watch Later" playlist, so you should use custom
  playlists like "Watch Next" or "To Watch" instead.)*
* **Last Run Time:** Specifies the date/time threshold to fetch videos from
  (format: `YYYY-MM-DDTHH:MM:SS` or `YYYY-MM-DD HH:MM:SS` in Column B). If
  left blank, the script defaults to fetching videos from exactly one week ago.
* **Last Subscription Count (Automatic):** Stores the number of subscriptions
  from the last successful run. This acts as a safety guardrail baseline: if a
  subsequent fetch returns a count that differs by more than 10, the script
  prompts you for confirmation before proceeding to prevent silent API
  failures.
* **Prediction Weights (Optional):** Controls the relative weights of the AI
  prediction model factors (in Column B). If these settings do not exist yet,
  the script automatically initializes them:
  * **Weight: Channel** (default: `1.5`): The weight given to the overall
    playlist history of the channel.
  * **Weight: Keyword** (default: `2.0`): The weight given to matching title
    keywords (per keyword matched).
  * **Weight: Duration** (default: `0.5`): The weight given to the video's
    duration category ('short', 'medium', or 'long').

### 🧠 Tuning the Prediction Model

The Inbox prediction system assigns a score to each playlist based on the
history of the video's channel, duration, and title keywords. The playlist with
the highest score wins (as long as it exceeds a confidence threshold).

You can easily adjust these weights in the **Settings** tab to change the
sorting behavior:

* **Weight: Channel (Default: `1.5`)**:
  * **What it means**: The general tendency of a channel's videos to go to a
    specific playlist. If Channel One has 90% of its videos sent to Playlist A,
    this represents a strong channel-level default.
  * **When to increase**: If you want a channel's overall default history to
    almost always override keyword matches or duration.
* **Weight: Keyword (Default: `2.0`)**:
  * **What it means**: The predictive power of specific words in the title. For
    example, if videos from Channel One with the keyword "foobar" in their title
    always go to Playlist B, matching that keyword adds this score.
  * **When to increase**: If you want specific keywords (like series names,
    e.g. "Podcast", "Tutorial", "Review") to easily override the channel's
    general default playlist.
* **Weight: Duration (Default: `0.5`)**:
  * **What it means**: The tendency of videos of a certain length (short
    `<= 3m`, medium `> 3m - 10m`, long `> 10m`) to go to a specific playlist.
    For example, sorting short videos to "Shorts" and long videos to "Read
    Later".
  * **When to increase**: If you want video length to be a strong factor in
    sorting.

#### Adjusting Scenarios:
* **"Keyword matches aren't overriding the channel default"**: Keep
  `Weight: Keyword` higher than `Weight: Channel` (e.g. Keyword: `2.0`,
  Channel: `1.5`). This allows a recurring keyword match to outscore the channel
  default.
* **"Sort strictly by channel"**: Set `Weight: Channel` high (e.g. `5.0`) and
  set others to `0`. This forces the tool to only sort based on the channel's
  dominant playlist in history.

### 2. Fetch New Videos

Click the custom menu at the top of the sheet: **YouTube Tools > Check New
Videos**.

* *Note on First Run: Google will show a warning saying "Google hasn’t verified
  this app." This is normal for personal scripts. Click **Advanced > Go to
  [Project Name] (unsafe)** to grant your script permission to manage your
  YouTube account.*

### 3. Triage Your Inbox

Go to the **Videos** tab. The script will highlight its suggestions in yellow.
Initially, nothing will be suggested, but this will improve over time.

* Press `Enter` to accept a suggestion.
* Type a new playlist name to override it.
* **Leave the cell blank** if you don't want to watch the video. (The script
  will learn that you "Discard" this type of content).

### 4. Process and Move

Click **YouTube Tools > Process Selected**.
The script will move the videos to your YouTube playlists, log your choices to
the **History** tab (to train the AI for next time), and clear your inbox.

### 5. Clean Up Your Playlists (Optional)

Over time, you might accidentally add the same video to a playlist more than
once. Click **YouTube Tools > Remove Duplicates**. Select a playlist from the
dropdown, and the script will find and remove any duplicate videos from that
playlist.

### 6. Move Videos by Channel (Optional)

If you have videos in a playlist that you want to reorganize into another
playlist by channel/creator:
1. Click **YouTube Tools > Move Videos by Channel**.
2. Select any source playlist owned by your account and click **Scan Channels**.
3. View the list of channels and their video counts, and select one or more
   channels to move.
4. Select a destination playlist (or the special **🗑️ Trash** option to remove
   videos from the source playlist without adding them anywhere else) and an
   optional batch size cap (default: 50 videos).
5. The tool computes the estimated API quota cost:
   * Moving to another playlist costs **100 units/video** (50 to add + 50 to
     delete).
   * Moving to Trash costs **50 units/video** (50 to delete from source only).
6. Click **Move Videos** (or **Move to Trash**). If the batch size cap is
   reached or quota runs out, the tool reports how many videos were moved and
   how many remain in the source playlist.
*(Note: Reorganizing videos via this tool bypasses the History tab to keep your
inbox AI prediction model unaffected.)*

---

## ⚠️ Known Limitations & Quotas

The YouTube Data API provides a free quota of **10,000 units per day**.

* Fetching your subscriptions via RSS costs **0 units**.
* Fetching video durations costs **1 unit** per 50 videos.
* Adding a video to a playlist costs **50 units**.
* Moving a video between playlists costs **100 units** (50 to add to
  destination + 50 to delete from source).
* Moving a video to Trash costs **50 units** (50 to delete from source only).

Because adding videos is so "expensive," **you can only process approximately
200 videos per day.** To protect your account from being locked out, this
script has a built-in safety brake that will stop processing at **190 videos**.
Similarly, the "Move Videos by Channel" feature enforces batch caps and quota
warnings to prevent unexpected quota exhaustion. If you hit your daily limit,
simply wait until the quota resets the next day.

### Overnight Maintenance Window

YouTube's servers routinely undergo maintenance and temporary slowdowns during
the late evening and overnight hours (roughly 8 PM to 7 AM ET). If you run
**Check New Videos** during this window and see a message that YouTube's servers
are temporarily down, do not worry—nothing is broken, and no videos are missed.
Simply try checking again in the morning.

---

## 📝 License

This project is open-source and available under the MIT License. Feel free to
fork, modify, and improve it!

---

## 💻 Local Development & Contributing

For developers who want to contribute to the codebase or run it locally:

1. Clone the repository and install the Node.js dependencies:
   ```bash
   npm install
   ```
2. **Unit Tests:** Execute pure logic tests across all workflows and helpers:
   ```bash
   npm test
   ```
3. **Linting:** We enforce strict code quality using ESLint. Before submitting a
   pull request, ensure your code passes the linter:
   ```bash
   npm run lint
   ```
4. **Deployment:** Code is managed using `clasp`. Changes pushed to the `main`
   branch are automatically deployed via a GitHub Action. Make sure to set up
   the appropriate secrets for tokens, etc. in the GitHub repo.
