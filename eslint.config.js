const pluginGoogleappsscript = require("eslint-plugin-googleappsscript");
const js = require("@eslint/js");
const html = require("eslint-plugin-html");

module.exports = [
  js.configs.recommended,
  {
    ignores: ["eslint.config.js"]
  },
  {
    files: ["*.js"],
    languageOptions: {
      ecmaVersion: 2022,
      globals: {
        ...pluginGoogleappsscript.environments.googleappsscript.globals,
        SHEET_SETTINGS: "readonly",
        SHEET_VIDEOS: "readonly",
        SHEET_HISTORY: "readonly",
        isQuotaExceededError: "readonly",
        getSettingsData: "readonly",
        refreshPlaylistConfig: "readonly",
        buildPredictionModel: "readonly",
        getAllSubscriptions: "readonly",
        parseDuration: "readonly",
        predictPlaylist: "readonly",
        escapeFormula: "readonly",
        addToPlaylist: "readonly",
        getSettingValue: "readonly",
        setSettingValues: "readonly",
        setSettingValue: "readonly",
        getDeleteRanges: "readonly",
        DESTINATION_TRASH: "readonly",
        showMoveByChannelDialog: "readonly",
        getUserPlaylists: "readonly",
        aggregateChannelsFromPlaylistItems: "readonly",
        filterPlaylistItemsToMove: "readonly",
        getSourcePlaylistChannels: "readonly",
        moveVideosByChannel: "readonly",
        formatMaintenanceWindow: "readonly",
        formatFetchErrorAlert: "readonly",
        DEDUPLICATE_DEFAULT_BATCH_CAP: "readonly",
        DEDUPLICATE_MAX_BATCH_CAP: "readonly",
        DEDUPLICATE_MAX_EXECUTION_MS: "readonly",
        DEDUPLICATE_QUOTA_COST_PER_REMOVAL: "readonly",
        normalizeDeduplicateBatchCap: "readonly",
        scanPlaylistForDuplicates: "readonly",
        previewPlaylistDuplicates: "readonly",
        module: "readonly"
      }
    },
    plugins: {
      googleappsscript: pluginGoogleappsscript
    },
    rules: {
      "no-var": "error",
      "prefer-const": "error",
      "no-unused-vars": [
        "error",
        {
          "vars": "local",
          "args": "after-used",
          "varsIgnorePattern": "^(_|onOpen|checkNewVideos|processSelectedVideos|showDeduplicateDialog|getPlaylistNames|deduplicatePlaylist|DEDUPLICATE_DEFAULT_BATCH_CAP|DEDUPLICATE_MAX_BATCH_CAP|DEDUPLICATE_MAX_EXECUTION_MS|DEDUPLICATE_QUOTA_COST_PER_REMOVAL|normalizeDeduplicateBatchCap|scanPlaylistForDuplicates|previewPlaylistDuplicates|getSettingsData|refreshPlaylistConfig|addToPlaylist|getAllSubscriptions|parseDuration|escapeFormula|getSettingValue|setSettingValues|setSettingValue|buildPredictionModel|predictPlaylist|getDurationBucket|getKeywords|SHEET_VIDEOS|SHEET_SETTINGS|SHEET_HISTORY|isQuotaExceededError|getDeleteRanges|DESTINATION_TRASH|showMoveByChannelDialog|getUserPlaylists|aggregateChannelsFromPlaylistItems|filterPlaylistItemsToMove|getSourcePlaylistChannels|moveVideosByChannel|formatMaintenanceWindow|formatFetchErrorAlert)$",
          "argsIgnorePattern": "^_"
        }
      ],
      "no-undef": "error"
    }
  },
  {
    files: ["tests/**/*.js"],
    languageOptions: {
      ecmaVersion: 2022,
      globals: {
        require: "readonly",
        module: "readonly",
        describe: "readonly",
        it: "readonly",
        expect: "readonly",
        beforeEach: "readonly",
        afterEach: "readonly",
        jest: "readonly",
        global: "readonly",
        console: "readonly"
      }
    },
    rules: {
      "no-var": "error",
      "prefer-const": "error",
      "no-unused-vars": [
        "error",
        {
          "vars": "local",
          "args": "after-used",
          "argsIgnorePattern": "^_"
        }
      ],
      "no-undef": "error"
    }
  },
  {
    files: ["*.html"],
    plugins: {
      html
    },
    languageOptions: {
      ecmaVersion: 2022,
      sourceType: "script",
      globals: {
        document: "readonly",
        window: "readonly",
        confirm: "readonly",
        alert: "readonly",
        console: "readonly",
        setTimeout: "readonly",
        clearTimeout: "readonly",
        google: "readonly"
      }
    },
    rules: {
      "no-var": "error",
      "prefer-const": "error",
      "no-unused-vars": [
        "error",
        {
          "vars": "local",
          "args": "after-used",
          "argsIgnorePattern": "^_"
        }
      ],
      "no-undef": "error"
    }
  }
];
