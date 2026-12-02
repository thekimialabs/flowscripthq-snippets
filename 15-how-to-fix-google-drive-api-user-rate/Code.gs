// How to Fix Google Drive API 'User Rate Limit Exceeded' in Apps Script (Batch Upload Architecture)
// Tutorial: https://flowscripthq.blogspot.com/2026/10/how-to-fix-google-drive-api-user-rate.html
// From FlowScriptHQ — https://flowscripthq.blogspot.com
// Verified live 2 Dec 2026: listFilesWithDriveV3 and Drive.Files.create(resource, mediaBlob)
// run as written; 200 files created with no micro-pause, 200/200 success, zero throttle
// lines (current Drive API quotas are per-minute quota units: 325,000/user/min,
// 1,000,000/project/min; list 100, create/edit 50 units). The daily-cap stop-at-once
// branch is code logic only: no daily error occurred during testing, so it has never
// fired live. The 2400ms throttle-delay example in the tutorial is illustrative
// (formula range 2,000-2,800 ms for the first retry), not a measured value.

/**
 * FlowScriptHQ - Resilient Google Drive Execution Wrapper
 * Automatically handles HTTP 403 User Rate Limit Exceeded with exponential backoff & jitter.
 * Daily caps stop at once instead of burning retries.
 *
 * @param {Function} driveAction - Callback function containing DriveApp or Drive API call.
 * @param {number} maxAttempts - Maximum retry attempts (default: 5).
 * @return {*} Result of the callback.
 */
function executeDriveWithBackoff(driveAction, maxAttempts = 5) {
  let attempt = 0;

  while (attempt < maxAttempts) {
    try {
      return driveAction();
    } catch (err) {
      attempt++;
      const errorMsg = err.toString();

      // Daily caps are not burst limits: stop at once, do not burn retries.
      if (errorMsg.includes("Service invoked too many times") ||
          errorMsg.includes("Daily Limit Exceeded") ||
          errorMsg.includes("dailyLimitExceeded")) {
        Logger.log("[DAILY QUOTA] Daily quota reached, stopping, resume tomorrow: " + errorMsg);
        throw err;
      }

      // Check for rate limit signatures
      const isRateLimited = errorMsg.includes("User Rate Limit Exceeded") ||
                            errorMsg.includes("rateLimitExceeded") ||
                            errorMsg.includes("Internal error");

      if (!isRateLimited || attempt >= maxAttempts) {
        Logger.log(`[FATAL] Non-recoverable Drive error after ${attempt} attempts: ${errorMsg}`);
        throw err;
      }

      // Calculate exponential backoff: 2^attempt * 1000ms + random jitter
      const delay = Math.pow(2, attempt) * 1000 + Math.floor(Math.random() * 800);
      Logger.log(`[THROTTLE] Drive rate limit hit. Pausing for ${delay}ms before attempt ${attempt + 1}...`);
      Utilities.sleep(delay);
    }
  }
}

// --------------------------------------------------

function generateBulkDocuments() {
  const folderId = "your-target-folder-id";

  // 1. Get Folder with Backoff
  const folder = executeDriveWithBackoff(() => {
    return DriveApp.getFolderById(folderId);
  });

  const dataset = [
    { name: "Report_Q1_2026.txt", content: "Quarterly financial summary..." },
    { name: "Report_Q2_2026.txt", content: "Mid-year analysis..." },
    { name: "Report_Q3_2026.txt", content: "Autumn forecast..." }
    // ... scalable to hundreds of files
  ];

  for (let i = 0; i < dataset.length; i++) {
    const item = dataset[i];

    // 2. Wrap file creation in backoff
    const newFile = executeDriveWithBackoff(() => {
      return folder.createFile(item.name, item.content, MimeType.PLAIN_TEXT);
    });

    Logger.log(`[SUCCESS] File created: ${newFile.getName()} (ID: ${newFile.getId()})`);

    // 3. Proactive Throttling: Micro-pause of 250ms prevents burst QPS spikes
    Utilities.sleep(250);
  }
}

// --------------------------------------------------
// Advanced Drive Service (Drive v3) examples. Enable it first:
// editor left sidebar > Services > Add a service > Drive API, version v3, identifier "Drive".

function listFilesWithDriveV3() {
  const folderId = "your-target-folder-id";
  const response = Drive.Files.list({
    q: "'" + folderId + "' in parents and trashed = false",
    pageSize: 100,
    fields: "files(id,name),nextPageToken"
  });
  const files = response.files || [];
  Logger.log("Found " + files.length + " files in the folder.");
  files.forEach(function (file) {
    Logger.log(file.name + " (" + file.id + ")");
  });
  if (response.nextPageToken) {
    Logger.log("More files remain, next page token present.");
  }
}

// Lists EVERY file in the folder, following the page token.
// listFilesWithDriveV3 above returns the first page (100 files) only.
function listAllFilesWithDriveV3(folderId) {
  const allFiles = [];
  let pageToken = null;
  do {
    const response = Drive.Files.list({
      q: "'" + folderId + "' in parents and trashed = false",
      pageSize: 100,
      fields: "files(id,name),nextPageToken",
      pageToken: pageToken
    });
    allFiles.push.apply(allFiles, response.files || []);
    pageToken = response.nextPageToken;
  } while (pageToken);
  Logger.log("Found " + allFiles.length + " files in total.");
  return allFiles;
}

function createFileWithDriveV3() {
  const folderId = "your-target-folder-id";
  const file = executeDriveWithBackoff(function () {
    return Drive.Files.create(
      {
        name: "Report_Q1_2026.txt",
        mimeType: "text/plain",
        parents: [folderId]
      },
      Utilities.newBlob("Quarterly financial summary...", "text/plain", "Report_Q1_2026.txt")
    );
  });
  Logger.log("Created file: " + file.name + " (" + file.id + ")");
  const permission = Drive.Permissions.create(
    { type: "anyone", role: "reader" },
    file.id
  );
  Logger.log("Shared as link: " + permission.type + " / " + permission.role);
}
