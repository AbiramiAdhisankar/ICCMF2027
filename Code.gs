/**
 * ICCMF 2027 - Google Apps Script Backend
 * Handles online registrations, manuscript/abstract uploads (Drive + Sheet),
 * and contact inquiries from index.html.
 */

const DRIVE_FOLDER_ID = "1A4pYH22bv0VtVkWkbcP7I0wq6-3Ca1hp";

const SHEET_CONFIG = {
  registration: {
    tabName: "Registrations",
    headers: [
      "Timestamp",
      "Full Name",
      "Email",
      "Mobile Number",
      "Institution/Organization",
      "Registration Category",
      "Transaction/UTR Reference No."
    ]
  },
  paper_submission: {
    tabName: "Paper_Submissions",
    headers: [
      "Timestamp",
      "Submission Type",
      "Paper Title",
      "Conference Track",
      "Corresponding Author",
      "Author Email",
      "File Name",
      "Google Drive File Link"
    ]
  },
  contact_inquiry: {
    tabName: "Inquiries",
    headers: [
      "Timestamp",
      "Name",
      "Email",
      "Phone Number",
      "Category",
      "Message"
    ]
  }
};

/**
 * Health check endpoint for browser verification.
 */
function doGet() {
  return createJsonResponse("success", "ICCMF 2027 Web App is active.");
}

/**
 * Run this once inside the Apps Script editor to authorize Drive & Sheet access
 * and verify the target Drive folder is reachable.
 */
function testDriveFolder() {
  const folderId = extractDriveFolderId(DRIVE_FOLDER_ID);
  const folder = DriveApp.getFolderById(folderId);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Logger.log("Folder OK: " + folder.getName() + " (" + folder.getId() + ")");
  Logger.log("Sheet OK: " + ss.getName());
}

/**
 * Handles POST requests from #modalRegisterForm, #modalPaperForm, and #contactForm.
 */
function doPost(e) {
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(30000);

    if (!e || !e.postData || !e.postData.contents) {
      return createJsonResponse("error", "Empty request payload received.");
    }

    const data = JSON.parse(e.postData.contents);
    const formType = data.formType;
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const istTimestamp = Utilities.formatDate(new Date(), "Asia/Kolkata", "yyyy-MM-dd HH:mm:ss");

    if (formType === "registration") {
      const cfg = SHEET_CONFIG.registration;
      const sheet = getOrCreateSheet(ss, cfg.tabName, cfg.headers);

      sheet.appendRow([
        istTimestamp,
        data.fullName || "",
        data.email || "",
        data.mobile || "",
        data.institution || "",
        data.category || "",
        data.transactionRef || ""
      ]);

      return createJsonResponse("success", "Your registration and payment reference have been recorded.");
    }

    if (formType === "paper_submission") {
      if (!data.fileData || !data.fileName) {
        return createJsonResponse("error", "Please attach a valid manuscript file.");
      }

      const folderId = extractDriveFolderId(DRIVE_FOLDER_ID);
      if (!folderId) {
        return createJsonResponse("error", "Google Drive folder ID is not configured in Code.gs.");
      }

      const datePrefix = Utilities.formatDate(new Date(), "Asia/Kolkata", "yyyy-MM-dd");
      const safeAuthor = sanitizeSegment(data.correspondingAuthor || "Author", "Author");
      const safeOriginalName = sanitizeFileName(data.fileName);
      const renamedFileName = datePrefix + "_" + safeAuthor + "_" + safeOriginalName;

      const base64Data = data.fileData.indexOf(",") !== -1 ? data.fileData.split(",")[1] : data.fileData;
      const decodedBytes = Utilities.base64Decode(base64Data);
      const mimeType = data.mimeType || "application/octet-stream";
      const fileBlob = Utilities.newBlob(decodedBytes, mimeType, renamedFileName);

      let folder;
      try {
        folder = DriveApp.getFolderById(folderId);
      } catch (folderErr) {
        return createJsonResponse(
          "error",
          "Cannot access Drive folder (" + folderId + "). Verify the ID and ensure this Apps Script account has Editor access."
        );
      }
      const savedFile = folder.createFile(fileBlob);
      const driveFileUrl = savedFile.getUrl();

      const cfg = SHEET_CONFIG.paper_submission;
      const sheet = getOrCreateSheet(ss, cfg.tabName, cfg.headers);

      sheet.appendRow([
        istTimestamp,
        data.submissionType || "",
        data.paperTitle || "",
        data.conferenceTrack || "",
        data.correspondingAuthor || "",
        data.authorEmail || "",
        renamedFileName,
        driveFileUrl
      ]);

      return createJsonResponse("success", "Your manuscript has been uploaded and recorded successfully.");
    }

    if (formType === "contact_inquiry") {
      const cfg = SHEET_CONFIG.contact_inquiry;
      const sheet = getOrCreateSheet(ss, cfg.tabName, cfg.headers);

      sheet.appendRow([
        istTimestamp,
        data.name || "",
        data.email || "",
        data.phone || "",
        data.category || "",
        data.message || ""
      ]);

      return createJsonResponse("success", "Your inquiry has been submitted to the organizing team.");
    }

    return createJsonResponse("error", "Unsupported formType: " + formType);
  } catch (err) {
    return createJsonResponse("error", err && err.message ? err.message : "Server error while processing submission.");
  } finally {
    lock.releaseLock();
  }
}

/**
 * Gets a sheet tab by name, or creates it with formatted header row if missing.
 */
function getOrCreateSheet(ss, tabName, headers) {
  let sheet = ss.getSheetByName(tabName);
  if (!sheet) {
    sheet = ss.insertSheet(tabName);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold");
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/**
 * Extracts a clean Google Drive Folder ID from a raw ID or full Drive URL.
 */
function extractDriveFolderId(rawValue) {
  const trimmed = String(rawValue || "").trim();
  if (!trimmed || trimmed === "YOUR_GOOGLE_DRIVE_FOLDER_ID") {
    return "";
  }
  const urlMatch = trimmed.match(/\/folders\/([a-zA-Z0-9_-]+)/);
  if (urlMatch) {
    return urlMatch[1];
  }
  return trimmed.split(/[?#]/)[0].trim();
}

/**
 * Sanitizes author name segments for clean Drive filenames.
 */
function sanitizeSegment(value, fallback) {
  const cleaned = String(value).trim().replace(/[^a-zA-Z0-9]+/g, "_").replace(/^_+|_+$/g, "");
  return cleaned || fallback;
}

/**
 * Preserves extension while stripping unsafe filename characters.
 */
function sanitizeFileName(fileName) {
  const cleaned = String(fileName).trim().replace(/[^a-zA-Z0-9._-]+/g, "_").replace(/^_+|_+$/g, "");
  return cleaned || "manuscript";
}

/**
 * Builds a standard JSON response via ContentService.
 */
function createJsonResponse(status, message) {
  return ContentService
    .createTextOutput(JSON.stringify({ status: status, message: message }))
    .setMimeType(ContentService.MimeType.JSON);
}
