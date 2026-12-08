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
      "Participation Mode",
      "Track Selected",
      "Transaction/UTR Reference No.",
      "Payment Screenshot File Name",
      "Payment Screenshot Link",
      "Payment Screenshot File ID",
      "Status"
    ]
  },
  paper_submission: {
    tabName: "Paper_Submissions",
    headers: [
      "Timestamp",
      "Submission Type",
      "Paper Title",
      "Conference Track",
      "Presentation Mode",
      "Corresponding Author",
      "Author Email",
      "File Name",
      "Google Drive File Link",
      "Google Drive File ID",
      "Status"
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
      if (!data.paymentFileData || !data.paymentFileName) {
        return createJsonResponse("error", "Please upload the payment screenshot of the amount paid.");
      }

      const datePrefix = Utilities.formatDate(new Date(), "Asia/Kolkata", "yyyy-MM-dd");
      const safeParticipant = sanitizeSegment(data.fullName || "Participant", "Participant");
      const safeOriginalName = sanitizeFileName(data.paymentFileName);
      const renamedFileName = datePrefix + "_PAYMENT_" + safeParticipant + "_" + safeOriginalName;
      const savedPayment = saveBase64FileToDrive_(
        data.paymentFileData,
        renamedFileName,
        data.paymentMimeType || "application/octet-stream"
      );
      if (savedPayment.error) {
        return createJsonResponse("error", savedPayment.error);
      }

      const cfg = SHEET_CONFIG.registration;
      const sheet = getOrCreateSheet(ss, cfg.tabName, cfg.headers);
      const cleanEmail = String(data.email || "").trim();
      const normalizedEmail = cleanEmail.toLowerCase();
      const match = normalizedEmail ? findMatchingRowByNormalizedEmail(sheet, 2, normalizedEmail) : null;

      const rowValues = [
        istTimestamp,
        data.fullName || "",
        cleanEmail,
        data.mobile || "",
        data.institution || "",
        data.category || "",
        data.participationMode || "",
        data.conferenceTrack || "",
        data.transactionRef || "",
        renamedFileName,
        savedPayment.url,
        savedPayment.id,
        match ? "Updated" : "Submitted"
      ];

      if (match) {
        const oldFileId = String(match.rowValues[11] || "").trim() || extractDriveFileIdFromUrl(match.rowValues[10]);
        if (oldFileId) {
          try {
            DriveApp.getFileById(oldFileId).setTrashed(true);
          } catch (trashErr) {
            // Previous file may already be deleted or inaccessible; continue updating the row.
          }
        }
        sheet.getRange(match.rowNumber, 1, 1, rowValues.length).setValues([rowValues]);
        return createJsonResponse("success", "Your existing registration details and payment screenshot have been updated.", { action: "updated" });
      }

      sheet.appendRow(rowValues);
      return createJsonResponse("success", "Your registration, payment reference, and screenshot have been recorded.", { action: "created" });
    }

    if (formType === "paper_submission") {
      if (!data.fileData || !data.fileName) {
        return createJsonResponse("error", "Please attach a valid manuscript file.");
      }

      const datePrefix = Utilities.formatDate(new Date(), "Asia/Kolkata", "yyyy-MM-dd");
      const safeAuthor = sanitizeSegment(data.correspondingAuthor || "Author", "Author");
      const safeOriginalName = sanitizeFileName(data.fileName);
      const renamedFileName = datePrefix + "_" + safeAuthor + "_" + safeOriginalName;
      const savedManuscript = saveBase64FileToDrive_(
        data.fileData,
        renamedFileName,
        data.mimeType || "application/octet-stream"
      );
      if (savedManuscript.error) {
        return createJsonResponse("error", savedManuscript.error);
      }
      const driveFileUrl = savedManuscript.url;
      const driveFileId = savedManuscript.id;

      const cfg = SHEET_CONFIG.paper_submission;
      const sheet = getOrCreateSheet(ss, cfg.tabName, cfg.headers);
      const cleanAuthorEmail = String(data.authorEmail || "").trim();
      const normalizedAuthorEmail = cleanAuthorEmail.toLowerCase();
      const match = normalizedAuthorEmail ? findMatchingRowByNormalizedEmail(sheet, 6, normalizedAuthorEmail) : null;

      const rowValues = [
        istTimestamp,
        data.submissionType || "",
        data.paperTitle || "",
        data.conferenceTrack || "",
        data.presentationMode || "",
        data.correspondingAuthor || "",
        cleanAuthorEmail,
        renamedFileName,
        driveFileUrl,
        driveFileId,
        match ? "Updated" : "Submitted"
      ];

      if (match) {
        const oldFileId = String(match.rowValues[9] || "").trim() || extractDriveFileIdFromUrl(match.rowValues[8]);
        if (oldFileId) {
          try {
            DriveApp.getFileById(oldFileId).setTrashed(true);
          } catch (trashErr) {
            // Previous file may already be deleted or inaccessible; continue updating the row.
          }
        }

        sheet.getRange(match.rowNumber, 1, 1, rowValues.length).setValues([rowValues]);
        return createJsonResponse("success", "Your manuscript has been updated and the previous file was replaced.", { action: "updated" });
      }

      sheet.appendRow(rowValues);
      return createJsonResponse("success", "Your manuscript has been uploaded and recorded successfully.", { action: "created" });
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
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}

/**
 * Gets a sheet tab by name, creates it with headers if missing,
 * and appends any newly added schema columns to an existing header row.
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
    return sheet;
  }

  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const existingHeaders = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  for (let i = 0; i < headers.length; i++) {
    if (i >= existingHeaders.length || !String(existingHeaders[i] || "").trim()) {
      sheet.getRange(1, i + 1).setValue(headers[i]).setFontWeight("bold");
    }
  }
  return sheet;
}

/**
 * Scans data rows for an exact match against a normalized lowercase email column.
 */
function findMatchingRowByNormalizedEmail(sheet, emailColIdx, normalizedEmail) {
  if (sheet.getLastRow() <= 1 || !normalizedEmail) {
    return null;
  }
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    const rowEmail = String(values[i][emailColIdx] || "").trim().toLowerCase();
    if (rowEmail && rowEmail === normalizedEmail) {
      return { rowNumber: i + 1, rowValues: values[i] };
    }
  }
  return null;
}

/**
 * Extracts a Google Drive File ID from a Drive URL when an older row lacks the ID column.
 */
function extractDriveFileIdFromUrl(url) {
  const str = String(url || "").trim();
  const match = str.match(/\/d\/([a-zA-Z0-9_-]+)/) || str.match(/[?&]id=([a-zA-Z0-9_-]+)/);
  return match ? match[1] : "";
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
 * Decodes a base64 upload and stores it in the configured Google Drive folder.
 */
function saveBase64FileToDrive_(fileData, renamedFileName, mimeType) {
  const folderId = extractDriveFolderId(DRIVE_FOLDER_ID);
  if (!folderId) {
    return { error: "Google Drive folder ID is not configured in Code.gs." };
  }

  const base64Data = fileData.indexOf(",") !== -1 ? fileData.split(",")[1] : fileData;
  const decodedBytes = Utilities.base64Decode(base64Data);
  const fileBlob = Utilities.newBlob(decodedBytes, mimeType || "application/octet-stream", renamedFileName);

  let folder;
  try {
    folder = DriveApp.getFolderById(folderId);
  } catch (folderErr) {
    return {
      error: "Cannot access Drive folder (" + folderId + "). Verify the ID and ensure this Apps Script account has Editor access."
    };
  }

  const savedFile = folder.createFile(fileBlob);
  return {
    url: savedFile.getUrl(),
    id: savedFile.getId()
  };
}

/**
 * Builds a standard JSON response via ContentService.
 */
function createJsonResponse(status, message, extraFields) {
  const body = Object.assign({ status: status, message: message }, extraFields || {});
  return ContentService
    .createTextOutput(JSON.stringify(body))
    .setMimeType(ContentService.MimeType.JSON);
}
