// This is the updated Google Apps Script backend for Quantum Tutoring.
// It now handles public registrations, admin panel data retrieval/management,
// and a new Announcements feature.

// IMPORTANT: Replace the placeholder with a strong, secret key.
const ADMIN_SECRET_KEY = 'Welcome2quantut';

// IMPORTANT: Replace with the ID of your Google Spreadsheet.
const SPREADSHEET_ID = '19zvJM5ssf3m2XwvXcmteQJamXmncMrrD87ebdaWQzwY';
const Folder_ID = '1fAGEGP3A5zhYheYcgctiWTaMMHJwMzcZ';

// IMPORTANT: Add the emails of all administrators who need access to CVs/Certificates.
const ADMIN_EMAILS = ['danielmasresha04@gmail.com', 'danielmasresha88@gmail.com', 'danielmasresha4@gmail.com'];

// This function handles all incoming web requests (both POST and GET).
function doGet(e) {
    // Handles requests from the public front-end to get announcements.
    if (e.parameter.action === 'getAnnouncements') {
        return getAnnouncements();
    }

    // Admin dashboard data retrieval.
    if (e.parameter.action === 'getAllData' && e.parameter.secretKey === ADMIN_SECRET_KEY) {
        return getAllData();
    }

    // Admin dashboard data retrieval.
    if (e.parameter.action === 'getAllAssignments' && e.parameter.secretKey === ADMIN_SECRET_KEY) {
        return getAllAssignments();
    }

    // Return a clear error message for other GET requests.
    return ContentService.createTextOutput(JSON.stringify({ success: false, message: "Invalid GET request." }))
        .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
    var lock = LockService.getScriptLock();
    lock.waitLock(30000);

    try {
        const action = e.parameter.action;

        // --- Public form submission logic ---
        if (action === "student" || action === "tutor") {
            return handlePublicFormSubmit(e);
        }

        // --- Admin panel actions, requiring the secret key ---
        if (e.parameter.secretKey !== ADMIN_SECRET_KEY) {
            return ContentService.createTextOutput(JSON.stringify({ success: false, message: 'Unauthorized access.' })).setMimeType(ContentService.MimeType.JSON);
        }

        switch (action) {
            case 'postAnnouncement':
                return postAnnouncement(e.parameter.title, e.parameter.message, e.parameter.audience);
            case 'deleteAnnouncement':
                return deleteAnnouncement(e.parameter.announcementId);
            case 'deleteRecord':
                return deleteRecord(e.parameter.recordId, e.parameter.recordType);
            case 'editRecord':
                return editRecord(e.parameter.recordId, e.parameter.recordType, e.parameter.header, e.parameter.newValue);
            case 'updateStatus':
                return updateRecordStatus(e.parameter.recordId, e.parameter.newStatus);
            case 'getAssignments':
                return getAssignments(e.parameter.recordId, e.parameter.recordType);
            case 'assignTutorAndSubject':
                return assignTutorAndSubject(e.parameter.studentId, e.parameter.tutorId, e.parameter.subject);
            case 'unassignTutorAndSubject':
                return unassignTutorAndSubject(e.parameter.studentId, e.parameter.tutorId, e.parameter.subject);
            default:
                return ContentService.createTextOutput(JSON.stringify({ success: false, message: 'Invalid admin action.' })).setMimeType(ContentService.MimeType.JSON);
        }
    } catch (error) {
        Logger.log("Execution failed: " + error.message);
        return ContentService.createTextOutput(JSON.stringify({ success: false, message: error.message })).setMimeType(ContentService.MimeType.JSON);
    } finally {
        lock.releaseLock();
    }
}

// --- Public Form Submission Function ---
// Reverted to the original structure to match the form data keys
function handlePublicFormSubmit(e) {
    try {
        var formType = e.parameter.formType;
        var sheets = SpreadsheetApp.getActiveSpreadsheet();
        var areaValue = e.parameter["Area/Neighborhood"];
        if (areaValue === "Not Listed" && e.parameter["Other Area"]) {
            areaValue = e.parameter["Other Area"];
        }

        if (formType === "student") {
            var sheet = sheets.getSheetByName("Students");
            if (!sheet) {
                throw new Error("Student sheet not found.");
            }
            var nextId = getNextId(sheet, "S");
            var timestamp = new Date();
            var status = "New";
            var data = [
                nextId,
                e.parameter["Full Name"],
                e.parameter.Gender,
                e.parameter["Parent Name"],
                e.parameter.Phone,
                e.parameter.Email,
                e.parameter["Subject(s) Needed"],
                e.parameter["Grade/Level"],
                areaValue,
                e.parameter["Home Location Latitude"],
                e.parameter["Home Location Longitude"],
                timestamp,
                "",
                status,
                ""
            ];
            sheet.appendRow(data);
        } else if (formType === "tutor") {
            var sheet = sheets.getSheetByName("Tutors");
            if (!sheet) {
                throw new Error("Tutor sheet not found.");
            }
            var nextId = getNextId(sheet, "T");
            var timestamp = new Date();
            var status = "New";
            var fileUrl = "";
            if (e.parameter.file) {
                try {
                    var folder = DriveApp.getFolderById(Folder_ID);
                    var blob = Utilities.newBlob(Utilities.base64Decode(e.parameter.file), e.parameter.mimeType, e.parameter.filename || "CV_File_" + nextId);
                    var file = folder.createFile(blob);
                    fileUrl = file.getUrl();
                    ADMIN_EMAILS.forEach(email => {
                        file.addViewer(email);
                    });
                } catch (err) {
                    fileUrl = "Upload failed: " + err.message;
                    Logger.log("File upload error: " + err.message);
                }
            }
            var data = [
                nextId,
                e.parameter["Full Name"],
                e.parameter.Gender,
                e.parameter.Phone,
                e.parameter.Email,
                e.parameter["Subject(s)"],
                e.parameter["Grade/Level You Can Teach"],
                e.parameter["Rate/hr (ETB)"],
                areaValue,
                e.parameter["Home Location Latitude"],
                e.parameter["Home Location Longitude"],
                timestamp,
                "",
                status,
                "",
                fileUrl
            ];
            sheet.appendRow(data);
        } else {
            throw new Error("Invalid form type provided.");
        }
        return ContentService.createTextOutput(JSON.stringify({ success: true, message: `Your ${formType} registration has been submitted successfully!` })).setMimeType(ContentService.MimeType.JSON);
    } catch (error) {
        Logger.log("Form submission failed: " + error.message);
        return ContentService.createTextOutput(JSON.stringify({ success: false, message: error.message })).setMimeType(ContentService.MimeType.JSON);
    }
}

// --- General Data Retrieval for Admin Panel ---
function getAllData() {
    try {
        const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
        const studentsSheet = spreadsheet.getSheetByName('Students');
        const tutorsSheet = spreadsheet.getSheetByName('Tutors');
        const announcementsSheet = spreadsheet.getSheetByName('Announcements');

        if (!studentsSheet || !tutorsSheet || !announcementsSheet) {
            throw new Error("One or more sheets not found.");
        }

        const studentsData = getSheetData(studentsSheet);
        const tutorsData = getSheetData(tutorsSheet);
        const announcementsData = getSheetData(announcementsSheet);

        return ContentService.createTextOutput(JSON.stringify({
            success: true,
            students: studentsData,
            tutors: tutorsData,
            announcements: announcementsData
        })).setMimeType(ContentService.MimeType.JSON);

    } catch (error) {
        Logger.log("getAllData failed: " + error.message);
        return ContentService.createTextOutput(JSON.stringify({ success: false, message: error.message })).setMimeType(ContentService.MimeType.JSON);
    }
}

// Helper function to get all data from a sheet
function getSheetData(sheet) {
    const range = sheet.getDataRange();
    const values = range.getValues();
    if (values.length === 0) {
        return { headers: [], rows: [] };
    }
    const headers = values[0];
    const rows = values.slice(1);
    return { headers: headers, rows: rows };
}

// --- Record Management Functions ---
function editRecord(recordId, recordType, header, newValue) {
    try {
        const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
        const sheetName = recordType === 'student' ? 'Students' : (recordType === 'tutor' ? 'Tutors' : 'Announcements');
        const sheet = spreadsheet.getSheetByName(sheetName);

        if (!sheet) {
            throw new Error("Sheet not found: " + sheetName);
        }

        const data = sheet.getDataRange().getValues();
        const headers = data[0];
        const idColumnIndex = headers.indexOf('ID');
        const headerIndex = headers.indexOf(header);

        if (idColumnIndex === -1 || headerIndex === -1) {
            throw new Error("Invalid record ID or header.");
        }

        let updatedRowIndex = -1;
        for (let i = 1; i < data.length; i++) {
            if (data[i][idColumnIndex].toString() === recordId.toString()) {
                updatedRowIndex = i;
                break;
            }
        }

        if (updatedRowIndex === -1) {
            throw new Error("Record not found.");
        }

        // Update the cell
        sheet.getRange(updatedRowIndex + 1, headerIndex + 1).setValue(newValue);

        return ContentService.createTextOutput(JSON.stringify({ success: true, message: "Record updated successfully." })).setMimeType(ContentService.MimeType.JSON);
    } catch (error) {
        Logger.log("editRecord failed: " + error.message);
        return ContentService.createTextOutput(JSON.stringify({ success: false, message: error.message })).setMimeType(ContentService.MimeType.JSON);
    }
}

function deleteRecord(recordId, recordType) {
    try {
        const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
        const sheetName = recordType === 'student' ? 'Students' : (recordType === 'tutor' ? 'Tutors' : 'Announcements');
        const sheet = spreadsheet.getSheetByName(sheetName);

        if (!sheet) {
            throw new Error("Sheet not found: " + sheetName);
        }

        const data = sheet.getDataRange().getValues();
        const headers = data[0];
        const idColumnIndex = headers.indexOf('ID');

        if (idColumnIndex === -1) {
            throw new Error("Invalid record ID header.");
        }

        let rowToDelete = -1;
        for (let i = 1; i < data.length; i++) {
            if (data[i][idColumnIndex].toString() === recordId.toString()) {
                rowToDelete = i + 1;
                break;
            }
        }

        if (rowToDelete === -1) {
            throw new Error("Record not found.");
        }

        sheet.deleteRow(rowToDelete);

        return ContentService.createTextOutput(JSON.stringify({ success: true, message: "Record deleted successfully." })).setMimeType(ContentService.MimeType.JSON);
    } catch (error) {
        Logger.log("deleteRecord failed: " + error.message);
        return ContentService.createTextOutput(JSON.stringify({ success: false, message: error.message })).setMimeType(ContentService.MimeType.JSON);
    }
}

function updateRecordStatus(recordId, newStatus) {
    try {
        var sheets = SpreadsheetApp.openById(SPREADSHEET_ID);
        var sheet;
        if (recordId.startsWith('S')) sheet = sheets.getSheetByName("Students");
        else if (recordId.startsWith('T')) sheet = sheets.getSheetByName("Tutors");
        else throw new Error("Invalid record ID prefix.");

        var rowData = sheet.getDataRange().getValues();
        var statusCol = rowData[0].indexOf("Status");
        if (statusCol === -1) throw new Error("Status column not found.");
        for (var i = 1; i < rowData.length; i++) {
            if (rowData[i][0] === recordId) {
                sheet.getRange(i + 1, statusCol + 1).setValue(newStatus);
                return ContentService.createTextOutput(JSON.stringify({ success: true, message: "Status updated." })).setMimeType(ContentService.MimeType.JSON);
            }
        }
        throw new Error("Record not found.");
    } catch (error) {
        Logger.log("updateRecordStatus failed: " + error.message);
        return ContentService.createTextOutput(JSON.stringify({ success: false, message: error.message })).setMimeType(ContentService.MimeType.JSON);
    }
}

// --- Announcement Functions ---
function postAnnouncement(title, message, audience) {
    try {
        const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
        const announcementsSheet = spreadsheet.getSheetByName('Announcements');
        if (!announcementsSheet) {
            throw new Error("Announcements sheet not found.");
        }
        const id = new Date().getTime().toString();
        const timestamp = new Date().toLocaleString();
        announcementsSheet.appendRow([id, title, message, 'Posted', audience, timestamp]);
        return ContentService.createTextOutput(JSON.stringify({ success: true, message: "Announcement posted successfully." })).setMimeType(ContentService.MimeType.JSON);
    } catch (error) {
        Logger.log("postAnnouncement failed: " + error.message);
        return ContentService.createTextOutput(JSON.stringify({ success: false, message: error.message })).setMimeType(ContentService.MimeType.JSON);
    }
}

function deleteAnnouncement(announcementId) {
    try {
        const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
        const announcementsSheet = spreadsheet.getSheetByName('Announcements');
        if (!announcementsSheet) {
            throw new Error("Announcements sheet not found.");
        }

        const data = announcementsSheet.getDataRange().getValues();
        const idColumnIndex = data[0].indexOf('ID');

        if (idColumnIndex === -1) {
            throw new Error("Invalid Announcement ID header.");
        }

        let rowToDelete = -1;
        for (let i = 1; i < data.length; i++) {
            if (data[i][idColumnIndex].toString() === announcementId.toString()) {
                rowToDelete = i + 1;
                break;
            }
        }

        if (rowToDelete === -1) {
            throw new Error("Announcement not found.");
        }

        announcementsSheet.deleteRow(rowToDelete);
        return ContentService.createTextOutput(JSON.stringify({ success: true, message: "Announcement deleted successfully." })).setMimeType(ContentService.MimeType.JSON);
    } catch (error) {
        Logger.log("deleteAnnouncement failed: " + error.message);
        return ContentService.createTextOutput(JSON.stringify({ success: false, message: error.message })).setMimeType(ContentService.MimeType.JSON);
    }
}

// --- New Assignment Management Functions ---
function getAllAssignments() {
    try {
        const sheets = SpreadsheetApp.openById(SPREADSHEET_ID);
        const assignmentsSheet = sheets.getSheetByName("Assignments");
        if (!assignmentsSheet) {
            throw new Error("Assignments sheet not found.");
        }
        const assignmentsData = getSheetData(assignmentsSheet);
        return ContentService.createTextOutput(JSON.stringify({ success: true, assignments: assignmentsData })).setMimeType(ContentService.MimeType.JSON);
    } catch (error) {
        Logger.log("getAllAssignments failed: " + error.message);
        return ContentService.createTextOutput(JSON.stringify({ success: false, message: error.message })).setMimeType(ContentService.MimeType.JSON);
    }
}

function getAssignments(recordId, recordType) {
    try {
        const sheets = SpreadsheetApp.openById(SPREADSHEET_ID);
        const assignmentsSheet = sheets.getSheetByName("Assignments");
        const studentsSheet = sheets.getSheetByName("Students");
        const tutorsSheet = sheets.getSheetByName("Tutors");

        if (!assignmentsSheet || !studentsSheet || !tutorsSheet) {
            throw new Error("One or more required sheets not found.");
        }

        const assignmentsData = assignmentsSheet.getDataRange().getValues();
        const studentsData = studentsSheet.getDataRange().getValues();
        const tutorsData = tutorsSheet.getDataRange().getValues();

        const studentsMap = new Map(studentsData.slice(1).map(row => [row[0], row[1]]));
        const tutorsMap = new Map(tutorsData.slice(1).map(row => [row[0], row[1]]));

        let filteredAssignments = [];
        if (recordType === 'student') {
            filteredAssignments = assignmentsData.slice(1).filter(row => row[0] === recordId);
            filteredAssignments = filteredAssignments.map(row => ({
                studentId: row[0],
                tutorId: row[1],
                tutorName: tutorsMap.get(row[1]) || 'Unknown Tutor',
                subject: row[2]
            }));
        } else if (recordType === 'tutor') {
            filteredAssignments = assignmentsData.slice(1).filter(row => row[1] === recordId);
            filteredAssignments = filteredAssignments.map(row => ({
                studentId: row[0],
                studentName: studentsMap.get(row[0]) || 'Unknown Student',
                tutorId: row[1],
                subject: row[2]
            }));
        }

        return ContentService.createTextOutput(JSON.stringify({ success: true, assignments: filteredAssignments })).setMimeType(ContentService.MimeType.JSON);
    } catch (error) {
        Logger.log("getAssignments failed: " + error.message);
        return ContentService.createTextOutput(JSON.stringify({ success: false, message: error.message })).setMimeType(ContentService.MimeType.JSON);
    }
}

function assignTutorAndSubject(studentId, tutorId, subject) {
    try {
        const sheets = SpreadsheetApp.openById(SPREADSHEET_ID);
        const assignmentsSheet = sheets.getSheetByName("Assignments");
        if (!assignmentsSheet) {
            throw new Error("Assignments sheet not found.");
        }
        const data = assignmentsSheet.getDataRange().getValues();
        const assignmentExists = data.some(row => row[0] === studentId && row[1] === tutorId && row[2] === subject);
        if (assignmentExists) {
            return ContentService.createTextOutput(JSON.stringify({ success: false, message: "Assignment already exists." })).setMimeType(ContentService.MimeType.JSON);
        }
        assignmentsSheet.appendRow([studentId, tutorId, subject]);
        return ContentService.createTextOutput(JSON.stringify({ success: true, message: "Tutor assigned successfully for " + subject + "." })).setMimeType(ContentService.MimeType.JSON);
    } catch (error) {
        Logger.log("assignTutorAndSubject failed: " + error.message);
        return ContentService.createTextOutput(JSON.stringify({ success: false, message: error.message })).setMimeType(ContentService.MimeType.JSON);
    }
}

function unassignTutorAndSubject(studentId, tutorId, subject) {
    try {
        const sheets = SpreadsheetApp.openById(SPREADSHEET_ID);
        const assignmentsSheet = sheets.getSheetByName("Assignments");
        if (!assignmentsSheet) {
            throw new Error("Assignments sheet not found.");
        }
        const rowData = assignmentsSheet.getDataRange().getValues();
        for (let i = 1; i < rowData.length; i++) {
            if (rowData[i][0] === studentId && rowData[i][1] === tutorId && rowData[i][2] === subject) {
                assignmentsSheet.deleteRow(i + 1);
                return ContentService.createTextOutput(JSON.stringify({ success: true, message: "Tutor unassigned for " + subject + "." })).setMimeType(ContentService.MimeType.JSON);
            }
        }
        throw new Error("Assignment not found.");
    } catch (error) {
        Logger.log("unassignTutorAndSubject failed: " + error.message);
        return ContentService.createTextOutput(JSON.stringify({ success: false, message: error.message })).setMimeType(ContentService.MimeType.JSON);
    }
}

function getNextId(sheet, prefix) {
    var lastRow = sheet.getLastRow();
    var lastId = "0";
    if (lastRow > 1) {
        lastId = sheet.getRange(lastRow, 1).getValue();
        if (typeof lastId !== 'string' || !lastId.startsWith(prefix)) {
            lastId = "0";
        } else {
            lastId = lastId.substring(prefix.length);
        }
    }
    var nextIdNumber = parseInt(lastId) + 1;
    return prefix + nextIdNumber;
}