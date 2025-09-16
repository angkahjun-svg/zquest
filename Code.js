// =========================================================================
// SPREADSHEET CONFIGURATION
// =========================================================================
const CONFIG = {
  SPREADSHEET_ID: "1sCyijty5M1gNGUi3L5EHzcE057gj44Z3wJoL-3NGUEE",
  SHEETS: {
    ADMIN: "Admin Detection",
    UI: "Email recognition and frontpage UI",
    SUBMISSIONS: "Form Responses 1",
    COMMENTS: "Comments"
  },
  COLUMNS: {
    EMAIL: "Email", NAME: "Name", PORTAL: "Portal", CLASS: "Class", FT_CLASS: "FT Class",
    TIMESTAMP: "Timestamp", EMAIL_ADDRESS: "Email Address", SIL_NUMBER: "SIL Number",
    TIER: "Z Quest Tier", LEARN: "What did I do and learn from my SIL?",
    CHALLENGE_PREFIX: "What was a challenge I faced", GROW: "How do I want to grow from here?",
    SUBMISSION_ID: "SubmissionID", COMMENT_TEXT: "CommentText", COMMENT_STATUS: "Status",
    COMMENTER_EMAIL: "CommenterEmail", COMMENTER_TIMESTAMP: "CommenterTimestamp"
  }
};

// =========================================================================
// HELPER FUNCTIONS
// =========================================================================
function getSheetByNameRobust_(ss, name) {
    let sheet = ss.getSheetByName(name);
    if (sheet) return sheet;
    const allSheets = ss.getSheets();
    for (let i = 0; i < allSheets.length; i++) {
        if (allSheets[i].getName().trim() === name) return allSheets[i];
    }
    return null;
}

function convertFtClassToStudentClass_(ftClass) {
  if (!ftClass || typeof ftClass !== 'string' || !ftClass.includes('-')) return ftClass;
  const houseMap = { 'C': 'CARE', 'R': 'RESILIENCE', 'I': 'INTEGRITY' };
  try {
    const parts = ftClass.split('-');
    if (parts.length < 2 || !parts[0] || !parts[1]) return ftClass;
    const level = parts[0].trim();
    const houseCode = parts[1].charAt(0).toUpperCase();
    const houseNumber = parts[1].substring(1).trim();
    return houseMap[houseCode] ? `${level} ${houseMap[houseCode]} ${houseNumber}` : ftClass;
  } catch (e) { return ftClass; }
}

// =========================================================================
// MAIN WEB APP FUNCTIONS
// =========================================================================
function doGet() {
  // Serve the login page first
  return HtmlService.createTemplateFromFile('LoginPage')
      .evaluate()
      .setTitle("Zhonghua SIL Portal")
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// CORRECTED AND SAFE LOGOUT FUNCTION
function getLogoutUrl() {
  // This safely "logs out" of the app by returning to the start URL, forcing re-authentication.
  // It DOES NOT log the user out of their Google account.
  return ScriptApp.getService().getUrl();
}

function loadMainApp() {
  // This function is called after successful login to load the main app's HTML content
  return HtmlService.createTemplateFromFile('Index').evaluate().getContent();
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// =========================================================================
// CENTRALIZED FUNCTION FOR ROLE DETECTION
// =========================================================================
function _getCurrentUserRoleAndFtClass(ss, userEmail) {
    const adminSheet = getSheetByNameRobust_(ss, CONFIG.SHEETS.ADMIN);
    if (adminSheet) {
        const adminEmails = adminSheet.getRange("A2:A").getValues().flat().filter(String).map(e => e.toLowerCase());
        if (adminEmails.includes(userEmail)) return { role: 'admin', ftClass: '' };
    }
    const uiSheet = getSheetByNameRobust_(ss, CONFIG.SHEETS.UI);
    if (uiSheet) {
        const uiData = uiSheet.getDataRange().getValues();
        const uiHeaders = uiData.shift();
        const emailIndex = uiHeaders.indexOf(CONFIG.COLUMNS.EMAIL);
        const portalIndex = uiHeaders.indexOf(CONFIG.COLUMNS.PORTAL);
        const ftClassIndex = uiHeaders.indexOf(CONFIG.COLUMNS.FT_CLASS);
        if (emailIndex === -1 || portalIndex === -1) return { role: 'student', ftClass: '' };
        const userRow = uiData.find(r => r[emailIndex] && String(r[emailIndex]).toLowerCase() === userEmail);
        if (userRow && String(userRow[portalIndex]).toLowerCase() === 'staff') {
            return { role: 'staff', ftClass: userRow[ftClassIndex] || '' };
        }
    }
    return { role: 'student', ftClass: '' };
}

// =========================================================================
// SERVER-SIDE DATA FUNCTIONS
// =========================================================================
function getUserData() {
  try {
    const userEmail = Session.getActiveUser().getEmail().toLowerCase();
    if (!userEmail) {
      return { error: "Authentication failed. No active user found." };
    }
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const { role } = _getCurrentUserRoleAndFtClass(ss, userEmail);
    let name = "[User]";
    const uiSheet = getSheetByNameRobust_(ss, CONFIG.SHEETS.UI);
    if (uiSheet) {
        const uiData = uiSheet.getDataRange().getValues();
        const emailIndex = uiData[0].indexOf(CONFIG.COLUMNS.EMAIL);
        const nameIndex = uiData[0].indexOf(CONFIG.COLUMNS.NAME);
        if (emailIndex !== -1 && nameIndex !== -1) {
            const userRow = uiData.find(r => r[emailIndex] && String(r[emailIndex]).toLowerCase() === userEmail);
            if (userRow) name = userRow[nameIndex] || name;
        }
    }
    return { name, email: userEmail, role, error: null };
  } catch (e) {
    Logger.log(`FATAL ERROR in getUserData: ${e.stack}`);
    return { error: `A critical error occurred: ${e.message}` };
  }
}

function getDashboardDataForUser() {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const userEmail = Session.getActiveUser().getEmail().toLowerCase();
    const { role } = _getCurrentUserRoleAndFtClass(ss, userEmail);
    
    const uiSheet = getSheetByNameRobust_(ss, CONFIG.SHEETS.UI);
    let name = "[User]";
    if (uiSheet) {
        const uiData = uiSheet.getDataRange().getValues();
        const emailIndex = uiData[0].indexOf(CONFIG.COLUMNS.EMAIL);
        const nameIndex = uiData[0].indexOf(CONFIG.COLUMNS.NAME);
        if (emailIndex !== -1 && nameIndex !== -1) {
            const userRow = uiData.find(r => r[emailIndex] && String(r[emailIndex]).toLowerCase() === userEmail);
            if(userRow) name = userRow[nameIndex] || name;
        }
    }

    const subSheet = getSheetByNameRobust_(ss, CONFIG.SHEETS.SUBMISSIONS);
    if (!subSheet) {
      return { role, name, submissions: [], latestSubmission: null, hasUnreadComments: false, error: null };
    }
    
    const silData = subSheet.getDataRange().getValues();
    const silHeaders = silData.shift();
    const headerMap = {
        timestamp: silHeaders.indexOf(CONFIG.COLUMNS.TIMESTAMP), email: silHeaders.indexOf(CONFIG.COLUMNS.EMAIL_ADDRESS),
        silNumber: silHeaders.indexOf(CONFIG.COLUMNS.SIL_NUMBER), tier: silHeaders.indexOf(CONFIG.COLUMNS.TIER),
        learn: silHeaders.indexOf(CONFIG.COLUMNS.LEARN),
        challenge: silHeaders.indexOf(silHeaders.find(h => h && h.startsWith(CONFIG.COLUMNS.CHALLENGE_PREFIX)) || ""),
        grow: silHeaders.indexOf(CONFIG.COLUMNS.GROW)
    };
    
    const userSilRows = silData.filter(r => r[headerMap.email] && String(r[headerMap.email]).toLowerCase() === userEmail);
    
    let latestOverallSubmissionRow = null;
    let latestTimestamp = new Date(0);
    userSilRows.forEach(row => {
        const tsVal = row[headerMap.timestamp];
        if (tsVal) {
          const ts = new Date(tsVal);
          if (!isNaN(ts.getTime()) && ts > latestTimestamp) {
              latestTimestamp = ts;
              latestOverallSubmissionRow = row;
          }
        }
    });

    const latestSubmission = latestOverallSubmissionRow ? {
        learn: headerMap.learn > -1 ? latestOverallSubmissionRow[headerMap.learn] : '',
        challenge: headerMap.challenge > -1 ? latestOverallSubmissionRow[headerMap.challenge] : '',
        grow: headerMap.grow > -1 ? latestOverallSubmissionRow[headerMap.grow] : ''
    } : null;

    const latestSilEntries = new Map();
    userSilRows.forEach((row) => {
        const timestampVal = row[headerMap.timestamp];
        if (!timestampVal) return;
        const timestamp = new Date(timestampVal);
        if (isNaN(timestamp.getTime())) return;
        const silNumber = row[headerMap.silNumber];
        if (!silNumber) return;
        const existing = latestSilEntries.get(silNumber);
        if (!existing || timestamp > new Date(existing.timestamp)) {
          latestSilEntries.set(silNumber, {row: row, timestamp: timestamp});
        }
    });
    
    const uniqueUserSilRows = Array.from(latestSilEntries.values()).sort((a,b) => (parseInt(String(a.row[headerMap.silNumber]).replace(/\D/g, ''))||0) - (parseInt(String(b.row[headerMap.silNumber]).replace(/\D/g, ''))||0));
    
    const commentsSheet = getSheetByNameRobust_(ss, CONFIG.SHEETS.COMMENTS);
    const commentMap = new Map();
    let hasUnreadComments = false;

    if (commentsSheet) {
      const commentsData = commentsSheet.getDataRange().getValues();
      if (commentsData.length > 1) {
        const commentHeaders = commentsData.shift();
        const idIdx = commentHeaders.indexOf(CONFIG.COLUMNS.SUBMISSION_ID), 
              textIdx = commentHeaders.indexOf(CONFIG.COLUMNS.COMMENT_TEXT), 
              commenterEmailIdx = commentHeaders.indexOf(CONFIG.COLUMNS.COMMENTER_EMAIL),
              statusIdx = commentHeaders.indexOf(CONFIG.COLUMNS.COMMENT_STATUS);
        
        if (idIdx > -1) {
            commentsData.forEach(c => {
              if (c[idIdx]) {
                const comment = { 
                  text: c[textIdx] || '', 
                  status: String(c[statusIdx]).toLowerCase() || 'read',
                  commenter: c[commenterEmailIdx] || 'Unknown Email'
                };
                if (!commentMap.has(c[idIdx])) {
                  commentMap.set(c[idIdx], []);
                }
                commentMap.get(c[idIdx]).push(comment);
                try {
                  const decodedEmail = Utilities.base64Decode(c[idIdx]).toString().split(/(\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}\.\d{3}Z)/)[0];
                  if (comment.status === 'unread' && userEmail === decodedEmail.toLowerCase()) hasUnreadComments = true;
                } catch(e) {/* ignore */}
              }
            });
        }
      }
    }

    const submissions = uniqueUserSilRows.map(entry => {
      const row = entry.row;
      const ts = entry.timestamp;
      const subId = Utilities.base64Encode(userEmail + ts.toISOString());
      return {
        submissionId: subId, comment: commentMap.get(subId) || [],
        timestamp: ts.toISOString(),
        silNumber: row[headerMap.silNumber] || 'N/A', tier: headerMap.tier > -1 ? row[headerMap.tier] : 'N/A',
        learn: headerMap.learn > -1 ? row[headerMap.learn] : '', challenge: headerMap.challenge > -1 ? row[headerMap.challenge] : '',
        grow: headerMap.grow > -1 ? row[headerMap.grow] : ''
      };
    });

    return { role, name, submissions, latestSubmission, hasUnreadComments, error: null };
  } catch (e) {
    Logger.log(`FATAL ERROR in getDashboardDataForUser: ${e.stack}`);
    return { error: `A critical error occurred: ${e.message}` };
  }
}

function getStatisticsData() {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const currentUserEmail = Session.getActiveUser().getEmail().toLowerCase();
    const { role, ftClass } = _getCurrentUserRoleAndFtClass(ss, currentUserEmail);

    if (role === 'student') {
        return { data: {}, error: "Access Denied." };
    }

    const uiSheet = getSheetByNameRobust_(ss, CONFIG.SHEETS.UI);
    if (!uiSheet) return { data: {}, error: `Sheet '${CONFIG.SHEETS.UI}' not found.` };
    const uiData = uiSheet.getDataRange().getValues();
    const uiHeaders = uiData.shift();
    const uiHeaderMap = { email: uiHeaders.indexOf(CONFIG.COLUMNS.EMAIL), name: uiHeaders.indexOf(CONFIG.COLUMNS.NAME), class: uiHeaders.indexOf(CONFIG.COLUMNS.CLASS), portal: uiHeaders.indexOf(CONFIG.COLUMNS.PORTAL) };
    if (Object.values(uiHeaderMap).some(v => v === -1)) return { data: {}, error: `One or more required columns missing from '${CONFIG.SHEETS.UI}'.` };
    
    const studentMap = new Map();
    uiData.forEach(row => {
        const portalValue = String(row[uiHeaderMap.portal] || '').toLowerCase();
        if (portalValue === 'student') {
            const email = row[uiHeaderMap.email];
            if (email) {
                studentMap.set(email.toLowerCase(), { 
                    name: row[uiHeaderMap.name] || 'Unknown', 
                    class: row[uiHeaderMap.class] || 'N/A',
                    email: email.toLowerCase() 
                });
            }
        }
    });

    const finalStudentMap = new Map();
    if (role === 'admin') {
        studentMap.forEach((value, key) => finalStudentMap.set(key, { ...value, submissions: [] }));
    } else if (role === 'staff') {
        if (!ftClass) return { data: {}, error: "You are not assigned to any classes." };
        const targetClasses = ftClass.split(',').map(c => convertFtClassToStudentClass_(c.trim()));
        studentMap.forEach((studentData, email) => {
            if (targetClasses.includes(studentData.class)) {
                finalStudentMap.set(email, { ...studentData, submissions: [] });
            }
        });
    }

    const subSheet = getSheetByNameRobust_(ss, CONFIG.SHEETS.SUBMISSIONS);
    if (subSheet) {
      const silData = subSheet.getDataRange().getValues();
      const silHeaders = silData.shift();
      const subHeaderMap = { email: silHeaders.indexOf(CONFIG.COLUMNS.EMAIL_ADDRESS), timestamp: silHeaders.indexOf(CONFIG.COLUMNS.TIMESTAMP), silNumber: silHeaders.indexOf(CONFIG.COLUMNS.SIL_NUMBER), learn: silHeaders.indexOf(CONFIG.COLUMNS.LEARN), challenge: silHeaders.findIndex(h => h.startsWith(CONFIG.COLUMNS.CHALLENGE_PREFIX)), grow: silHeaders.indexOf(CONFIG.COLUMNS.GROW) };

      const commentsSheet = getSheetByNameRobust_(ss, CONFIG.SHEETS.COMMENTS);
      const commentMap = new Map();
      if (commentsSheet) {
          const commentsData = commentsSheet.getDataRange().getValues();
          if (commentsData.length > 1) {
              const commentHeaders = commentsData.shift();
              const idIdx = commentHeaders.indexOf(CONFIG.COLUMNS.SUBMISSION_ID), 
                    textIdx = commentHeaders.indexOf(CONFIG.COLUMNS.COMMENT_TEXT), 
                    commenterEmailIdx = commentHeaders.indexOf(CONFIG.COLUMNS.COMMENTER_EMAIL),
                    statusIdx = commentHeaders.indexOf(CONFIG.COLUMNS.COMMENT_STATUS);
              if(idIdx !== -1) {
                  commentsData.forEach(c => { 
                      if (c[idIdx]) {
                          const comment = { 
                              text: c[textIdx] || '', 
                              status: c[statusIdx] || 'read',
                              commenter: c[commenterEmailIdx] || 'Unknown Email'
                          };
                          if (!commentMap.has(c[idIdx])) {
                              commentMap.set(c[idIdx], []);
                          }
                          commentMap.get(c[idIdx]).push(comment);
                      }
                  });
              }
          }
      }

      silData.forEach((row, index) => {
        try {
          const email = String(row[subHeaderMap.email] || '').toLowerCase();
          if (finalStudentMap.has(email)) {
              const timestampVal = row[subHeaderMap.timestamp];
              if (!timestampVal) return;
              const timestamp = new Date(timestampVal);
              if (isNaN(timestamp.getTime())) return;
              
              const submissionId = Utilities.base64Encode(email + timestamp.toISOString());
              finalStudentMap.get(email).submissions.push({
                  submissionId, comment: commentMap.get(submissionId) || [], timestamp: timestamp.toISOString(),
                  silNumber: row[subHeaderMap.silNumber] || 'N/A', learn: subHeaderMap.learn > -1 ? row[subHeaderMap.learn] : '',
                  challenge: subHeaderMap.challenge > -1 ? row[subHeaderMap.challenge] : '', grow: subHeaderMap.grow > -1 ? row[subHeaderMap.grow] : '',
              });
          }
        } catch (e) {
          Logger.log(`Error processing statistics row ${index + 2}: ${e.message}`);
        }
      });
    }

    const dataByClass = {};
    finalStudentMap.forEach(studentData => {
        studentData.submissions.sort((a, b) => new Date(b.timestamp) - new Date(a.timestamp));
        const className = studentData.class;
        if (!dataByClass[className]) {
            dataByClass[className] = [];
        }
        dataByClass[className].push(studentData);
    });
    
    for (const className in dataByClass) {
        dataByClass[className].sort((a, b) => a.name.localeCompare(b.name));
    }
    
    return { data: dataByClass, error: null };
  } catch (e) {
    Logger.log(`FATAL ERROR in getStatisticsData: ${e.stack}`);
    return { data: {}, error: `A critical server error occurred: ${e.message}` };
  }
}

function saveComment(submissionId, commentText) {
  try {
    if (!submissionId || typeof commentText !== 'string' || !commentText.trim()) {
        return { error: 'Invalid input. Comment cannot be empty.' };
    }
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const userEmail = Session.getActiveUser().getEmail().toLowerCase();
    
    let commentsSheet = getSheetByNameRobust_(ss, CONFIG.SHEETS.COMMENTS);
    if (!commentsSheet) {
      commentsSheet = ss.insertSheet(CONFIG.SHEETS.COMMENTS);
      commentsSheet.appendRow([
          CONFIG.COLUMNS.SUBMISSION_ID, 
          CONFIG.COLUMNS.COMMENT_TEXT, 
          CONFIG.COLUMNS.COMMENTER_EMAIL, 
          CONFIG.COLUMNS.COMMENTER_TIMESTAMP, 
          CONFIG.COLUMNS.COMMENT_STATUS
      ]);
    }
    
    const timestamp = new Date();
    commentsSheet.appendRow([submissionId, commentText, userEmail, timestamp, 'unread']);
    
    return { success: true, message: 'Comment saved successfully.', error: null };
  } catch (e) {
    Logger.log(`FATAL ERROR in saveComment: ${e.stack}`);
    return { error: `An error occurred saving the comment: ${e.message}` };
  }
}

function markCommentAsRead(submissionId) {
    try {
        if (!submissionId) return { error: 'Invalid submission ID.' };
        const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
        const commentsSheet = getSheetByNameRobust_(ss, CONFIG.SHEETS.COMMENTS);
        if (!commentsSheet) return { success: true, error: null };
        const dataRange = commentsSheet.getDataRange();
        const data = dataRange.getValues();
        if (data.length < 2) return { success: true, error: null };
        const headers = data.shift();
        const idCol = headers.indexOf(CONFIG.COLUMNS.SUBMISSION_ID);
        const statusCol = headers.indexOf(CONFIG.COLUMNS.COMMENT_STATUS);
        if (idCol === -1 || statusCol === -1) return { success: true, error: null };
        
        data.forEach((row, index) => {
            if (row[idCol] === submissionId && String(row[statusCol]).toLowerCase() === 'unread') {
                commentsSheet.getRange(index + 2, statusCol + 1).setValue('read');
            }
        });

        return { success: true, error: null };
    } catch (e) {
        Logger.log(`FATAL ERROR in markCommentAsRead: ${e.stack}`);
        return { error: `An error occurred: ${e.message}` };
    }
}

function saveUserNote(noteContent) {
  try {
    PropertiesService.getUserProperties().setProperty('notepadContent', noteContent);
    return { success: true, message: 'Note saved successfully.' };
  } catch (e) {
    Logger.log(`Error in saveUserNote: ${e.stack}`);
    return { error: `Could not save note: ${e.message}` };
  }
}

function loadUserNote() {
  try {
    const noteContent = PropertiesService.getUserProperties().getProperty('notepadContent');
    return { success: true, content: noteContent || '' };
  } catch (e) {
    Logger.log(`Error in loadUserNote: ${e.stack}`);
    return { error: `Could not load note: ${e.message}` };
  }
}

function clearUserNote() {
  try {
    PropertiesService.getUserProperties().deleteProperty('notepadContent');
    return { success: true, message: 'Note cleared.' };
  } catch (e) {
    Logger.log(`Error in clearUserNote: ${e.stack}`);
    return { error: `Could not clear note: ${e.message}` };
  }
}