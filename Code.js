// =====================================================================
// =================== PLACEMENT SENTINEL - MAIN SCRIPT ================
// =====================================================================

/**
 * The main function that is triggered on a schedule.
 * It fetches, classifies, and processes placement emails.
 */
function main() {
  const props = PropertiesService.getScriptProperties();
  const PROCESSED_LABEL = props.getProperty('PROCESSED_LABEL');
  const SENDER_LIST = JSON.parse(props.getProperty('SENDER_LIST'));

  const searchQuery = `is:unread -label:${PROCESSED_LABEL} (${SENDER_LIST.map(s => `from:${s}`).join(' OR ')})`;

  try {
    const threads = GmailApp.search(searchQuery);
    const processedLabel = getOrCreateLabel(PROCESSED_LABEL);

    for (const thread of threads) {
      const messages = thread.getMessages();
      for (const message of messages) {
        if (!message.isUnread()) continue;

        Logger.log(`Processing email with subject: "${message.getSubject()}"`);
        if (classifyEmail(message, props)) {
          Logger.log('  -> Classified as shortlist. Beginning search...');
          
          let wasFound = false;
          let foundLocation = '';

          // 1. Check the email body first
          if (searchBodyForDetails(message, props)) {
            wasFound = true;
            foundLocation = 'in the email body';
          } 
          // 2. If not in body, check attachments
          else if (processAttachments(message, props)) {
            wasFound = true;
            foundLocation = 'in an attachment';
          }

          // 3. Send notification based on the final result
          if (wasFound) {
            Logger.log(`  -> FINAL RESULT: Details found ${foundLocation}.`);
            sendNotification(message, props, true, foundLocation);
          } else {
            Logger.log('  -> FINAL RESULT: Details not found in body or attachments.');
            sendNotification(message, props, false, '');
          }

        } else {
          Logger.log('  -> Not a shortlist mail. Skipping.');
        }
      }
      // Mark the entire thread as processed
      thread.addLabel(processedLabel);
      thread.markRead();
    }
  } catch (e) {
    Logger.log(`An error occurred: ${e.toString()}`);
    MailApp.sendEmail(props.getProperty('NOTIFICATION_EMAIL'), 'Placement Sentinel Script Error', e.toString());
  }
}

/**
 * Analyzes an email using heuristic scoring to determine if it's a shortlist.
 * @param {GmailMessage} message The Gmail message object.
 * @param {Properties} props The script properties.
 * @return {boolean} True if the email's score meets the threshold.
 */
function classifyEmail(message, props) {
  let score = 0;
  const from = message.getFrom().toLowerCase();
  const subject = message.getSubject().toLowerCase();
  const body = message.getPlainBody().toLowerCase();

  // Rule 1: Sender Bonus
  JSON.parse(props.getProperty('SENDER_LIST')).forEach(sender => {
    if (from.includes(sender)) {
      score += parseInt(props.getProperty('SENDER_BONUS'));
    }
  });

  // Rule 2: Keyword Scoring
  const POSITIVE_KEYWORDS = JSON.parse(props.getProperty('POSITIVE_KEYWORDS'));
  for (const keyword in POSITIVE_KEYWORDS) {
    if (subject.includes(keyword) || body.includes(keyword)) score += POSITIVE_KEYWORDS[keyword];
  }

  const NEGATIVE_KEYWORDS = JSON.parse(props.getProperty('NEGATIVE_KEYWORDS'));
  for (const keyword in NEGATIVE_KEYWORDS) {
    if (subject.includes(keyword) || body.includes(keyword)) score += NEGATIVE_KEYWORDS[keyword];
  }

  // Rule 3: Attachment Bonus
  if (message.getAttachments().length > 0) {
    score += parseInt(props.getProperty('ATTACHMENT_BONUS'));
  }

  Logger.log(`  -> Score Details: Final Score = ${score}, Threshold = ${props.getProperty('SCORE_THRESHOLD')}`);
  return score >= parseInt(props.getProperty('SCORE_THRESHOLD'));
}

/**
 * Searches the body of an email for the student's name or registration number.
 * @param {GmailMessage} message The Gmail message object.
 * @param {Properties} props The script properties.
 * @return {boolean} True if the details are found in the body.
 */
function searchBodyForDetails(message, props) {
  Logger.log('  -> Searching email body...');
  const body = message.getPlainBody().toLowerCase();
  const studentName = props.getProperty('STUDENT_NAME').toLowerCase();
  const regNo = props.getProperty('REGISTRATION_NO').toLowerCase();

  if (body.includes(studentName) || body.includes(regNo)) {
    return true;
  }
  return false;
}

/**
 * Extracts, converts, and searches attachments. Returns true if details are found.
 * @param {GmailMessage} message The classified Gmail message.
 * @param {Properties} props The script properties.
 * @return {boolean} True if details were found in any relevant attachment.
 */
function processAttachments(message, props) {
  const attachments = message.getAttachments();
  if (attachments.length === 0) {
    Logger.log('  -> No attachments found to process.');
    return false; // No attachments, so not found
  }

  const studentName = props.getProperty('STUDENT_NAME');
  const regNo = props.getProperty('REGISTRATION_NO');

  for (const attachment of attachments) {
    if (attachment.getContentType().includes('excel') || attachment.getContentType().includes('sheet') || attachment.getContentType().includes('csv') || attachment.getContentType().includes('pdf')) {
      let tempSheetId = null;
      try {
        const fileResource = { title: `temp_${message.getId()}_${attachment.getName()}` };
        const convertedFile = Drive.Files.insert(fileResource, attachment, { convert: true });
        tempSheetId = convertedFile.id;
        
        const isFound = searchSheetForDetails(tempSheetId, studentName, regNo);

        if (isFound) {
          Logger.log(`  -> SUCCESS! Found details in attachment: ${attachment.getName()}`);
          // Clean up before returning success
          if (tempSheetId) DriveApp.getFileById(tempSheetId).setTrashed(true);
          return true; // Found! Return true immediately.
        } else {
          Logger.log(`  -> Details not found in attachment: ${attachment.getName()}`);
        }
      } catch (e) {
        Logger.log(`  -> Error processing attachment ${attachment.getName()}: ${e.toString()}`);
      } finally {
        if (tempSheetId) {
           // Ensure cleanup even if errors occur
          try { DriveApp.getFileById(tempSheetId).setTrashed(true); } catch (e) {}
        }
      }
    }
  }
  
  // If the loop finishes without finding anything
  return false;
}

/**
 * Reads a Google Sheet and searches for the student's name or registration number.
 * @param {string} sheetId The ID of the Google Sheet to search.
 * @param {string} studentName The name to search for.
 * @param {string} regNo The registration number to search for.
 * @return {boolean} True if the details are found.
 */
function searchSheetForDetails(sheetId, studentName, regNo) {
  const sheet = SpreadsheetApp.openById(sheetId).getSheets()[0];
  const data = sheet.getDataRange().getValues();
  
  const nameLower = studentName.toLowerCase();
  const regNoLower = regNo.toLowerCase();

  for (let i = 0; i < data.length; i++) {
    for (let j = 0; j < data[i].length; j++) {
      const cellValue = String(data[i][j]).toLowerCase();
      if (cellValue.includes(nameLower) || cellValue.includes(regNoLower)) {
        return true;
      }
    }
  }
  return false;
}

/**
 * Sends a notification email based on the search result.
 * @param {GmailMessage} originalMessage The original placement email.
 * @param {Properties} props The script properties.
 * @param {boolean} wasFound Whether the student's details were found.
 * @param {string} foundLocation A string describing where the details were found.
 */
function sendNotification(originalMessage, props, wasFound, foundLocation) {
  const notifEmail = props.getProperty('NOTIFICATION_EMAIL');
  const studentName = props.getProperty('STUDENT_NAME');
  const originalSubject = originalMessage.getSubject();
  
  let subject = '';
  let body = '';

  if (wasFound) {
    subject = `✅ Shortlisted! - ${originalSubject}`;
    body = `Hi ${studentName},\n\nCongratulations! Your name was found ${foundLocation} for the email with subject: "${originalSubject}".\n\nPlease check the original email in your college inbox for details.\n\n- Placement Sentinel`;
  } else {
    subject = `❌ Not Found - ${originalSubject}`;
    body = `Hi ${studentName},\n\nThis is an automated notification. The script analyzed the email with subject: "${originalSubject}", but your details were NOT found in the body or its attachments.\n\nYou may want to double-check manually.\n\n- Placement Sentinel`;
  }
  
  MailApp.sendEmail(notifEmail, subject, body);
  Logger.log(`  -> Notification sent to ${notifEmail}.`);
}

/**
 * Gets a Gmail label by name, creating it if it doesn't exist.
 * @param {string} labelName The name of the label.
 * @return {GmailLabel} The Gmail label object.
 */
function getOrCreateLabel(labelName) {
  let label = GmailApp.getUserLabelByName(labelName);
  if (!label) {
    label = GmailApp.createLabel(labelName);
  }
  return label;
}