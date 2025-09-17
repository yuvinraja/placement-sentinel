function setupConfiguration() {
  const scriptProperties = PropertiesService.getScriptProperties();

  // --- 1. PERSONAL DETAILS (IMPORTANT: FILL THIS OUT) ---
  scriptProperties.setProperty('STUDENT_NAME', 'Your Full Name'); // e.g., 'Arjun Kumar'
  scriptProperties.setProperty('REGISTRATION_NO', 'YourReg12345'); // e.g., 'RA1911003010123'
  scriptProperties.setProperty('NOTIFICATION_EMAIL', 'your.personal.email@example.com');

  // --- 2. EMAIL FILTERING ---
  // Add all possible sender emails from your placement office
  const placementSenders = ['placements@yourcollege.edu', 'placement.office@yourcollege.edu', 'noreply@yourcollege.edu'];
  scriptProperties.setProperty('SENDER_LIST', JSON.stringify(placementSenders));
  
  // A label to apply to processed emails to avoid re-checking them.
  // IMPORTANT: Create this label in your Gmail first!
  scriptProperties.setProperty('PROCESSED_LABEL', 'Sentinel-Processed');

  // --- 3. HEURISTIC SCORING RULES ---
  const positiveKeywords = {'shortlisted': 10, 'selected': 10, 'congratulations': 8, 'results': 5, 'attachment': 5, 'attached': 5};
  const negativeKeywords = {'webinar': -5, 'seminar': -5, 'apply': -5, 'jds': -5, 'job description': -5, 'invitation': -5};
  
  scriptProperties.setProperty('POSITIVE_KEYWORDS', JSON.stringify(positiveKeywords));
  scriptProperties.setProperty('NEGATIVE_KEYWORDS', JSON.stringify(negativeKeywords));
  scriptProperties.setProperty('SENDER_BONUS', '10');
  scriptProperties.setProperty('ATTACHMENT_BONUS', '15');
  scriptProperties.setProperty('SCORE_THRESHOLD', '20'); // The minimum score to be considered a shortlist
}