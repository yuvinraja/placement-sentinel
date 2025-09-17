# Placement Sentinel

An automated Google Apps Script that monitors a Gmail account for campus placement shortlists, intelligently parses them, and sends instant notifications if your name is found.

## Overview

During campus placements, our college sends emails with attached Excel sheets or in-body lists of shortlisted candidates. Manually checking every email and searching every list is tedious and stressful. This script automates the entire process, providing peace of mind and instant updates.

## Features

- **Automated Monitoring:** Runs automatically every 15 minutes to check for new emails.
- **Intelligent Classification:** Uses a heuristic scoring model to identify shortlist emails, even with inconsistent subjects or senders.
- **Multi-Format Parsing:** Searches for details in both the email body and attached files (`.xlsx`, `.csv`, `.pdf`).
- **Instant Notifications:** Sends a clear "Shortlisted" or "Not Found" email to a personal address.
- **Robust & Resilient:** Includes cleanup, error handling, and uses labels to avoid re-processing emails.

## Technology Stack

- **Platform:** Google Apps Script
- **Language:** JavaScript (ES5)
- **Google Services:** GmailApp, DriveApp, SpreadsheetApp, PropertiesService
- **Version Control & Management:** Git, GitHub, `clasp`

## How It Works

1.  **Trigger:** A time-based trigger runs the main script every 15 minutes.
2.  **Fetch & Filter:** It searches for unread emails from specified placement office senders.
3.  **Classify:** Each email is scored based on keywords (e.g., "shortlisted", "results") and attributes (e.g., has an attachment). If the score exceeds a threshold, it's processed.
4.  **Search:** The script first checks the email body. If nothing is found, it proceeds to check any attachments. Excel/PDF files are temporarily converted to Google Sheets for parsing.
5.  **Notify & Cleanup:** A detailed notification is sent based on the result. The original email is then marked as processed to prevent duplicate checks.