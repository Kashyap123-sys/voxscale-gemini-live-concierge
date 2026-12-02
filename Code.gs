/**
 * VoxScale — Google Apps Script Serverless Webhook
 * Receives structured lead JSON from the Gemini Live Voice Widget,
 * appends it to Google Sheets, and sends an instant Gmail alert.
 */

const SHEET_NAME = 'Leads';
const NOTIFY_EMAIL = 'your-email@gmail.com'; // Replace with your email address

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);

    if (sheet.getLastRow() === 0) {
      sheet.appendRow(['Timestamp', 'Name', 'Email', 'Company / Website', 'Service Interest', 'Conversation Summary']);
    }

    const timestamp = new Date().toISOString();
    const name = data.name || 'Not provided';
    const email = data.email || 'Not provided';
    const company = data.company || 'Not provided';
    const interest = data.service_interest || 'General Inquiry';
    const summary = data.summary || '';

    sheet.appendRow([timestamp, name, email, company, interest, summary]);

    if (NOTIFY_EMAIL && NOTIFY_EMAIL.includes('@') && NOTIFY_EMAIL !== 'your-email@gmail.com') {
      MailApp.sendEmail({
        to: NOTIFY_EMAIL,
        subject: `🎙️ New Voice Agent Lead: ${name} (${interest})`,
        body: `A website visitor just spoke with your Gemini Live Voice Concierge.\n\n` +
              `Name: ${name}\n` +
              `Email: ${email}\n` +
              `Company: ${company}\n` +
              `Interest: ${interest}\n` +
              `Summary: ${summary}\n\n` +
              `CRM Sheet: ${ss.getUrl()}`
      });
    }

    return ContentService
      .createTextOutput(JSON.stringify({ status: 'success', message: 'Lead logged successfully.' }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet(e) {
  return ContentService
    .createTextOutput(JSON.stringify({ status: 'active', service: 'VoxScale Gemini Voice Webhook' }))
    .setMimeType(ContentService.MimeType.JSON);
}
