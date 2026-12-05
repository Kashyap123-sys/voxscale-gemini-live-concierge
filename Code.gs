function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Frontline_CRM") || ss.insertSheet("Frontline_CRM");

    if (sheet.getLastRow() === 0) {
      sheet.appendRow([
        "Timestamp",
        "Ticket / Escalation ID",
        "Action Type",
        "Name",
        "Email",
        "Company",
        "Service / Reason",
        "Confirmed Slot",
        "Language",
        "Status",
        "Summary"
      ]);
    }

    const action = data.action || "confirm_and_log_ticket";
    const randomNum = Math.floor(1000 + Math.random() * 9000);

    if (action === "check_crm_and_slots") {
      const rows = sheet.getDataRange().getValues();
      const emailToFind = (data.email || "").toLowerCase().trim();
      const existing = rows.some(r => (r[4] || "").toString().toLowerCase().trim() === emailToFind);

      return jsonResponse({
        status: "success",
        crm_tier: existing ? "Returning Enterprise Client" : "New Enterprise Account",
        available_slots: ["11:00 AM IST", "3:30 PM IST", "6:00 PM IST"]
      });
    }

    if (action === "escalate_to_human") {
      const escId = "ESC-" + randomNum;
      sheet.appendRow([
        new Date(),
        escId,
        "HUMAN_ESCALATION",
        data.caller_name || "Unknown Caller",
        data.email || "Not Provided",
        "-",
        data.reason || "Urgent Escalation",
        "Immediate Queue",
        "Auto-Detected",
        "PRIORITY_ESCALATED",
        "Urgency: " + (data.urgency || "HIGH")
      ]);

      return jsonResponse({
        status: "escalated",
        escalation_id: escId,
        assigned_queue: "Tier-2 Enterprise Solutions Architect",
        estimated_wait: "Under 90 seconds"
      });
    }

    // Default: confirm_and_log_ticket
    const ticketId = "VS-" + randomNum;
    sheet.appendRow([
      new Date(),
      ticketId,
      "VERIFIED_BOOKING",
      data.name || "",
      data.email || "",
      data.company || "",
      data.service_interest || "",
      data.confirmed_slot || "",
      data.language_used || "English/Indic",
      "CONFIRMED_READBACK",
      data.summary || ""
    ]);

    return jsonResponse({
      status: "confirmed",
      ticket_id: ticketId,
      message: "Verified ticket logged to Google Sheets CRM."
    });
  } catch (err) {
    return jsonResponse({ status: "error", message: err.toString() });
  }
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
