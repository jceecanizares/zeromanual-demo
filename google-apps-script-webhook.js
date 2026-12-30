// ZeroManualHQ Sandbox Google Apps Script (Deploy on main account u/0)
// 1. Create a Google Sheet named "ZeroManual_Sandbox_DB" with tab "Leads"
//    Header row: Timestamp | TicketID | Name | BusinessType | Volume | BiggestLeak | Email | Source
// 2. Paste into Extensions -> Apps Script -> Deploy -> New deployment -> Web app (Execute as: Me, Access: Anyone)
// 3. Paste the Web App URL into WEBHOOK_URL inside index.html

function doPost(e) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Leads");
  var data = JSON.parse(e.postData.contents);
  sheet.appendRow([
    data.timestamp || new Date().toISOString(),
    data.ticketId || "",
    data.name || "",
    data.bizType || "",
    data.volume || "",
    data.leak || "",
    data.email || "",
    data.source || "zeromanual-demo"
  ]);

  var ownerEmail = PropertiesService.getScriptProperties().getProperty("OWNER_ALERT_EMAIL");
  var body =
    "New ZeroManual Demo Submission\n\n" +
    "Ticket: " + data.ticketId + "\n" +
    "Name: " + data.name + "\n" +
    "Business: " + data.bizType + "\n" +
    "Volume: " + data.volume + "\n" +
    "Biggest Leak: " + data.leak + "\n" +
    "Email: " + data.email;

  if (ownerEmail) {
    MailApp.sendEmail(ownerEmail, "[ZeroManual Lead] " + data.ticketId + " - " + data.name, body);
  }
  if (data.email && data.email.indexOf("@") > 0) {
    MailApp.sendEmail(
      data.email,
      "[Demo Alert Preview] " + data.ticketId + " — Your 1-Link Intake Worked!",
      "This is the exact instant alert a business owner receives.\n\n" + body +
      "\n\nWant this cloned for your business in 60 minutes? Just reply to this email."
    );
  }

  return ContentService.createTextOutput(JSON.stringify({ ok: true, ticketId: data.ticketId }))
    .setMimeType(ContentService.MimeType.JSON);
}
