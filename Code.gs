function doPost(e) {
  try {
    // 👇 Read form data (NOT JSON)
    const data = e.parameter;

    const sheet = SpreadsheetApp
      .openById("173-DwZ9lNElWqxOBNW5IDhG49KAp2J08dHGc8PrhyeU")
      .getSheetByName("FormResponses");

    sheet.appendRow([
      data.full_name || "",
      data.email || "",
      data.mobile || "",
      data.message || "",
      new Date()
    ]);

    // Create Excel
    const excelBlob = createExcelFile(sheet);

    // Send email
    MailApp.sendEmail({
      to: "pankajthakur@virtualclick.co.in",
      subject: "GST Return Form Submission",
      body: "New GST Return data received. Excel file attached.",
      attachments: [excelBlob]
    });

    return ContentService
      .createTextOutput(JSON.stringify({ status: "success" }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: "error", message: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function createExcelFile(sheet) {
  const ss = sheet.getParent();
  const url =
    "https://docs.google.com/spreadsheets/d/" +
    ss.getId() +
    "/export?format=xlsx";

  const token = ScriptApp.getOAuthToken();

  return UrlFetchApp.fetch(url, {
    headers: { Authorization: "Bearer " + token }
  }).getBlob().setName("GST_Return_Data.xlsx");
}
