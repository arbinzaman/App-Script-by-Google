function onEdit(e) {
  if (!e) return;

  const sheetName = "Partner Registration";
  const approvedSheetName = "ApprovedPartners";
  const rejectedSheetName = "RejectedPartners";
  const statusColumn = 8; // H column
  const remarksColumn = 9; // I column

  const editedSheet = e.range.getSheet();
  const editedRow = e.range.getRow();
  const editedColumn = e.range.getColumn();

  if (editedSheet.getName() !== sheetName || editedColumn !== statusColumn) return;

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(5000);
  } catch (err) {
    Logger.log("Could not get lock: " + err);
    return;
  }

  const rowData = editedSheet.getRange(editedRow, 1, 1, editedSheet.getLastColumn()).getValues()[0];
  const status = rowData[statusColumn - 1];
  const remarks = rowData[remarksColumn - 1];
  const timestamp = rowData[0];
  const email = rowData[2];

  if (status === "Approved") {
    const approvedSheet = e.source.getSheetByName(approvedSheetName);
    if (!approvedSheet) {
      SpreadsheetApp.getUi().alert("Sheet 'ApprovedPartners' not found!");
      lock.releaseLock();
      return;
    }
    const approvedData = approvedSheet.getDataRange().getValues();
    const alreadyExists = approvedData.some(row => row[0] === timestamp || row[2] === email);
    if (!alreadyExists) {
      approvedSheet.appendRow(rowData);
      sendNotificationEmail("Approved", rowData);
    }
  } else if (status === "Rejected") {
    const rejectedSheet = e.source.getSheetByName(rejectedSheetName);
    if (!rejectedSheet) {
      SpreadsheetApp.getUi().alert("Sheet 'RejectedPartners' not found!");
      lock.releaseLock();
      return;
    }
    const rejectedData = rejectedSheet.getDataRange().getValues();
    const alreadyExists = rejectedData.some(row => row[0] === timestamp || row[2] === email);
    if (!alreadyExists) {
      rejectedSheet.appendRow(rowData);
      sendNotificationEmail("Rejected", rowData, remarks);
    }
  }

  lock.releaseLock();
}

function sendNotificationEmail(action, rowData, remarks = "") {
  const managerEmail = "arbinzmn@gmail.com";
  const partnerName = rowData[1] || "N/A";
  const partnerEmail = rowData[2] || "N/A";

  let subject = `Partner ${action}: ${partnerName}`;
  let body = `Hello,\n\n` +
    `The following partner has been ${action.toLowerCase()}:\n` +
    `Name: ${partnerName}\n` +
    `Email: ${partnerEmail}\n`;

  if (action === "Rejected") {
    body += `Remarks: ${remarks || "No remarks provided"}\n`;
  }

  body += `\nRegards,\nYour Automated System`;

  MailApp.sendEmail(managerEmail, subject, body);
}


// function onEdit(e) {
//   MailApp.sendEmail(Session.getActiveUser().getEmail(), "onEdit Trigger Test", "This confirms your installable trigger works!");
// }
// function authorizeMail() {
//   MailApp.sendEmail(Session.getActiveUser().getEmail(), "Authorize Mail Access", "Test email to authorize sending email.");
// }

