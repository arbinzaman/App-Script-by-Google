
function onEdit(e) {
  try {
    if (!e) return;

    const lock = LockService.getScriptLock();
    lock.waitLock(10000); // wait up to 10s

    const sheetName = "Partner Registration";
    const applicant = "Partner";
    const approvedSheetName = "Approved";
    const rejectedSheetName = "Rejected";
    const statusColumn = 9;    // Column I
    const emailColumn = 2;     // Column B
    const nameColumn = 3;      // Column C
    const phoneColumn = 5;     // Column E   
    const reasonColumn = 10;   // Column J
    const lineManagerEmail = "arbinzmn@gmail.com";
    // const lineManagerEmail = "arifur.rahman@anwargroup.com";

    const editedSheet = e.range.getSheet();
    const editedRow = e.range.getRow();
    const editedColumn = e.range.getColumn();

    if (editedSheet.getName() !== sheetName || editedColumn !== statusColumn) {
      lock.releaseLock();
      return;
    }

    const status = (editedSheet.getRange(editedRow, statusColumn).getValue() || "")
      .toString().trim().toLowerCase();

    if (status !== "approved" && status !== "rejected") {
      lock.releaseLock();
      return;
    }

    const rowData = editedSheet.getRange(editedRow, 1, 1, editedSheet.getLastColumn()).getValues()[0];
    const timestampRaw = rowData[0];
    if (!timestampRaw) {
      lock.releaseLock();
      return;
    }
    const timestamp = formatTimestamp(timestampRaw);

    const applicantEmail = rowData[emailColumn - 1];
    const applicantName = rowData[nameColumn - 1];
    const applicantPhone = rowData[phoneColumn - 1];
    const rejectionReason = rowData[reasonColumn - 1];

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const approvedSheet = ss.getSheetByName(approvedSheetName);
    const rejectedSheet = ss.getSheetByName(rejectedSheetName);

    // Remove old entries before adding new
    batchDeleteRowsByTimestamp(approvedSheet, timestamp);
    batchDeleteRowsByTimestamp(rejectedSheet, timestamp);

    


    const approvedApplicantBody = `
  <div style="font-family: Arial, sans-serif; color: #333;">
    <h1 style="color: #2E7D32;">Application Approved</h1>
    <p>Dear <strong>${applicantName}</strong>,</p>
    <p>We are pleased to inform you that your application has been <strong style="color: #2E7D32;">approved</strong>.</p>
    <table style="border-collapse: collapse; margin-top: 20px;">
      <tr><td style="padding: 8px; font-weight: bold;">Name:</td><td style="padding: 8px;">${applicantName}</td></tr>
      <tr><td style="padding: 8px; font-weight: bold;">Phone Number:</td><td style="padding: 8px;">${applicantPhone}</td></tr>
      <tr><td style="padding: 8px; font-weight: bold;">Email:</td><td style="padding: 8px;">${applicantEmail}</td></tr>
    </table>
    <p>Thank you for your interest and we look forward to working with you.</p>
    <p>Best regards,<br>Anwar Technologies</p>
  </div>
`;

    const managerApprovedBody = `
  <div style="font-family: Arial, sans-serif; color: #333;">
    <h2 style="color: #2E7D32;">Approval Notification</h2>
    <table style="border-collapse: collapse; margin-top: 20px;">
      <tr><td style="padding: 8px; font-weight: bold;">Name:</td><td style="padding: 8px;">${applicantName}</td></tr>
      <tr><td style="padding: 8px; font-weight: bold;">Phone Number:</td><td style="padding: 8px;">${applicantPhone}</td></tr>
      <tr><td style="padding: 8px; font-weight: bold;">Email:</td><td style="padding: 8px;">${applicantEmail}</td></tr>
    </table>
  </div>
`;

    const rejectedApplicantBody = `
  <div style="font-family: Arial, sans-serif; color: #333;">
    <h1 style="color: #C62828;">Application Rejected</h1>
    <p>Dear <strong>${applicantName}</strong>,</p>
    <p>We regret to inform you that your application has been <strong style="color: #C62828;">rejected</strong>.</p>
    <table style="border-collapse: collapse; margin-top: 20px;">
      <tr><td style="padding: 8px; font-weight: bold;">Reason:</td><td style="padding: 8px;">${rejectionReason || "Not specified"}</td></tr>
      <tr><td style="padding: 8px; font-weight: bold;">Name:</td><td style="padding: 8px;">${applicantName}</td></tr>
      <tr><td style="padding: 8px; font-weight: bold;">Phone Number:</td><td style="padding: 8px;">${applicantPhone}</td></tr>
      <tr><td style="padding: 8px; font-weight: bold;">Email:</td><td style="padding: 8px;">${applicantEmail}</td></tr>
    </table>
    <p>Thank you for your time and interest. We wish you all the best in your future endeavors.</p>
    <p>Best regards,<br>Anwar Technologies</p>
  </div>
`;

    const managerRejectedBody = `
  <div style="font-family: Arial, sans-serif; color: #333;">
    <h2 style="color: #C62828;">Rejection Notification</h2>
    <table style="border-collapse: collapse; margin-top: 20px;">
      <tr><td style="padding: 8px; font-weight: bold;">Reason:</td><td style="padding: 8px;">${rejectionReason || "Not specified"}</td></tr>
      <tr><td style="padding: 8px; font-weight: bold;">Name:</td><td style="padding: 8px;">${applicantName}</td></tr>
      <tr><td style="padding: 8px; font-weight: bold;">Phone Number:</td><td style="padding: 8px;">${applicantPhone}</td></tr>
      <tr><td style="padding: 8px; font-weight: bold;">Email:</td><td style="padding: 8px;">${applicantEmail}</td></tr>
    </table>
  </div>
`;


    // Send based on status
    if (status === "approved") {
      approvedSheet.appendRow(rowData);

      sendHTMLEmail(applicantEmail, `${applicant} Approved`, approvedApplicantBody);
      sendHTMLEmail(lineManagerEmail, `${applicant} Approved`, managerApprovedBody);

    } else if (status === "rejected") {
      rejectedSheet.appendRow(rowData);

      sendHTMLEmail(applicantEmail, `${applicant} Rejected`, rejectedApplicantBody);
      sendHTMLEmail(lineManagerEmail, `${applicant} Rejected`, managerRejectedBody);
    }

    lock.releaseLock();

  } catch (error) {
    Logger.log("Error in onEdit: " + error);
  }
}

function formatTimestamp(ts) {
  if (ts instanceof Date) return ts.toISOString();
  return ts.toString().trim();
}

function batchDeleteRowsByTimestamp(sheet, timestamp) {
  if (!sheet) return;
  const data = sheet.getDataRange().getValues();
  const rowsToDelete = [];
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] && formatTimestamp(data[i][0]) === timestamp) {
      rowsToDelete.push(i + 1);
    }
  }
  rowsToDelete.sort((a, b) => b - a);
  for (const rowIndex of rowsToDelete) {
    sheet.deleteRow(rowIndex);
  }
}

function sendHTMLEmail(to, subject, htmlBody) {
  if (to) {
    MailApp.sendEmail({
      to: to,
      subject: subject,
      htmlBody: htmlBody
    });
  }
}



