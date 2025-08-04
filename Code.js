function onEdit(e) {
  // Guard clause: only trigger if event is valid
  if (!e) return;

  const sheetName = "Partner Registration"; // or your main sheet name
  const approvedSheetName = "ApprovedPartners";
  const statusColumn = 8; // Column H = 8

  const editedSheet = e.range.getSheet();
  const editedRow = e.range.getRow();
  const editedColumn = e.range.getColumn();

  // Only respond if edit is in the Status column AND in the correct sheet
  if (
    editedSheet.getName() === sheetName &&
    editedColumn === statusColumn &&
    e.value === "Approved"
  ) {
    const rowData = editedSheet.getRange(editedRow, 1, 1, editedSheet.getLastColumn()).getValues()[0];

    const approvedSheet = e.source.getSheetByName(approvedSheetName);

    if (!approvedSheet) {
      SpreadsheetApp.getUi().alert("Sheet 'ApprovedPartners' not found!");
      return;
    }

    // Check for duplicates based on timestamp
    const approvedData = approvedSheet.getDataRange().getValues();
    const timestamp = rowData[0];

    const alreadyExists = approvedData.some(r => r[0] === timestamp);

    if (!alreadyExists) {
      approvedSheet.appendRow(rowData);
    }
  }
}
