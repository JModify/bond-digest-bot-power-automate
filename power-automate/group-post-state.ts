// Claim a group post before formatting and record the outcome before a later run can retry it.
// One flow with sequential runs owns this worksheet.

const worksheetName = "Digest Bot Log";
const previousWorksheetName = "Digest Bot Group Posts";
const headers = ["Post key", "State", "Updated UTC"];
const pending = "Pending";
const processed = "Processed";
const formattingFailed = "Formatting failed";

function main(
  workbook: ExcelScript.Workbook,
  postId: string,
  recordProcessed: boolean,
  recordFormatFailed: boolean = false,
): boolean {
  if (!postId.trim()) throw new Error("The group post ID is required.");
  if (recordProcessed && recordFormatFailed) {
    throw new Error("Choose one outcome for the group post.");
  }
  const recordingOutcome = recordProcessed || recordFormatFailed;

  // A fixed prefix makes every ID an Excel text value, including IDs that start with a symbol.
  const key = "post:" + postId;
  let sheet = workbook.getWorksheet(worksheetName);
  const previousSheet = workbook.getWorksheet(previousWorksheetName);
  if (previousSheet) {
    if (sheet) {
      throw new Error(
        `Both ${worksheetName} and ${previousWorksheetName} exist. Reconcile the log sheets before running the flow.`,
      );
    }
    // Keep the existing claims so a rename cannot make old posts eligible for sending again.
    previousSheet.setName(worksheetName);
    sheet = previousSheet;
  }
  if (!sheet) {
    if (recordingOutcome) throw new Error("The group post was never claimed.");
    sheet = workbook.addWorksheet(worksheetName);
  }

  const used = sheet.getUsedRange(true);
  const updatedAt = new Date().toISOString();
  if (!used) {
    if (recordingOutcome) throw new Error("The group post was never claimed.");
    sheet.getRange("A1:C2").setValues([headers, [key, pending, updatedAt]]);
    return true;
  }

  const rows = used.getValues();
  if (
    used.getRowIndex() !== 0 ||
    used.getColumnIndex() !== 0 ||
    used.getColumnCount() !== headers.length ||
    !headers.every((header, column) => rows[0][column] === header)
  ) {
    throw new Error(`Check the headers on the ${worksheetName} worksheet.`);
  }

  const index = rows.findIndex((row) => row[0] === key);
  if (recordingOutcome) {
    if (index === -1) throw new Error("The group post was never claimed.");
    const outcome = recordProcessed ? processed : formattingFailed;
    const state = rows[index][1];
    if (state === outcome) return true;
    if (state !== pending) return false;
    sheet.getRangeByIndexes(index, 1, 1, 2).setValues([[outcome, updatedAt]]);
    return true;
  }

  if (index !== -1) {
    // Only a confirmed formatting failure is safe to retry. Outlook was never called.
    if (rows[index][1] !== formattingFailed) return false;
    sheet.getRangeByIndexes(index, 1, 1, 2).setValues([[pending, updatedAt]]);
    return true;
  }
  sheet.getRangeByIndexes(rows.length, 0, 1, headers.length).setValues([[key, pending, updatedAt]]);
  return true;
}
