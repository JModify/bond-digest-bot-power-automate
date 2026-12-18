// Claim a shared Inbox message before processing, then record that run's outcome.
// The shared mailbox trigger runs one instance at a time.

function main(
  workbook: ExcelScript.Workbook,
  messageId: string,
  runId: string,
  status: string,
  timeBrisbane: string,
): boolean {
  const table = workbook.getTable("DigestBotCurrent");
  if (!table) throw new Error("Create the DigestBotCurrent table first.");

  const headers = ["MessageId", "RunId", "Status", "TimeBrisbane"];
  const actual = table.getHeaderRowRange().getValues()[0];
  if (actual.length !== headers.length || headers.some((name, i) => actual[i] !== name)) {
    throw new Error("Check the four DigestBotCurrent column names and their order.");
  }
  if (!messageId.startsWith("msg:") || messageId.length <= 4 || !runId.trim()) {
    throw new Error("The original message ID and flow run ID are required.");
  }

  const body = table.getRowCount() > 0 ? table.getRangeBetweenHeaderAndTotal() : undefined;
  const rows = body ? body.getValues() : [];
  const index = rows.findIndex((row) => row[0] === messageId);
  // The prefix keeps long run IDs as text when Excel stores the row.
  const runKey = "run:" + runId;
  const next = [messageId, runKey, status, timeBrisbane];
  const claiming = status === "Processing";

  if (index < 0) {
    if (!claiming) throw new Error("This run has no claim to update.");

    const empty = rows.findIndex((row) => row.every((value) => value === ""));
    if (body && empty >= 0) body.getRow(empty).setValues([next]);
    else table.addRow(-1, next);
    return true;
  }

  const previousRun = rows[index][1];
  const previousStatus = rows[index][2];
  if (claiming) {
    if (previousRun === runKey && previousStatus === "Processing") return true;

    // These failures occur before Send_draft can run.
    const retryable = ["Attachment read failed", "Formatting failed", "Draft creation failed"];
    if (!retryable.includes(String(previousStatus))) return false;
  } else {
    if (previousRun !== runKey || (previousStatus !== "Processing" && previousStatus !== status)) {
      throw new Error("The saved claim does not match this run's outcome.");
    }
    if (previousStatus === status) return true;
  }

  table.getRangeBetweenHeaderAndTotal().getRow(index).setValues([next]);
  return true;
}
