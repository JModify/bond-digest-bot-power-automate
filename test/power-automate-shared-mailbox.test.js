import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { stripTypeScriptTypes } from "node:module";
import test from "node:test";
import { runInNewContext } from "node:vm";

const flow = JSON.parse(
  readFileSync(
    new URL("../power-automate/shared-mailbox-flow-definition.json", import.meta.url),
    "utf8",
  ),
);
const mailbox = "bondstaffnews@bond.edu.au";
const { On_shared_digest: trigger } = flow.triggers;
const {
  Mailbox_messages,
  Source_message_uri,
  Log_received,
  Get_source,
  Log_source_failure,
  Source_sender,
  Skip_reason,
  If_eligible,
} = flow.actions;
const { Claim_message, If_already_tracked, Process_digest, Outcome, Record_current, Log_outcome } =
  If_eligible.actions;
const { Log_already_tracked, Terminate_duplicate } = If_already_tracked.actions;
const { Log_skipped } = If_eligible.else.actions;
const process = Process_digest.actions;
const { List_attachments, Format_digest, Create_draft, Protect_send, Send_draft, Mark_source_read } =
  process;

test("watches the shared Inbox and accepts eligible digests regardless of Outlook read status", () => {
  assert.equal(flow.parameters.SharedMailboxAddress.defaultValue, mailbox);
  assert.equal(flow.parameters.MailboxGraphIdentity.defaultValue, mailbox);
  assert.equal(trigger.inputs.host.operationId, "SharedMailboxOnNewEmailV2");
  assert.deepEqual(trigger.inputs.parameters, {
    mailboxAddress: "@parameters('SharedMailboxAddress')",
    folderId: "Inbox",
    includeAttachments: false,
    fetchOnlyWithAttachment: false,
  });
  assert.equal(trigger.runtimeConfiguration.concurrency.runs, 1);
  assert.match(trigger.conditions[0].expression, / shared "/);
  assert.match(trigger.conditions[0].expression, /" with you/);
  assert.match(Mailbox_messages.inputs, /graph\.microsoft\.com\/v1\.0\/users\//);
  assert.match(Source_message_uri.inputs, /uriComponent\(coalesce\(triggerBody/);
  assert.match(Get_source.inputs.parameters.Uri, /Source_message_uri.*select=from,sender,body,categories/);
  assert.match(Source_sender.inputs, /body\('Get_source'\)\?\['from'\]\?\['emailAddress'\]\?\['address'\]/);
  assert.doesNotMatch(Skip_reason.inputs, /isRead|Skipped - already read/);
  for (const required of ["Digest Bot Send Started", "@bond.edu.au", "bonduni.sharepoint.com"]) {
    assert.ok(Skip_reason.inputs.includes(required));
  }
  assert.deepEqual(If_eligible.expression.equals, ["@outputs('Skip_reason')", ""]);
  assert.match(List_attachments.inputs.parameters.Uri, /Source_message_uri.*\/attachments/);
  assert.equal(Format_digest.inputs.parameters["ScriptParameters/mailbox"], "@outputs('Source_sender')");
  assert.match(Format_digest.inputs.parameters["ScriptParameters/sourceAttachments"], /List_attachments/);
});

test("claims the original message before formatting and records the send outcome in both tables", () => {
  for (const card of [Claim_message, Record_current]) {
    const { host, parameters } = card.inputs;
    assert.equal(host.operationId, "RunScriptProd");
    assert.equal(parameters.scriptId, "@parameters('MessageStateScriptId')");
    assert.equal(
      parameters["ScriptParameters/messageId"],
      Log_received.inputs.parameters["item/MessageId"],
    );
    assert.equal(parameters["ScriptParameters/runId"], Log_received.inputs.parameters["item/RunId"]);
  }
  assert.equal(Claim_message.inputs.parameters["ScriptParameters/status"], "Processing");
  assert.deepEqual(If_already_tracked.runAfter, { Claim_message: ["Succeeded"] });
  assert.deepEqual(If_already_tracked.expression.equals, [
    "@equals(body('Claim_message')?['result'], true)",
    false,
  ]);
  assert.deepEqual(If_already_tracked.else.actions, {});
  assert.equal(Log_already_tracked.inputs.parameters["item/Status"], "Skipped - already tracked");
  assert.equal(Terminate_duplicate.inputs.runStatus, "Succeeded");
  assert.deepEqual(Terminate_duplicate.runAfter, {
    Log_already_tracked: ["Succeeded", "Failed", "TimedOut"],
  });
  assert.deepEqual(Process_digest.runAfter, { If_already_tracked: ["Succeeded"] });
  assert.deepEqual(Outcome.runAfter, { Process_digest: ["Succeeded", "Failed", "TimedOut"] });
  assert.match(
    Outcome.inputs,
    /equals\(actions\('Send_draft'\)\?\['status'\], 'Succeeded'\), 'Processed'/,
  );
  assert.doesNotMatch(Outcome.inputs, /Mark_source_read|isRead/);
  assert.match(Outcome.inputs, /Send failed or unconfirmed.*Formatting failed/);
  assert.deepEqual(Record_current.runAfter, { Outcome: ["Succeeded"] });
  assert.equal(Record_current.inputs.parameters["ScriptParameters/status"], "@outputs('Outcome')");
  assert.equal(Log_outcome.inputs.parameters["item/Status"], "@outputs('Outcome')");
});

test("creates and sends the draft in the shared mailbox and protects against a repeated send", () => {
  assert.equal(Create_draft.inputs.parameters.Uri, "@outputs('Mailbox_messages')");
  assert.match(Create_draft.inputs.parameters.Body, /Format_digest.*'from'.*SharedMailboxAddress/);
  assert.equal(Protect_send.inputs.parameters.Method, "PATCH");
  assert.equal(Protect_send.inputs.parameters.Uri, "@outputs('Source_message_uri')");
  assert.match(Protect_send.inputs.parameters.Body, /union\(.*Get_source.*Digest Bot Send Started/);
  assert.deepEqual(Protect_send.runAfter, { Log_sending: ["Succeeded", "Failed", "TimedOut"] });
  assert.equal(Send_draft.inputs.parameters.Method, "POST");
  assert.match(Send_draft.inputs.parameters.Uri, /Mailbox_messages.*Create_draft.*\/send/);
  assert.deepEqual(Send_draft.runAfter, { Protect_send: ["Succeeded"] });
  for (const action of [Create_draft, Send_draft]) {
    assert.deepEqual(action.inputs.retryPolicy, { type: "none" });
  }
  assert.deepEqual(process.Log_accepted.runAfter, { Send_draft: ["Succeeded"] });
  assert.deepEqual(Mark_source_read.runAfter, { Log_accepted: ["Succeeded", "Failed", "TimedOut"] });
  assert.equal(Mark_source_read.inputs.host.operationId, "MarkAsRead_V3");
  assert.deepEqual(Mark_source_read.inputs.parameters, {
    messageId: "@coalesce(triggerBody()?['id'], triggerBody()?['Id'])",
    mailboxAddress: "@parameters('SharedMailboxAddress')",
    isRead: true,
  });
});

test("logs progress and terminal outcomes without letting failed log writes gate mail handling", () => {
  const progress = [
    ["Log_received", Log_received, "Received", Get_source],
    ["Log_reading_images", process.Log_reading_images, "Reading inline images", List_attachments],
    ["Log_formatting", process.Log_formatting, "Formatting", Format_digest],
    ["Log_creating_draft", process.Log_creating_draft, "Creating shared mailbox draft", Create_draft],
    ["Log_sending", process.Log_sending, "Sending", Protect_send],
    ["Log_accepted", process.Log_accepted, "Accepted by Exchange", Mark_source_read],
  ];
  for (const [name, log, status, nextAction] of progress) {
    assert.equal(log.inputs.parameters["item/Status"], status);
    assert.deepEqual(nextAction.runAfter, { [name]: ["Succeeded", "Failed", "TimedOut"] });
  }

  for (const log of [
    ...progress.map((entry) => entry[1]),
    Log_source_failure,
    Log_skipped,
    Log_already_tracked,
    Log_outcome,
  ]) {
    assert.equal(log.inputs.host.operationId, "AddRowV2");
    assert.equal(log.inputs.parameters.table, "@parameters('StatusTableId')");
    assert.equal(log.inputs.parameters["item/RunId"], "@workflow()?['run']?['name']");
    assert.match(log.inputs.parameters["item/Subject"], /^@concat\('Subject: '/);
    assert.deepEqual(log.inputs.retryPolicy, { type: "none" });
  }
  assert.deepEqual(Log_source_failure.runAfter, { Get_source: ["Failed", "TimedOut"] });
  assert.equal(Log_skipped.inputs.parameters["item/Status"], "@outputs('Skip_reason')");
  assert.deepEqual(Log_outcome.runAfter, { Record_current: ["Succeeded", "Failed", "TimedOut"] });
});

test("tracks one current row per message and releases only confirmed failures before sending", () => {
  const script = readFileSync(
    new URL("../power-automate/shared-mailbox-message-state.ts", import.meta.url),
    "utf8",
  );
  const update = runInNewContext(stripTypeScriptTypes(script) + "\nmain;");
  const rows = [["", "", "", ""]];
  const table = {
    getHeaderRowRange: () => ({ getValues: () => [["MessageId", "RunId", "Status", "TimeBrisbane"]] }),
    getRowCount: () => rows.length,
    getRangeBetweenHeaderAndTotal: () => ({
      getValues: () => rows.map((row) => [...row]),
      getRow: (index) => ({
        setValues: ([row]) => {
          rows[index] = Array.from(row);
        },
      }),
    }),
    addRow: (_index, row) => rows.push(Array.from(row)),
  };
  const workbook = { getTable: (name) => (name === "DigestBotCurrent" ? table : undefined) };
  const record = (id, run, status) => update(workbook, id, run, status, "2026-12-18 14:15:16");

  assert.equal(record("msg:first", "101", "Processing"), true);
  assert.equal(record("msg:first", "101", "Processing"), true);
  assert.equal(record("msg:first", "102", "Processing"), false);
  assert.equal(record("msg:first", "101", "Formatting failed"), true);
  assert.equal(record("msg:first", "102", "Processing"), true);
  assert.throws(() => record("msg:first", "101", "Processed"), /claim does not match/);
  assert.equal(record("msg:first", "102", "Processed"), true);
  assert.equal(record("msg:first", "103", "Processing"), false);
  assert.equal(record("msg:second", "201", "Processing"), true);
  assert.equal(record("msg:second", "201", "Send failed or unconfirmed"), true);
  assert.equal(record("msg:second", "202", "Processing"), false);
  assert.deepEqual(rows, [
    ["msg:first", "run:102", "Processed", "2026-12-18 14:15:16"],
    ["msg:second", "run:201", "Send failed or unconfirmed", "2026-12-18 14:15:16"],
  ]);
});
