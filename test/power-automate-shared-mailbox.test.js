import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import test from "node:test";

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
const { Process_digest, Log_outcome } = If_eligible.actions;
const { Log_skipped } = If_eligible.else.actions;
const process = Process_digest.actions;
const { List_attachments, Format_digest, Create_draft, Protect_send, Send_draft, Mark_source_read } =
  process;

test("watches the shared Inbox and formats unread SharePoint digests for the original Bond sender", () => {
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
  assert.match(Get_source.inputs.parameters.Uri, /Source_message_uri.*isRead,from,sender,body,categories/);
  assert.match(Source_sender.inputs, /body\('Get_source'\)\?\['from'\]\?\['emailAddress'\]\?\['address'\]/);
  for (const required of ["isRead", "Digest Bot Send Started", "@bond.edu.au", "bonduni.sharepoint.com"]) {
    assert.ok(Skip_reason.inputs.includes(required));
  }
  assert.deepEqual(If_eligible.expression.equals, ["@outputs('Skip_reason')", ""]);
  assert.match(List_attachments.inputs.parameters.Uri, /Source_message_uri.*\/attachments/);
  assert.equal(Format_digest.inputs.parameters["ScriptParameters/mailbox"], "@outputs('Source_sender')");
  assert.match(Format_digest.inputs.parameters["ScriptParameters/sourceAttachments"], /List_attachments/);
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

  for (const log of [...progress.map((entry) => entry[1]), Log_source_failure, Log_skipped, Log_outcome]) {
    assert.equal(log.inputs.host.operationId, "AddRowV2");
    assert.equal(log.inputs.parameters.table, "@parameters('StatusTableId')");
    assert.equal(log.inputs.parameters["item/RunId"], "@workflow()?['run']?['name']");
    assert.match(log.inputs.parameters["item/Subject"], /^@concat\('Subject: '/);
    assert.deepEqual(log.inputs.retryPolicy, { type: "none" });
  }
  assert.deepEqual(Log_source_failure.runAfter, { Get_source: ["Failed", "TimedOut"] });
  assert.equal(Log_skipped.inputs.parameters["item/Status"], "@outputs('Skip_reason')");
  assert.deepEqual(Log_outcome.runAfter, { Process_digest: ["Succeeded", "Failed", "TimedOut"] });
  assert.match(Log_outcome.inputs.parameters["item/Status"], /Processed.*Sent - mark as read failed.*Send failed or unconfirmed.*Formatting failed/);
});
