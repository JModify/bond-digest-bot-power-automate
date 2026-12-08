import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { stripTypeScriptTypes } from "node:module";
import test from "node:test";
import { runInNewContext } from "node:vm";

const code = readFileSync(
  new URL("../power-automate/group-post-state.ts", import.meta.url),
  "utf8",
);
const track = runInNewContext(stripTypeScriptTypes(code) + "\nmain;");
const flow = JSON.parse(
  readFileSync(new URL("../power-automate/group-flow-definition.json", import.meta.url), "utf8"),
);

function workbookFixture(sheetName, rows = []) {
  function setCells(row, column, values) {
    for (const [offset, entries] of values.entries()) {
      const target = (rows[row + offset] ??= []);
      for (const [index, value] of entries.entries()) target[column + index] = value;
    }
  }
  const sheet = {
    setName: (name) => {
      assert.ok(sheetName);
      sheetName = name;
    },
    getUsedRange: () =>
      rows.length
        ? {
            getValues: () => rows.map((row) => [...row]),
            getRowIndex: () => 0,
            getColumnIndex: () => 0,
            getColumnCount: () => rows[0].length,
          }
        : undefined,
    getRange: (address) => {
      assert.equal(address, "A1:C2");
      return { setValues: (values) => setCells(0, 0, values) };
    },
    getRangeByIndexes: (row, column, rowCount, columnCount) => ({
      setValues(values) {
        assert.equal(values.length, rowCount);
        assert.equal(values[0].length, columnCount);
        setCells(row, column, values);
      },
    }),
  };
  const workbook = {
    getWorksheet: (name) => (name === sheetName ? sheet : undefined),
    addWorksheet: (name) => {
      assert.equal(sheetName, undefined);
      sheetName = name;
      return sheet;
    },
  };
  return { rows, workbook };
}

test("claims each group post once and records processing after delivery", () => {
  const { rows, workbook } = workbookFixture();
  const firstPost = "+example/group/post-A=";
  const secondPost = "example/group/post-B=";
  assert.equal(track(workbook, firstPost, false), true);
  assert.ok(workbook.getWorksheet("Digest Bot Log"));
  assert.deepEqual(rows[0], ["Post key", "State", "Updated UTC"]);
  assert.deepEqual(rows[1].slice(0, 2), ["post:" + firstPost, "Pending"]);
  assert.equal(track(workbook, firstPost, false), false);
  assert.equal(track(workbook, secondPost, false), true);
  assert.equal(track(workbook, firstPost, true), true);
  assert.deepEqual(
    rows.map((row) => row[1]),
    ["State", "Processed", "Pending"],
  );
  const processedAt = rows[1][2];
  assert.ok(Number.isFinite(Date.parse(processedAt)));
  assert.equal(track(workbook, firstPost, true), true);
  assert.equal(rows[1][2], processedAt);
  assert.equal(track(workbook, firstPost, false), false);
  assert.equal(rows.length, 3);
});

test("requires an existing claim to finish processing and preserves unrelated worksheet data", () => {
  const { rows, workbook } = workbookFixture();
  assert.throws(() => track(workbook, "unknown-post", true), /never claimed/);
  assert.throws(() => track(workbook, " ", false), /post ID is required/);
  assert.equal(rows.length, 0);
  track(workbook, "valid-post", false);
  assert.throws(() => track(workbook, "unknown-post", true), /never claimed/);
  rows[0][0] = "Unrecognised header";
  assert.throws(() => track(workbook, "another-post", false), /Check the headers/);
  assert.equal(rows.length, 2);
});

test("allows a new claim after a formatting failure without reopening a sent post", () => {
  const { rows, workbook } = workbookFixture();
  const post = "formatting-failed-once";

  assert.equal(track(workbook, post, false), true);
  assert.equal(track(workbook, post, false, true), true);
  assert.equal(rows[1][1], "Formatting failed");
  const failedAt = rows[1][2];
  assert.equal(track(workbook, post, false, true), true);
  assert.equal(rows[1][2], failedAt);

  assert.equal(track(workbook, post, false), true);
  assert.equal(rows[1][1], "Pending");
  assert.equal(track(workbook, post, false), false);
  assert.equal(track(workbook, post, true), true);
  assert.equal(track(workbook, post, false, true), false);
  assert.equal(track(workbook, post, false), false);
  assert.equal(rows[1][1], "Processed");
  assert.equal(rows.length, 2);
});

test("renames the existing worksheet and preserves duplicate protection", () => {
  const previousName = "Digest Bot Group Posts";
  const { rows, workbook } = workbookFixture(previousName, [
    ["Post key", "State", "Updated UTC"],
    ["post:old-processed", "Processed", "2026-11-27T01:00:00.000Z"],
    ["post:old-pending", "Pending", "2026-11-27T01:01:00.000Z"],
  ]);
  const originalSheet = workbook.getWorksheet(previousName);
  const originalRows = structuredClone(rows);
  assert.equal(track(workbook, "old-processed", false), false);
  assert.equal(workbook.getWorksheet("Digest Bot Log"), originalSheet);
  assert.equal(workbook.getWorksheet(previousName), undefined);
  assert.equal(track(workbook, "old-pending", false), false);
  assert.deepEqual(rows, originalRows);
  assert.equal(track(workbook, "old-pending", true), true);
  assert.equal(rows[2][1], "Processed");
});

test("stops when both log worksheets exist", () => {
  const { workbook: current } = workbookFixture("Digest Bot Log");
  const { workbook: previous } = workbookFixture("Digest Bot Group Posts");
  const workbook = {
    getWorksheet: (name) => current.getWorksheet(name) ?? previous.getWorksheet(name),
  };
  assert.throws(
    () => track(workbook, "example-post", false),
    /Both Digest Bot Log and Digest Bot Group Posts exist/,
  );
});

test("the group flow sends formatted digests from Bond Staff News to the original sender", () => {
  const groupApi = "/providers/Microsoft.PowerApps/apis/shared_office365groupsmail";
  const groupId = "@parameters('GroupId')";
  const { On_group_email } = flow.triggers;
  const { Get_group_conversation, If_digest_topic } = flow.actions;
  const threadLoop = If_digest_topic.actions.For_each_thread;
  const postLoop = threadLoop.actions.For_each_post;
  const { Get_group_post, Source_sender, If_Bond_digest } = postLoop.actions;
  const { Claim_post, If_claimed } = If_Bond_digest.actions;
  const { Format_digest, Create_draft, Send_draft, Record_processed, Record_format_failure } =
    If_claimed.actions;

  for (const action of [Format_digest, Claim_post, Record_processed, Record_format_failure]) {
    const { parameters } = action.inputs;
    assert.equal(parameters.source, "@parameters('WorkbookSiteUrl')");
    assert.equal(parameters.drive, "@parameters('WorkbookDriveId')");
    assert.equal(parameters.file, "@parameters('WorkbookId')");
  }

  assert.deepEqual(Object.keys(flow.triggers), ["On_group_email"]);
  assert.equal(On_group_email.inputs.host.operationId, "OnNewEmailInGroup");
  assert.equal(On_group_email.runtimeConfiguration.concurrency.runs, 1);
  for (const card of [On_group_email, Get_group_conversation, Get_group_post]) {
    assert.equal(card.inputs.host.apiId, groupApi);
    assert.equal(card.inputs.parameters.groupId, groupId);
  }
  assert.match(threadLoop.foreach, /triggerBody\(\)\?\['threads'\]/);
  assert.match(postLoop.foreach, /items\('For_each_thread'\)\?\['posts'\]/);
  assert.equal(Get_group_post.inputs.parameters.threadId, "@items('For_each_thread')?['id']");
  assert.equal(Get_group_post.inputs.parameters.postId, "@items('For_each_post')?['id']");
  assert.match(Source_sender.inputs, /\['sender'\]\?\['emailAddress'\]\?\['address'\]/);
  assert.match(
    If_Bond_digest.expression.and[0].equals[0],
    /endsWith\(outputs\('Source_sender'\), '@bond\.edu\.au'\)/,
  );
  assert.equal(
    Format_digest.inputs.parameters["ScriptParameters/mailbox"],
    "@outputs('Source_sender')",
  );
  assert.match(
    Format_digest.inputs.parameters["ScriptParameters/sourceAttachments"],
    /Get_group_post.*\['attachments'\]/,
  );
  assert.deepEqual(Object.keys(If_Bond_digest.actions), ["Claim_post", "If_claimed"]);
  assert.deepEqual(Claim_post.runAfter, {});
  assert.deepEqual(If_claimed.runAfter, { Claim_post: ["Succeeded"] });
  assert.equal(Claim_post.inputs.parameters["ScriptParameters/recordProcessed"], false);
  assert.equal(Claim_post.inputs.parameters["ScriptParameters/recordFormatFailed"], false);
  assert.deepEqual(If_claimed.expression.and[0].equals, ["@body('Claim_post')?['result']", true]);
  assert.deepEqual(Object.keys(If_claimed.else.actions), []);
  assert.deepEqual(Format_digest.runAfter, {});
  assert.deepEqual(Format_digest.inputs.retryPolicy, {
    type: "fixed",
    interval: "PT5S",
    count: 1,
  });
  assert.deepEqual(Format_digest.limit, { timeout: "PT1M" });
  assert.deepEqual(Create_draft.runAfter, { Format_digest: ["Succeeded"] });
  assert.deepEqual(Record_format_failure.runAfter, {
    Format_digest: ["Failed", "TimedOut"],
  });
  assert.deepEqual(Record_format_failure.inputs.host, Claim_post.inputs.host);
  assert.deepEqual(Record_format_failure.inputs.parameters, {
    ...Claim_post.inputs.parameters,
    "ScriptParameters/recordFormatFailed": true,
  });
  assert.deepEqual(Record_format_failure.inputs.retryPolicy, { type: "none" });
  assert.equal(Create_draft.inputs.parameters.Uri, "https://graph.microsoft.com/v1.0/me/messages");
  const from = JSON.stringify({ emailAddress: { address: "bondstaffnews@bond.edu.au" } });
  assert.equal(
    Create_draft.inputs.parameters.Body,
    `@string(setProperty(json(body('Format_digest')?['result']), 'from', json('${from}')))`,
  );
  assert.deepEqual(Send_draft.runAfter, { Create_draft: ["Succeeded"] });
  assert.equal(Send_draft.inputs.parameters.messageId, "@body('Create_draft')?['id']");
  assert.deepEqual(Record_processed.runAfter, { Send_draft: ["Succeeded"] });
  assert.equal(Record_processed.inputs.parameters["ScriptParameters/recordProcessed"], true);
  assert.equal(Record_processed.inputs.parameters["ScriptParameters/recordFormatFailed"], false);
  assert.equal(
    Record_processed.inputs.parameters["ScriptParameters/postId"],
    Claim_post.inputs.parameters["ScriptParameters/postId"],
  );
});
