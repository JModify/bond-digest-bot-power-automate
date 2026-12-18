# Bond Staff News shared mailbox

In SharePoint, choose **Email a news digest** and send it to `bondstaffnews@bond.edu.au`. The flow claims the original message ID, formats the digest, and sends it from the shared mailbox to the original Bond sender. An eligible message can be processed after someone opens it in Outlook. Exchange's acceptance of the send determines the **Processed** status.

For a new deployment, build a flow called **Bond Staff News - Shared Inbox**. The [flow definition](shared-mailbox-flow-definition.json) is a reference for the designer. The steps here use your existing Bond connections.

```mermaid
flowchart TD
    Inbox[Shared Inbox] --> Check{Eligible digest?}
    Check -->|Yes| Claim{Claim granted?}
    Check -->|Skip| Skip[Log skip reason]
    Claim -->|Yes| Format[Format digest and images]
    Claim -->|Declined| Skip
    Format --> Draft[Create shared draft]
    Draft --> Send[Protect and send]
    Send --> Done[Record and log outcome]
```

## Update an existing shared-mailbox flow

1. Replace the **`Skip_reason`** expression under [Check eligibility](#4-read-the-original-and-check-eligibility). You can apply this change first. The existing **Digest Bot Send Started** category still covers earlier send attempts. The updated `Get_source` URI in that section selects the fields the flow uses.
2. In the existing workbook, create the **`DigestBotCurrent`** table and save **Track Digest Bot Message** using the [workbook steps](#1-prepare-the-connection-and-workbook). Keep the live history in **`DigestBotStatus`**.
3. Add **`Claim_message`** and **`If_already_tracked`** above the existing **`Process_digest`** scope. Check the shared mailbox trigger's degree of parallelism is **1**. [Claim the message before processing](#claim-the-message-before-processing)
4. Add or update **`Outcome`** below the scope using the [send-based expression](#6-log-the-outcome). Add **`Record_current`** next and wire **`Log_outcome`** to the same result. If saving reports an invalid reference to `Mark_source_read`, replace the full **`Outcome`** expression in **Inputs → fx** with this version.
5. Save and check delivery and duplicate handling with a [shared-mailbox test run](#test-a-shared-mailbox-run).

## 1. Prepare the connection and workbook

1. In Outlook on the web, use **Open another mailbox** and open `bondstaffnews@bond.edu.au` to confirm you can see its Inbox and Drafts. Select your own Bond account as the Outlook connection on every card. Your **Full Access** and **Send As** permissions let that connection work in the shared mailbox. [Microsoft Graph shared sending permissions](https://learn.microsoft.com/en-us/graph/outlook-send-mail-from-other-user)
2. Open **CSS SharePoint → Documents → General → Digest Bot - Power Automate Script.xlsx** in Excel for the web. Under **Automate**, verify that **Format Bond Staff News** is available. Use the existing script with its current inputs. If you need to restore it, paste [format-staff-news.ts](format-staff-news.ts) into a script with that name and associate it with the workbook. [Associate an Office Script](https://learn.microsoft.com/en-us/office/dev/scripts/develop/script-buttons)
3. Create the tables below in the same workbook. On each new worksheet, enter the headers in row 1. Select the headers and one blank row, choose **Insert → Table**, and select **My table has headers**. Under **Table Design → Table Name**, enter the name below. You can choose the worksheet tab names.
4. In **Automate → New Script**, create a script called **Track Digest Bot Message** and paste the contents of [shared-mailbox-message-state.ts](shared-mailbox-message-state.ts). Save the script so it appears when you configure the Excel actions. [Office Script input and return values](https://learn.microsoft.com/en-us/office/dev/scripts/develop/power-automate-parameters-returns)

| Table name | Headers in order | Suggested tab | Entries |
| --- | --- | --- | --- |
| `DigestBotStatus` | `TimeBrisbane`, `MessageId`, `RunId`, `Sender`, `Subject`, `Status` | **Digest Bot Log Sheet** | One row per timestamped event |
| `DigestBotCurrent` | `MessageId`, `RunId`, `Status`, `TimeBrisbane` | **Digest Bot Current** | One row per original message, initially **Processing**, then the final outcome |

`DigestBotCurrent` stores the claim used to prevent duplicate processing. The **Digest Bot Send Started** Outlook category protects against repeat sends, including when the final Excel write fails. The trigger runs one instance at a time so two runs cannot claim the same message together.

## 2. Create the trigger

In [Power Automate](https://make.powerautomate.com), select **Create → Automated cloud flow**, enter **Bond Staff News - Shared Inbox**, and choose **Office 365 Outlook → When a new email arrives in a shared mailbox (V2)**. Select your Bond Outlook connection.

| Trigger field | Value |
| --- | --- |
| Original Mailbox Address | `bondstaffnews@bond.edu.au` |
| Folder | **Inbox** in the shared mailbox. Enter `Inbox` as a custom value if needed. |
| From, To, CC, To or CC, Subject Filter | Leave blank |
| Only with Attachments | **No** |
| Include Attachments | **No** |
| Settings → Concurrency control | **On**, degree of parallelism **1** |

In the trigger's **Settings → Trigger conditions**, add this condition with the leading `@`. It accepts any quoted SharePoint digest title, including smart quotes. The trigger skips replies and forwards. [Shared mailbox trigger](https://learn.microsoft.com/en-us/connectors/office365/#when-a-new-email-arrives-in-a-shared-mailbox-(v2)) · [Trigger conditions](https://learn.microsoft.com/en-us/power-automate/customize-triggers)

```text
@and(
  not(startsWith(toLower(trim(coalesce(triggerBody()?['subject'], triggerBody()?['Subject'], ''))), 're:')),
  not(startsWith(toLower(trim(coalesce(triggerBody()?['subject'], triggerBody()?['Subject'], ''))), 'fw:')),
  not(startsWith(toLower(trim(coalesce(triggerBody()?['subject'], triggerBody()?['Subject'], ''))), 'fwd:')),
  greater(indexOf(toLower(trim(replace(coalesce(triggerBody()?['subject'], triggerBody()?['Subject'], ''), '“', '"'))), ' shared "'), 0),
  endsWith(toLower(trim(replace(coalesce(triggerBody()?['subject'], triggerBody()?['Subject'], ''), '”', '"'))), '" with you')
)
```

Use the exact names below for actions referenced by expressions. In regular input fields, enter **fx** expressions with the **Expression** editor and omit the leading `@`. Add a card via the **+** on the connecting line. Use the card's **Settings → Run after** to choose when it runs. [Cloud flow designer](https://learn.microsoft.com/en-us/power-automate/flows-designer)

## 3. Configure the status cards

For each `Log_…` card in the following sections, add **Excel Online (Business) → Add a row into a table**. Select **CSS SharePoint**, the **Documents** library, **General → Digest Bot - Power Automate Script.xlsx**, and table **DigestBotStatus**. Power Automate then shows your six columns. Set **Retry policy** to **None** and **Action timeout** to `PT30S` on each status card.

| Column | Value |
| --- | --- |
| TimeBrisbane | **fx** `convertTimeZone(utcNow(), 'UTC', 'E. Australia Standard Time', 'yyyy-MM-dd HH:mm:ss')` |
| MessageId | **fx** `concat('msg:', coalesce(triggerBody()?['id'], triggerBody()?['Id']))` |
| RunId | **fx** `workflow()?['run']?['name']` |
| Sender | **fx** `concat('From: ', coalesce(triggerBody()?['from'], triggerBody()?['From'], ''))` |
| Subject | **fx** `concat('Subject: ', coalesce(triggerBody()?['subject'], triggerBody()?['Subject'], ''))` |
| Status | The value given for each card |

Configure one log card, then right-click it and choose **Copy action** to reuse its workbook and column mappings. Right-click the **+** at the next location to paste an action. Rename it and change **Status** and **Run after**. On a processing action immediately following a log card, select **Is successful**, **Has failed**, and **Has timed out** for that log card. Leave **Is skipped** cleared so a skipped log also skips the corresponding processing action. Excel can take up to 30 seconds to display a newly written row. [Excel connector](https://learn.microsoft.com/en-us/connectors/excelonlinebusiness/#known-issues-and-limitations)

## 4. Read the original and check eligibility

Below the shared mailbox trigger, add these cards in order.

| Card | Action and fields |
| --- | --- |
| `Mailbox_messages` | **Data Operation → Compose**. Set **Inputs** to `https://graph.microsoft.com/v1.0/users/bondstaffnews@bond.edu.au/messages`. |
| `Source_message_uri` | **Data Operation → Compose**. Set **Inputs** using **fx** `concat(outputs('Mailbox_messages'), '/', uriComponent(coalesce(triggerBody()?['id'], triggerBody()?['Id'])))`. |
| `Log_received` | **Add a row into a table**. Set **Status** to `Received`. |
| `Get_source` | **Office 365 Outlook → Send an HTTP request**. Set **Method** to `GET`. Set **URI** using **fx** `concat(outputs('Source_message_uri'), '?$select=from,sender,body,categories')`. Leave **Body** empty. Run after `Log_received` succeeds, fails, or times out. |
| `Source_sender` | **Data Operation → Compose**. Set **Inputs** using **fx** `toLower(trim(coalesce(body('Get_source')?['from']?['emailAddress']?['address'], body('Get_source')?['sender']?['emailAddress']?['address'], '')))`. This uses the original From address, with the sender field as a fallback. |
| `Skip_reason` | **Data Operation → Compose**. Paste the expression below into **Inputs → fx**. |
| `If_eligible` | **Control → Condition**. Compare **fx** `outputs('Skip_reason')` **is equal to** **fx** `''` (an empty string). |

Add one parallel branch at the **+** between `Get_source` and `Source_sender`. Add a `Log_source_failure` status card with `Source read failed`. In **Settings → Run after**, select only **Has failed** and **Has timed out** for `Get_source`. The `Source_sender` branch starts when `Get_source` succeeds. [Add a parallel branch](https://learn.microsoft.com/en-us/power-automate/parallel-modern-approvals#insert-a-parallel-branch-approval-action-for-the-sales-team)

```text
if(
  contains(coalesce(body('Get_source')?['categories'], json('[]')), 'Digest Bot Send Started'),
  'Skipped - send already attempted',
  if(
    or(
      not(endsWith(outputs('Source_sender'), '@bond.edu.au')),
      equals(outputs('Source_sender'), 'bondstaffnews@bond.edu.au')
    ),
    'Skipped - sender outside Bond or shared mailbox',
    if(
      and(
        contains(toLower(coalesce(body('Get_source')?['body']?['content'], '')), 'microsoft 365'),
        contains(toLower(coalesce(body('Get_source')?['body']?['content'], '')), 'bonduni.sharepoint.com')
      ),
      '',
      'Skipped - SharePoint markers missing'
    )
  )
)
```

In **If_eligible → False**, add `Log_skipped`. Set **Status** using **fx** `outputs('Skip_reason')`.

### Claim the message before processing

In **If_eligible → True**, add **Excel Online (Business) → Run script** as `Claim_message`. Select the same workbook as `Format_digest` and the **Track Digest Bot Message** script. Set **Retry policy** to **None**. Use the same workbook and script later in `Record_current`.

| Script input | `Claim_message` | `Record_current` |
| --- | --- | --- |
| `messageId` | **fx** `concat('msg:', coalesce(triggerBody()?['id'], triggerBody()?['Id']))` | Same expression |
| `runId` | **fx** `workflow()?['run']?['name']` | Same expression |
| `status` | Type `Processing` | **fx** `outputs('Outcome')` |
| `timeBrisbane` | **fx** `convertTimeZone(utcNow(), 'UTC', 'E. Australia Standard Time', 'yyyy-MM-dd HH:mm:ss')` | Same expression |

Immediately below `Claim_message`, add **Control → Condition** as `If_already_tracked`. Use **fx** `equals(body('Claim_message')?['result'], true)` **is equal to** **fx** `false`. The condition detects a declined claim.

In **If_already_tracked → True**, copy `Log_skipped` as `Log_already_tracked` and set **Status** to `Skipped - already tracked`. Add **Control → Terminate** below that log card with **Status** set to **Succeeded**. Configure Terminate to run after the log succeeds, fails, or times out. Leave **If_already_tracked → False** empty. [Terminate action](https://learn.microsoft.com/en-us/azure/logic-apps/logic-apps-workflow-actions-triggers#terminate-action)

Below the whole `If_already_tracked` condition, add **Control → Scope** as `Process_digest`. Place it at the same level as `Claim_message`, inside **If_eligible → True**, and run it after the condition succeeds.

## 5. Build `Process_digest`

Add these actions inside the scope in order. Use the **Office 365 Outlook → Send an HTTP request** action for every HTTP card. The message paths target the shared mailbox. This preserves the formatter's inline images and keeps Drafts and Sent Items in that mailbox under the normal Exchange configuration. [Outlook connector](https://learn.microsoft.com/en-us/connectors/office365/#send-an-http-request) · [Graph draft and send](https://learn.microsoft.com/en-us/graph/outlook-create-send-messages)

| Order | Card | Configuration |
| --- | --- | --- |
| 1 | `Log_reading_images` | **Status** `Reading inline images` |
| 2 | `List_attachments` | **Method** `GET`. **URI** **fx** `concat(outputs('Source_message_uri'), '/attachments?$top=100')`. |
| 3 | `Log_formatting` | **Status** `Formatting` |
| 4 | `Format_digest` | **Excel Online (Business) → Run script**. Select **Format Bond Staff News** in the same workbook. Use the inputs below. |
| 5 | `Log_creating_draft` | **Status** `Creating shared mailbox draft` |
| 6 | `Create_draft` | **Method** `POST`. **URI** **fx** `outputs('Mailbox_messages')`. **Content-Type** `application/json`. Use the **Body** expression below. |
| 7 | `Log_sending` | **Status** `Sending` |
| 8 | `Protect_send` | **Method** `PATCH`. **URI** **fx** `outputs('Source_message_uri')`. **Content-Type** `application/json`. Use the **Body** expression below. |
| 9 | `Send_draft` | **Method** `POST`. **URI** **fx** `concat(outputs('Mailbox_messages'), '/', uriComponent(body('Create_draft')?['id']), '/send')`. Leave **Body** empty. |
| 10 | `Log_accepted` | **Status** `Accepted by Exchange` |
| 11 (optional) | `Mark_source_read` | **Office 365 Outlook → Mark as read or unread (V3)**. **Message Id** **fx** `coalesce(triggerBody()?['id'], triggerBody()?['Id'])`. **Original Mailbox Address** `bondstaffnews@bond.edu.au`. **Mark as** **Read** or **Yes**. |

Keep **Run after** set to success between these cards except when a processing card follows a log card. In that case, select success, failure and timeout on the log. `Send_draft` runs only when `Protect_send` succeeds and uses the **new shared mailbox draft ID**. If you want the flow to mark the **original Inbox message** as read, add `Mark_source_read` after `Log_accepted`. [Send a Graph draft](https://learn.microsoft.com/en-us/graph/api/message-send) · [Mark as read](https://learn.microsoft.com/en-us/connectors/office365/#mark-as-read-or-unread-(v3))

For `Get_source`, `List_attachments`, `Format_digest`, `Protect_send` and the optional `Mark_source_read`, set **Retry policy → Fixed interval**, **Count** `1`, **Interval** `PT5S`, and **Action timeout** `PT1M`. Set **Retry policy → None** on `Create_draft` and `Send_draft` because Exchange might have accepted a request that timed out. Enable **Secure inputs** and **Secure outputs** where available on cards handling email content. The action timeout bounds the retry and asynchronous response window. Individual requests use the connector timeout. [Action settings](https://learn.microsoft.com/en-us/power-automate/flows-designer#settings)

### `Format_digest` inputs

| Script input | Value |
| --- | --- |
| `sourceHtml` | **fx** `coalesce(body('Get_source')?['body']?['content'], '')` |
| `sourceAttachments` | **fx** `string(coalesce(body('List_attachments')?['value'], json('[]')))` |
| `mailbox` | **fx** `outputs('Source_sender')`. This parameter is the formatted message's **To** address. |
| `brisbaneDate` | **fx** `convertTimeZone(utcNow(), 'UTC', 'E. Australia Standard Time', 'yyyy-MM-dd')` |
| `careersWeekday` | Keep the weekday set in your current flow, normally `Wednesday`. |

If you store the Office Script file in a SharePoint library, choose **Run script from SharePoint library** and pick the file in its script fields. The workbook and inputs above apply to that action too. [Run Office Scripts in Power Automate](https://learn.microsoft.com/en-us/office/dev/scripts/develop/power-automate-integration#excel-connector)

### `Create_draft` body

This expression keeps the formatted HTML, inline attachments and original sender from the script, and sets the outbound From address to the shared mailbox. [Create a draft](https://learn.microsoft.com/en-us/graph/api/user-post-messages)

```text
string(setProperty(
  json(body('Format_digest')?['result']),
  'from',
  json('{"emailAddress":{"address":"bondstaffnews@bond.edu.au"}}')
))
```

### `Protect_send` body

This adds a category to the original before the send call so a replay cannot make a second send attempt. The union preserves other categories already on the message. [Update message categories](https://learn.microsoft.com/en-us/graph/api/message-update)

```text
string(setProperty(
  json('{}'),
  'categories',
  union(coalesce(body('Get_source')?['categories'], json('[]')), createArray('Digest Bot Send Started'))
))
```

## 6. Log the outcome

Add a **Data Operation → Compose** card called `Outcome` below the **Process_digest scope itself**, still inside **If_eligible → True**. In **Settings → Run after**, select **Is successful**, **Has failed**, and **Has timed out** for `Process_digest`. Paste this into **Inputs → fx**. `Send_draft` succeeding records **Processed** even if the optional mark-as-read action fails.

```text
if(
  equals(actions('Send_draft')?['status'], 'Succeeded'),
  'Processed',
  if(
    contains(createArray('Failed', 'TimedOut'), actions('Send_draft')?['status']),
    'Send failed or unconfirmed',
    if(
      not(equals(actions('List_attachments')?['status'], 'Succeeded')),
      'Attachment read failed',
      if(
        not(equals(actions('Format_digest')?['status'], 'Succeeded')),
        'Formatting failed',
        if(
          not(equals(actions('Create_draft')?['status'], 'Succeeded')),
          'Draft creation failed',
          'Send protection failed'
        )
      )
    )
  )
)
```

Below `Outcome`, add **Excel Online (Business) → Run script** as `Record_current`. Use **Track Digest Bot Message** with the [script inputs above](#claim-the-message-before-processing), set **Retry policy** to **None**, and run it after `Outcome` succeeds. This updates the row created by `Claim_message`.

Place `Log_outcome` immediately below `Record_current`. Set **Status** to **fx** `outputs('Outcome')` and select **Is successful**, **Has failed**, and **Has timed out** for `Record_current` under **Run after**. The history can record the outcome even if the current row update fails.

## 7. Test and cut over

### Test a shared-mailbox run

1. Save and enable **Bond Staff News - Shared Inbox**. In SharePoint, send an approved test digest to `bondstaffnews@bond.edu.au` and open it in the shared Inbox as soon as it arrives. Confirm the original sender receives the formatted email **from** `bondstaffnews@bond.edu.au` and the inline images display. You can also resubmit a test run the previous flow skipped solely because the original was read, provided the original is still in the Inbox.
2. Find the `MessageId` in both tables. `DigestBotCurrent` should have one row showing **Processed**. `DigestBotStatus` should contain the individual events through **Processed**.
3. Resubmit the successful run once. Check that the history shows **Skipped - send already attempted** or **Skipped - already tracked**, `Send_draft` is skipped, and there is still one current row for the original message.

### Move from the SDC group flow

1. After the shared mailbox test succeeds, turn off the old **SDC digest flow** with the group trigger and let active runs finish. Keep the old flow available for rollback.
2. To preserve its workbook history, rename the group worksheet to **Digest Bot Group Archive**. Its original name may be **Digest Bot Log** or **Digest Bot Group Posts**. If reverting to the group flow, first turn off the shared flow and restore the original name so the group script finds its history.
3. Update the Digest Bot site's **Automatic** address. In [Service Desk Central Admin](https://bond-sdc.com/admin), open **System → Environment settings**. Set **Processing Method** to **Other** and **Digest email address** to `bondstaffnews@bond.edu.au`. An older UI calls that field **Microsoft 365 digest group**. Select **Save .env** and wait for the saved confirmation. Then select **Pull latest and restart sites** and verify that [Digest Bot](https://digest.bond-sdc.com/) displays the new address.

To update the address from WinSCP, edit the existing `~/bond-sdc/bond-digest-bot/.env`. Replace the current values for these two keys. If there is a duplicate key in an admin-managed block at the end of the file, edit its value there too.

```dotenv
DIGEST_PROCESSING_METHOD=other
DIGEST_GROUP_ADDRESS=bondstaffnews@bond.edu.au
```

Save the file and run this once from the WinSCP terminal. If your deployment uses Compose without the admin updater, omit `-f compose.updater.yaml`.

```bash
cd ~/bond-sdc/bond-digest-bot && git pull --ff-only origin main && sudo -n docker compose -f compose.yaml -f compose.updater.yaml up -d --build --force-recreate --wait digest-bot
```

## Use the log to recover a run

Check `DigestBotCurrent` for the last recorded state. Filter `DigestBotStatus` by `MessageId` for the history of one email or by `RunId` for one attempt. The current table prefixes its run IDs with `run:` to keep them as text in Excel. Ordinary messages that fail the trigger's subject check never enter the flow.

| Last status | What to check |
| --- | --- |
| **Source read failed** | Open `Get_source` in run history. Check the shared mailbox connection and permissions. If Graph cannot resolve the SMTP address, use the shared mailbox's Entra object ID or UPN in `Mailbox_messages`. |
| **Processing** | Check the run identified by `RunId`. If the run has finished, inspect `Record_current`, the final history row, and `Send_draft` before attempting recovery. A second run will decline an active claim. |
| **Attachment read failed**, **Formatting failed**, **Draft creation failed** | Open the failed action. After correcting the error, resubmit the run to retry the original message. Inspect shared Drafts for a leftover draft if draft creation timed out. |
| **Send protection failed** | Check `Protect_send` in run history and whether Outlook saved the category. Check shared Drafts and Sent Items before recovery. |
| **Send failed or unconfirmed** | Check shared Sent Items and verify delivery with the recipient. If you establish that Exchange did not send the message, use the existing draft for manual recovery. |
| **Processed** | Exchange accepted the send. For delivery issues, check shared Sent Items and Exchange message trace. If the optional mark-as-read action failed, its error is visible in run history. |

If `Create_draft` or `Send_draft` returns **403**, verify that the connected Bond user has Full Access and Send As for this mailbox. Have the Bond Microsoft 365 administrator check the delegated Outlook connector access if the permissions are correct. [Sending from a shared mailbox with Graph](https://learn.microsoft.com/en-us/graph/outlook-send-mail-from-other-user)
