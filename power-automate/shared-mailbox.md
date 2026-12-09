# Bond Staff News shared mailbox

In SharePoint, choose **Email a news digest** and send it to `bondstaffnews@bond.edu.au`. The flow reads the shared Inbox, formats the digest, and returns it to the original Bond sender from `bondstaffnews@bond.edu.au`. Exchange saves the draft and sends it through the shared mailbox. After Exchange accepts the send, the flow marks the original message as read.

Build a new flow called **Bond Staff News - Shared Inbox** so the existing SDC group flow remains available during setup. The [flow definition](shared-mailbox-flow-definition.json) is a reference for the designer. The steps here use your existing Bond connections and work without a package import.

```mermaid
flowchart TD
    Inbox[Shared Inbox] --> Check{Eligible digest?}
    Check -->|Yes| Format[Format digest and images]
    Check -->|Skip| Skip[Log reason]
    Format --> Draft[Create shared draft]
    Draft --> Send[Protect and send]
    Send --> Read[Mark original as read]
    Read --> Done[Log outcome]
```

## 1. Prepare the connection and workbook

1. In Outlook on the web, use **Open another mailbox** and open `bondstaffnews@bond.edu.au` to confirm you can see its Inbox and Drafts. Select your own Bond account as the Outlook connection on every card. Your **Full Access** and **Send As** permissions let that connection work in the shared mailbox. [Microsoft Graph shared sending permissions](https://learn.microsoft.com/en-us/graph/outlook-send-mail-from-other-user)
2. Open **CSS SharePoint → Documents → General → Digest Bot - Power Automate Script.xlsx** in Excel for the web. Under **Automate**, verify that **Format Bond Staff News** is available. Use the existing script with its current inputs. If you need to restore it, paste [format-staff-news.ts](format-staff-news.ts) into a script with that name and associate it with the workbook. [Associate an Office Script](https://learn.microsoft.com/en-us/office/dev/scripts/develop/script-buttons)
3. Create a worksheet called **Shared Mailbox Setup**. Enter `TimeBrisbane`, `MessageId`, `RunId`, `Sender`, `Subject`, and `Status` into cells **A1:F1**. Select **A1:F2**, choose **Insert → Table**, and select **My table has headers**. Under **Table Design**, set **Table Name** to `DigestBotStatus`. The cutover steps move this table onto the worksheet named **Digest Bot Log** and preserve the old group history.

The workbook hosts the existing formatting script and contains the status table. Status writes are informational. Outlook's read state and a **Digest Bot Send Started** category on the original message handle repeat events and resubmissions.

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

Configure one log card, then right-click it and choose **Copy action** to reuse its workbook and column mappings. Right-click the **+** at the next location to paste an action. Rename it and change **Status** and **Run after**. For a processing action immediately following a log card, set **Run after** on that log to **Is successful**, **Has failed**, and **Has timed out**. Leave **Is skipped** cleared so a skipped log also skips the corresponding processing action. Excel can take up to 30 seconds to display a newly written row. [Excel connector](https://learn.microsoft.com/en-us/connectors/excelonlinebusiness/#known-issues-and-limitations)

## 4. Read the original and check eligibility

Below the shared mailbox trigger, add these cards in order.

| Card | Action and fields |
| --- | --- |
| `Mailbox_messages` | **Data Operation → Compose**. Set **Inputs** to `https://graph.microsoft.com/v1.0/users/bondstaffnews@bond.edu.au/messages`. |
| `Source_message_uri` | **Data Operation → Compose**. Set **Inputs** using **fx** `concat(outputs('Mailbox_messages'), '/', uriComponent(coalesce(triggerBody()?['id'], triggerBody()?['Id'])))`. |
| `Log_received` | **Add a row into a table**. Set **Status** to `Received`. |
| `Get_source` | **Office 365 Outlook → Send an HTTP request**. Set **Method** to `GET`. Set **URI** using **fx** `concat(outputs('Source_message_uri'), '?$select=isRead,from,sender,body,categories')`. Leave **Body** empty. Run after `Log_received` succeeds, fails, or times out. |
| `Source_sender` | **Data Operation → Compose**. Set **Inputs** using **fx** `toLower(trim(coalesce(body('Get_source')?['from']?['emailAddress']?['address'], body('Get_source')?['sender']?['emailAddress']?['address'], '')))`. This uses the original From address, with the sender field as a fallback. |
| `Skip_reason` | **Data Operation → Compose**. Paste the expression below into **Inputs → fx**. |
| `If_eligible` | **Control → Condition**. Compare **fx** `outputs('Skip_reason')` **is equal to** **fx** `''` (an empty string). |

Add one parallel branch at the **+** between `Get_source` and `Source_sender`. Add a `Log_source_failure` status card with `Source read failed`. In **Settings → Run after**, select only **Has failed** and **Has timed out** for `Get_source`. The `Source_sender` branch starts when `Get_source` succeeds. [Add a parallel branch](https://learn.microsoft.com/en-us/power-automate/parallel-modern-approvals#insert-a-parallel-branch-approval-action-for-the-sales-team)

```text
if(
  equals(body('Get_source')?['isRead'], true),
  'Skipped - already read',
  if(
    contains(coalesce(body('Get_source')?['categories'], json('[]')), 'Digest Bot Send Started'),
    'Skipped - send already attempted',
    if(
      or(not(endsWith(outputs('Source_sender'), '@bond.edu.au')), equals(outputs('Source_sender'), 'bondstaffnews@bond.edu.au')),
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
)
```

In **If_eligible → False**, add `Log_skipped`. Set **Status** using **fx** `outputs('Skip_reason')`. In **If_eligible → True**, add **Control → Scope** and name it `Process_digest`.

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
| 11 | `Mark_source_read` | **Office 365 Outlook → Mark as read or unread (V3)**. **Message Id** **fx** `coalesce(triggerBody()?['id'], triggerBody()?['Id'])`. **Original Mailbox Address** `bondstaffnews@bond.edu.au`. **Mark as** **Read** or **Yes**. |

Keep **Run after** set to success between these cards except when a processing card follows a log card. In that case, select success, failure and timeout on the log. `Send_draft` runs only when `Protect_send` succeeds. `Mark_source_read` then uses the **original Inbox message ID**, while `Send_draft` uses the **new shared mailbox draft ID**. [Send a Graph draft](https://learn.microsoft.com/en-us/graph/api/message-send) · [Mark as read](https://learn.microsoft.com/en-us/connectors/office365/#mark-as-read-or-unread-(v3))

For `Get_source`, `List_attachments`, `Format_digest`, `Protect_send` and `Mark_source_read`, set **Retry policy → Fixed interval**, **Count** `1`, **Interval** `PT5S`, and **Action timeout** `PT1M`. Set **Retry policy → None** on `Create_draft` and `Send_draft` because Exchange might have accepted a request that timed out. Enable **Secure inputs** and **Secure outputs** where available on cards handling email content. The action timeout bounds the retry and asynchronous response window. Individual requests use the connector timeout. [Action settings](https://learn.microsoft.com/en-us/power-automate/flows-designer#settings)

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

Add `Log_outcome` below the **Process_digest scope itself**, still inside **If_eligible → True**. In **Settings → Run after**, select **Is successful**, **Has failed**, and **Has timed out** for `Process_digest`. Set the log card's **Status** using this expression.

```text
if(
  equals(actions('Mark_source_read')?['status'], 'Succeeded'),
  'Processed',
  if(
    equals(actions('Send_draft')?['status'], 'Succeeded'),
    'Sent - mark as read failed',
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
)
```

## 7. Test and cut over

1. Save and enable **Bond Staff News - Shared Inbox**. In SharePoint, send one approved test digest to `bondstaffnews@bond.edu.au`. Leave the original unread during the test. Confirm the original sender receives the formatted email **from** `bondstaffnews@bond.edu.au`, the inline images display, and the original is now read in the shared Inbox. The shared mailbox's Sent Items is the default place to look for the sent copy.
2. Open the `DigestBotStatus` table. Find the six live checkpoints and the final **Processed** row for the same `MessageId`. Compare the `RunId` with Power Automate run history if a log write is delayed or a step fails.
3. Resubmit that successful run once. It should log **Skipped - already read** and skip formatting and sending. Send a fresh digest from a second Bond account to verify the reply goes to the original sender for each submission.
4. Turn off the old **SDC digest flow** with the group trigger. The replacement flow uses the shared mailbox trigger, so the old conversation, thread and post cards, `Claim_post`, `If_claimed`, `Record_processed` and `Record_format_failure` stay with the disabled flow. Keep the old flow available for rollback.
5. In the workbook, rename the previous group worksheet to **Digest Bot Group Archive**. It may currently be called **Digest Bot Log** or **Digest Bot Group Posts**. Rename **Shared Mailbox Setup** to **Digest Bot Log** and keep the table name `DigestBotStatus`. If reverting to the group flow, first turn off the shared flow and restore both original worksheet names so the group script finds its existing history.
6. Update the Digest Bot site's **Automatic** address after the shared mailbox test succeeds. In [Service Desk Central Admin](https://bond-sdc.com/admin), open **System → Environment settings**. Set **Processing Method** to **Other** and **Digest email address** to `bondstaffnews@bond.edu.au`. An older UI calls that field **Microsoft 365 digest group**. Select **Save .env** and wait for the saved confirmation. Then select **Pull latest and restart sites** and verify that [Digest Bot](https://digest.bond-sdc.com/) displays the new address.

To apply step 6 from WinSCP instead, edit the existing `~/bond-sdc/bond-digest-bot/.env`. Replace the current values for these two keys. If there is a duplicate key in an admin-managed block at the end of the file, edit its value there too.

```dotenv
DIGEST_PROCESSING_METHOD=other
DIGEST_GROUP_ADDRESS=bondstaffnews@bond.edu.au
```

Save the file and run this once from the WinSCP terminal. If your deployment uses Compose without the admin updater, omit `-f compose.updater.yaml`.

```bash
cd ~/bond-sdc/bond-digest-bot && git pull --ff-only origin main && sudo -n docker compose -f compose.yaml -f compose.updater.yaml up -d --build --force-recreate --wait digest-bot
```

## Use the log to recover a run

Filter `DigestBotStatus` by `MessageId` for the history of one email, or `RunId` for one attempt. Sort **TimeBrisbane** newest first. Ordinary messages that fail the trigger's subject check never enter the flow.

| Last status | What to check |
| --- | --- |
| **Source read failed** | Open `Get_source` in run history. Check the shared mailbox connection and permissions. If Graph cannot resolve the SMTP address, use the shared mailbox's Entra object ID or UPN in `Mailbox_messages`. |
| **Attachment read failed**, **Formatting failed**, **Draft creation failed** | Open the failed action. After correcting the error, resubmit the unread original. Inspect shared Drafts for a leftover draft if draft creation timed out. |
| **Send protection failed** | Check `Protect_send` in run history and whether Outlook saved the category. Check shared Drafts and Sent Items before recovery. |
| **Send failed or unconfirmed** | Verify the sender's delivery and shared Sent Items first. If you confirm there was no send, send the existing draft once from the shared mailbox, then mark the original read. |
| **Sent - mark as read failed** | Exchange accepted the send. Mark the original read in the shared Inbox. |
| **Processed** | Exchange accepted the send and the original is marked read. For delivery issues, check Sent Items and Exchange message trace. |

If `Create_draft` or `Send_draft` returns **403**, verify that the connected Bond user has Full Access and Send As for this mailbox. Have the Bond Microsoft 365 administrator check the delegated Outlook connector access if the permissions are correct. [Sending from a shared mailbox with Graph](https://learn.microsoft.com/en-us/graph/outlook-send-mail-from-other-user)
