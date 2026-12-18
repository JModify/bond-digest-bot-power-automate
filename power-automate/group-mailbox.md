# Send a digest to the SDC Microsoft 365 group

For digests sent directly to **bondstaffnews@bond.edu.au**, use the [shared mailbox guide](shared-mailbox.md). That flow tracks original message IDs and processes eligible messages after they have been opened.

In SharePoint, choose **Email a news digest** with any title and send it to **sdc@groups.bond.edu.au**. The flow watches the group's own mailbox. It reads the original sender from the group post and sends the formatted digest from **bondstaffnews@bond.edu.au** to that sender's `@bond.edu.au` address. Group members can keep inbox copies turned off.

Microsoft exposes a group email trigger and actions for conversations, threads and posts. The supported group actions have no **Mark as read** operation. After Outlook accepts the send, this flow records the source post as **Processed** on the **Digest Bot Log** worksheet in **Digest Bot - Power Automate Script.xlsx**. The group's Outlook read indicator requires a manual action. [Groups Mail connector](https://learn.microsoft.com/en-us/connectors/office365groupsmail/) · [Microsoft Graph group post operations](https://learn.microsoft.com/en-us/graph/api/resources/post)

```mermaid
flowchart TD
    Group["New mail in the SDC group"] --> Check{"Matching Bond news post?"}
    Check -->|Yes| Claim["Claim post ID"]
    Check -->|No| Skip["Skip post"]
    Claim -->|Claimed| Format["Format digest"]
    Claim -->|Already claimed| Skip
    Format -->|Success| Send["Send to original sender"]
    Format -->|Failure| Retry["Record formatting failure"]
    Send --> Record["Record processed in Excel"]
```

## 1. Prepare the workbook and connections

1. Open **CSS SharePoint → Documents → General → Digest Bot - Power Automate Script.xlsx** in Excel for the web. The flow uses **Format Bond Staff News** and **Track Digest Bot Group Posts** from the workbook's **Automate** tab. [Format script setup](README.md#1-save-the-office-script)
2. To update the log script, open **Track Digest Bot Group Posts** in the code editor, replace its code with the raw contents of [group-post-state.ts](group-post-state.ts), and save it. If the script is missing, create it under **Automate → New Script**, save it as **Track Digest Bot Group Posts**, and associate it with the workbook.
3. Sign in to [Power Automate](https://make.powerautomate.com) in Bond's environment. Use a Bond account with access to the SDC group and workbook. Use an Outlook connection with **Send As** permission for `bondstaffnews@bond.edu.au` on both `Create_draft` and `Send_draft`. [Microsoft Graph delegated sending](https://learn.microsoft.com/en-us/graph/outlook-send-mail-from-other-user)

On its next run, the updated log script renames the existing **Digest Bot Group Posts** worksheet to **Digest Bot Log**, preserving its rows. If no log exists, the first claim creates **Digest Bot Log**. If both tabs exist, review both histories before consolidating them into one log.

## 2. Read the group conversation

Create an **Automated cloud flow** named **SDC group digest**. Add the cards below in order. Use the exact card names, including underscores. In **fx** fields, paste the expression without a leading `@`. [Power Automate designer](https://learn.microsoft.com/en-us/power-automate/flows-designer)

| Order | Card | Settings |
| --- | --- | --- |
| 1 | **Office 365 Groups Mail → When a new email arrives to a group** | Select the group for **sdc@groups.bond.edu.au** in **Group ID**. If it is absent, confirm your Bond account has access and use the actual Microsoft Entra group **Object ID** under **Enter custom value**. In **Settings**, enable **Concurrency control** with degree **1**. Keep **Split On** enabled with `@triggerOutputs()?['body/value']` as the array. |
| 2 | **Office 365 Groups Mail → Get a group conversation** as `Get_group_conversation` | Select the same **Group ID**. For **Conversation ID**, enter **fx** `triggerBody()?['id']`. |
| 3 | **Data Operations → Compose** as `Digest_topic` | **Inputs** is **fx** `trim(coalesce(body('Get_group_conversation')?['topic'], ''))`. |
| 4 | **Control → Condition** as `If_digest_topic` | Left is the **fx** expression below. Use **is equal to** and **fx** `true` on the right. |

```text
and(
  not(startsWith(outputs('Digest_topic'), 'RE:')),
  not(startsWith(outputs('Digest_topic'), 'FW:')),
  not(startsWith(outputs('Digest_topic'), 'FWD:')),
  greater(indexOf(replace(outputs('Digest_topic'), '“', '"'), ' shared "'), 0),
  endsWith(replace(outputs('Digest_topic'), '”', '"'), '" with you')
)
```

This matches a conversation topic like `Joshua shared "Campus Updates" with you`. The title can be any text. Place the next steps in **True** and leave **False** empty.

## 3. Read the incoming posts and find the sender

| Place the card | Card | Settings |
| --- | --- | --- |
| Inside **True** of `If_digest_topic` | **Control → Apply to each** as `For_each_thread` | **fx** `coalesce(triggerBody()?['threads'], json('[]'))` |
| Inside `For_each_thread` | **Control → Apply to each** as `For_each_post` | **fx** `coalesce(items('For_each_thread')?['posts'], json('[]'))` |
| Inside `For_each_post` | **Office 365 Groups Mail → Get a thread post** as `Get_group_post` | Same **Group ID**. For **Thread ID**, use **fx** `items('For_each_thread')?['id']`. For **Post ID**, use **fx** `items('For_each_post')?['id']`. |
| Below `Get_group_post` | **Data Operations → Compose** as `Source_sender` | **Inputs** is **fx** `toLower(trim(coalesce(body('Get_group_post')?['sender']?['emailAddress']?['address'], '')))`. |
| Below `Source_sender` | **Control → Condition** as `If_Bond_digest` | Left is the **fx** expression below. Use **is equal to** and **fx** `true` on the right. |

```text
and(
  endsWith(outputs('Source_sender'), '@bond.edu.au'),
  contains(toLower(coalesce(body('Get_group_post')?['body']?['content'], '')), 'microsoft 365'),
  contains(toLower(coalesce(body('Get_group_post')?['body']?['content'], '')), 'bonduni.sharepoint.com')
)
```

The two loops handle the threads and posts in one group notification. Keep them sequential. **Get a thread post** returns the body, sender and attachments. The Office Script uses thumbnail attachments that have a matching content ID. An empty sender or a sender outside `@bond.edu.au` is skipped. [Microsoft's group mail flow example](https://www.microsoft.com/en-us/power-platform/blog/power-automate/use-our-new-office-365-groups-mail-connector/) · [Group post sender field](https://learn.microsoft.com/en-us/graph/api/resources/post)

## 4. Claim and format the post

### Claim_post

Inside **True** of `If_Bond_digest`, add **Excel Online (Business) → Run script** as `Claim_post`. Use the following workbook settings for every Excel action in this flow.

| Field | Value |
| --- | --- |
| Location | **CSS SharePoint** site |
| Document Library | **Documents** |
| File | **General → Digest Bot - Power Automate Script.xlsx** |

If the Office Script files (`.osts`) are saved in SharePoint, use **Run script from SharePoint library** and select each script's location in the separate script fields. Use the same workbook settings above. [Excel connector](https://learn.microsoft.com/en-us/office/dev/scripts/develop/power-automate-integration#excel-connector)

Choose **Track Digest Bot Group Posts** and set **Settings → Retry policy** to **None**.

| Script input | Value |
| --- | --- |
| `postId` | **fx** `items('For_each_post')?['id']` |
| `recordProcessed` | **fx** `false` or **No** |
| `recordFormatFailed` | **fx** `false` or **No** |

### If_claimed

Add **Control → Condition** below `Claim_post`. Set the left field to **fx** `body('Claim_post')?['result']`, the operator to **is equal to**, and the right field to **fx** `true`. Leave **False** empty. A replay of a pending or processed post stops here, before it calls the formatter.

### Format_digest

At the start of **True** under `If_claimed`, add **Excel Online (Business) → Run script** as `Format_digest`. Select the same workbook and choose **Format Bond Staff News**.

| Script input | Value |
| --- | --- |
| `sourceHtml` | **fx** `coalesce(body('Get_group_post')?['body']?['content'], '')` |
| `sourceAttachments` | **fx** `string(coalesce(body('Get_group_post')?['attachments'], json('[]')))` |
| `mailbox` | **fx** `outputs('Source_sender')` |
| `brisbaneDate` | **fx** `convertTimeZone(utcNow(), 'UTC', 'E. Australia Standard Time', 'yyyy-MM-dd')` |
| `careersWeekday` | `Wednesday` or your preferred weekday |

Under **Settings**, set **Retry policy** to **Fixed interval**, **Count** to `1`, **Interval** to `PT5S`, and **Action timeout** to `PT1M`. This schedules one retry after five seconds and limits the retry window. Each request still uses the Excel connector's own timeout. [Action settings](https://learn.microsoft.com/en-us/power-automate/flows-designer#settings)

## 5. Send the draft and record completion

The Outlook connection creates the draft in its own mailbox. `Create_draft` sets **From** to `bondstaffnews@bond.edu.au`, and `Format_digest` supplies the original sender as **To**. `Send_draft` sends the formatted HTML and inline images together. [Create a message draft](https://learn.microsoft.com/en-us/graph/api/user-post-messages) · [Send a draft](https://learn.microsoft.com/en-us/connectors/office365connector/#send-a-draft-message)

Add these cards after `Format_digest` inside **True** of `If_claimed`.

| Order | Card | Settings |
| --- | --- | --- |
| 1 | **Office 365 Outlook → Send an HTTP request** as `Create_draft` | **Method** `POST`. **URI** `https://graph.microsoft.com/v1.0/me/messages`. **Content-Type** `application/json`. Paste the expression below into **Body → fx**. |
| 2 | **Office 365 Outlook → Send a Draft message** as `Send_draft` | **Message Id** is **fx** `body('Create_draft')?['id']`. Use the same Bond Outlook connection as `Create_draft`. |
| 3 | **Excel Online (Business) → Run script** as `Record_processed` | Same workbook, script **Track Digest Bot Group Posts**. **postId** is **fx** `items('For_each_post')?['id']`. **recordProcessed** is **fx** `true` or **Yes**. **recordFormatFailed** is **fx** `false` or **No**. |

To update an existing group flow, open **True** under `If_claimed` and replace the **Body** expression in `Create_draft` with this.

```text
string(setProperty(
  json(body('Format_digest')?['result']),
  'from',
  json('{"emailAddress":{"address":"bondstaffnews@bond.edu.au"}}')
))
```

Set **Run after** to success for `Create_draft` after `Format_digest`, `Send_draft` after `Create_draft`, and `Record_processed` after `Send_draft`. Set **Retry policy** to **None** on these three actions. Enable **Secure inputs** and **Secure outputs** where available on cards that handle digest contents. [Outlook connector](https://learn.microsoft.com/en-us/connectors/office365/) · [Secure data in cloud flows](https://learn.microsoft.com/en-us/power-automate/guidance/coding-guidelines/use-secure-inputs-outputs-triggers)

### Record_format_failure

Add a parallel branch directly below `Format_digest`. Add **Excel Online (Business) → Run script** as `Record_format_failure` and choose **Track Digest Bot Group Posts** in the same workbook. Set **Retry policy** to **None**. Under **Run after**, select **has failed** and **has timed out** for `Format_digest`.

| Script input | Value |
| --- | --- |
| `postId` | **fx** `items('For_each_post')?['id']` |
| `recordProcessed` | **fx** `false` or **No** |
| `recordFormatFailed` | **fx** `true` or **Yes** |

Set both Boolean inputs explicitly on every card that runs **Track Digest Bot Group Posts** so Power Automate can validate the flow. If the `recordFormatFailed` input is missing after a script update, reselect the script or re-add the card to refresh its inputs. [Office Script parameters](https://learn.microsoft.com/en-us/office/dev/scripts/develop/power-automate-parameters-returns)

Save the flow. **Formatting failed** in **Digest Bot Log** means Outlook never received a send request and the same run can be resubmitted. A **Pending** post stays reserved when the send result is uncertain.

## 6. Test the switch to the group

1. Ask another Bond user to send an approved SharePoint test digest to **sdc@groups.bond.edu.au** with a title such as **Campus Updates**.
2. In **Run history**, check that `Create_draft` and `Send_draft` succeed. Ask the recipient to verify **From** is `bondstaffnews@bond.edu.au` and the inline images appear. Check that the source post is **Processed** on **Digest Bot Log**.
3. Resubmit the test run. Check that `Claim_post` returns **false** and the `If_claimed` branch skips formatting and sending.
4. Turn off the old personal Inbox flow so the group is the sole intake. A digest sent only to a personal inbox should produce no group run.

### If the formatted email stays in Drafts

1. In **Run history**, open the run that created the draft. Expand the **True** branch under `If_claimed`. `Send_draft` must be the **Office 365 Outlook → Send a Draft message** action immediately after `Create_draft`.
2. Set **Message Id** to **fx** `body('Create_draft')?['id']`, then confirm both cards use the same Outlook connection and **Run after** is set to **is successful** on `Create_draft`.
3. If the draft's **To** address is wrong, check that `Source_sender` reads the sender of `Get_group_post` and that the `mailbox` field in `Format_digest` uses **fx** `outputs('Source_sender')`.
4. If you see `ErrorSendAsDenied`, verify that the Outlook connection's account has **Send As** on `bondstaffnews@bond.edu.au`. [Microsoft Graph delegated sending](https://learn.microsoft.com/en-us/graph/outlook-send-mail-from-other-user)

For a **Pending** post, check **Sent Items** and **Drafts** in the connected mailbox. Once you've confirmed the send outcome, use a fresh SharePoint test digest to test any flow changes. A post marked **Formatting failed** can be resubmitted safely.

If the Outlook read flag is essential, Bond ITS can provision an **Exchange shared mailbox** as the intake. That mailbox type supports the **When a new email arrives in a shared mailbox (V2)** trigger and **Mark as read or unread (V3)** with the shared mailbox address. [Shared mailbox administration](https://learn.microsoft.com/en-us/microsoft-365/admin/email/create-a-shared-mailbox) · [Outlook connector](https://learn.microsoft.com/en-us/connectors/office365/)

The [group flow definition](group-flow-definition.json) records the card wiring for review. The designer binds the real group, workbook, scripts and Outlook connection.
