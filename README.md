# Digest Bot for Power Automate

Format SharePoint news digests inside Bond Microsoft 365. Power Automate reads the digest, an Excel Office Script applies the Staff News layout, and Bond Outlook sends the formatted copy.

## Set up a flow

| Intake | Where to send the SharePoint digest | Guide |
| --- | --- | --- |
| **Bond Staff News shared mailbox** | `bondstaffnews@bond.edu.au`. The flow processes eligible digests whether they are read or unread and returns the formatted copy from the shared mailbox to the original Bond sender. | [Shared mailbox setup and cutover](power-automate/shared-mailbox.md) |
| Previous SDC group mailbox | `sdc@groups.bond.edu.au`. Use this guide to maintain the previous group flow. | [SDC group mailbox setup](power-automate/group-mailbox.md) |
| Personal mailbox | Your own Bond email address. The flow sends the formatted digest back to your inbox. | [Personal mailbox setup](power-automate/README.md) |

The guides list the Power Automate cards and the expressions to paste into the designer. Use your Bond account for the connections and workbook.

The flows use Office Scripts under **Automate** in **CSS SharePoint → Documents → General → Digest Bot - Power Automate Script.xlsx**. In the shared mailbox flow, `DigestBotCurrent` tracks one row per original message and `DigestBotStatus` records its timestamped history. The send result determines whether the message is **Processed**. Use the [existing flow upgrade steps](power-automate/shared-mailbox.md#update-an-existing-shared-mailbox-flow) to apply these changes in Power Automate.

## Source files

| File | Purpose |
| --- | --- |
| [format-staff-news.ts](power-automate/format-staff-news.ts) | Parses a SharePoint digest and builds the formatted Outlook draft with inline images. |
| [shared-mailbox-message-state.ts](power-automate/shared-mailbox-message-state.ts) | Paste into the **Track Digest Bot Message** Office Script to claim a message ID and record its outcome. |
| [shared-mailbox-flow-definition.json](power-automate/shared-mailbox-flow-definition.json) | Card wiring, retry settings and status expressions for the Bond Staff News shared mailbox. |
| [group-post-state.ts](power-automate/group-post-state.ts) | Records claimed and processed group posts in **Digest Bot Log**. |
| [group-flow-definition.json](power-automate/group-flow-definition.json) | Card wiring reference for the previous group mailbox flow. |
| [flow-definition.json](power-automate/flow-definition.json) | Card wiring reference for the personal mailbox flow. |
| [assets](assets) | Source PNGs embedded in the formatting script. |

Run `npm test` with Node.js 24 or later. The tests use synthetic email and workbook stubs to check formatting, attachments, mailbox flow wiring and message tracking.

Author: Joshua Lavagna-Slater
