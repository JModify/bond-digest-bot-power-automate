# Digest Bot for Power Automate

Format SharePoint news digests inside Bond Microsoft 365. Power Automate reads the digest, an Excel Office Script applies the Staff News layout, and Bond Outlook sends the formatted copy.

## Set up a flow

| Intake | Where to send the SharePoint digest | Guide |
| --- | --- | --- |
| **Bond Staff News shared mailbox** | `bondstaffnews@bond.edu.au`. The flow returns the formatted digest from the shared mailbox to the original Bond sender and marks the source email as read. | [Shared mailbox setup and cutover](power-automate/shared-mailbox.md) |
| Previous SDC group mailbox | `sdc@groups.bond.edu.au`. Use this guide to maintain the previous group flow. | [SDC group mailbox setup](power-automate/group-mailbox.md) |
| Personal mailbox | Your own Bond email address. The flow sends the formatted digest back to your inbox. | [Personal mailbox setup](power-automate/README.md) |

The guides list the Power Automate cards and the expressions to paste into the designer. Use your Bond account for the connections and workbook.

The flows use the Office Scripts available under **Automate** in **CSS SharePoint → Documents → General → Digest Bot - Power Automate Script.xlsx**. The shared mailbox flow records processing stages in the `DigestBotStatus` table on **Digest Bot Log**.

## Source files

| File | Purpose |
| --- | --- |
| [format-staff-news.ts](power-automate/format-staff-news.ts) | Parses a SharePoint digest and builds the formatted Outlook draft with inline images. |
| [shared-mailbox-flow-definition.json](power-automate/shared-mailbox-flow-definition.json) | Card wiring, retry settings and status expressions for the Bond Staff News shared mailbox. |
| [group-post-state.ts](power-automate/group-post-state.ts) | Records claimed and processed group posts in **Digest Bot Log**. |
| [group-flow-definition.json](power-automate/group-flow-definition.json) | Card wiring reference for the previous group mailbox flow. |
| [flow-definition.json](power-automate/flow-definition.json) | Card wiring reference for the personal mailbox flow. |
| [assets](assets) | Source PNGs embedded in the formatting script. |

Run `npm test` with Node.js 24 or later. The tests use synthetic email and a workbook stub to check formatting, attachments, mailbox flow wiring and group post tracking.

Author: Joshua Lavagna-Slater
