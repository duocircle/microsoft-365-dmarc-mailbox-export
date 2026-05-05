# Microsoft 365 DMARC Mailbox Export Kit

Bulk export historical DMARC aggregate report attachments from Microsoft 365, Office 365, and Outlook mailboxes on Windows.

This repository helps users who previously sent DMARC reports to a mailbox and now need to download all historical `.xml.gz`, `.gz`, `.zip`, or `.xml` DMARC report attachments for upload into a DMARC reporting tool.

## Quick Answer

Microsoft 365 and Outlook do not provide a reliable built-in **Save all attachments from all selected messages** export for historical DMARC report emails. The easiest no-admin process is:

1. Open **Outlook (classic)** on Windows.
2. Search for DMARC report messages.
3. Select the matching emails.
4. Run the included Classic Outlook export script or double-click wrapper.
5. Upload the exported `.xml.gz`, `.gz`, `.zip`, and `.xml` files directly.

You do not need to extract `.gz` files manually.

## Who This Is For

Use this kit if you are searching for:

- How to bulk export DMARC reports from Office 365
- How to save all DMARC `.gz` attachments from Outlook
- How to download historical DMARC aggregate XML reports from Microsoft 365
- How to export attachments from multiple Outlook emails
- How to migrate DMARC reports from a mailbox into a DMARC reporting tool
- How to get DMARC `.xml.gz` files out of an Office 365 mailbox

## Recommended Method

Most users should use:

1. Open Classic Outlook.
2. Search for DMARC report messages.
3. Select the messages.
4. Double-click `scripts/Export selected Outlook DMARC attachments.cmd`.
5. Upload the files from `Downloads\DMARC-Reports`.

The uploader should accept `.xml`, `.gz`, `.xml.gz`, and `.zip` directly.

Full instructions: [Bulk Export DMARC Reports from Microsoft 365 Mailboxes](docs/office365-dmarc-bulk-export.md)

## Options Included

- Classic Outlook PowerShell export for selected emails
- Classic Outlook PowerShell export for a whole mailbox folder
- Microsoft Graph PowerShell export
- Outlook VBA macro fallback
- Guidance for users without admin access
- Guidance for tenants where macros, scripts, or Graph consent are blocked
- Uploader requirements for accepting raw `.gz` and `.zip` files

## How Do I Know If I Have Classic Outlook?

Open Outlook on Windows:

- If you see a **File** tab in the top-left ribbon, you are probably using Classic Outlook.
- If you see a **Settings gear** in the top-right header, you are probably using New Outlook.
- In the Start menu, Microsoft may label the apps **Outlook (classic)** and **Outlook (new)**.

Classic Outlook is required for the no-admin local attachment export because it supports local automation.

## FAQ

### Can Outlook export all DMARC report attachments at once?

Not directly. Outlook can save attachments from one message, but it does not provide a reliable native command to save attachments from many selected messages at once. This repo provides scripts and macros to do that.

### Do users need administrator access?

Usually no. The recommended Classic Outlook export runs under the current Windows user. Microsoft Graph PowerShell also supports current-user module installation, although some tenants require admin consent for `Mail.Read`.

### Do users need to extract `.gz` files?

No. A DMARC reporting uploader should accept `.xml.gz` and `.gz` files directly. The files should be uploaded as exported from the mailbox.

### Does this work with New Outlook?

Not for the preferred local export path. New Outlook does not support the same local automation interfaces as Classic Outlook. Use Microsoft Graph PowerShell or ask IT for help if Classic Outlook is unavailable.

### What file types are DMARC aggregate reports?

DMARC aggregate reports are XML files. In mailboxes they are commonly attached as `.xml.gz`, `.gz`, `.zip`, or sometimes plain `.xml`.

## License

MIT
