# How to Bulk Export DMARC Reports from Microsoft 365 and Office 365 Mailboxes

This guide explains how to bulk export historical DMARC aggregate report attachments from Microsoft 365, Office 365, and Outlook mailboxes on Windows.

It is written for users who previously sent DMARC reports to a mailbox and now need to download all historical DMARC `.xml.gz`, `.gz`, `.zip`, or `.xml` attachments for upload into a DMARC reporting tool.

The user does not need to extract `.gz` files. Export the attachments as-is and upload the `.xml`, `.xml.gz`, `.gz`, or `.zip` files.

## Short Answer

The most reliable no-admin method is to use **Classic Outlook for Windows** and the included PowerShell script:

1. Open **Outlook (classic)**.
2. Search for DMARC report emails.
3. Select the matching messages.
4. Double-click `scripts/Export selected Outlook DMARC attachments.cmd`.
5. Upload the files from `Downloads\DMARC-Reports`.

If Classic Outlook is unavailable, use Microsoft Graph PowerShell or ask IT to approve an admin export.

## Recommended Decision Tree

1. Use **Classic Outlook for Windows** if it is available.
   This is the most reliable no-admin path for historical mailbox data.

2. Use **Microsoft Graph PowerShell** if Classic Outlook is unavailable and the tenant allows user consent for `Mail.Read`.
   This does not require local admin rights, but some tenants require an admin to approve the Graph permission.

3. Use a portable attachment export utility only if scripts and macros are blocked.
   This can work without admin rights, but security tools may block unknown executables.

4. Ask IT for an admin export only when the user cannot run Classic Outlook, PowerShell, macros, Graph consent, or portable tools.

## What Users Should Upload

Upload the exported folder or a `.zip` of the folder containing any of these files:

- `.xml`
- `.xml.gz`
- `.gz`
- `.zip`

Do not open or edit the files. Do not rename files unless there is a duplicate-name conflict.

## Option A: Classic Outlook PowerShell Export

Use this when the user has Classic Outlook for Windows installed and signed in.

This does not require administrator access and does not require enabling Outlook macros.

### How to Confirm Classic Outlook

Do not rely on the Outlook icon alone. Microsoft uses similar blue Outlook icons for both apps.

Use these checks instead:

- In the Windows Start menu, look for **Outlook (classic)**.
- In Outlook, look for a **File** tab in the top-left ribbon. Classic Outlook has this.
- In Outlook, look at the top-right corner. If there is a **Settings gear** in the header, that is new Outlook, not classic Outlook.
- Classic Outlook may show a **Try the new Outlook** toggle in the upper-right corner. Leave that toggle off for this export.
- New Outlook may show a toggle or menu option to go back to classic Outlook.

Short user-facing test:

> If Outlook has a **File** tab in the top-left, you are probably in Classic Outlook. If Outlook has a **Settings gear** in the top-right header, you are probably in New Outlook and should switch back to Classic Outlook before exporting.

### Steps

1. Open **Classic Outlook**, not New Outlook.
2. Search for DMARC report messages.
   Useful search terms:
   - `DMARC`
   - `Report Domain:`
   - `hasattachments:yes`
   - `from:(google.com)`
   - `from:(yahoo.com)`
   - `from:(protection.outlook.com)`
3. Select the matching messages.
4. Double-click `scripts/Export selected Outlook DMARC attachments.cmd`.

If the wrapper is blocked, open PowerShell and run:

```powershell
powershell -ExecutionPolicy Bypass -File .\Save-DmarcAttachmentsFromClassicOutlook.ps1
```

By default, files are saved to:

```text
%USERPROFILE%\Downloads\DMARC-Reports
```

### Export From a Folder Instead of Selection

If the user moved DMARC messages into a folder, run:

```powershell
powershell -ExecutionPolicy Bypass -File .\Save-DmarcAttachmentsFromClassicOutlook.ps1 -SourceFolderPath "Mailbox - Alex Example\Inbox\DMARC Reports"
```

To include subfolders:

```powershell
powershell -ExecutionPolicy Bypass -File .\Save-DmarcAttachmentsFromClassicOutlook.ps1 -SourceFolderPath "Mailbox - Alex Example\Inbox" -Recurse
```

### Notes

- Outlook must be open.
- The mailbox must be synced locally enough for Outlook to expose the messages.
- If the script reports zero attachments, try selecting fewer messages first, or move matching messages into a folder and use `-SourceFolderPath`.

## Option B: Classic Outlook VBA Macro

Use this when the user prefers a macro or cannot run PowerShell scripts.

### Steps

1. Open **Classic Outlook**.
2. Select the DMARC report messages.
3. Press `Alt+F11`.
4. Choose **Insert > Module**.
5. Paste the macro from `vba/SaveDmarcAttachmentsFromSelection.bas`.
6. Press `Alt+F8`.
7. Run `SaveDmarcAttachmentsFromSelection`.
8. Choose the destination folder.

### Macro Security

If Outlook blocks macros:

1. Go to **File > Options > Trust Center > Trust Center Settings > Macro Settings**.
2. Choose notification-based macro prompting, if allowed by policy.
3. Reopen Outlook and run the macro.

If the organization blocks all macros by policy, use Option A or Option C.

## Option C: Microsoft Graph PowerShell

Use this when Classic Outlook is not available.

This does not require local administrator access if modules are installed under the current user.

### Install Once

```powershell
Install-Module Microsoft.Graph -Scope CurrentUser
```

### Export Attachments

```powershell
.\Export-DmarcAttachmentsWithGraph.ps1 -Mailbox user@example.com -StartDate 2025-01-01
```

Optional filters:

```powershell
.\Export-DmarcAttachmentsWithGraph.ps1 -Mailbox user@example.com -StartDate 2025-01-01 -SubjectContains "Report Domain"
```

```powershell
.\Export-DmarcAttachmentsWithGraph.ps1 -Mailbox user@example.com -StartDate 2025-01-01 -SenderContains "google.com"
```

### Expected Prompt

The user will be asked to sign in and approve `Mail.Read`.

If consent is blocked, Microsoft 365 will show an admin approval message. In that case, use Classic Outlook or ask IT to approve the app permission.

## Option D: Portable Attachment Export Utility

Use only when the organization allows portable utilities and the user cannot run scripts.

NirSoft OutlookAttachView is a common no-install tool for Classic Outlook profiles. It can scan Outlook attachments, filter by date, sender, subject, folder, and filename, then save selected attachments to disk.

Recommended filters:

- Attachment filename: `*.xml,*.gz,*.zip`
- Subject contains: `Report Domain` or `DMARC`
- Date range: the historical period needed

Risks:

- Some endpoint security tools block portable mailbox utilities.
- Users must download the correct 32-bit or 64-bit version to match Outlook.
- This is third-party software, so many business users will need IT approval.

## Option E: IT/Admin Export

Use when the user is blocked by policy.

Ask IT for one of these:

- Temporarily allow Classic Outlook PowerShell or macro execution for this export.
- Approve delegated Microsoft Graph `Mail.Read` for the user.
- Export the mailbox/folder to PST using Microsoft Purview/eDiscovery, then process the PST internally or with an approved tool.
- Create a temporary shared mailbox or mail flow rule for future DMARC reports while historical data is exported.

## Support Script Checklist

Before escalating:

- Confirm the user is on Windows.
- Confirm whether they have Classic Outlook or New Outlook.
- Confirm whether they can open PowerShell.
- Confirm whether macros are blocked.
- Confirm whether the DMARC messages are still in the mailbox or deleted.
- Ask for the folder path where DMARC messages live.
- Ask whether they need all history or a date range.

## Uploader Requirements

The uploader should accept raw exported files and handle extraction server-side or client-side.

Required input support:

- Individual `.xml`
- Individual `.gz`
- Individual `.xml.gz`
- Individual `.zip`
- A user-created `.zip` containing a folder tree of `.xml`, `.gz`, `.xml.gz`, and nested `.zip` files

Recommended behavior:

- Preserve original filename and source archive path in metadata.
- Decompress `.gz` as a single compressed file, not as a tar archive.
- Extract `.zip` recursively with a depth limit.
- Reject encrypted archives with a clear error.
- Skip non-DMARC files with a warning, not a hard failure.
- Deduplicate reports by report metadata where possible, not only by filename.
- Enforce maximum uncompressed size, maximum file count, and maximum recursion depth.
- Treat malformed XML as a per-file error and continue processing the rest.
- Show summary counts: files uploaded, compressed files unpacked, XML reports parsed, duplicates skipped, invalid files skipped.

Security limits to implement:

- Maximum upload size.
- Maximum decompressed bytes.
- Maximum files per upload.
- Maximum XML document size.
- XML parser configured with external entity resolution disabled.
- Zip slip path traversal protection.
- Gzip/zip bomb protection.

## Known Limitations

- New Outlook and Outlook on the web do not provide a reliable native historical bulk attachment export.
- Power Automate is useful for future incoming DMARC reports, but it is not a clean historical export path for already-received mail.
- Graph PowerShell can be blocked by tenant consent policy.
- Classic Outlook scripts require the local Outlook profile to see the target messages.

## Source Notes

Microsoft Q&A confirms that selecting multiple Outlook messages does not expose attachment-level bulk save actions and recommends VBA or third-party tools for Classic Outlook.

Microsoft Graph supports listing message attachments with `Mail.Read`, which enables a script-based export path when user consent is allowed.

DMARC aggregate reports are XML files commonly delivered as gzip-compressed attachments with `.xml.gz` filenames.
