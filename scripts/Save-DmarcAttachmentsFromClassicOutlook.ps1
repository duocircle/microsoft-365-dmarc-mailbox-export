<#
.SYNOPSIS
Exports DMARC aggregate report attachments from Classic Outlook for Windows.

.DESCRIPTION
No administrator rights are required. This script uses the locally installed
Classic Outlook desktop app through COM automation. It can export attachments
from the currently selected Outlook messages, or from a named Outlook folder.

It saves only likely DMARC report files: .xml, .gz, .xml.gz, and .zip.

.EXAMPLE
powershell -ExecutionPolicy Bypass -File .\Save-DmarcAttachmentsFromClassicOutlook.ps1

Exports attachments from the messages currently selected in Classic Outlook.

.EXAMPLE
powershell -ExecutionPolicy Bypass -File .\Save-DmarcAttachmentsFromClassicOutlook.ps1 -SourceFolderPath "Mailbox - Alex Example\Inbox\DMARC Reports"

Exports attachments from the named Outlook folder.
#>

param(
    [string]$OutputFolder = "$env:USERPROFILE\Downloads\DMARC-Reports",
    [string]$SourceFolderPath,
    [switch]$Recurse,
    [switch]$IncludeInlineAttachments
)

$ErrorActionPreference = "Stop"

function Test-DmarcAttachmentName {
    param([string]$Name)

    $lower = $Name.ToLowerInvariant()
    return (
        $lower.EndsWith(".xml") -or
        $lower.EndsWith(".gz") -or
        $lower.EndsWith(".xml.gz") -or
        $lower.EndsWith(".zip")
    )
}

function ConvertTo-SafeFileName {
    param([string]$Name)

    $invalid = [System.IO.Path]::GetInvalidFileNameChars()
    $chars = $Name.ToCharArray() | ForEach-Object {
        if ($invalid -contains $_) { "_" } else { $_ }
    }

    $safe = -join $chars
    $safe = $safe.Trim()

    if ([string]::IsNullOrWhiteSpace($safe)) {
        return "attachment"
    }

    return $safe
}

function Get-UniquePath {
    param(
        [string]$Folder,
        [string]$FileName
    )

    $safeName = ConvertTo-SafeFileName $FileName
    $candidate = Join-Path $Folder $safeName

    if (-not (Test-Path -LiteralPath $candidate)) {
        return $candidate
    }

    $base = [System.IO.Path]::GetFileNameWithoutExtension($safeName)
    $ext = [System.IO.Path]::GetExtension($safeName)

    # Preserve .xml.gz as a single extension for cleaner filenames.
    if ($safeName.ToLowerInvariant().EndsWith(".xml.gz")) {
        $base = $safeName.Substring(0, $safeName.Length - 7)
        $ext = ".xml.gz"
    }

    $i = 1
    do {
        $candidate = Join-Path $Folder ("{0}_{1}{2}" -f $base, $i, $ext)
        $i++
    } while (Test-Path -LiteralPath $candidate)

    return $candidate
}

function Get-OutlookFolderByPath {
    param(
        [object]$Namespace,
        [string]$Path
    )

    $parts = $Path -split "\\"
    if ($parts.Count -lt 1) {
        throw "SourceFolderPath is empty."
    }

    $folder = $Namespace.Folders.Item($parts[0])
    if ($null -eq $folder) {
        throw "Could not find Outlook mailbox/root folder '$($parts[0])'."
    }

    for ($i = 1; $i -lt $parts.Count; $i++) {
        $folder = $folder.Folders.Item($parts[$i])
        if ($null -eq $folder) {
            throw "Could not find Outlook folder path '$Path'."
        }
    }

    return $folder
}

function Get-MailItemsFromFolder {
    param([object]$Folder)

    foreach ($item in @($Folder.Items)) {
        if ($null -ne $item -and $item.Class -eq 43) {
            $item
        }
    }

    if ($Recurse) {
        foreach ($child in @($Folder.Folders)) {
            Get-MailItemsFromFolder -Folder $child
        }
    }
}

function Save-DmarcAttachmentsFromItem {
    param(
        [object]$Item,
        [string]$Folder
    )

    $saved = 0
    if ($null -eq $Item.Attachments -or $Item.Attachments.Count -eq 0) {
        return 0
    }

    for ($i = 1; $i -le $Item.Attachments.Count; $i++) {
        $attachment = $Item.Attachments.Item($i)

        if (-not $IncludeInlineAttachments -and $attachment.PropertyAccessor) {
            try {
                $contentId = $attachment.PropertyAccessor.GetProperty("http://schemas.microsoft.com/mapi/proptag/0x3712001F")
                if (-not [string]::IsNullOrWhiteSpace($contentId)) {
                    continue
                }
            } catch {
                # Some Outlook profiles block this property. Continue normally.
            }
        }

        if (-not (Test-DmarcAttachmentName $attachment.FileName)) {
            continue
        }

        $target = Get-UniquePath -Folder $Folder -FileName $attachment.FileName
        $attachment.SaveAsFile($target)
        $saved++
    }

    return $saved
}

New-Item -ItemType Directory -Force -Path $OutputFolder | Out-Null

$outlook = New-Object -ComObject Outlook.Application
$namespace = $outlook.GetNamespace("MAPI")

$items = @()

if ($SourceFolderPath) {
    $sourceFolder = Get-OutlookFolderByPath -Namespace $namespace -Path $SourceFolderPath
    $items = @(Get-MailItemsFromFolder -Folder $sourceFolder)
} else {
    $selection = $outlook.ActiveExplorer().Selection
    for ($i = 1; $i -le $selection.Count; $i++) {
        $item = $selection.Item($i)
        if ($null -ne $item -and $item.Class -eq 43) {
            $items += $item
        }
    }
}

if ($items.Count -eq 0) {
    throw "No mail messages found. Select messages in Classic Outlook, or pass -SourceFolderPath."
}

$messageCount = 0
$attachmentCount = 0

foreach ($item in $items) {
    $messageCount++
    $attachmentCount += Save-DmarcAttachmentsFromItem -Item $item -Folder $OutputFolder
}

Write-Host "Messages checked: $messageCount"
Write-Host "DMARC attachments saved: $attachmentCount"
Write-Host "Output folder: $OutputFolder"
