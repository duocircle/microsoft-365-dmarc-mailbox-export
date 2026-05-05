<#
.SYNOPSIS
Exports DMARC aggregate report attachments from Microsoft 365 using Microsoft Graph.

.DESCRIPTION
This path does not require Classic Outlook and does not require local
administrator rights. It does require Microsoft Graph PowerShell and permission
to consent to Mail.Read. Some tenants disable user consent, in which case an
administrator must approve the Graph permission once.

.PREREQUISITE
Install-Module Microsoft.Graph -Scope CurrentUser

.EXAMPLE
.\Export-DmarcAttachmentsWithGraph.ps1 -Mailbox user@example.com -StartDate 2025-01-01
#>

param(
    [string]$Mailbox = "me",
    [datetime]$StartDate,
    [datetime]$EndDate,
    [string]$OutputFolder = "$env:USERPROFILE\Downloads\DMARC-Reports",
    [string]$SubjectContains,
    [string]$SenderContains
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

    $safe = (-join $chars).Trim()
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

Import-Module Microsoft.Graph.Mail -ErrorAction Stop

New-Item -ItemType Directory -Force -Path $OutputFolder | Out-Null

$context = Get-MgContext
if ($null -eq $context) {
    Connect-MgGraph -Scopes "Mail.Read" | Out-Null
}

$filterParts = @("hasAttachments eq true")

if ($StartDate) {
    $filterParts += "receivedDateTime ge $($StartDate.ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ"))"
}

if ($EndDate) {
    $filterParts += "receivedDateTime le $($EndDate.ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ"))"
}

$filter = $filterParts -join " and "
$userId = if ($Mailbox -eq "me") { (Get-MgContext).Account } else { $Mailbox }

$messages = Get-MgUserMessage `
    -UserId $userId `
    -Filter $filter `
    -Property "id,subject,receivedDateTime,from,hasAttachments" `
    -All `
    -PageSize 50

$messageCount = 0
$attachmentCount = 0

foreach ($message in $messages) {
    if ($SubjectContains -and $message.Subject -notlike "*$SubjectContains*") {
        continue
    }

    $senderAddress = $message.From.EmailAddress.Address
    if ($SenderContains -and $senderAddress -notlike "*$SenderContains*") {
        continue
    }

    $messageCount++

    $attachments = Get-MgUserMessageAttachment `
        -UserId $userId `
        -MessageId $message.Id `
        -Property "id,name,contentType,size,isInline,contentBytes" `
        -All

    foreach ($attachment in $attachments) {
        if ($attachment.AdditionalProperties.'@odata.type' -ne "#microsoft.graph.fileAttachment") {
            continue
        }

        if (-not (Test-DmarcAttachmentName $attachment.Name)) {
            continue
        }

        $contentBytes = $attachment.AdditionalProperties.contentBytes
        if ([string]::IsNullOrWhiteSpace($contentBytes)) {
            $fullAttachment = Get-MgUserMessageAttachment `
                -UserId $userId `
                -MessageId $message.Id `
                -AttachmentId $attachment.Id `
                -Property "id,name,contentType,size,isInline,contentBytes"
            $contentBytes = $fullAttachment.AdditionalProperties.contentBytes
        }

        if ([string]::IsNullOrWhiteSpace($contentBytes)) {
            Write-Warning "Skipped '$($attachment.Name)' because Graph did not return contentBytes."
            continue
        }

        $target = Get-UniquePath -Folder $OutputFolder -FileName $attachment.Name
        [System.IO.File]::WriteAllBytes($target, [System.Convert]::FromBase64String($contentBytes))
        $attachmentCount++
    }
}

Write-Host "Messages checked: $messageCount"
Write-Host "DMARC attachments saved: $attachmentCount"
Write-Host "Output folder: $OutputFolder"
