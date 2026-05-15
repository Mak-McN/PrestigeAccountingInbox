<#
.SYNOPSIS
    Exports email metadata (id, from address, subject) from a named Inbox subfolder
    to a CSV file using Microsoft Graph with device code authentication.

.PARAMETER FolderName
    Display name of the subfolder under Inbox to export. Searched recursively,
    case-insensitively. Default: "Collections - Customer Responses".

.PARAMETER OutputPath
    Path of the CSV file to write. Default: ./folder-emails.csv

.PARAMETER MailboxOwner
    Optional. UPN/email of a shared or delegated mailbox to read instead of the
    signed-in user's mailbox. Requires Mail.Read.Shared.

.EXAMPLE
    ./Export-FolderEmailsToCsv.ps1 -FolderName "Collections - Customer Responses" `
        -OutputPath ./collections.csv

.NOTES
    Requires the Microsoft.Graph.Authentication and Microsoft.Graph.Mail modules.
    Install once with:
        Install-Module Microsoft.Graph.Authentication -Scope CurrentUser
        Install-Module Microsoft.Graph.Mail           -Scope CurrentUser
#>

[CmdletBinding()]
param(
    [string]$FolderName  = 'Collections - Customer Responses',
    [string]$OutputPath  = './folder-emails.csv',
    [string]$MailboxOwner
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
Import-Module Microsoft.Graph.Mail           -ErrorAction Stop

$scopes = @('Mail.Read')
if ($MailboxOwner) { $scopes = @('Mail.Read.Shared') }

Write-Host "Connecting to Microsoft Graph (device code)..."
Connect-MgGraph -Scopes $scopes -UseDeviceCode -NoWelcome | Out-Null

function Get-MailFolderUriBase {
    param([string]$Owner)
    if ($Owner) { "/users/$Owner/mailFolders" } else { '/me/mailFolders' }
}

function Find-FolderRecursive {
    param(
        [Parameter(Mandatory)] [string]$ParentId,
        [Parameter(Mandatory)] [string]$TargetName,
        [string]$Owner
    )

    $base = Get-MailFolderUriBase -Owner $Owner
    $uri  = "$base/$ParentId/childFolders?`$top=100&`$select=id,displayName,childFolderCount"

    do {
        $resp = Invoke-MgGraphRequest -Method GET -Uri $uri
        foreach ($child in $resp.value) {
            if ($child.displayName -ieq $TargetName) { return $child.id }
        }
        foreach ($child in $resp.value) {
            if ($child.childFolderCount -gt 0) {
                $found = Find-FolderRecursive -ParentId $child.id -TargetName $TargetName -Owner $Owner
                if ($found) { return $found }
            }
        }
        $uri = $resp.'@odata.nextLink'
    } while ($uri)

    return $null
}

$base = Get-MailFolderUriBase -Owner $MailboxOwner
$inbox = Invoke-MgGraphRequest -Method GET -Uri "$base/inbox?`$select=id,displayName"
Write-Host "Inbox located: $($inbox.id)"

Write-Host "Searching under Inbox for folder '$FolderName'..."
$folderId = Find-FolderRecursive -ParentId $inbox.id -TargetName $FolderName -Owner $MailboxOwner

if (-not $folderId) {
    throw "Folder '$FolderName' was not found under Inbox."
}
Write-Host "Folder found: $folderId"

$messages = New-Object System.Collections.Generic.List[object]
$select   = 'id,subject,from,internetMessageId,receivedDateTime'
$uri      = "$base/$folderId/messages?`$top=100&`$select=$select&`$orderby=receivedDateTime asc"

$page = 0
do {
    $page++
    Write-Host "Fetching page $page..."
    $resp = Invoke-MgGraphRequest -Method GET -Uri $uri
    foreach ($m in $resp.value) {
        $fromAddr = $null
        if ($m.from -and $m.from.emailAddress) { $fromAddr = $m.from.emailAddress.address }

        $messages.Add([pscustomobject]@{
            Id                = $m.id
            InternetMessageId = $m.internetMessageId
            ReceivedDateTime  = $m.receivedDateTime
            From              = $fromAddr
            Subject           = $m.subject
        })
    }
    $uri = $resp.'@odata.nextLink'
} while ($uri)

Write-Host "Retrieved $($messages.Count) messages. Writing CSV to $OutputPath..."

$sorted = $messages | Sort-Object ReceivedDateTime, Id
$sorted | Export-Csv -Path $OutputPath -NoTypeInformation -Encoding UTF8

Write-Host "Done. $($sorted.Count) rows written to $OutputPath."
