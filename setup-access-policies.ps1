<#
.SYNOPSIS
  Grants the Daily Notetaker app the minimum access it needs.

  Part 1 (Teams):    application access policy, so the app can read the organizer's
                     online meetings and transcripts through Graph.
  Part 2 (Exchange): RBAC for Applications, so the app can send mail ONLY as the
                     sender mailbox, instead of tenant-wide Mail.Send.

.NOTES
  Run as an account with Teams Administrator and Exchange Administrator roles.
  Both changes can take up to 30 minutes (sometimes a bit more) to take effect.

.EXAMPLE
  .\setup-access-policies.ps1 `
      -AppId 00000000-0000-0000-0000-000000000000 `
      -ServicePrincipalObjectId 11111111-1111-1111-1111-111111111111 `
      -OrganizerUpn gustavo@nextlevelinfo.com.br `
      -SenderMailbox daily-notes@nextlevelinfo.com.br
#>
[CmdletBinding()]
param(
    # Application (client) ID of the app registration
    [Parameter(Mandatory)] [string] $AppId,

    # Object ID from Entra > Enterprise applications > (the app) > Overview.
    # This is NOT the object ID shown in App registrations.
    [Parameter(Mandatory)] [string] $ServicePrincipalObjectId,

    # Owner of the recurring daily meeting
    [Parameter(Mandatory)] [string] $OrganizerUpn,

    # Mailbox the recap is sent from (a shared mailbox is ideal)
    [Parameter(Mandatory)] [string] $SenderMailbox,

    [string] $PolicyName = "Daily-Notetaker-Transcripts",
    [string] $ScopeName  = "Daily-Notetaker-Sender",
    [string] $AssignmentName = "Daily-Notetaker-MailSend",

    # Also enable transcription in the organizer's Teams meeting policy
    [switch] $EnableTranscription
)

$ErrorActionPreference = "Stop"

function Get-OrNull([scriptblock] $Block) {
    try { & $Block } catch { $null }
}

function Use-Module([string] $Name) {
    if (-not (Get-Module -ListAvailable -Name $Name)) {
        Write-Host "Installing module $Name..." -ForegroundColor Yellow
        Install-Module $Name -Scope CurrentUser -Force -AllowClobber
    }
    Import-Module $Name
}

# ============================================================ Part 1: Teams
Write-Host "`n== Teams: application access policy ==" -ForegroundColor Cyan
Use-Module MicrosoftTeams
Connect-MicrosoftTeams | Out-Null

$policy = Get-OrNull { Get-CsApplicationAccessPolicy -Identity $PolicyName }
if (-not $policy) {
    New-CsApplicationAccessPolicy -Identity $PolicyName -AppIds $AppId `
        -Description "Daily Notetaker: read meetings and transcripts" | Out-Null
    Write-Host "Created policy $PolicyName"
}
elseif ($policy.AppIds -notcontains $AppId) {
    Set-CsApplicationAccessPolicy -Identity $PolicyName -AppIds @{ Add = $AppId }
    Write-Host "Added app to existing policy $PolicyName"
}
else {
    Write-Host "Policy $PolicyName already contains the app"
}

Grant-CsApplicationAccessPolicy -PolicyName $PolicyName -Identity $OrganizerUpn
Write-Host "Granted $PolicyName to $OrganizerUpn"

if ($EnableTranscription) {
    $user = Get-CsOnlineUser -Identity $OrganizerUpn
    $meetingPolicy = if ($user.TeamsMeetingPolicy) { "$($user.TeamsMeetingPolicy)" } else { "Global" }
    Write-Host "Organizer uses meeting policy '$meetingPolicy'. Enabling transcription on it."
    Write-Warning "This affects every user assigned to '$meetingPolicy'."
    Set-CsTeamsMeetingPolicy -Identity $meetingPolicy -AllowTranscription $true
}

# ============================================================ Part 2: Exchange
Write-Host "`n== Exchange: RBAC for Applications (Mail.Send scoped to sender) ==" -ForegroundColor Cyan
Use-Module ExchangeOnlineManagement
Connect-ExchangeOnline -ShowBanner:$false

if (-not (Get-OrNull { Get-Mailbox -Identity $SenderMailbox })) {
    throw "Mailbox $SenderMailbox not found. Create it first, e.g.: New-Mailbox -Shared -Name 'Daily Notes' -PrimarySmtpAddress $SenderMailbox"
}

if (-not (Get-OrNull { Get-ServicePrincipal -Identity $AppId })) {
    New-ServicePrincipal -AppId $AppId -ObjectId $ServicePrincipalObjectId -DisplayName "Daily Notetaker" | Out-Null
    Write-Host "Registered service principal in Exchange"
}

if (-not (Get-OrNull { Get-ManagementScope -Identity $ScopeName })) {
    New-ManagementScope -Name $ScopeName `
        -RecipientRestrictionFilter "PrimarySmtpAddress -eq '$SenderMailbox'" | Out-Null
    Write-Host "Created management scope $ScopeName"
}

if (-not (Get-OrNull { Get-ManagementRoleAssignment -Identity $AssignmentName })) {
    New-ManagementRoleAssignment -Name $AssignmentName -App $AppId `
        -Role "Application Mail.Send" -CustomResourceScope $ScopeName | Out-Null
    Write-Host "Assigned 'Application Mail.Send' scoped to $SenderMailbox"
}

Write-Host "`nAuthorization test (InScope should be True for Mail.Send):"
Test-ServicePrincipalAuthorization -Identity $AppId -Resource $SenderMailbox |
    Format-Table RoleName, GrantedPermissions, AllowedResourceScope, InScope -AutoSize

Write-Host @"

Done. Reminders:
 - Do NOT add Mail.Send in the Entra app's API permissions. That grant is tenant-wide and
   would bypass the scope created above.
 - Allow up to ~30 minutes for both policies to propagate before the first test run.
"@ -ForegroundColor Green

Disconnect-ExchangeOnline -Confirm:$false
Disconnect-MicrosoftTeams
