<#
.SYNOPSIS
Previews or emails reminders before on-premises AD passwords expire.

.DESCRIPTION
Reads direct user members of an approved AD group from a domain controller.
Uses AD's computed expiry, including effective password-policy exceptions.
The default is preview only. Email requires -Send and all mail settings.

ReminderDays defaults to 14, 7 and 1. Remaining days are rounded UP from the
positive UTC duration: a password expiring later today gets the 1-day reminder.
Only the current reminder window is processed; missed windows are not replayed.
Normal reruns are suppressed using the existing notification-state format.

-WhatIf and -Confirm gate email submission before Graph authentication.
Declined or simulated messages are reported as WouldSend and do not update
notification state. Local audit logs and a run lock are still written.

.PARAMETER DomainController
Domain controller serving the users' domain, not a global catalog endpoint.

.PARAMETER PilotGroup
Approved AD group containing the intended hybrid users as DIRECT members.
Nested groups and primary-group membership are not expanded. AD membership
does not itself prove that an account is synchronized to Entra ID.

.PARAMETER DataDirectory
Existing local, protected directory for state, JSON-lines logs and a run lock.
The execution identity needs Modify access and administrators need access;
ordinary users must not have access. Prepare and review NTFS permissions
separately. Preview writes logs and a lock, but never state or email.

.PARAMETER ReminderDays
Positive reminder thresholds in days. Defaults to 14, 7 and 1.
Accepts values from 1 through 3650.

.PARAMETER Send
Enables email submission for due users after ShouldProcess approval.
Without this switch the script only previews notifications.

.PARAMETER TenantId
Entra tenant GUID for certificate-based Graph authentication. Required to send.

.PARAMETER ClientId
Application registration GUID for Graph authentication. Required to send.

.PARAMETER CertificateThumbprint
Forty-character hexadecimal thumbprint of the application certificate.
Its private key must be accessible to the execution identity. Required to send.

.PARAMETER SenderMailbox
User principal name of the dedicated Exchange Online sending mailbox.
Use its UPN, not an arbitrary SMTP alias. Required to send.

.PARAMETER PasswordChangeInstructions
Customer-approved instructions, not a password or credential. Required to send.
Do not assume a cloud reset updates AD unless writeback has been confirmed.

.PARAMETER SupportContact
Approved service desk contact information included in the email.
Required to send.

.PARAMETER DisplayTimeZoneId
Windows timezone ID for the email's expiry timestamp. Defaults to the host's
local timezone. UTC is used for all reminder-window calculations.

.EXAMPLE
$report = .\Send-ADPasswordExpiryReminder.Refactored.ps1 -DomainController 'dc01.example.test' -PilotGroup 'PasswordExpiry-Pilot' -DataDirectory 'C:\ProgramData\ADPasswordReminders'
$report.Results | Format-Table DisplayName, Email, DaysRemaining, Status

Preview only. No Microsoft Graph connection is made.

.EXAMPLE
$settings = @{
    DomainController = 'dc01.example.test'
    PilotGroup = 'PasswordExpiry-Pilot'
    DataDirectory = 'C:\ProgramData\ADPasswordReminders'
    TenantId = '00000000-0000-0000-0000-000000000001'
    ClientId = '00000000-0000-0000-0000-000000000002'
    CertificateThumbprint = 'REPLACE_WITH_40_HEX_CHARACTERS'
    SenderMailbox = 'password-reminders@example.test'
    PasswordChangeInstructions = 'Replace with the approved AD password-change process.'
    SupportContact = 'Replace with the service desk contact.'
    DisplayTimeZoneId = 'AUS Eastern Standard Time'
}
.\Send-ADPasswordExpiryReminder.Refactored.ps1 @settings -Send -WhatIf

Replace every example value. Simulates sending while retaining local audit logs.

.EXAMPLE
.\Send-ADPasswordExpiryReminder.Refactored.ps1 @settings -Send -Confirm

Prompts before each due email. Uses the approved settings from the previous example.

.EXAMPLE
.\Send-ADPasswordExpiryReminder.Refactored.ps1 @settings -Send -Confirm:$false -Verbose

Sends an approved pilot without interactive confirmation. Use non-interactively
only after testing and approving the recipient scope.

.NOTES
Script Name: Send-ADPasswordExpiryReminder.Refactored.ps1
Author: Fouad Lahoud
Version: 1.0.0
Last Updated: 2026-12-01

Prerequisites:
- Domain-joined Windows management host, AD connectivity and PowerShell 5.1+.
- Script signing/trust that satisfies the organization's execution policy.
- An approved direct-member AD pilot group and a protected local data directory.

Required Permissions:
- Least-privilege read access to the approved AD group and user attributes.
  Domain administrator rights are not required.
- Modify access to the data directory and read access to the signing/authentication
  certificates and required private key, as applicable.
- For sending: Exchange Online Application RBAC Application Mail.Send scoped
  to the dedicated sender mailbox. Do not grant overlapping tenant-wide Entra
  Mail.Send consent: permissions are additive.

Dependencies:
- ActiveDirectory (RSAT): Get-ADGroup and Get-ADUser.
- Sending only: Microsoft.Graph.Authentication and Microsoft.Graph.Users.Actions,
  outbound Graph access, an app registration and certificate authentication.
- No dependencies are automatically installed and no system settings are changed.

Compatibility and behavior:
- Retains the 14/7/1 defaults, group scope, email content, report properties,
  notification-state version/keys and Information/Warning/Error log levels.
  The logger additionally accepts INFO as an alias for Information.
- Retains existing helper names for dot-sourced callers. Event remains a logging
  parameter alias; its internal name is EventName to avoid the automatic variable.
- Common credential-shaped exception text is redacted in reports, logs and
  emitted failures. PowerShell's internal caught-error collections, including
  $Error and -ErrorVariable, may retain original service errors. Redaction is
  defense in depth; protect logs, diagnostic access and operational identifiers.
- The AD mail attribute is validated syntactically; it does not prove that an
  active Exchange Online mailbox exists. Validate pilot membership separately.
- An already-connected Graph session is not restored after this run; use a
  dedicated PowerShell process, as with the original implementation.

Operations and testing:
1. Prepare the data directory and execution identity; do not bypass execution policy.
2. Run the accompanying offline tests, then preview under the intended task identity.
3. Validate computed expiry, recipient eligibility, policy exceptions, timezone and
   the password-change process, including off-network users and SSPR writeback.
4. Approve a small pilot, enable sending and confirm receipt using message trace.
5. Schedule daily using the full PowerShell path and -NoProfile -NonInteractive
   -File. Use the approved identity/gMSA; never embed passwords in task arguments.
   Enable Start when available and Do not start a new instance.
6. Monitor exit codes, Failures and protected logs. Back up state, define log
   retention and rotate certificates. Disable the task to roll back.

Graph acceptance is not delivery confirmation. State is atomically updated after
each accepted message. A timeout, process interruption or post-send state failure
can still cause duplicates. Inspect logs, Sent Items and message trace before
retrying; do not delete state to force a retry. Exactly-once delivery is not
guaranteed. No AD or password-policy writes are performed.

Disclaimer:
This script is provided as sample code for reference and educational purposes only. It is provided as-is, without warranties or guarantees of any kind. The script is not an officially supported Microsoft product or solution. Users are responsible for reviewing, testing, validating, and approving the script before using it in their environments. Use of this script is at the user's own risk.

.INPUTS
None. This script does not accept pipeline input.

.OUTPUTS
System.Management.Automation.PSCustomObject
One run summary with RunId, Mode, Scanned, WouldSend, Accepted, AlreadyNotified,
Failures, LogPath, StatePath and Results. Results retains the per-account fields.
Dot-sourcing defines functions without running the workflow.

Exit code 1 indicates a fatal or per-account failure when executed as a script.
Successful execution completes normally. Dot-sourced functions do not exit the host.

.LINK
https://learn.microsoft.com/en-us/windows/win32/adschema/a-msds-userpasswordexpirytimecomputed

.LINK
https://learn.microsoft.com/en-us/exchange/permissions-exo/application-rbac
#>

#Requires -Version 5.1

#region Parameters and input validation
[Diagnostics.CodeAnalysis.SuppressMessageAttribute(
    'PSAvoidUsingPlainTextForPassword', 'PasswordChangeInstructions',
    Justification = 'Public password-change instructions are not a password or credential.')]
[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
[OutputType([pscustomobject])]
param(
    [ValidateNotNullOrEmpty()]
    [ValidatePattern('\S')]
    [string]$DomainController,

    [ValidateNotNullOrEmpty()]
    [ValidatePattern('\S')]
    [string]$PilotGroup,

    [ValidateNotNullOrEmpty()]
    [string]$DataDirectory,

    [ValidateNotNullOrEmpty()]
    [ValidateRange(1, 3650)]
    [int[]]$ReminderDays = @(14, 7, 1),

    [switch]$Send,
    [string]$TenantId,
    [string]$ClientId,
    [string]$CertificateThumbprint,
    [string]$SenderMailbox,
    [string]$PasswordChangeInstructions,
    [string]$SupportContact,

    [ValidateNotNullOrEmpty()]
    [string]$DisplayTimeZoneId = [TimeZoneInfo]::Local.Id
)
#endregion

#region Initial configuration
Set-StrictMode -Version Latest
#endregion

#region Prerequisite validation
function Import-ADReminderDependency {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [ValidateNotNullOrEmpty()]
        [string]$Name,

        [Parameter(Mandatory = $true)]
        [ValidateNotNullOrEmpty()]
        [string[]]$CommandName
    )

    Write-Verbose ('Loading required module: {0}.' -f $Name)
    try {
        Import-Module -Name $Name -ErrorAction Stop | Out-Null
        foreach ($requiredCommand in $CommandName) {
            Get-Command -Name $requiredCommand -Module $Name -ErrorAction Stop | Out-Null
        }
    }
    catch {
        $detail = Get-ADReminderSafeMessage -Message $_.Exception.Message
        throw ('Required module "{0}" could not be loaded or lacks a required command. Have an administrator provision a compatible module; nothing was installed automatically. {1}' -f $Name, $detail)
    }
}
#endregion

#region Reusable functions
function Get-ADReminderSafeMessage {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [AllowEmptyString()]
        [string]$Message
    )

    # Redact common secret assignments, authorization headers and standalone JWTs.
    $assignmentPattern = '(?i)(\b(?:access_token|refresh_token|id_token|client_secret|password|authorization)\b["'']?\s*[:=]\s*)(?:"[^"]*"|''[^'']*''|(?:Bearer|Basic)\s+[^\s,;&}\]]+|[^\s,;&}\]]+)'
    $safeMessage = [regex]::Replace($Message, $assignmentPattern, '$1[REDACTED]')
    $safeMessage = [regex]::Replace(
        $safeMessage, '(?i)\b(Bearer|Basic)\s+[A-Za-z0-9._~+/\-=]+', '$1 [REDACTED]')
    return [regex]::Replace(
        $safeMessage, '\beyJ[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\b', '[REDACTED]')
}

function Get-ADReminderSafeErrorRecord {
    [CmdletBinding()]
    [OutputType([Management.Automation.ErrorRecord])]
    param(
        [Parameter(Mandatory = $true)]
        [Management.Automation.ErrorRecord]$ErrorRecord
    )

    $safeMessage = Get-ADReminderSafeMessage -Message $ErrorRecord.Exception.Message
    $originalDetails = if ($null -ne $ErrorRecord.ErrorDetails) { $ErrorRecord.ErrorDetails.Message } else { '' }
    $safeDetails = Get-ADReminderSafeMessage -Message $originalDetails
    if ($safeMessage -eq $ErrorRecord.Exception.Message -and $safeDetails -eq $originalDetails) {
        return $ErrorRecord
    }

    $safeError = [Management.Automation.ErrorRecord]::new(
        [InvalidOperationException]::new($safeMessage),
        'ADReminder.RedactedError',
        $ErrorRecord.CategoryInfo.Category,
        $null)
    if (-not [string]::IsNullOrEmpty($safeDetails)) {
        $safeError.ErrorDetails = [Management.Automation.ErrorDetails]::new($safeDetails)
    }
    return $safeError
}

function Test-ADReminderEmailAddress {
    [CmdletBinding()]
    [OutputType([bool])]
    param(
        [AllowEmptyString()]
        [string]$Address
    )

    if ([string]::IsNullOrWhiteSpace($Address) -or $Address -match '[\r\n]') {
        return $false
    }

    try {
        $parsedAddress = [System.Net.Mail.MailAddress]::new($Address)
        return $parsedAddress.Address -eq $Address -and $Address -match '^[^@\s]+@[^@\s]+$'
    }
    catch [System.FormatException] {
        return $false
    }
}

function Get-ADReminderCandidate {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory = $true)]
        [ValidateNotNull()]
        [object]$User,

        [Parameter(Mandatory = $true)]
        [DateTimeOffset]$NowUtc,

        [ValidateNotNullOrEmpty()]
        [ValidateRange(1, 3650)]
        [int[]]$ReminderDays = @(14, 7, 1)
    )

    $result = [pscustomobject]@{
        UserId         = [string]$User.ObjectGUID
        DisplayName    = [string]$User.DisplayName
        Email          = [string]$User.mail
        ExpiryUtc      = $null
        ExpiryFileTime = $null
        DaysRemaining = $null
        Status         = 'NotDue'
        Error          = $null
    }

    $userId = [guid]::Empty
    if (-not [guid]::TryParse($result.UserId, [ref]$userId)) {
        $result.Status = 'InvalidADData'
        $result.Error = 'AD returned an invalid object GUID.'
        return $result
    }
    $result.UserId = $userId.ToString('D')

    if (-not $User.Enabled) {
        $result.Status = 'Disabled'
        return $result
    }
    if ($User.PasswordNeverExpires) {
        $result.Status = 'NeverExpires'
        return $result
    }

    $passwordLastSet = 0L
    if (-not [long]::TryParse([string]$User.pwdLastSet, [ref]$passwordLastSet) -or $passwordLastSet -lt 0) {
        $result.Status = 'InvalidADData'
        $result.Error = 'AD returned an invalid pwdLastSet value.'
        return $result
    }
    if ($passwordLastSet -eq 0) {
        $result.Status = 'PasswordChangeRequired'
        return $result
    }

    $expiryFileTime = 0L
    if (-not [long]::TryParse([string]$User.'msDS-UserPasswordExpiryTimeComputed', [ref]$expiryFileTime) -or
        $expiryFileTime -le 0) {
        $result.Status = 'InvalidExpiry'
        $result.Error = 'AD did not return a positive computed expiry timestamp.'
        return $result
    }
    if ($expiryFileTime -eq [long]::MaxValue) {
        $result.Status = 'NeverExpires'
        return $result
    }

    try {
        $expiryUtc = [DateTime]::FromFileTimeUtc($expiryFileTime)
    }
    catch [System.ArgumentOutOfRangeException] {
        $result.Status = 'InvalidExpiry'
        $result.Error = 'AD returned a computed expiry outside the supported date range.'
        return $result
    }

    $result.ExpiryFileTime = $expiryFileTime
    $result.ExpiryUtc = $expiryUtc.ToString('o', [Globalization.CultureInfo]::InvariantCulture)
    if ($expiryUtc -le $NowUtc.UtcDateTime) {
        $result.Status = 'Expired'
        return $result
    }

    $result.DaysRemaining = [int][Math]::Ceiling(($expiryUtc - $NowUtc.UtcDateTime).TotalDays)
    if ([string]::IsNullOrWhiteSpace($result.Email)) {
        $result.Status = 'MissingEmail'
        $result.Error = 'The AD mail attribute is empty; a UPN is not assumed to be a mailbox.'
        return $result
    }
    if (-not (Test-ADReminderEmailAddress -Address $result.Email)) {
        $result.Status = 'InvalidEmail'
        $result.Error = 'The AD mail attribute is not a single valid email address.'
        return $result
    }
    if ($ReminderDays -contains $result.DaysRemaining) {
        $result.Status = 'Due'
    }
    return $result
}

function Get-ADReminderUsers {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute(
        'PSUseSingularNouns', '',
        Justification = 'Retained for compatibility with existing dot-sourced callers and test doubles.')]
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [ValidateNotNullOrEmpty()]
        [ValidatePattern('\S')]
        [string]$DomainController,

        [Parameter(Mandatory = $true)]
        [ValidateNotNullOrEmpty()]
        [ValidatePattern('\S')]
        [string]$PilotGroup
    )

    Import-ADReminderDependency -Name 'ActiveDirectory' -CommandName 'Get-ADGroup', 'Get-ADUser'
    Write-Verbose 'Reading direct user members of the approved AD group.'
    $group = Get-ADGroup -Identity $PilotGroup -Server $DomainController -ErrorAction Stop
    $groupDistinguishedName = $group.DistinguishedName
    Get-ADUser -Filter { memberOf -eq $groupDistinguishedName } -Server $DomainController -Properties @(
        'DisplayName', 'mail', 'PasswordNeverExpires', 'pwdLastSet',
        'msDS-UserPasswordExpiryTimeComputed'
    ) -ErrorAction Stop
}

function Read-ADReminderState {
    [CmdletBinding()]
    [OutputType([hashtable])]
    param(
        [Parameter(Mandatory = $true)]
        [ValidateNotNullOrEmpty()]
        [string]$Path
    )

    if (-not (Test-Path -LiteralPath $Path -ErrorAction Stop)) {
        return @{}
    }

    $document = Get-Content -LiteralPath $Path -Raw -Encoding UTF8 -ErrorAction Stop |
        ConvertFrom-Json -ErrorAction Stop
    if ($null -eq $document -or $document -isnot [pscustomobject] -or
        $null -eq $document.PSObject.Properties['Version'] -or $document.Version -ne 1 -or
        $null -eq $document.PSObject.Properties['Notifications'] -or
        $document.Notifications -isnot [pscustomobject]) {
        throw 'Notification state is invalid or has an unsupported version. Do not reset it without checking prior sends.'
    }

    $state = @{}
    foreach ($entry in $document.Notifications.PSObject.Properties) {
        $keyParts = $entry.Name.Split('|')
        $userId = [guid]::Empty
        $expiryFileTime = 0L
        $reminderDay = 0
        $acceptedUtc = [DateTimeOffset]::MinValue
        if ($keyParts.Count -ne 3 -or
            -not [guid]::TryParse($keyParts[0], [ref]$userId) -or
            -not [long]::TryParse($keyParts[1], [ref]$expiryFileTime) -or $expiryFileTime -le 0 -or
            -not [int]::TryParse($keyParts[2], [ref]$reminderDay) -or $reminderDay -le 0) {
            throw 'Notification state contains an invalid entry. Check prior sends before repairing it.'
        }

        # ConvertFrom-Json materializes ISO timestamps as DateTime on some runtimes.
        if ($entry.Value -is [DateTime] -and $entry.Value.Kind -ne [DateTimeKind]::Unspecified) {
            $acceptedUtc = [DateTimeOffset]$entry.Value
        }
        elseif ($entry.Value -is [DateTimeOffset]) {
            $acceptedUtc = $entry.Value
        }
        elseif ($entry.Value -isnot [string] -or
            -not [DateTimeOffset]::TryParseExact($entry.Value, 'o',
                [Globalization.CultureInfo]::InvariantCulture,
                [Globalization.DateTimeStyles]::None, [ref]$acceptedUtc)) {
            throw 'Notification state contains an invalid entry. Check prior sends before repairing it.'
        }
        $state[$entry.Name] = $acceptedUtc.ToUniversalTime().ToString('o')
    }
    return $state
}

function Save-ADReminderState {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [ValidateNotNullOrEmpty()]
        [string]$Path,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [hashtable]$State
    )

    $temporaryPath = '{0}.{1}.tmp' -f $Path, [guid]::NewGuid().ToString('N')
    try {
        $stateJson = [ordered]@{ Version = 1; Notifications = $State } | ConvertTo-Json -Depth 4
        [IO.File]::WriteAllText($temporaryPath, $stateJson, [Text.UTF8Encoding]::new($false))
        if ([IO.File]::Exists($Path)) {
            [IO.File]::Replace($temporaryPath, $Path, [NullString]::Value)
        }
        else {
            [IO.File]::Move($temporaryPath, $Path)
        }
    }
    finally {
        if ([IO.File]::Exists($temporaryPath)) {
            [IO.File]::Delete($temporaryPath)
        }
    }
}

function Write-ADReminderLog {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [ValidateNotNullOrEmpty()]
        [string]$Path,

        [Parameter(Mandatory = $true)]
        [ValidateNotNullOrEmpty()]
        [string]$RunId,

        [Parameter(Mandatory = $true)]
        [Alias('Event')]
        [ValidateNotNullOrEmpty()]
        [string]$EventName,

        [ValidateSet('INFO', 'Information', 'Warning', 'Error')]
        [string]$Level = 'Information',

        [hashtable]$Details = @{}
    )

    $canonicalLevel = switch ($Level) {
        'Warning' { 'Warning' }
        'Error' { 'Error' }
        default { 'Information' }
    }
    $safeDetails = @{}
    foreach ($detailName in $Details.Keys) {
        $detailValue = $Details[$detailName]
        if ($detailValue -is [string]) {
            $detailValue = Get-ADReminderSafeMessage -Message $detailValue
        }
        $safeDetails[$detailName] = $detailValue
    }

    $logLine = [ordered]@{
        TimestampUtc = [DateTimeOffset]::UtcNow.ToString('o')
        RunId        = $RunId
        Level        = $canonicalLevel
        Event        = $EventName
        Details      = $safeDetails
    } | ConvertTo-Json -Depth 5 -Compress
    [IO.File]::AppendAllText($Path, $logLine + [Environment]::NewLine, [Text.UTF8Encoding]::new($false))
}

function Connect-ADReminderGraph {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][ValidateNotNullOrEmpty()][string]$TenantId,
        [Parameter(Mandatory = $true)][ValidateNotNullOrEmpty()][string]$ClientId,
        [Parameter(Mandatory = $true)][ValidateNotNullOrEmpty()][string]$CertificateThumbprint
    )

    Import-ADReminderDependency -Name 'Microsoft.Graph.Authentication' -CommandName @(
        'Connect-MgGraph', 'Disconnect-MgGraph', 'Set-MgRequestContext'
    )
    Import-ADReminderDependency -Name 'Microsoft.Graph.Users.Actions' -CommandName 'Send-MgUserMail'
    Write-Verbose 'Connecting to Microsoft Graph using the configured application certificate.'
    Connect-MgGraph -TenantId $TenantId -ClientId $ClientId -CertificateThumbprint $CertificateThumbprint `
        -ContextScope Process -NoWelcome -ErrorAction Stop | Out-Null
}

function Send-ADReminderMail {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute(
        'PSAvoidUsingPlainTextForPassword', 'PasswordChangeInstructions',
        Justification = 'Public password-change instructions are not a password or credential.')]
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][ValidateNotNull()][object]$Candidate,
        [Parameter(Mandatory = $true)][ValidateNotNullOrEmpty()][string]$SenderMailbox,
        [Parameter(Mandatory = $true)][ValidateNotNullOrEmpty()][string]$PasswordChangeInstructions,
        [Parameter(Mandatory = $true)][ValidateNotNullOrEmpty()][string]$SupportContact,
        [Parameter(Mandatory = $true)][TimeZoneInfo]$TimeZone
    )

    $expiry = [DateTimeOffset]::Parse($Candidate.ExpiryUtc, [Globalization.CultureInfo]::InvariantCulture)
    $localExpiry = [TimeZoneInfo]::ConvertTime($expiry, $TimeZone).ToString(
        'yyyy-MM-dd HH:mm zzz', [Globalization.CultureInfo]::InvariantCulture)
    $unit = if ($Candidate.DaysRemaining -eq 1) { 'day' } else { 'days' }
    $greeting = if ([string]::IsNullOrWhiteSpace($Candidate.DisplayName)) {
        'Hello,'
    }
    else {
        'Hello {0},' -f $Candidate.DisplayName
    }
    $body = @"
$greeting

Your on-premises work password expires on $localExpiry ($($TimeZone.Id)), in approximately $($Candidate.DaysRemaining) $unit.

Please change your password before it expires using this approved process:
$PasswordChangeInstructions

An expired password can interrupt Wi-Fi, file shares, printers and other AD-connected applications.

For assistance, contact: $SupportContact
We will never ask you to email your password.
"@
    $mailParameters = @{
        message = @{
            subject      = 'Action required: your work password expires in {0} {1}' -f $Candidate.DaysRemaining, $unit
            body         = @{ contentType = 'Text'; content = $body }
            toRecipients = @(@{ emailAddress = @{ address = $Candidate.Email } })
        }
        saveToSentItems = $true
    }

    # The orchestrator owns ShouldProcess so authentication and state stay aligned.
    Send-MgUserMail -UserId $SenderMailbox -BodyParameter $mailParameters -Confirm:$false -ErrorAction Stop
}
#endregion

#region Main execution logic
function Invoke-ADPasswordExpiryReminder {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute(
        'PSAvoidUsingPlainTextForPassword', 'PasswordChangeInstructions',
        Justification = 'Public password-change instructions are not a password or credential.')]
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory = $true)]
        [ValidateNotNullOrEmpty()]
        [ValidatePattern('\S')]
        [string]$DomainController,

        [Parameter(Mandatory = $true)]
        [ValidateNotNullOrEmpty()]
        [ValidatePattern('\S')]
        [string]$PilotGroup,

        [Parameter(Mandatory = $true)]
        [ValidateNotNullOrEmpty()]
        [string]$DataDirectory,

        [ValidateNotNullOrEmpty()]
        [ValidateRange(1, 3650)]
        [int[]]$ReminderDays = @(14, 7, 1),

        [switch]$Send,
        [string]$TenantId,
        [string]$ClientId,
        [string]$CertificateThumbprint,
        [string]$SenderMailbox,
        [string]$PasswordChangeInstructions,
        [string]$SupportContact,

        [ValidateNotNullOrEmpty()]
        [string]$DisplayTimeZoneId = [TimeZoneInfo]::Local.Id
    )

    $ErrorActionPreference = 'Stop'
    if ($Send) {
        $tenantGuid = [guid]::Empty
        $clientGuid = [guid]::Empty
        if (-not [guid]::TryParse($TenantId, [ref]$tenantGuid) -or
            -not [guid]::TryParse($ClientId, [ref]$clientGuid) -or
            $CertificateThumbprint -notmatch '^[A-Fa-f0-9]{40}$' -or
            -not (Test-ADReminderEmailAddress -Address $SenderMailbox) -or
            [string]::IsNullOrWhiteSpace($PasswordChangeInstructions) -or
            [string]::IsNullOrWhiteSpace($SupportContact)) {
            throw '-Send requires valid TenantId, ClientId, CertificateThumbprint, SenderMailbox UPN, PasswordChangeInstructions and SupportContact.'
        }
    }

    $timeZone = [TimeZoneInfo]::FindSystemTimeZoneById($DisplayTimeZoneId)
    $directory = Get-Item -LiteralPath $DataDirectory -ErrorAction Stop
    if (-not $directory.PSIsContainer -or $directory.PSProvider.Name -ne 'FileSystem' -or
        $directory.FullName.StartsWith('\\')) {
        throw 'DataDirectory must be an existing protected local filesystem directory, not a network share.'
    }

    $statePath = Join-Path $directory.FullName 'reminders.json'
    $logPath = Join-Path $directory.FullName ('password-expiry-{0}.jsonl' -f [DateTime]::UtcNow.ToString('yyyyMMdd'))
    $lockPath = Join-Path $directory.FullName 'reminders.lock'
    $runId = [guid]::NewGuid().ToString('D')
    $mode = if ($Send) { 'Send' } else { 'Preview' }
    $runLock = $null
    $graphConnected = $false
    $failureCount = 0
    $results = [Collections.Generic.List[object]]::new()
    $statusCounts = @{}

    try {
        $runLock = [IO.File]::Open(
            $lockPath, [IO.FileMode]::OpenOrCreate, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
        Write-Verbose ('Starting password-expiry run {0} in {1} mode.' -f $runId, $mode)
        Write-ADReminderLog -Path $logPath -RunId $runId -EventName 'RunStarted' -Details @{
            Mode = $mode; DomainController = $DomainController; DirectMemberGroup = $PilotGroup
        }

        $notificationState = Read-ADReminderState -Path $statePath
        $users = @(Get-ADReminderUsers -DomainController $DomainController -PilotGroup $PilotGroup -ErrorAction Stop)
        if ($users.Count -eq 0) {
            throw 'No direct user members were returned. Verify the approved group, domain controller and read permissions.'
        }
        Write-Verbose ('Retrieved {0} direct user members.' -f $users.Count)

        foreach ($user in $users) {
            $candidate = Get-ADReminderCandidate -User $user -NowUtc ([DateTimeOffset]::UtcNow) -ReminderDays $ReminderDays
            if ($candidate.Status -eq 'Due') {
                $notificationKey = '{0}|{1}|{2}' -f $candidate.UserId, $candidate.ExpiryFileTime, $candidate.DaysRemaining
                if ($notificationState.ContainsKey($notificationKey)) {
                    $candidate.Status = 'AlreadyNotified'
                }
                elseif (-not $Send) {
                    $candidate.Status = 'WouldSend'
                }
                elseif (-not $PSCmdlet.ShouldProcess(
                    ('AD object {0}' -f $candidate.UserId), 'Send password-expiry reminder email')) {
                    $candidate.Status = 'WouldSend'
                }
                else {
                    if (-not $graphConnected) {
                        Connect-ADReminderGraph -TenantId $TenantId -ClientId $ClientId `
                            -CertificateThumbprint $CertificateThumbprint -ErrorAction Stop
                        $graphConnected = $true
                        # The SDK honors Retry-After; bound its retries and request duration.
                        Set-MgRequestContext -MaxRetry 3 -RetriesTimeLimit 60 -ClientTimeout 60 -ErrorAction Stop | Out-Null
                    }

                    try {
                        Send-ADReminderMail -Candidate $candidate -SenderMailbox $SenderMailbox `
                            -PasswordChangeInstructions $PasswordChangeInstructions -SupportContact $SupportContact `
                            -TimeZone $timeZone -ErrorAction Stop
                    }
                    catch {
                        $candidate.Status = 'Failed'
                        $candidate.Error = Get-ADReminderSafeMessage -Message $_.Exception.Message
                    }

                    if ($candidate.Status -eq 'Due') {
                        $notificationState[$notificationKey] = [DateTimeOffset]::UtcNow.ToString('o')
                        try {
                            Save-ADReminderState -Path $statePath -State $notificationState
                        }
                        catch {
                            $detail = Get-ADReminderSafeMessage -Message $_.Exception.Message
                            throw ('Graph accepted mail for {0}, but notification state could not be saved. Stop and inspect prior sends before retrying. {1}' -f $candidate.UserId, $detail)
                        }
                        $candidate.Status = 'Accepted'
                    }
                }
            }

            $logLevel = 'Information'
            if ($candidate.Status -in @('InvalidADData', 'InvalidExpiry', 'MissingEmail', 'InvalidEmail', 'Failed')) {
                $logLevel = 'Error'
                $failureCount++
            }
            elseif ($candidate.Status -in @('Expired', 'PasswordChangeRequired')) {
                $logLevel = 'Warning'
            }

            Write-ADReminderLog -Path $logPath -RunId $runId -EventName 'AccountProcessed' -Level $logLevel -Details @{
                UserId = $candidate.UserId; Status = $candidate.Status; DaysRemaining = $candidate.DaysRemaining
                ExpiryUtc = $candidate.ExpiryUtc; Error = $candidate.Error
            }
            if ($logLevel -eq 'Error') {
                Write-Error -Message ('Account {0}: {1}' -f $candidate.UserId, $candidate.Error) -ErrorAction Continue
            }
            elseif ($logLevel -eq 'Warning') {
                Write-Warning ('Account {0}: {1}; no pre-expiry reminder sent.' -f $candidate.UserId, $candidate.Status)
            }

            $results.Add($candidate)
            if (-not $statusCounts.ContainsKey($candidate.Status)) {
                $statusCounts[$candidate.Status] = 0
            }
            $statusCounts[$candidate.Status]++
        }

        $summary = [pscustomobject]@{
            RunId           = $runId
            Mode            = $mode
            Scanned         = $results.Count
            WouldSend       = [int]$statusCounts['WouldSend']
            Accepted        = [int]$statusCounts['Accepted']
            AlreadyNotified = [int]$statusCounts['AlreadyNotified']
            Failures        = $failureCount
            LogPath         = $logPath
            StatePath       = $statePath
            Results         = $results.ToArray()
        }
        Write-ADReminderLog -Path $logPath -RunId $runId -EventName 'RunCompleted' -Details @{
            Mode = $mode; Scanned = $summary.Scanned; WouldSend = $summary.WouldSend
            Accepted = $summary.Accepted; AlreadyNotified = $summary.AlreadyNotified; Failures = $failureCount
        }
        Write-Verbose ('Completed run {0}: {1} accounts, {2} accepted, {3} failures.' -f
            $runId, $summary.Scanned, $summary.Accepted, $failureCount)
        return $summary
    }
    # Error handling
    catch {
        $failure = Get-ADReminderSafeErrorRecord -ErrorRecord $_
        try {
            Write-ADReminderLog -Path $logPath -RunId $runId -EventName 'RunFailed' -Level Error -Details @{
                Error = $failure.Exception.Message
            }
        }
        catch {
            $detail = Get-ADReminderSafeMessage -Message $_.Exception.Message
            Write-Warning ('Could not write the failure log: {0}' -f $detail)
        }
        throw $failure
    }
    # Cleanup and resource management
    finally {
        try {
            if ($graphConnected) {
                try {
                    Disconnect-MgGraph -ErrorAction Stop | Out-Null
                }
                catch {
                    $detail = Get-ADReminderSafeMessage -Message $_.Exception.Message
                    Write-Warning ('Graph disconnect failed: {0}' -f $detail)
                }
            }
        }
        finally {
            if ($null -ne $runLock) {
                $runLock.Dispose()
            }
        }
    }
}
#endregion

#region Exit codes and execution results
if ($MyInvocation.InvocationName -ne '.') {
    try {
        $report = Invoke-ADPasswordExpiryReminder @PSBoundParameters
        $report
        if ($report.Failures -gt 0) {
            exit 1
        }
    }
    catch {
        $failure = Get-ADReminderSafeErrorRecord -ErrorRecord $_
        Write-Error -ErrorRecord $failure -ErrorAction Continue
        exit 1
    }
}
#endregion
