#requires -Version 5.1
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
Normal reruns are suppressed using a local notification-state file.

.PARAMETER DomainController
Domain controller serving the users' domain, not a global catalog endpoint.

.PARAMETER PilotGroup
Approved AD group containing the intended hybrid users as DIRECT members.
Nested groups and primary-group membership are not expanded. AD membership
does not itself prove that an account is synchronized to Entra ID.

.PARAMETER DataDirectory
Existing local, protected directory for state, JSON-lines logs and a run lock.
Prepare its NTFS permissions before running: the execution identity needs
Modify; administrators need access; ordinary users must not have access.
Preview writes logs and a lock file, but never notification state or email.

.PARAMETER SenderMailbox
User principal name of the dedicated Exchange Online sending mailbox.
Use its UPN, not an arbitrary SMTP alias.

.PARAMETER DisplayTimeZoneId
Windows timezone ID for the email's expiry timestamp. Defaults to the host's
local timezone. UTC is used for all reminder-window calculations.

.PARAMETER PasswordChangeInstructions
Customer-approved password-change instructions. Do not assume a cloud reset
updates AD unless password writeback has been confirmed.

.EXAMPLE
$report = .\Send-ADPasswordExpiryReminder.ps1 -DomainController 'dc01.example.test' -PilotGroup 'PasswordExpiry-Pilot' -DataDirectory 'C:\ProgramData\ADPasswordReminders'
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
.\Send-ADPasswordExpiryReminder.ps1 @settings -Send

Replace every example value. Only use -Send after approving the pilot.

.NOTES
Prerequisites:
- Domain-joined Windows host, AD connectivity and the RSAT ActiveDirectory module.
- Script signing/trust that satisfies the customer's execution policy; do not
  bypass enterprise execution-policy requirements.
- A least-privilege execution identity with read access to the approved AD group
  and required user attributes. Domain administrator rights are not required.
- For sending only: Microsoft.Graph.Authentication and
  Microsoft.Graph.Users.Actions, outbound Graph connectivity and an app
  certificate whose private key is accessible to the execution identity.
- Exchange Online Application RBAC Application Mail.Send scoped to the sender
  mailbox. Do NOT add overlapping tenant-wide Entra Mail.Send consent: grants
  are additive. Have the Exchange administrator verify the effective scope.
  https://learn.microsoft.com/en-us/exchange/permissions-exo/application-rbac

Pilot and scheduling:
1. Prepare the protected data folder and run preview under the intended task
   identity. Validate AD expiry dates, recipients and the password-change process.
2. Approve a small direct-member pilot, run with -Send, confirm receipt and check
   Exchange message trace. Graph acceptance does not prove delivery.
3. In Windows Task Scheduler, use the full installed PowerShell executable path,
   -NoProfile -NonInteractive -File, this script's full path and approved
   parameter values. Configure the approved service identity/gMSA and required
   batch-logon/certificate access; do not embed passwords in task arguments.
4. Add a daily trigger at the agreed local time; enable Start when available and
   Do not start a new instance. Configure failure monitoring and retries within
   the current reminder window. A lock also prevents overlapping script runs.
5. Monitor nonzero exit codes and Failures in the report/log. Skipped expired or
   change-at-next-logon accounts are reported, not sent pre-expiry reminders.
6. Disable the task to roll back. Do not delete notification state to retry:
   this can resend accepted messages. Back up state and define log retention
   and certificate rotation with the operational owner.

Exit code is 1 on fatal or per-account errors. State is updated after each
accepted message using atomic replacement on the local filesystem. A timeout,
interrupted process or state-write failure after submission can still cause a
duplicate on rerun: inspect the log, Sent Items and message trace before retrying.
Exactly-once email delivery is not guaranteed. No AD or password-policy writes
are performed. Live AD, authorization and delivery must be customer-validated.
#>
[CmdletBinding()]
param(
    [string]$DomainController,
    [string]$PilotGroup,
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
    [string]$DisplayTimeZoneId = [TimeZoneInfo]::Local.Id
)

Set-StrictMode -Version Latest

function Test-ADReminderEmailAddress {
    param([string]$Address)

    if ([string]::IsNullOrWhiteSpace($Address) -or $Address -match '[\r\n]') {
        return $false
    }

    try {
        $parsed = [System.Net.Mail.MailAddress]::new($Address)
        return $parsed.Address -eq $Address -and $Address -match '^[^@\s]+@[^@\s]+$'
    }
    catch [System.FormatException] {
        return $false
    }
}

function Get-ADReminderCandidate {
    param(
        [Parameter(Mandatory = $true)][object]$User,
        [Parameter(Mandatory = $true)][DateTimeOffset]$NowUtc,
        [int[]]$ReminderDays = @(14, 7, 1)
    )

    $result = [pscustomobject]@{
        UserId = [string]$User.ObjectGUID
        DisplayName = [string]$User.DisplayName
        Email = [string]$User.mail
        ExpiryUtc = $null
        ExpiryFileTime = $null
        DaysRemaining = $null
        Status = 'NotDue'
        Error = $null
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

    $lastSet = 0L
    if (-not [long]::TryParse([string]$User.pwdLastSet, [ref]$lastSet) -or $lastSet -lt 0) {
        $result.Status = 'InvalidADData'
        $result.Error = 'AD returned an invalid pwdLastSet value.'
        return $result
    }
    if ($lastSet -eq 0) {
        $result.Status = 'PasswordChangeRequired'
        return $result
    }

    $fileTime = 0L
    if (-not [long]::TryParse([string]$User.'msDS-UserPasswordExpiryTimeComputed', [ref]$fileTime) -or $fileTime -le 0) {
        $result.Status = 'InvalidExpiry'
        $result.Error = 'AD did not return a positive computed expiry timestamp.'
        return $result
    }
    if ($fileTime -eq [long]::MaxValue) {
        $result.Status = 'NeverExpires'
        return $result
    }
    try {
        $expiry = [DateTime]::FromFileTimeUtc($fileTime)
    }
    catch [System.ArgumentOutOfRangeException] {
        $result.Status = 'InvalidExpiry'
        $result.Error = 'AD returned a computed expiry outside the supported date range.'
        return $result
    }

    $result.ExpiryFileTime = $fileTime
    $result.ExpiryUtc = $expiry.ToString('o', [Globalization.CultureInfo]::InvariantCulture)
    if ($expiry -le $NowUtc.UtcDateTime) {
        $result.Status = 'Expired'
        return $result
    }
    $result.DaysRemaining = [int][Math]::Ceiling(($expiry - $NowUtc.UtcDateTime).TotalDays)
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
    [CmdletBinding()]
    param([string]$DomainController, [string]$PilotGroup)

    Import-Module ActiveDirectory -ErrorAction Stop
    $group = Get-ADGroup -Identity $PilotGroup -Server $DomainController -ErrorAction Stop
    $groupDn = $group.DistinguishedName
    Get-ADUser -Filter { memberOf -eq $groupDn } -Server $DomainController -Properties @(
        'DisplayName', 'mail', 'PasswordNeverExpires', 'pwdLastSet',
        'msDS-UserPasswordExpiryTimeComputed'
    ) -ErrorAction Stop
}

function Read-ADReminderState {
    param([string]$Path)

    if (-not (Test-Path -LiteralPath $Path)) {
        return @{}
    }
    $document = Get-Content -LiteralPath $Path -Raw -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
    if ($null -eq $document -or $document -isnot [pscustomobject] -or
        $null -eq $document.PSObject.Properties['Version'] -or $document.Version -ne 1 -or
        $null -eq $document.PSObject.Properties['Notifications'] -or
        $document.Notifications -isnot [pscustomobject]) {
        throw 'Notification state is invalid or has an unsupported version. Do not reset it without checking prior sends.'
    }

    $state = @{}
    foreach ($entry in $document.Notifications.PSObject.Properties) {
        $parts = $entry.Name.Split('|')
        $id = [guid]::Empty
        $expiry = 0L
        $day = 0
        $accepted = [DateTimeOffset]::MinValue
        if ($parts.Count -ne 3 -or
            -not [guid]::TryParse($parts[0], [ref]$id) -or
            -not [long]::TryParse($parts[1], [ref]$expiry) -or $expiry -le 0 -or
            -not [int]::TryParse($parts[2], [ref]$day) -or $day -le 0) {
            throw 'Notification state contains an invalid entry. Check prior sends before repairing it.'
        }
        # ConvertFrom-Json materializes ISO timestamps as DateTime on some runtimes.
        if ($entry.Value -is [DateTime] -and $entry.Value.Kind -ne [DateTimeKind]::Unspecified) {
            $accepted = [DateTimeOffset]$entry.Value
        }
        elseif ($entry.Value -is [DateTimeOffset]) {
            $accepted = $entry.Value
        }
        elseif ($entry.Value -isnot [string] -or
            -not [DateTimeOffset]::TryParseExact($entry.Value, 'o',
                [Globalization.CultureInfo]::InvariantCulture,
                [Globalization.DateTimeStyles]::None, [ref]$accepted)) {
            throw 'Notification state contains an invalid entry. Check prior sends before repairing it.'
        }
        $state[$entry.Name] = $accepted.ToUniversalTime().ToString('o')
    }
    return $state
}

function Save-ADReminderState {
    param([string]$Path, [hashtable]$State)

    $temporaryPath = '{0}.{1}.tmp' -f $Path, [guid]::NewGuid().ToString('N')
    try {
        $json = [ordered]@{ Version = 1; Notifications = $State } | ConvertTo-Json -Depth 4
        [IO.File]::WriteAllText($temporaryPath, $json, [Text.UTF8Encoding]::new($false))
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
    param(
        [string]$Path,
        [string]$RunId,
        [string]$Event,
        [ValidateSet('Information', 'Warning', 'Error')][string]$Level = 'Information',
        [hashtable]$Details = @{}
    )

    $line = [ordered]@{
        TimestampUtc = [DateTimeOffset]::UtcNow.ToString('o')
        RunId = $RunId
        Level = $Level
        Event = $Event
        Details = $Details
    } | ConvertTo-Json -Depth 5 -Compress
    [IO.File]::AppendAllText($Path, $line + [Environment]::NewLine, [Text.UTF8Encoding]::new($false))
}

function Connect-ADReminderGraph {
    [CmdletBinding()]
    param([string]$TenantId, [string]$ClientId, [string]$CertificateThumbprint)

    Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
    Import-Module Microsoft.Graph.Users.Actions -ErrorAction Stop
    Connect-MgGraph -TenantId $TenantId -ClientId $ClientId -CertificateThumbprint $CertificateThumbprint `
        -ContextScope Process -NoWelcome -ErrorAction Stop | Out-Null
}

function Send-ADReminderMail {
    [CmdletBinding()]
    param(
        [object]$Candidate,
        [string]$SenderMailbox,
        [string]$PasswordChangeInstructions,
        [string]$SupportContact,
        [TimeZoneInfo]$TimeZone
    )

    $expiry = [DateTimeOffset]::Parse($Candidate.ExpiryUtc, [Globalization.CultureInfo]::InvariantCulture)
    $localExpiry = [TimeZoneInfo]::ConvertTime($expiry, $TimeZone).ToString(
        'yyyy-MM-dd HH:mm zzz', [Globalization.CultureInfo]::InvariantCulture)
    $unit = if ($Candidate.DaysRemaining -eq 1) { 'day' } else { 'days' }
    $greeting = if ([string]::IsNullOrWhiteSpace($Candidate.DisplayName)) { 'Hello,' } else { 'Hello {0},' -f $Candidate.DisplayName }
    $body = @"
$greeting

Your on-premises work password expires on $localExpiry ($($TimeZone.Id)), in approximately $($Candidate.DaysRemaining) $unit.

Please change your password before it expires using this approved process:
$PasswordChangeInstructions

An expired password can interrupt Wi-Fi, file shares, printers and other AD-connected applications.

For assistance, contact: $SupportContact
We will never ask you to email your password.
"@
    $parameters = @{
        message = @{
            subject = 'Action required: your work password expires in {0} {1}' -f $Candidate.DaysRemaining, $unit
            body = @{ contentType = 'Text'; content = $body }
            toRecipients = @(@{ emailAddress = @{ address = $Candidate.Email } })
        }
        saveToSentItems = $true
    }
    Send-MgUserMail -UserId $SenderMailbox -BodyParameter $parameters -ErrorAction Stop
}

function Invoke-ADPasswordExpiryReminder {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][ValidateNotNullOrEmpty()][string]$DomainController,
        [Parameter(Mandatory = $true)][ValidateNotNullOrEmpty()][string]$PilotGroup,
        [Parameter(Mandatory = $true)][ValidateNotNullOrEmpty()][string]$DataDirectory,
        [ValidateNotNullOrEmpty()][ValidateRange(1, 3650)][int[]]$ReminderDays = @(14, 7, 1),
        [switch]$Send,
        [string]$TenantId,
        [string]$ClientId,
        [string]$CertificateThumbprint,
        [string]$SenderMailbox,
        [string]$PasswordChangeInstructions,
        [string]$SupportContact,
        [string]$DisplayTimeZoneId = [TimeZoneInfo]::Local.Id
    )

    $ErrorActionPreference = 'Stop'
    if ($Send) {
        $tenant = [guid]::Empty
        $client = [guid]::Empty
        if (-not [guid]::TryParse($TenantId, [ref]$tenant) -or
            -not [guid]::TryParse($ClientId, [ref]$client) -or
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
    $lock = $null
    $graphConnected = $false
    $failures = 0
    $results = [Collections.Generic.List[object]]::new()
    $counts = @{}

    try {
        $lock = [IO.File]::Open($lockPath, [IO.FileMode]::OpenOrCreate, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
        Write-ADReminderLog -Path $logPath -RunId $runId -Event 'RunStarted' -Details @{
            Mode = $mode; DomainController = $DomainController; DirectMemberGroup = $PilotGroup
        }
        $state = Read-ADReminderState -Path $statePath
        $users = @(Get-ADReminderUsers -DomainController $DomainController -PilotGroup $PilotGroup -ErrorAction Stop)
        if ($users.Count -eq 0) {
            throw 'No direct user members were returned. Verify the approved group, domain controller and read permissions.'
        }

        foreach ($user in $users) {
            $candidate = Get-ADReminderCandidate -User $user -NowUtc ([DateTimeOffset]::UtcNow) -ReminderDays $ReminderDays
            if ($candidate.Status -eq 'Due') {
                $key = '{0}|{1}|{2}' -f $candidate.UserId, $candidate.ExpiryFileTime, $candidate.DaysRemaining
                if ($state.ContainsKey($key)) {
                    $candidate.Status = 'AlreadyNotified'
                }
                elseif (-not $Send) {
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
                        $candidate.Error = $_.Exception.Message
                    }
                    if ($candidate.Status -eq 'Due') {
                        $state[$key] = [DateTimeOffset]::UtcNow.ToString('o')
                        try {
                            Save-ADReminderState -Path $statePath -State $state
                        }
                        catch {
                            throw ('Graph accepted mail for {0}, but notification state could not be saved. Stop and inspect prior sends before retrying. {1}' -f $candidate.UserId, $_.Exception.Message)
                        }
                        $candidate.Status = 'Accepted'
                    }
                }
            }

            $level = 'Information'
            if ($candidate.Status -in @('InvalidADData', 'InvalidExpiry', 'MissingEmail', 'InvalidEmail', 'Failed')) {
                $level = 'Error'
                $failures++
            }
            elseif ($candidate.Status -in @('Expired', 'PasswordChangeRequired')) {
                $level = 'Warning'
            }
            Write-ADReminderLog -Path $logPath -RunId $runId -Event 'AccountProcessed' -Level $level -Details @{
                UserId = $candidate.UserId; Status = $candidate.Status; DaysRemaining = $candidate.DaysRemaining
                ExpiryUtc = $candidate.ExpiryUtc; Error = $candidate.Error
            }
            if ($level -eq 'Error') {
                Write-Error -Message ('Account {0}: {1}' -f $candidate.UserId, $candidate.Error) -ErrorAction Continue
            }
            elseif ($level -eq 'Warning') {
                Write-Warning ('Account {0}: {1}; no pre-expiry reminder sent.' -f $candidate.UserId, $candidate.Status)
            }
            $results.Add($candidate)
            if (-not $counts.ContainsKey($candidate.Status)) {
                $counts[$candidate.Status] = 0
            }
            $counts[$candidate.Status]++
        }

        $summary = [pscustomobject]@{
            RunId = $runId
            Mode = $mode
            Scanned = $results.Count
            WouldSend = [int]$counts['WouldSend']
            Accepted = [int]$counts['Accepted']
            AlreadyNotified = [int]$counts['AlreadyNotified']
            Failures = $failures
            LogPath = $logPath
            StatePath = $statePath
            Results = $results.ToArray()
        }
        Write-ADReminderLog -Path $logPath -RunId $runId -Event 'RunCompleted' -Details @{
            Mode = $mode; Scanned = $summary.Scanned; WouldSend = $summary.WouldSend
            Accepted = $summary.Accepted; AlreadyNotified = $summary.AlreadyNotified; Failures = $failures
        }
        return $summary
    }
    catch {
        $failure = $_
        try {
            Write-ADReminderLog -Path $logPath -RunId $runId -Event 'RunFailed' -Level Error -Details @{
                Error = $failure.Exception.Message
            }
        }
        catch {
            Write-Warning ('Could not write the failure log: {0}' -f $_.Exception.Message)
        }
        throw $failure
    }
    finally {
        if ($graphConnected) {
            try {
                Disconnect-MgGraph -ErrorAction Stop | Out-Null
            }
            catch {
                Write-Warning ('Graph disconnect failed: {0}' -f $_.Exception.Message)
            }
        }
        if ($null -ne $lock) {
            $lock.Dispose()
        }
    }
}

if ($MyInvocation.InvocationName -ne '.') {
    try {
        $report = Invoke-ADPasswordExpiryReminder @PSBoundParameters
        $report
        if ($report.Failures -gt 0) {
            exit 1
        }
    }
    catch {
        Write-Error -ErrorRecord $_ -ErrorAction Continue
        exit 1
    }
}
