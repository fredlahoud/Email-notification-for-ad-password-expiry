#requires -Version 5.1
<#
.SYNOPSIS
Runs offline reminder tests using built-in PowerShell, without AD or Graph.
.PARAMETER ScriptPath
Script to test. Defaults to the unchanged original script.
.EXAMPLE
.\Send-ADPasswordExpiryReminder.Tests.ps1
.EXAMPLE
.\Send-ADPasswordExpiryReminder.Tests.ps1 -ScriptPath .\Send-ADPasswordExpiryReminder.Refactored.ps1
#>
[CmdletBinding()]
param(
    [ValidateNotNullOrEmpty()]
    [string]$ScriptPath = (Join-Path $PSScriptRoot 'Send-ADPasswordExpiryReminder.ps1')
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
. $ScriptPath
$script:SupportsRefactorSafety = (Get-Command Invoke-ADPasswordExpiryReminder).Parameters.ContainsKey('WhatIf')

$script:Passed = 0
$script:Failed = 0
$script:FixedNow = [DateTimeOffset]::Parse('2026-12-01T00:00:00+00:00')
$script:TestRoot = [IO.Path]::GetFullPath((Join-Path ([IO.Path]::GetTempPath()) (
    'ADPasswordExpiryReminder.Tests.{0}' -f [guid]::NewGuid().ToString('N'))))
[IO.Directory]::CreateDirectory($script:TestRoot) | Out-Null

function Assert-Equal {
    param($Expected, $Actual, [string]$Because)
    if ($Expected -ne $Actual) {
        throw "Expected [$Expected], got [$Actual]. $Because"
    }
}

function Assert-Throws {
    param([scriptblock]$Action, [string]$Pattern = '.')
    try {
        & $Action | Out-Null
    }
    catch {
        if ($_.Exception.Message -notmatch $Pattern) {
            throw "Unexpected exception: $($_.Exception.Message)"
        }
        return
    }
    throw 'Expected an exception, but none was raised.'
}

function Invoke-TestCase {
    param([string]$Name, [scriptblock]$Body)
    try {
        & $Body
        $script:Passed++
        Write-Host "PASS $Name"
    }
    catch {
        $script:Failed++
        Write-Error -Message ("FAIL {0}: {1}" -f $Name, $_.Exception.Message) -ErrorAction Continue
    }
}

function New-TestUser {
    param([DateTimeOffset]$Now = [DateTimeOffset]::UtcNow, [double]$Days = 13.5)
    [pscustomobject]@{
        ObjectGUID = [guid]'11111111-1111-1111-1111-111111111111'
        DisplayName = 'Pilot User'
        mail = 'pilot@example.test'
        UserPrincipalName = 'not-a-mailbox@example.test'
        Enabled = $true
        PasswordNeverExpires = $false
        pwdLastSet = $Now.UtcDateTime.AddDays(-2).ToFileTimeUtc()
        'msDS-UserPasswordExpiryTimeComputed' = $Now.UtcDateTime.AddDays($Days).ToFileTimeUtc()
    }
}

function Reset-TestDependencies {
    $script:DirectoryUsers = @(New-TestUser)
    $script:DirectoryCalls = 0
    $script:ConnectCalls = 0
    $script:DisconnectCalls = 0
    $script:SendCalls = 0
    $script:FailSending = $false
    $script:FailConnecting = $false
    $script:FailDisconnecting = $false
    $script:SendFailureMessage = 'Simulated send failure.'
    $script:ConnectFailureMessage = 'Simulated authentication failure.'
    $script:BlockStateWrite = $false
    $script:Messages = [Collections.Generic.List[object]]::new()
}

function New-TestDirectory {
    $path = Join-Path $script:TestRoot ([guid]::NewGuid().ToString('N'))
    [IO.Directory]::CreateDirectory($path) | Out-Null
    $script:ActiveDataDirectory = $path
    return $path
}

function Get-TestSettings {
    param([string]$Directory)
    return @{
        DomainController = 'dc01.example.test'
        PilotGroup = 'PasswordExpiry-Pilot'
        DataDirectory = $Directory
        Send = $true
        TenantId = '00000000-0000-0000-0000-000000000001'
        ClientId = '00000000-0000-0000-0000-000000000002'
        CertificateThumbprint = ('A' * 40)
        SenderMailbox = 'password-reminders@example.test'
        PasswordChangeInstructions = 'Use the approved AD password-change process.'
        SupportContact = 'Service desk'
        DisplayTimeZoneId = 'UTC'
    }
}

function Get-ADReminderUsers {
    [CmdletBinding()]
    param([string]$DomainController, [string]$PilotGroup)
    $script:DirectoryCalls++
    return $script:DirectoryUsers
}

function Connect-ADReminderGraph {
    [CmdletBinding()]
    param([string]$TenantId, [string]$ClientId, [string]$CertificateThumbprint)
    $script:ConnectCalls++
    if ($script:FailConnecting) {
        throw $script:ConnectFailureMessage
    }
}

function Set-MgRequestContext {
    [CmdletBinding()]
    param([int]$MaxRetry, [int]$RetriesTimeLimit, [int]$ClientTimeout)
}

function Disconnect-MgGraph {
    [CmdletBinding()]
    param()
    $script:DisconnectCalls++
    if ($script:FailDisconnecting) {
        throw 'Simulated disconnect failure.'
    }
}

function Send-MgUserMail {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param([string]$UserId, [hashtable]$BodyParameter)
    $script:SendCalls++
    if ($script:FailSending) {
        throw $script:SendFailureMessage
    }
    $script:Messages.Add([pscustomobject]@{ Sender = $UserId; Payload = $BodyParameter })
    if ($script:BlockStateWrite) {
        [IO.Directory]::CreateDirectory((Join-Path $script:ActiveDataDirectory 'reminders.json')) | Out-Null
    }
}

try {
    Invoke-TestCase 'computed expiry controls reminder windows, not a hard-coded password age' {
        $user = New-TestUser -Now $script:FixedNow -Days 6.5
        $result = Get-ADReminderCandidate -User $user -NowUtc $script:FixedNow
        Assert-Equal 'Due' $result.Status
        Assert-Equal 7 $result.DaysRemaining
    }

    Invoke-TestCase '14, 7 and 1-day boundaries include expiry later today but exclude expired passwords' {
        $cases = @(
            @{ Days = 14.001; Status = 'NotDue'; Remaining = 15 },
            @{ Days = 14; Status = 'Due'; Remaining = 14 },
            @{ Days = 13.999; Status = 'Due'; Remaining = 14 },
            @{ Days = 7; Status = 'Due'; Remaining = 7 },
            @{ Days = 6; Status = 'NotDue'; Remaining = 6 },
            @{ Days = 1; Status = 'Due'; Remaining = 1 },
            @{ Days = 0.1; Status = 'Due'; Remaining = 1 },
            @{ Days = 0; Status = 'Expired'; Remaining = $null },
            @{ Days = -0.1; Status = 'Expired'; Remaining = $null }
        )
        foreach ($case in $cases) {
            $user = New-TestUser -Now $script:FixedNow -Days $case.Days
            $result = Get-ADReminderCandidate -User $user -NowUtc $script:FixedNow
            Assert-Equal $case.Status $result.Status "Expiry in $($case.Days) days."
            Assert-Equal $case.Remaining $result.DaysRemaining
        }
    }

    Invoke-TestCase 'disabled, non-expiring and change-at-next-logon accounts are excluded' {
        $user = New-TestUser -Now $script:FixedNow
        $user.Enabled = $false
        Assert-Equal 'Disabled' (Get-ADReminderCandidate -User $user -NowUtc $script:FixedNow).Status
        $user.Enabled = $true
        $user.PasswordNeverExpires = $true
        Assert-Equal 'NeverExpires' (Get-ADReminderCandidate -User $user -NowUtc $script:FixedNow).Status
        $user.PasswordNeverExpires = $false
        $user.'msDS-UserPasswordExpiryTimeComputed' = [long]::MaxValue
        Assert-Equal 'NeverExpires' (Get-ADReminderCandidate -User $user -NowUtc $script:FixedNow).Status
        $user.pwdLastSet = 0L
        $user.'msDS-UserPasswordExpiryTimeComputed' = 0L
        Assert-Equal 'PasswordChangeRequired' (Get-ADReminderCandidate -User $user -NowUtc $script:FixedNow).Status
    }

    Invoke-TestCase 'missing and out-of-range AD expiry values are errors, not guessed dates' {
        foreach ($invalid in @($null, 'invalid', 0L, -1L, ([long]::MaxValue - 1))) {
            $user = New-TestUser -Now $script:FixedNow
            $user.'msDS-UserPasswordExpiryTimeComputed' = $invalid
            Assert-Equal 'InvalidExpiry' (Get-ADReminderCandidate -User $user -NowUtc $script:FixedNow).Status
        }
    }

    Invoke-TestCase 'missing or malformed email never falls back to UPN or a display-name address' {
        foreach ($invalid in @('', 'not-an-address', 'Person <pilot@example.test>', "pilot@example.test`r`nBcc: other@example.test")) {
            $user = New-TestUser -Now $script:FixedNow
            $user.mail = $invalid
            $result = Get-ADReminderCandidate -User $user -NowUtc $script:FixedNow
            Assert-Equal $true ($result.Status -in @('MissingEmail', 'InvalidEmail'))
        }
    }

    Invoke-TestCase 'preview queries AD but never authenticates, sends or writes notification state' {
        Reset-TestDependencies
        $directory = New-TestDirectory
        $report = Invoke-ADPasswordExpiryReminder -DomainController 'dc01.example.test' `
            -PilotGroup 'PasswordExpiry-Pilot' -DataDirectory $directory
        Assert-Equal 1 $report.WouldSend
        Assert-Equal 0 $report.Failures
        Assert-Equal 1 $script:DirectoryCalls
        Assert-Equal 0 $script:ConnectCalls
        Assert-Equal 0 $script:SendCalls
        Assert-Equal $false (Test-Path -LiteralPath $report.StatePath)
        $events = @(Get-Content -LiteralPath $report.LogPath | ForEach-Object { $_ | ConvertFrom-Json })
        Assert-Equal 'RunCompleted' $events[-1].Event
    }

    Invoke-TestCase 'accepted email has the intended sender, recipient and approved instructions' {
        Reset-TestDependencies
        $settings = Get-TestSettings -Directory (New-TestDirectory)
        $report = Invoke-ADPasswordExpiryReminder @settings
        Assert-Equal 1 $report.Accepted
        Assert-Equal 1 $script:ConnectCalls
        Assert-Equal 1 $script:DisconnectCalls
        $message = $script:Messages[0]
        Assert-Equal $settings.SenderMailbox $message.Sender
        Assert-Equal 'pilot@example.test' $message.Payload.message.toRecipients[0].emailAddress.address
        Assert-Equal $true $message.Payload.message.body.content.Contains($settings.PasswordChangeInstructions)
        Assert-Equal $true $message.Payload.message.body.content.Contains('(UTC)')
        Assert-Equal $true $message.Payload.saveToSentItems
        Assert-Equal 1 (Read-ADReminderState -Path $report.StatePath).Count
    }

    Invoke-TestCase 'reruns suppress duplicates and a changed password expiry starts a new cycle' {
        Reset-TestDependencies
        $settings = Get-TestSettings -Directory (New-TestDirectory)
        $first = Invoke-ADPasswordExpiryReminder @settings
        $second = Invoke-ADPasswordExpiryReminder @settings
        Assert-Equal 1 $first.Accepted
        Assert-Equal 1 $second.AlreadyNotified
        Assert-Equal 1 $script:SendCalls
        $script:DirectoryUsers[0].pwdLastSet = [DateTime]::UtcNow.ToFileTimeUtc()
        $script:DirectoryUsers[0].'msDS-UserPasswordExpiryTimeComputed' = [DateTime]::UtcNow.AddDays(13.6).ToFileTimeUtc()
        $third = Invoke-ADPasswordExpiryReminder @settings
        Assert-Equal 1 $third.Accepted
        Assert-Equal 2 $script:SendCalls
        Assert-Equal 2 (Read-ADReminderState -Path $third.StatePath).Count
    }

    Invoke-TestCase 'a later reminder threshold sends once for the same unchanged expiry' {
        Reset-TestDependencies
        $script:DirectoryUsers = @(New-TestUser -Days 6.5)
        $settings = Get-TestSettings -Directory (New-TestDirectory)
        $user = $script:DirectoryUsers[0]
        $user.pwdLastSet = [DateTime]::UtcNow.AddDays(-113.5).ToFileTimeUtc()
        $priorKey = '{0}|{1}|14' -f $user.ObjectGUID, $user.'msDS-UserPasswordExpiryTimeComputed'
        $priorState = @{}
        $priorState[$priorKey] = [DateTimeOffset]::UtcNow.AddDays(-7).ToString('o')
        Save-ADReminderState -Path (Join-Path $settings.DataDirectory 'reminders.json') -State $priorState
        $first = Invoke-ADPasswordExpiryReminder @settings
        $second = Invoke-ADPasswordExpiryReminder @settings
        Assert-Equal 1 $first.Accepted
        Assert-Equal 7 $first.Results[0].DaysRemaining
        Assert-Equal 1 $second.AlreadyNotified
        Assert-Equal 1 $script:SendCalls
        Assert-Equal 2 (Read-ADReminderState -Path $second.StatePath).Count
    }

    Invoke-TestCase 'send failures are reported and do not advance notification state' {
        Reset-TestDependencies
        $script:FailSending = $true
        $settings = Get-TestSettings -Directory (New-TestDirectory)
        $expectedErrors = @()
        $report = Invoke-ADPasswordExpiryReminder @settings -ErrorVariable expectedErrors 2>$null
        Assert-Equal 1 $report.Failures
        Assert-Equal 'Failed' $report.Results[0].Status
        Assert-Equal $false (Test-Path -LiteralPath $report.StatePath)
        Assert-Equal $true ($expectedErrors.Count -gt 0)
        Assert-Equal 1 $script:DisconnectCalls
    }

    Invoke-TestCase 'missing email is surfaced in the report, error stream and log without sending' {
        Reset-TestDependencies
        $script:DirectoryUsers[0].mail = ''
        $settings = Get-TestSettings -Directory (New-TestDirectory)
        $expectedErrors = @()
        $report = Invoke-ADPasswordExpiryReminder @settings -ErrorVariable expectedErrors 2>$null
        Assert-Equal 1 $report.Failures
        Assert-Equal 'MissingEmail' $report.Results[0].Status
        Assert-Equal 0 $script:SendCalls
        Assert-Equal 0 $script:ConnectCalls
        Assert-Equal $true ($expectedErrors.Count -gt 0)
        $events = @(Get-Content -LiteralPath $report.LogPath | ForEach-Object { $_ | ConvertFrom-Json })
        Assert-Equal 1 @($events | Where-Object { $_.Event -eq 'AccountProcessed' -and $_.Level -eq 'Error' }).Count
    }

    Invoke-TestCase 'corrupt state fails closed before AD lookup or mail authentication' {
        Reset-TestDependencies
        $directory = New-TestDirectory
        [IO.File]::WriteAllText((Join-Path $directory 'reminders.json'), '{"Version":1,"Notifications":{"invalid":"invalid"}}')
        $settings = Get-TestSettings -Directory $directory
        Assert-Throws { Invoke-ADPasswordExpiryReminder @settings } 'invalid entry'
        Assert-Equal 0 $script:DirectoryCalls
        Assert-Equal 0 $script:ConnectCalls
        Assert-Equal 0 $script:SendCalls
    }

    Invoke-TestCase 'state-write failure after acceptance stops before another email is attempted' {
        Reset-TestDependencies
        $secondUser = New-TestUser
        $secondUser.ObjectGUID = [guid]'22222222-2222-2222-2222-222222222222'
        $secondUser.mail = 'second@example.test'
        $script:DirectoryUsers += $secondUser
        $script:BlockStateWrite = $true
        $settings = Get-TestSettings -Directory (New-TestDirectory)
        Assert-Throws { Invoke-ADPasswordExpiryReminder @settings } 'Graph accepted mail.*state could not be saved'
        Assert-Equal 1 $script:SendCalls
        Assert-Equal 1 $script:DisconnectCalls
    }

    Invoke-TestCase 'a concurrent run cannot acquire the existing exclusive run lock' {
        Reset-TestDependencies
        $directory = New-TestDirectory
        $heldLock = [IO.File]::Open((Join-Path $directory 'reminders.lock'),
            [IO.FileMode]::OpenOrCreate, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
        try {
            $settings = Get-TestSettings -Directory $directory
            Assert-Throws { Invoke-ADPasswordExpiryReminder @settings }
            Assert-Equal 0 $script:DirectoryCalls
            Assert-Equal 0 $script:SendCalls
        }
        finally {
            $heldLock.Dispose()
        }
    }

    Invoke-TestCase 'authentication errors and empty scopes fail explicitly without sending' {
        Reset-TestDependencies
        $script:FailConnecting = $true
        $settings = Get-TestSettings -Directory (New-TestDirectory)
        Assert-Throws { Invoke-ADPasswordExpiryReminder @settings } 'authentication failure'
        Assert-Equal 0 $script:SendCalls
        Reset-TestDependencies
        $script:DirectoryUsers = @()
        $settings = Get-TestSettings -Directory (New-TestDirectory)
        Assert-Throws { Invoke-ADPasswordExpiryReminder @settings } 'No direct user members'
        Assert-Equal 0 $script:ConnectCalls
    }

    Invoke-TestCase 'no due reminders means no Graph authentication even with send enabled' {
        Reset-TestDependencies
        $script:DirectoryUsers = @(New-TestUser -Days 30)
        $settings = Get-TestSettings -Directory (New-TestDirectory)
        $report = Invoke-ADPasswordExpiryReminder @settings
        Assert-Equal 'NotDue' $report.Results[0].Status
        Assert-Equal 0 $script:ConnectCalls
        Assert-Equal 0 $script:SendCalls
    }

    Invoke-TestCase 'send configuration is validated before any directory access' {
        Reset-TestDependencies
        $directory = New-TestDirectory
        Assert-Throws {
            Invoke-ADPasswordExpiryReminder -DomainController 'dc01.example.test' `
                -PilotGroup 'PasswordExpiry-Pilot' -DataDirectory $directory -Send
        } '\-Send requires'
        Assert-Equal 0 $script:DirectoryCalls
        Assert-Equal 0 $script:SendCalls
    }

    if ($script:SupportsRefactorSafety) {
        Invoke-TestCase 'WhatIf prevents authentication, email and state changes while retaining audit logs' {
            Reset-TestDependencies
            $settings = Get-TestSettings -Directory (New-TestDirectory)
            $report = Invoke-ADPasswordExpiryReminder @settings -WhatIf
            Assert-Equal 'Send' $report.Mode
            Assert-Equal 1 $report.WouldSend
            Assert-Equal 0 $report.Accepted
            Assert-Equal 0 $script:ConnectCalls
            Assert-Equal 0 $script:SendCalls
            Assert-Equal $false (Test-Path -LiteralPath $report.StatePath)
            Assert-Equal $true (Test-Path -LiteralPath $report.LogPath)
        }

        Invoke-TestCase 'Confirm false sends once and persists state without an extra SDK prompt' {
            Reset-TestDependencies
            $settings = Get-TestSettings -Directory (New-TestDirectory)
            $report = Invoke-ADPasswordExpiryReminder @settings -Confirm:$false
            Assert-Equal 1 $report.Accepted
            Assert-Equal 1 $script:SendCalls
            Assert-Equal 1 (Read-ADReminderState -Path $report.StatePath).Count
        }

        Invoke-TestCase 'run and account report property shapes remain compatible' {
            Reset-TestDependencies
            $directory = New-TestDirectory
            $report = Invoke-ADPasswordExpiryReminder -DomainController 'dc01.example.test' `
                -PilotGroup 'PasswordExpiry-Pilot' -DataDirectory $directory
            Assert-Equal 'RunId,Mode,Scanned,WouldSend,Accepted,AlreadyNotified,Failures,LogPath,StatePath,Results' (
                $report.PSObject.Properties.Name -join ',')
            Assert-Equal 'UserId,DisplayName,Email,ExpiryUtc,ExpiryFileTime,DaysRemaining,Status,Error' (
                $report.Results[0].PSObject.Properties.Name -join ',')
        }

        Invoke-TestCase 'credential-shaped send errors are redacted in reports, error stream and logs' {
            Reset-TestDependencies
            $script:FailSending = $true
            $script:SendFailureMessage = 'Failure: {"access_token":"synthetic-access-value"} client_secret=synthetic-secret-value Authorization: Bearer synthetic-bearer-value'
            $settings = Get-TestSettings -Directory (New-TestDirectory)
            $output = @(Invoke-ADPasswordExpiryReminder @settings 2>&1)
            $emittedErrors = @($output | Where-Object { $_ -is [Management.Automation.ErrorRecord] })
            $report = @($output | Where-Object { $_ -isnot [Management.Automation.ErrorRecord] })[0]
            Assert-Equal 1 $report.Failures
            Assert-Equal $true ($emittedErrors.Count -gt 0)
            $diagnostics = $report.Results[0].Error + ($emittedErrors | Out-String) + (
                Get-Content -LiteralPath $report.LogPath -Raw -Encoding UTF8)
            foreach ($secret in @('synthetic-access-value', 'synthetic-secret-value', 'synthetic-bearer-value')) {
                Assert-Equal $false $diagnostics.Contains($secret) 'A diagnostic exposed synthetic credential text.'
            }
            Assert-Equal $true $diagnostics.Contains('[REDACTED]')
            Assert-Equal $false (Test-Path -LiteralPath $report.StatePath)
        }

        Invoke-TestCase 'fatal authentication errors are redacted before propagation and logging' {
            Reset-TestDependencies
            $script:FailConnecting = $true
            $script:ConnectFailureMessage = 'Authentication failed: client_secret=synthetic-fatal-secret'
            $settings = Get-TestSettings -Directory (New-TestDirectory)
            $caughtError = $null
            try {
                Invoke-ADPasswordExpiryReminder @settings | Out-Null
            }
            catch {
                $caughtError = $_
            }
            Assert-Equal $true ($null -ne $caughtError)
            Assert-Equal $false ($caughtError | Out-String).Contains('synthetic-fatal-secret')
            Assert-Equal $true $caughtError.Exception.Message.Contains('[REDACTED]')
            $logPath = @(Get-ChildItem -LiteralPath $settings.DataDirectory -Filter '*.jsonl')[0].FullName
            Assert-Equal $false (Get-Content -LiteralPath $logPath -Raw -Encoding UTF8).Contains('synthetic-fatal-secret')
            Assert-Equal 0 $script:SendCalls
        }

        Invoke-TestCase 'fatal service ErrorDetails are redacted even when the base exception has no secret' {
            Reset-TestDependencies
            $script:FailConnecting = $true
            $serviceError = [Management.Automation.ErrorRecord]::new(
                [InvalidOperationException]::new('Authentication failed.'),
                'SyntheticAuthenticationError', [Management.Automation.ErrorCategory]::AuthenticationError, $null)
            $serviceError.ErrorDetails = [Management.Automation.ErrorDetails]::new(
                '{"client_secret":"synthetic-service-detail"}')
            $script:ConnectFailureMessage = $serviceError
            $settings = Get-TestSettings -Directory (New-TestDirectory)
            $caughtError = $null
            try {
                Invoke-ADPasswordExpiryReminder @settings | Out-Null
            }
            catch {
                $caughtError = $_
            }
            Assert-Equal $true ($null -ne $caughtError)
            Assert-Equal $false ($caughtError | Out-String).Contains('synthetic-service-detail')
            Assert-Equal $true $caughtError.ErrorDetails.Message.Contains('[REDACTED]')
            Assert-Equal 0 $script:SendCalls
        }

        Invoke-TestCase 'logging retains the Event alias and canonical levels without mutating caller details' {
            Reset-TestDependencies
            $directory = New-TestDirectory
            $path = Join-Path $directory 'alias-test.jsonl'
            $details = @{ Error = 'access_token=synthetic-logger-token' }
            Write-ADReminderLog -Path $path -RunId 'test-run' -Event 'AliasCompatibility' -Level INFO -Details $details
            $entry = Get-Content -LiteralPath $path -Raw -Encoding UTF8 | ConvertFrom-Json
            Assert-Equal 'Information' $entry.Level
            Assert-Equal 'AliasCompatibility' $entry.Event
            Assert-Equal $false $entry.Details.Error.Contains('synthetic-logger-token')
            Assert-Equal 'access_token=synthetic-logger-token' $details.Error
        }

        Invoke-TestCase 'missing dependencies fail explicitly without installing or authenticating' {
            Reset-TestDependencies
            Assert-Throws {
                Import-ADReminderDependency -Name 'ADReminderMissingModuleForOfflineTests' -CommandName 'Get-ADReminderMissingCommand'
            } 'nothing was installed automatically'
            Assert-Equal 0 $script:ConnectCalls
            Assert-Equal 0 $script:SendCalls
        }

        Invoke-TestCase 'the run lock is released even when disconnect warnings become terminating errors' {
            Reset-TestDependencies
            $script:FailDisconnecting = $true
            $settings = Get-TestSettings -Directory (New-TestDirectory)
            Assert-Throws {
                Invoke-ADPasswordExpiryReminder @settings -WarningAction Stop
            } 'Graph disconnect failed'
            $releasedLock = [IO.File]::Open((Join-Path $settings.DataDirectory 'reminders.lock'),
                [IO.FileMode]::Open, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
            $releasedLock.Dispose()
            Assert-Equal 1 $script:DisconnectCalls
            Assert-Equal 1 $script:SendCalls
        }
    }
}
finally {
    Remove-Item -LiteralPath $script:TestRoot -Recurse -Force
}

Write-Host ('Tests: {0} passed, {1} failed.' -f $script:Passed, $script:Failed)
if ($script:Failed -gt 0) {
    throw "$($script:Failed) reminder tests failed."
}
