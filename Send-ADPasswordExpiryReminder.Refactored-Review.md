# Password-expiry script refactor review

## Deliverables and preservation

- [Refactored script](./Send-ADPasswordExpiryReminder.Refactored.ps1).
- [Original script](./Send-ADPasswordExpiryReminder.ps1), preserved without changes.
- [Shared offline tests](./Send-ADPasswordExpiryReminder.Tests.ps1), extended to accept
  `-ScriptPath`; the default still tests the original.

The original script's SHA256 was verified unchanged:
`55F42D49C52DD8D4C8AA307008631668ED30402D3CFCEDBF6C3B41687A6EB428`.

The refactor retains:

- AD-authoritative expiry and the **14/7/1-day** defaults.
- Direct group membership, existing exclusions and email content.
- Preview-by-default behavior and explicit `-Send` opt-in.
- Report properties, account statuses, exit behavior and state version/key format.
- Existing helper names and canonical JSON log levels:
  `Information`, `Warning` and `Error`.

No AD, tenant, password-policy or Task Scheduler settings were changed.

## Improvements

- Complete comment-based help for all 13 parameters, examples, inputs, outputs,
  official reference links, author metadata, version and the requested disclaimer.
- Clearly separated validation, configuration, helper, execution, error-handling,
  cleanup and result sections.
- Advanced functions, meaningful variable names, parameter validation and verbose
  diagnostics without additional success-stream objects.
- Explicit dependency loading and required-command checks on the relevant path.
  Graph dependencies remain unnecessary for preview or simulated sending.
  Nothing is automatically installed.
- Optional `-WhatIf` and `-Confirm` approval before Graph connection or submission.
  The orchestrator owns approval to avoid an extra SDK confirmation prompt.
- Redaction of common credential-shaped exception text in returned reports, file
  logs and normally emitted errors, including service `ErrorDetails`.
- Lock release in a nested `finally`, even if a disconnect warning becomes
  terminating under the caller's warning preference.
- Logging parameter `EventName` avoids assigning PowerShell's automatic `$Event`;
  the old `-Event` spelling remains an alias. INFO is also accepted as a level
  and is recorded as Information to preserve the log schema.
- Explicit UTF-8 state reading, matching the existing UTF-8 state writer.

## Intentional differences and compatibility concerns

These are opt-in behavior or invalid-input/diagnostic changes, not notification
policy changes:

1. With `-Send -WhatIf`, or when confirmation is declined, due accounts remain
   `WouldSend`. No Graph connection, email or notification-state update occurs.
   Existing local audit-log and lock-file writes still occur.
2. Blank/whitespace domain-controller or group values fail earlier. Missing or
   incompatible modules now give a clearer prerequisite error. Automation that
   parses exact error text should be reviewed.
3. Credential-shaped diagnostic values become `[REDACTED]`. When a fatal error
   requires redaction, its replacement error ID is `ADReminder.RedactedError`;
   code depending on the original secret-bearing exception type/ID must adapt.
4. The helper noun `Get-ADReminderUsers` deliberately remains plural to avoid a
   breaking rename. Narrow analyzer suppressions document this exception and
   the false positives on `PasswordChangeInstructions`, which is public guidance,
   not a credential.
5. PowerShell's internal caught-error collections, including `$Error` and
   `-ErrorVariable`, can retain original service error objects. Redaction is
   defense in depth, not a general-purpose data-loss-prevention guarantee.
6. The script still does not restore an existing Graph connection. Run it in a
   dedicated process. Existing state may be reused with the same scope/settings;
   never run both versions concurrently against different state directories.
7. AD `mail` syntax is checked, but active Exchange Online mailbox eligibility
   still requires separate validation. Delivery is not proven by Graph acceptance.
8. Exactly-once email delivery is not guaranteed after an ambiguous timeout or
   post-send state failure. Check logs, Sent Items and message trace before retrying.
9. Selecting the new filename in a task is an explicit deployment step. Review
   signing requirements and re-sign the reviewed copy if required; do not bypass
   enterprise execution policy.

## Prerequisites and least-privilege permissions

| Area | Requirement |
| --- | --- |
| Host | Domain-joined Windows management server with AD connectivity and PowerShell 5.1 or later; the host need not be a domain controller. |
| AD dependency | RSAT `ActiveDirectory` module providing `Get-ADGroup` and `Get-ADUser`. |
| AD access | Read access to the approved group and required user attributes. No domain-administrator or AD-write permissions are needed. |
| Scope | Approved direct-member group containing the intended hybrid users with validated mailboxes. |
| Data | Existing protected local directory; execution identity needs Modify access. Restrict other access to approved administrators and define retention/backups. |
| Mail dependencies | `Microsoft.Graph.Authentication` and `Microsoft.Graph.Users.Actions`, outbound Graph connectivity and certificate-based app authentication. |
| Certificate | Execution identity must have access to the application certificate's private key. Do not store certificates, tokens or passwords in source control. |
| Mail authorization | Exchange Online Application RBAC `Application Mail.Send`, scoped to the dedicated sender mailbox. Do not add overlapping tenant-wide Entra `Mail.Send` consent. |
| Scheduled execution | Approved service identity/gMSA, required batch-logon access and certificate access in its execution context. |

The current local environment has Graph modules and PSScriptAnalyzer, but the
ActiveDirectory module was not available. No live AD or mail validation was attempted.

## Usage examples

Run these from the directory containing the reviewed script. Replace all example
values and prepare the protected data directory separately.

### Preview

```powershell
$common = @{
    DomainController = 'dc01.example.test'
    PilotGroup = 'PasswordExpiry-Pilot'
    DataDirectory = 'C:\ProgramData\ADPasswordReminders'
    DisplayTimeZoneId = 'UTC'
}

$report = .\Send-ADPasswordExpiryReminder.Refactored.ps1 @common
$report.Results | Format-Table DisplayName, Email, DaysRemaining, Status
```

### Simulate sending, then approve an interactive pilot

Even simulated sending requires valid mail-configuration values, but does not
authenticate to Graph:

```powershell
$mail = @{
    TenantId = '<tenant-guid>'
    ClientId = '<application-guid>'
    CertificateThumbprint = '<40-character-hex-thumbprint>'
    SenderMailbox = 'password-reminders@example.test'
    PasswordChangeInstructions = '<approved AD password-change instructions>'
    SupportContact = '<approved support contact>'
}

.\Send-ADPasswordExpiryReminder.Refactored.ps1 @common @mail -Send -WhatIf
.\Send-ADPasswordExpiryReminder.Refactored.ps1 @common @mail -Send -Confirm
```

For approved unattended execution only, replace `-Confirm` with `-Confirm:$false`.
Do not enable unattended sending until the pilot and operational ownership are approved.

### Help and offline tests

```powershell
Get-Help .\Send-ADPasswordExpiryReminder.Refactored.ps1 -Full
.\Send-ADPasswordExpiryReminder.Tests.ps1
.\Send-ADPasswordExpiryReminder.Tests.ps1 -ScriptPath .\Send-ADPasswordExpiryReminder.Refactored.ps1
```

## Validation actually performed

- Original regression suite: **17 passed, 0 failed**.
- Refactored regression/safety suite on PowerShell 7: **26 passed, 0 failed**.
  AD and Graph calls were replaced with test doubles; no live email was sent.
- PSScriptAnalyzer 1.25.0: **0 unsuppressed findings**.
  Four targeted suppressions cover the retained plural helper and the three
  non-credential instructional parameters.
- PSScriptAnalyzer's PowerShell 5.1 syntax compatibility rule: **0 findings**.
- Native Windows PowerShell 5.1 parser: refactored script and tests parsed successfully.
- Real PowerShell 7 command-line invocation: incomplete `-Send` configuration
  rejected before AD/Graph access with exit code **1**.
- All 13 parameters have discoverable comment-based help.
- Original script hash unchanged.

Windows PowerShell 5.1 received syntax validation only; its runtime tests were
not executed because its local execution policy is Restricted. No policy was changed.
Live AD access, app authorization, delivery and scheduled execution remain unverified.

## Recommended customer testing

1. Run the offline suite under the exact intended runtime with approved script trust.
2. Compare preview results against known AD expiry values and effective policy,
   including fine-grained exceptions and expiry later today.
3. Validate recipient mailboxes, reminder cadence, timezone, instructions and
   successful on-premises password change/writeback for off-network users.
4. Use `-Send -WhatIf` and check `WouldSend`, audit logs and unchanged state before
   enabling an approved small pilot.
5. Confirm actual receipt and message trace. Rerun to verify duplicate suppression,
   then validate a later reminder window and a changed password.
6. Exercise missing-mailbox, AD/connectivity, authorization, send, logging and
   state-write failures in an approved test scope. Confirm nonzero exit codes,
   lock release, alerts and the recovery process.
7. Validate the task under its actual service identity, certificate store/access,
   schedule and execution policy before phased expansion.

## Disclaimer

This script is provided as sample code for reference and educational purposes only. It is provided as-is, without warranties or guarantees of any kind. The script is not an officially supported Microsoft product or solution. Users are responsible for reviewing, testing, validating, and approving the script before using it in their environments. Use of this script is at the user's own risk.
