# Security Questions Registration and AD Password Expiration Reporting

**Script:** `SecurityQuestionsRegistration-GroupAuto.ps1`  
**Documentation version:** 2.6.2.4 | **Edition:** Community   
**Audience:** IAM engineers, reporting operators and authorized registration outreach stakeholders  
**Classification:** Shareable technical documentation; generated reports contain sensitive identity and account-security information.

## 1. Overview

The script automates reporting of Microsoft Entra Security Questions registration for a target security group, with optional on-premises Active Directory password-expiration enrichment. Specify a target group by display name or ObjectId; no group is preconfigured. An explicit output directory is required. It replaces manual group membership downloads, identifies potential password recovery readiness gaps, prioritizes outreach, and tracks changes between successful reporting runs.

Security Questions are an SSPR method, not a strong MFA method. This report measures **reported Security Questions registration**, not general MFA compliance or independently verified SSPR readiness. It does not register methods, reset passwords, modify group membership, change AD accounts or alter Entra Connect configuration.

### Key capabilities

- Retrieve direct user members of a configurable Entra group, including account status and EmployeeId (directory attribute; not necessarily a shared organizational identifier).
- Retrieve the tenant-wide authentication registration report and match records by Entra ObjectId.
- Check the entire `methodsRegistered` collection for `securityQuestion`.
- Optionally retrieve effective AD password expiration through paginated LDAPS searches and SID matching.
- Produce individual, store-level, urgent outreach, diagnostic and stakeholder progress reports.
- Track registration transitions, membership and account changes, password changes and historical registration rates.
- Regenerate operational reports without advancing the daily baseline using `-RefreshOnly`.

### EmployeeId grouping portability

The existing `SecurityQuestionsByStore.csv` and `Delta-ByStore.csv` filenames are retained for compatibility. Both group by EmployeeId, not by a discovered store or department. If your organization uses unique employee IDs, these reports will typically contain one bucket per employee; if the attribute is blank, the operational report groups missing values together. Do not interpret these reports as location-level metrics unless your directory actually uses shared location identifiers in EmployeeId. No directory attributes are changed.

## 2. Data sources and processing

| Source | Information | Matching / retrieval |
|---|---|---|
| Microsoft Graph v1.0 group membership | ObjectId, UPN, display name, mail, EmployeeId, accountEnabled, onPremisesSecurityIdentifier | Direct user members; follows `@odata.nextLink` |
| Microsoft Graph v1.0 `/reports/authenticationMethods/userRegistrationDetails` | Method types, MFA/SSPR indicators, lastUpdatedDateTime | Tenant-wide paginated report; matched by ObjectId |
| AD DS over LDAPS | objectSid, pwdLastSet, msDS-UserPasswordExpiryTimeComputed, userAccountControl | Subtree searches; independent paging per OU; deduplicated by SID |
| Local JSON snapshots | Previous user results, scope, summary and history | ObjectId-based comparison across successful runs |

The Graph `$top` parameter controls user records per page, not authentication methods per user. The script checks all reported method types using `-contains 'securityQuestion'`. It does not retrieve individual device inventories or request hidden methods; the registration endpoint has no documented hidden-method inclusion option.

Example AD search bases (replace with your own; none are configured by default):

```text
OU=Users,DC=example,DC=com
OU=BranchUsers,DC=example,DC=com
```

The script uses one authenticated LDAPS connection, separate paging cookies for each OU, and a combined SID index. The computed password expiry attribute reflects effective AD password policy rather than assuming a fixed password lifetime.

## 3. Prerequisites and access

- PowerShell 7 or later; Windows is the recommended test platform for this edition.
- `Microsoft.Graph.Authentication` module and an authenticated Graph session (the script connects if none exists).
- Delegated Graph scopes: `Group.Read.All`, `User.Read.All`, `AuditLog.Read.All`. The operator also needs an appropriate Entra role, such as Reports Reader, and access to the target group and registration report.
- For optional AD enrichment: network/VPN, domain controller FQDN, TCP 636 by default, trusted LDAPS certificate, and an AD credential with read access to the selected OUs and attributes.
- For stored credentials: `Microsoft.PowerShell.SecretManagement` and a registered vault such as `Microsoft.PowerShell.SecretStore`.
- Write access to the report directory and local temporary directory. Keep reports in approved restricted storage.

### Initial setup (if not already configured)

```powershell
Install-Module Microsoft.Graph.Authentication -Scope CurrentUser
Install-Module Microsoft.PowerShell.SecretManagement -Scope CurrentUser
Install-Module Microsoft.PowerShell.SecretStore -Scope CurrentUser
Register-SecretVault -Name LocalVault -ModuleName Microsoft.PowerShell.SecretStore -DefaultVault
Set-SecretStoreConfiguration -Authentication Password -Interaction Prompt -Confirm:$false
Set-Secret -Name 'EntraReporting-AD-LDAPS' -Vault LocalVault -Secret (Get-Credential)
```

The vault and secret names above are examples; supply your chosen names through `-AdSecretVault` and `-AdSecretName` when using stored credentials. If neither is configured, Auto mode prompts for credentials. An explicit `-AdCredential` bypasses vault retrieval. Register the vault only once. Use an approved least-privileged read-only identity; do not store privileged credentials without authorization. The vault may prompt for its own password. To rotate the AD password, repeat `Set-Secret` with the new credential. Do not print secrets or disable certificate validation.

```powershell
Connect-MgGraph -Scopes @('Group.Read.All','User.Read.All','AuditLog.Read.All')
Get-MgContext | Select-Object Account,TenantId,Scopes
```

## 4. Execution

Run from the usual working directory in PowerShell 7 (for example, VS Code). Supply `-OutputDirectory` on every run (or in your parameter splat). No output directory is preconfigured. Relative output paths are resolved from the current working directory. The script creates the specified directory if needed.

### Production and testing naming convention

Use `SecurityQuestionsRegistration-GroupAuto.ps1` as the stable production filename. Keep versioned copies (for example, `SecurityQuestionsRegistration-GroupAuto-v2.6.2.4.ps1`) for development, testing and rollback. Promote a tested revision to the production filename only after validation. The documentation version and version history identify the release described by this wiki, independently of the production filename.

When testing a versioned copy, use an isolated output directory or `-RefreshOnly` when appropriate to avoid advancing the production tracking baseline. All routine execution examples below use the production filename.

### Normal daily run (at a consistent time)

```powershell
$params = @{
    GroupName = 'Example-SSPR-Users'
    OutputDirectory = (Join-Path $HOME 'ExampleReports')
    IncludePasswordExpiration = $true
    DomainController = 'dc01.example.com'
    LdapSearchBases = @('OU=Users,DC=example,DC=com', 'OU=BranchUsers,DC=example,DC=com')
    AdCredentialMode = 'Stored'
    AdSecretName = 'EntraReporting-AD-LDAPS'
    AdSecretVault = 'LocalVault'
}
.\SecurityQuestionsRegistration-GroupAuto.ps1 @params
```

Replace the example group, output path, FQDN, OU DNs, secret name and vault with your own values. All examples are illustrative, not script defaults. Keep the same tenant, group, output directory, account filter and LDAP search scope for comparable daily results.

### Refresh operational reports only

```powershell
.\SecurityQuestionsRegistration-GroupAuto.ps1 @params -RefreshOnly
```

This creates a separate timestamped output folder and does not advance snapshots, history or delta reports. It retrieves fresh data, not an exact reconstruction of an earlier run. Use for troubleshooting or intraday corrections without shortening the next daily comparison period.

### Graph-only report or alternate group

```powershell
.\SecurityQuestionsRegistration-GroupAuto.ps1 -GroupName 'Example-SSPR-Users' -OutputDirectory (Join-Path $HOME 'ExampleReports')
$alternate = $params.Clone()
$alternate.GroupName = 'Another_Group'
$alternate.OutputDirectory = Join-Path $HOME 'ExampleAlternateReports'
$alternate.AccountStatus = 'EnabledOnly'
.\SecurityQuestionsRegistration-GroupAuto.ps1 @alternate
```

Without `-IncludePasswordExpiration`, password fields are unknown and password-based metrics are not actionable. Filtered runs do not advance tracking snapshots.

## 5. Parameter reference

| Parameter | Default | Purpose |
|---|---|---|
| GroupName | None (GroupName or GroupId required) | Target group display name |
| GroupId | None | Explicit group ObjectId, useful for ambiguous names |
| OutputDirectory | None (required) | Operator-selected report root |
| MemberPageSize | 999 | Graph member page size (1–999) |
| ReportPageSize | 1000 | Graph registration page size (1–1000) |
| AccountStatus | All | All, EnabledOnly, DisabledOnly; membership export remains unfiltered |
| SkipMembershipExport | Off | Skip membership CSV |
| IncludePasswordExpiration | Off | Enable LDAPS enrichment |
| DomainController | None | Required for LDAPS enrichment |
| LdapPort | 636 | Secure LDAP port |
| LdapPageSize | 500 | LDAP page size (100–1000) |
| LdapSearchBases | Empty; required for LDAPS | Array of subtree search bases; alias LdapSearchBase |
| AdCredential | None | Explicit PSCredential, if supplied |
| AdCredentialMode | Auto | Auto: use explicitly configured vault and secret, otherwise prompt; Stored: require both; Interactive: prompt |
| AdSecretName | None | Operator-selected stored credential name |
| AdSecretVault | None | Operator-selected registered vault name |
| RegistrationStaleThresholdHours | 36 | Informational age threshold (1–8760) |
| IncludeTestAccountsInReview | Off | Include suspected test accounts in investigation CSVs |
| RegistrationClockSkewMinutes | 5 | Future timestamp tolerance (0–60) |
| RefreshOnly | Off | Isolate refreshed reports and skip progress tracking |

## 6. Generated files

Example filenames below assume `Example-SSPR-Users` and `AccountStatus All`.

| File | Contents and intended use |
|---|---|
| `Example-SSPR-Users-Members.csv` | All direct user members; identity and account status inventory. IAM. |
| `Example-SSPR-Users-SecurityQuestionRegistration.csv` | Individual user registration, SSPR/MFA indicators, timestamps, review flags and optional password data. IAM / authorized outreach. |
| `Example-SSPR-Users-SecurityQuestionsByStore.csv` | EmployeeId grouping, enabled/disabled/unknown totals, registration rate, follow-up counts and password windows. Authorized outreach / leadership. |
| `Example-SSPR-Users-NoSecurityQuestions-PasswordExpiredOrExpiring14Days.csv` | Enabled users with a matching report but no reported questions, and expired, must-change or upcoming 14-day passwords. Urgent outreach. |
| `Example-SSPR-Users-RegistrationReview.csv` | Records flagged for missing report, timestamp problems or SSPR indicator inconsistencies. IAM investigation. |
| `Example-SSPR-Users-SSPRDiscrepancies.csv` | Focused SSPR indicator review population, excluding suspected test accounts by default. IAM investigation. |
| `Example-SSPR-Users-ConsoleSummary.txt` | Console output from Checking group members through stakeholder tracking; excludes Performance and earlier retrieval progress. Daily summary. |
| `Delta-NewSecurityQuestionsRegistrations.csv` | Existing members transitioning from reported false to true with both registration records present. Stakeholder progress. |
| `Delta-AllChanges.csv` | One row per changed user, with semicolon-separated ChangeTypes and before/after fields. IAM audit. |
| `Delta-ByStore.csv` | Previous/current membership, enabled counts, rates, percentage-point change, newly reported counts and current follow-up. EmployeeId-group progress. |
| `RegistrationHistory.csv` | One summary per qualifying run: DateTime, Enabled, Registered, Rate, NewlyReported, NoQuestionsExpired, PasswordAvailable. Leadership trend reporting. |
| `Snapshots/Current.json` | Latest qualifying snapshot, including full user rows and accumulated history. Internal state; do not edit. |
| `Snapshots/Previous.json` | Previous snapshot retained when current is replaced. Recovery/verification. |
| `Snapshots/Metadata.json` | TenantId, GroupId and AccountStatus scope validation. Internal state. |

### Folder layout

```text
EntraReports/
  Example-SSPR-Users-*.csv
  Example-SSPR-Users-ConsoleSummary.txt
  ProgressTracking/
    Example-SSPR-Users/
      <TenantId>-<GroupId>-All/
        Delta-AllChanges.csv
        Delta-NewSecurityQuestionsRegistrations.csv
        Delta-ByStore.csv
        RegistrationHistory.csv
        Snapshots/
          Current.json
          Previous.json
          Metadata.json
  RefreshOnly/
    <UTC execution timestamp>/
      Example-SSPR-Users-*.csv
      Example-SSPR-Users-ConsoleSummary.txt
```

Daily files and delta CSVs are replaced on subsequent applicable runs; archive approved dated copies if needed. History is regenerated from accumulated snapshot history. Filtered runs add a suffix to the individual, store and SSPR discrepancy reports, but not every operational filename; use a separate output directory to avoid overwriting daily reports. Temporary console transcripts are created in the OS temporary directory and cleaned up by the script.

## 7. How to interpret the data

### Registration and account status

- `AccountEnabled`: Entra account state, independent of password expiration.
- `SecurityQuestionsRegistered`: True when the method is present in the report; False when a matching record does not list it; blank when no record exists.
- `RegistrationRecordFound`: distinguishes a missing report record from a method not reported.
- `MethodsRegistered`: semicolon-separated reported method types, not individual devices.
- Reported registration rate = enabled users with reported Security Questions / all processed enabled users × 100. Disabled accounts are excluded from the denominator. Missing records are not counted as registered.
- Store follow-up = enabled users without reported questions plus enabled users without a registration record. Blank EmployeeId values are grouped separately in the operational store report.
- Test filtering checks case-insensitive `*test*` in UPN or display name. It applies to investigation CSVs only, not registration totals, urgent outreach or deltas. It is a naming heuristic, not proof an account is a test account.

### Password expiration

| Status | Meaning |
|---|---|
| Active | Computed expiry is in the future |
| Expired | Computed expiry has passed |
| Must Change Password | Computed expiry is zero |
| Never | Password-never-expires flag or maximum FileTime sentinel |
| Unknown | Missing/unavailable password data or unmatched AD account |
| Invalid | Conversion failed |

`PasswordLastSet` and `PasswordExpirationDate` are UTC strings; `DaysUntilExpiration` is rounded up to a whole day. `PasswordNeverExpires` reflects the AD flag, which is distinct from the computed status.

The 7/14/30/90-day windows are cumulative, enabled-only and exclude already expired passwords. Do not add the windows together. The overall expired-password counter and store `EnabledPasswordExpired` include must-change accounts; the combined `No Questions reported, expired password` counter and history `NoQuestionsExpired` count only status Expired. The urgent outreach CSV includes Expired, Must Change Password and Active within 14 days, and excludes missing registration records and unknown password status. Its `FollowUpCategory` distinguishes the three groups.

### Registration timestamp diagnostics

The script preserves native DateTime/DateTimeOffset values and normalizes registration timestamps to ISO 8601 UTC. Offset-free Graph timestamps are assumed UTC. `RegistrationReportLastUpdatedRaw` preserves the received representation (not necessarily the original HTTP wire text); `RegistrationReportLastUpdatedUtc` and `RegistrationReportLastUpdated` contain normalized values.

| Timestamp status | Meaning |
|---|---|
| Valid | Parsed timestamp at or before reference time |
| Clock Skew | Slightly future, within tolerance; age clamped to zero |
| Future | Beyond tolerance; flagged for review |
| Missing | Timestamp absent |
| Invalid | Parsing failed |
| No Record | No matching registration record |

Freshness is Current at or below the configured threshold, Stale above it, Unknown when age cannot be determined, or No Record. Age buckets are mutually exclusive; displayed percentages are rounded. Older timestamps alone no longer trigger review. A current timestamp does not establish registration accuracy. The reference time is captured after registration retrieval. History CSV timestamps are local machine time (`yyyy-MM-dd HH:mm:ss`); history rates use two decimals. Internal snapshot timestamps retain UTC/offset information.

### SSPR review indicators

`IsSsprRegistered`, `IsSsprCapable`, `IsSsprEnabled`, `IsMfaRegistered` and `IsMfaCapable` are Microsoft-reported indicators. The script flags absent questions with SSPR registered/capable, and present questions with SSPR registration/capability false. These can reflect other methods or policy conditions, not necessarily a defect. Review reasons may overlap. The console discrepancy breakdown is enabled-only; investigation CSVs can include disabled users. The `PotentialSsprDiscrepancy` flag specifically identifies absent questions with positive SSPR indicators; the dedicated discrepancy CSV also includes the reverse conditions.

## 8. Delta tracking and baseline management

The first qualifying run creates a baseline; no new registration transitions are inferred. Each subsequent qualifying run compares against the latest successful snapshot, not necessarily the prior calendar day. A normal intraday run advances the baseline, so use RefreshOnly for additional checks.

`Delta-AllChanges.csv` includes newly reported registration, registration no longer reported, new/removed members, new member already reported registered, account enabled/disabled, store assignment changes, password changes, newly expired passwords, urgent follow-up entry/exit, and registration record recovery/loss. A user may have multiple changes. `Delta-NewSecurityQuestionsRegistrations.csv` is a subset for existing members with both records present and False → True. It is not restricted to enabled users by the transition logic. Net enabled registered change is the difference in enabled registered totals, not the count of new transitions. Membership and status changes can cause net decreases despite new registrations.

`ChangeDetectedDateTime` is the time the script observed the change, not the actual registration date. Store delta rates use enabled populations; percentage-point changes are only meaningful when both rates exist.

### Safeguards

- Tracking requires AccountStatus All, nonempty registration retrieval, unique registration and result identifiers, and known account status.
- Requested LDAP enrichment failure prevents baseline advancement. Password comparisons require both snapshots to have available LDAP data and identical LDAP scope; individual comparisons require known password states.
- Population, registration record count or matched count below 90% of the prior snapshot holds the baseline.
- Tenant/group/filter metadata prevents incompatible comparisons.
- Legacy snapshots are validated and copied with hash verification; originals are retained. Missing baseline with existing history is treated as an error rather than silently reset.
- These checks are not a guarantee of completeness. CSV writes and snapshot replacement are not a single atomic transaction; after an error, verify history, delta files and Current.json before distributing or rerunning.

Do not manually edit snapshots or reset tracking to resolve a transient error. Keep approved backups and avoid concurrent runs against the same output directory. After verified migration, archive old root-level tracking files and legacy Snapshots separately; never remove the active ProgressTracking folder.

## 9. Daily operating checklist

1. Connect to VPN, confirm Graph access and unlock the credential vault if needed.
2. Run the normal command once at the chosen daily time with the established parameters.
3. Confirm all configured LDAP OUs complete, inspect SID coverage and enabled password unknown count.
4. Check registration match counts, timestamp diagnostics, freshness and discrepancy totals.
5. Confirm stakeholder progress uses the expected previous snapshot and no baseline-held warning appears.
6. Verify history has one additional entry, delta files are current and urgent follow-up count reconciles with its categories.
7. Distribute only approved reports to authorized recipients. Preserve dated evidence when required.

## 10. Troubleshooting

| Symptom | Action |
|---|---|
| Graph authentication or scope error | Inspect Get-MgContext; reconnect with required scopes and appropriate role. |
| Group not found or ambiguous | Verify display name or specify GroupId. |
| LDAPS bind fails | Verify VPN, FQDN, TCP port, certificate trust and credential validity. Rotate stored credential if needed. |
| LDAP stops after 500 entries | Check search bases and continuation cookie. A full final page without a cookie is rejected as ambiguous; do not treat partial results as complete. |
| AD match coverage low | Check configured OUs, SID matching and account population. Unmatched users remain Unknown. |
| Unknown timestamp spike | Inspect raw/normalized timestamps, timestamp status and reference time. v2.6.2.4 fixes loss of UTC kind during string conversion. |
| Registration rate changes abruptly | Compare freshness, population and delta reports; reporting refreshes can surface older registrations. |
| Baseline held or migration error | Preserve files, inspect warning and scope metadata; investigate before retrying. |
| History date formatting inconsistent | Use v2.6.2.3 or later; verify local machine time zone and history entries. |
| Need a same-day diagnostic rerun | Use RefreshOnly, leaving daily tracking untouched. |

## 11. Known limitations and data handling

Microsoft registration reporting can be delayed or inaccurate. Operational SSPR behavior can differ from administrative reporting. Investigate discrepancies through your own support process. Absence of a reported method is not proof of nonregistration, and presenting a question is not proof of successful recovery. The script does not query the interactive SSPR service, audit-log registration events or manual verification files. Security Questions retirement is expected in March 2027; this reporting workflow is not a replacement recovery solution.

Reports contain names, identifiers, employee identifiers and security posture. Restrict access to authorized staff, use approved storage and transfer methods, and follow organizational retention rules. Do not include passwords, answers to Security Questions or credentials in reports or support evidence. Share aggregate summaries where individual identifiers are unnecessary.

## 12. Version history and validation

| Version | Major change |
|---|---|
| 2.0–2.4 | Automated membership, EmployeeId, account status and store reporting |
| 2.5–2.5.3.2 | LDAPS password enrichment, SecretStore, paging and multiple OUs |
| 2.5.4–2.5.8.1 | Expiration windows, combined counters, TXT and urgent outreach exports |
| 2.6–2.6.1 | Registration quality indicators and investigation test-name filtering |
| 2.6.2 | Age distribution, SSPR discrepancy report, delta and history tracking |
| 2.6.2.1–2.6.2.2 | Tracking folder migration and UTC password comparison fix |
| 2.6.2.3 | History timestamp/rate formatting |
| 2.6.2.4 | Native UTC registration parsing, timestamp diagnostics and RefreshOnly |

### Community edition validation

Adapted from version 2.6.2.4 with organization-specific defaults removed. Output directory, target group, LDAP infrastructure and stored credential identifiers are operator-supplied. Generic operational defaults (page sizes, thresholds and report windows) remain. This edition has not been executed against a live tenant or domain controller. Validate in an isolated output directory before production use. The original reporting calculations and legacy output schema are retained.
