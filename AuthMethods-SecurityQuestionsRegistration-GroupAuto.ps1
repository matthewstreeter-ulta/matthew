#Requires -Version 7.0
<#
.SYNOPSIS
    Export an Entra group's direct user members and check Security Questions registration.
    AccountEnabled is included in both CSVs. -AccountStatus filters only the
    registration report; membership export always includes all direct user members.
    Unknown account status is retained only when -AccountStatus All is used.
    Console summary includes enabled-user Security Questions registration percentage.
    A separate CSV groups users by EmployeeId and prioritizes follow-up.
    Community edition: EmployeeId grouping is useful only where values are shared;
    conventional unique employee IDs produce individual buckets. Legacy store filenames remain.
    Specify GroupName or GroupId and OutputDirectory; supply LDAP search bases explicitly for AD enrichment.
    Stored credential mode requires an explicit secret name and vault unless AdCredential is supplied.
.NOTES
    Requires Microsoft.Graph.Authentication and delegated Graph permissions:
    Group.Read.All, User.Read.All, AuditLog.Read.All.
    The signed-in identity must also have the necessary Entra role to read
    authentication method registration reports (for example Reports Reader).
    Optional LDAPS enrichment requires -IncludePasswordExpiration -DomainController <FQDN>.
    Password timestamps are UTC; LDAP failure leaves password status Unknown.
    v2.6.2.4 preserves UTC registration timestamps and adds RefreshOnly.
    v2.6.2.3 normalizes history CSV timestamps to local time and rates to two decimals.
    v2.6.2.2 fixes UTC password timestamp parsing during delta comparison.
    v2.6.2.1 organizes tracking files and migrates legacy snapshots without deleting originals.
    v2.6.2 adds diagnostics and snapshot deltas.
    v2.6.1 excludes suspected test accounts from the review CSV by default; use -IncludeTestAccountsInReview to override.
    v2.6 adds registration freshness, SSPR review indicators and a review CSV.
    v2.5.8 exports enabled users without registered Security Questions whose passwords are already expired, must change, or expire within 14 days.
    v2.5.6 adds cumulative 7/14/30/90-day combined Security Questions counts and a console-summary TXT export.
    v2.5.4 adds cumulative 30/90-day password expiration counts to console and store CSV.
    v2.5.3.2 searches configured AD OUs independently, with separate paging cookies and combined SID indexing.
    v2.5.2 adds SecretManagement credential retrieval with an interactive fallback.
    v2.5.1 adds paging response-control diagnostics and rejects an ambiguous full final page.
    The computed expiry attribute may not be returned for all accounts in a subtree query.
    Group membership is direct membership; use transitiveMembers if nested
    group expansion is desired.
#>
[CmdletBinding()]
param(
    [string]$GroupName,
    [string]$GroupId,
    [Parameter(Mandatory)] [ValidateNotNullOrEmpty()] [string]$OutputDirectory,
    [ValidateRange(1,999)] [int]$MemberPageSize = 999,
    [ValidateRange(1,1000)] [int]$ReportPageSize = 1000,
    [ValidateSet('All','EnabledOnly','DisabledOnly')] [string]$AccountStatus = 'All',
    [switch]$SkipMembershipExport,
    [switch]$IncludePasswordExpiration,
    [string]$DomainController,
    [int]$LdapPort = 636,
    [ValidateRange(100,1000)] [int]$LdapPageSize = 500,
    [Alias('LdapSearchBase')] [string[]]$LdapSearchBases = @(),
    [pscredential]$AdCredential,
    [ValidateSet('Auto','Stored','Interactive')] [string]$AdCredentialMode = 'Auto',
    [string]$AdSecretName,
    [string]$AdSecretVault,
    [ValidateRange(1,8760)] [int]$RegistrationStaleThresholdHours = 36,
    [switch]$IncludeTestAccountsInReview,
    [ValidateRange(0,60)] [int]$RegistrationClockSkewMinutes = 5,
    [switch]$RefreshOnly
)

$ErrorActionPreference = 'Stop'
$overall = [Diagnostics.Stopwatch]::StartNew()
$timings = [ordered]@{}

function Export-TrackingCsv {
    param([object[]]$Rows,[string[]]$Columns,[string]$Path)
    if ($Rows.Count) { $Rows | Select-Object -Property $Columns | Export-Csv -LiteralPath $Path -Encoding utf8 }
    else { Set-Content -LiteralPath $Path -Value (($Columns | ForEach-Object { '"' + $_ + '"' }) -join ',') -Encoding utf8 }
}
function Test-Urgent($r) {
    return ($r.AccountEnabled -eq $true -and $r.RegistrationRecordFound -and $r.SecurityQuestionsRegistered -eq $false -and ($r.PasswordStatus -in @('Expired','Must Change Password') -or ($r.PasswordStatus -eq 'Active' -and $null -ne $r.DaysUntilExpiration -and $r.DaysUntilExpiration -ge 0 -and $r.DaysUntilExpiration -le 14)))
}
function Get-TrackingStores($rows) {
    $map = @{}
    foreach ($r in $rows) {
        $k = [string]$r.EmployeeId
        if (-not $map.ContainsKey($k)) { $map[$k] = @{Total=0;Enabled=0;Registered=0} }
        $map[$k].Total++
        if ($r.AccountEnabled -eq $true) { $map[$k].Enabled++; if ($r.SecurityQuestionsRegistered -eq $true) { $map[$k].Registered++ } }
    }
    return $map
}

function Resolve-AdCredential {
    param(
        [ValidateSet('Auto','Stored','Interactive')] [string]$Mode,
        [string]$SecretName,
        [string]$SecretVault
    )

    if ($Mode -eq 'Stored' -and ([string]::IsNullOrWhiteSpace($SecretName) -or [string]::IsNullOrWhiteSpace($SecretVault))) {
        throw 'Stored mode requires -AdSecretName and -AdSecretVault.'
    }
    if ($Mode -ne 'Interactive' -and -not [string]::IsNullOrWhiteSpace($SecretName) -and -not [string]::IsNullOrWhiteSpace($SecretVault)) {
        try {
            Import-Module Microsoft.PowerShell.SecretManagement -ErrorAction Stop
            $vault = Get-SecretVault -Name $SecretVault -ErrorAction Stop
            if ($null -eq $vault) { throw "Secret vault '$SecretVault' is not registered." }
            $secret = Get-Secret -Name $SecretName -Vault $SecretVault -ErrorAction Stop
            if ($secret -isnot [pscredential]) {
                throw "Secret '$SecretName' is not a PSCredential."
            }
            Write-Host ('AD credential loaded from SecretManagement vault: {0}' -f $SecretVault) -ForegroundColor Green
            return $secret
        } catch {
            if ($Mode -eq 'Stored') {
                throw ('Unable to retrieve AD credential from vault {0}: {1}' -f $SecretVault, $_.Exception.Message)
            }
            Write-Warning ('Stored AD credential unavailable ({0}). Switching to interactive authentication.' -f $_.Exception.Message)
        }
    }

    $credential = Get-Credential -Message 'Enter read-only AD credentials for LDAPS'
    if ($null -eq $credential) { throw 'AD credentials were not provided.' }
    return $credential
}

function Get-GraphPagedResults {
    param([Parameter(Mandatory)][string]$Uri, [Parameter(Mandatory)][string]$Label)
    $items = [Collections.Generic.List[object]]::new()
    $page = 0
    $clock = [Diagnostics.Stopwatch]::StartNew()
    while (-not [string]::IsNullOrWhiteSpace($Uri)) {
        $page++
        $response = Invoke-MgGraphRequest -Method GET -Uri $Uri -OutputType PSObject
        foreach ($item in @($response.value)) {
            if ($null -ne $item) { $items.Add($item) }
        }
        $rate = if ($clock.Elapsed.TotalSeconds -gt 0) { [math]::Round($items.Count / $clock.Elapsed.TotalSeconds) } else { 0 }
        Write-Host ('{0}: {1:N0} records | Page {2:N0} | {3:N0}/sec | Elapsed {4}' -f $Label, $items.Count, $page, $rate, $clock.Elapsed.ToString('hh\:mm\:ss')) -ForegroundColor Yellow
        $Uri = $response.'@odata.nextLink'
    }
    $clock.Stop()
    return ,$items
}

function Get-LdapValue {
    param($Entry, [string]$Name)
    $attr = $Entry.Attributes[$Name]
    if ($null -eq $attr -or $attr.Count -eq 0) { return $null }
    return [string]$attr[0]
}

function Convert-SidBytesToString {
    param([byte[]]$Bytes)
    if ($null -eq $Bytes -or $Bytes.Length -lt 8) { return $null }
    $subCount = [int]$Bytes[1]
    if ($Bytes.Length -lt (8 + 4 * $subCount)) { return $null }
    [ulong]$authority = 0
    for ($i = 2; $i -lt 8; $i++) { $authority = ($authority -shl 8) -bor [ulong]$Bytes[$i] }
    $parts = [Collections.Generic.List[string]]::new()
    $parts.Add(('S-{0}-{1}' -f $Bytes[0], $authority))
    for ($i = 0; $i -lt $subCount; $i++) {
        $offset = 8 + 4 * $i
        [uint64]$sub = [uint64]$Bytes[$offset] -bor ([uint64]$Bytes[$offset+1] -shl 8) -bor ([uint64]$Bytes[$offset+2] -shl 16) -bor ([uint64]$Bytes[$offset+3] -shl 24)
        $parts.Add([string]$sub)
    }
    return ($parts -join '-')
}

function Get-PasswordDetails {
    param($Entry)
    $lastRaw = Get-LdapValue $Entry 'pwdLastSet'
    $expiryRaw = Get-LdapValue $Entry 'msDS-UserPasswordExpiryTimeComputed'
    $uacRaw = Get-LdapValue $Entry 'userAccountControl'
    $lastSet = $null
    $expiry = $null
    $status = 'Unknown'
    $never = $null
    $days = $null
    try {
        if ($lastRaw -and [long]$lastRaw -gt 0) { $lastSet = [datetime]::FromFileTimeUtc([long]$lastRaw) }
        if ($uacRaw) { $never = (([long]$uacRaw -band 65536) -ne 0) }
        if ($never -eq $true -or $expiryRaw -eq '9223372036854775807') { $status = 'Never' }
        elseif ($expiryRaw -eq '0') { $status = 'Must Change Password' }
        elseif ($expiryRaw) {
            $expiry = [datetime]::FromFileTimeUtc([long]$expiryRaw)
            $days = [math]::Ceiling(($expiry - [datetime]::UtcNow).TotalDays)
            $status = if ($expiry -le [datetime]::UtcNow) { 'Expired' } else { 'Active' }
        }
    } catch { $status = 'Invalid'; $expiry = $null; $days = $null }
    return [pscustomobject]@{
        PasswordLastSet = if ($lastSet) { $lastSet.ToString('yyyy-MM-dd HH:mm:ss') + ' UTC' } else { $null }
        PasswordExpirationDate = if ($expiry) { $expiry.ToString('yyyy-MM-dd HH:mm:ss') + ' UTC' } else { $null }
        DaysUntilExpiration = $days
        PasswordNeverExpires = $never
        PasswordStatus = $status
    }
}

function Get-AdPasswordBySid {
    param([string]$Server, [int]$Port, [int]$PageSize, [string[]]$Bases, [pscredential]$Credential)
    Add-Type -AssemblyName System.DirectoryServices.Protocols
    $identifier = [System.DirectoryServices.Protocols.LdapDirectoryIdentifier]::new($Server, $Port, $false, $false)
    $connection = [System.DirectoryServices.Protocols.LdapConnection]::new($identifier)
    $lookup = @{}
    $totalPages = 0
    $totalEntries = 0
    $duplicateSidCount = 0
    $missingSidCount = 0
    $baseMetrics = [System.Collections.Generic.List[object]]::new()
    try {
        $connection.SessionOptions.SecureSocketLayer = $true
        $connection.SessionOptions.ProtocolVersion = 3
        $connection.AuthType = [System.DirectoryServices.Protocols.AuthType]::Basic
        $connection.Credential = [System.Net.NetworkCredential]::new($Credential.UserName, $Credential.GetNetworkCredential().Password)
        $connection.Bind()
        [string[]]$attrs = @('objectSid', 'pwdLastSet', 'msDS-UserPasswordExpiryTimeComputed', 'userAccountControl')
        if ($null -eq $Bases -or $Bases.Count -eq 0) { throw 'At least one LDAP search base must be specified.' }
        foreach ($base in $Bases) {
            if ([string]::IsNullOrWhiteSpace($base)) { throw 'LDAP search base cannot be blank.' }
            Write-Host ('LDAPS connected | Search base: {0}' -f $base) -ForegroundColor Green
            $cookie = [byte[]]@()
            $pageNumber = 0
            $baseEntries = 0
            $baseUnique = 0
            do {
                $request = [System.DirectoryServices.Protocols.SearchRequest]::new($base, '(&(objectCategory=person)(objectClass=user))', [System.DirectoryServices.Protocols.SearchScope]::Subtree, $attrs)
                $page = [System.DirectoryServices.Protocols.PageResultRequestControl]::new($PageSize)
                $page.Cookie = $cookie
                [void]$request.Controls.Add($page)
                $response = $connection.SendRequest($request)
                $pageNumber++
                $totalPages++
                $baseEntries += $response.Entries.Count
                $totalEntries += $response.Entries.Count
                foreach ($entry in $response.Entries) {
                    $sidAttribute = $entry.Attributes['objectSid']
                    if ($null -eq $sidAttribute -or $sidAttribute.Count -eq 0) { $missingSidCount++; continue }
                    $sidBytes = [byte[]]$sidAttribute.GetValues([byte[]])[0]
                    $sid = Convert-SidBytesToString $sidBytes
                    if ($sid) {
                        if ($lookup.ContainsKey($sid)) { $duplicateSidCount++ }
                        else { $lookup[$sid] = Get-PasswordDetails $entry; $baseUnique++ }
                    } else { $missingSidCount++ }
                }
                $pageResponse = $null
                foreach ($control in $response.Controls) {
                    if ($control -is [System.DirectoryServices.Protocols.PageResultResponseControl]) {
                        $pageResponse = $control
                        break
                    }
                }
                if ($null -eq $pageResponse) { throw ('No LDAP paging response control for base: {0}' -f $base) }
                $cookie = $pageResponse.Cookie
                $cookieLength = if ($null -eq $cookie) { 0 } else { $cookie.Length }
                Write-Host ('LDAP page: {0:N0} | Entries: {1:N0} | Indexed (OU): {2:N0} | Cookie bytes: {3:N0} | Result: {4}' -f $pageNumber, $response.Entries.Count, $baseEntries, $cookieLength, $response.ResultCode) -ForegroundColor Yellow
                if ($cookieLength -eq 0 -and $response.Entries.Count -ge $PageSize) {
                    throw ('LDAP paging ended after a full page without continuation cookie for base: {0}' -f $base)
                }
            } while ($null -ne $cookie -and $cookie.Length -gt 0)
            $baseMetrics.Add([pscustomobject]@{ SearchBase = $base; Pages = $pageNumber; Entries = $baseEntries; UniqueSidsAdded = $baseUnique })
            Write-Host ('OU complete | Pages: {0:N0} | Entries: {1:N0} | New unique SIDs: {2:N0}' -f $pageNumber, $baseEntries, $baseUnique) -ForegroundColor Green
        }
        Write-Host ('LDAP complete | Pages: {0:N0} | Entries: {1:N0} | Unique SIDs: {2:N0} | Duplicate SIDs: {3:N0} | Missing/invalid SIDs: {4:N0}' -f $totalPages, $totalEntries, $lookup.Count, $duplicateSidCount, $missingSidCount) -ForegroundColor Green
        return [pscustomobject]@{
            Lookup = $lookup
            Pages = $totalPages
            Entries = $totalEntries
            DuplicateSids = $duplicateSidCount
            MissingSids = $missingSidCount
            SearchBases = $Bases
            BaseMetrics = @($baseMetrics.ToArray())
        }
    } finally { $connection.Dispose() }
}

try {
    if ([string]::IsNullOrWhiteSpace($OutputDirectory)) { throw 'Specify a nonblank -OutputDirectory.' }
    if ($GroupName -and $GroupId) { throw 'Specify either -GroupName or -GroupId, not both.' }
    if ($IncludePasswordExpiration -and $null -eq $AdCredential -and $AdCredentialMode -eq 'Stored' -and ([string]::IsNullOrWhiteSpace($AdSecretName) -or [string]::IsNullOrWhiteSpace($AdSecretVault))) { throw 'Stored mode requires -AdSecretName and -AdSecretVault.' }
    if ([string]::IsNullOrWhiteSpace($GroupName) -and [string]::IsNullOrWhiteSpace($GroupId)) { throw 'Specify -GroupName or -GroupId.' }
    if ($IncludePasswordExpiration -and ([string]::IsNullOrWhiteSpace($DomainController) -or @($LdapSearchBases | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }).Count -eq 0)) { throw 'Password enrichment requires -DomainController and at least one -LdapSearchBases DN.' }
    if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Authentication)) {
        throw 'Microsoft.Graph.Authentication is not installed. Run Install-Module Microsoft.Graph.Authentication -Scope CurrentUser.'
    }
    Import-Module Microsoft.Graph.Authentication
    if (-not (Get-MgContext)) {
        Connect-MgGraph -Scopes @('Group.Read.All','User.Read.All','AuditLog.Read.All') -NoWelcome
    }
    $ctx = Get-MgContext
    $required = @('Group.Read.All','User.Read.All','AuditLog.Read.All')
    if ($ctx.AuthType -eq 'Delegated') {
        $missing = @($required | Where-Object { $_ -notin @($ctx.Scopes) })
        if ($missing.Count -gt 0) {
            throw ('Current Graph connection lacks scopes: {0}. Reconnect with Connect-MgGraph -Scopes Group.Read.All,User.Read.All,AuditLog.Read.All.' -f ($missing -join ', '))
        }
    }

    if ($RefreshOnly) {
        $OutputDirectory = Join-Path (Join-Path $OutputDirectory 'RefreshOnly') ([DateTimeOffset]::UtcNow.ToString('yyyyMMdd-HHmmss-fffffff'))
    }
    New-Item -ItemType Directory -Path $OutputDirectory -Force | Out-Null
    $safeName = $GroupName -replace '[\\/:*?"<>|]', '_'
    if ([string]::IsNullOrWhiteSpace($safeName)) { $safeName = if ($GroupId) { $GroupId } else { 'EntraGroup' } }
    $membersCsv = Join-Path $OutputDirectory ($safeName + '-Members.csv')
    $filterSuffix = if ($AccountStatus -eq 'All') { '' } else { '-' + $AccountStatus }
    $outputCsv = Join-Path $OutputDirectory ($safeName + '-SecurityQuestionRegistration' + $filterSuffix + '.csv')
    $storeCsv = Join-Path $OutputDirectory ($safeName + '-SecurityQuestionsByStore' + $filterSuffix + '.csv')

    Write-Host "`nResolving Entra group..." -ForegroundColor Cyan
    $watch = [Diagnostics.Stopwatch]::StartNew()
    if ($GroupId) {
        $group = Invoke-MgGraphRequest -Method GET -Uri ('https://graph.microsoft.com/v1.0/groups/{0}?$select=id,displayName' -f [uri]::EscapeDataString($GroupId)) -OutputType PSObject
    } else {
        $escaped = $GroupName.Replace("'", "''")
        $filter = [uri]::EscapeDataString("displayName eq '$escaped'")
        $matches = Invoke-MgGraphRequest -Method GET -Uri ("https://graph.microsoft.com/v1.0/groups?`$filter=$filter&`$select=id,displayName&`$top=100") -OutputType PSObject
        if (@($matches.value).Count -eq 0) { throw "No Entra group found with displayName '$GroupName'." }
        if (@($matches.value).Count -gt 1) { throw "Multiple groups share displayName '$GroupName'. Rerun with -GroupId to choose the intended group." }
        $group = @($matches.value)[0]
    }
    $watch.Stop(); $timings['Group resolution'] = $watch.Elapsed
    Write-Host ('Group: {0} | Id: {1}' -f $group.displayName, $group.id) -ForegroundColor Green

    Write-Host "`nRetrieving direct user members..." -ForegroundColor Cyan
    $watch = [Diagnostics.Stopwatch]::StartNew()
    $memberUri = 'https://graph.microsoft.com/v1.0/groups/{0}/members/microsoft.graph.user?$select=id,displayName,userPrincipalName,mail,employeeId,accountEnabled,onPremisesSecurityIdentifier&$top={1}' -f $group.id, $MemberPageSize
    $memberRecords = Get-GraphPagedResults -Uri $memberUri -Label 'Group members'
    $members = @($memberRecords | ForEach-Object {
        [pscustomobject]@{
            Id = $_.id
            userPrincipalName = $_.userPrincipalName
            displayName = $_.displayName
            mail = $_.mail
            employeeId = $_.employeeId
            AccountEnabled = if ($null -eq $_.accountEnabled) { $null } else { [bool]$_.accountEnabled }
            OnPremisesSecurityIdentifier = $_.onPremisesSecurityIdentifier
        }
    })
    $watch.Stop(); $timings['Group retrieval'] = $watch.Elapsed
    if ($members.Count -eq 0) { throw 'Group has no directly assigned user members; report not generated.' }
    Write-Host ('Users retrieved: {0:N0}' -f $members.Count) -ForegroundColor Green

    $enabledMembers = @($members | Where-Object { $null -ne $_.AccountEnabled -and $_.AccountEnabled -eq $true }).Count
    $disabledMembers = @($members | Where-Object { $null -ne $_.AccountEnabled -and $_.AccountEnabled -eq $false }).Count
    $unknownMembers = $members.Count - $enabledMembers - $disabledMembers
    $statusMessage = 'Account status: Enabled {0:N0} | Disabled {1:N0}' -f $enabledMembers, $disabledMembers
    if ($unknownMembers -gt 0) { $statusMessage += ' | Unknown {0:N0}' -f $unknownMembers }
    Write-Host $statusMessage

    if (-not $SkipMembershipExport) {
        $watch = [Diagnostics.Stopwatch]::StartNew()
        $members | Export-Csv -Path $membersCsv -Encoding utf8
        $watch.Stop(); $timings['Membership CSV export'] = $watch.Elapsed
        Write-Host "Membership CSV: $membersCsv"
    }

    $adPasswords = @{}
    $ldapAvailable = $false
    $ldapMetrics = $null
    if ($IncludePasswordExpiration) {
        if ([string]::IsNullOrWhiteSpace($DomainController)) { throw '-DomainController is required with -IncludePasswordExpiration.' }
        if ($null -eq $AdCredential) { $AdCredential = Resolve-AdCredential -Mode $AdCredentialMode -SecretName $AdSecretName -SecretVault $AdSecretVault }
        if ($null -eq $AdCredential) { throw 'AD credentials were not provided.' }
        Write-Host "`nRetrieving AD password expiration information over LDAPS..." -ForegroundColor Cyan
        $watch = [Diagnostics.Stopwatch]::StartNew()
        try {
            $ldapMetrics = Get-AdPasswordBySid -Server $DomainController -Port $LdapPort -PageSize $LdapPageSize -Bases $LdapSearchBases -Credential $AdCredential
            $adPasswords = $ldapMetrics.Lookup
            $ldapAvailable = $true
        } catch {
            Write-Warning ('LDAPS enrichment unavailable: {0}. Password fields will be Unknown; Graph reporting will continue.' -f $_.Exception.Message)
        } finally {
            $watch.Stop()
            $timings['LDAPS password enrichment'] = $watch.Elapsed
            $AdCredential = $null
        }
    }

    $selectedMembers = @(switch ($AccountStatus) {
        'EnabledOnly' { $members | Where-Object { $null -ne $_.AccountEnabled -and $_.AccountEnabled -eq $true } }
        'DisabledOnly' { $members | Where-Object { $null -ne $_.AccountEnabled -and $_.AccountEnabled -eq $false } }
        default { $members }
    })
    Write-Host ('Account filter: {0} | Users to process: {1:N0}' -f $AccountStatus, $selectedMembers.Count) -ForegroundColor Cyan
    if ($selectedMembers.Count -eq 0) { Write-Warning 'No users match the selected account-status filter. No registration report generated.'; return }

    Write-Host "`nRetrieving authentication method registration report..." -ForegroundColor Cyan
    $watch = [Diagnostics.Stopwatch]::StartNew()
    $reportUri = 'https://graph.microsoft.com/v1.0/reports/authenticationMethods/userRegistrationDetails?$top={0}' -f $ReportPageSize
    $registrations = Get-GraphPagedResults -Uri $reportUri -Label 'Registration report'
    $watch.Stop(); $timings['Graph registration retrieval'] = $watch.Elapsed

    $watch = [Diagnostics.Stopwatch]::StartNew()
    $byId = @{}
    foreach ($reg in $registrations) {
        if (-not [string]::IsNullOrWhiteSpace([string]$reg.id)) { $byId[[string]$reg.id] = $reg }
    }
    $watch.Stop(); $timings['Lookup build'] = $watch.Elapsed

    # Capture console output beginning with the group-member checking stage.
    # Transcript is temporary; the exported TXT excludes transcript headers and Performance.
    $consoleTranscript = Join-Path ([IO.Path]::GetTempPath()) ('.console-capture-{0}.txt' -f [guid]::NewGuid().ToString('N'))
    $consoleTextFile = Join-Path $OutputDirectory ('{0}-ConsoleSummary.txt' -f $safeName)
    $transcriptActive = $false
    Start-Transcript -Path $consoleTranscript -Force -ErrorAction Stop | Out-Null
    $transcriptActive = $true
    Write-Host "`nChecking group members..." -ForegroundColor Cyan
    $watch = [Diagnostics.Stopwatch]::StartNew()
    $matched = 0; $unmatched = 0; $security = 0; $noSecurity = 0; $processed = 0
    $statusTotals = @{
        Enabled = @{ Total = 0; Questions = 0; NoQuestions = 0; NotFound = 0 }
        Disabled = @{ Total = 0; Questions = 0; NoQuestions = 0; NotFound = 0 }
        Unknown = @{ Total = 0; Questions = 0; NoQuestions = 0; NotFound = 0 }
    }
    $registrationAsOf = [DateTimeOffset]::UtcNow
    $results = foreach ($member in $selectedMembers) {
        $statusKey = if ($null -eq $member.AccountEnabled) { 'Unknown' } elseif ($member.AccountEnabled) { 'Enabled' } else { 'Disabled' }
        $statusTotals[$statusKey].Total++
        $processed++
        $reg = $null
        if ($byId.ContainsKey([string]$member.Id)) { $reg = $byId[[string]$member.Id]; $matched++ } else { $unmatched++; $statusTotals[$statusKey].NotFound++ }
        $hasQuestions = $null
        if ($null -ne $reg) {
            $hasQuestions = [bool](@($reg.methodsRegistered) -contains 'securityQuestion')
            if ($hasQuestions) { $security++; $statusTotals[$statusKey].Questions++ } else { $noSecurity++; $statusTotals[$statusKey].NoQuestions++ }
        }
        if ($processed % 1000 -eq 0 -or $processed -eq $selectedMembers.Count) {
            Write-Progress -Activity 'Checking Security Questions registration' -Status ("$processed / $($selectedMembers.Count)") -PercentComplete (100 * $processed / $selectedMembers.Count)
        }
        $updated = [DateTimeOffset]::MinValue
        $rawText = $null; $updatedText = $null; $timestampStatus = 'No Record'
        $ageHours = $null
        $freshness = 'No Record'
        $reviewReasons = [System.Collections.Generic.List[string]]::new()
        $potentialDiscrepancy = $false
        if ($null -eq $reg) {
            $reviewReasons.Add('No registration record')
        } else {
            $freshness = 'Unknown'
            $raw = $reg.lastUpdatedDateTime
            $valid = $false
            if ($raw -is [DateTimeOffset]) {
                $rawText = $raw.ToString('o')
                $updated = $raw.ToUniversalTime(); $valid = $true
            } elseif ($raw -is [datetime]) {
                $rawText = $raw.ToString('o')
                if ($raw.Kind -eq [DateTimeKind]::Unspecified) { $raw = [datetime]::SpecifyKind($raw, [DateTimeKind]::Utc) }
                $updated = [DateTimeOffset]::new($raw).ToUniversalTime(); $valid = $true
            } elseif (-not [string]::IsNullOrWhiteSpace([string]$raw)) {
                $rawText = [string]$raw
                $valid = [DateTimeOffset]::TryParse($rawText, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::AssumeUniversal, [ref]$updated)
            }
            if ($valid) {
                $updated = $updated.ToUniversalTime()
                $updatedText = $updated.ToString('o')
                $signedAge = ($registrationAsOf - $updated).TotalHours
                if ($signedAge -lt (-$RegistrationClockSkewMinutes / 60.0)) {
                    $timestampStatus = 'Future'
                    $reviewReasons.Add('Report timestamp exceeds reference time and clock-skew tolerance')
                } else {
                    $timestampStatus = if ($signedAge -lt 0) { 'Clock Skew' } else { 'Valid' }
                    $ageHours = [math]::Max(0, $signedAge)
                    $freshness = if ($ageHours -gt $RegistrationStaleThresholdHours) { 'Stale' } else { 'Current' }
                }
            } elseif ([string]::IsNullOrWhiteSpace($rawText)) {
                $timestampStatus = 'Missing'; $reviewReasons.Add('Missing report timestamp')
            } else {
                $timestampStatus = 'Invalid'; $reviewReasons.Add('Invalid report timestamp')
            }
            # Older timestamps are informational, not a standalone review reason.
            if (-not $hasQuestions -and ($reg.isSsprRegistered -eq $true -or $reg.isSsprCapable -eq $true)) {
                $potentialDiscrepancy = $true
                $reviewReasons.Add('SSPR registered or capable without reported Security Questions; other methods possible')
            }
            if ($hasQuestions -and $reg.isSsprRegistered -eq $false) {
                $reviewReasons.Add('Questions reported but SSPR registration requirements not met')
            }
            if ($hasQuestions -and $reg.isSsprCapable -eq $false) {
                $reviewReasons.Add('Questions reported but SSPR not capable; policy or registration requirements may apply')
            }
        }
        $password = $null
        if ($IncludePasswordExpiration -and $ldapAvailable -and $member.OnPremisesSecurityIdentifier) {
            $sidKey = [string]$member.OnPremisesSecurityIdentifier
            if ($adPasswords.ContainsKey($sidKey)) { $password = $adPasswords[$sidKey] }
        }
        [pscustomobject]@{
            ObjectId = $member.Id
            DisplayName = $member.displayName
            UserPrincipalName = $member.userPrincipalName
            Mail = $member.mail
            EmployeeId = $member.employeeId
            AccountEnabled = $member.AccountEnabled
            SecurityQuestionsRegistered = $hasQuestions
            MethodsRegistered = if ($null -ne $reg) { @($reg.methodsRegistered) -join '; ' } else { $null }
            RegistrationRecordFound = ($null -ne $reg)
            RegistrationReportLastUpdated = $updatedText
            RegistrationReportLastUpdatedRaw = $rawText
            RegistrationReportLastUpdatedUtc = $updatedText
            RegistrationTimestampStatus = $timestampStatus
            RegistrationReportAgeHours = if ($null -ne $ageHours) { [math]::Round($ageHours, 2) } else { $null }
            RegistrationReportFreshness = $freshness
            IsSsprRegistered = $reg.isSsprRegistered
            IsSsprCapable = $reg.isSsprCapable
            IsSsprEnabled = $reg.isSsprEnabled
            IsMfaRegistered = $reg.isMfaRegistered
            IsMfaCapable = $reg.isMfaCapable
            PotentialSsprDiscrepancy = $potentialDiscrepancy
            RegistrationReviewStatus = if ($reviewReasons.Count) { 'Review' } else { 'No flags' }
            RegistrationReviewReasons = $reviewReasons -join '; ' 
            PasswordLastSet = if ($password) { $password.PasswordLastSet } else { $null }
            PasswordExpirationDate = if ($password) { $password.PasswordExpirationDate } else { $null }
            DaysUntilExpiration = if ($password) { $password.DaysUntilExpiration } else { $null }
            PasswordNeverExpires = if ($password) { $password.PasswordNeverExpires } else { $null }
            PasswordStatus = if ($password) { $password.PasswordStatus } else { 'Unknown' }
        }
    }
    Write-Progress -Activity 'Checking Security Questions registration' -Completed
    $watch.Stop(); $timings['Group comparison'] = $watch.Elapsed

    $watch = [Diagnostics.Stopwatch]::StartNew()
    $results | Export-Csv -Path $outputCsv -Encoding utf8
    $watch.Stop(); $timings['Report CSV export'] = $watch.Elapsed

    $watch = [Diagnostics.Stopwatch]::StartNew()
    $reviewCsv = Join-Path $OutputDirectory ('{0}-RegistrationReview.csv' -f $safeName)
    $reviewCandidates = @($results | Where-Object { $_.RegistrationReviewStatus -eq 'Review' })
    $testReviewCandidates = @($reviewCandidates | Where-Object {
        $_.UserPrincipalName -like '*test*' -or $_.DisplayName -like '*test*'
    })
    $reviewUsers = @($reviewCandidates | Where-Object {
        $IncludeTestAccountsInReview -or (
            $_.UserPrincipalName -notlike '*test*' -and $_.DisplayName -notlike '*test*'
        )
    } | Sort-Object EmployeeId, DisplayName)
    $excludedTestReviewCount = $reviewCandidates.Count - $reviewUsers.Count
    if ($reviewUsers.Count -gt 0) {
        $reviewUsers | Export-Csv -LiteralPath $reviewCsv -Encoding utf8
    } else {
        $header = (@($results)[0].PSObject.Properties.Name | ForEach-Object { '"' + $_.Replace('"','""') + '"' }) -join ','
        Set-Content -LiteralPath $reviewCsv -Value $header -Encoding utf8
    }
    $watch.Stop(); $timings['Registration review CSV export'] = $watch.Elapsed

    # Potential outreach list: Security Questions not reported and enabled account.
    # Includes already expired, must-change, and active passwords expiring within 14 days.
    # Missing registration records and unknown password statuses are excluded.
    $watch = [Diagnostics.Stopwatch]::StartNew()
    $expiring14Csv = Join-Path $OutputDirectory ('{0}-NoSecurityQuestions-PasswordExpiredOrExpiring14Days.csv' -f $safeName)
    $expiring14Users = @($results | Where-Object {
        $_.AccountEnabled -eq $true -and
        $_.RegistrationRecordFound -eq $true -and
        $_.SecurityQuestionsRegistered -eq $false -and
        (
            $_.PasswordStatus -in @('Expired', 'Must Change Password') -or
            ($_.PasswordStatus -eq 'Active' -and $null -ne $_.DaysUntilExpiration -and
             [int]$_.DaysUntilExpiration -ge 0 -and [int]$_.DaysUntilExpiration -le 14)
        )
    } | ForEach-Object {
        $category = switch ($_.PasswordStatus) {
            'Expired' { 'Password Already Expired' }
            'Must Change Password' { 'Must Change Password' }
            default { 'Password Expiring Within 14 Days' }
        }
        $priority = switch ($_.PasswordStatus) {
            'Expired' { 0 }
            'Must Change Password' { 1 }
            default { 2 }
        }
        $_ | Add-Member -NotePropertyName FollowUpCategory -NotePropertyValue $category -Force -PassThru |
            Add-Member -NotePropertyName FollowUpPriority -NotePropertyValue $priority -Force -PassThru
    } | Sort-Object -Property FollowUpPriority, @{ Expression = 'DaysUntilExpiration'; Ascending = $true }, EmployeeId, DisplayName)
    $expiring14Columns = @(
        'EmployeeId', 'DisplayName', 'UserPrincipalName', 'Mail', 'ObjectId',
        'AccountEnabled', 'SecurityQuestionsRegistered', 'RegistrationRecordFound',
        'FollowUpCategory', 'PasswordLastSet', 'PasswordExpirationDate',
        'DaysUntilExpiration', 'PasswordStatus',
        'RegistrationReportLastUpdated', 'RegistrationReportLastUpdatedRaw', 'RegistrationReportLastUpdatedUtc', 'RegistrationTimestampStatus', 'RegistrationReportAgeHours', 'RegistrationReportFreshness',
        'IsSsprRegistered', 'IsSsprCapable', 'IsSsprEnabled', 'IsMfaRegistered', 'IsMfaCapable',
        'PotentialSsprDiscrepancy', 'RegistrationReviewStatus', 'RegistrationReviewReasons'
    )
    if ($expiring14Users.Count -gt 0) {
        $expiring14Users | Select-Object -Property $expiring14Columns | Export-Csv -LiteralPath $expiring14Csv -Encoding utf8
    } else {
        $header = ($expiring14Columns | ForEach-Object { '"' + $_.Replace('"','""') + '"' }) -join ','
        Set-Content -LiteralPath $expiring14Csv -Value $header -Encoding utf8
    }
    $watch.Stop(); $timings['14-day outreach CSV export'] = $watch.Elapsed
    $alreadyExpiredCount = @($expiring14Users | Where-Object { $_.PasswordStatus -eq 'Expired' }).Count
    $mustChangeCount = @($expiring14Users | Where-Object { $_.PasswordStatus -eq 'Must Change Password' }).Count
    $upcomingCount = @($expiring14Users | Where-Object { $_.PasswordStatus -eq 'Active' }).Count
    Write-Host ('Potential Security Questions follow-up users (expired or next 14 days): {0:N0}' -f $expiring14Users.Count) -ForegroundColor Yellow
    Write-Host ('  Already expired: {0:N0} | Must change: {1:N0} | Upcoming 14 days: {2:N0}' -f $alreadyExpiredCount, $mustChangeCount, $upcomingCount) -ForegroundColor Yellow

    # Store-level aggregation uses the same processed population as the user report.
    # Missing registration records remain separate from reported absence of Security Questions.
    $watch = [Diagnostics.Stopwatch]::StartNew()
    $storeBuckets = @{}
    foreach ($user in $results) {
        $storeId = [string]$user.EmployeeId
        if ([string]::IsNullOrWhiteSpace($storeId)) { $storeId = '(Missing EmployeeId)' } else { $storeId = $storeId.Trim() }
        if (-not $storeBuckets.ContainsKey($storeId)) {
            $storeBuckets[$storeId] = [pscustomobject]@{
                EmployeeId = $storeId
                TotalUsers = 0
                Enabled = 0
                Disabled = 0
                Unknown = 0
                EnabledWithQuestions = 0
                EnabledWithoutQuestions = 0
                EnabledNoRecord = 0
                DisabledWithQuestions = 0
                DisabledWithoutQuestions = 0
                DisabledNoRecord = 0
                UnknownWithQuestions = 0
                UnknownWithoutQuestions = 0
                UnknownNoRecord = 0
                EnabledPasswordExpired = 0
                EnabledPasswordExpiring7Days = 0
                EnabledPasswordExpiring14Days = 0
                EnabledPasswordExpiring30Days = 0
                EnabledPasswordExpiring90Days = 0
                EnabledNoQuestionsExpiring7Days = 0
                EnabledNoQuestionsExpiring14Days = 0
                EnabledNoQuestionsExpiring30Days = 0
                EnabledNoQuestionsExpiring90Days = 0
                EnabledNoRecordExpiring7Days = 0
                EnabledNoRecordExpiring14Days = 0
                EnabledNoRecordExpiring30Days = 0
                EnabledNoRecordExpiring90Days = 0
                EnabledPasswordUnknown = 0
            }
        }
        $bucket = $storeBuckets[$storeId]
        $bucket.TotalUsers++
        $status = if ($null -eq $user.AccountEnabled) { 'Unknown' } elseif ($user.AccountEnabled) { 'Enabled' } else { 'Disabled' }
        $bucket.$status++
        $suffix = if (-not $user.RegistrationRecordFound) { 'NoRecord' } elseif ($user.SecurityQuestionsRegistered) { 'WithQuestions' } else { 'WithoutQuestions' }
        $propertyName = $status + $suffix
        $bucket.$propertyName++
        if ($status -eq 'Enabled' -and $IncludePasswordExpiration) {
            if ($user.PasswordStatus -eq 'Expired' -or $user.PasswordStatus -eq 'Must Change Password') { $bucket.EnabledPasswordExpired++ }
            elseif ($user.PasswordStatus -eq 'Active' -and $null -ne $user.DaysUntilExpiration) {
                $remaining = [int]$user.DaysUntilExpiration
                if ($remaining -le 7) { $bucket.EnabledPasswordExpiring7Days++ }
                if ($remaining -le 14) { $bucket.EnabledPasswordExpiring14Days++ }
                if ($remaining -le 30) { $bucket.EnabledPasswordExpiring30Days++ }
                if ($remaining -le 90) { $bucket.EnabledPasswordExpiring90Days++ }
                if ($remaining -ge 0 -and $remaining -le 90) {
                    if ($user.RegistrationRecordFound -and $user.SecurityQuestionsRegistered -eq $false) {
                        $bucket.EnabledNoQuestionsExpiring90Days++
                        if ($remaining -le 7) { $bucket.EnabledNoQuestionsExpiring7Days++ }
                        if ($remaining -le 14) { $bucket.EnabledNoQuestionsExpiring14Days++ }
                        if ($remaining -le 30) { $bucket.EnabledNoQuestionsExpiring30Days++ }
                    }
                    elseif (-not $user.RegistrationRecordFound) {
                        $bucket.EnabledNoRecordExpiring90Days++
                        if ($remaining -le 7) { $bucket.EnabledNoRecordExpiring7Days++ }
                        if ($remaining -le 14) { $bucket.EnabledNoRecordExpiring14Days++ }
                        if ($remaining -le 30) { $bucket.EnabledNoRecordExpiring30Days++ }
                    }
                }
            }
            elseif ($user.PasswordStatus -in @('Unknown','Invalid')) { $bucket.EnabledPasswordUnknown++ }
        }
    }
    $storeReport = @($storeBuckets.Values | ForEach-Object {
        $bucket = $_
        $needsFollowUp = $bucket.EnabledWithoutQuestions + $bucket.EnabledNoRecord
        [pscustomobject]@{
            EmployeeId = $bucket.EmployeeId
            TotalUsers = $bucket.TotalUsers
            Enabled = $bucket.Enabled
            Disabled = $bucket.Disabled
            Unknown = $bucket.Unknown
            EnabledWithQuestions = $bucket.EnabledWithQuestions
            EnabledWithoutQuestions = $bucket.EnabledWithoutQuestions
            EnabledNoRecord = $bucket.EnabledNoRecord
            EnabledNeedsFollowUp = $needsFollowUp
            EnabledRegistrationPercent = if ($bucket.Enabled -gt 0) { [math]::Round(100.0 * $bucket.EnabledWithQuestions / $bucket.Enabled, 2) } else { $null }
            DisabledWithQuestions = $bucket.DisabledWithQuestions
            DisabledWithoutQuestions = $bucket.DisabledWithoutQuestions
            DisabledNoRecord = $bucket.DisabledNoRecord
            UnknownWithQuestions = $bucket.UnknownWithQuestions
            UnknownWithoutQuestions = $bucket.UnknownWithoutQuestions
            UnknownNoRecord = $bucket.UnknownNoRecord
            EnabledPasswordExpired = $bucket.EnabledPasswordExpired
            EnabledPasswordExpiring7Days = $bucket.EnabledPasswordExpiring7Days
            EnabledPasswordExpiring14Days = $bucket.EnabledPasswordExpiring14Days
            EnabledPasswordExpiring30Days = $bucket.EnabledPasswordExpiring30Days
            EnabledPasswordExpiring90Days = $bucket.EnabledPasswordExpiring90Days
            EnabledNoQuestionsExpiring7Days = $bucket.EnabledNoQuestionsExpiring7Days
            EnabledNoQuestionsExpiring14Days = $bucket.EnabledNoQuestionsExpiring14Days
            EnabledNoQuestionsExpiring30Days = $bucket.EnabledNoQuestionsExpiring30Days
            EnabledNoQuestionsExpiring90Days = $bucket.EnabledNoQuestionsExpiring90Days
            EnabledNoRecordExpiring7Days = $bucket.EnabledNoRecordExpiring7Days
            EnabledNoRecordExpiring14Days = $bucket.EnabledNoRecordExpiring14Days
            EnabledNoRecordExpiring30Days = $bucket.EnabledNoRecordExpiring30Days
            EnabledNoRecordExpiring90Days = $bucket.EnabledNoRecordExpiring90Days
            EnabledPasswordUnknown = $bucket.EnabledPasswordUnknown
        }
    } | Sort-Object -Property @{ Expression = 'EnabledNeedsFollowUp'; Descending = $true }, @{ Expression = 'Enabled'; Descending = $true }, EmployeeId)
    $storeReport | Export-Csv -Path $storeCsv -Encoding utf8
    $watch.Stop(); $timings['EmployeeId report aggregation'] = $watch.Elapsed
    $overall.Stop()
    # Summary counts are for processed users; the group status counts above are for all members.
    $enabledProcessed = $statusTotals.Enabled.Total
    $enabledQuestions = $statusTotals.Enabled.Questions
    $enabledPercent = if ($enabledProcessed -gt 0) { '{0:N2}%' -f (100.0 * $enabledQuestions / $enabledProcessed) } else { 'N/A (no enabled users processed)' }

    function Write-SummaryLine {
        param([string]$Label, [string]$Value)
        Write-Host ('{0,-43}: {1,12}' -f $Label, $Value)
    }
    function Format-Count {
        param([long]$Value)
        return ('{0:N0}' -f $Value)
    }

    Write-Host "`nReport Complete`n=============== " -ForegroundColor Green
    Write-SummaryLine 'Group members' (Format-Count $members.Count)
    Write-SummaryLine 'Account status filter' $AccountStatus
    Write-SummaryLine 'Users processed' (Format-Count $selectedMembers.Count)
    Write-SummaryLine 'Enabled users (group)' (Format-Count $enabledMembers)
    Write-SummaryLine 'Disabled users (group)' (Format-Count $disabledMembers)
    if ($unknownMembers -gt 0) { Write-SummaryLine 'Unknown status (group)' (Format-Count $unknownMembers) }
    Write-SummaryLine 'Registration records' (Format-Count $registrations.Count)
    Write-SummaryLine 'Users matched' (Format-Count $matched)
    Write-SummaryLine 'Users not found' (Format-Count $unmatched)
    Write-SummaryLine 'Questions reported' (Format-Count $security)
    Write-SummaryLine 'Questions not reported' (Format-Count $noSecurity)

    Write-Host "`nSecurity Questions by Account Status (processed users)" -ForegroundColor Cyan
    Write-Host ('{0,-10} {1,10} {2,12} {3,14} {4,11}' -f 'Status', 'Total', 'Questions', 'Not reported', 'No Record')
    Write-Host ('-' * 64)
    $statusesToDisplay = @('Enabled','Disabled')
    if ($statusTotals['Unknown'].Total -gt 0) { $statusesToDisplay += 'Unknown' }
    foreach ($statusKey in $statusesToDisplay) {
        $t = $statusTotals[$statusKey]
        Write-Host ('{0,-10} {1,10:N0} {2,12:N0} {3,14:N0} {4,11:N0}' -f $statusKey, $t.Total, $t.Questions, $t.NoQuestions, $t.NotFound)
    }

    Write-Host "`nEnabled Users with Security Questions (processed users)" -ForegroundColor Cyan
    Write-SummaryLine 'Reported registered enabled users' (Format-Count $enabledQuestions)
    Write-SummaryLine 'Total enabled users' (Format-Count $enabledProcessed)
    Write-SummaryLine 'Reported registration percentage' $enabledPercent
    if ($AccountStatus -eq 'DisabledOnly') {
        Write-Host 'Note: Enabled-user percentage is unavailable with -AccountStatus DisabledOnly.' -ForegroundColor DarkYellow
    }

    Write-Host "`nEmployeeId-Level Follow-Up (top 15 by enabled potential follow-up users)" -ForegroundColor Cyan
    Write-Host ('{0,-22} {1,9} {2,9} {3,11} {4,11} {5,10}' -f 'EmployeeId', 'Enabled', 'Disabled', 'Questions', 'Follow-up', 'Rate')
    Write-Host ('-' * 78)
    foreach ($store in @($storeReport | Select-Object -First 15)) {
        $rate = if ($null -eq $store.EnabledRegistrationPercent) { 'N/A' } else { '{0:N2}%' -f $store.EnabledRegistrationPercent }
        Write-Host ('{0,-22} {1,9:N0} {2,9:N0} {3,11:N0} {4,11:N0} {5,10}' -f $store.EmployeeId, $store.Enabled, $store.Disabled, $store.EnabledWithQuestions, $store.EnabledNeedsFollowUp, $rate)
    }
    Write-Host ('EmployeeId groups: {0:N0} | Full breakdown: {1}' -f $storeReport.Count, $storeCsv)
    if ($AccountStatus -ne 'All') { Write-Host ('Note: EmployeeId counts reflect the {0} filter, not all group members.' -f $AccountStatus) -ForegroundColor DarkYellow }

    if ($IncludePasswordExpiration) {
        $sidEligible = @($selectedMembers | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_.OnPremisesSecurityIdentifier) })
        $sidMatched = @($sidEligible | Where-Object { $ldapAvailable -and $adPasswords.ContainsKey([string]$_.OnPremisesSecurityIdentifier) }).Count
        $sidUnmatched = $sidEligible.Count - $sidMatched
        $noSid = $selectedMembers.Count - $sidEligible.Count
        $coveragePercent = if ($sidEligible.Count -gt 0) { '{0:N2}%' -f (100.0 * $sidMatched / $sidEligible.Count) } else { 'N/A' }
        Write-Host "`nAD Password Enrichment Coverage (processed users)" -ForegroundColor Cyan
        Write-SummaryLine 'LDAP search bases' ($LdapSearchBases -join ' | ')
        Write-SummaryLine 'LDAP retrieval status' $(if ($ldapAvailable) { 'Complete' } else { 'Incomplete' })
        if ($null -ne $ldapMetrics) {
            foreach ($baseMetric in $ldapMetrics.BaseMetrics) {
                Write-Host ('  OU: {0}' -f $baseMetric.SearchBase)
                Write-SummaryLine '    LDAP pages' (Format-Count $baseMetric.Pages)
                Write-SummaryLine '    AD entries' (Format-Count $baseMetric.Entries)
                Write-SummaryLine '    Unique SIDs added' (Format-Count $baseMetric.UniqueSidsAdded)
            }
            Write-SummaryLine 'LDAP pages retrieved' (Format-Count $ldapMetrics.Pages)
            Write-SummaryLine 'LDAP entries returned' (Format-Count $ldapMetrics.Entries)
            Write-SummaryLine 'Duplicate AD SIDs' (Format-Count $ldapMetrics.DuplicateSids)
            Write-SummaryLine 'AD entries without SID' (Format-Count $ldapMetrics.MissingSids)
        }
        Write-SummaryLine 'Entra users with SID' (Format-Count $sidEligible.Count)
        Write-SummaryLine 'Entra users without SID' (Format-Count $noSid)
        Write-SummaryLine 'Entra users matched to AD' (Format-Count $sidMatched)
        Write-SummaryLine 'Entra users unmatched' (Format-Count $sidUnmatched)
        Write-SummaryLine 'AD SID match coverage' $coveragePercent
        if ($ldapAvailable -and $sidUnmatched -gt 0) { Write-Warning 'Some Entra users did not match an AD user within the selected OU. Their password status remains Unknown.' }
        Write-Host "`nAD Password Expiration (processed enabled users)" -ForegroundColor Cyan
        Write-SummaryLine 'AD users indexed' (Format-Count $adPasswords.Count)
        Write-SummaryLine 'Enabled passwords expired' (Format-Count @($results | Where-Object { $_.AccountEnabled -eq $true -and $_.PasswordStatus -in @('Expired','Must Change Password') }).Count)
        # Upcoming-expiration windows are cumulative, enabled-only, and exclude expired passwords.
        $enabledExpiring7 = 0
        $enabledExpiring14 = 0
        $enabledExpiring30 = 0
        $enabledExpiring90 = 0
        foreach ($user in $results) {
            if ($user.AccountEnabled -ne $true -or $user.PasswordStatus -ne 'Active' -or $null -eq $user.DaysUntilExpiration) { continue }
            $daysRemaining = [int]$user.DaysUntilExpiration
            if ($daysRemaining -ge 0 -and $daysRemaining -le 7) { $enabledExpiring7++ }
            if ($daysRemaining -ge 0 -and $daysRemaining -le 14) { $enabledExpiring14++ }
            if ($daysRemaining -ge 0 -and $daysRemaining -le 30) { $enabledExpiring30++ }
            if ($daysRemaining -ge 0 -and $daysRemaining -le 90) { $enabledExpiring90++ }
        }
        Write-SummaryLine 'Enabled expiring in 7 days' (Format-Count $enabledExpiring7)
        Write-SummaryLine 'Enabled expiring in 14 days' (Format-Count $enabledExpiring14)
        Write-SummaryLine 'Enabled expiring in 30 days' (Format-Count $enabledExpiring30)
        Write-SummaryLine 'Enabled expiring in 90 days' (Format-Count $enabledExpiring90)
        $noQuestions7 = 0; $noQuestions14 = 0; $noQuestions30 = 0; $noQuestions90 = 0
        $noRecord7 = 0; $noRecord14 = 0; $noRecord30 = 0; $noRecord90 = 0
        foreach ($user in $results) {
            if ($user.AccountEnabled -ne $true -or $user.PasswordStatus -ne 'Active' -or $null -eq $user.DaysUntilExpiration) { continue }
            $daysRemaining = [int]$user.DaysUntilExpiration
            if ($daysRemaining -lt 0 -or $daysRemaining -gt 90) { continue }
            if ($user.RegistrationRecordFound -and $user.SecurityQuestionsRegistered -eq $false) {
                $noQuestions90++
                if ($daysRemaining -le 7) { $noQuestions7++ }
                if ($daysRemaining -le 14) { $noQuestions14++ }
                if ($daysRemaining -le 30) { $noQuestions30++ }
            }
            elseif (-not $user.RegistrationRecordFound) {
                $noRecord90++
                if ($daysRemaining -le 7) { $noRecord7++ }
                if ($daysRemaining -le 14) { $noRecord14++ }
                if ($daysRemaining -le 30) { $noRecord30++ }
            }
        }
        # Confirmed unregistered Security Questions and an already-expired password.
        # Must Change Password is tracked separately from an expired password.
        $noQuestionsExpired = @($results | Where-Object {
            $_.AccountEnabled -eq $true -and
            $_.RegistrationRecordFound -eq $true -and
            $_.SecurityQuestionsRegistered -eq $false -and
            $_.PasswordStatus -eq 'Expired'
        }).Count
        Write-Host "`nPassword Expiration + Security Questions (enabled users)" -ForegroundColor Cyan
        Write-SummaryLine 'No Questions reported, expired password' (Format-Count $noQuestionsExpired)
        Write-SummaryLine 'No Questions reported, expiring 7d' (Format-Count $noQuestions7)
        Write-SummaryLine 'No Questions reported, expiring 14d' (Format-Count $noQuestions14)
        Write-SummaryLine 'No Questions reported, expiring 30d' (Format-Count $noQuestions30)
        Write-SummaryLine 'No Questions reported, expiring 90d' (Format-Count $noQuestions90)
        Write-SummaryLine 'No record, expiring 7d' (Format-Count $noRecord7)
        Write-SummaryLine 'No record, expiring 14d' (Format-Count $noRecord14)
        Write-SummaryLine 'No record, expiring 30d' (Format-Count $noRecord30)
        Write-SummaryLine 'No record, expiring 90d' (Format-Count $noRecord90)
        Write-SummaryLine 'Enabled passwords unknown' (Format-Count @($results | Where-Object { $_.AccountEnabled -eq $true -and $_.PasswordStatus -in @('Unknown','Invalid') }).Count)
        Write-SummaryLine 'Known password statuses' (Format-Count @($results | Where-Object { $_.PasswordStatus -in @('Active','Expired','Never','Must Change Password') }).Count)
        Write-Host '7/14/30/90-day windows are cumulative, enabled-only, and exclude already expired passwords.'
        Write-Host 'No Questions reported = method absent from report; No record = registration status unknown.' -ForegroundColor DarkGray
    }

    Write-Host "`nRegistration Data Quality (processed enabled users)" -ForegroundColor Cyan
    $enabledReviewPopulation = @($results | Where-Object { $_.AccountEnabled -eq $true })
    foreach ($state in @('Current','Stale','Unknown','No Record')) {
        Write-SummaryLine "Freshness: $state" (Format-Count @($enabledReviewPopulation | Where-Object { $_.RegistrationReportFreshness -eq $state }).Count)
    }
    Write-SummaryLine 'Potential SSPR discrepancies' (Format-Count @($enabledReviewPopulation | Where-Object { $_.PotentialSsprDiscrepancy }).Count)
    Write-SummaryLine 'Enabled users flagged for review' (Format-Count @($enabledReviewPopulation | Where-Object { $_.RegistrationReviewStatus -eq 'Review' }).Count)
    Write-SummaryLine 'Suspected test review candidates' (Format-Count $testReviewCandidates.Count)
    Write-SummaryLine 'Test accounts excluded from review' (Format-Count $excludedTestReviewCount)
    Write-SummaryLine 'Review CSV users (all processed)' (Format-Count $reviewUsers.Count)
    Write-Host 'Test-name filtering applies to investigation CSVs only; other totals are unchanged.' -ForegroundColor DarkGray
    Write-SummaryLine 'Stale threshold (hours)' ([string]$RegistrationStaleThresholdHours)
    Write-Host 'Review flags may overlap. A current timestamp does not establish accuracy.' -ForegroundColor DarkGray
    Write-Host 'Security Questions status is based on Microsoft Entra reporting, which may be delayed or inaccurate. Absence of a reported method does not establish nonregistration.' -ForegroundColor DarkGray
    Write-Host 'SSPR indicators come from the same report and are not independent verification. Review flags do not change outreach eligibility or registration totals.' -ForegroundColor DarkGray

    # v2.6.2 diagnostics and progress tracking
    $watch = [Diagnostics.Stopwatch]::StartNew()
    $discrepancies = @($results | Where-Object {
        $_.RegistrationRecordFound -and (
            $_.PotentialSsprDiscrepancy -or ($_.SecurityQuestionsRegistered -eq $true -and
            ($_.IsSsprRegistered -eq $false -or $_.IsSsprCapable -eq $false)))
    })
    $discrepancyCsv = Join-Path $OutputDirectory "$safeName-SSPRDiscrepancies$filterSuffix.csv"
    $discrepancyRows = @($discrepancies | Where-Object {
        $IncludeTestAccountsInReview -or ($_.UserPrincipalName -notlike '*test*' -and $_.DisplayName -notlike '*test*')
    })
    Export-TrackingCsv $discrepancyRows @($results[0].PSObject.Properties.Name) $discrepancyCsv
    Write-Host "`nSSPR indicator breakdown (enabled users; overlapping)" -ForegroundColor Cyan
    foreach ($flag in @('IsSsprRegistered','IsSsprCapable')) {
        Write-SummaryLine "Questions absent, $flag true" (Format-Count @($enabledReviewPopulation | Where-Object { $_.RegistrationRecordFound -and $_.SecurityQuestionsRegistered -eq $false -and $_.$flag -eq $true }).Count)
        Write-SummaryLine "Questions present, $flag false" (Format-Count @($enabledReviewPopulation | Where-Object { $_.SecurityQuestionsRegistered -eq $true -and $_.$flag -eq $false }).Count)
    }
    Write-SummaryLine 'Discrepancy CSV users' (Format-Count $discrepancyRows.Count)
    Write-Host "`nRegistration report age (enabled users)" -ForegroundColor Cyan
    Write-SummaryLine 'Reference time (UTC)' $registrationAsOf.ToString('o')
    Write-SummaryLine 'Clock-skew tolerance (minutes)' ([string]$RegistrationClockSkewMinutes)
    foreach ($timestampState in @('Valid','Missing','Invalid','Future','Clock Skew','No Record')) {
        Write-SummaryLine "Timestamp: $timestampState" (Format-Count @($enabledReviewPopulation | Where-Object RegistrationTimestampStatus -eq $timestampState).Count)
    }
    $ageRows = @($enabledReviewPopulation | Where-Object { $null -ne $_.RegistrationReportAgeHours })
    $ages = @($ageRows.RegistrationReportAgeHours | Sort-Object)
    if ($ages.Count) {
        $mid = [int][math]::Floor($ages.Count / 2)
        $median = if ($ages.Count % 2) { $ages[$mid] } else { ($ages[$mid-1] + $ages[$mid])/2 }
        Write-SummaryLine 'Average age (hours)' ('{0:N2}' -f ($ages | Measure-Object -Average).Average)
        Write-SummaryLine 'Median age (hours)' ('{0:N2}' -f $median)
        $orderedTimestamps = @($ageRows.RegistrationReportLastUpdatedUtc | Sort-Object)
        Write-SummaryLine 'Oldest timestamp (UTC)' $orderedTimestamps[0]
        Write-SummaryLine 'Newest timestamp (UTC)' $orderedTimestamps[-1]
    }
    $lower = -1
    foreach ($upper in @(24,36,48,72,168,336,720,2160,[double]::PositiveInfinity)) {
        $bucket = @($ageRows | Where-Object { $_.RegistrationReportAgeHours -gt $lower -and $_.RegistrationReportAgeHours -le $upper })
        $label = if ($lower -eq -1) { '0-24h' } elseif ([double]::IsInfinity($upper)) { 'Over 90 days' } else { ">$lower to $upper hours" }
        Write-SummaryLine $label ('{0:N0} | {1:N2}%' -f $bucket.Count, (100*$bucket.Count/[math]::Max(1,$enabledReviewPopulation.Count)))
        $lower = $upper
    }
    Write-SummaryLine 'Unknown or missing age' (Format-Count ($enabledReviewPopulation.Count-$ages.Count))
    foreach ($state in @('Current','Stale','Unknown','No Record')) {
        $bucket = @($enabledReviewPopulation | Where-Object RegistrationReportFreshness -eq $state)
        Write-SummaryLine "Age $state (yes / no / missing)" ('{0:N0} / {1:N0} / {2:N0}' -f @($bucket | Where-Object { $_.SecurityQuestionsRegistered -eq $true }).Count, @($bucket | Where-Object { $_.RegistrationRecordFound -and $_.SecurityQuestionsRegistered -eq $false }).Count, @($bucket | Where-Object { -not $_.RegistrationRecordFound }).Count)
    }
    # Full-population snapshots only: filtered runs cannot distinguish membership from status changes.
    $pendingSnapshot = $null
    $legacySnapshotDir = [IO.Path]::GetFullPath((Join-Path $OutputDirectory 'Snapshots'))
    $tenant = (Get-MgContext).TenantId
    $scopeKey = "$tenant-$($group.id)-$AccountStatus"
    $legacySnapshotPath = Join-Path $legacySnapshotDir "$scopeKey.json"
    $legacyPrefix = Join-Path $OutputDirectory "$safeName-$scopeKey"
    $trackingDir = Join-Path (Join-Path (Join-Path $OutputDirectory 'ProgressTracking') $safeName) $scopeKey
    $snapshotDir = Join-Path $trackingDir 'Snapshots'
    $snapshotPath = Join-Path $snapshotDir 'Current.json'
    $metadataPath = Join-Path $snapshotDir 'Metadata.json' 
    $now = [DateTimeOffset]::UtcNow.ToString('o')
    Write-Host "`nStakeholder progress tracking" -ForegroundColor Cyan
    if ($RefreshOnly) {
        Write-Host 'RefreshOnly: operational reports refreshed; snapshots, history and delta files unchanged.' -ForegroundColor Yellow
    } elseif ($AccountStatus -ne 'All' -or ($IncludePasswordExpiration -and -not $ldapAvailable) -or $registrations.Count -eq 0 -or $byId.Count -ne $registrations.Count -or @($results.ObjectId | Sort-Object -Unique).Count -ne $results.Count -or $unknownMembers -gt 0) {
        Write-Warning 'Snapshot not advanced: filtered scope or incomplete/ambiguous retrieval.'
    } else {
        New-Item -ItemType Directory -Path $snapshotDir -Force | Out-Null
        # Scope IDs in the directory and metadata prevent cross-scope comparisons.
        if (Test-Path -LiteralPath $metadataPath) {
            $meta = Get-Content -LiteralPath $metadataPath -Raw | ConvertFrom-Json
            if ($meta.TenantId -ne $tenant -or $meta.GroupId -ne $group.id -or $meta.AccountStatus -ne $AccountStatus) {
                throw 'Tracking metadata does not match the current reporting scope.'
            }
        } elseif (Test-Path -LiteralPath $snapshotPath) {
            throw 'Tracking snapshot exists without scope metadata; refusing to advance baseline.'
        } else {
            @{ TenantId=$tenant; GroupId=$group.id; AccountStatus=$AccountStatus } | ConvertTo-Json | Set-Content -LiteralPath $metadataPath -Encoding utf8
        }
        if (-not (Test-Path -LiteralPath $snapshotPath)) {
            if (Test-Path -LiteralPath $legacySnapshotPath) {
                $legacy = Get-Content -LiteralPath $legacySnapshotPath -Raw | ConvertFrom-Json
                if (-not $legacy.DateTime -or -not $legacy.Rows.Count -or -not $legacy.History.Count -or -not $legacy.Summary -or @($legacy.Rows.ObjectId | Sort-Object -Unique).Count -ne $legacy.Rows.Count -or @($legacy.Rows | Where-Object { -not $_.ObjectId }).Count) {
                    throw 'Legacy baseline failed validation; refusing to establish a replacement baseline.'
                }
                foreach ($name in @('Delta-AllChanges.csv','Delta-NewSecurityQuestionsRegistrations.csv','Delta-ByStore.csv','RegistrationHistory.csv')) {
                    $source = "$legacyPrefix-$name"
                    if (Test-Path -LiteralPath $source) { Copy-Item -LiteralPath $source -Destination (Join-Path $trackingDir $name) -Force }
                }
                if (Test-Path -LiteralPath "$legacySnapshotPath.previous") {
                    Copy-Item -LiteralPath "$legacySnapshotPath.previous" -Destination (Join-Path $snapshotDir 'Previous.json') -Force
                }
                $migrationTemp = Join-Path $snapshotDir 'Migration.tmp'
                Copy-Item -LiteralPath $legacySnapshotPath -Destination $migrationTemp -Force
                if ((Get-FileHash -LiteralPath $legacySnapshotPath).Hash -ne (Get-FileHash -LiteralPath $migrationTemp).Hash) {
                    throw 'Legacy snapshot copy verification failed.'
                }
                [IO.File]::Move($migrationTemp, $snapshotPath)
                Write-Host 'Existing baseline migrated and verified; original files retained.' -ForegroundColor Green
            } elseif ((Test-Path -LiteralPath "$legacyPrefix-RegistrationHistory.csv") -or (Test-Path -LiteralPath "$legacySnapshotPath.previous") -or (Test-Path -LiteralPath (Join-Path $trackingDir 'RegistrationHistory.csv'))) {
                throw 'Tracking history exists but baseline is missing; refusing to reset baseline.'
            }
        }
        $jsonOptions = @{}
        if ((Get-Command ConvertFrom-Json).Parameters.ContainsKey('DateKind')) { $jsonOptions.DateKind = 'String' }
        $prior = if (Test-Path -LiteralPath $snapshotPath) { Get-Content -LiteralPath $snapshotPath -Raw | ConvertFrom-Json @jsonOptions } else { $null }
        $current = @{}; foreach ($r in $results) { $current[$r.ObjectId] = $r }
        $old = @{}; if ($prior) { foreach ($r in $prior.Rows) { $old[$r.ObjectId] = $r } }
        $safe = -not $prior -or ($results.Count -ge 0.9*$old.Count -and $registrations.Count -ge 0.9*$prior.RegistrationCount -and $matched -ge 0.9*$prior.Matched)
        if (-not $safe) { Write-Warning 'Snapshot held: population or registration coverage fell by more than 10%; investigate before resetting baseline.' }
        else {
            $changes = [System.Collections.Generic.List[object]]::new()
            $newly = [System.Collections.Generic.List[object]]::new()
            $passwordComparable = $prior -and $prior.PasswordAvailable -and $ldapAvailable -and $prior.LdapScope -eq ($LdapSearchBases -join ';')
            if ($prior) {
                foreach ($id in @($current.Keys) + @($old.Keys | Where-Object { -not $current.ContainsKey($_) })) {
                    $a = $old[$id]; $b = $current[$id]; $types = [System.Collections.Generic.List[string]]::new()
                    if ($null -eq $a) { $types.Add('New group member'); if ($b.SecurityQuestionsRegistered -eq $true) { $types.Add('New member already reported registered') } }
                    elseif ($null -eq $b) { $types.Add('Removed group member') }
                    else {
                        if ($a.RegistrationRecordFound -and $b.RegistrationRecordFound) {
                            if ($a.SecurityQuestionsRegistered -eq $false -and $b.SecurityQuestionsRegistered -eq $true) { $types.Add('Newly reported registered') }
                            if ($a.SecurityQuestionsRegistered -eq $true -and $b.SecurityQuestionsRegistered -eq $false) { $types.Add('Registration no longer reported') }
                        } elseif ($b.RegistrationRecordFound) { $types.Add('Registration record recovered') } elseif ($a.RegistrationRecordFound) { $types.Add('Registration record lost') }
                        if ($a.AccountEnabled -ne $b.AccountEnabled) { if ($b.AccountEnabled) { $types.Add('Account enabled') } else { $types.Add('Account disabled') } }
                        if ($a.EmployeeId -ne $b.EmployeeId) { $types.Add('Store assignment changed') }
                        if ($passwordComparable -and $a.PasswordStatus -in @('Active','Expired','Never','Must Change Password') -and $b.PasswordStatus -in @('Active','Expired','Never','Must Change Password')) {
                            if ($a.PasswordLastSet -and $b.PasswordLastSet) {
                                $previousLastSet = [DateTimeOffset]::ParseExact([string]$a.PasswordLastSet, "yyyy-MM-dd HH:mm:ss 'UTC'", [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::AssumeUniversal)
                                $currentLastSet = [DateTimeOffset]::ParseExact([string]$b.PasswordLastSet, "yyyy-MM-dd HH:mm:ss 'UTC'", [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::AssumeUniversal)
                                if ($currentLastSet -gt $previousLastSet) { $types.Add('Password changed') }
                            }
                            if ($a.PasswordStatus -ne 'Expired' -and $b.PasswordStatus -eq 'Expired') { $types.Add('Password newly expired') }
                            if ($a.RegistrationRecordFound -and $b.RegistrationRecordFound) {
                                $was = Test-Urgent $a; $is = Test-Urgent $b
                                if ($is -and -not $was) { $types.Add('Entered 14-day follow-up') }
                                if ($was -and -not $is) { $types.Add('Exited 14-day follow-up') }
                            }
                        }
                    }
                    if ($types.Count) {
                        $r = if ($b) { $b } else { $a }
                        $change = [pscustomobject]@{ ObjectId=$id; EmployeeId=$r.EmployeeId; DisplayName=$r.DisplayName; UserPrincipalName=$r.UserPrincipalName; Mail=$r.Mail; ChangeTypes=($types -join '; '); PreviousAccountEnabled=$a.AccountEnabled; AccountEnabled=$b.AccountEnabled; PreviousEmployeeId=$a.EmployeeId; PreviousSecurityQuestionsRegistered=$a.SecurityQuestionsRegistered; CurrentSecurityQuestionsRegistered=$b.SecurityQuestionsRegistered; PreviousReportLastUpdated=$a.RegistrationReportLastUpdated; CurrentReportLastUpdated=$b.RegistrationReportLastUpdated; ChangeDetectedDateTime=$now; PasswordLastSet=$b.PasswordLastSet; PasswordExpirationDate=$b.PasswordExpirationDate; DaysUntilExpiration=$b.DaysUntilExpiration; PasswordStatus=$b.PasswordStatus }
                        $changes.Add($change); if ($types.Contains('Newly reported registered')) { $newly.Add($change) }
                    }
                }
            }
            $cols = @('ObjectId','EmployeeId','DisplayName','UserPrincipalName','Mail','ChangeTypes','PreviousAccountEnabled','AccountEnabled','PreviousEmployeeId','PreviousSecurityQuestionsRegistered','CurrentSecurityQuestionsRegistered','PreviousReportLastUpdated','CurrentReportLastUpdated','ChangeDetectedDateTime','PasswordLastSet','PasswordExpirationDate','DaysUntilExpiration','PasswordStatus')
            Export-TrackingCsv $changes.ToArray() $cols (Join-Path $trackingDir 'Delta-AllChanges.csv')
            Export-TrackingCsv $newly.ToArray() $cols (Join-Path $trackingDir 'Delta-NewSecurityQuestionsRegistrations.csv')
            $curStores = Get-TrackingStores $results
            $oldStores = Get-TrackingStores @($old.Values)
            $newStores = @{}; foreach ($r in $newly) { $k = [string]$r.EmployeeId; $newStores[$k] = 1 + [int]$newStores[$k] }
            $storeDelta = @(foreach ($k in @($curStores.Keys) + @($oldStores.Keys | Where-Object { -not $curStores.ContainsKey($_) })) {
                $c = $curStores[$k]; $o = $oldStores[$k]
                $cr = if ($c.Enabled) { 100*$c.Registered/$c.Enabled } else { $null }
                $pr = if ($o.Enabled) { 100*$o.Registered/$o.Enabled } else { $null }
                [pscustomobject]@{ EmployeeId=$k; PreviousMembers=if($prior){[int]$o.Total}; CurrentMembers=[int]$c.Total; PreviousEnabled=if($prior){[int]$o.Enabled}; CurrentEnabled=[int]$c.Enabled; PreviousRate=$pr; CurrentRate=$cr; ChangePercentagePoints=if($null -ne $cr -and $null -ne $pr){[math]::Round($cr-$pr,2)}; NewlyReported=if($prior){[int]$newStores[$k]}; CurrentFollowUp=([int]$c.Enabled-[int]$c.Registered) }
            })
            Export-TrackingCsv $storeDelta @('EmployeeId','PreviousMembers','CurrentMembers','PreviousEnabled','CurrentEnabled','PreviousRate','CurrentRate','ChangePercentagePoints','NewlyReported','CurrentFollowUp') (Join-Path $trackingDir 'Delta-ByStore.csv')
            $enabled = @($results | Where-Object AccountEnabled -eq $true); $registered = @($enabled | Where-Object SecurityQuestionsRegistered -eq $true).Count
            $historyRow = [pscustomobject]@{ DateTime=$now; Enabled=$enabled.Count; Registered=$registered; Rate=if($enabled.Count){100*$registered/$enabled.Count}; NewlyReported=if($prior){$newly.Count}; NoQuestionsExpired=if($ldapAvailable){@($enabled | Where-Object { $_.RegistrationRecordFound -and $_.SecurityQuestionsRegistered -eq $false -and $_.PasswordStatus -eq 'Expired' }).Count}; PasswordAvailable=$ldapAvailable }
            if ($prior) {
                Write-SummaryLine 'Previous snapshot' $prior.DateTime
                Write-SummaryLine 'Newly reported registrations' (Format-Count $newly.Count)
                Write-SummaryLine 'Net enabled registered change' ([string]($registered-$prior.Summary.Registered))
                Write-SummaryLine 'Previous reported rate' ('{0:N2}%' -f $prior.Summary.Rate)
                foreach ($type in @('Registration no longer reported','New group member','Removed group member','Account enabled','Account disabled','Store assignment changed','Password changed','Password newly expired','Entered 14-day follow-up','Exited 14-day follow-up','Registration record recovered','Registration record lost')) {
                    if (-not $passwordComparable -and $type -match 'Password|follow-up') { Write-SummaryLine $type 'N/A'; continue }
                    Write-SummaryLine $type (Format-Count @($changes | Where-Object { ($_.ChangeTypes -split '; ') -contains $type }).Count)
                }
            } else { Write-Host 'First successful run: baseline only; no registration transitions inferred.' }
            Write-SummaryLine 'Current reported rate' ('{0:N2}%' -f $historyRow.Rate)
            $pendingSnapshot = @{ DateTime=$now; Rows=$results; RegistrationCount=$registrations.Count; Matched=$matched; PasswordAvailable=$ldapAvailable; LdapScope=($LdapSearchBases -join ';'); Summary=$historyRow; History=@($prior.History | Where-Object { $null -ne $_ }) + @($historyRow) }
            Write-Host 'Delta registration events are reported changes, not verified registration dates.'
        }
    }
    $watch.Stop(); $timings['Diagnostics and delta tracking'] = $watch.Elapsed

    # End console capture before the Performance heading.
    if ($transcriptActive) {
        Stop-Transcript | Out-Null
        $transcriptActive = $false
        $transcriptLines = @(Get-Content -LiteralPath $consoleTranscript -Encoding UTF8)
        $startIndex = -1
        for ($i = 0; $i -lt $transcriptLines.Count; $i++) {
            if ($transcriptLines[$i] -match '^Checking group members\.\.\.\s*$') { $startIndex = $i; break }
        }
        if ($startIndex -lt 0) {
            Write-Warning 'Console transcript did not contain the expected Checking group members marker; TXT summary was not exported.'
        } else {
            $endIndex = $transcriptLines.Count - 1
            for ($i = $startIndex; $i -lt $transcriptLines.Count; $i++) {
                if ($transcriptLines[$i] -match '^\*{10,}' -or $transcriptLines[$i] -match '^PowerShell transcript end') { $endIndex = $i - 1; break }
            }
            if ($endIndex -ge $startIndex) {
                $transcriptLines[$startIndex..$endIndex] | Set-Content -LiteralPath $consoleTextFile -Encoding utf8
            }
        }
        Remove-Item -LiteralPath $consoleTranscript -Force -ErrorAction SilentlyContinue
    }

    if ($pendingSnapshot) {
        $historyPath = (Join-Path $trackingDir 'RegistrationHistory.csv')
        # Normalize only the stakeholder CSV; retain original snapshot values.
        $historyExport = @(foreach ($row in $pendingSnapshot.History) {
            $culture = [Globalization.CultureInfo]::InvariantCulture
            $value = $row.DateTime
            if ($value -is [DateTimeOffset]) {
                $localTime = $value.ToLocalTime()
            } elseif ($value -is [datetime]) {
                $localTime = $value.ToLocalTime()
            } else {
                # Explicit offsets are honored; legacy offset-free values are local.
                $localTime = [DateTimeOffset]::Parse([string]$value, $culture, [Globalization.DateTimeStyles]::AssumeLocal).ToLocalTime()
            }
            [pscustomobject]@{
                DateTime = $localTime.ToString('yyyy-MM-dd HH:mm:ss', $culture)
                Enabled = $row.Enabled
                Registered = $row.Registered
                Rate = if ($null -ne $row.Rate -and [string]$row.Rate -ne '') { ([double]$row.Rate).ToString('F2', $culture) }
                NewlyReported = $row.NewlyReported
                NoQuestionsExpired = $row.NoQuestionsExpired
                PasswordAvailable = $row.PasswordAvailable
            }
        })
        $historyExport | Export-Csv -LiteralPath $historyPath -Encoding utf8
        $tempSnapshot = "$snapshotPath.$([guid]::NewGuid().ToString('N')).tmp"
        $pendingSnapshot | ConvertTo-Json -Depth 8 -Compress | Set-Content -LiteralPath $tempSnapshot -Encoding utf8
        if (Test-Path -LiteralPath $snapshotPath) { [IO.File]::Replace($tempSnapshot, $snapshotPath, (Join-Path $snapshotDir 'Previous.json')) }
        else { [IO.File]::Move($tempSnapshot, $snapshotPath) }
        Write-Host "Tracking reports: $trackingDir" -ForegroundColor Cyan
    }
    Write-Host "`nPerformance`n=========== " -ForegroundColor Cyan
    foreach ($name in $timings.Keys) { Write-Host ('{0,-43}: {1,12}' -f $name, $timings[$name].ToString('hh\:mm\:ss\.fff')) }
    Write-Host ('{0,-43}: {1,12}' -f 'Total elapsed', $overall.Elapsed.ToString('hh\:mm\:ss\.fff'))
    Write-Host "`nUser report: $outputCsv" -ForegroundColor Cyan
    Write-Host "Registration review: $reviewCsv" -ForegroundColor Cyan
    Write-Host "EmployeeId report: $storeCsv" -ForegroundColor Cyan
    Write-Host "14-day outreach list: $expiring14Csv" -ForegroundColor Cyan
    if (Test-Path -LiteralPath $consoleTextFile) { Write-Host "Console summary: $consoleTextFile" -ForegroundColor Cyan }
} catch {
    if ($transcriptActive) {
        Stop-Transcript -ErrorAction SilentlyContinue | Out-Null
        $transcriptActive = $false
    }
    Write-Error ('Report failed: {0}' -f $_.Exception.Message)
    throw
} finally {
    if ($consoleTranscript -and (Test-Path -LiteralPath $consoleTranscript)) {
        Remove-Item -LiteralPath $consoleTranscript -Force -ErrorAction SilentlyContinue
    }
}
