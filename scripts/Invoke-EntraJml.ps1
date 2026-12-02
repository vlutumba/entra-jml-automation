<#
.SYNOPSIS
    Applies Joiner-Mover-Leaver identity changes to Microsoft Entra ID.

.DESCRIPTION
    Reads a CSV of identity lifecycle changes and applies them to Entra ID through
    the Microsoft Graph PowerShell SDK.

    Every operation is logged. Use -WhatIf to preview the entire run without
    writing anything to the tenant.

.PARAMETER CsvPath
    Path to the change file. See data/sample-changes.csv for the schema.

.PARAMETER LogDirectory
    Where the run log and CSV report are written. Defaults to ./logs.

.PARAMETER UsageLocation
    Two letter country code applied to new users. Defaults to US.

.PARAMETER SkipConnection
    Skips Connect-MgGraph. Useful when you already have a Graph session.

.EXAMPLE
    .\Invoke-EntraJml.ps1 -CsvPath ..\data\sample-changes.csv -WhatIf

.EXAMPLE
    .\Invoke-EntraJml.ps1 -CsvPath ..\data\sample-changes.csv

.NOTES
    Portfolio project. Test against a developer tenant only.
#>

[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
param(
    [Parameter(Mandatory = $true, Position = 0)]
    [ValidateScript({ Test-Path -Path $_ -PathType Leaf })]
    [string]$CsvPath,

    [string]$LogDirectory = (Join-Path -Path (Get-Location) -ChildPath 'logs'),

    [string]$UsageLocation = 'US',

    [switch]$SkipConnection
)

$ErrorActionPreference = 'Stop'

# -WhatIf and -Confirm both funnel through here so the checks below stay honest.
$script:DryRun = [bool]$WhatIfPreference

if (-not (Test-Path -Path $LogDirectory)) {
    New-Item -ItemType Directory -Path $LogDirectory -Force | Out-Null
}

$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$script:LogFile = Join-Path -Path $LogDirectory -ChildPath "jml-$stamp.log"
$script:ReportFile = Join-Path -Path $LogDirectory -ChildPath "report-$stamp.csv"
$script:Results = [System.Collections.Generic.List[object]]::new()
$script:GroupCache = @{}

function Write-JmlLog {
    param(
        [Parameter(Mandatory = $true)][string]$Message,
        [ValidateSet('INFO', 'WARN', 'ERROR', 'DRY')][string]$Level = 'INFO'
    )

    $line = '{0} [{1}] {2}' -f (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'), $Level, $Message
    Add-Content -Path $script:LogFile -Value $line

    switch ($Level) {
        'ERROR' { Write-Host $line -ForegroundColor Red }
        'WARN' { Write-Host $line -ForegroundColor Yellow }
        'DRY' { Write-Host $line -ForegroundColor Cyan }
        default { Write-Host $line }
    }
}

function New-TempPassword {
    param([int]$Length = 20)

    $chars = 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnopqrstuvwxyz23456789!@#$%'.ToCharArray()
    $bytes = New-Object byte[] $Length
    [System.Security.Cryptography.RandomNumberGenerator]::Create().GetBytes($bytes)
    return (-join ($bytes | ForEach-Object { $chars[$_ % $chars.Length] }))
}

function Get-JmlUserId {
    param([Parameter(Mandatory = $true)][string]$Upn)

    $user = Get-MgUser -Filter "userPrincipalName eq '$($Upn -replace "'", "''")'" -Property Id, UserPrincipalName -ErrorAction SilentlyContinue
    if (-not $user) { return $null }
    return @($user)[0].Id
}

function Get-JmlGroupId {
    param([Parameter(Mandatory = $true)][string]$DisplayName)

    if ($script:GroupCache.ContainsKey($DisplayName)) {
        return $script:GroupCache[$DisplayName]
    }

    $safe = $DisplayName -replace "'", "''"
    $group = Get-MgGroup -Filter "displayName eq '$safe'" -Property Id, DisplayName -ErrorAction SilentlyContinue

    if (-not $group) { throw "Group '$DisplayName' was not found in the tenant." }
    if (@($group).Count -gt 1) { throw "More than one group is named '$DisplayName'. Rename or pass an ID instead." }

    $script:GroupCache[$DisplayName] = @($group)[0].Id
    return $script:GroupCache[$DisplayName]
}

function Split-JmlList {
    param([string]$Value)

    if ([string]::IsNullOrWhiteSpace($Value)) { return @() }
    return @($Value -split ';' | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' })
}

function New-JmlUser {
    param([Parameter(Mandatory = $true)]$Row)

    if ($script:DryRun) {
        Write-JmlLog "[DRY RUN] Would create user $($Row.UserPrincipalName)" 'DRY'
        return $null
    }

    $body = @{
        accountEnabled    = $true
        displayName       = $Row.DisplayName
        mailNickname      = ($Row.UserPrincipalName -split '@')[0]
        userPrincipalName = $Row.UserPrincipalName
        usageLocation     = $UsageLocation
        passwordProfile   = @{
            ForceChangePasswordNextSignIn = $true
            Password                      = (New-TempPassword)
        }
    }

    foreach ($key in @('Department', 'JobTitle')) {
        if (-not [string]::IsNullOrWhiteSpace($Row.$key)) { $body[$key.ToLower()] = $Row.$key }
    }

    $user = New-MgUser -BodyParameter $body
    Write-JmlLog "Created user $($user.UserPrincipalName)"
    return $user.Id
}

function Update-JmlUser {
    param(
        [Parameter(Mandatory = $true)][string]$UserId,
        [Parameter(Mandatory = $true)][string]$Upn,
        [Parameter(Mandatory = $true)]$Row
    )

    $body = @{}
    foreach ($key in @('Department', 'JobTitle')) {
        if (-not [string]::IsNullOrWhiteSpace($Row.$key)) { $body[$key.ToLower()] = $Row.$key }
    }

    if ($body.Count -eq 0) { return }

    if ($script:DryRun) {
        Write-JmlLog "[DRY RUN] Would update $Upn attributes: $($body.Keys -join ', ')" 'DRY'
        return
    }

    Update-MgUser -UserId $UserId -BodyParameter $body
    Write-JmlLog "Updated $Upn attributes: $($body.Keys -join ', ')"
}

function Set-JmlManager {
    param(
        [Parameter(Mandatory = $true)][string]$UserId,
        [Parameter(Mandatory = $true)][string]$Upn,
        [string]$ManagerUpn
    )

    if ([string]::IsNullOrWhiteSpace($ManagerUpn)) { return }

    $managerId = Get-JmlUserId -Upn $ManagerUpn
    if (-not $managerId) { throw "Manager '$ManagerUpn' was not found in the tenant." }

    if ($script:DryRun) {
        Write-JmlLog "[DRY RUN] Would set manager of $Upn to $ManagerUpn" 'DRY'
        return
    }

    Set-MgUserManagerByRef -UserId $UserId -BodyParameter @{ '@odata.id' = "https://graph.microsoft.com/v1.0/users/$managerId" }
    Write-JmlLog "Set manager of $Upn to $ManagerUpn"
}

function Add-JmlGroupMember {
    param(
        [Parameter(Mandatory = $true)][string]$UserId,
        [Parameter(Mandatory = $true)][string]$Upn,
        [Parameter(Mandatory = $true)][string]$GroupName
    )

    $groupId = Get-JmlGroupId -DisplayName $GroupName

    $membership = Get-MgUserMemberOf -UserId $UserId -All -ErrorAction SilentlyContinue |
        Where-Object { $_.Id -eq $groupId }

    if ($membership) {
        Write-JmlLog "$Upn is already a member of $GroupName, skipping"
        return
    }

    if ($script:DryRun) {
        Write-JmlLog "[DRY RUN] Would add $Upn to $GroupName" 'DRY'
        return
    }

    New-MgGroupMember -GroupId $groupId -DirectoryObjectId $UserId
    Write-JmlLog "Added $Upn to $GroupName"
}

function Remove-JmlGroupMember {
    param(
        [Parameter(Mandatory = $true)][string]$UserId,
        [Parameter(Mandatory = $true)][string]$Upn,
        [Parameter(Mandatory = $true)][string]$GroupName
    )

    $groupId = Get-JmlGroupId -DisplayName $GroupName

    $membership = Get-MgUserMemberOf -UserId $UserId -All -ErrorAction SilentlyContinue |
        Where-Object { $_.Id -eq $groupId }

    if (-not $membership) {
        Write-JmlLog "$Upn is not a member of $GroupName, skipping"
        return
    }

    if ($script:DryRun) {
        Write-JmlLog "[DRY RUN] Would remove $Upn from $GroupName" 'DRY'
        return
    }

    Remove-MgGroupMemberByRef -GroupId $groupId -DirectoryObjectId $UserId
    Write-JmlLog "Removed $Upn from $GroupName"
}

function Disable-JmlUser {
    param(
        [Parameter(Mandatory = $true)][string]$UserId,
        [Parameter(Mandatory = $true)][string]$Upn
    )

    if ($script:DryRun) {
        Write-JmlLog "[DRY RUN] Would revoke sessions and disable $Upn" 'DRY'
        return
    }

    Revoke-MgUserSignInSession -UserId $UserId
    Update-MgUser -UserId $UserId -BodyParameter @{ accountEnabled = $false }
    Write-JmlLog "Revoked sessions and disabled $Upn"
}

function Invoke-JmlRow {
    param([Parameter(Mandatory = $true)]$Row)

    $action = $Row.Action.Trim()
    $upn = $Row.UserPrincipalName.Trim()
    $userId = Get-JmlUserId -Upn $upn

    switch ($action) {

        'Joiner' {
            if ($userId) {
                Write-JmlLog "$upn already exists, treating as a mover" 'WARN'
                $userId = $userId
            }
            else {
                $userId = New-JmlUser -Row $Row
            }

            if ($userId) {
                Set-JmlManager -UserId $userId -Upn $upn -ManagerUpn $Row.ManagerUpn
                foreach ($group in (Split-JmlList -Value $Row.AddGroups)) {
                    Add-JmlGroupMember -UserId $userId -Upn $upn -GroupName $group
                }
            }
            elseif ($script:DryRun) {
                Write-JmlLog "[DRY RUN] Would then assign manager and groups to $upn" 'DRY'
            }
        }

        'Mover' {
            if (-not $userId) { throw "Cannot move $upn, the user does not exist." }

            Update-JmlUser -UserId $userId -Upn $upn -Row $Row
            Set-JmlManager -UserId $userId -Upn $upn -ManagerUpn $Row.ManagerUpn

            foreach ($group in (Split-JmlList -Value $Row.RemoveGroups)) {
                Remove-JmlGroupMember -UserId $userId -Upn $upn -GroupName $group
            }
            foreach ($group in (Split-JmlList -Value $Row.AddGroups)) {
                Add-JmlGroupMember -UserId $userId -Upn $upn -GroupName $group
            }
        }

        'Leaver' {
            if (-not $userId) { throw "Cannot process leaver $upn, the user does not exist." }

            Disable-JmlUser -UserId $userId -Upn $upn

            $current = Get-MgUserMemberOf -UserId $userId -All -ErrorAction SilentlyContinue |
                Where-Object { $_.AdditionalProperties['@odata.type'] -eq '#microsoft.graph.group' }

            foreach ($group in $current) {
                Remove-JmlGroupMember -UserId $userId -Upn $upn -GroupName $group.AdditionalProperties['displayName']
            }
        }

        default { throw "Unknown Action '$action'. Expected Joiner, Mover or Leaver." }
    }
}

if (-not $SkipConnection) {
    Write-JmlLog 'Connecting to Microsoft Graph. Sign in when prompted.'
    Connect-MgGraph -Scopes 'User.ReadWrite.All', 'Group.ReadWrite.All', 'Directory.ReadWrite.All' -NoWelcome
}

$rows = @(Import-Csv -Path $CsvPath)
Write-JmlLog ("Loaded {0} row(s) from {1}" -f $rows.Count, $CsvPath)

if ($script:DryRun) {
    Write-JmlLog 'DRY RUN enabled. No changes will be written to Entra ID.' 'WARN'
}

foreach ($row in $rows) {
    $result = [pscustomobject]@{
        Action            = $row.Action
        UserPrincipalName = $row.UserPrincipalName
        Status            = 'OK'
        Error             = ''
    }

    try {
        Write-JmlLog ("--- {0}: {1}" -f $row.Action, $row.UserPrincipalName)
        Invoke-JmlRow -Row $row
    }
    catch {
        $result.Status = 'FAILED'
        $result.Error = $_.Exception.Message
        Write-JmlLog ("{0}: {1}" -f $row.UserPrincipalName, $_.Exception.Message) 'ERROR'
    }

    $script:Results.Add($result)
}

$script:Results | Export-Csv -Path $script:ReportFile -NoTypeInformation

$failed = @($script:Results | Where-Object { $_.Status -eq 'FAILED' }).Count
$ok = $script:Results.Count - $failed

Write-JmlLog ("Run complete. {0} succeeded, {1} failed." -f $ok, $failed)
Write-JmlLog "Log: $script:LogFile"
Write-JmlLog "Report: $script:ReportFile"

if ($failed -gt 0) { exit 1 }
