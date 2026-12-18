# This Sample Code is provided for the purpose of illustration only and is not intended to be used
# in a production environment. THIS SAMPLE CODE AND ANY RELATED INFORMATION ARE PROVIDED "AS IS"
# WITHOUT WARRANTY OF ANY KIND, EITHER EXPRESSED OR IMPLIED, INCLUDING BUT NOT LIMITED TO THE IMPLIED
# WARRANTIES OF MERCHANTABILITY AND/OR FITNESS FOR A PARTICULAR PURPOSE. We grant You a nonexclusive,
# royalty-free right to use and modify the Sample Code and to reproduce and distribute the object code
# form of the Sample Code, provided that You agree: (i) to not use Our name, logo, or trademarks to
# market Your software product in which the Sample Code is embedded; (ii) to include a valid copyright
# notice on Your software product in which the Sample Code is embedded; and (iii) to indemnify, hold
# harmless, and defend Us and Our suppliers from and against any claims or lawsuits, including attorneys’
# fees, that arise or result from the use or distribution of the Sample Code.
 
# This sample script is not supported under any Microsoft standard support program or service.
# The sample script is provided AS IS without warranty of any kind. Microsoft further disclaims
# all implied warranties including, without limitation, any implied warranties of merchantability
# or of fitness for a particular purpose. The entire risk arising out of the use or performance of
# the sample scripts and documentation remains with you. In no event shall Microsoft, its authors,
# or anyone else involved in the creation, production, or delivery of the scripts be liable for any
# damages whatsoever (including, without limitation, damages for loss of business profits, business
# interruption, loss of business information, or other pecuniary loss) arising out of the use of or
# inability to use the sample scripts or documentation, even if Microsoft has been advised of the possibility of such damages.


<#
.SYNOPSIS
    Creates an Active Directory Group Inventory and Hygiene Report.
 
.DESCRIPTION
    Collects inventory, ownership, membership, and hygiene information for
    every Active Directory group.
 
    Each group receives a hygiene score based on:
        No members             +40
        No description         +15
        No ManagedBy           +15
        Not modified in 2 years +20
        Member count equals 1  +10
        Disabled owner account +10
        Nested nowhere         +15
 
    Classifications:
        0-24   Active
        25-49  Review
        50-74  Stale
        75+    High Retirement Candidate
 
    The report contains these worksheets:
        Executive Summary
        All Groups
        Retirement Candidates
        Groups Missing Owner
        Groups Missing Description
        Empty Groups
        Groups Nested Nowhere
        Largest Groups
 
.PARAMETER OutputPath
    Full path of the .xlsx report. Default: AD-Group-Hygiene-Report.xlsx in the
    current folder. An existing file at this path is deleted and replaced.

.PARAMETER LargestGroupCount
    Number of groups listed on the Largest Groups worksheet (1-1000).

.PARAMETER Scope
    AllGroups (default) or MailEnabledOnly (groups with a mail or
    proxyAddresses value).

.PARAMETER SearchBase
    Distinguished name of an OU to limit the search. Blank = entire domain.

.PARAMETER Server
    Domain controller to query. Blank = automatic.

.PARAMETER CheckLastMemberChange
    Reads replication metadata to find when the member attribute last changed.
    More meaningful than WhenChanged, but slower (one query per group).

.PARAMETER ExcludeNamePattern
    Wildcard patterns for group names to leave out of the report.

.PARAMETER NoPrompt
    Skips the interactive menu and runs with the parameter values supplied.

.EXAMPLE
    .\code1.ps1
    Shows the menu so settings can be reviewed before running.

.EXAMPLE
    .\code1.ps1 -NoPrompt -Scope MailEnabledOnly -CheckLastMemberChange $true
    Runs without the menu against mail-enabled groups only.

.NOTES
    Requirements:
        ActiveDirectory PowerShell module
        ImportExcel PowerShell module
          Install ImportExcel if needed:
 
            Install-Module ImportExcel -Scope CurrentUser
 
    MemberCount represents direct members of the group.
    MemberOfCount represents the number of groups into which the group
    is directly nested.
 
    The report identifies review candidates. It does not determine whether
    a group is actively being used to grant access to a resource.
    When run without -NoPrompt, a menu is shown:
        1) Script parameters  - review and change settings
        2) Run script         - run the report with the current settings
    Use -NoPrompt to run without the menu (for example, scheduled runs).
    
  
#>
 
[CmdletBinding()]
param(
    # Where the Excel report is saved. An existing file is replaced.
    [string]$OutputPath = (Join-Path $PWD 'AD-Group-Hygiene-Report.xlsx'),
 
    # How many groups appear on the Largest Groups worksheet.
    [ValidateRange(1, 1000)]
    [int]$LargestGroupCount = 100,
    # AllGroups, or MailEnabledOnly (groups with mail or proxyAddresses).
    [ValidateSet('AllGroups', 'MailEnabledOnly')]
    [string]$Scope = 'AllGroups',

    # Optional OU distinguished name to limit the search.
    [string]$SearchBase,

    # Optional domain controller to query.
    [string]$Server,

    # Read replication metadata for the last member change (slower).
    [bool]$CheckLastMemberChange = $false,

    # Group name patterns to exclude (wildcards allowed).
    [string[]]$ExcludeNamePattern = @(),

    # Skip the interactive menu (for scheduled or unattended runs).
    [switch]$NoPrompt
)
 
# Strict mode catches typos and uninitialized variables. Stop on any error.
Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
 
# ---------------------------------------------------------------------------
# Validate required modules
# ---------------------------------------------------------------------------
 
# Fail early with a clear message if a required module is missing.
if (-not (Get-Module -ListAvailable -Name ActiveDirectory)) {
    throw 'The ActiveDirectory PowerShell module is required but is not installed.'
}
 
if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
    throw @'
The ImportExcel PowerShell module is required but is not installed.
 
Install it for the current user with:
 
Install-Module ImportExcel -Scope CurrentUser
'@
}
 
Import-Module ActiveDirectory -ErrorAction Stop
Import-Module ImportExcel -ErrorAction Stop

# ---------------------------------------------------------------------------
# Interactive menu
# ---------------------------------------------------------------------------

# The menu runs unless -NoPrompt is used.
#   Option 1 changes settings for this run. Option 2 starts the report.
if (-not $NoPrompt) {
    $RunReport = $false

    while (-not $RunReport) {
        Write-Host ''
        Write-Host 'AD Group Inventory and Hygiene Report' -ForegroundColor Cyan
        Write-Host '  1) Script parameters'
        Write-Host '  2) Run script'
        Write-Host '  Q) Quit'
        Write-Host ''

        $MenuChoice = (Read-Host 'Select an option').Trim()

        if ($MenuChoice -eq '1') {
            $InSettings = $true

            # Settings screen. Changes here apply to this run only.
            while ($InSettings) {
                Write-Host ''
                Write-Host 'Script parameters' -ForegroundColor Cyan
                Write-Host ("  1.1  Output path               : {0}" -f $OutputPath)
                Write-Host ("  1.2  Scope                     : {0}" -f $Scope)
                Write-Host ("  1.3  Search base (OU DN)       : {0}" -f $(if ($SearchBase) { $SearchBase } else { '(entire domain)' }))
                Write-Host ("  1.4  Domain controller         : {0}" -f $(if ($Server) { $Server } else { '(auto)' }))
                Write-Host ("  1.5  Largest group count       : {0}" -f $LargestGroupCount)
                Write-Host ("  1.6  Check last member change  : {0}" -f $CheckLastMemberChange)
                Write-Host ("  1.7  Exclude name patterns     : {0}" -f $(if ($ExcludeNamePattern.Count -gt 0) { $ExcludeNamePattern -join ', ' } else { '(none)' }))
                Write-Host '  B    Back'
                Write-Host ''

                $SettingChoice = (Read-Host 'Enter a setting number (for example 1.2) or B').Trim()

                if ($SettingChoice -eq '1.1') {
                    $Value = (Read-Host 'Output path (.xlsx)').Trim()

                    if (-not [string]::IsNullOrWhiteSpace($Value)) {
                        $OutputPath = $Value
                    }
                }
                elseif ($SettingChoice -eq '1.2') {
                    $Value = (Read-Host 'Scope: 1 = All groups, 2 = Mail-enabled groups only').Trim()

                    if ($Value -eq '1') {
                        $Scope = 'AllGroups'
                    }
                    elseif ($Value -eq '2') {
                        $Scope = 'MailEnabledOnly'
                    }
                    else {
                        Write-Host 'Enter 1 or 2.' -ForegroundColor Yellow
                    }
                }
                elseif ($SettingChoice -eq '1.3') {
                    $SearchBase = (Read-Host 'Search base DN (blank = entire domain)').Trim()
                }
                elseif ($SettingChoice -eq '1.4') {
                    $Server = (Read-Host 'Domain controller (blank = auto)').Trim()
                }
                elseif ($SettingChoice -eq '1.5') {
                    $Value = (Read-Host 'Largest group count (1-1000)').Trim()
                    $ParsedValue = 0

                    if ([int]::TryParse($Value, [ref]$ParsedValue) -and
                        $ParsedValue -ge 1 -and
                        $ParsedValue -le 1000) {

                        $LargestGroupCount = $ParsedValue
                    }
                    else {
                        Write-Host 'Enter a whole number from 1 to 1000.' -ForegroundColor Yellow
                    }
                }
                elseif ($SettingChoice -eq '1.6') {
                    $Value = (Read-Host 'Check last member change from replication metadata? (Y/N). Slower on large domains').Trim()

                    if ($Value -match '^[Yy]') {
                        $CheckLastMemberChange = $true
                    }
                    elseif ($Value -match '^[Nn]') {
                        $CheckLastMemberChange = $false
                    }
                    else {
                        Write-Host 'Enter Y or N.' -ForegroundColor Yellow
                    }
                }
                elseif ($SettingChoice -eq '1.7') {
                    $Value = (Read-Host 'Name patterns to exclude, comma-separated, wildcards allowed (blank = clear)').Trim()

                    $ExcludeNamePattern = @(
                        $Value -split ',' |
                            ForEach-Object { $_.Trim() } |
                            Where-Object { $_ }
                    )
                }
                elseif ($SettingChoice -match '^[Bb]$') {
                    $InSettings = $false
                }
                else {
                    Write-Host 'Enter a setting number such as 1.2, or B.' -ForegroundColor Yellow
                }
            }
        }
        elseif ($MenuChoice -eq '2') {
            $RunReport = $true
        }
        elseif ($MenuChoice -match '^[Qq]$') {
            Write-Host 'Cancelled.'
            return
        }
        else {
            Write-Host 'Enter 1, 2 or Q.' -ForegroundColor Yellow
        }
    }
}
 
 
# ---------------------------------------------------------------------------
# Prepare the output location
# ---------------------------------------------------------------------------
 
# Expand variables such as %USERPROFILE% and make sure the file ends in .xlsx.
$OutputPath = [Environment]::ExpandEnvironmentVariables($OutputPath)
 
if ([System.IO.Path]::GetExtension($OutputPath) -ne '.xlsx') {
    $OutputPath = "$OutputPath.xlsx"
}
 
# If only a file name was given, save it in the current folder.
$OutputFolder = Split-Path -Path $OutputPath -Parent
 
if ([string]::IsNullOrWhiteSpace($OutputFolder)) {
    $OutputFolder = $PWD.Path
    $OutputPath = Join-Path $OutputFolder (Split-Path $OutputPath -Leaf)
}
 
if (-not (Test-Path -LiteralPath $OutputFolder)) {
    New-Item -Path $OutputFolder -ItemType Directory -Force | Out-Null
}
 
# NOTE: an existing report at this path is deleted so the new file starts clean.
if (Test-Path -LiteralPath $OutputPath) {
    Remove-Item -LiteralPath $OutputPath -Force
}
 
# ---------------------------------------------------------------------------
# Supporting functions
# ---------------------------------------------------------------------------
 
<#
.SYNOPSIS
    Resolves a group's ManagedBy value to owner details.
.DESCRIPTION
    Returns ManagedByName, ManagedBySamAccountName and OwnerEnabled.
    OwnerEnabled is $true or $false for user owners, and $null when there is no
    owner, the owner is not a user (for example a group or contact), or the
    lookup failed. ManagedByName is '(Unresolved)' when the lookup failed.
#>
function Get-OwnerInformation {
    [CmdletBinding()]
    param(
        [AllowNull()]
        [AllowEmptyString()]
        [string]$ManagedBy
    )
 
    if ([string]::IsNullOrWhiteSpace($ManagedBy)){
        return [pscustomobject]@{
            ManagedByName           = ''
            ManagedBySamAccountName = ''
            OwnerEnabled            = $null
        }
    }
 
    # Look up the owner object. It can be a user, group or contact.
    try {
        $Owner = Get-ADObject `
            -Identity $ManagedBy `
            -Properties DisplayName, SamAccountName, ObjectClass, UserAccountControl `
            -ErrorAction Stop
 
       
        $OwnerName = [string]$Owner.DisplayName
 
        if ([string]::IsNullOrWhiteSpace($OwnerName)) {
            $OwnerName = [string]$Owner.Name
        }
 
        $OwnerSamAccountName = [string]$Owner.SamAccountName
        $OwnerEnabled = $null
 
        if ([string]$Owner.ObjectClass -eq 'user') {
            $UserAccountControl = [int]$Owner.UserAccountControl
 
            # ACCOUNTDISABLE flag is hexadecimal 0x0002.
            $OwnerEnabled = (($UserAccountControl -band 2) -eq 0)
        }
 
        return [pscustomobject]@{
            ManagedByName           = $OwnerName
            ManagedBySamAccountName = $OwnerSamAccountName
            OwnerEnabled            = $OwnerEnabled
        }
    }
    catch {
        # The owner could not be read (deleted object, permissions or DC issue).
        return [pscustomobject]@{
            ManagedByName           = '(Unresolved)'
            ManagedBySamAccountName = ''
            OwnerEnabled            = $null
        }
    }
}
 
<#
.SYNOPSIS
    Converts a hygiene score to a classification.
.DESCRIPTION
    0-24 Active, 25-49 Review, 50-74 Stale, 75+ High Retirement Candidate.
    The score is a review aid, not proof that a group is unused.
#>
function Get-HygieneClassification {
    [CmdletBinding()]
    param(
        [int]$Score
    )
 
    if ($Score -ge 75) {
        return 'High Retirement Candidate'
    }
 
    if ($Score -ge 50) {
        return 'Stale'
    }
 
    if ($Score -ge 25) {
        return 'Review'
    }
 
    return 'Active'
}
 
<#
.SYNOPSIS
    Prepares worksheet rows for export.
.DESCRIPTION
    Returns the data limited to the requested headers (this sets column order).
    If there is no data, returns one 'No results found' row so the worksheet
    still has its headers.
#>
function Get-WorksheetRows {
    [CmdletBinding()]
    param(
        [object[]]$Data,
 
        [string[]]$Headers
    )
 
    if ($Data -and $Data.Count -gt 0) {
        return @($Data | Select-Object -Property $Headers)
    }
 
    $Placeholder = [ordered]@{}
 
    foreach ($Header in $Headers) {
        $Placeholder[$Header] = ''
    }
 
    $Placeholder[$Headers[0]] = 'No results found'
 
    return @([pscustomobject]$Placeholder)
}
 
<#
.SYNOPSIS
    Writes one worksheet to the report workbook.
.DESCRIPTION
    The first worksheet (-FirstWorksheet) creates the file. Later calls append.
    Each sheet gets a table style, filter, frozen header row and bold header.
#>
function Export-ReportWorksheet {
    [CmdletBinding()]
    param(
        [string]$Path,
 
        [string]$WorksheetName,
 
        [string]$TableName,
 
        [object[]]$Data,
 
        [string[]]$Headers,
 
        [switch]$FirstWorksheet
    )
 
    $Rows = Get-WorksheetRows -Data $Data -Headers $Headers
 
    $ExportParameters = @{
        Path          = $Path
        WorksheetName = $WorksheetName
        TableName     = $TableName
        TableStyle    = 'Medium2'
        AutoSize      = $true
        AutoFilter    = $true
        FreezeTopRow  = $true
        BoldTopRow    = $true
    }
 
    if (-not $FirstWorksheet) {
        $ExportParameters['Append'] = $true
    }
 
    $Rows | Export-Excel @ExportParameters
}
 
# ---------------------------------------------------------------------------
# Retrieve all AD groups
# ---------------------------------------------------------------------------
 
Write-Host 'Retrieving Active Directory groups...' -ForegroundColor Cyan
 
 
# Build the group query from the selected settings.
$GroupQuery = @{
    Properties  = @(
        'Description', 'ManagedBy', 'Members', 'MemberOf',
        'WhenCreated', 'WhenChanged', 'GroupScope', 'GroupCategory'
    )
    ErrorAction = 'Stop'
}

# Mail-enabled = has a mail or proxyAddresses value.
# NOTE: adjust this filter if your environment defines mail-enabled groups differently.
if ($Scope -eq 'MailEnabledOnly') {
    $GroupQuery['LDAPFilter'] = '(&(objectCategory=group)(|(mail=*)(proxyAddresses=*)))'
}
else {
    $GroupQuery['Filter'] = '*'
}

if (-not [string]::IsNullOrWhiteSpace($SearchBase)) {
    $GroupQuery['SearchBase'] = $SearchBase
}

if (-not [string]::IsNullOrWhiteSpace($Server)) {
    $GroupQuery['Server'] = $Server
}

# Members and MemberOf return direct values only.
# NOTE: very large groups may return a truncated Members list (ADWS limit,
# 5000 by default), so MemberCount can be understated for those groups.
$Groups = @(Get-ADGroup @GroupQuery)

# Remove groups whose name matches an exclude pattern.
if ($ExcludeNamePattern.Count -gt 0) {
    $Groups = @(
        $Groups |
            Where-Object {
                $GroupName = $_.Name
                -not ($ExcludeNamePattern | Where-Object { $GroupName -like $_ })
            }
    )
}
 
Write-Host ("Found {0} Active Directory groups." -f $Groups.Count) `
    -ForegroundColor Cyan
 
# Cache owner lookups because one owner may manage many groups.
$OwnerCache = @{}
 
$CurrentDate = Get-Date
$TwoYearCutoff = $CurrentDate.AddYears(-2)
 
$Results = New-Object System.Collections.Generic.List[object]
 
$GroupNumber = 0

# Get-ADReplicationAttributeMetadata needs a specific DC: use the one provided or discover one.
$MetadataServer = $Server

if ($CheckLastMemberChange -and [string]::IsNullOrWhiteSpace($MetadataServer)) {
    $MetadataServer = [string]((Get-ADDomainController -Discover).HostName |
        Select-Object -First 1)
}
 
foreach ($Group in $Groups) {
    $GroupNumber++
 
    $PercentComplete = if ($Groups.Count -gt 0) {
        ($GroupNumber / $Groups.Count * 100)
    }
    else {
        100
    }
 
    Write-Progress `
        -Activity 'Building AD group hygiene inventory' `
        -Status ("Processing {0} of {1}: {2}" -f
            $GroupNumber,
            $Groups.Count,
            $Group.Name) `
        -PercentComplete $PercentComplete
 
    # Direct group membership only.
    $MemberCount = @($Group.Members).Count
    $HasMembers = ($MemberCount -gt 0)
    $OU = ($Group.DistinguishedName -replace '^CN=[^,]+,')
 
    # Number of parent groups into which this group is directly nested.
    $MemberOfCount = @($Group.MemberOf).Count

    # Last change to the member attribute (replication metadata).
    $LastMemberChange = $null

    if ($CheckLastMemberChange) {
        try {
            $MemberMetadata = @(
                Get-ADReplicationAttributeMetadata `
                    -Object $Group.DistinguishedName `
                    -Server $MetadataServer `
                    -ShowAllLinkedValues `
                    -ErrorAction Stop |
                    Where-Object { $_.AttributeName -eq 'member' }
            )

            if ($MemberMetadata.Count -gt 0) {
                $LastMemberChange = ($MemberMetadata |
                    Measure-Object -Property LastOriginatingChangeTime -Maximum).Maximum
            }
        }
        catch {
            Write-Warning ("Could not read member metadata for {0}: {1}" -f
                $Group.Name,
                $_.Exception.Message)
        }
    }
 
    # Resolve the owner. Results are cached so each owner is looked up once.
    $OwnerInformation = $null
 
    if ([string]::IsNullOrWhiteSpace($Group.ManagedBy)){
        $OwnerInformation = Get-OwnerInformation -ManagedBy ''
    }
    else {
        $OwnerKey = [string]$Group.ManagedBy
 
        if ($OwnerCache.ContainsKey($OwnerKey)) {
            $OwnerInformation = $OwnerCache[$OwnerKey]
        }
        else {
            $OwnerInformation = Get-OwnerInformation `
                -ManagedBy $OwnerKey
 
            $OwnerCache[$OwnerKey] = $OwnerInformation
        }
    }
 
    # Scoring. Each finding adds points and a text entry to Findings.
    # NOTE: the score is a review aid. It does not show whether a group grants access.
    $Score = 0
    $Findings = New-Object System.Collections.Generic.List[string]
 
    # No members: +40
    if ($MemberCount -eq 0) {
        $Score += 40
        $Findings.Add('No members')
    }
 
    # No description: +15
    if ([string]::IsNullOrWhiteSpace($Group.Description)){
        $Score += 15
        $Findings.Add('No description')
    }
 
    # No ManagedBy: +15
    if ([string]::IsNullOrWhiteSpace($Group.ManagedBy)) {
        $Score += 15
        $Findings.Add('No ManagedBy')
    }
    
    # Not modified in two years: +20
    $DaysSinceModified = if ($Group.WhenChanged) {
        ($currentDate - $Group.WhenChanged).Days
    }
    else {
        $null
    }
    if ($null -ne $Group.WhenChanged -and
        $Group.WhenChanged -le $TwoYearCutoff) {
 
        $Score += 20
        $Findings.Add('Not modified in 2 years')
    }
 
    # Member count equals one: +10
    if ($MemberCount -eq 1) {
        $Score += 10
        $Findings.Add('Member count equals 1')
    }
 
    # Disabled owner account: +10
    if ($OwnerInformation.OwnerEnabled -eq $false) {
        $Score += 10
        $Findings.Add('Disabled owner account')
    }
 
    # Group is not directly nested into another group: +15
    if ($MemberOfCount -eq 0) {
        $Score += 15
        $Findings.Add('Nested nowhere')
    }
 
    # Convert the score to a classification.
    $Classification = Get-HygieneClassification -Score $Score
 
    # Informational only (no score): the owner is a group or contact, so enabled state cannot be checked.
    if ($Group.ManagedBy -and $null -eq $OwnerInformation.OwnerEnabled -and $OwnerInformation.ManagedByName -ne '(Unresolved)') {
        $Findings.Add('Owner is not a user account')
}
 
    # One row per group. Worksheet column order comes from the header lists below.
    $Results.Add(
        [pscustomobject][ordered]@{
            Name                    = [string]$Group.Name
            SamAccountName          = [string]$Group.SamAccountName
            DistinguishedName       = [string]$Group.DistinguishedName
            OU                      = $OU
            Description             = [string]$Group.Description
            GroupScope              = [string]$Group.GroupScope
            GroupCategory           = [string]$Group.GroupCategory
            ManagedByName           = [string]$OwnerInformation.ManagedByName
            ManagedBySamAccountName = [string]$OwnerInformation.ManagedBySamAccountName
            OwnerEnabled            = $OwnerInformation.OwnerEnabled
            Created                 = $Group.WhenCreated
            Modified                = $Group.WhenChanged
            DaysSinceModified       = $DaysSinceModified
            LastMemberChange        = $LastMemberChange
            MemberCount             = $MemberCount
            HasMembers              = $HasMembers
            MemberOfCount           = $MemberOfCount
            Score                   = $Score
            Classification          = $Classification
            Findings                = ($Findings -join '; ')
        }
    )
}
 
Write-Progress `
    -Activity 'Building AD group hygiene inventory' `
    -Completed
 
# ---------------------------------------------------------------------------
# Build report data sets
# ---------------------------------------------------------------------------
 
# Every data set is sorted by Score (highest first), then Name.
$AllGroups = @(
    $Results |
        Sort-Object `
            @{ Expression = 'Score'; Descending = $true },
            @{ Expression = 'Name'; Descending = $false }
)
 
$RetirementCandidates = @(
    $Results |
        Where-Object {
            $_.Classification -eq 'High Retirement Candidate'
        } |
        Sort-Object `
            @{ Expression = 'Score'; Descending = $true },
            @{ Expression = 'Name'; Descending = $false }
)
 
# Includes owners that could not be resolved (deleted or inaccessible objects).
$GroupsMissingOwner = @(
    $Results |
        Where-Object {
            [string]::IsNullOrWhiteSpace([string]$_.ManagedByName) -or
            $_.ManagedByName -eq '(Unresolved)'
        } |
        Sort-Object `
            @{ Expression = 'Score'; Descending = $true },
            @{ Expression = 'Name'; Descending = $false }
)
 
$GroupsMissingDescription = @(
    $Results |
        Where-Object {
            [string]::IsNullOrWhiteSpace([string]$_.Description)
        } |
        Sort-Object `
            @{ Expression = 'Score'; Descending = $true },
            @{ Expression = 'Name'; Descending = $false }
)
 
$EmptyGroups = @(
    $Results |
        Where-Object {
            $_.MemberCount -eq 0
        } |
        Sort-Object `
            @{ Expression = 'Score'; Descending = $true },
            @{ Expression = 'Name'; Descending = $false }
)
 
$GroupsNestedNowhere = @(
    $Results |
        Where-Object {
            $_.MemberOfCount -eq 0
        } |
        Sort-Object `
            @{ Expression = 'Score'; Descending = $true },
            @{ Expression = 'Name'; Descending = $false }
)
 
# Largest groups by direct member count.
$LargestGroups = @(
    $Results |
        Sort-Object `
            @{ Expression = 'MemberCount'; Descending = $true },
            @{ Expression = 'Name'; Descending = $false } |
        Select-Object -First $LargestGroupCount
)
 
# Counts shown on the Executive Summary worksheet.
$ExecutiveSummary = @(
    [pscustomobject][ordered]@{
        Metric = 'Total Groups'
        Count  = $Results.Count
    }
    [pscustomobject][ordered]@{
        Metric = 'Active'
        Count  = @(
            $Results |
                Where-Object {
                    $_.Classification -eq 'Active'
                }
        ).Count
    }
    [pscustomobject][ordered]@{
        Metric = 'Review'
        Count  = @(
            $Results |
                Where-Object {
                    $_.Classification -eq 'Review'
                }
        ).Count
    }
    [pscustomobject][ordered]@{
        Metric = 'Stale'
        Count  = @(
            $Results |
                Where-Object {
                    $_.Classification -eq 'Stale'
                }
        ).Count
    }
    [pscustomobject][ordered]@{
        Metric = 'High Retirement Candidate'
        Count  = $RetirementCandidates.Count
    }
    [pscustomobject][ordered]@{
        Metric = 'Empty Groups'
        Count  = $EmptyGroups.Count
    }
    [pscustomobject][ordered]@{
        Metric = 'Groups Missing Owner'
        Count  = $GroupsMissingOwner.Count
    }
    [pscustomobject][ordered]@{
        Metric = 'Groups Missing Description'
        Count  = $GroupsMissingDescription.Count
    }
    [pscustomobject][ordered]@{
        Metric = 'Groups Nested Nowhere'
        Count  = @(
            $Results |
                Where-Object {
                    $_.MemberOfCount -eq 0
                }
        ).Count
    }
        
)
 
# DistinguishedName is included only in the All Groups worksheet.
$AllGroupHeaders = @(
    'Score',
    'Classification',
    'Name',
    'SamAccountName',
    'Description',
    'OU',
    'MemberCount',
    'HasMembers',
    'MemberOfCount',
    'Created',
    'Modified',
    'DaysSinceModified',
    'LastMemberChange',
    'GroupScope',
    'GroupCategory',
    'ManagedByName',
    'ManagedBySamAccountName',
    'OwnerEnabled',
    'Findings',
    'DistinguishedName'
)
 
# Header lists set which columns appear, and in what order, on each worksheet.
$ReviewHeaders = @(
    'Score',
    'Classification',
    'Name',
    'SamAccountName',
    'Description',
    'OU',
    'MemberCount',
    'HasMembers',
    'MemberOfCount',
    'Created',
    'Modified',
    'DaysSinceModified',
    'LastMemberChange',
    'GroupScope',
    'GroupCategory',
    'ManagedByName',
    'ManagedBySamAccountName',
    'OwnerEnabled',
    'Findings',
    'DistinguishedName'
)
 
# ---------------------------------------------------------------------------
# Export workbook
# ---------------------------------------------------------------------------
 
Write-Host 'Creating Excel workbook...' -ForegroundColor Cyan
 
# Worksheets are written in this order. The first call creates the file.
Export-ReportWorksheet `
    -Path $OutputPath `
    -WorksheetName 'Executive Summary' `
    -TableName 'ExecutiveSummary' `
    -Data $ExecutiveSummary `
    -Headers @('Metric', 'Count') `
    -FirstWorksheet
 
Export-ReportWorksheet `
    -Path $OutputPath `
    -WorksheetName 'All Groups' `
    -TableName 'AllGroups' `
    -Data $AllGroups `
    -Headers $AllGroupHeaders
 
Export-ReportWorksheet `
    -Path $OutputPath `
    -WorksheetName 'Retirement Candidates' `
    -TableName 'RetirementCandidates' `
    -Data $RetirementCandidates `
    -Headers $ReviewHeaders
 
Export-ReportWorksheet `
    -Path $OutputPath `
    -WorksheetName 'Groups Missing Owner' `
    -TableName 'GroupsMissingOwner' `
    -Data $GroupsMissingOwner `
    -Headers $ReviewHeaders
 
Export-ReportWorksheet `
    -Path $OutputPath `
    -WorksheetName 'Groups Missing Description' `
    -TableName 'GroupsMissingDescription' `
    -Data $GroupsMissingDescription `
    -Headers $ReviewHeaders
 
Export-ReportWorksheet `
    -Path $OutputPath `
    -WorksheetName 'Empty Groups' `
    -TableName 'EmptyGroups' `
    -Data $EmptyGroups `
    -Headers $ReviewHeaders
 
Export-ReportWorksheet `
    -Path $OutputPath `
    -WorksheetName 'Groups Nested Nowhere' `
    -TableName 'GroupsNestedNowhere' `
    -Data $GroupsNestedNowhere `
    -Headers $ReviewHeaders
 
Export-ReportWorksheet `
    -Path $OutputPath `
    -WorksheetName 'Largest Groups' `
    -TableName 'LargestGroups' `
    -Data $LargestGroups `
    -Headers $ReviewHeaders
 
# ---------------------------------------------------------------------------
# Apply final workbook formatting
# ---------------------------------------------------------------------------
 
# Reopen the workbook to apply formatting (gridlines, alignment, widths, dates).
$ExcelPackage = Open-ExcelPackage -Path $OutputPath
 
try {
    foreach ($Worksheet in $ExcelPackage.Workbook.Worksheets) {
        $Worksheet.View.ShowGridLines = $false
 
        if ($Worksheet.Dimension) {
            $Worksheet.Cells.Style.VerticalAlignment = 'Top'
        }      
    }
    
 
    # Apply readable date formatting.
    foreach ($WorksheetName in @(
        'All Groups',
        'Retirement Candidates',
        'Groups Missing Owner',
        'Groups Missing Description',
        'Empty Groups',
        'Groups Nested Nowhere',
        'Largest Groups'
    )) {
        $Worksheet = $ExcelPackage.Workbook.Worksheets[$WorksheetName]
 
        if ($null -eq $Worksheet -or
            $null -eq $Worksheet.Dimension) {
 
            continue
        }
 
        $HeaderLookup = @{}
 
        for (
            $ColumnNumber = 1;
            $ColumnNumber -le $Worksheet.Dimension.End.Column;
            $ColumnNumber++
        ) {
            $HeaderName = [string]$Worksheet.Cells[1, $ColumnNumber].Value
 
            if (-not [string]::IsNullOrWhiteSpace($HeaderName)) {
                $HeaderLookup[$HeaderName] = $ColumnNumber
            }
        }
        
        # Fixed widths and wrapping for long text columns.
        $FixedWidths = @{
            'Description'       = 35
            'OU'                = 30
            'DistinguishedName' = 40
            'Findings'          = 45
        }
 
        foreach ($Header in $FixedWidths.Keys) {
 
            if ($HeaderLookup.ContainsKey($Header)) {
 
                $Column = $HeaderLookup[$Header]
 
                $Worksheet.Column($Column).Width = $FixedWidths[$Header]
                $Worksheet.Column($Column).Style.WrapText = $true
            }
        }
 
 
        foreach ($DateHeader in @('Created', 'Modified', 'LastMemberChange')) {
            if ($HeaderLookup.ContainsKey($DateHeader)) {
                $DateColumn = $HeaderLookup[$DateHeader]
 
                if ($Worksheet.Dimension.End.Row -ge 2) {
                    $Worksheet.Cells[
                        2,
                        $DateColumn,
                        $Worksheet.Dimension.End.Row,
                        $DateColumn
                    ].Style.Numberformat.Format = 'yyyy-mm-dd'
                }
            }
        }
    }
}
finally {
    # Always close the package so the file is saved and not left locked.
    Close-ExcelPackage -ExcelPackage $ExcelPackage
}
 
# ---------------------------------------------------------------------------
# Display completion summary
# ---------------------------------------------------------------------------
 
# Console summary. The same counts appear on the Executive Summary worksheet.
Write-Host ''
Write-Host 'AD Group Hygiene Report complete.' -ForegroundColor Green
Write-Host ("Report: {0}" -f $OutputPath) -ForegroundColor Green
Write-Host ''
Write-Host ("Total groups                 : {0}" -f $Results.Count)
Write-Host ("Active                       : {0}" -f @(
    $Results |
        Where-Object {
            $_.Classification -eq 'Active'
        }
).Count)
Write-Host ("Review                       : {0}" -f @(
    $Results |
        Where-Object {
            $_.Classification -eq 'Review'
        }
).Count)
Write-Host ("Stale                        : {0}" -f @(
    $Results |
        Where-Object {
            $_.Classification -eq 'Stale'
        }
).Count)
Write-Host ("High Retirement Candidates   : {0}" -f
    $RetirementCandidates.Count)
Write-Host ("Empty groups                 : {0}" -f
    $EmptyGroups.Count)
Write-Host ("Groups missing owner         : {0}" -f
    $GroupsMissingOwner.Count)
Write-Host ("Groups missing description   : {0}" -f
    $GroupsMissingDescription.Count)
 

