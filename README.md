# AD-Group-Hygiene-Report

PowerShell script that inventories Active Directory groups and exports a review-focused Excel report: ownership, membership, nesting, age, and a hygiene score.

> **Important:** The report identifies groups to *review*. It does not show whether a group is still used to grant access to a resource (folder permissions, applications, mail flow, policies). Treat "no evidence" as a review candidate, not proof that a group is safe to remove.

## What it does

- Reads all AD groups, or only mail-enabled groups, optionally limited to an OU.
- Resolves each group's owner (`ManagedBy`) and whether the owner account is enabled.
- Counts direct members and direct parent groups (`MemberOfCount`).
- Optionally reads replication metadata for the last change to the `member` attribute.
- Scores each group and classifies it (Active, Review, Stale, High Retirement Candidate).
- Exports an Excel workbook with one table per worksheet.
- Makes no changes to Active Directory (read-only). It does delete and recreate the output `.xlsx` if one already exists at the output path.

## Prerequisites

- Windows PowerShell with the **ActiveDirectory** module (RSAT) and network access to a domain controller.
- The **ImportExcel** module:
  ```powershell
  Install-Module ImportExcel -Scope CurrentUser
  ```
- Read access to the groups and owner objects being reported on.

## Usage

Run the script as a file, from the folder that contains it. Do not paste it into the console: `[CmdletBinding()]` and `param()` only work at the top of a script file.

```powershell
cd C:\Scripts
.\Get-ADGroupHygieneReport.ps1
```

If scripts are blocked:

```powershell
Unblock-File.\Get-ADGroupHygieneReport.ps1
Set-ExecutionPolicy -Scope Process -ExecutionPolicy RemoteSigned
```

### Interactive menu

```
1) Script parameters
2) Run script
Q) Quit
```

Option 1 lets you review and change settings for the current run. Option 2 runs the report.

| Setting | Description |
|---|---|
| 1.1 | Output path (.xlsx) |
| 1.2 | Scope: all groups or mail-enabled only |
| 1.3 | Search base (OU distinguished name) |
| 1.4 | Domain controller |
| 1.5 | Largest group count (1-1000) |
| 1.6 | Check last member change (replication metadata) |
| 1.7 | Exclude name patterns (wildcards allowed) |

### Unattended run

```powershell
.\Get-ADGroupHygieneReport.ps1 -NoPrompt -Scope MailEnabledOnly -OutputPath C:\Reports\Groups.xlsx
```

## Parameters

| Parameter | Default | Description |
|---|---|---|
| `OutputPath` | `AD-Group-Hygiene-Report.xlsx` in the current folder | Report location. An existing file is replaced. |
| `LargestGroupCount` | `100` | Groups listed on the Largest Groups sheet (1-1000). |
| `Scope` | `AllGroups` | `AllGroups` or `MailEnabledOnly` (has `mail` or `proxyAddresses`). |
| `SearchBase` | Entire domain | OU distinguished name to limit the search. |
| `Server` | Automatic | Domain controller to query. |
| `CheckLastMemberChange` | `$false` | Reads `member` replication metadata. Slower: one query per group. |
| `ExcludeNamePattern` | None | Group name patterns to leave out. |
| `NoPrompt` | Off | Skip the menu. |

## Worksheets

Executive Summary, All Groups, Retirement Candidates, Groups Missing Owner, Groups Missing Description, Empty Groups, Groups Nested Nowhere, Largest Groups.

## Scoring

| Finding | Points |
|---|---|
| No members | +40 |
| No description | +15 |
| No ManagedBy | +15 |
| Not modified in 2 years | +20 |
| Member count equals 1 | +10 |
| Disabled owner account | +10 |
| Nested nowhere | +15 |

| Score | Classification |
|---|---|
| 0-24 | Active |
| 25-49 | Review |
| 50-74 | Stale |
| 75+ | High Retirement Candidate |

The "Owner is not a user account" finding is informational and adds no points.

## Known limitations

- Scoring weights are generic and may not fit your naming conventions.
- Very large groups may return a truncated `Members` list (ADWS limit, 5000 by default), so `MemberCount` can be understated.
- `WhenChanged` changes for any attribute edit, not only membership. Use `CheckLastMemberChange` for membership changes. This option has not been validated in every environment, so test it on a small search base first.
- Owner lookups use the default domain controller, not the one set in `Server`.
- The mail-enabled filter assumes `mail` or `proxyAddresses` indicates a mail-enabled group.
- No checks yet for folder ACLs, application authorization, mail activity or audit events.

## Troubleshooting

| Symptom | Fix |
|---|---|
| `Unexpected attribute 'CmdletBinding'` | Run the script as a file, and make sure nothing precedes the `<#` help block. |
| `code1.ps1 is not recognized` | Use `.\` before the file name. |
| `ActiveDirectory module... not installed` | Install RSAT: Active Directory module. |
| `ImportExcel... not installed` | `Install-Module ImportExcel -Scope CurrentUser` |

## References

- [about_Scripts](https://learn.microsoft.com/powershell/module/microsoft.powershell.core/about/about_scripts)
- [about_Execution_Policies](https://learn.microsoft.com/powershell/module/microsoft.powershell.core/about/about_execution_policies)
- [Get-ADGroup](https://learn.microsoft.com/powershell/module/activedirectory/get-adgroup)
- [Get-ADReplicationAttributeMetadata](https://learn.microsoft.com/powershell/module/activedirectory/get-adreplicationattributemetadata)
