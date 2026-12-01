# CopyOnedriveDataUsingGraph
This script copies contents of one ODFB library to another ODFB in the same Microsoft 365 tenant. All copying is done using Microsoft Graph copy API.  The uses an Entra ID app registration with certificate/App-Only and reads one or many source and target pairs from a CSV file and runs with built-in protection against SharePoint throttling. 
# OneDrive Copy Script

Server-side copy of OneDrive for Business content between users in the **same Microsoft 365 tenant**, using the Microsoft Graph PowerShell SDK with Entra ID app-only (certificate) authentication.

\![PowerShell](https://img.shields.io/badge/PowerShell-7.2%2B-5391FE?logo=powershell&logoColor=white)
\![Microsoft Graph](https://img.shields.io/badge/Microsoft%20Graph-app--only-0078D4?logo=microsoft&logoColor=white)

## Table of Contents

- [Overview](#overview)
- [Copy Modes](#copy-modes)
- [Prerequisites](#prerequisites)
- [Configuration](#configuration)
- [Input CSV](#input-csv)
- [Usage](#usage)
- [Parameters](#parameters)
- [Monitoring and Output](#monitoring-and-output)
- [Performance Tips](#performance-tips)
- [Troubleshooting](#troubleshooting)
- [Limitations](#limitations)
- [Pre-Run Checklist](#pre-run-checklist)

## Overview

`Copy-OneDriveContent-Graph.ps1` copies OneDrive content from one user to another. SharePoint Online performs every copy **server-side** through the Microsoft Graph copy API, so no file content passes through the machine running the script.

- Signs in as an Entra ID app registration with a certificate (no client secret)
- Reads one or many source/target pairs from a CSV file
- Runs pairs in parallel, with built-in protection against SharePoint throttling
- Safe to re-run: existing items are skipped, and File mode copies only new or changed files

## Copy Modes

| Mode | Use for | Behavior |
|---|---|---|
| **Bulk** | First copy into an empty target | Parallel copy, largest items first; large folders are split. Falls back to Folder mode if the target isn't empty. |
| **Folder** | Resuming an interrupted first copy | Same as Bulk, but skips top-level items that already exist. |
| **File** | Catch-up runs and final cutover | Compares files by hash (size as fallback), copies missing folders whole and copies only new or changed files. |

## Prerequisites

### Workstation

- Windows (the certificate is read from the Windows certificate store)
- PowerShell 7.2 or later. Windows PowerShell 5.1 is not supported.
- Microsoft Graph authentication module:

  ```powershell
  Install-Module Microsoft.Graph.Authentication -Scope CurrentUser
  ```

- The app certificate, with its private key, in `CurrentUser\My` or `LocalMachine\My`
- Outbound HTTPS to `login.microsoftonline.com` (`login.microsoftonline.us` for government clouds), `graph.microsoft.com` and the tenant's SharePoint hosts

### Entra ID App Registration

Use a certificate credential (no client secret) and grant admin consent for these **application** permissions:

| API | Permission | Purpose |
|---|---|---|
| Microsoft Graph | `Sites.ReadWrite.All` | Read the source, create folders and run copy jobs |
| SharePoint | `Sites.FullControl.All` | Pre-flight check that the target isn't locked |

> [!TIP]
> For least privilege, use `Sites.Selected` for both APIs, with a write grant on every source and target OneDrive. If the SharePoint permission is missing, the copy still runs and only the locked-site pre-flight check is skipped.

Create a self-signed certificate for testing:

```powershell
$cert = New-SelfSignedCertificate -Subject "CN=OneDriveCopy-App" `
    -CertStoreLocation "Cert:\CurrentUser\My" -KeyExportPolicy Exportable `
    -KeySpec Signature -KeyLength 2048 -HashAlgorithm SHA256 `
    -NotAfter (Get-Date).AddYears(2)
Export-Certificate -Cert $cert -FilePath .\OneDriveCopy-App.cer   # upload this to the app registration
$cert.Thumbprint
```

> [!IMPORTANT]
> Use a certificate issued by your organization's certificate authority in production.

### Tenant Readiness

- Source and target OneDrives are in the same tenant and already provisioned
- The target OneDrive is unlocked and has enough free storage
- OneDrive URLs are verified in the SharePoint admin center

> [!NOTE]
> A URL ending in a number (for example `_com1`) belongs to a OneDrive that was re-created for a user with the same name.

## Configuration

Set these variables at the top of the script before the first run:

| Variable | Example | Description |
|---|---|---|
| `$TenantId` | `00000000-0000-0000-0000-000000000000` | Entra ID tenant (directory) ID |
| `$ClientId` | `00000000-0000-0000-0000-000000000000` | App registration (client) ID |
| `$CertThumbprint` | `0000000000000000000000000000000000000000` | Certificate thumbprint |
| `$SpoAdminUrl` | `https://contoso-admin.sharepoint.com` | SharePoint admin center URL |
| `$GraphEnvironment` | `Global` | `Global`, `USGov` (GCC High) or `USGovDoD` |
| `$AppUserAgent` | `NONISV\|Contoso\|OneDriveCopy-Graph/2.0` | Identifies the app's traffic to SharePoint (replace `Contoso`) |

## Input CSV

| Column | Required | Notes |
|---|---|---|
| `SourceUrl` | Yes | Source OneDrive URL |
| `TargetUrl` | Yes | Target OneDrive URL |
| `TargetSubFolder` | No | Folder in the target to copy into. Blank means the library root. |
| `Mode` | No | `Bulk`, `Folder` or `File` for this row only |
| `SourceLibrary` | No | Defaults to `Documents` |
| `TargetLibrary` | No | Defaults to `Documents` |

```csv
SourceUrl,TargetUrl,TargetSubFolder
https://contoso-my.sharepoint.com/personal/jdoe1_contoso_com,https://contoso-my.sharepoint.com/personal/jdoe_contoso_com,Copied from jdoe1
https://contoso-my.sharepoint.com/personal/asmith1_contoso_com,https://contoso-my.sharepoint.com/personal/asmith_contoso_com,
```

Invalid rows are logged and skipped. A failed row never stops the other rows.

## Usage

### Recommended Procedure

1. Set the configuration variables and install the certificate.
2. Build a CSV for the wave (batches of 20 to 50 rows are easiest to review).
3. Do a report-only run and review the summary file.
4. Run the first copy in **Bulk** mode.
5. Fix and re-run any rows marked `Failed` or `CompletedWithErrors`.
6. Run **File** mode for catch-up runs.
7. Run a final **File** mode pass just before cutover.

### Examples

```powershell
# Report-only test
.\Copy-OneDriveContent-Graph.ps1 -InputCsv .\input.csv -Mode Bulk -ReportOnly

# First copy (fastest settings)
.\Copy-OneDriveContent-Graph.ps1 -InputCsv .\input.csv -Mode Bulk -IgnoreVersionHistory -ParallelRows 6 -MaxConcurrentJobs 15

# Catch-up or final cutover
.\Copy-OneDriveContent-Graph.ps1 -InputCsv .\input.csv -Mode File -ParallelRows 6

# Single pair without a CSV
.\Copy-OneDriveContent-Graph.ps1 `
    -SourceUrl https://contoso-my.sharepoint.com/personal/jdoe1_contoso_com `
    -TargetUrl https://contoso-my.sharepoint.com/personal/jdoe_contoso_com `
    -TargetSubFolder "Copied from jdoe1" -Mode Bulk
```

## Parameters

| Parameter | Default | Description |
|---|---|---|
| `-InputCsv` | — | CSV of source/target pairs. Can't be combined with `-SourceUrl` or `-TargetUrl`. |
| `-SourceUrl`, `-TargetUrl`, `-TargetSubFolder` | — | Single-pair run |
| `-Mode` | `Folder` | `Bulk`, `Folder` or `File` |
| `-SourceLibrary`, `-TargetLibrary` | `Documents` | Library names |
| `-IgnoreVersionHistory` | Off | Copy only the current version of each file (much faster) |
| `-ReportOnly` | Off | Log what would be copied; nothing is changed |
| `-ParallelRows` | `4` | CSV rows processed at once (1–16) |
| `-MaxConcurrentJobs` | `10` | Copy jobs per row (1–50) |
| `-SplitFolderGB` | `5` | Split folders larger than this; `0` turns splitting off |
| `-MaxSplitDepth` | `3` | Maximum folder depth for splitting |
| `-RequestDelayMs` | `0` | Minimum delay between requests (0 = slow down only when throttled) |
| `-MaxRetries` | `8` | Retries for throttled or unavailable requests |
| `-JobTimeoutMinutes` | `240` | Time to wait for one copy job before logging `Timeout` |
| `-ConsoleOutput` | `Normal` | `Quiet`, `Normal` or `Detailed` |
| `-LogPath` | `.\OD-Copy-<timestamp>.csv` | Item log |
| `-SummaryPath` | `.\OD-Copy-Summary-<timestamp>.csv` | Per-row summary |

## Monitoring and Output

### Console Labels

| Label | Color | Meaning |
|---|---|---|
| `====` | Cyan | Run and row headers, row results |
| `STEP` | White | A step is starting |
| `OK` | Green | A step finished, or an item was copied |
| `WARN` | Yellow | Throttling pause, quota warning or mode change |
| `FAIL` | Red | An item or row failed |

### Log Files

- **Item log:** one line per item. Statuses include `Copied`, `Overwritten`, `Skipped`, `SkippedExists`, `WouldCopy`, `Error`, `Timeout` and `RowError`.
- **Summary:** one line per row, with a result of `Completed`, `CompletedWithErrors`, `Failed` or `ReportOnly`, plus item counts and minutes taken.

Both files are updated after every row, so results survive an interrupted run.

## Performance Tips

- Version history is usually the biggest factor in copy time. Use `-IgnoreVersionHistory` when the target needs only current files.
- More parallel work helps only until SharePoint starts throttling. If many `WARN` lines appear, lower `-ParallelRows` or `-MaxConcurrentJobs`.
- Runs outside business hours are throttled less.

## Troubleshooting

| Symptom | Fix |
|---|---|
| `OneDrive not found` / `resolved to a different site` | Correct the URL and confirm the OneDrive is provisioned |
| `Library 'Documents' not found` / `Libraries the app can see: (none)` | Grant the app access to that OneDrive (Graph permission or `Sites.Selected` grant) |
| `Certificate ... not found` / `has no private key` | Install the certificate with its private key and check the thumbprint |
| `Expected app-only authentication` | Check `$TenantId`, `$ClientId` and `$CertThumbprint` |
| `Target OneDrive is read-only/locked` | Unlock the target in the SharePoint admin center |
| `switching to Folder mode` | Expected on a Bulk re-run. Use File mode instead. |
| `Nothing new to copy` | Expected. The target is already up to date. |
| A large folder of small files fails | Lower `-SplitFolderGB` (for example, to `1`). One copy job is limited to 30,000 items. |

## Limitations

- Copies only between OneDrives in the same tenant
- File metadata and sharing permissions aren't copied. Copied items inherit the target folder's permissions.
- A single server-side copy job is limited to 30,000 items
- Folder mode checks top-level items only. Use File mode to pick up changes inside existing folders.

## Pre-Run Checklist

- [ ] PowerShell 7.2 or later and `Microsoft.Graph.Authentication` are installed
- [ ] The certificate with its private key is installed
- [ ] App permissions are granted and admin consent is complete
- [ ] Script variables are configured
- [ ] Source and target URLs are verified and the OneDrives are provisioned
- [ ] Targets are unlocked and have enough free storage
- [ ] A report-only run has been reviewed
- [ ] Version history decision is made (keep all versions or use `-IgnoreVersionHistory`)
