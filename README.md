# M365 License Utilization Assessment

PowerShell script for reviewing Microsoft 365 license usage with the Microsoft Graph PowerShell SDK. The script connects to Microsoft Graph, reads tenant license inventory, reviews user license assignments, prints summary tables, and exports a CSV report.

## What The Script Reports

- Tenant default domain.
- License inventory by SKU, including total enabled licenses, assigned licenses, available licenses, and utilization percentage.
- Total, licensed, and unlicensed user counts.
- Users with more than one license assigned.
- Users with no license assigned.
- License distribution by SKU.
- User-level CSV export with display name, user principal name, department, assigned licenses, and license count.

## Requirements

- PowerShell 7 or later recommended.
- Microsoft Graph PowerShell SDK.
- A Microsoft 365 or Entra ID account that can read users, tenant details, and license assignments.
- Graph delegated permissions for:
  - `User.Read.All`
  - `Directory.Read.All`

Depending on tenant policy, an administrator may need to grant consent for these permissions the first time the script is run.

## Install Dependencies

Run this once from PowerShell:

```powershell
Install-Module Microsoft.Graph -Scope CurrentUser -Force
```

If PowerShell prompts about the PSGallery repository, approve the prompt or trust the repository first:

```powershell
Set-PSRepository -Name PSGallery -InstallationPolicy Trusted
Install-Module Microsoft.Graph -Scope CurrentUser -Force
```

## Run The Assessment

From the repository folder:

```powershell
pwsh -NoProfile -File ./M365_License_Utilization_Assessment.ps1
```

On Windows PowerShell, this also works from the repository folder:

```powershell
.\M365_License_Utilization_Assessment.ps1
```

The script uses device-code authentication. When prompted, open the Microsoft device login URL, enter the code shown in the terminal, and sign in with an account that has access to read directory users and license information.

## Output

The script prints summary tables to the console and creates a timestamped CSV file in the current folder:

```text
M365_License_Utilization_Assessment_yyyyMMdd_HHmmss.csv
```

The CSV contains these columns:

- `DisplayName`
- `UserPrincipalName`
- `Department`
- `Licenses`
- `LicenseCount`

## Notes

- The `Department` column is currently populated from the user's `CompanyName` property.
- Multi-license users are listed as optimization candidates, but the script does not make any tenant changes.
- The script is read-only. It connects to Graph, gathers data, exports a report, and disconnects.

## Troubleshooting

If `Import-Module` fails, install or update the Microsoft Graph SDK:

```powershell
Install-Module Microsoft.Graph -Scope CurrentUser -Force
```

If authentication succeeds but Graph calls fail with a permission or consent error, have a tenant administrator grant consent for `User.Read.All` and `Directory.Read.All`.

If Windows blocks the script because of execution policy, allow local scripts for the current user:

```powershell
Set-ExecutionPolicy -Scope CurrentUser RemoteSigned
```

If the report is empty, confirm that the signed-in account is in the expected tenant and has permission to read users:

```powershell
Get-MgContext
```
