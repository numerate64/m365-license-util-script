# M365 License Utilization Script

A Microsoft Graph PowerShell report for reviewing Microsoft 365 license inventory, assignment coverage, users with multiple licenses, and unlicensed users.

## File

- `M365_License_Utilization_Assessment.ps1` - connects to Microsoft Graph, gathers tenant license and user assignment data, prints summary tables, and exports a CSV report.

## Requirements

- PowerShell.
- Microsoft Graph PowerShell SDK modules.
- Permissions such as `User.Read.All` and `Directory.Read.All`.

## Usage

```powershell
Install-Module Microsoft.Graph -Scope CurrentUser -Force
.\M365_License_Utilization_Assessment.ps1
```

The CSV export is named like `M365_License_Utilization_Assessment_YYYYMMDD_HHMMSS.csv` and should be treated as internal data.
