# Setup

This project is meant to be run against a personal Microsoft 365 developer tenant. Never point it at a production tenant while you are learning.

## 1. Get a developer tenant

Join the Microsoft 365 Developer Program and provision an instant sandbox. It is free, comes preloaded with sample users, and you can reset it when you break something.

## 2. Create the app registration (PowerShell path)

The PowerShell script uses delegated permissions and interactive sign-in, so it needs no app registration. Skip to step 3.

## 3. Install the Graph modules

```powershell
Install-Module Microsoft.Graph.Authentication, Microsoft.Graph.Users, Microsoft.Graph.Groups -Scope CurrentUser -Force
```

## 4. Create test groups

Create at least these security groups in Entra ID, assigned membership type:

- `IAM-Analysts`
- `IAM-Admins`
- `VPN-Users`
- `Server-Admins`
- `ServiceDesk-Leads`
- `Password-Resetters`

The group names in your CSV must match these exactly. Names are resolved at runtime and cached for the length of the run.

## 5. Dry run first

```powershell
.\scripts\Invoke-EntraJml.ps1 -CsvPath .\data\sample-changes.csv -WhatIf
```

Read the log. Every line should be a change you expected. If a group name is wrong you will get a clear error naming the group.

## 6. Real run

```powershell
.\scripts\Invoke-EntraJml.ps1 -CsvPath .\data\sample-changes.csv
```

A sign-in window appears. Consent to the requested Graph scopes. When the run finishes you get a summary and a CSV report in `logs/`.

## 7. Python path (optional)

Unlike the PowerShell script, the Python version uses application permissions, so it needs an app registration:

1. Entra ID -> App registrations -> New registration, single tenant.
2. API permissions -> Microsoft Graph -> Application permissions -> add `User.ReadWrite.All`, `Group.ReadWrite.All`, `Directory.ReadWrite.All`.
3. Grant admin consent.
4. Certificates and secrets -> New client secret. Copy the value immediately, it is shown once.
5. Export the three values as environment variables:

```bash
export AZURE_TENANT_ID="<tenant-id>"
export AZURE_CLIENT_ID="<app-id>"
export AZURE_CLIENT_SECRET="<secret>"
```

```bash
pip install -r requirements.txt
python src/jml_sync.py --csv data/sample-changes.csv --dry-run
```

## Troubleshooting

| Symptom | Cause |
| --- | --- |
| `Group 'X' was not found` | Name mismatch, or the group is a Microsoft 365 group in another tenant |
| `More than one group is named 'X'` | Duplicate display names. Rename one, or pass IDs instead |
| 403 on user create | Missing `User.ReadWrite.All` consent |
| `Cannot move X, the user does not exist` | The mover row references an account that was never created |

## What not to commit

`logs/`, `.env`, any file holding a client secret or a tenant ID. The `.gitignore` covers the usual cases. Read it before your first push.
