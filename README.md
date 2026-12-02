# entra-jml-automation

Joiner-Mover-Leaver (JML) identity lifecycle automation for Microsoft Entra ID, driven by Microsoft Graph.

The question that keeps coming up in IAM interviews is "what have you actually automated?" This repo is my answer. You hand it a CSV of identity changes, someone joining, someone moving teams, someone leaving, and it applies them to Entra ID with a dry-run mode, an audit log and per-row error handling.

> Built and tested against a personal Microsoft 365 developer tenant. No employer tenant, credential or real user data is committed here.

## The problem it solves

Most organisations still run JML on a ticket queue. A hiring manager emails, someone re-types the same fields into Entra ID, and the leaver step is the one that gets forgotten. That gap is where orphaned accounts and stale access come from.

This project turns that queue into a repeatable, reviewable job:

- **One input.** A CSV, which in practice would come from your HR system or a ticket export.
- **One idempotent run.** Re-running the same file does not duplicate anything.
- **One audit trail.** Every intended change and every real change goes to a timestamped log.

## What it does

| Action | Changes applied in Entra ID |
| --- | --- |
| `Joiner` | Creates the user, sets department, job title and usage location, assigns the manager, adds group memberships |
| `Mover` | Updates department, job title and manager, then adds the new groups and removes the old ones |
| `Leaver` | Revokes sign-in sessions, disables the account, removes group memberships |

## How it runs

```text
changes.csv
    |
    v
Invoke-EntraJml.ps1   (or src/jml_sync.py)
    |
    |-- validate the row
    |-- resolve groups and manager
    |-- dry run?  --- yes --> log the intended change, write nothing
    |               no   --> call Microsoft Graph
    v
logs/jml-<timestamp>.log   +   logs/report-<timestamp>.csv
```

## Quick start

```powershell
# 1. Install the Graph modules (PowerShell 7)
Install-Module Microsoft.Graph.Authentication, Microsoft.Graph.Users, Microsoft.Graph.Groups -Scope CurrentUser

# 2. See what would happen. Nothing is written.
.\scripts\Invoke-EntraJml.ps1 -CsvPath .\data\sample-changes.csv -WhatIf

# 3. Run it for real against your test tenant
.\scripts\Invoke-EntraJml.ps1 -CsvPath .\data\sample-changes.csv
```

Python version:

```bash
pip install -r requirements.txt
python src/jml_sync.py --csv data/sample-changes.csv --dry-run
```

## The input file

| Column | Required | Notes |
| --- | --- | --- |
| `Action` | yes | `Joiner`, `Mover` or `Leaver` |
| `UserPrincipalName` | yes | The identity being changed |
| `DisplayName` | joiners | Used on creation |
| `Department` | no | Set or updated |
| `JobTitle` | no | Set or updated |
| `ManagerUpn` | no | Must already exist in the tenant |
| `AddGroups` | no | Group display names, semicolon separated |
| `RemoveGroups` | no | Group display names, semicolon separated |
| `UsageLocation` | no | Two letter code, defaults to `US` |

## Safety decisions

These are the choices I would defend in a design review:

1. **Dry run is the default path in the docs.** The first command anyone runs is `-WhatIf`.
2. **Leavers are disabled, never deleted.** Deletion destroys the audit trail and breaks mailbox delegation. Disable plus session revocation is the reversible, defensible move.
3. **Group names, not IDs, in the input.** HR exports carry names. The script resolves them once and caches the result.
4. **Fail a row, not the run.** One bad manager UPN should not block the other nineteen changes.
5. **No secrets in the repo.** Authentication is delegated (interactive sign-in) or app-based with credentials in environment variables.

## Limitations

- Group membership only. No licence assignment, no role assignment, no Exchange attributes yet.
- Group names must be unique in the tenant. Duplicates fail loudly rather than guessing.
- Interactive sign-in is fine for a lab. Production would use a certificate-based app registration and a managed identity or pipeline.
- No approval gate. In a real joiner flow, someone would approve the batch before it runs.

## Roadmap

- [ ] Add licence assignment by `SkuPartNumber`
- [ ] Add a `-ReportOnly` mode that exports stale accounts as CSV
- [ ] Pester tests for the CSV validation layer
- [ ] Add dry-run screenshot to `docs/images/`
- [ ] Certificate-based app auth for unattended runs

## Skills this demonstrates

Microsoft Entra ID, Microsoft Graph API, identity lifecycle management, joiner-mover-leaver process design, PowerShell, Python, idempotent automation, audit logging, least privilege thinking, defensive engineering.

## Related work

- [`entra-oidc-rbac-lab`](https://github.com/vlutumba/entra-oidc-rbac-lab) covers the authentication side: OIDC, group claims and RBAC enforcement in a Flask app.

## License

MIT. See [LICENSE](LICENSE).
