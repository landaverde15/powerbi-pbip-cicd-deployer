# Power BI PBIP CI/CD Deployer

PowerShell script that deploys Power BI PBIP semantic models and reports
from a git repo to Power BI Service / Fabric workspaces — only what changed.

Manual publishing is slow and error-prone: open Desktop, publish the model,
rebind every report, fix parameters, reset RLS, set the refresh schedule,
repeat per environment. This automates it end to end from your pipeline.

## How it works

1. Fetches deployment config (datasets, reports, workspaces, parameters,
   datasources) from a deployment config API you control.
2. Detects changed files via `git diff` (or `-PublishAll true` to deploy
   everything). Unchanged datasets/reports are skipped; report-only changes
   skip model import/refresh.
3. Publishes semantic models: takeover, parameter updates, gateway binding,
   RLS role members (AD groups resolved via Microsoft Graph), refresh
   schedule, and refresh trigger.
4. Publishes reports rebound to the live dataset ID — including paginated
   (RDL) reports with connection-string rewriting (single- and
   multi-datasource).
5. Writes changed dataset/report IDs back to the config API, so your config
   never goes stale.
6. Collects failures and prints a summary instead of failing the pipeline.

## Requirements

- PowerShell 7+ and git on the pipeline agent.
- The [FabricPS-PBIP](https://github.com/microsoft/Analysis-Services)
  module (`FabricPS-PBIP.psd1` / `.psm1`) in the repo root.
- The `Microsoft.AnalysisServices.Tabular` assembly under
  `.nuget\Microsoft.AnalysisServices.19.94.1.1\lib\net6.0\` (only needed
  when RLS groups are configured; used for XMLA/TOM role membership).
- A service principal with access to the target workspaces and the
  Microsoft Graph application permission `Groups.Read.All` (for resolving
  RLS AD group names to object IDs).
- A deployment config API implementing the contract below.

## Repo layout

```
Datasets\<Name>.SemanticModel    semantic model folders (nested ok)
Reports\<Name>.Report            report folders (nested ok)
Reports\<Name>.rdl               paginated reports (optional)
FabricPS-PBIP.psd1 / .psm1       module, in repo root
Deploy-PowerBI.ps1               this script
```

Dataset/report names in your config must match folder names
(`<Name>.SemanticModel`, `<Name>.Report`, `<Name>.rdl`).

## Configuration

Nothing is hardcoded. Secrets come from environment variables; endpoint
URLs are injected by pipeline token replacement (the `#{...}#`
placeholders — Azure DevOps token swap, Octopus, or a find/replace step).

### Environment variables

| Variable | Purpose |
|---|---|
| `API_KEY_NAME` | Header name used to authenticate to the config API |
| `API_KEY_VALUE` | Header value (the API key) |
| `SERVICE_PRINCIPAL_APPID` | Service principal (app) client ID |
| `SERVICE_PRINCIPAL_SECRET` | Service principal client secret |
| `TENANT_ID` | Microsoft Entra tenant ID |

### Token-replacement variables

| Token | Purpose |
|---|---|
| `#{PBI_DEPLOY_GET_REPORTS}#` | GET reports config URL (AppID is appended) |
| `#{PBI_DEPLOY_GET_DATASETS}#` | GET datasets config URL (AppID appended) |
| `#{PBI_DEPLOY_GET_WORKSPACES}#` | GET workspaces config URL (AppID appended) |
| `#{PBI_DEPLOY_GET_PARAMS}#` | GET parameters config URL (AppID appended) |
| `#{PBI_DEPLOY_GET_DATASOURCES}#` | GET datasources config URL |
| `#{PBI_DEPLOY_UPDATE_REPORT_ID}#` | PUT endpoint to persist a changed report ID |
| `#{PBI_DEPLOY_UPDATE_DATASET_ID}#` | PUT endpoint to persist a changed dataset ID |
| `#{PBI_DEPLOY_XMLA_WORKSPACE_NAME}#` | Workspace **name** used in the XMLA connection string for RLS |

## Config API contract

Implement these endpoints however you like (a small API over a database
works well). All GETs return JSON arrays. Field names are case-insensitive
in PowerShell, but keep them as shown.

**GET reports** — one row per report:

```json
[
  {
    "reportpk": 101,
    "reportname": "Sales Overview",
    "reportid": "00000000-0000-0000-0000-000000000000",
    "datasetpk": 11,
    "ispaginated": 0,
    "DATASETGROUP": null
  },
  {
    "reportpk": 102,
    "reportname": "Monthly Statement",
    "reportid": "00000000-0000-0000-0000-000000000000",
    "datasetpk": 11,
    "ispaginated": 1,
    "DATASETGROUP": "11,12"
  }
]
```

`ispaginated: 1` marks an RDL report. `DATASETGROUP` is an optional
comma-separated list of dataset PKs for multi-datasource RDL reports, in
the order their catalogs appear in the RDL.

**GET datasets** — one row per semantic model:

```json
[
  {
    "datasetpk": 11,
    "name": "Sales Model",
    "datasetid": "00000000-0000-0000-0000-000000000000",
    "RLSGROUPS": "EXAMPLE_RLS_GROUP,Another_Group",
    "REFRESHDAYS": "Monday,Tuesday,Wednesday,Thursday,Friday",
    "REFRESHTIMES": "06:00,12:00"
  }
]
```

`RLSGROUPS` (AD group display names), `REFRESHDAYS`, and `REFRESHTIMES`
are optional; omit/null to skip RLS or scheduled refresh.

**GET workspaces** — exactly one `Report` and one `Dataset` row:

```json
[
  { "category": "Report",  "workspaceId": "00000000-0000-0000-0000-000000000000" },
  { "category": "Dataset", "workspaceId": "00000000-0000-0000-0000-000000000000" }
]
```

**GET parameters** — model parameters. Rows with no `datasetpk` are
global (applied to every dataset); rows with a `datasetpk` override per
dataset:

```json
[
  { "paramname": "ServerName", "paramvalue": "sql.example.com", "datasetpk": null },
  { "paramname": "DatabaseName", "paramvalue": "SalesProd", "datasetpk": 11 }
]
```

**GET datasources** — gateway connection per environment; the row whose
`environment` matches `-Env` is used for gateway binding:

```json
[
  {
    "environment": "PROD",
    "gatewayid": "00000000-0000-0000-0000-000000000000",
    "datasourceid": "00000000-0000-0000-0000-000000000000",
    "datasourcename": "Sales SQL (cloud connection)"
  }
]
```

**PUT update report ID** — called when a publish changes a report's ID:

```json
{ "ReportPk": "101", "ReportID": "<new-guid>", "ApplicationPk": "42" }
```

**PUT update dataset ID** — called when a publish changes a dataset's ID:

```json
{ "DatasetPk": 11, "DatasetID": "<new-guid>", "ApplicationPk": "42" }
```

## Usage

```powershell
# Test environment: publish only what changed in the last commit
./Deploy-PowerBI.ps1 -AppID 42 -Env TEST -PublishAll false

# Prod: publish everything in the release
./Deploy-PowerBI.ps1 -AppID 42 -Env PROD -PublishAll true -RefreshTimeZone "Pacific Standard Time"
```

| Parameter | Purpose |
|---|---|
| `-AppID` | Application identifier passed to the config API |
| `-Env` | Target environment name (matched to datasource config) |
| `-PublishAll` | `true`/`1`/`yes` deploys everything; default `false` = change detection |
| `-RefreshTimeZone` | Windows time zone ID for scheduled refresh; default `UTC` |

## Notes

- **FabricPS-PBIP patching:** before importing the module, the script
  patches the agent's workspace copy in two places — it strips a
  `-ForegroundColor` argument that breaks in some hosts, and appends
  `?updateMetadata=True` to the `updateDefinition` call so
  metadata/structural changes (e.g. column renames) apply without the
  `Alm_InvalidRequest_PurgeRequired` block, keeping the same dataset ID
  (no delete/recreate). Your repo copy is never modified or committed.
- **RLS:** role members are cleared and re-added from config on every
  deploy (config is the source of truth), before refresh is triggered.
  AzureAD external members need object IDs, resolved via Microsoft Graph.
- **Change detection** compares `HEAD~1..HEAD`. On a shallow clone or
  first commit it falls back to publishing everything. Make sure your
  pipeline checks out enough history (fetch depth ≥ 2).
- **Failures don't fail the pipeline.** Skipped items are listed in a
  warning summary at the end; review it to see what needs attention.

## License

MIT — see [LICENSE](LICENSE).

Built by Erik Landaverde / [Toro Verde](https://toroverde.dev).
