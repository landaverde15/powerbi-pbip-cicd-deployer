<#
.SYNOPSIS
    CI/CD deployer for Power BI PBIP semantic models and reports.

.DESCRIPTION
    Deploys Power BI PBIP semantic models and reports from a git repo to
    Power BI Service / Fabric workspaces - only what changed.

    The script:
      1. Fetches deployment config (datasets, reports, workspaces,
         parameters, datasources) from a deployment config API you control.
      2. Detects changed files via `git diff` (or deploys everything with
         -PublishAll true).
      3. Publishes semantic models: takeover, parameter updates, gateway
         binding, RLS role members (AD groups resolved via Microsoft
         Graph), refresh schedule, and refresh trigger.
      4. Publishes reports rebound to the live dataset ID - including
         paginated (RDL) reports with connection-string rewriting.
      5. Writes changed dataset/report IDs back to the config API.
      6. Collects failures and prints a summary instead of failing the
         pipeline.

    Manual publishing is slow and error-prone. This automates it end to end.

.REQUIREMENTS
    - PowerShell 7+ and git on the pipeline agent.
    - The FabricPS-PBIP module (FabricPS-PBIP.psd1 / .psm1) in the repo root.
    - The Microsoft.AnalysisServices.Tabular assembly under
      .nuget\Microsoft.AnalysisServices.19.94.1.1\lib\net6.0\ (only needed
      when RLS groups are configured; used for XMLA/TOM role membership).
    - A service principal with access to the target workspaces and the
      Microsoft Graph application permission Groups.Read.All (for resolving
      RLS AD group names to object IDs).
    - Repo layout:
        Datasets\<Name>.SemanticModel   (semantic model folders)
        Reports\<Name>.Report           (report folders)
        Reports\<Name>.rdl              (paginated reports, optional)
    - A deployment config API implementing the contract in README.md.

.CONFIGURATION
    Nothing is hardcoded. Secrets come from environment variables, and
    endpoint URLs are injected by pipeline token replacement (the
    #{...}# placeholders below - e.g. Azure DevOps token swap, Octopus,
    or a simple find/replace step in your pipeline).

    Environment variables:
      API_KEY_NAME               Header name used to authenticate to the
                                 deployment config API.
      API_KEY_VALUE              Header value (the API key).
      SERVICE_PRINCIPAL_APPID    Service principal (app) client ID.
      SERVICE_PRINCIPAL_SECRET   Service principal client secret.
      TENANT_ID                  Microsoft Entra tenant ID.

    Token-replacement variables:
      #{PBI_DEPLOY_GET_REPORTS}#          GET reports config URL (AppID appended)
      #{PBI_DEPLOY_GET_DATASETS}#         GET datasets config URL (AppID appended)
      #{PBI_DEPLOY_GET_WORKSPACES}#       GET workspaces config URL (AppID appended)
      #{PBI_DEPLOY_GET_PARAMS}#           GET parameters config URL (AppID appended)
      #{PBI_DEPLOY_GET_DATASOURCES}#      GET datasources config URL
      #{PBI_DEPLOY_UPDATE_REPORT_ID}#     PUT endpoint to persist a changed report ID
      #{PBI_DEPLOY_UPDATE_DATASET_ID}#    PUT endpoint to persist a changed dataset ID
      #{PBI_DEPLOY_XMLA_WORKSPACE_NAME}#  Workspace NAME used in the XMLA
                                          connection string for RLS (the
                                          workspace that hosts the models)

.PARAMETER AppID
    Application identifier passed to the config API; selects which
    application's datasets/reports/workspaces to deploy.

.PARAMETER Env
    Target environment name (e.g. TEST or PROD). Matched against the
    datasource config's `environment` field.

.PARAMETER PublishAll
    "true" (or 1/yes) deploys every dataset and report, bypassing git
    change detection. Default "false": only changed items are published.
    Typical setup: test pipeline passes "false", prod/main passes "true".

.PARAMETER RefreshTimeZone
    Time zone ID used for scheduled refresh (Windows time zone ID format,
    e.g. "UTC", "Pacific Standard Time", "Eastern Standard Time").
    Default: "UTC".

.EXAMPLE
    ./Deploy-PowerBI.ps1 -AppID 42 -Env TEST -PublishAll false

.EXAMPLE
    ./Deploy-PowerBI.ps1 -AppID 42 -Env PROD -PublishAll true -RefreshTimeZone "Pacific Standard Time"

.NOTES
    Author: Erik Landaverde / Toro Verde
    License: MIT
#>

# ------------------------------------------------------------
# Step 1 - Get all Power BI configurations from deployment config API
# ------------------------------------------------------------
param ([string]$AppID, [string]$Env, [string]$PublishAll = "false", [string]$RefreshTimeZone = "UTC")
$configApiReports = "#{PBI_DEPLOY_GET_REPORTS}#$AppID"
$configApiDatasets = "#{PBI_DEPLOY_GET_DATASETS}#$AppID"
$configApiWorkspaces = "#{PBI_DEPLOY_GET_WORKSPACES}#$AppID"
$configApiParameters = "#{PBI_DEPLOY_GET_PARAMS}#$AppID"
$configApiDatasource = "#{PBI_DEPLOY_GET_DATASOURCES}#"
$configApiUpdateReportId = "#{PBI_DEPLOY_UPDATE_REPORT_ID}#"
$configApiUpdateDatasetId = "#{PBI_DEPLOY_UPDATE_DATASET_ID}#"
$paginatedDatasetWorkspaceName = "#{PBI_DEPLOY_XMLA_WORKSPACE_NAME}#"
$apiKeyName = $env:API_KEY_NAME
$apiKeyValue = $env:API_KEY_VALUE
$configApiHeaders = @{
    "Accept" = "application/json"
    "${apiKeyName}" = "${apiKeyValue}"
}

$reports = Invoke-RestMethod -Uri $configApiReports -Headers $configApiHeaders
$datasets = Invoke-RestMethod -Uri $configApiDatasets -Headers $configApiHeaders
$workspaces = Invoke-RestMethod -Uri $configApiWorkspaces -Headers $configApiHeaders
$pbiParameters = Invoke-RestMethod -Uri $configApiParameters -Headers $configApiHeaders
$pbiDatasource = Invoke-RestMethod -Uri $configApiDatasource -Headers $configApiHeaders

# ---------------------------------------
# Step 2 - Install 'fabricps-pbip' module
# ---------------------------------------
# The FabricPS-PBIP module ships in the repo root. Two small patches are
# applied to the agent's workspace copy before import:
#   1. Strip a -ForegroundColor argument that breaks in some hosts.
#   2. Append ?updateMetadata=True to the updateDefinition call so
#      metadata/structural changes (e.g. column renames) are applied
#      without the Alm_InvalidRequest_PurgeRequired block, while keeping
#      the SAME dataset id (no delete/recreate).
$modulePath = "$PSScriptRoot\"
New-Item -ItemType Directory -Path $modulePath -Force | Out-Null
$moduleRoot = $PSScriptRoot   # repo root
$psd1Path   = Join-Path $moduleRoot "FabricPS-PBIP.psd1"
$psm1Path   = Join-Path $moduleRoot "FabricPS-PBIP.psm1"

$moduleScriptPath = "$modulePath\FabricPS-PBIP.psm1"
(Get-Content $moduleScriptPath) | ForEach-Object {
    if ($_ -match 'Write-Host .*?-ForegroundColor \$foregroundColor') {
        $_ -replace '-ForegroundColor \$foregroundColor', ''
    }
    elseif ($_ -match 'updateDefinition"' -and $_ -notmatch 'updateMetadata') {
        # Append ?updateMetadata=True to the updateDefinition call so metadata/structural
        # changes (e.g. column renames) are applied without the Alm_InvalidRequest_PurgeRequired
        # block, while keeping the SAME dataset id (no delete/recreate).
        $_ -replace 'updateDefinition"', 'updateDefinition?updateMetadata=True"'
    }
    else {
        $_
    }
} | Set-Content $psm1Path

Import-Module $psd1Path -Force

# ------------------------------------------------
# Step 3 - Set up Service Principle authentication
# ------------------------------------------------
$servicePrincipalAppId = $env:SERVICE_PRINCIPAL_APPID
$servicePrincipalSecret = $env:SERVICE_PRINCIPAL_SECRET
$tenantId = $env:TENANT_ID

Set-FabricAuthToken -servicePrincipalId $servicePrincipalAppId -servicePrincipalSecret $servicePrincipalSecret -tenantId $tenantId -reset

# ------------------------------------------------------------------------------
# Microsoft Graph helper - resolve an AD group display name to its object ID.
# AzureAD RLS members require the group's object ID; a name-only member makes
# SaveChanges() fail with "invalid rolememberships / MemberID must be specified".
# The service principal has been granted Groups.Read.All for this lookup.
# ------------------------------------------------------------------------------
$script:graphToken   = $null
$script:groupIdCache = @{}   # group name -> object id (avoid repeat Graph calls)

function Get-GraphToken {
    if ($script:graphToken) { return $script:graphToken }
    $body = @{
        client_id     = $servicePrincipalAppId
        client_secret = $servicePrincipalSecret
        scope         = "https://graph.microsoft.com/.default"
        grant_type    = "client_credentials"
    }
    $resp = Invoke-RestMethod -Method Post -Uri "https://login.microsoftonline.com/$tenantId/oauth2/v2.0/token" -Body $body -ContentType "application/x-www-form-urlencoded"
    $script:graphToken = $resp.access_token
    return $script:graphToken
}

function Get-AdGroupObjectId {
    param([Parameter(Mandatory)][string]$GroupName)
    $key = $GroupName.Trim()
    if ($script:groupIdCache.ContainsKey($key)) { return $script:groupIdCache[$key] }
    $headers = @{ Authorization = "Bearer $(Get-GraphToken)" }
    $escaped = $key.Replace("'", "''")
    $uri = "https://graph.microsoft.com/v1.0/groups?`$filter=displayName eq '$escaped'&`$select=id,displayName"
    $result = Invoke-RestMethod -Method Get -Uri $uri -Headers $headers
    $match = $result.value | Select-Object -First 1
    if (-not $match) {
        throw "AD group '$key' not found in Microsoft Graph (check the name and that the SP has Groups.Read.All)."
    }
    $script:groupIdCache[$key] = $match.id
    return $match.id
}

# ---------------------------------------------------------------------------------------
# Step 4 - Import Pbip item(s) into dataset/report workspace + rebind + update parameters
# ---------------------------------------------------------------------------------------
$reportWorkspace = $workspaces | Where-Object { $_.category -eq "Report"}
$datasetWorkspace = $workspaces | Where-Object { $_.category -eq "Dataset"}
$datasource = $pbiDatasource | Where-Object { $_.environment -eq $Env}
# Build the GLOBAL param hash from all params that have NO datasetpk (apply to every dataset).
$globalParamHash = @{}
foreach ($p in $pbiParameters) {
    if (-not $p.datasetpk) {
        $globalParamHash[$p.paramname] = $p.paramvalue
    }
}

Write-Host "[OK] -----> Report Workspace: $($reportWorkspace.workspaceId)"
Write-Host "[OK] -----> Dataset Workspace: $($datasetWorkspace.workspaceId)"
Write-Host "[OK] -----> Gateway ID: $($datasource.gatewayid)"
Write-Host "[OK] -----> Datasource ID: $($datasource.datasourceid)"
Write-Host "[OK] -----> Datasource Name: $($datasource.datasourcename)"
Write-Host "[OK] -----> Global parameters ($($globalParamHash.Count)):"
$globalParamHash.GetEnumerator() | ForEach-Object { Write-Host "[OK] -----> $($_.Key) - $($_.Value)" }

# -----------------------------------------------------------
# Build a lookup: dataset name -> semantic model folder path
# Supports:
# Dataset\<Name>.Semantic Model
# Dataset\<Parent>\<Name>.Semantic Model
# -----------------------------------------------------------
$semanticModelRoot = Join-Path $PSScriptRoot "Datasets"

$semanticModelFolders = Get-ChildItem -Path $semanticModelRoot -Directory -Recurse |
    Where-Object { $_.Name -match '\.SemanticModel$' }

$semanticModelPathByName = @{}
foreach($folder in $semanticModelFolders) {
    $datasetName = $folder.Name -replace '\.SemanticModel$', ''

    if (-not $semanticModelPathByName.ContainsKey($datasetName)) {
        $semanticModelPathByName[$datasetName] = $folder.FullName
    }
}

$semanticModelPathByName.GetEnumerator() |
    ForEach-Object { Write-Host "[MAP] $($_.Key) -> $($_.Value)" }

Write-Host "[OK] ------> Found $($semanticModelPathByName.Count) Semantic Model folder(s) under $semanticModelRoot"

# -----------------------------------------------------------
# Detect changed files between current commit and previous commit
# Only publish/refresh datasets and reports that actually changed.
# -----------------------------------------------------------
$changedFiles = @()
$gitDiffFailed = $false
try {
    $changedFiles = @(git diff --name-only HEAD~1 HEAD 2>$null)
    if ($LASTEXITCODE -ne 0) { throw "git diff failed" }
} catch {
    Write-Warning "[GIT] Could not determine changed files (shallow clone or first commit). All items will be published."
    $changedFiles = @()
    $gitDiffFailed = $true
}

Write-Host ""
Write-Host "[GIT] -----> Changed files ($($changedFiles.Count)):"
$changedFiles | ForEach-Object { Write-Host "  $_" }

# Extract dataset names that had file changes (paths like Datasets/.../<Name>.SemanticModel/*)
$changedDatasetNames = @($changedFiles | Where-Object { $_ -match '^Datasets/' } | ForEach-Object {
    if ($_ -match '([^/]+)\.(SemanticModel|Report|pbip)') {
        $Matches[1]
    }
} | Sort-Object -Unique)

# Extract report names that had file changes (.Report folders, .rdl files, or .pbip files)
$changedReportNames = @($changedFiles | Where-Object { $_ -match '^Reports/' } | ForEach-Object {
    if ($_ -match '([^/]+)\.Report') {
        $Matches[1]
    }
    elseif ($_ -match '([^/]+)\.rdl$') {
        [System.IO.Path]::GetFileNameWithoutExtension($_.Split('/')[-1])
    }
    elseif ($_ -match '^Reports/[^/]+/([^/]+)\.pbip$') {
        $Matches[1]
    }
} | Sort-Object -Unique)

# Only fall back to "publish everything" when git diff ACTUALLY failed (captured in the
# try/catch above). Do NOT re-read $LASTEXITCODE here - by this point it reflects some other
# command and is unreliable, which previously caused unintended full publishes on TEST.
#
# IMPORTANT: Use a DIFFERENT variable name to avoid overwriting the $PublishAll parameter
# (PowerShell variables are case-insensitive, so $publishAll and $PublishAll are the same!)
$shouldPublishAll = $gitDiffFailed

# Explicit override from the pipeline (-PublishAll). The prod/main pipeline passes "true"
# so the entire release is deployed regardless of git diff; test passes "false" to keep
# change detection. Accepts true/1/yes (case-insensitive); anything else = false.
if ($PublishAll -match '^(?i:true|1|yes)$') {
    Write-Host "[MODE] -----> PublishAll flag is '$PublishAll': publishing ALL datasets and reports (change detection bypassed)."
    $shouldPublishAll = $true
}

Write-Host "[DEBUG] gitDiffFailed=$gitDiffFailed, PublishAll param='$PublishAll', shouldPublishAll=$shouldPublishAll"

Write-Host "[GIT] -----> Changed datasets: $(if ($changedDatasetNames.Count -gt 0) { $changedDatasetNames -join ', ' } else { '(none)' })"
Write-Host "[GIT] -----> Changed reports: $(if ($changedReportNames.Count -gt 0) { $changedReportNames -join ', ' } else { '(none)' })"
if ($shouldPublishAll) { Write-Host "[GIT] -----> Fallback mode: publishing ALL items (git history unavailable)" }
Write-Host ""

# If no dataset or report files changed (and git worked fine), skip all publishing
if (-not $shouldPublishAll -and $changedDatasetNames.Count -eq 0 -and $changedReportNames.Count -eq 0) {
    Write-Host "[DONE] No dataset or report changes detected. Nothing to publish."
    exit 0
}

# Track any datasets/reports that could not be published so we can report them at the end.
$failures = [System.Collections.Generic.List[object]]::new()

# Loop to look for dataset items to publish
for ($i=0; $i -lt $datasets.Count; $i++) {
    Write-Host "************************************************************"
    $currentDatasetItem = $datasets[$i]
    $datasetNameFromDb = $currentDatasetItem.name

    if ($semanticModelPathByName.ContainsKey($datasetNameFromDb)) {
        $semanticModelPath = $semanticModelPathByName[$datasetNameFromDb];

        # --- Change detection: skip unchanged datasets/reports to save time ---
        $datasetChanged = $shouldPublishAll -or $datasetNameFromDb -in $changedDatasetNames

        # Check if any linked reports changed
        $linkedReportNames = @($reports | Where-Object { $_.datasetpk -eq $currentDatasetItem.datasetpk } | ForEach-Object { $_.reportname })
        $hasChangedReports = $false
        foreach ($rn in $linkedReportNames) {
            if ($shouldPublishAll -or $rn -in $changedReportNames) {
                $hasChangedReports = $true
                break
            }
        }

        # If neither dataset nor any of its linked reports changed, skip entirely
        if (-not $datasetChanged -and -not $hasChangedReports) {
            Write-Host "[SKIP] -----> ${datasetNameFromDb}: No dataset or report changes detected, skipping."
            continue
        }

        # If only reports changed (dataset untouched), skip import/refresh and just publish reports
        if (-not $datasetChanged -and $hasChangedReports) {
            Write-Host "[TASK] -----> ${datasetNameFromDb}: Dataset unchanged, publishing changed reports only (no import/refresh)"
            $actualDatasetId = $currentDatasetItem.datasetid

            $authToken = Get-FabricAuthToken
            $headers = @{
                'Content-Type'  = 'application/json'
                'Authorization' = "Bearer $authToken"
            }

            $reportRoot = Join-Path $PSScriptRoot "Reports"

            $reportFolders = @()
            if (Test-Path $reportRoot) {
                $reportFolders = Get-ChildItem -Path $reportRoot -Directory -Recurse |
                    Where-Object { $_.Name -match '\.Report$' }
            }

            $reportPathByName = @{}
            foreach ($folder in $reportFolders) {
                $reportName = $folder.Name -replace '\.Report$', ''
                if (-not $reportPathByName.ContainsKey($reportName)) {
                    $reportPathByName[$reportName] = $folder.FullName
                }
            }

            for ($j=0; $j -lt $reports.Count; $j++) {
                $currentReportItem = $reports[$j]
                if ($currentDatasetItem.datasetpk -eq $currentReportItem.datasetpk) {
                    $reportNameFromDb = $currentReportItem.reportname

                    # Only publish reports that actually changed
                    if ($reportNameFromDb -notin $changedReportNames) {
                        Write-Host "[SKIP] -----> ${reportNameFromDb}: Report unchanged, skipping."
                        continue
                    }

                    # --- Paginated report (RDL) ---
                    if ($currentReportItem.ispaginated -eq 1) {
                        Write-Host "[TASK] -----> ${reportNameFromDb}: Publishing paginated report (RDL) - report-only change"

                        $rdlFile = Get-ChildItem -Path $reportRoot -Recurse -Filter "*.rdl" |
                            Where-Object { $_.BaseName -eq $reportNameFromDb } | Select-Object -First 1

                        if (-not $rdlFile) {
                            Write-Host "[ERROR] -----> RDL file not found for '$reportNameFromDb' under $reportRoot"
                            $failures.Add([pscustomobject]@{ Name = $reportNameFromDb; Type = 'Report'; Stage = 'RDL lookup'; Reason = "RDL file not found under $reportRoot" })
                            continue
                        }

                        $rdlFileName = [System.IO.Path]::GetFileName($rdlFile.FullName)
                        $pbiHeaders = @{ 'Authorization' = "Bearer $authToken" }

                        # Delete existing report if it exists, then use Abort (cleanest for RDL imports)
                        $nameConflict = 'Abort'
                        try {
                            $existing = Invoke-RestMethod -Method Get -Headers $pbiHeaders -Uri "https://api.powerbi.com/v1.0/myorg/groups/$($reportWorkspace.workspaceId)/reports"
                            $existingReport = $existing.value | Where-Object { $_.name -eq $reportNameFromDb } | Select-Object -First 1
                            if ($existingReport) {
                                Write-Host "[TASK] -----> ${reportNameFromDb}: Deleting existing report $($existingReport.id) before re-import"
                                Invoke-RestMethod -Method Delete -Headers $pbiHeaders -Uri "https://api.powerbi.com/v1.0/myorg/groups/$($reportWorkspace.workspaceId)/reports/$($existingReport.id)"
                            }
                        } catch {
                            Write-Warning "[WARN] '$reportNameFromDb': Could not check/delete existing report - $_"
                        }

                        # Rewrite the RDL connection string to point at the correct environment dataset
                        $fileBody = Get-Content -LiteralPath $rdlFile.FullName -Encoding UTF8 -Raw

                        # Check if this paginated report has multiple datasources (DATASETGROUP populated)
                        if ($currentReportItem.DATASETGROUP) {
                            # Multi-datasource: split DATASETGROUP into PKs, look up each dataset ID, replace in order
                            $groupPks = $currentReportItem.DATASETGROUP -split ','
                            $catalogsInRdl = [regex]::Matches($fileBody, 'Initial Catalog=sobe_wowvirtualserver-([0-9a-fA-F\-]+)') | ForEach-Object { $_.Groups[1].Value } | Select-Object -Unique

                            Write-Host "[DEBUG] -----> DATASETGROUP PKs: $($groupPks -join ', ')"
                            Write-Host "[DEBUG] -----> Catalogs found in RDL: $($catalogsInRdl -join ', ')"

                            if ($catalogsInRdl.Count -eq $groupPks.Count) {
                                for ($k = 0; $k -lt $groupPks.Count; $k++) {
                                    $targetDataset = $datasets | Where-Object { $_.datasetpk -eq $groupPks[$k].Trim() }
                                    if ($targetDataset) {
                                        $oldCatalog = "sobe_wowvirtualserver-$($catalogsInRdl[$k])"
                                        $newCatalog = "sobe_wowvirtualserver-$($targetDataset.datasetid)"
                                        if ($oldCatalog -ne $newCatalog) {
                                            $fileBody = $fileBody.Replace($oldCatalog, $newCatalog)
                                            Write-Host "[OK] -----> ${reportNameFromDb}: Catalog[$k] rewritten: $oldCatalog -> $newCatalog"
                                        } else {
                                            Write-Host "[OK] -----> ${reportNameFromDb}: Catalog[$k] already correct: $newCatalog"
                                        }
                                    } else {
                                        Write-Warning "[WARN] '$reportNameFromDb': Dataset PK '$($groupPks[$k].Trim())' not found in datasets list"
                                    }
                                }
                            } else {
                                Write-Warning "[WARN] '$reportNameFromDb': DATASETGROUP count ($($groupPks.Count)) does not match catalogs in RDL ($($catalogsInRdl.Count)). Skipping rewrite."
                            }
                        } else {
                            # Single datasource: use datasetpk from the parent dataset item
                            $targetInitialCatalog = "sobe_wowvirtualserver-$($currentDatasetItem.datasetid)"
                            if ($fileBody -match [regex]::Escape($targetInitialCatalog)) {
                                Write-Host "[OK] -----> ${reportNameFromDb}: RDL already points to correct dataset, no replacement needed"
                            } else {
                                $fileBody = [regex]::Replace($fileBody, 'Initial Catalog=sobe_wowvirtualserver-[0-9a-fA-F\-]+', "Initial Catalog=$targetInitialCatalog")
                                Write-Host "[OK] -----> ${reportNameFromDb}: Connection string rewritten to Initial Catalog=$targetInitialCatalog"
                            }
                        }

                        # Publish the RDL via the Power BI imports API (multipart/form-data)
                        $boundary = [guid]::NewGuid().ToString()

                        $body = @"
---------FormBoundary$boundary
Content-Disposition: form-data; name="$rdlFileName"; filename="$rdlFileName"
Content-Type: application/rdl

$fileBody
---------FormBoundary$boundary--

"@
                        $importUri = "https://api.powerbi.com/v1.0/myorg/groups/$($reportWorkspace.workspaceId)/imports?datasetDisplayName=$rdlFileName&nameConflict=$nameConflict"

                        try {
                            $importResult = Invoke-RestMethod -Uri $importUri -Method Post -Headers $pbiHeaders -ContentType "multipart/form-data" -Body $body
                            Write-Host "[OK] -----> ${reportNameFromDb}: Paginated report published (conflict=$nameConflict)"

                            # The import may be async - poll until the report ID is available
                            $importId = $importResult.id
                            $reportId = $null
                            if ($importResult.reports -and $importResult.reports.Count -gt 0) {
                                $reportId = $importResult.reports[0].id
                            }

                            if (-not $reportId -and $importId) {
                                Write-Host "[TASK] -----> ${reportNameFromDb}: Waiting for import to complete..."
                                for ($poll = 0; $poll -lt 12; $poll++) {
                                    Start-Sleep -Seconds 5
                                    $importStatus = Invoke-RestMethod -Uri "https://api.powerbi.com/v1.0/myorg/groups/$($reportWorkspace.workspaceId)/imports/$importId" -Method Get -Headers $pbiHeaders
                                    if ($importStatus.reports -and $importStatus.reports.Count -gt 0) {
                                        $reportId = $importStatus.reports[0].id
                                        break
                                    }
                                }
                            }

                            Write-Host "[DEBUG] -----> Import ID: $importId, Report ID: $reportId"

                            # Auto-update DB with new report ID
                            if ($reportId -and $reportId -ne $currentReportItem.reportid) {
                                Write-Host "[TASK] -----> ${reportNameFromDb}: Report ID changed to $reportId, updating DB"
                                try {
                                    $updateReportBody = @{
                                        ReportPk = "$($currentReportItem.REPORTPK)"
                                        ReportID = $reportId
                                        ApplicationPk = "$AppID"
                                    } | ConvertTo-Json

                                    Invoke-RestMethod -Uri $configApiUpdateReportId -Method PUT -Headers @{
                                        "Content-Type" = "application/json"
                                        "${apiKeyName}" = "${apiKeyValue}"
                                    } -Body $updateReportBody

                                    Write-Host "[OK] -----> ${reportNameFromDb}: Report ID updated in DB"
                                }
                                catch {
                                    Write-Warning "[WARN] '$reportNameFromDb': Failed to update report ID in DB - $_"
                                    $failures.Add([pscustomobject]@{ Name = $reportNameFromDb; Type = 'Report'; Stage = 'DB Update'; Reason = "Failed to update reportid: $_" })
                                }
                            }
                        }
                        catch {
                            Write-Warning "[SKIP] '$reportNameFromDb': Paginated report publish failed - $_"
                            $failures.Add([pscustomobject]@{ Name = $reportNameFromDb; Type = 'Report'; Stage = 'RDL Import'; Reason = "$_" })
                        }

                        continue
                    }

                    # --- Standard PBIP report ---
                    if ($reportPathByName.ContainsKey($reportNameFromDb)) {
                        $reportPath = $reportPathByName[$reportNameFromDb]
                        Write-Host "[OK] ------> ${reportNameFromDb}: Importing report and binding to $($currentDatasetItem.name)"
                        $itemProperties = @{ semanticModelId = $actualDatasetId }

                        try {
                            $importReportResult = Import-FabricItem -workspaceId $reportWorkspace.workspaceId -path $reportPath -itemProperties $itemProperties
                            $newReportId = ($importReportResult | Where-Object { $_.id } | Select-Object -Last 1).id

                            # Auto-update DB with report ID if changed
                            if ($newReportId -and $newReportId -ne $currentReportItem.REPORTID) {
                                Write-Host "[TASK] -----> ${reportNameFromDb}: Report ID changed to $newReportId, updating DB"
                                try {
                                    $updateReportBody = @{
                                        ReportPk = "$($currentReportItem.REPORTPK)"
                                        ReportID = $newReportId
                                        ApplicationPk = "$AppID"
                                    } | ConvertTo-Json

                                    Invoke-RestMethod -Uri $configApiUpdateReportId -Method PUT -Headers @{
                                        "Content-Type" = "application/json"
                                        "${apiKeyName}" = "${apiKeyValue}"
                                    } -Body $updateReportBody

                                    Write-Host "[OK] -----> ${reportNameFromDb}: Report ID updated in DB"
                                }
                                catch {
                                    Write-Warning "[WARN] '$reportNameFromDb': Failed to update report ID in DB - $_"
                                    $failures.Add([pscustomobject]@{ Name = $reportNameFromDb; Type = 'Report'; Stage = 'DB Update'; Reason = "Failed to update reportid: $_" })
                                }
                            }
                        } catch {
                            Write-Warning "[SKIP] Report '$reportNameFromDb' import failed - $_"
                            $failures.Add([pscustomobject]@{ Name = $reportNameFromDb; Type = 'Report'; Stage = 'Import'; Reason = "$_" })
                        }
                    } else {
                        Write-Host "[ERROR] -----> Report folder not found for '$reportNameFromDb' under $reportRoot"
                        $failures.Add([pscustomobject]@{ Name = $reportNameFromDb; Type = 'Report'; Stage = 'Folder lookup'; Reason = "Report folder not found under $reportRoot" })
                    }
                }
            }
            continue
        }

        Write-Host "[TASK] -----> ${datasetNameFromDb}: Updating parameters and importing Semantic Model"
        $authToken = Get-FabricAuthToken
        $headers = @{
            'Content-Type'  = 'application/json'
            'Authorization' = "Bearer $authToken"
        }

        # TakeOver only works if the dataset already exists. On a FIRST publish (or after the
        # model was deleted) there is nothing to take over - Import-FabricItem will create it.
        # DMTS_MonikerTakeOverNotInGroupError here just means "not there yet", so do not fail.
        $takeOverSucceeded = $false
        try {
            Invoke-RestMethod -Uri "https://api.powerbi.com/v1.0/myorg/groups/$($datasetWorkspace.workspaceid)/datasets/$($currentDatasetItem.datasetid)/Default.TakeOver" -Method Post -Headers $headers -Body ""
            $takeOverSucceeded = $true
        }
        catch {
            Write-Warning "[WARN] '$datasetNameFromDb': TakeOver skipped (dataset not in workspace yet - it will be created on import)."
        }

        # --- Clean model.bim: delete any stray characters before the first '{'. ---
        # Only acts if the file does NOT already start with '{' (e.g. '1{' or '#6{').
        # Agent workspace copy only - the repo/source is never modified or committed.
        $bimPath = Join-Path $semanticModelPath "model.bim"
        if (Test-Path -LiteralPath $bimPath) {
            $bimRaw = Get-Content -LiteralPath $bimPath -Raw
            $braceIndex = $bimRaw.IndexOf('{')
            if ($braceIndex -lt 0) {
                Write-Warning "[SKIP] '$datasetNameFromDb': model.bim has no '{' - file is empty or not JSON: $bimPath"
                $failures.Add([pscustomobject]@{ Name = $datasetNameFromDb; Type = 'Dataset'; Stage = 'JSON validation'; Reason = 'model.bim has no opening brace (empty or not JSON)' })
                continue
            }
            elseif ($braceIndex -gt 0) {
                $junk = $bimRaw.Substring(0, $braceIndex)
                Write-Warning "[CLEAN] '$datasetNameFromDb': removing $braceIndex leading char(s) ['$junk'] before the first '{'."
                [System.IO.File]::WriteAllText($bimPath, $bimRaw.Substring($braceIndex), (New-Object System.Text.UTF8Encoding($false)))
            }
            else {
                Write-Host "[OK] -----> '$datasetNameFromDb': model.bim already starts with '{'; no cleanup needed."
            }

            # --- Validate the whole JSON. Leading-'{' trim can't catch mid-file corruption
            #     (e.g. stray '35der",' injected further down). If it won't parse, skip this item. ---
            # NOTE: -AsHashtable is REQUIRED here. Without it, ConvertFrom-Json builds a
            # case-INSENSITIVE PSObject and throws on models that legitimately have two
            # columns differing only by case (e.g. 'user_ID' vs 'user_id'), even
            # though the JSON is perfectly valid. -AsHashtable preserves case-distinct keys.
            $bimForCheck = Get-Content -LiteralPath $bimPath -Raw
            try {
                $null = $bimForCheck | ConvertFrom-Json -AsHashtable -ErrorAction Stop
            }
            catch {
                Write-Warning "[SKIP] '$datasetNameFromDb': model.bim is not valid JSON - $($_.Exception.Message)"
                $failures.Add([pscustomobject]@{ Name = $datasetNameFromDb; Type = 'Dataset'; Stage = 'JSON validation'; Reason = $_.Exception.Message })
                continue
            }
        }

        # Merge global + dataset-specific params
        $paramHash = @{}
        foreach ($k in $globalParamHash.Keys) { $paramHash[$k] = $globalParamHash[$k] }
        $datasetSpecificParams = @($pbiParameters | Where-Object { "$($_.datasetpk)" -eq "$($currentDatasetItem.datasetpk)" })
        foreach ($p in $datasetSpecificParams) {
            $paramHash[$p.paramname] = $p.paramvalue
            Write-Host "[OK] -----> ${datasetNameFromDb}: dataset-specific param $($p.paramname) - $($p.paramvalue)"
        }

        function Invoke-WithRetry {
            param (
                [ScriptBlock]$Script,
                [int]$MaxAttempts = 3,
                [int]$DelaySeconds = 5
            )

            for ($i = 1; $i -le $MaxAttempts; $i++) {
                try {
                    return & $Script
                } catch {
                    Write-Warning "Attempt $i of $MaxAttempts failed: $_"

                    if ($i -eq $MaxAttempts) {
                        Write-Error "All $MaxAttempts attempts failed. Stopping script."
                        throw
                    } else {
                        Start-Sleep -Seconds $DelaySeconds
                    }
                }
            }
        }

        # Capture what Import-FabricItem returns (@{id; displayName; type}) so we use the REAL
        # dataset id for everything downstream - not the (possibly stale) id from the DB.
        $actualDatasetId = $null
        try {
            $importResult = Invoke-WithRetry {
                Import-FabricItem -workspaceId $datasetWorkspace.workspaceid -path $semanticModelPath
            }
            $actualDatasetId = ($importResult | Where-Object { $_.id } | Select-Object -Last 1).id
        } catch {
            Write-Warning "[SKIP] '$datasetNameFromDb': semantic model import failed after retries - $_"
            $failures.Add([pscustomobject]@{ Name = $datasetNameFromDb; Type = 'Dataset'; Stage = 'Import'; Reason = "$_" })
            continue
        }

        # Also publish the local .Report that lives alongside the .SemanticModel (developer unit test report)
        $localReportPath = $semanticModelPath -replace '\.SemanticModel$', '.Report'
        if (Test-Path $localReportPath) {
            Write-Host "[TASK] -----> ${datasetNameFromDb}: Publishing local report from $localReportPath"
            $itemProperties = @{ semanticModelId = $actualDatasetId }
            try {
                Invoke-WithRetry {
                    Import-FabricItem -workspaceId $datasetWorkspace.workspaceid -path $localReportPath -itemProperties $itemProperties
                }
                Write-Host "[OK] -----> ${datasetNameFromDb}: Local report published"
            } catch {
                Write-Warning "[WARN] '$datasetNameFromDb': Local report import failed - $_"
                $failures.Add([pscustomobject]@{ Name = $datasetNameFromDb; Type = 'Report'; Stage = 'Local Report Import'; Reason = "$_" })
            }
        }

        if (-not $actualDatasetId) {
            Write-Warning "[WARN] '$datasetNameFromDb': could not read dataset id from import result; falling back to DB value."
            $actualDatasetId = $currentDatasetItem.datasetid
        }

        # If the live id differs from what the DB has, shout about it - the DB needs updating.
        if ($actualDatasetId -ne $currentDatasetItem.datasetid) {
            Write-Host ""
            Write-Host "############################################################"
            Write-Host "[AUTO-UPDATE] Dataset id changed for '$datasetNameFromDb'"
            Write-Host "    Old (in DB) : $($currentDatasetItem.datasetid)"
            Write-Host "    New (live)  : $actualDatasetId"
            Write-Host "    -> Updating DB via API..."
            Write-Host "############################################################"
            Write-Host ""

            try {
                $updateBody = @{
                    DatasetPk = $currentDatasetItem.datasetpk
                    DatasetID = $actualDatasetId
                    ApplicationPk = $AppID
                } | ConvertTo-Json

                Invoke-RestMethod -Uri $configApiUpdateDatasetId -Method PUT -Headers @{
                    "Content-Type" = "application/json"
                    "${apiKeyName}" = "${apiKeyValue}"
                } -Body $updateBody

                Write-Host "[OK] -----> Dataset ID updated in DB for '$datasetNameFromDb'"
            }
            catch {
                Write-Warning "[WARN] '$datasetNameFromDb': Failed to auto-update dataset ID in DB - $_"
                $failures.Add([pscustomobject]@{ Name = $datasetNameFromDb; Type = 'Dataset'; Stage = 'DB Update'; Reason = "Failed to update datasetid: $_" })
            }
        }

        # --- Secondary TakeOver using the ACTUAL dataset id post-import ---
        # Only runs if the pre-import TakeOver was skipped or failed (e.g. empty/stale DB id
        # or first-time publish). Ensures the service principal is the owner before bind/refresh.
        if (-not $takeOverSucceeded) {
            Write-Host "[TASK] -----> ${datasetNameFromDb}: Taking ownership of dataset (post-import) using live id $actualDatasetId"
            try {
                Invoke-RestMethod -Uri "https://api.powerbi.com/v1.0/myorg/groups/$($datasetWorkspace.workspaceid)/datasets/$actualDatasetId/Default.TakeOver" -Method Post -Headers $headers -Body ""
                Write-Host "[OK] -----> ${datasetNameFromDb}: TakeOver succeeded (post-import)"
            }
            catch {
                Write-Warning "[WARN] '$datasetNameFromDb': Post-import TakeOver failed - $_. BindToGateway may fail if SP is not the owner."
            }
        }

        # --- Update parameters via Power BI REST API ---
        if ($paramHash.Count -gt 0) {
            Write-Host "[TASK] -----> ${datasetNameFromDb}: Updating parameters via API ($($paramHash.Count) params)"
            $updateDetails = @($paramHash.GetEnumerator() | ForEach-Object {
                @{ name = $_.Key; newValue = [string]$_.Value }
            })
            $updateBody = @{ updateDetails = $updateDetails } | ConvertTo-Json -Depth 3
            try {
                Invoke-RestMethod -Uri "https://api.powerbi.com/v1.0/myorg/groups/$($datasetWorkspace.workspaceid)/datasets/$actualDatasetId/Default.UpdateParameters" -Method Post -Headers $headers -Body $updateBody -ContentType "application/json"
                Write-Host "[OK] -----> ${datasetNameFromDb}: Parameters updated"
            }
            catch {
                Write-Warning "[WARN] '$datasetNameFromDb': UpdateParameters failed - $_"
                $failures.Add([pscustomobject]@{ Name = $datasetNameFromDb; Type = 'Dataset'; Stage = 'UpdateParameters'; Reason = "$_" })
            }
        }

        Write-Host "[TASK] -----> $($currentDatasetItem.name): Binding to cloud connection $($datasource.datasourcename)"
        $body = @{
            "gatewayObjectId"= "$($datasource.gatewayid)";
            "datasourceObjectIds" = @("$($datasource.datasourceid)")
        } | ConvertTo-Json
        try {
            Invoke-RestMethod -Headers $headers -Uri "https://api.powerbi.com/v1.0/myorg/groups/$($datasetWorkspace.workspaceid)/datasets/$actualDatasetId/Default.BindToGateway" -Method Post -Body $body
        }
        catch {
            # Common for DirectQuery models whose internal connection moniker doesn't exist in this environment (DMTS_MonikerNotFoundError).
            Write-Warning "[SKIP] '$datasetNameFromDb': BindToGateway failed - $_"
            $failures.Add([pscustomobject]@{ Name = $datasetNameFromDb; Type = 'Dataset'; Stage = 'BindToGateway'; Reason = "$_" })
            continue
        }

        # --- Set RLS role members via XMLA/TOM if RLSGROUPS is configured in the DB ---
        # Clears existing members on the model role and re-adds the AD group names from the DB
        # (DB is the source of truth). AD group NAMES are used (e.g. EXAMPLE_RLS_GROUP), not object IDs.
        # NOTE: RLS must be set BEFORE refresh to avoid XMLA blocking while refresh is in progress.
        if ($currentDatasetItem.RLSGROUPS) {
            Write-Host "[TASK] -----> ${datasetNameFromDb}: Setting RLS members (groups: $($currentDatasetItem.RLSGROUPS))"
            try {
                # Load the TOM assembly from the local .nuget folder
                $tomDllPath = Join-Path $PSScriptRoot ".nuget\Microsoft.AnalysisServices.19.94.1.1\lib\net6.0\Microsoft.AnalysisServices.Tabular.dll"
                Add-Type -Path $tomDllPath

                # Connect to the XMLA endpoint using the service principal (workspace NAME, not id)
                $xmlaConnStr = "Data Source=powerbi://api.powerbi.com/v1.0/myorg/$paginatedDatasetWorkspaceName;User ID=app:$servicePrincipalAppId@$tenantId;Password=$servicePrincipalSecret"
                $tomServer = New-Object Microsoft.AnalysisServices.Tabular.Server
                $tomServer.Connect($xmlaConnStr)

                $tomDb = $tomServer.Databases.GetByName($datasetNameFromDb)
                $tomModel = $tomDb.Model

                if ($tomModel.Roles.Count -eq 0) {
                    Write-Warning "[WARN] '$datasetNameFromDb': No RLS role defined in the model; cannot set members."
                    $failures.Add([pscustomobject]@{ Name = $datasetNameFromDb; Type = 'Dataset'; Stage = 'RLS'; Reason = 'No RLS role defined in model' })
                } else {
                    $tomRole = $tomModel.Roles[0]

                    # Clear existing members.
                    # Pin the collection to a variable first: when a role has exactly ONE
                    # member, PowerShell unwraps $tomRole.Members to the single
                    # ExternalModelRoleMember, and calling .RemoveAt() on that item fails
                    # ('does not contain a method named RemoveAt'). Assigning to a variable
                    # preserves the real ModelRoleMemberCollection, whose .Clear() empties it.
                    $tomMembers = $tomRole.Members
                    $tomMembers.Clear()

                    # Re-add the AD group members. For AzureAD external role members the object ID
                    # must be supplied via MemberName as "obj:<object-id>@<tenant-id>". A name-only
                    # member makes SaveChanges() fail with "invalid rolememberships / MemberID must
                    # be specified". The object ID is resolved from Microsoft Graph (SP has Groups.Read.All).
                    $rlsGroups = $currentDatasetItem.RLSGROUPS -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ }
                    foreach ($grp in $rlsGroups) {
                        $groupObjectId = Get-AdGroupObjectId -GroupName $grp
                        $member = New-Object Microsoft.AnalysisServices.Tabular.ExternalModelRoleMember
                        $member.MemberType = [Microsoft.AnalysisServices.Tabular.RoleMemberType]::Group
                        $member.MemberName = "obj:$groupObjectId@$tenantId"
                        $member.IdentityProvider = "AzureAD"
                        $tomRole.Members.Add($member)
                        Write-Host "[OK] -----> ${datasetNameFromDb}: RLS member '$grp' (obj:$groupObjectId) added"
                    }

                    $tomModel.SaveChanges()
                    Write-Host "[OK] -----> ${datasetNameFromDb}: RLS members set on role '$($tomRole.Name)' ($($rlsGroups.Count) group(s))"
                }

                $tomServer.Disconnect()
            }
            catch {
                Write-Warning "[WARN] '$datasetNameFromDb': Failed to set RLS members - $_"
                $failures.Add([pscustomobject]@{ Name = $datasetNameFromDb; Type = 'Dataset'; Stage = 'RLS'; Reason = "$_" })
            }
        }

        # --- Set the scheduled refresh if REFRESHDAYS and REFRESHTIMES are configured in the DB ---
        if ($currentDatasetItem.REFRESHDAYS -and $currentDatasetItem.REFRESHTIMES) {
            Write-Host "[TASK] -----> ${datasetNameFromDb}: Setting refresh schedule (days: $($currentDatasetItem.REFRESHDAYS), times: $($currentDatasetItem.REFRESHTIMES))"
            try {
                $scheduleBody = @{
                    value = @{
                        days            = @($currentDatasetItem.REFRESHDAYS -split ',' | ForEach-Object { $_.Trim() })
                        times           = @($currentDatasetItem.REFRESHTIMES -split ',' | ForEach-Object { $_.Trim() })
                        enabled         = $true
                        localTimeZoneId = $RefreshTimeZone
                        notifyOption    = "NoNotification"
                    }
                } | ConvertTo-Json -Depth 5

                Invoke-RestMethod -Uri "https://api.powerbi.com/v1.0/myorg/groups/$($datasetWorkspace.workspaceId)/datasets/$actualDatasetId/refreshSchedule" -Method PATCH -Headers $headers -Body $scheduleBody
                Write-Host "[OK] -----> ${datasetNameFromDb}: Refresh schedule set"
            }
            catch {
                Write-Warning "[WARN] '$datasetNameFromDb': Failed to set refresh schedule - $_"
                $failures.Add([pscustomobject]@{ Name = $datasetNameFromDb; Type = 'Dataset'; Stage = 'Refresh Schedule'; Reason = "$_" })
            }
        }

        # --- Trigger dataset refresh (async - fires and returns immediately) ---
        # This must be LAST so RLS and schedule are set before refresh starts.
        Write-Host "[TASK] -----> ${datasetNameFromDb}: Refreshing dataset"
        try {
            Invoke-RestMethod -Uri "https://api.powerbi.com/v1.0/myorg/groups/$($datasetWorkspace.workspaceId)/datasets/$actualDatasetId/refreshes" -Method POST -Headers $headers  -Body ""
        }
        catch {
            # Refresh failure is non-fatal - the model is bound; record it and still proceed to reports.
            Write-Warning "[WARN] '$datasetNameFromDb': dataset refresh failed - $_"
            $failures.Add([pscustomobject]@{ Name = $datasetNameFromDb; Type = 'Dataset'; Stage = 'Refresh'; Reason = "$_" })
        }

        # -----------------------------------------------------------
        # Build a lookup: report name -> report folder path
        # Supports:
        # Report\<Name>.Report
        # Report\<Parent>\<Name>.Report
        # -----------------------------------------------------------
        $reportRoot = Join-Path $PSScriptRoot "Reports"

        $reportFolders = @()
        if (Test-Path $reportRoot) {
            $reportFolders = Get-ChildItem -Path $reportRoot -Directory -Recurse |
                Where-Object { $_.Name -match '\.Report$' }
        }

        $reportPathByName = @{}
        foreach ($folder in $reportFolders) {
            $reportName = $folder.Name -replace '\.Report$', ''

            if (-not $reportPathByName.ContainsKey($reportName)) {
                $reportPathByName[$reportName] = $folder.FullName
            }
        }

        Write-Host "[OK] -----> Found $($reportPathByName.Count) Report folder(s) under $reportRoot"

        for ($j=0; $j -lt $reports.Count; $j++) {
            $currentReportItem = $reports[$j]
            if ($currentDatasetItem.datasetpk -eq $currentReportItem.datasetpk) {
                $reportNameFromDb = $currentReportItem.reportname

                # --- Paginated report (RDL) ---
                if ($currentReportItem.ispaginated -eq 1) {
                    Write-Host "[TASK] -----> ${reportNameFromDb}: Publishing paginated report (RDL)"

                    # Find .rdl file by report name
                    $rdlFile = Get-ChildItem -Path $reportRoot -Recurse -Filter "*.rdl" |
                        Where-Object { $_.BaseName -eq $reportNameFromDb } | Select-Object -First 1

                    if (-not $rdlFile) {
                        Write-Host "[ERROR] -----> RDL file not found for '$reportNameFromDb' under $reportRoot"
                        $failures.Add([pscustomobject]@{ Name = $reportNameFromDb; Type = 'Report'; Stage = 'RDL lookup'; Reason = "RDL file not found under $reportRoot" })
                        continue
                    }

                    Write-Host "[OK] -----> Found RDL: $($rdlFile.FullName)"

                    $rdlFileName = [System.IO.Path]::GetFileName($rdlFile.FullName)
                    $authToken = Get-FabricAuthToken
                    $pbiHeaders = @{ 'Authorization' = "Bearer $authToken" }

                    # Delete existing report if present, then use Abort (cleanest for RDL imports)
                    $nameConflict = 'Abort'
                    try {
                        $existing = Invoke-RestMethod -Method Get -Headers $pbiHeaders -Uri "https://api.powerbi.com/v1.0/myorg/groups/$($reportWorkspace.workspaceId)/reports"
                        $existingReport = $existing.value | Where-Object { $_.name -eq $reportNameFromDb } | Select-Object -First 1
                        if ($existingReport) {
                            Write-Host "[TASK] -----> ${reportNameFromDb}: Deleting existing report $($existingReport.id) before re-import"
                            Invoke-RestMethod -Method Delete -Headers $pbiHeaders -Uri "https://api.powerbi.com/v1.0/myorg/groups/$($reportWorkspace.workspaceId)/reports/$($existingReport.id)"
                        }
                    } catch {
                        Write-Warning "[WARN] '$reportNameFromDb': Could not check/delete existing report - $_"
                    }

                    # Rewrite the RDL connection string to point at the correct environment dataset
                    $fileBody = Get-Content -LiteralPath $rdlFile.FullName -Encoding UTF8 -Raw

                    # Check if this paginated report has multiple datasources (DATASETGROUP populated)
                    if ($currentReportItem.DATASETGROUP) {
                        # Multi-datasource: split DATASETGROUP into PKs, look up each dataset ID, replace in order
                        $groupPks = $currentReportItem.DATASETGROUP -split ','
                        $catalogsInRdl = [regex]::Matches($fileBody, 'Initial Catalog=sobe_wowvirtualserver-([0-9a-fA-F\-]+)') | ForEach-Object { $_.Groups[1].Value } | Select-Object -Unique

                        Write-Host "[DEBUG] -----> DATASETGROUP PKs: $($groupPks -join ', ')"
                        Write-Host "[DEBUG] -----> Catalogs found in RDL: $($catalogsInRdl -join ', ')"

                        if ($catalogsInRdl.Count -eq $groupPks.Count) {
                            for ($k = 0; $k -lt $groupPks.Count; $k++) {
                                $targetDataset = $datasets | Where-Object { $_.datasetpk -eq $groupPks[$k].Trim() }
                                if ($targetDataset) {
                                    $oldCatalog = "sobe_wowvirtualserver-$($catalogsInRdl[$k])"
                                    $newCatalog = "sobe_wowvirtualserver-$($targetDataset.datasetid)"
                                    if ($oldCatalog -ne $newCatalog) {
                                        $fileBody = $fileBody.Replace($oldCatalog, $newCatalog)
                                        Write-Host "[OK] -----> ${reportNameFromDb}: Catalog[$k] rewritten: $oldCatalog -> $newCatalog"
                                    } else {
                                        Write-Host "[OK] -----> ${reportNameFromDb}: Catalog[$k] already correct: $newCatalog"
                                    }
                                } else {
                                    Write-Warning "[WARN] '$reportNameFromDb': Dataset PK '$($groupPks[$k].Trim())' not found in datasets list"
                                }
                            }
                        } else {
                            Write-Warning "[WARN] '$reportNameFromDb': DATASETGROUP count ($($groupPks.Count)) does not match catalogs in RDL ($($catalogsInRdl.Count)). Skipping rewrite."
                        }
                    } else {
                        # Single datasource: use the actual dataset ID from import
                        $targetInitialCatalog = "sobe_wowvirtualserver-$actualDatasetId"
                        if ($fileBody -match [regex]::Escape($targetInitialCatalog)) {
                            Write-Host "[OK] -----> ${reportNameFromDb}: RDL already points to correct dataset, no replacement needed"
                        } else {
                            $fileBody = [regex]::Replace($fileBody, 'Initial Catalog=sobe_wowvirtualserver-[0-9a-fA-F\-]+', "Initial Catalog=$targetInitialCatalog")
                            Write-Host "[OK] -----> ${reportNameFromDb}: Connection string rewritten to Initial Catalog=$targetInitialCatalog"
                        }
                    }

                    # Publish the RDL via the Power BI imports API (multipart/form-data)
                    $boundary = [guid]::NewGuid().ToString()

                    $body = @"
---------FormBoundary$boundary
Content-Disposition: form-data; name="$rdlFileName"; filename="$rdlFileName"
Content-Type: application/rdl

$fileBody
---------FormBoundary$boundary--

"@
                    $importUri = "https://api.powerbi.com/v1.0/myorg/groups/$($reportWorkspace.workspaceId)/imports?datasetDisplayName=$rdlFileName&nameConflict=$nameConflict"

                    try {
                        $importResult = Invoke-RestMethod -Uri $importUri -Method Post -Headers $pbiHeaders -ContentType "multipart/form-data" -Body $body
                        Write-Host "[OK] -----> ${reportNameFromDb}: Paginated report published (conflict=$nameConflict)"

                        # The import may be async - poll until the report ID is available
                        $importId = $importResult.id
                        $reportId = $null
                        if ($importResult.reports -and $importResult.reports.Count -gt 0) {
                            $reportId = $importResult.reports[0].id
                        }

                        if (-not $reportId -and $importId) {
                            Write-Host "[TASK] -----> ${reportNameFromDb}: Waiting for import to complete..."
                            for ($poll = 0; $poll -lt 12; $poll++) {
                                Start-Sleep -Seconds 5
                                $importStatus = Invoke-RestMethod -Uri "https://api.powerbi.com/v1.0/myorg/groups/$($reportWorkspace.workspaceId)/imports/$importId" -Method Get -Headers $pbiHeaders
                                if ($importStatus.reports -and $importStatus.reports.Count -gt 0) {
                                    $reportId = $importStatus.reports[0].id
                                    break
                                }
                            }
                        }

                        Write-Host "[DEBUG] -----> Import ID: $importId, Report ID: $reportId"

                        # Auto-update DB with new report ID
                        if ($reportId -and $reportId -ne $currentReportItem.reportid) {
                            Write-Host "[TASK] -----> ${reportNameFromDb}: Report ID changed to $reportId, updating DB"
                            try {
                                $updateReportBody = @{
                                    ReportPk = "$($currentReportItem.reportpk)"
                                    ReportID = $reportId
                                    ApplicationPk = "$AppID"
                                } | ConvertTo-Json

                                Invoke-RestMethod -Uri $configApiUpdateReportId -Method PUT -Headers @{
                                    "Content-Type" = "application/json"
                                    "${apiKeyName}" = "${apiKeyValue}"
                                } -Body $updateReportBody

                                Write-Host "[OK] -----> ${reportNameFromDb}: Report ID updated in DB"
                            }
                            catch {
                                Write-Warning "[WARN] '$reportNameFromDb': Failed to update report ID in DB - $_"
                                $failures.Add([pscustomobject]@{ Name = $reportNameFromDb; Type = 'Report'; Stage = 'DB Update'; Reason = "Failed to update reportid: $_" })
                            }
                        }
                    }
                    catch {
                        Write-Warning "[SKIP] '$reportNameFromDb': Paginated report publish failed - $_"
                        $failures.Add([pscustomobject]@{ Name = $reportNameFromDb; Type = 'Report'; Stage = 'RDL Import'; Reason = "$_" })
                    }

                    continue
                }

                # --- Standard PBIP report ---
                if ($reportPathByName.ContainsKey($reportNameFromDb)) {
                    $reportPath = $reportPathByName[$reportNameFromDb]
                    Write-Host "[OK] ------> ${reportNameFromDb}: Importing report from ${reportPath} and binding to $($currentDatasetItem.name)"
                    # Bind the report to the dataset we ACTUALLY just published (live id),
                    # so reports rebind correctly even before the DB datasetid is updated.
                    $itemProperties = @{ semanticModelId = $actualDatasetId }

                    try {
                        $importReportResult = Invoke-WithRetry {
                            Import-FabricItem -workspaceId $reportWorkspace.workspaceId -path $reportPath -itemProperties $itemProperties
                        }
                        $newReportId = ($importReportResult | Where-Object { $_.id } | Select-Object -Last 1).id

                        # Auto-update DB with report ID if changed
                        if ($newReportId -and $newReportId -ne $currentReportItem.REPORTID) {
                            Write-Host "[TASK] -----> ${reportNameFromDb}: Report ID changed to $newReportId, updating DB"
                            try {
                                $updateReportBody = @{
                                    ReportPk = "$($currentReportItem.REPORTPK)"
                                    ReportID = $newReportId
                                    ApplicationPk = "$AppID"
                                } | ConvertTo-Json

                                Invoke-RestMethod -Uri $configApiUpdateReportId -Method PUT -Headers @{
                                    "Content-Type" = "application/json"
                                    "${apiKeyName}" = "${apiKeyValue}"
                                } -Body $updateReportBody

                                Write-Host "[OK] -----> ${reportNameFromDb}: Report ID updated in DB"
                            }
                            catch {
                                Write-Warning "[WARN] '$reportNameFromDb': Failed to update report ID in DB - $_"
                                $failures.Add([pscustomobject]@{ Name = $reportNameFromDb; Type = 'Report'; Stage = 'DB Update'; Reason = "Failed to update reportid: $_" })
                            }
                        }
                    } catch {
                        Write-Warning "[SKIP] Report '$reportNameFromDb' import failed - $_"
                        $failures.Add([pscustomobject]@{ Name = $reportNameFromDb; Type = 'Report'; Stage = 'Import'; Reason = "$_" })
                    }
                } else {
                    Write-Host "[ERROR] -----> Report folder not found for '$reportNameFromDb' under $reportRoot"
                    $failures.Add([pscustomobject]@{ Name = $reportNameFromDb; Type = 'Report'; Stage = 'Folder lookup'; Reason = "Report folder not found under $reportRoot" })
                }
            }
        }
    } else {
        Write-Host "[ERROR] -----> Not found: .\Datasets\$($currentDatasetItem.name).SemanticModel"
        $failures.Add([pscustomobject]@{ Name = $currentDatasetItem.name; Type = 'Dataset'; Stage = 'Folder lookup'; Reason = 'Semantic model folder not found in repo' })
    }
}

# ============================================================
# Summary of anything that could not be published
# ============================================================
Write-Host ""
Write-Host "************************************************************"
if ($failures.Count -eq 0) {
    Write-Host "[DONE] All datasets and reports processed with no failures."
} else {
    Write-Warning "[DONE] Completed with $($failures.Count) failure(s). The following item(s) were skipped:"
    foreach ($f in $failures) {
        Write-Warning "  - [$($f.Type)] '$($f.Name)' failed at '$($f.Stage)': $($f.Reason)"
    }
    # Skipped items are logged above as warnings, but the run is treated as a SUCCESS so the
    # pipeline goes green. Review the warning list to see what still needs attention.
}
