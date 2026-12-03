#requires -Version 7.4
<# Receives a freshly generated plan on stdin. No connection unless -Apply.
   Derived from the Brightfields task interactive uploader; restricted to Test34.
   Never creates sites/lists/columns, never updates or deletes existing items. #>
[CmdletBinding()]
param([switch]$Apply, [switch]$ValidateOnly)
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

$allowedSite = 'https://terraphase.sharepoint.com/sites/Test34'
$allowedLists = @{client = 'ClientDatabase Test'; project = 'ProjectDatabase Test'; task = 'TaskDatabase Test'}
$keyFields = @{client = @('ClientNumber'); project = @('ClientNumber', 'ProjectNumber'); task = @('ClientNumber', 'ProjectNumber', 'TaskPhaseNumber')}
$allowedFields = @{
    client = @('Title', 'ClientNumber', 'ClientName', 'AjeraClientKey', 'ClientType', 'ConcurrentWithAjera', 'Status', 'ActiveClient')
    project = @('Title', 'ProjectName', 'ClientNumber', 'ProjectNumber', 'AjeraProjectKey', 'BillingDepartment', 'ClientManager', 'ProjectManager', 'JobLocation_Street1', 'JobLocation_State', 'JobLocation_City', 'ConcurrentWithAjera', 'Status', 'ActiveProject', 'ClientDatabaseID')
    task = @('Title', 'TaskName', 'ClientNumber', 'ProjectNumber', 'TaskPhaseNumber', 'AjeraTaskKey', 'BillingManager', 'TaskType1', 'TaskBillingType', 'Status', 'TaskPhaseActive', 'WorkHold', 'ConcurrentWithAjera', 'TaskManager', 'Task_City', 'Task_State', 'Task_County', 'ClientDatabaseID', 'ProjectDatabaseID')
}
$numberFields = @('AjeraClientKey', 'AjeraProjectKey', 'AjeraTaskKey', 'ClientDatabaseID', 'ProjectDatabaseID')
$booleanFields = @('ConcurrentWithAjera', 'ActiveClient', 'ActiveProject', 'TaskPhaseActive', 'WorkHold')

function Get-BusinessKey {
    param([System.Collections.IDictionary]$Values, [string[]]$Names)
    $parts = [System.Collections.Generic.List[string]]::new()
    foreach ($name in $Names) {
        $value = [string]$Values[$name]
        if ([string]::IsNullOrWhiteSpace($value)) { throw "Missing business key field: $name" }
        $parts.Add($value.Trim().ToLowerInvariant())
    }
    return ConvertTo-Json -InputObject $parts.ToArray() -Compress
}

function Assert-FieldValue {
    param([string]$Name, $Value)
    if ($Name -in $numberFields) {
        if ($Value -is [bool] -or $Value -is [string] -or $Value -isnot [ValueType] -or [double]$Value -le 0 -or [double]$Value -ne [math]::Floor([double]$Value)) {
            throw "Expected a positive integer for $Name"
        }
    } elseif ($Name -in $booleanFields) {
        if ($Value -isnot [bool]) { throw "Expected a boolean for $Name" }
    } else {
        if ($Value -isnot [string]) { throw "Expected text for $Name" }
        if ($Name -in @('ProjectNumber', 'TaskPhaseNumber') -and $Value -notmatch '^[0-9]{3}$') {
            throw "Expected exactly three digits for $Name"
        }
        $maximum = if ($Name -in @('ClientNumber', 'ProjectNumber', 'TaskPhaseNumber')) { 12 } elseif ($Name -eq 'JobLocation_State') { 2 } else { 255 }
        if ($Value.Length -gt $maximum) { throw "Text too long for $Name" }
    }
}

try {
    if ($Apply -and $ValidateOnly) { throw 'Choose -Apply or -ValidateOnly.' }
    $plan = [Console]::In.ReadToEnd() | ConvertFrom-Json -AsHashtable
    # Exact allowlist: environment variables and workbook cells cannot override routing.
    if ($plan.version -ne 1 -or $plan.siteUrl -cne $allowedSite) { throw 'Only the fixed Test34 destination is allowed.' }
    if ($plan.lists.Count -ne 3 -or $plan.groups.Count -ne 3) { throw 'Expected exactly three testing lists and row groups.' }
    $eligible = @{}
    $eligibleKeys = @{}
    $blocked = 0
    foreach ($kind in @('client', 'project', 'task')) {
        if ($plan.lists[$kind] -cne $allowedLists[$kind]) { throw "Production or unapproved list rejected for $kind" }
        $eligible[$kind] = @($plan.groups[$kind] | Where-Object { $_.errors.Count -eq 0 })
        $blocked += @($plan.groups[$kind] | Where-Object { $_.errors.Count -gt 0 }).Count
        $eligibleKeys[$kind] = @{}
        foreach ($row in $eligible[$kind]) {
            $key = Get-BusinessKey $row.fields $keyFields[$kind]
            if ($eligibleKeys[$kind].ContainsKey($key)) { throw "Duplicate eligible $kind business key" }
            $eligibleKeys[$kind][$key] = $row
            foreach ($name in $row.fields.Keys) {
                if ($name -notin $allowedFields[$kind]) { throw "Unapproved field $name in $kind payload" }
                if ($name -in @('ClientDatabaseID', 'ProjectDatabaseID')) { throw 'Relationship IDs must be resolved from Test34, never supplied in a plan.' }
                Assert-FieldValue $name $row.fields[$name]
            }
        }
    }
    foreach ($row in $eligible.project) {
        $key = Get-BusinessKey $row.fields $keyFields.client
        if (-not $eligibleKeys.client.ContainsKey($key)) { throw 'Eligible project lacks an eligible source client.' }
    }
    foreach ($row in $eligible.task) {
        $key = Get-BusinessKey $row.fields $keyFields.project
        if (-not $eligibleKeys.project.ContainsKey($key)) { throw 'Eligible task lacks an eligible source project.' }
    }
    if (-not $Apply) {
        Write-Host "Offline validation passed: clients $($eligible.client.Count), projects $($eligible.project.Count), tasks $($eligible.task.Count), blocked $blocked. No sign-in or SharePoint calls."
        exit 0
    }
    if ($blocked -gt 0 -and (-not $plan.ContainsKey('skipBlocked') -or -not $plan.skipBlocked)) { throw 'Blocked rows require correction or explicit --skip-blocked.' }
    if (-not $plan.ContainsKey('clientId') -or $plan.clientId -notmatch '^[0-9a-fA-F]{8}(-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}$') { throw 'Missing valid interactive application ID.' }
    Import-Module PnP.PowerShell -ErrorAction Stop
    $connection = Connect-PnPOnline -Url $allowedSite -ClientId $plan.clientId -Interactive -ReturnConnection -ErrorAction Stop
    $web = Get-PnPWeb -Connection $connection -ErrorAction Stop
    if ($web.Url.TrimEnd('/') -cne $allowedSite) { throw 'Connected web is not the approved Test34 site.' }

    # Resolve every list, validate every used column and read existing identities BEFORE writes.
    $lists = @{}
    $existing = @{}
    foreach ($kind in @('client', 'project', 'task')) {
        $list = Get-PnPList -Identity $allowedLists[$kind] -Includes RootFolder -Connection $connection -ErrorAction Stop
        if ($list.Title -cne $allowedLists[$kind] -or -not $list.RootFolder.ServerRelativeUrl.StartsWith('/sites/Test34/', [StringComparison]::Ordinal)) {
            throw "Resolved list $kind is outside the approved testing destination."
        }
        $lists[$kind] = $list
        $columns = @{}
        Get-PnPField -List $list -Connection $connection -ErrorAction Stop | ForEach-Object { $columns[$_.InternalName] = $_ }
        $used = @($eligible[$kind] | ForEach-Object { $_.fields.Keys } | Sort-Object -Unique)
        if ($kind -eq 'project') { $used += 'ClientDatabaseID' }
        if ($kind -eq 'task') { $used += @('ClientDatabaseID', 'ProjectDatabaseID') }
        foreach ($name in $used) {
            if (-not $columns.ContainsKey($name)) { throw "Missing internal column '$name' in $($list.Title). No schema changes made." }
            $field = $columns[$name]
            $expected = if ($name -in $numberFields) { 'Number' } elseif ($name -in $booleanFields) { 'Boolean' } else { 'Text' }
            if ($field.ReadOnlyField -or $field.TypeAsString -ne $expected) { throw "Read-only or incompatible type for $name in $($list.Title); expected $expected." }
        }
        foreach ($row in $eligible[$kind]) {
            foreach ($field in $columns.Values) {
                if ($field.Required -and -not $field.ReadOnlyField -and $field.InternalName -notin @('ContentType', 'ContentTypeId')) {
                    if ($field.InternalName -notin $used -or (-not $row.fields.ContainsKey($field.InternalName) -and $field.InternalName -notin @('ClientDatabaseID', 'ProjectDatabaseID'))) {
                        throw "Required destination field $($field.InternalName) has no source value at Excel row $($row.source.row)."
                    }
                }
            }
            foreach ($name in $row.fields.Keys) {
                if ($row.fields[$name] -is [string] -and $columns[$name].MaxLength -gt 0 -and $row.fields[$name].Length -gt $columns[$name].MaxLength) {
                    throw "Destination length exceeded for $name at Excel row $($row.source.row)."
                }
            }
        }
        $readFields = @($keyFields[$kind])
        if ($kind -eq 'client') { $readFields += 'AjeraClientKey' }
        if ($kind -eq 'project') { $readFields += @('AjeraProjectKey', 'ClientDatabaseID') }
        if ($kind -eq 'task') { $readFields += @('ClientDatabaseID', 'ProjectDatabaseID') }
        if ($kind -eq 'task' -and 'AjeraTaskKey' -in $used) { $readFields += 'AjeraTaskKey' }
        $existing[$kind] = @{}
        Get-PnPListItem -List $list -Fields $readFields -PageSize 1000 -Connection $connection -ErrorAction Stop | ForEach-Object {
            $values = $_.FieldValues
            $complete = $true
            foreach ($name in $keyFields[$kind]) { if ([string]::IsNullOrWhiteSpace([string]$values[$name])) { $complete = $false } }
            if ($complete) {
                $key = Get-BusinessKey $values $keyFields[$kind]
                if ($existing[$kind].ContainsKey($key)) { throw "Destination $kind contains duplicate business keys; resolve them before upload." }
                $existing[$kind][$key] = @{id = [int]$_.Id; fields = $values}
            }
        }
        $identity = if ($kind -eq 'client') { 'AjeraClientKey' } elseif ($kind -eq 'project') { 'AjeraProjectKey' } elseif ('AjeraTaskKey' -in $used) { 'AjeraTaskKey' } else { $null }
        if ($identity) {
            foreach ($row in $eligible[$kind]) {
                $key = Get-BusinessKey $row.fields $keyFields[$kind]
                if ($existing[$kind].ContainsKey($key) -and [string]$existing[$kind][$key].fields[$identity] -ne [string]$row.fields[$identity]) {
                    throw "Existing $kind has a different or missing $identity for the source business key. No writes made."
                }
            }
        }
    }
    # Check existing child relationships before creating any new parent records.
    foreach ($kind in @('project', 'task')) {
        foreach ($row in $eligible[$kind]) {
            $key = Get-BusinessKey $row.fields $keyFields[$kind]
            if (-not $existing[$kind].ContainsKey($key)) { continue }
            $clientKey = Get-BusinessKey $row.fields $keyFields.client
            if (-not $existing.client.ContainsKey($clientKey) -or [string]$existing[$kind][$key].fields['ClientDatabaseID'] -ne [string]$existing.client[$clientKey].id) {
                throw "Existing $kind has a missing or different Test34 client relationship. No writes made."
            }
            if ($kind -eq 'task') {
                $projectKey = Get-BusinessKey $row.fields $keyFields.project
                if (-not $existing.project.ContainsKey($projectKey) -or [string]$existing.task[$key].fields['ProjectDatabaseID'] -ne [string]$existing.project[$projectKey].id) {
                    throw 'Existing task has a missing or different Test34 project relationship. No writes made.'
                }
            }
        }
    }
    foreach ($kind in @('client', 'project', 'task')) {
        $created = 0
        $skipped = 0
        foreach ($row in $eligible[$kind]) {
            $key = Get-BusinessKey $row.fields $keyFields[$kind]
            if ($existing[$kind].ContainsKey($key)) { $skipped++; continue }
            $values = @{}
            foreach ($name in $row.fields.Keys) { $values[$name] = $row.fields[$name] }
            if ($kind -in @('project', 'task')) {
                $clientKey = Get-BusinessKey $values $keyFields.client
                $values.ClientDatabaseID = $existing.client[$clientKey].id
            }
            if ($kind -eq 'task') {
                $projectKey = Get-BusinessKey $values $keyFields.project
                $values.ProjectDatabaseID = $existing.project[$projectKey].id
            }
            try {
                $item = Add-PnPListItem -List $lists[$kind] -Values $values -Connection $connection -ErrorAction Stop
            } catch {
                throw "Stopped on $kind Excel row $($row.source.row). Earlier successful items remain; rerun rechecks existing keys. $($_.Exception.Message)"
            }
            $existing[$kind][$key] = @{id = [int]$item.Id; fields = $values}
            $created++
            Write-Host "$kind Excel row $($row.source.row): created testing item $($item.Id)."
        }
        Write-Host "$kind complete: created $created, skipped $skipped existing items."
    }
    Write-Host "Testing upload complete. Blocked source rows excluded: $blocked."
} catch {
    Write-Error -Message $_.Exception.Message -ErrorAction Continue
    exit 1
}
