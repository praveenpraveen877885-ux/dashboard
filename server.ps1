param(
    [int]$Port = 8765
)

$ErrorActionPreference = "Stop"
$appDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$dataPath = Join-Path $appDir "data.json"
$utf8 = New-Object System.Text.UTF8Encoding($false)

function Read-Store {
    $raw = [System.IO.File]::ReadAllText($dataPath, $utf8)
    return $raw | ConvertFrom-Json
}

function Save-Store($obj) {
    $json = $obj | ConvertTo-Json -Depth 10
    [System.IO.File]::WriteAllText($dataPath, $json, $utf8)
}

function Send-Response($ctx, [int]$statusCode, [string]$contentType, [byte[]]$bytes) {
    $res = $ctx.Response
    $res.StatusCode = $statusCode
    $res.ContentType = $contentType
    $res.Headers.Add("Access-Control-Allow-Origin", "*")
    $res.Headers.Add("Access-Control-Allow-Methods", "GET, POST, DELETE, OPTIONS")
    $res.Headers.Add("Access-Control-Allow-Headers", "Content-Type")
    $res.ContentLength64 = $bytes.Length
    $res.OutputStream.Write($bytes, 0, $bytes.Length)
    $res.OutputStream.Close()
}

function Send-Json($ctx, [int]$statusCode, $obj) {
    $json = $obj | ConvertTo-Json -Depth 10
    $bytes = $utf8.GetBytes($json)
    Send-Response $ctx $statusCode "application/json; charset=utf-8" $bytes
}

function Read-Body($req) {
    $sr = New-Object System.IO.StreamReader($req.InputStream, $utf8)
    $body = $sr.ReadToEnd()
    $sr.Close()
    return $body
}

function Csv-Esc([string]$val) {
    if ($null -eq $val) { return "" }
    if ($val.Contains('"') -or $val.Contains(',') -or $val.Contains("`n")) {
        return '"' + $val.Replace('"', '""') + '"'
    }
    return $val
}

$listener = New-Object System.Net.HttpListener
$prefix = "http://localhost:$Port/"
$listener.Prefixes.Add($prefix)
$listener.Start()
Write-Host "Employee Task Tracker App running at $prefix"
Write-Host "Press Ctrl+C to stop."

try {
    while ($listener.IsListening) {
        $ctx = $listener.GetContext()
        $req = $ctx.Request
        $path = $req.Url.AbsolutePath

        try {
            if ($req.HttpMethod -eq "OPTIONS") {
                Send-Response $ctx 204 "text/plain" ([byte[]]@())
                continue
            }

            if ($path -eq "/api/data" -and $req.HttpMethod -eq "GET") {
                $raw = [System.IO.File]::ReadAllText($dataPath, $utf8)
                Send-Response $ctx 200 "application/json; charset=utf-8" ($utf8.GetBytes($raw))
                continue
            }

            if ($path -eq "/api/tasks" -and $req.HttpMethod -eq "POST") {
                $payload = (Read-Body $req) | ConvertFrom-Json
                $store = Read-Store
                $tasks = @($store.tasks)
                $idx = -1
                for ($i = 0; $i -lt $tasks.Count; $i++) {
                    if ($tasks[$i].id -eq $payload.id) { $idx = $i; break }
                }
                if ($idx -ge 0) {
                    $tasks[$idx] = $payload
                } else {
                    if ([string]::IsNullOrWhiteSpace($payload.id)) {
                        $maxNum = 0
                        foreach ($t in $tasks) {
                            if ($t.id -match 'TSK-(\d+)') {
                                $n = [int]$Matches[1]
                                if ($n -gt $maxNum) { $maxNum = $n }
                            }
                        }
                        $payload | Add-Member -NotePropertyName "id" -NotePropertyValue ("TSK-{0:D3}" -f ($maxNum + 1)) -Force
                    }
                    $tasks += $payload
                }
                $store.tasks = $tasks
                Save-Store $store
                Send-Json $ctx 200 $payload
                continue
            }

            if ($path -eq "/api/tasks" -and $req.HttpMethod -eq "DELETE") {
                $id = $req.QueryString["id"]
                $store = Read-Store
                $store.tasks = @($store.tasks | Where-Object { $_.id -ne $id })
                Save-Store $store
                Send-Json $ctx 200 @{ deleted = $id }
                continue
            }

            if ($path -eq "/api/employees" -and $req.HttpMethod -eq "POST") {
                $payload = (Read-Body $req) | ConvertFrom-Json
                $store = Read-Store
                $emps = @($store.employees)
                $idx = -1
                for ($i = 0; $i -lt $emps.Count; $i++) {
                    if ($emps[$i].name -eq $payload.name) { $idx = $i; break }
                }
                if ($idx -ge 0) {
                    $emps[$idx] = $payload
                } else {
                    $emps += $payload
                }
                $store.employees = $emps
                Save-Store $store
                Send-Json $ctx 200 $payload
                continue
            }

            if ($path -eq "/api/employees" -and $req.HttpMethod -eq "DELETE") {
                $name = $req.QueryString["name"]
                $store = Read-Store
                $store.employees = @($store.employees | Where-Object { $_.name -ne $name })
                Save-Store $store
                Send-Json $ctx 200 @{ deleted = $name }
                continue
            }

            if ($path -eq "/api/export-csv" -and $req.HttpMethod -eq "GET") {
                $store = Read-Store
                $empDept = @{}
                foreach ($e in $store.employees) { $empDept[$e.name] = $e.department }
                $sb = New-Object System.Text.StringBuilder
                [void]$sb.AppendLine("Task ID,Task Title,Category,Assigned To,Department,Priority,Status,Start Date,Due Date,Est. Hours,Actual Hours,% Complete,Notes")
                foreach ($t in $store.tasks) {
                    $dept = if ($empDept.ContainsKey($t.assignedTo)) { $empDept[$t.assignedTo] } else { "" }
                    $line = @(
                        (Csv-Esc $t.id), (Csv-Esc $t.title), (Csv-Esc $t.category),
                        (Csv-Esc $t.assignedTo), (Csv-Esc $dept), (Csv-Esc $t.priority),
                        (Csv-Esc $t.status), (Csv-Esc $t.startDate), (Csv-Esc $t.dueDate),
                        $t.estHours, $t.actualHours, "$($t.pctComplete)%", (Csv-Esc $t.notes)
                    ) -join ","
                    [void]$sb.AppendLine($line)
                }
                $bytes = $utf8.GetBytes($sb.ToString())
                $ctx.Response.Headers.Add("Content-Disposition", "attachment; filename=Employee_Task_Tracker.csv")
                Send-Response $ctx 200 "text/csv; charset=utf-8" $bytes
                continue
            }

            # Static files
            $rel = if ($path -eq "/") { "index.html" } else { $path.TrimStart("/") }
            $filePath = Join-Path $appDir $rel
            if ((Test-Path $filePath) -and -not (Get-Item $filePath).PSIsContainer) {
                $ext = [System.IO.Path]::GetExtension($filePath).ToLower()
                $mime = switch ($ext) {
                    ".html" { "text/html; charset=utf-8" }
                    ".css"  { "text/css; charset=utf-8" }
                    ".js"   { "application/javascript; charset=utf-8" }
                    ".json" { "application/json; charset=utf-8" }
                    ".svg"  { "image/svg+xml" }
                    default { "application/octet-stream" }
                }
                $bytes = [System.IO.File]::ReadAllBytes($filePath)
                Send-Response $ctx 200 $mime $bytes
            } else {
                Send-Json $ctx 404 @{ error = "Not found" }
            }
        } catch {
            Send-Json $ctx 500 @{ error = $_.Exception.Message }
        }
    }
} finally {
    $listener.Stop()
}
