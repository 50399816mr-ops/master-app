param(
  [Parameter(Mandatory = $true)][string]$PayloadPath,
  [Parameter(Mandatory = $true)][string]$OutPath
)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$payload = Get-Content -LiteralPath $PayloadPath -Raw -Encoding UTF8 | ConvertFrom-Json
$providers = @(
  'Microsoft.ACE.OLEDB.16.0',
  'Microsoft.ACE.OLEDB.15.0',
  'Microsoft.ACE.OLEDB.14.0',
  'Microsoft.ACE.OLEDB.12.0'
)

if (Test-Path -LiteralPath $OutPath) { Remove-Item -LiteralPath $OutPath -Force }

$created = $false
$lastError = $null
foreach ($provider in $providers) {
  try {
    $catalog = New-Object -ComObject ADOX.Catalog
    $catalog.Create("Provider=$provider;Data Source=$OutPath;") | Out-Null
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($catalog) | Out-Null
    $script:chosenProvider = $provider
    $created = $true
    break
  } catch {
    $lastError = $_
    if (Test-Path -LiteralPath $OutPath) { Remove-Item -LiteralPath $OutPath -Force -ErrorAction SilentlyContinue }
  }
}
if (-not $created) {
  throw "ACE provider not registered: $($lastError.Exception.Message)"
}

$conn = New-Object -ComObject ADODB.Connection
$conn.Open("Provider=$script:chosenProvider;Data Source=$OutPath;")

function SqlType($type) {
  switch ($type) {
    'memo'   { return 'LONGTEXT' }
    'double' { return 'DOUBLE' }
    default  { return 'TEXT(255)' }
  }
}
function AdoType($type) {
  switch ($type) {
    'memo'   { return 203 }  # adLongVarWChar
    'double' { return 5 }    # adDouble
    default  { return 202 }  # adVarWChar
  }
}

try {
  foreach ($table in $payload.tables) {
    $cols = @()
    foreach ($col in $table.columns) {
      $cols += ('[' + $col.name + '] ' + (SqlType $col.type))
    }
    $conn.Execute('CREATE TABLE [' + $table.name + '] (' + ($cols -join ', ') + ')') | Out-Null

    if ($table.rows.Count -gt 0) {
      $colNames = ($table.columns | ForEach-Object { '[' + $_.name + ']' }) -join ', '
      $marks = ($table.columns | ForEach-Object { '?' }) -join ', '
      $cmd = New-Object -ComObject ADODB.Command
      $cmd.ActiveConnection = $conn
      $cmd.CommandText = 'INSERT INTO [' + $table.name + '] (' + $colNames + ') VALUES (' + $marks + ')'
      $cmd.Prepared = $true
      $params = @()
      foreach ($col in $table.columns) {
        $size = 0
        if ($col.type -eq 'text') { $size = 255 }
        elseif ($col.type -eq 'memo') { $size = 1073741823 }
        $p = $cmd.CreateParameter('', (AdoType $col.type), 1, $size)
        $cmd.Parameters.Append($p) | Out-Null
        $params += $p
      }
      $conn.BeginTrans() | Out-Null
      $sinceCommit = 0
      $rowNum = 0
      try {
      foreach ($row in $table.rows) {
        $rowNum++
        for ($i = 0; $i -lt $table.columns.Count; $i++) {
          $v = $row[$i]
          if ($table.columns[$i].type -eq 'double') {
            $params[$i].Value = [double]$v
          } else {
            $text = [string]$v
            if ($table.columns[$i].type -eq 'text' -and $text.Length -gt 255) {
              $text = $text.Substring(0, 255)
            }
            $params[$i].Value = $text
          }
        }
        $cmd.Execute() | Out-Null
        $sinceCommit++
        if ($sinceCommit -ge 5000) {
          $conn.CommitTrans() | Out-Null
          $conn.BeginTrans() | Out-Null
          $sinceCommit = 0
        }
      }
      $conn.CommitTrans() | Out-Null
      } catch {
        $reason = $_.Exception.Message
        try { $conn.RollbackTrans() | Out-Null } catch {}
        throw ('[' + $table.name + '] #' + $rowNum + ': ' + $reason)
      }
      [System.Runtime.InteropServices.Marshal]::ReleaseComObject($cmd) | Out-Null
    }
  }
} finally {
  if ($conn.State -ne 0) { $conn.Close() }
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($conn) | Out-Null
}

Write-Output 'ACCESS_EXPORT_OK'
