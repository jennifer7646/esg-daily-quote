<#
  read_context.ps1
  '오늘의 한마디' 탭의 기존 데이터를 읽어 (1) 다음 No. (2) 중복 판정용 기존 항목 리스트를 출력한다.
  파일이 Excel에서 열려 있어도 안전하게 동작한다 (원본을 복사해서 읽음 → zip 파싱).

  사용법:
    powershell -File read_context.ps1 [-Path <xlsx경로>] [-OutJson <출력JSON경로>]

  출력(stdout):
    NEXT_NO=<정수>
    LAST_ROW=<정수>
    SHEET=<시트명>
    COUNT=<기존 데이터 건수>
    JSON=<전체 기존 항목이 저장된 JSON 파일 경로>
#>
param(
  [string]$Path = ".\ESG_운영관리.xlsx",
  [string]$OutJson = "$env:TEMP\esg_context.json",
  [string]$SheetName = "오늘의 한마디"
)
$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression.FileSystem

if (-not (Test-Path $Path)) { Write-Output "ERROR=파일없음:$Path"; exit 1 }

# 1) 원본을 임시로 복사(열려있어도 읽기 공유로 복사 가능)
$tmpCopy = Join-Path $env:TEMP ("esg_read_" + [IO.Path]::GetRandomFileName() + ".xlsx")
$in = [System.IO.File]::Open($Path,'Open','Read','ReadWrite')
$out = [System.IO.File]::Open($tmpCopy,'Create','Write','None')
$in.CopyTo($out); $in.Close(); $out.Close()

# 2) 압축 해제
$ex = Join-Path $env:TEMP ("esg_read_" + [IO.Path]::GetRandomFileName())
[System.IO.Compression.ZipFile]::ExtractToDirectory($tmpCopy, $ex)

# 3) 시트명 -> sheetN.xml 매핑
[xml]$wbx = Get-Content "$ex\xl\workbook.xml" -Encoding UTF8
$nsWb = @{ x='http://schemas.openxmlformats.org/spreadsheetml/2006/main'; r='http://schemas.openxmlformats.org/officeDocument/2006/relationships' }
$rid = $null
foreach ($s in $wbx.workbook.sheets.sheet) {
  if ($s.name -eq $SheetName) { $rid = $s.id }  # r:id
}
if (-not $rid) {
  # 이름이 정확히 안 맞으면 '한마디' 포함으로 재시도
  foreach ($s in $wbx.workbook.sheets.sheet) { if ($s.name -like "*한마디*") { $rid = $s.id; $SheetName = $s.name } }
}
if (-not $rid) { Write-Output "ERROR=시트못찾음:$SheetName"; exit 1 }

[xml]$rels = Get-Content "$ex\xl\_rels\workbook.xml.rels" -Encoding UTF8
$target = ($rels.Relationships.Relationship | Where-Object { $_.Id -eq $rid }).Target
$sheetPath = Join-Path $ex ("xl\" + ($target -replace '/','\'))

# 4) sharedStrings 로드
$strings = @()
if (Test-Path "$ex\xl\sharedStrings.xml") {
  [xml]$ss = Get-Content "$ex\xl\sharedStrings.xml" -Encoding UTF8
  foreach ($si in $ss.sst.si) {
    if ($si.t -is [string]) { $strings += $si.t }
    elseif ($si.t.'#text') { $strings += $si.t.'#text' }
    elseif ($si.r) { $strings += (($si.r | ForEach-Object { if ($_.t.'#text') { $_.t.'#text' } else { $_.t } }) -join '') }
    else { $strings += '' }
  }
}

[xml]$sheet = Get-Content $sheetPath -Encoding UTF8
function Get-CellVal($row, $col) {
  $c = $row.c | Where-Object { $_.r -eq ($col + $row.r) }
  if (-not $c) { return '' }
  $v = $c.v
  if ($c.t -eq 's' -and $v -ne $null) { return $strings[[int]$v] }
  if ($c.t -eq 'inlineStr') { return $c.is.t }
  return $v
}

$records = @()
$lastRow = 0
$lastNo = 0
foreach ($row in $sheet.worksheet.sheetData.row) {
  if ([int]$row.r -le 4) { continue }   # 헤더(4행)까지 스킵
  $content = Get-CellVal $row 'D'
  if ([string]::IsNullOrWhiteSpace($content)) { continue }
  $noRaw = Get-CellVal $row 'C'
  $no = 0; [void][int]::TryParse((($noRaw -replace '[^\d]','')), [ref]$no)
  $records += [pscustomobject]@{
    no      = $no
    content = ($content -replace '\s+',' ').Trim()
    person  = ((Get-CellVal $row 'E') -replace '\s+',' ').Trim()
    note    = (Get-CellVal $row 'G')
    pub     = (Get-CellVal $row 'H')
  }
  if ([int]$row.r -gt $lastRow) { $lastRow = [int]$row.r }
  if ($no -gt $lastNo) { $lastNo = $no }
}

$records | ConvertTo-Json -Depth 4 | Out-File $OutJson -Encoding UTF8

# 정리
Remove-Item $tmpCopy -Force -ErrorAction SilentlyContinue
Remove-Item $ex -Recurse -Force -ErrorAction SilentlyContinue

Write-Output "NEXT_NO=$($lastNo + 1)"
Write-Output "LAST_ROW=$lastRow"
Write-Output "SHEET=$SheetName"
Write-Output "COUNT=$($records.Count)"
Write-Output "JSON=$OutJson"
