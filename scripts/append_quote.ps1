<#
  append_quote.ps1
  '오늘의 한마디' 탭 맨 아래에 새 한마디 1건을 추가한다.
  - 직전 행의 서식(테두리/폰트/정렬)을 복사해 동일한 모양 유지
  - C(No.)는 자동 증가, F(출처)는 "Link" 텍스트에 URL 하이퍼링크
  - H(발행 여부)는 비워둠(웹진 업로드는 별도 단계)
  - 파일이 이미 Excel에 열려 있으면 그 인스턴스에 붙어서 추가/저장, 아니면 백그라운드로 열어 저장 후 닫음

  사용법:
    powershell -File append_quote.ps1 -Content "문장" -Person "화자, 직함" -Url "https://..." `
        [-Category ""] [-Note ""] [-Path <xlsx>] [-SheetName "오늘의 한마디"]

  성공 출력: OK No.=<번호> Row=<행>
#>
param(
  [Parameter(Mandatory=$true)][string]$Content,
  [Parameter(Mandatory=$true)][string]$Person,
  [Parameter(Mandatory=$true)][string]$Url,
  [string]$Category = "",
  [string]$Note = "",
  [string]$Path = ".\ESG_운영관리.xlsx",
  [string]$SheetName = "오늘의 한마디"
)
$ErrorActionPreference = "Stop"
if (-not (Test-Path $Path)) { Write-Output "ERROR=파일없음:$Path"; exit 1 }
$Path = (Resolve-Path $Path).Path

# --- OLE 메시지 필터: Excel이 바쁠 때(RPC_E_CALL_REJECTED) 자동 재시도 ---
if (-not ("MessageFilter" -as [type])) {
Add-Type @'
using System;
using System.Runtime.InteropServices;
[ComImport, Guid("00000016-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
interface IOleMessageFilter {
  [PreserveSig] int HandleInComingCall(int dwCallType, IntPtr hTaskCaller, int dwTickCount, IntPtr lpInterfaceInfo);
  [PreserveSig] int RetryRejectedCall(IntPtr hTaskCallee, int dwTickCount, int dwRejectType);
  [PreserveSig] int MessagePending(IntPtr hTaskCallee, int dwTickCount, int dwPendingType);
}
public class MessageFilter : IOleMessageFilter {
  [DllImport("Ole32.dll")] private static extern int CoRegisterMessageFilter(IOleMessageFilter newFilter, out IOleMessageFilter oldFilter);
  public static void Register(){ IOleMessageFilter o; CoRegisterMessageFilter(new MessageFilter(), out o); }
  public static void Revoke(){ IOleMessageFilter o; CoRegisterMessageFilter(null, out o); }
  int IOleMessageFilter.HandleInComingCall(int t, IntPtr c, int tick, IntPtr info){ return 0; }
  int IOleMessageFilter.RetryRejectedCall(IntPtr c, int tick, int reject){ if(reject==2) return 200; return 200; }
  int IOleMessageFilter.MessagePending(IntPtr c, int tick, int pend){ return 2; }
}
'@
}
[MessageFilter]::Register()

$xlUp = -4162; $xlPasteFormats = -4122; $openedHere = $false; $xl = $null; $wb = $null

# 1) 이미 열려 있는 Excel 인스턴스에서 해당 통합문서 찾기
try {
  $running = [Runtime.InteropServices.Marshal]::GetActiveObject("Excel.Application")
  foreach ($w in $running.Workbooks) {
    if ($w.FullName -eq $Path -or $w.Name -eq (Split-Path $Path -Leaf)) { $xl = $running; $wb = $w; break }
  }
} catch { }

# 2) 안 열려 있으면 백그라운드로 열기
if (-not $wb) {
  $xl = New-Object -ComObject Excel.Application
  $xl.Visible = $false; $xl.DisplayAlerts = $false
  $wb = $xl.Workbooks.Open($Path)
  $openedHere = $true
}

try {
  $ws = $null
  foreach ($s in $wb.Worksheets) {
    if ($s.Name -eq $SheetName) { $ws = $s; break }
  }
  if (-not $ws) { foreach ($s in $wb.Worksheets) { if ($s.Name -like "*한마디*") { $ws = $s; break } } }
  if (-not $ws) { throw "시트 '$SheetName' 못찾음" }

  # 마지막 데이터 행 (C열 기준)
  $lastRow = $ws.Cells($ws.Rows.Count, 3).End($xlUp).Row
  $lastNo  = 0
  [void][int]::TryParse((("" + $ws.Cells($lastRow, 3).Value2) -replace '[^\d]',''), [ref]$lastNo)
  $nextNo  = $lastNo + 1
  $newRow  = $lastRow + 1

  # 직전 행 서식 복사 (B:H)
  $ws.Range("B$lastRow`:H$lastRow").Copy() | Out-Null
  $ws.Range("B$newRow`:H$newRow").PasteSpecial($xlPasteFormats) | Out-Null
  try { $xl.CutCopyMode = 0 } catch { }

  # 값 입력
  if ($Category -ne "") { $ws.Cells($newRow, 2).Value2 = $Category }   # B 카테고리
  $ws.Cells($newRow, 3).Value2 = $nextNo                               # C No.
  $ws.Cells($newRow, 4).Value2 = $Content                             # D 내용
  $ws.Cells($newRow, 5).Value2 = $Person                              # E 인물
  # F 출처: "Link" 텍스트 + 하이퍼링크
  $ws.Hyperlinks.Add($ws.Cells($newRow, 6), $Url, [Type]::Missing, [Type]::Missing, "Link") | Out-Null
  if ($Note -ne "") { $ws.Cells($newRow, 7).Value2 = $Note }          # G 비고
  # H 발행 여부: 비워둠

  $wb.Save()
  Write-Output "OK No.=$nextNo Row=$newRow"
}
finally {
  if ($openedHere -and $wb) {
    $wb.Close($true)
    $xl.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
  }
  [MessageFilter]::Revoke()
}
